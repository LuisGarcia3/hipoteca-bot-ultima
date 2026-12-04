
"""HipotecaBot: seguimiento hipotecario de demostración."""

from __future__ import annotations

import hashlib
import html
import io
import math
import re
import sqlite3
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from acceso_local import registrar, verificar
from ia_proveedores import (
    proveedor_disponible,
    responder_ia_stream,
    diagnostico_seguro,
)

ROOT = Path(__file__).resolve().parent
EXCEL = ROOT / "datos" / "historiales_hipotecarios_demo.xlsx"
BD = ROOT / "datos" / "seguimiento_demo.sqlite3"

st.set_page_config(
    page_title="HipotecaBot · Mi seguimiento",
    page_icon="🏠",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    .stApp {
        background: #e9e8e3;
        color: #152f29;
    }

    .block-container {
        max-width: 850px;
        padding-top: 1rem !important;
        padding-bottom: 145px !important;
    }

    header[data-testid="stHeader"] {
        background: transparent;
    }

    .hb-top {
        background: #075e54;
        color: white;
        padding: 17px 20px;
        border-radius: 17px 17px 8px 8px;
        margin: 0 0 16px;
        box-shadow: 0 4px 18px #0001;
    }

    .hb-top b {
        font-size: 1.22rem;
        color: white;
    }

    .hb-top small {
        color: #d0f7e9;
    }

    [data-testid="stChatMessage"] {
        background: transparent !important;
        border: 0 !important;
        padding: .45rem .2rem !important;
    }

    [data-testid="stChatMessageContent"] {
        background: #fff;
        border-radius: 17px 17px 17px 5px;
        padding: 11px 15px;
        border: 1px solid #d5ded8;
        box-shadow: 0 3px 11px #00000008;
    }

    [data-testid="stChatMessage"]:has(
        [data-testid="stChatMessageAvatarUser"]
    ) {
        flex-direction: row-reverse !important;
    }

    [data-testid="stChatMessage"]:has(
        [data-testid="stChatMessageAvatarUser"]
    ) [data-testid="stChatMessageContent"] {
        background: #dcf8c6;
        border-radius: 17px 17px 5px 17px;
    }

    [data-testid="stChatInput"] {
        position: fixed !important;
        bottom: 12px !important;
        left: 50% !important;
        transform: translateX(-50%) !important;
        width: min(850px, calc(100vw - 24px)) !important;
        z-index: 999 !important;
        background: #f2f5f1 !important;
        padding: 10px !important;
        border-radius: 25px !important;
        box-shadow: 0 6px 24px #0002;
    }

    [data-testid="stChatInput"] > div {
        background: white !important;
        border-radius: 17px !important;
    }

    [data-testid="stChatInput"] textarea {
        font-size: 1rem !important;
    }

    [data-testid="stAlert"] {
        border-radius: 13px;
    }

    @media(max-width:700px) {
        .block-container {
            padding-left: .75rem !important;
            padding-right: .75rem !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def peso(valor):
    return f"${float(valor):,.2f} MXN"


def texto_neutro(texto):
    """Sustituye menciones institucionales en respuestas externas."""
    texto = str(texto or "")

    nombre_corto = "IN" + "VI"

    texto = re.sub(
        r"\b" + nombre_corto + r"\b",
        "la entidad administradora del crédito",
        texto,
        flags=re.IGNORECASE,
    )

    texto = re.sub(
        r"\bInstituto de Vivienda(?: de la Ciudad de M[eé]xico)?\b",
        "la entidad administradora del crédito",
        texto,
        flags=re.IGNORECASE,
    )

    return texto


def limpiar(texto):
    texto = unicodedata.normalize(
        "NFKD",
        str(texto).lower(),
    )

    return "".join(
        caracter
        for caracter in texto
        if not unicodedata.combining(caracter)
    )


@st.cache_data(show_spinner=False)
def cargar_datos():

    if not EXCEL.exists():
        raise FileNotFoundError(
            "Falta datos/historiales_hipotecarios_demo.xlsx"
        )

    with EXCEL.open("rb") as archivo:
        contenido = archivo.read()

    expedientes = pd.read_excel(
        io.BytesIO(contenido),
        sheet_name="CONSULTA CREDITOS",
        header=4,
    ).dropna(how="all")

    pagos = pd.read_excel(
        io.BytesIO(contenido),
        sheet_name="SIM PAGOS",
        header=4,
    ).dropna(how="all")

    expedientes.columns = (
        expedientes.columns.astype(str).str.strip()
    )

    pagos.columns = (
        pagos.columns.astype(str).str.strip()
    )

    validaciones = [
        (
            expedientes,
            ["ID de práctica", "Cuota programada", "Tipo de dato"],
        ),
        (
            pagos,
            [
                "ID ficticio",
                "Mes #",
                "Mes",
                "Esperado MXN",
                "Pagado MXN",
            ],
        ),
    ]

    for datos, columnas in validaciones:
        faltantes = set(columnas) - set(datos.columns)

        if faltantes:
            raise ValueError(
                "Excel incompleto: "
                + ", ".join(sorted(faltantes))
            )

    expedientes = expedientes[
        expedientes["Tipo de dato"]
        .astype(str)
        .str.upper() == "SINTÉTICO"
    ].copy()

    expedientes["Cuota programada"] = pd.to_numeric(
        expedientes["Cuota programada"],
        errors="raise",
    )

    for columna in [
        "Mes #",
        "Esperado MXN",
        "Pagado MXN",
    ]:
        pagos[columna] = pd.to_numeric(
            pagos[columna],
            errors="raise",
        )

    if expedientes.empty or pagos.empty:
        raise ValueError(
            "Los historiales de práctica están vacíos."
        )

    if (
        pagos[["Esperado MXN", "Pagado MXN"]] < 0
    ).any().any():
        raise ValueError(
            "Los historiales contienen importes negativos."
        )

    expedientes = (
        expedientes
        .sort_values("ID de práctica")
        .reset_index(drop=True)
    )

    return expedientes, pagos


def conectar_demo():

    BD.parent.mkdir(
        exist_ok=True,
        parents=True,
    )

    conexion = sqlite3.connect(
        BD,
        timeout=10,
    )

    conexion.execute(
        """
        CREATE TABLE IF NOT EXISTS abonos_demo (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cuenta TEXT NOT NULL,
            fecha TEXT NOT NULL,
            importe REAL NOT NULL CHECK(importe > 0)
        )
        """
    )

    return conexion


def clave_cuenta(correo):

    if not isinstance(correo, str):
        return None

    correo = correo.strip().lower()

    if not correo:
        return None

    return hashlib.sha256(
        correo.encode("utf-8")
    ).hexdigest()


def abonos(cuenta):

    with conectar_demo() as conexion:
        return pd.read_sql_query(
            """
            SELECT fecha, importe
            FROM abonos_demo
            WHERE cuenta = ?
            ORDER BY id
            """,
            conexion,
            params=(cuenta,),
        )


def registrar_abono(cuenta, importe):

    importe = float(importe)

    if not 0 < importe <= 1_000_000:
        raise ValueError(
            "Importe fuera del rango permitido."
        )

    fecha = datetime.now(
        timezone.utc
    ).strftime("%Y-%m-%d %H:%M UTC")

    with conectar_demo() as conexion:
        conexion.execute(
            """
            INSERT INTO abonos_demo (
                cuenta,
                fecha,
                importe
            )
            VALUES (?, ?, ?)
            """,
            (
                cuenta,
                fecha,
                round(importe, 2),
            ),
        )


def perfil_para(correo, expedientes):

    identificador = clave_cuenta(correo)

    if not identificador:
        raise ValueError(
            "La sesión no tiene una cuenta válida."
        )

    posicion = (
        int(identificador, 16)
        % len(expedientes)
    )

    return expedientes.iloc[posicion]


def calcular_resumen(pagos, demo):

    tabla = (
        pagos.copy()
        .sort_values("Mes #")
    )

    tabla["faltante"] = (
        tabla["Esperado MXN"]
        - tabla["Pagado MXN"]
    ).clip(lower=0)

    esperado = float(
        tabla["Esperado MXN"].sum()
    )

    pagado = float(
        tabla["Pagado MXN"].sum()
    )

    pendiente = float(
        tabla["faltante"].sum()
    )

    adicional = (
        float(demo["importe"].sum())
        if not demo.empty
        else 0.0
    )

    return {
        "esperado": esperado,
        "pagado": pagado,
        "pendiente": pendiente,
        "extra": adicional,
        "pendiente_hipotetico": max(
            0.0,
            pendiente - adicional,
        ),
        "incompletos": int(
            (tabla["faltante"] > 0.01).sum()
        ),
        "sin_pago": int(
            (tabla["Pagado MXN"] < 0.01).sum()
        ),
        "porcentaje": (
            100 * pagado / esperado
            if esperado
            else 0.0
        ),
        "tabla": tabla,
    }


def grafica(tabla):

    figura = go.Figure()

    figura.add_trace(
        go.Bar(
            x=tabla["Mes"],
            y=tabla["Esperado MXN"],
            name="Cuota programada",
            marker_color="#c0d5cd",
        )
    )

    figura.add_trace(
        go.Bar(
            x=tabla["Mes"],
            y=tabla["Pagado MXN"],
            name="Pago registrado",
            marker_color="#088b71",
        )
    )

    figura.update_layout(
        barmode="group",
        height=310,
        margin={
            "l": 12,
            "r": 12,
            "t": 20,
            "b": 12,
        },
        legend={
            "orientation": "h",
            "y": 1.16,
        },
        xaxis_title=None,
        yaxis_title="MXN",
        xaxis={
            "tickangle": -40,
        },
        paper_bgcolor="#ffffff",
        plot_bgcolor="#ffffff",
    )

    return figura


def respuesta_basada_en_pagos(
    pregunta,
    perfil,
    resumen,
):

    texto = limpiar(pregunta)

    cuota = float(
        perfil["Cuota programada"]
    )

    pendiente = resumen[
        "pendiente_hipotetico"
    ]

    base = (
        "En tu **historial de ejemplo**, "
        f"la cuota programada es **{peso(cuota)}**."
    )

    aviso = (
        "Estos importes corresponden a datos "
        "**sintéticos**; no representan "
        "saldos ni pagos reales."
    )

    mostrar_grafica = False

    consultas_grafica = [
        "grafica",
        "grafico",
        "visualiza",
        "evolucion",
        "tendencia",
        "historial",
        "como voy",
        "he mejorado",
        "mis pagos por mes",
        "resumen de mis pagos",
        "que pague",
    ]

    consultas_pendientes = [
        "cuanto debo",
        "cuanto falta",
        "pendiente",
        "adeudo",
        "atras",
        "deuda",
    ]

    consultas_recomendacion = [
        "recomienda",
        "recomendacion",
        "que hago",
        "plan",
        "regulariz",
        "mejorar",
        "siguiente paso",
        "ayuda",
    ]

    if any(
        palabra in texto
        for palabra in consultas_grafica
    ):

        mostrar_grafica = True

        respuesta = (
            f"{base} "
            "En los 12 meses registrados se pagaron "
            f"**{peso(resumen['pagado'])}** de "
            f"**{peso(resumen['esperado'])}** "
            "programados "
            f"(**{resumen['porcentaje']:.1f}%**). "
            f"Hay **{resumen['incompletos']} meses** "
            "con cuotas incompletas.\n\n"
            "La gráfica compara los importes "
            "programados y registrados por mes.\n\n"
            "**Siguiente paso:** identifica los meses "
            "con mayor diferencia y revisa tus "
            "comprobantes.\n\n"
            + aviso
        )

    elif any(
        palabra in texto
        for palabra in consultas_pendientes
    ):

        respuesta = (
            f"{base} "
            "La diferencia no cubierta de las "
            "12 cuotas de práctica es "
            f"**{peso(resumen['pendiente'])}**.\n\n"
            "Los abonos anotados como simulación "
            f"suman **{peso(resumen['extra'])}**. "
            "Si se aplicaran íntegramente a "
            "esa diferencia, quedaría "
            f"**{peso(pendiente)}**.\n\n"
            "**Instrucciones:**\n"
            "1. Revisa los meses pendientes.\n"
            "2. Compara con tus comprobantes.\n"
            "3. Solicita el estado de cuenta "
            "actualizado al administrador "
            "de tu crédito.\n\n"
            + aviso
        )

    elif any(
        palabra in texto
        for palabra in consultas_recomendacion
    ):

        if pendiente <= 0.01:

            respuesta = (
                "**Tu siguiente paso:** "
                "en esta simulación no queda "
                "diferencia de cuotas históricas.\n\n"
                "Conserva tus comprobantes "
                "y verifica cualquier importe real "
                "con el administrador del crédito.\n\n"
                + aviso
            )

        else:

            propuesta = round(
                min(cuota * 0.2, pendiente),
                2,
            )

            meses = (
                math.ceil(pendiente / propuesta)
                if propuesta
                else 0
            )

            respuesta = (
                "**Plan orientativo para el historial "
                "de práctica**\n\n"
                "1. **Verifica:** la diferencia "
                "hipotética pendiente es "
                f"**{peso(pendiente)}**.\n\n"
                "2. **Reúne:** comprobantes, "
                "contrato y estado de cuenta.\n\n"
                "3. **Consulta:** pregunta por "
                "los requisitos y alternativas "
                "de regularización disponibles.\n\n"
                "4. **Simula:** un abono adicional "
                f"de **{peso(propuesta)}** mensual "
                "cubriría esa diferencia "
                f"en aproximadamente **{meses} meses**, "
                "solo si todo ese dinero se aplica "
                "al faltante y no aparecen nuevas "
                "cuotas, intereses ni recargos.\n\n"
                "5. **Confirma:** considera tus gastos "
                "esenciales y las condiciones reales "
                "antes de adoptar cualquier plan.\n\n"
                + aviso
            )

    elif any(
        palabra in texto
        for palabra in [
            "cuota",
            "mensualidad",
            "pago mensual",
        ]
    ):

        respuesta = (
            f"{base}\n\n"
            "Es una cifra de simulación, "
            "no una mensualidad oficial.\n\n"
            + aviso
        )

    else:
        return None, False

    return respuesta, mostrar_grafica


def sesion_valida():

    correo = st.session_state.get(
        "correo_sesion"
    )

    return (
        st.session_state.get(
            "entrada_activa"
        ) is True
        and isinstance(correo, str)
        and bool(correo.strip())
    )


if not sesion_valida():

    for clave in [
        "entrada_activa",
        "correo_sesion",
        "chat_demo",
        "chat_demo_cuenta",
        "consulta_rapida",
        "ia_demo",
        "hablar_demo",
    ]:
        st.session_state.pop(
            clave,
            None,
        )


if not sesion_valida():

    st.markdown(
        """
        <div class="hb-top">
            <b>🏠 HipotecaBot</b>
            <br>
            <small>
                Seguimiento de pagos ·
                Demostración académica
            </small>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.write(
        "Inicia sesión para consultar "
        "un historial ficticio y recibir "
        "instrucciones de seguimiento."
    )

    with st.form("login"):

        modo = st.radio(
            "Acceso",
            [
                "Iniciar sesión",
                "Crear cuenta",
            ],
            horizontal=True,
        )

        correo = st.text_input(
            "Correo electrónico",
            max_chars=254,
        )

        clave = st.text_input(
            "Contraseña",
            type="password",
            max_chars=128,
        )

        acepta = st.checkbox(
            "Entiendo que los pagos son sintéticos "
            "y que esta aplicación es una "
            "demostración, no un portal de "
            "pagos reales."
        )

        enviar = st.form_submit_button(
            "Entrar",
            use_container_width=True,
            type="primary",
        )

    if enviar:

        if not acepta:
            st.warning(
                "Confirma que comprendes "
                "el carácter demostrativo "
                "del historial."
            )

        elif modo == "Crear cuenta":

            resultado, mensaje = registrar(
                correo,
                clave,
                datetime.now(
                    timezone.utc
                ).isoformat(),
            )

            if resultado:

                correo_validado = (
                    correo.strip().lower()
                )

                st.session_state[
                    "correo_sesion"
                ] = correo_validado

                st.session_state[
                    "entrada_activa"
                ] = True

                st.session_state[
                    "chat_demo"
                ] = []

                st.session_state[
                    "chat_demo_cuenta"
                ] = clave_cuenta(
                    correo_validado
                )

                st.rerun()

            else:
                st.error(mensaje)

        elif verificar(correo, clave):

            correo_validado = (
                correo.strip().lower()
            )

            st.session_state[
                "correo_sesion"
            ] = correo_validado

            st.session_state[
                "entrada_activa"
            ] = True

            st.session_state[
                "chat_demo"
            ] = []

            st.session_state[
                "chat_demo_cuenta"
            ] = clave_cuenta(
                correo_validado
            )

            st.rerun()

        else:
            st.error(
                "Correo o contraseña incorrectos."
            )

    st.caption(
        "La cuenta de prueba se guarda en SQLite. "
        "En Streamlit Community Cloud, esos datos "
        "pueden perderse cuando la aplicación "
        "se reinicia o vuelve a desplegarse."
    )

    st.stop()


correo = st.session_state.get(
    "correo_sesion"
)

if not correo:

    st.error(
        "La sesión no está completa. "
        "Inicia sesión nuevamente."
    )

    st.stop()


identificador = clave_cuenta(
    correo
)

if (
    st.session_state.get(
        "chat_demo_cuenta"
    ) != identificador
):

    st.session_state[
        "chat_demo"
    ] = []

    st.session_state[
        "chat_demo_cuenta"
    ] = identificador


try:

    perfiles, movimientos = cargar_datos()

    perfil = perfil_para(
        correo,
        perfiles,
    )

    id_demo = str(
        perfil["ID de práctica"]
    )

    pagos = movimientos[
        movimientos["ID ficticio"]
        .astype(str) == id_demo
    ].copy()

    if pagos.empty:
        raise ValueError(
            "No hay pagos vinculados "
            "al expediente ficticio."
        )

    registros = abonos(
        identificador
    )

    resumen = calcular_resumen(
        pagos,
        registros,
    )

except Exception as error:

    st.error(
        "No se pudo abrir el historial "
        f"de ejemplo: {error}"
    )

    st.stop()


st.markdown(
    """
    <div class="hb-top">
        <b>🏠 HipotecaBot</b>
        <br>
        <small>
            ● Sesión activa ·
            Asistente de seguimiento ·
            Modo profundo
        </small>
    </div>
    """,
    unsafe_allow_html=True,
)

st.caption(
    f"Perfil de práctica: "
    f"{html.escape(id_demo)} · "
    f"Año {int(perfil['Año'])} · "
    "Datos sintéticos, no una cuenta real"
)


with st.sidebar:

    st.markdown(
        "### Mi sesión"
    )

    st.caption(
        "Cuenta de demostración activa"
    )

    st.write(
        "El historial ficticio se asigna "
        "automáticamente a esta cuenta."
    )

    with st.expander(
        "Registrar abono de prueba"
    ):

        st.caption(
            "No procesa pagos reales ni "
            "confirma abonos ante ninguna "
            "entidad financiera."
        )

        with st.form(
            "registrar_abono"
        ):

            valor = st.number_input(
                "Monto hipotético (MXN)",
                min_value=1.0,
                max_value=1_000_000.0,
                value=500.0,
                step=100.0,
            )

            guardar = (
                st.form_submit_button(
                    "Guardar simulación"
                )
            )

        if guardar:

            registrar_abono(
                identificador,
                valor,
            )

            st.success(
                "Abono hipotético registrado "
                "en esta instalación."
            )

            st.rerun()

    if st.button(
        "Borrar mi chat de esta sesión"
    ):

        st.session_state[
            "chat_demo"
        ] = []

        st.rerun()

    if st.button(
        "Cerrar sesión"
    ):

        for clave in list(
            st.session_state
        ):
            del st.session_state[clave]

        st.rerun()


columna1, columna2, columna3 = (
    st.columns(3)
)

with columna1:

    st.metric(
        "Cuota de ejemplo",
        f"${float(perfil['Cuota programada']):,.0f}",
    )

with columna2:

    st.metric(
        "Pagado en 12 meses",
        f"${resumen['pagado']:,.0f}",
    )

with columna3:

    st.metric(
        "Faltante simulado",
        f"${resumen['pendiente_hipotetico']:,.0f}",
    )


st.caption(
    "El faltante no es el saldo de un crédito. "
    "Los abonos de prueba no modifican "
    "el Excel ni acreditan pagos reales."
)


st.session_state.setdefault(
    "chat_demo",
    [],
)


if not st.session_state["chat_demo"]:

    with st.chat_message(
        "assistant",
        avatar="🏠",
    ):

        st.markdown(
            "¡Hola! Ya tengo cargado "
            "**tu historial de práctica**. "
            "Puedo decirte cuánto aparece "
            "pagado, mostrar la evolución "
            "mensual y sugerir próximos pasos "
            "concretos. ¿Qué te gustaría revisar?"
        )


for indice, mensaje in enumerate(
    st.session_state["chat_demo"]
):

    with st.chat_message(
        mensaje["role"],
        avatar=(
            "🏠"
            if mensaje["role"] == "assistant"
            else "👤"
        ),
    ):

        st.markdown(
            mensaje["content"]
        )

        if mensaje.get("grafica"):

            st.plotly_chart(
                grafica(
                    resumen["tabla"]
                ),
                use_container_width=True,
                config={
                    "displayModeBar": False,
                },
                key=f"grafica_{indice}",
            )


with st.expander(
    "Cómo funciona · Privacidad y voz",
    expanded=False,
):

    st.markdown(
        "**Los datos del Excel son sintéticos.** "
        "La cuenta sirve para abrir siempre "
        "el mismo historial de práctica "
        "en esta instalación.\n\n"
        "El chat se conserva durante la sesión "
        "del navegador. Los abonos de prueba "
        "se guardan en SQLite local, que no "
        "garantiza persistencia en Streamlit "
        "Community Cloud.\n\n"
        "**IA externa:** cuando se activa, "
        "se envía una síntesis de los importes "
        "del ejemplo, sin el correo ni el "
        "identificador ficticio.\n\n"
        "No escribas contraseñas, documentos "
        "personales ni información bancaria real."
    )

    hablar = st.toggle(
        "Escuchar respuestas con Fish Audio",
        value=False,
        key="hablar_demo",
    )

    usar_ia = st.toggle(
        "Consultar NVIDIA para preguntas abiertas",
        value=False,
        key="ia_demo",
        disabled=(
            proveedor_disponible() != "NVIDIA"
        ),
    )

    if proveedor_disponible() != "NVIDIA":

        st.caption(
            "NVIDIA está desactivado. "
            "Configura NVIDIA_API_KEY "
            "en Streamlit Secrets."
        )


if not st.session_state["chat_demo"]:

    columna1, columna2, columna3 = (
        st.columns(3)
    )

    with columna1:

        if st.button(
            "¿Cómo voy?",
            use_container_width=True,
        ):

            st.session_state[
                "consulta_rapida"
            ] = "¿Cómo voy con mis pagos?"

    with columna2:

        if st.button(
            "Ver gráfica",
            use_container_width=True,
        ):

            st.session_state[
                "consulta_rapida"
            ] = (
                "Muéstrame la gráfica "
                "de mis pagos"
            )

    with columna3:

        if st.button(
            "¿Qué hago ahora?",
            use_container_width=True,
        ):

            st.session_state[
                "consulta_rapida"
            ] = (
                "¿Qué hago para mejorar "
                "mis pagos?"
            )


pregunta = st.chat_input(
    "Pregunta por tus pagos, tu avance "
    "o tus próximos pasos…"
)

pregunta = (
    pregunta
    or st.session_state.pop(
        "consulta_rapida",
        None,
    )
)


if pregunta and pregunta.strip():

    pregunta = (
        pregunta.strip()[:900]
    )

    st.session_state[
        "chat_demo"
    ].append(
        {
            "role": "user",
            "content": pregunta,
        }
    )

    respuesta_local, mostrar_grafica = (
        respuesta_basada_en_pagos(
            pregunta,
            perfil,
            resumen,
        )
    )

    with st.chat_message(
        "user",
        avatar="👤",
    ):

        st.markdown(
            pregunta
        )

    with st.chat_message(
        "assistant",
        avatar="🏠",
    ):

        if respuesta_local:

            respuesta = respuesta_local

            st.markdown(
                respuesta
            )

        elif (
            st.session_state.get("ia_demo")
            and proveedor_disponible() == "NVIDIA"
        ):

            contexto = (
                "Contexto estrictamente sintético: "
                "cuota de ejemplo "
                f"{float(perfil['Cuota programada']):.2f} MXN; "
                "programado en 12 meses "
                f"{resumen['esperado']:.2f} MXN; "
                "pagado "
                f"{resumen['pagado']:.2f} MXN; "
                "faltante histórico tras "
                "abonos hipotéticos "
                f"{resumen['pendiente_hipotetico']:.2f} MXN.\n\n"
                "No hay tasas, contratos ni "
                "situación económica reales.\n\n"
                "Responde en español claro, "
                "de forma breve y con "
                "instrucciones concretas.\n\n"
                "Habla de los créditos "
                "hipotecarios de forma general. "
                "No menciones instituciones "
                "específicas ni atribuyas "
                "políticas oficiales.\n\n"
                "Distingue siempre los datos "
                "hipotéticos de los reales.\n\n"
                "No afirmes que conoces un "
                "saldo oficial.\n\n"
                "Pregunta: "
                + pregunta
            )

            try:

                with st.spinner(
                    "Preparando orientación…"
                ):

                    respuesta = texto_neutro(
                        "".join(
                            responder_ia_stream(
                                contexto,
                                modo="Profundo",
                            )
                        )
                    )

                if not respuesta.strip():

                    raise ValueError(
                        "Respuesta sin contenido"
                    )

                st.markdown(
                    respuesta
                )

                st.caption(
                    "Respuesta de NVIDIA basada "
                    "en datos de prueba. "
                    "Confirma cualquier condición "
                    "real con el administrador "
                    "de tu crédito."
                )

            except Exception as error:

                st.warning(
                    "La IA externa no pudo "
                    "responder: "
                    + diagnostico_seguro(
                        error
                    )
                )

                respuesta = (
                    "Puedo ayudarte a revisar "
                    "tu historial de ejemplo. "
                    "Prueba con «¿cómo voy?», "
                    "«muéstrame la gráfica» "
                    "o «¿qué hago para mejorar "
                    "mis pagos?»."
                )

                st.markdown(
                    respuesta
                )

        else:

            respuesta = (
                "Con tu historial de ejemplo "
                "puedo mostrar importes, "
                "evolución y pasos concretos.\n\n"
                "Puedes preguntar:\n\n"
                "- ¿Cómo voy con mis pagos?\n"
                "- ¿Cuánto me falta?\n"
                "- ¿Qué hago ahora?\n\n"
                "Para consultas generales "
                "más complejas, puedes activar "
                "NVIDIA en las opciones."
            )

            st.markdown(
                respuesta
            )

        if mostrar_grafica:

            st.plotly_chart(
                grafica(
                    resumen["tabla"]
                ),
                use_container_width=True,
                config={
                    "displayModeBar": False,
                },
            )

        if st.session_state.get(
            "hablar_demo"
        ):

            try:

                from fish_voice import (
                    generar_voz_fish,
                )

                texto_voz = re.sub(
                    r"[`*_#>\[\]]",
                    "",
                    respuesta,
                )[:1800]

                audio = generar_voz_fish(
                    texto_voz
                )

                st.audio(
                    audio,
                    format="audio/mp3",
                )

            except Exception:

                st.caption(
                    "No se pudo generar el audio; "
                    "la respuesta escrita está "
                    "disponible."
                )

    st.session_state[
        "chat_demo"
    ].append(
        {
            "role": "assistant",
            "content": respuesta,
            "grafica": mostrar_grafica,
        }
    )
