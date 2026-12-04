
"""HipotecaBot · Demostración de seguimiento hipotecario."""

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

# Conservamos el nombre original del Excel para evitar
# errores al cargar los datos y generar las gráficas.
EXCEL = ROOT / "datos" / "INVI_datos_2020_2021_2023.xlsx"
BD = ROOT / "datos" / "seguimiento_demo.sqlite3"

MES = [
    "Enero", "Febrero", "Marzo", "Abril",
    "Mayo", "Junio", "Julio", "Agosto",
    "Septiembre", "Octubre", "Noviembre", "Diciembre",
]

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

    .hb-card {
        background: white;
        border: 1px solid #d7ded9;
        border-radius: 16px;
        padding: 15px 18px;
        margin: 10px 0;
    }

    .hb-stat {
        font-size: 1.25rem;
        font-weight: 760;
        color: #075e54;
    }

    .hb-hint {
        font-size: .88rem;
        color: #58665f;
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

    @media (max-width: 700px) {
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


def neutralizar_texto(texto):
    """
    Evita mencionar instituciones específicas
    al mostrar las respuestas del chatbot.

    No modifica las cifras ni los datos empleados
    para las gráficas.
    """
    texto = str(texto or "")

    acronimo = "IN" + "VI"

    texto = re.sub(
        r"\b" + acronimo + r"\b",
        "la entidad que administra tu crédito",
        texto,
        flags=re.IGNORECASE,
    )

    texto = re.sub(
        r"\bInstituto de Vivienda(?: de la Ciudad de M[eé]xico)?\b",
        "la entidad que administra tu crédito",
        texto,
        flags=re.IGNORECASE,
    )

    return texto


def filtrar_stream(fragmentos):
    """
    Procesa las respuestas progresivas de NVIDIA
    evitando que se muestren referencias institucionales.
    """
    pendiente = ""

    for parte in fragmentos:
        if parte is None:
            continue

        pendiente += str(parte)

        if len(pendiente) > 220:
            corte = pendiente.rfind(
                " ",
                0,
                len(pendiente) - 130,
            )

            if corte > 0:
                yield neutralizar_texto(
                    pendiente[:corte + 1]
                )
                pendiente = pendiente[corte + 1:]

    if pendiente:
        yield neutralizar_texto(pendiente)


def limpiar(texto):
    normalizado = unicodedata.normalize(
        "NFKD",
        str(texto).lower(),
    )

    return "".join(
        caracter
        for caracter in normalizado
        if not unicodedata.combining(caracter)
    )


@st.cache_data(show_spinner=False)
def cargar_datos():

    if not EXCEL.exists():
        raise FileNotFoundError(
            "No se encontró el archivo de historiales "
            "de ejemplo en la carpeta datos."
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

    validaciones = (
        (
            expedientes,
            [
                "ID de práctica",
                "Cuota programada",
                "Tipo de dato",
            ],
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
    )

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

    if (
        expedientes.empty
        or pagos.empty
        or (
            pagos[["Esperado MXN", "Pagado MXN"]] < 0
        ).any().any()
    ):
        raise ValueError(
            "Los historiales de práctica no son válidos."
        )

    expedientes = expedientes.sort_values(
        "ID de práctica"
    ).reset_index(drop=True)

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

    tabla = pagos.copy().sort_values("Mes #")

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
            name="Pago registrado en el ejemplo",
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
        "Estos importes son **sintéticos** "
        "y no representan saldos ni pagos reales."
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
            "con cuotas incompletas. "
            "La gráfica compara el importe "
            "programado y el registrado mes a mes.\n\n"
            "**Siguiente paso:** identifica los meses "
            "con mayor diferencia y consulta tus "
            "comprobantes antes de hacer un plan real.\n\n"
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
            "Los abonos que anotaste como simulación "
            f"suman **{peso(resumen['extra'])}**. "
            "Si se aplicaran íntegramente a "
            "esa diferencia, quedaría "
            f"**{peso(pendiente)}**.\n\n"
            "**Instrucciones:**\n"
            "1. Revisa los meses pendientes.\n"
            "2. Compara con tus comprobantes.\n"
            "3. Solicita a la entidad que administra "
            "tu crédito un estado de cuenta "
            "actualizado y las opciones disponibles.\n\n"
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
                "Conserva los comprobantes "
                "y verifica el estado real con "
                "la entidad que administra tu crédito.\n\n"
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
                "**Plan orientativo para este "
                "historial de práctica**\n\n"
                "1. **Verifica:** hay una diferencia "
                "hipotética de "
                f"**{peso(pendiente)}** "
                "en las cuotas del periodo.\n"
                "2. **Reúne:** comprobantes, "
                "contrato y estado de cuenta actualizado.\n"
                "3. **Consulta:** pregunta a la entidad "
                "administradora por requisitos y opciones "
                "formales de regularización.\n"
                "4. **Simula:** un abono adicional de "
                f"**{peso(propuesta)}** mensual cubriría "
                "esa diferencia "
                f"en unos **{meses} meses**, "
                "**solo si** cada peso se aplica "
                "al faltante y no aparecen nuevas "
                "cuotas, intereses ni recargos.\n"
                "5. **Confirma:** no adoptes este plan "
                "sin revisar tus gastos esenciales "
                "y condiciones reales.\n\n"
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
            f"{base} "
            "Es solo una cifra de simulación, "
            "no tu mensualidad oficial.\n\n"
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


# Validación de sesión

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


# Inicio de sesión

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
            "y que esta aplicación no es un portal "
            "oficial de pagos."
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

            respuesta = (
                "Con tu historial de ejemplo "
                "puedo mostrar importes, "
                "evolución y pasos concretos.\n\n"
                "Puedes preguntar:\n"
                "- ¿Cómo voy con mis pagos?\n"
                "- ¿Cuánto me falta?\n"
                "- ¿Qué hago ahora?\n\n"
                "Para consultas generales más "
                "complejas, puedes activar "
                "NVIDIA en las opciones."
            )

            st.markdown(
                respuesta
            )

        # Mostrar la gráfica dentro del chat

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

        # Reproducir la respuesta con Fish Audio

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
                    "la respuesta escrita "
                    "está disponible."
                )

    # Guardar la respuesta en el historial

    st.session_state[
        "chat_demo"
    ].append(
        {
            "role": "assistant",
            "content": respuesta,
            "grafica": mostrar_grafica,
        }
    )


        
