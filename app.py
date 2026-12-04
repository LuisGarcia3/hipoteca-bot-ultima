"""HipotecaBot · demostración de seguimiento de pagos hipotecarios.
Los expedientes son sintéticos; no representan cuentas ni pagos reales.
"""
from __future__ import annotations

import hashlib
import html
import io
import wave
import math
import re
import sqlite3
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import speech_recognition as sr

from acceso_local import registrar, verificar
from ia_proveedores import proveedor_disponible, responder_ia_stream, diagnostico_seguro

ROOT = Path(__file__).resolve().parent
EXCEL = ROOT / 'datos' / 'INVI_datos_2020_2021_2023.xlsx'
BD = ROOT / 'datos' / 'seguimiento_demo.sqlite3'
MES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']

st.set_page_config(page_title='HipotecaBot · Mi seguimiento', page_icon='🏠', layout='centered', initial_sidebar_state='collapsed')
st.markdown('''<style>
.stApp{background:#e9e8e3;color:#152f29}
.block-container{max-width:850px;padding-top:1rem!important;padding-bottom:145px!important}
header[data-testid="stHeader"]{background:transparent}
.hb-top{background:#075e54;color:white;padding:17px 20px;border-radius:17px 17px 8px 8px;margin:0 0 16px;box-shadow:0 4px 18px #0001}
.hb-top b{font-size:1.22rem;color:white}.hb-top small{color:#d0f7e9}
.hb-card{background:white;border:1px solid #d7ded9;border-radius:16px;padding:15px 18px;margin:10px 0}
.hb-stat{font-size:1.25rem;font-weight:760;color:#075e54}
.hb-hint{font-size:.88rem;color:#58665f}
[data-testid="stChatMessage"]{background:transparent!important;border:0!important;padding:.45rem .2rem!important}
[data-testid="stChatMessageContent"]{background:#fff;border-radius:17px 17px 17px 5px;padding:11px 15px;border:1px solid #d5ded8;box-shadow:0 3px 11px #00000008}
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]){flex-direction:row-reverse!important}
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) [data-testid="stChatMessageContent"]{background:#dcf8c6;border-radius:17px 17px 5px 17px}
[data-testid="stChatInput"]{position:fixed!important;bottom:12px!important;left:50%!important;transform:translateX(-50%)!important;width:min(850px,calc(100vw - 24px))!important;z-index:999!important;background:#f2f5f1!important;padding:10px!important;border-radius:25px!important;box-shadow:0 6px 24px #0002}
[data-testid="stChatInput"]>div{background:white!important;border-radius:17px!important}
[data-testid="stChatInput"] textarea{font-size:1rem!important}
[data-testid="stAlert"]{border-radius:13px}
@media(max-width:700px){.block-container{padding-left:.75rem!important;padding-right:.75rem!important}}
</style>''', unsafe_allow_html=True)


def peso(x):
    return f'${float(x):,.2f} MXN'


def neutralizar_texto(texto):
    """Evita mencionar una institución específica al mostrar textos del bot.

    No modifica las cifras ni las fuentes de datos utilizadas para las gráficas.
    """
    texto = str(texto or '')
    # Se arma el acrónimo en tiempo de ejecución para evitar referencias textuales
    # al nombre original en los mensajes e instrucciones de la aplicación.
    acronimo = 'IN' + 'VI'
    texto = re.sub(
        r'\b' + acronimo + r'\b',
        'la entidad que administra tu crédito',
        texto, flags=re.IGNORECASE,
    )
    texto = re.sub(
        r'\bInstituto de Vivienda(?: de la Ciudad de M[eé]xico)?\b',
        'la entidad que administra tu crédito',
        texto, flags=re.IGNORECASE,
    )
    return texto


def transcribir_nota_voz(datos_audio: bytes) -> str:
    """Transcribe una nota WAV con reconocimiento remoto, previo consentimiento."""
    if len(datos_audio) > 8 * 1024 * 1024:
        raise ValueError('La nota de voz excede el límite de 8 MB.')
    try:
        with wave.open(io.BytesIO(datos_audio), 'rb') as audio_wav:
            segundos = audio_wav.getnframes() / max(audio_wav.getframerate(), 1)
        if segundos > 60:
            raise ValueError('Graba una nota de voz de máximo 60 segundos.')
    except wave.Error as exc:
        raise ValueError('El audio no tiene un formato WAV válido.') from exc

    reconocedor = sr.Recognizer()
    reconocedor.operation_timeout = 25
    with sr.AudioFile(io.BytesIO(datos_audio)) as fuente:
        grabacion = reconocedor.record(fuente)
    try:
        texto = reconocedor.recognize_google(grabacion, language='es-MX')
    except sr.UnknownValueError as exc:
        raise ValueError('No se entendió la grabación. Intenta hablar más cerca del micrófono.') from exc
    except sr.RequestError as exc:
        raise ValueError('El servicio de transcripción no está disponible. Escribe tu consulta.') from exc
    return str(texto or '').strip()


def filtrar_stream(fragmentos):
    """Filtra nombres en respuestas progresivas, incluso si llegan por partes."""
    pendiente = ''
    for parte in fragmentos:
        if parte is None:
            continue
        pendiente += str(parte)
        # Conserva un margen para no cortar un nombre entre dos fragmentos.
        if len(pendiente) > 220:
            corte = pendiente.rfind(' ', 0, len(pendiente) - 130)
            if corte > 0:
                yield neutralizar_texto(pendiente[:corte + 1])
                pendiente = pendiente[corte + 1:]
    if pendiente:
        yield neutralizar_texto(pendiente)


def limpiar(s):
    n = unicodedata.normalize('NFKD', str(s).lower())
    return ''.join(ch for ch in n if not unicodedata.combining(ch))


@st.cache_data(show_spinner=False)
def cargar_datos():
    if not EXCEL.exists():
        raise FileNotFoundError('No se encontró el archivo de historiales de ejemplo en la carpeta datos.')
    with EXCEL.open('rb') as f:
        b=f.read()
    expedientes = pd.read_excel(io.BytesIO(b),sheet_name='CONSULTA CREDITOS',header=4).dropna(how='all')
    pagos = pd.read_excel(io.BytesIO(b),sheet_name='SIM PAGOS',header=4).dropna(how='all')
    expedientes.columns=expedientes.columns.astype(str).str.strip()
    pagos.columns=pagos.columns.astype(str).str.strip()
    for df, cols in ((expedientes,['ID de práctica','Cuota programada','Tipo de dato']),
                     (pagos,['ID ficticio','Mes #','Mes','Esperado MXN','Pagado MXN'])):
        missing=set(cols)-set(df.columns)
        if missing:
            raise ValueError('Excel incompleto: '+', '.join(sorted(missing)))
    expedientes=expedientes[expedientes['Tipo de dato'].astype(str).str.upper()=='SINTÉTICO'].copy()
    for col in ['Cuota programada']:
        expedientes[col]=pd.to_numeric(expedientes[col],errors='raise')
    for col in ['Mes #','Esperado MXN','Pagado MXN']:
        pagos[col]=pd.to_numeric(pagos[col],errors='raise')
    if expedientes.empty or pagos.empty or (pagos[['Esperado MXN','Pagado MXN']]<0).any().any():
        raise ValueError('Los historiales de práctica no son válidos.')
    return expedientes.sort_values('ID de práctica').reset_index(drop=True),pagos


def conectar_demo():
    BD.parent.mkdir(exist_ok=True,parents=True)
    con=sqlite3.connect(BD,timeout=10)
    con.execute('''CREATE TABLE IF NOT EXISTS abonos_demo(
      id INTEGER PRIMARY KEY AUTOINCREMENT, cuenta TEXT NOT NULL,
      fecha TEXT NOT NULL, importe REAL NOT NULL CHECK(importe>0))''')
    return con


def clave_cuenta(correo):
    # Separación entre cuentas. Los datos a los que se vincula son ficticios.
    if not isinstance(correo, str) or not correo.strip():
        return None
    return hashlib.sha256(correo.strip().lower().encode('utf-8')).hexdigest()


def abonos(cuenta):
    with conectar_demo() as db:
        return pd.read_sql_query('SELECT fecha,importe FROM abonos_demo WHERE cuenta=? ORDER BY id',db,params=(cuenta,))


def registrar_abono(cuenta,importe):
    if not (0<float(importe)<=1_000_000):
        raise ValueError('Importe fuera del rango permitido.')
    with conectar_demo() as db:
        db.execute('INSERT INTO abonos_demo(cuenta,fecha,importe) VALUES(?,?,?)',
                   (cuenta,datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC'),round(float(importe),2)))


def perfil_para(correo, expedientes):
    # La misma cuenta recibe el mismo expediente sintético en cada sesión.
    n=int(clave_cuenta(correo),16)%len(expedientes)
    return expedientes.iloc[n]


def calcular_resumen(pagos, demo):
    p=pagos.copy().sort_values('Mes #')
    p['faltante']=(p['Esperado MXN']-p['Pagado MXN']).clip(lower=0)
    esperado=float(p['Esperado MXN'].sum())
    pagado=float(p['Pagado MXN'].sum())
    pendiente=float(p['faltante'].sum())
    adicional=float(demo['importe'].sum()) if not demo.empty else 0.
    # Son abonos hipotéticos; no se aplican a meses concretos ni a intereses.
    return dict(esperado=esperado,pagado=pagado,pendiente=pendiente,
                extra=adicional,pendiente_hipotetico=max(0.,pendiente-adicional),
                incompletos=int((p['faltante']>.01).sum()),
                sin_pago=int((p['Pagado MXN']<.01).sum()),
                porcentaje=100*pagado/esperado if esperado else 0.,tabla=p)


def grafica(p):
    fig=go.Figure()
    fig.add_trace(go.Bar(x=p['Mes'],y=p['Esperado MXN'],name='Cuota programada',marker_color='#c0d5cd'))
    fig.add_trace(go.Bar(x=p['Mes'],y=p['Pagado MXN'],name='Pago registrado en el ejemplo',marker_color='#088b71'))
    fig.update_layout(barmode='group',height=310,margin=dict(l=12,r=12,t=20,b=12),
                      legend=dict(orientation='h',y=1.16),xaxis_title=None,yaxis_title='MXN',
                      xaxis=dict(tickangle=-40),paper_bgcolor='#fff',plot_bgcolor='#fff')
    return fig


def respuesta_basada_en_pagos(q, perfil, r):
    t=limpiar(q)
    cuota=float(perfil['Cuota programada'])
    pendiente=r['pendiente_hipotetico']
    base=f'En tu **historial de ejemplo**, la cuota programada es **{peso(cuota)}**.'
    aviso='Estos importes son **sintéticos** y no representan saldos ni pagos reales.'
    mostrar=False
    if any(x in t for x in ['grafica','grafico','visualiza','evolucion','tendencia','historial','como voy','he mejorado','mis pagos por mes','resumen de mis pagos','que pague']):
        mostrar=True
        texto=(f'{base} En los 12 meses registrados se pagaron **{peso(r["pagado"])}** de '
               f'**{peso(r["esperado"])}** programados (**{r["porcentaje"]:.1f}%**). '
               f'Hay **{r["incompletos"]} meses** con cuotas incompletas. '
               f'La gráfica compara el importe programado y el registrado mes a mes.\n\n'
               '**Siguiente paso:** identifica los meses con mayor diferencia y consulta tus comprobantes antes de hacer un plan real.\n\n'+aviso)
    elif any(x in t for x in ['cuanto debo','cuanto falta','pendiente','adeudo','atras','deuda']):
        texto=(f'{base} La diferencia no cubierta de las 12 cuotas de práctica es **{peso(r["pendiente"])}**. '
               f'Los abonos que anotaste como simulación suman **{peso(r["extra"])}**; '
               f'si se aplicaran íntegramente a esa diferencia, quedaría **{peso(pendiente)}**.\n\n'
               '**Instrucciones:** 1) Revisa los meses pendientes. 2) Compara con tus comprobantes. '
               '3) Solicita a la entidad que administra tu crédito un estado de cuenta actualizado y las opciones disponibles.\n\n'+aviso)
    elif any(x in t for x in ['recomienda','recomendacion','que hago','plan','regulariz','mejorar','siguiente paso','ayuda']):
        if pendiente<=.01:
            texto=('**Tu siguiente paso:** en esta simulación no queda diferencia de cuotas históricas. '
                   'Conserva los comprobantes y verifica el estado real con la entidad que administra tu crédito.\n\n'+aviso)
        else:
            propuesta=round(min(cuota*.2,pendiente),2)
            meses=math.ceil(pendiente/propuesta) if propuesta else 0
            texto=(f'**Plan orientativo para este historial de práctica**\n\n'
                   f'1. **Verifica:** hay una diferencia hipotética de **{peso(pendiente)}** en las cuotas del periodo.\n'
                   '2. **Reúne:** comprobantes, contrato y estado de cuenta actualizado.\n'
                   '3. **Consulta:** pregunta a la entidad administradora por requisitos y opciones formales de regularización.\n'
                   f'4. **Simula:** un abono adicional de **{peso(propuesta)}** mensual cubriría esa diferencia '
                   f'en unos **{meses} meses**, **solo si** cada peso se aplica al faltante y no aparecen nuevas cuotas, '
                   'intereses ni recargos.\n'
                   '5. **Confirma:** no adoptes este plan sin revisar tus gastos esenciales y condiciones reales.\n\n'+aviso)
    elif any(x in t for x in ['cuota','mensualidad','pago mensual']):
        texto=f'{base} Es solo una cifra de simulación, no tu mensualidad oficial.\n\n{aviso}'
    else:
        return None,False
    return texto,mostrar


# Identidad de DEMOSTRACIÓN. No hay vínculo con identidad de acreditados reales.
# Una pestaña puede conservar claves de una versión anterior de Streamlit.
# Nunca confiamos en el indicador de sesión si falta el correo autenticado.
def sesion_valida():
    correo = st.session_state.get('correo_sesion')
    return (st.session_state.get('entrada_activa') is True
            and isinstance(correo, str)
            and bool(correo.strip()))

if not sesion_valida():
    # Eliminar el estado de acceso inconsistente y cualquier chat antiguo.
    for clave in ('entrada_activa', 'correo_sesion', 'chat_demo',
                  'chat_demo_cuenta', 'consulta_rapida', 'ia_demo', 'hablar_demo', 'permitir_transcripcion'):
        st.session_state.pop(clave, None)

if not sesion_valida():
    st.markdown('<div class="hb-top"><b>🏠 HipotecaBot</b><br><small>Seguimiento de pagos · Demostración académica</small></div>',unsafe_allow_html=True)
    st.write('Inicia sesión para consultar un historial ficticio y recibir instrucciones de seguimiento.')
    with st.form('login'):
        modo=st.radio('Acceso',['Iniciar sesión','Crear cuenta'],horizontal=True)
        correo=st.text_input('Correo electrónico',max_chars=254)
        clave=st.text_input('Contraseña',type='password',max_chars=128)
        acepta=st.checkbox('Entiendo que los pagos son sintéticos y que esta aplicación no es un portal oficial de pagos.')
        enviar=st.form_submit_button('Entrar',use_container_width=True,type='primary')
    if enviar:
        if not acepta:
            st.warning('Confirma que comprendes el carácter demostrativo del historial.')
        elif modo=='Crear cuenta':
            ok,msj=registrar(correo,clave,datetime.now(timezone.utc).isoformat())
            if ok:
                st.session_state.correo_sesion=correo.strip().lower()
                st.session_state.entrada_activa=True
                st.session_state.chat_demo=[]
                st.session_state.chat_demo_cuenta=clave_cuenta(st.session_state.correo_sesion)
                st.rerun()
            else:st.error(msj)
        elif verificar(correo,clave):
            st.session_state.correo_sesion=correo.strip().lower()
            st.session_state.entrada_activa=True
            st.session_state.chat_demo=[]
            st.session_state.chat_demo_cuenta=clave_cuenta(st.session_state.correo_sesion)
            st.rerun()
        else:st.error('Correo o contraseña incorrectos.')
    st.caption('La cuenta de prueba se guarda en SQLite. En Streamlit Community Cloud estos datos pueden reiniciarse al reiniciar o volver a desplegar la app.')
    st.stop()

# La sesión se validó antes de acceder al correo (evita KeyError).
correo=st.session_state.get('correo_sesion')
if not correo:
    st.error('La sesión no está completa. Inicia sesión nuevamente.')
    st.stop()
identificador=clave_cuenta(correo)
# Aislar el historial del chat por cuenta incluso si Streamlit conserva el estado.
if st.session_state.get('chat_demo_cuenta') != identificador:
    st.session_state['chat_demo'] = []
    st.session_state['chat_demo_cuenta'] = identificador
try:
    perfiles,movimientos=cargar_datos()
    perfil=perfil_para(correo,perfiles)
    id_demo=str(perfil['ID de práctica'])
    pagos=movimientos[movimientos['ID ficticio'].astype(str)==id_demo].copy()
    if pagos.empty:raise ValueError('No hay pagos vinculados al expediente ficticio.')
    regs=abonos(identificador)
    resumen=calcular_resumen(pagos,regs)
except Exception as e:
    st.error(f'No se pudo abrir el historial de ejemplo: {e}')
    st.stop()

st.markdown('<div class="hb-top"><b>🏠 HipotecaBot</b><br><small>● Sesión activa · Asistente de seguimiento · Modo profundo</small></div>',unsafe_allow_html=True)
st.caption(f'Perfil de práctica: {html.escape(id_demo)} · Año {int(perfil["Año"])} · Datos sintéticos, no una cuenta real')

with st.sidebar:
    st.markdown('### Mi sesión')
    st.caption('Cuenta de demostración activa')
    st.write('El historial de práctica se asigna automáticamente y no puede consultarse el de otra cuenta desde el chat.')
    with st.expander('Registrar abono de prueba'):
        st.caption('No procesa pagos reales ni confirma abonos ante ninguna entidad financiera.')
        with st.form('registrar_abono'):
            valor=st.number_input('Monto hipotético (MXN)',min_value=1.,max_value=1_000_000.,value=500.,step=100.)
            guardar=st.form_submit_button('Guardar simulación')
        if guardar:
            registrar_abono(identificador,valor)
            st.success('Abono hipotético registrado en esta instalación.')
            st.rerun()
    if st.button('Borrar mi chat de esta sesión'):
        st.session_state.chat_demo=[]
        st.rerun()
    if st.button('Cerrar sesión'):
        for k in list(st.session_state):
            del st.session_state[k]
        st.rerun()

col1,col2,col3=st.columns(3)
with col1:st.metric('Cuota de ejemplo',f'${float(perfil["Cuota programada"]):,.0f}')
with col2:st.metric('Pagado en 12 meses',f'${resumen["pagado"]:,.0f}')
with col3:st.metric('Faltante simulado',f'${resumen["pendiente_hipotetico"]:,.0f}')
st.caption('El faltante no es el saldo de un crédito. Los abonos de prueba no modifican el Excel ni acreditan pagos reales.')

if not isinstance(st.session_state.get('chat_demo'), list):
    st.session_state['chat_demo'] = []
if not st.session_state['chat_demo']:
    with st.chat_message('assistant',avatar='🏠'):
        st.markdown('¡Hola! Ya tengo cargado **tu historial de práctica**. Puedo decirte cuánto aparece pagado, '
                    'mostrar la evolución mensual y sugerir próximos pasos concretos. ¿Qué te gustaría revisar?')

for i,msg in enumerate(st.session_state.chat_demo):
    with st.chat_message(msg['role'],avatar='🏠' if msg['role']=='assistant' else '👤'):
        st.markdown(neutralizar_texto(msg['content']))
        if msg['role'] == 'user' and msg.get('audio_bytes'):
            st.audio(msg['audio_bytes'], format='audio/wav')
        if msg.get('grafica'):
            st.plotly_chart(grafica(resumen['tabla']),use_container_width=True,config={'displayModeBar':False},key=f'g{i}')

with st.expander('Cómo funciona · Privacidad y voz',expanded=False):
    st.markdown('**Los datos del Excel son sintéticos.** La cuenta sirve para abrir siempre el mismo historial de práctica '
                'en esta instalación. El chat se recuerda durante la sesión del navegador y los abonos de prueba se guardan '
                'en SQLite local, que no garantiza persistencia en Streamlit Community Cloud.\n\n'
                '**IA externa:** puede activarse abajo; solo se envía una síntesis de cifras del ejemplo, nunca el correo ni '
                'el identificador ficticio. El texto que escribas en una consulta abierta puede enviarse al proveedor. No escribas datos bancarios, contraseñas ni documentos reales.')
    st.toggle(
        '🎙️ Permitir enviar notas de voz (transcripción externa)',
        value=False,
        key='permitir_transcripcion',
        help='Al enviar una nota, el audio se transcribe mediante el servicio de reconocimiento de voz de Google. No grabes datos bancarios ni personales reales.',
    )
    st.caption('Las notas de voz se transcriben en español; el audio se mantiene solo en la sesión de la demo. Fish Audio reproduce la respuesta del bot, pero no transcribe tus mensajes.')
    hablar=st.toggle('Escuchar respuestas con Fish Audio (opcional)',value=False,key='hablar_demo')
    usar_ia=st.toggle('Consultar NVIDIA para preguntas abiertas (opcional)',value=False,key='ia_demo',
                      disabled=proveedor_disponible()!='NVIDIA')
    if proveedor_disponible()!='NVIDIA':st.caption('NVIDIA está desactivado. Configura NVIDIA_API_KEY en Streamlit Secrets.')

# Algunas preguntas cortas como ejemplos, sin apartados ni dashboards adicionales.
if not st.session_state.chat_demo:
    c1,c2,c3=st.columns(3)
    with c1:
        if st.button('¿Cómo voy?',use_container_width=True):st.session_state.consulta_rapida='¿Cómo voy con mis pagos?'
    with c2:
        if st.button('Ver gráfica',use_container_width=True):st.session_state.consulta_rapida='Muéstrame la gráfica de mis pagos'
    with c3:
        if st.button('¿Qué hago ahora?',use_container_width=True):st.session_state.consulta_rapida='¿Qué hago para mejorar mis pagos?'

# Streamlit 1.52+ muestra el micrófono en la misma barra del chat.
entrada_chat = st.chat_input(
    'Escribe o graba tu pregunta sobre tus pagos…',
    accept_audio=bool(st.session_state.get('permitir_transcripcion', False)),
    audio_sample_rate=16000,
)
pregunta = ''
audio_bytes = None
texto_mostrado = ''

if isinstance(entrada_chat, str):
    pregunta = entrada_chat.strip()
elif entrada_chat is not None:
    pregunta = str(getattr(entrada_chat, 'text', '') or '').strip()
    audio_adjunto = getattr(entrada_chat, 'audio', None)
    if audio_adjunto is not None:
        if not st.session_state.get('permitir_transcripcion', False):
            st.warning('Activa la transcripción de voz en Opciones antes de enviar una nota.')
        else:
            try:
                audio_bytes = audio_adjunto.getvalue()
                with st.spinner('Transcribiendo tu nota de voz…'):
                    texto_voz = transcribir_nota_voz(audio_bytes)
                if not texto_voz:
                    raise ValueError('No se encontró una pregunta audible.')
                pregunta = f'{pregunta} {texto_voz}'.strip()
                texto_mostrado = f'🎤 **Nota de voz:** {texto_voz}'
            except (ValueError, OSError, sr.WaitTimeoutError) as exc:
                st.warning(str(exc))
                audio_bytes = None
                pregunta = ''
            except Exception:
                st.warning('No se pudo transcribir el audio. Prueba nuevamente o escribe tu mensaje.')
                audio_bytes = None
                pregunta = ''

if not pregunta:
    pregunta = st.session_state.pop('consulta_rapida', None) or ''

if isinstance(pregunta, str) and pregunta.strip():
    pregunta = pregunta.strip()[:900]
    if not isinstance(st.session_state.get('chat_demo'), list):
        st.session_state['chat_demo'] = []
    texto_mostrado = texto_mostrado or pregunta
    mensaje_usuario = {'role': 'user', 'content': texto_mostrado}
    if audio_bytes is not None:
        mensaje_usuario['audio_bytes'] = audio_bytes
    st.session_state['chat_demo'].append(mensaje_usuario)
    local,con_grafica=respuesta_basada_en_pagos(pregunta,perfil,resumen)
    with st.chat_message('user',avatar='👤'):
        st.markdown(texto_mostrado)
        if audio_bytes is not None:
            st.audio(audio_bytes,format='audio/wav')
    with st.chat_message('assistant',avatar='🏠'):
        if local:
            respuesta=local
            st.markdown(respuesta)
        elif st.session_state.get('ia_demo') and proveedor_disponible()=='NVIDIA':
            # El proveedor recibe solo cifras de un registro sintético, sin correo ni ID.
            contexto=(f'Contexto estrictamente sintético: cuota de ejemplo {float(perfil["Cuota programada"]):.2f} MXN; '
                      f'programado en 12 meses {resumen["esperado"]:.2f} MXN; '
                      f'pagado {resumen["pagado"]:.2f} MXN; '
                      f'faltante histórico tras abonos hipotéticos {resumen["pendiente_hipotetico"]:.2f} MXN. '
                      'No hay tasas, contratos ni situación económica reales. '
                      'Responde en español breve con instrucciones concretas y diferenciando hipótesis de condiciones oficiales. '
                      'No menciones ninguna institución financiera o gubernamental por nombre. No afirmes que conoces un saldo real o una cuenta oficial.\nPregunta: '+pregunta)
            try:
                with st.spinner('Preparando orientación…'):
                    respuesta=st.write_stream(filtrar_stream(responder_ia_stream(contexto,modo='Profundo')))
                if not isinstance(respuesta,str) or not respuesta.strip():raise ValueError('Respuesta sin contenido')
                st.caption('Respuesta de NVIDIA sobre datos de prueba; confirme condiciones reales en fuentes oficiales.')
            except Exception as error:
                st.warning('La IA externa no pudo responder: '+diagnostico_seguro(error))
                respuesta=('Puedo ayudarte a revisar tu historial de ejemplo. Prueba «¿cómo voy?», '
                           '«muéstrame la gráfica» o «¿qué hago para mejorar mis pagos?».')
                st.markdown(respuesta)
        else:
            respuesta=('Con el historial de ejemplo puedo mostrar importes, evolución y pasos concretos. '
                       'Pregunta «¿cómo voy con mis pagos?», «¿cuánto falta?» o «¿qué hago ahora?». '
                       'Para una consulta general más compleja puedes activar NVIDIA en las opciones.')
            st.markdown(respuesta)
        if con_grafica:
            st.plotly_chart(grafica(resumen['tabla']),use_container_width=True,config={'displayModeBar':False})
        if st.session_state.get('hablar_demo'):
            try:
                from fish_voice import generar_voz_fish
                audio=generar_voz_fish(re.sub(r'[`*_#>\[\]]','',neutralizar_texto(respuesta))[:1800])
                st.audio(audio,format='audio/mp3')
            except Exception:
                st.caption('No se pudo generar el audio; el texto está disponible.')
    if not isinstance(st.session_state.get('chat_demo'), list):
        st.session_state['chat_demo'] = []
    st.session_state['chat_demo'].append({
        'role': 'assistant',
        'content': neutralizar_texto(respuesta),
        'grafica': bool(con_grafica),
    })
