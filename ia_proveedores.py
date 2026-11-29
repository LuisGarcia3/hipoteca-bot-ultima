"""IA externa opcional. No sustituye cálculos ni ofrece decisiones sobre crédito."""
import os
import json

SYSTEM = """Eres HipotecaBot, un asistente conversacional en español claro, conciso y amable. Puedes explicar temas generales, científicos, matemáticos y financieros, incluso preguntas difíciles o creativas; admite la incertidumbre y nunca inventes fuentes ni datos. Prioriza instrucciones útiles y ejemplos concretos cuando la pregunta lo permita. Interpreta expresiones como "explícamelo como si tuviera 15 años" como indicación de lenguaje sencillo y edad de quien escucha, NUNCA como plazo de un crédito. Responde a lo que realmente se pregunta, sin agregar cifras no solicitadas.
No eres el INVI ni una entidad bancaria; no prometas aprobaciones o términos oficiales.
Si el usuario pregunta por reglas contractuales, legales, buró o concesión de crédito, explica qué depende del banco y del contrato y recomienda revisar fuentes oficiales.
No inventes saldos, mensualidades, pagos, descuentos ni estados de cuenta. Los historiales individuales disponibles son de práctica; no afirmes que representan deudas reales.
No solicites identificaciones, números de tarjeta, contraseñas, cuentas bancarias ni otros datos sensibles.
No uses datos del expediente que no hayan sido proporcionados en el contexto. No hagas inferencias de elegibilidad individual ni recomendaciones decisorias personalizadas.
El límite de descuento usado por la calculadora del proyecto es 35%, no una política oficial del INVI.
"""

def _secreto(nombre):
    valor = os.getenv(nombre)
    if valor:
        return valor
    try:
        import streamlit as st
        return st.secrets.get(nombre, '')
    except Exception:
        return ''

MODELOS_NVIDIA = {
    # Se eliminó Nemotron Lightning de la interfaz por elección del usuario.
    'Rápido': 'mistralai/mistral-large-4-1t-a52b',
    'Profundo': 'mistralai/mistral-large-4-1t-a52b',
}


def proveedor_disponible():
    if _secreto('NVIDIA_API_KEY'):
        return 'NVIDIA'
    if _secreto('OPENAI_API_KEY') and _secreto('OPENAI_MODEL'):
        return 'OpenAI'
    return None


def modelo_para(modo='Profundo'):
    """Identificador visible; no revela credenciales."""
    if proveedor_disponible() == 'NVIDIA':
        return MODELOS_NVIDIA.get(modo, MODELOS_NVIDIA['Rápido'])
    if proveedor_disponible() == 'OpenAI':
        return _secreto('OPENAI_MODEL')
    return 'Motor local'


def _mensajes(pregunta):
    return [
        {'role': 'system', 'content': SYSTEM},
        {'role': 'user', 'content': str(pregunta or '').strip()[:1100]},
    ]


def _extraer_texto(mensaje, limpiar=True):
    contenido = mensaje.get('content') if isinstance(mensaje, dict) else None
    if isinstance(contenido, list):
        contenido = '\n'.join(p.get('text', '') for p in contenido if isinstance(p, dict) and p.get('type') == 'text')
    if not isinstance(contenido, str):
        return ''
    return contenido.strip() if limpiar else contenido


def _config_nvidia(modo):
    if modo == 'Profundo':
        return {'model': MODELOS_NVIDIA['Profundo'], 'max_tokens': 2200, 'timeout': (15, 150)}
    return {'model': MODELOS_NVIDIA['Profundo'], 'max_tokens': 2200, 'timeout': (15, 150)}


def responder_ia_stream(pregunta, modo='Profundo'):
    """Genera texto de NVIDIA por fragmentos (SSE). No transfiere el Excel.

    Nunca emite el razonamiento interno ni la clave privada. No requiere
    almacenamiento de chats en el servidor externo.
    """
    if proveedor_disponible() != 'NVIDIA':
        texto = responder_ia(pregunta, modo=modo)
        if texto:
            yield texto
        return
    import requests
    if not str(pregunta or '').strip():
        return
    config = _config_nvidia(modo)
    payload = {
        'model': config['model'],
        'messages': _mensajes(pregunta),
        'max_tokens': config['max_tokens'],
        'stream': True,
    }
    texto_visible = False
    with requests.post(
        'https://integrate.api.nvidia.com/v1/chat/completions',
        headers={
            'Authorization': 'Bearer ' + _secreto('NVIDIA_API_KEY'),
            'Accept': 'text/event-stream',
            'Content-Type': 'application/json',
        },
        json=payload,
        timeout=config['timeout'],
        stream=True,
    ) as respuesta:
        respuesta.raise_for_status()
        # requests puede interpretar SSE en ISO-8859-1 si se usa decode_unicode=True.
        # Decodificamos siempre los bytes de los eventos como UTF-8 (NVIDIA JSON).
        for linea in respuesta.iter_lines(decode_unicode=False):
            if not linea:
                continue
            if isinstance(linea, bytes):
                linea = linea.decode('utf-8', errors='replace')
            if not linea.startswith('data:'):
                continue
            contenido = linea[5:].strip()
            if contenido == '[DONE]':
                break
            try:
                evento = json.loads(contenido)
                delta = evento.get('choices', [{}])[0].get('delta') or {}
            except (ValueError, IndexError, TypeError, AttributeError):
                continue
            pieza = _extraer_texto(delta, limpiar=False)
            if pieza:
                texto_visible = True
                yield pieza
    if not texto_visible:
        raise RespuestaVaciaError('NVIDIA terminó sin texto visible; pruebe el modo profundo')


class RespuestaVaciaError(RuntimeError):
    """El proveedor terminó sin producir texto visible."""


def responder_ia(pregunta, historial=None, modo='Profundo'):
    """Solicitud tradicional opcional; el chat Streamlit utiliza streaming."""
    proveedor = proveedor_disponible()
    if not proveedor:
        return None
    pregunta = str(pregunta or '').strip()[:1100]
    if not pregunta:
        return None
    if proveedor == 'NVIDIA':
        import requests
        config = _config_nvidia(modo)
        respuesta = requests.post(
            'https://integrate.api.nvidia.com/v1/chat/completions',
            headers={
                'Authorization': 'Bearer ' + _secreto('NVIDIA_API_KEY'),
                'Content-Type': 'application/json',
            },
            json={
                'model': config['model'],
                'messages': _mensajes(pregunta),
                'max_tokens': config['max_tokens'],
                'stream': False,
            },
            timeout=config['timeout'],
        )
        respuesta.raise_for_status()
        try:
            datos = respuesta.json()
            opcion = datos['choices'][0]
            contenido = _extraer_texto(opcion['message'])
        except (ValueError, KeyError, IndexError, TypeError) as exc:
            raise RespuestaVaciaError('Formato de respuesta de NVIDIA inesperado') from exc
        if not contenido:
            raise RespuestaVaciaError('NVIDIA terminó sin texto visible (' + str(opcion.get('finish_reason')) + ')')
        return contenido
    from openai import OpenAI
    cliente = OpenAI(api_key=_secreto('OPENAI_API_KEY'), timeout=75, max_retries=1)
    salida = cliente.responses.create(
        model=_secreto('OPENAI_MODEL'), instructions=SYSTEM, input=pregunta,
        max_output_tokens=1200,
    )
    texto = salida.output_text
    if not texto or not texto.strip():
        raise RespuestaVaciaError('OpenAI terminó sin texto visible')
    return texto.strip()


def diagnostico_seguro(exc):
    """Resume el error sin revelar claves, rutas, respuestas HTTP ni datos privados."""
    estado = getattr(exc, 'status_code', None)
    if estado is None:
        estado = getattr(getattr(exc, 'response', None), 'status_code', None)
    if estado == 401:
        return 'HTTP 401: la clave no fue aceptada por el servicio.'
    if estado == 403:
        return 'HTTP 403: tu cuenta no tiene permiso para esa operación.'
    if estado == 404:
        return 'HTTP 404: verifica el identificador del modelo o el endpoint.'
    if estado == 429:
        return 'HTTP 429: revisa créditos, facturación o límite de solicitudes de tu cuenta.'
    if estado == 400:
        return 'HTTP 400: el servicio rechazó algún parámetro o la solicitud.'
    if estado is not None:
        return f'HTTP {int(estado)}: el proveedor no pudo completar la solicitud.'
    nombre = type(exc).__name__
    if nombre in ('APITimeoutError', 'TimeoutError', 'ReadTimeout', 'ConnectTimeout'):
        return 'Tiempo de espera agotado al consultar el modelo.'
    if nombre in ('APIConnectionError', 'ConnectionError', 'ProxyError', 'SSLError'):
        return 'No fue posible establecer la conexión con el proveedor.'
    if isinstance(exc, RespuestaVaciaError):
        return 'El proveedor respondió sin texto visible; se puede intentar de nuevo.'
    return f'No se pudo generar respuesta ({nombre}).'

