import os
from fishaudio import FishAudio

VOICE_ID = "9f850ee9ada24b20a6866825eaefd3f8"

def generar_voz_fish(texto):
    api_key = os.getenv("FISH_API_KEY")
    if not api_key:
        try:
            import streamlit as st
            api_key = st.secrets.get("FISH_API_KEY", "")
        except Exception:
            api_key = ""
    if not api_key:
        raise RuntimeError("Falta configurar FISH_API_KEY en la terminal")
    if not texto or not texto.strip():
        raise ValueError("El texto está vacío")

    cliente = FishAudio(api_key=api_key)
    resultado = cliente.tts.convert(
        text=texto,
        reference_id=VOICE_ID,
        model="s2.1-pro-free"
    )

    # Algunas versiones del SDK devuelven bytes y otras fragmentos de audio.
    if isinstance(resultado, bytes):
        return resultado
    if hasattr(resultado, "read"):
        return resultado.read()
    if hasattr(resultado, "__iter__"):
        fragmentos = []
        for fragmento in resultado:
            if isinstance(fragmento, bytes):
                fragmentos.append(fragmento)
            elif hasattr(fragmento, "audio") and isinstance(fragmento.audio, bytes):
                fragmentos.append(fragmento.audio)
            else:
                raise TypeError("El SDK devolvió un fragmento de audio desconocido")
        return b"".join(fragmentos)
    raise TypeError("Formato de audio desconocido devuelto por Fish Audio")
