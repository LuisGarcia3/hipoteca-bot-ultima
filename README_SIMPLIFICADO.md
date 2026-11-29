# HipotecaBot · versión enfocada en el usuario

## Qué cambia
- Una sola pantalla principal con el chat tipo mensajería y el campo de entrada fijo abajo.
- Iniciar sesión -> asignación **estable** de un expediente **sintético** de un conjunto de 500 ejemplos. No existe enlace con un titular ni con un crédito real.
- Al iniciar sesión se muestran únicamente cuota de ejemplo, total pagado en 12 meses y diferencia simulada.
- Preguntas como «¿cuánto debo?», «¿cómo voy?», «muéstrame la gráfica» y «¿qué hago ahora?» se responden mediante cálculos reproducibles sobre el mismo expediente.
- Gráfica mensual solamente cuando la consulta la requiere.
- Plan de pasos concreto, sin inventar políticas ni plazos oficiales del INVI.
- En el menú lateral se pueden registrar **abonos hipotéticos**, nunca pagos oficiales. Esas anotaciones se asocian a la cuenta local.
- IA externa Mistral Large 4 opcional: se debe activar en «Cómo funciona · Privacidad y voz». Solo se envía una síntesis de datos sintéticos, sin correo ni identificador.
- Fish Audio opcional; la voz se activa en el mismo bloque.

## Puesta en marcha (PowerShell)

```powershell
python -m pip install -r requirements.txt
$nvidia = Read-Host 'NVIDIA API Key' -AsSecureString
$env:NVIDIA_API_KEY = [System.Net.NetworkCredential]::new('', $nvidia).Password
Remove-Variable nvidia
$fish = Read-Host 'Fish Audio API Key' -AsSecureString
$env:FISH_API_KEY = [System.Net.NetworkCredential]::new('', $fish).Password
Remove-Variable fish
python -m streamlit run app.py
```

Si se despliega en Streamlit Community Cloud, usar **Secrets**:

```toml
NVIDIA_API_KEY = "NUEVA_CLAVE_NVIDIA"
FISH_API_KEY = "NUEVA_CLAVE_FISH_AUDIO"
```

**No se almacenan claves en el proyecto.** Las claves que hayan sido reveladas deben revocarse y reemplazarse.

## Límites y seguridad importantes

1. **Todos los expedientes individuales son SINTÉTICOS.** El identificador se asigna de forma determinista a partir del correo de registro; esto es solo para una demostración. No es autenticación ante el INVI ni verificación de titularidad.
2. La cuenta y los abonos hipotéticos se guardan en archivos **SQLite locales** bajo `datos/`. Esos datos pueden desaparecer cuando Streamlit Community Cloud reinicia o redepliega el servidor. No usar como seguimiento persistente de personas reales. El chat del navegador no persiste tras cerrar sesión.
3. Para un sistema real: autenticación verificada, autorización por expediente, base de datos persistente externa, auditoría, cifrado y políticas de privacidad. No cargar expedientes reales al repositorio.
4. Los faltantes solo se calculan como diferencia entre cuotas programadas y pagadas **durante los 12 meses simulados**; no representan el saldo hipotecario, intereses, recargos ni cobros vigentes.
5. Los planes de regularización son aritmética hipotética, no decisiones crediticias ni recomendaciones oficiales.
6. No compartir datos personales o bancarios en el chat. La IA externa es opcional y exige consentimiento de uso a través de su activación.

## Archivos principales
`app.py`, `acceso_local.py`, `ia_proveedores.py`, `fish_voice.py`, `datos/INVI_datos_2020_2021_2023.xlsx`, `requirements.txt`.
