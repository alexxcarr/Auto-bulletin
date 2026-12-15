"""
config_ejemplo.py — plantilla de configuración PARA CORRER EN TU COMPU.
Copia este archivo como config.py y llena tus datos reales.
config.py está en .gitignore: NUNCA lo subas a GitHub.

En GitHub Actions este archivo NO se usa: los mismos datos se guardan como
"Secrets" del repositorio (ver README.md).
"""

# Cuentas de BuhoLegal (una o varias)
CUENTAS_BUHOLEGAL = [
    {"email": "tu_correo@ejemplo.com", "password": "TU_CONTRASEÑA"},
]

# Gmail que envía el aviso (usa una "Contraseña de aplicación" de Google)
GMAIL_REMITENTE = "remitente@gmail.com"
GMAIL_APP_PASSWORD = "xxxx xxxx xxxx xxxx"
GMAIL_DESTINATARIO = "destinatario@ejemplo.com"

# WhatsApp Cloud API (opcional)
WHATSAPP_TOKEN = ""
WHATSAPP_PHONE_NUMBER_ID = ""
WHATSAPP_DESTINATARIO = ""
WHATSAPP_PLANTILLA = ""

# ¿Dónde está la hoja de control?  "sheets" (Google Sheets) o "excel" (archivo local)
FUENTE = "excel"
NOMBRE_HOJA = "Hoja1"

# Si FUENTE = "excel":
RUTA_EXCEL = r"C:\ruta\a\tu\Control_Asuntos.xlsx"

# Si FUENTE = "sheets":
# El ID es la parte de la URL entre /d/ y /edit:
# https://docs.google.com/spreadsheets/d/ESTE_ES_EL_ID/edit
GOOGLE_SHEET_ID = ""
# Para correr en tu compu contra Sheets: deja None y entra una vez con
#   gcloud auth application-default login --impersonate-service-account=CORREO_DEL_BOT
# (así no hace falta descargar ninguna llave).
GOOGLE_LLAVE_ARCHIVO = None
