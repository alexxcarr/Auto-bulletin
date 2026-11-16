"""
config_ejemplo.py — plantilla de configuración.
Copia este archivo como config.py y llena tus datos reales.
config.py está en .gitignore: NUNCA lo subas a GitHub.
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

# Excel de control
RUTA_EXCEL = r"C:\ruta\a\tu\Control_Asuntos.xlsx"
NOMBRE_HOJA = "Hoja1"
