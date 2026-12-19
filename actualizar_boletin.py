"""
actualizar_boletin.py

Revisa automáticamente los asuntos del boletín judicial en BuhoLegal
y actualiza la hoja de control SOLO cuando detecta un cambio en la
fecha de publicación o en el último acuerdo.

La hoja de control puede ser una hoja de Google Sheets (para correr en
la nube con GitHub Actions) o el Excel local (ver hoja_control.py).

Cómo funciona, en resumen:
  1. Abre la hoja y busca todas las filas que tengan una URL en la
     columna LINKS (columna K).
  2. Reparte esas filas entre tus 2 cuentas de BuhoLegal (para no
     pasarte del límite de 30 consultas gratis por cuenta al día).
  3. Con un navegador automático (Playwright) inicia sesión y visita
     cada URL, leyendo la fecha y el texto del último acuerdo.
  4. Si algo cambió respecto a lo que ya había en la hoja, actualiza
     esas dos celdas, pinta la fila y la agrega a la lista de cambios.
  5. Guarda los cambios y manda el correo al destinatario: la tabla de
     cambios, o "Hoy no hubo nuevos asuntos".
  6. Si algún asunto no se pudo revisar, lo reintenta cada hora (hasta 3
     veces) y avisa al administrador después de cada intento.
  7. Si BuhoLegal está caído (no se pudo leer NINGÚN asunto), avisa al
     abogado y al administrador y no reintenta: se revisa al día siguiente.

Configuración (contraseñas, cuentas, ID de la hoja): NO hay ningún archivo
con contraseñas. Todo llega como variables de entorno desde los "Secrets"
cifrados del repositorio de GitHub (ver CONFIGURACION_NUBE.md).

Registro público: si el repositorio es público, cualquiera puede leer el
registro de cada corrida. Por eso, en GitHub Actions el script solo imprime
números de fila y tipos de error, nunca expedientes, juzgados, tocas ni
direcciones de BuhoLegal. El detalle completo de los problemas se manda por
correo a AVISOS_TECNICOS_DESTINATARIO (si lo configuras).
"""

import os
import sys
import re
import json
import time
import html
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from types import SimpleNamespace

import requests
from playwright.sync_api import sync_playwright, expect
import smtplib
from email.mime.text import MIMEText

from hoja_control import HojaExcel, HojaGoogle, credenciales_google


REGISTRO_PUBLICO = os.environ.get("GITHUB_ACTIONS") == "true"
_DETALLE_TECNICO = []  # texto completo de los problemas, para el correo técnico


def avisar(completo, publico=None):
    """Imprime un aviso. 'completo' puede llevar datos de asuntos; 'publico'
    es la versión sin datos sensibles que se usa en GitHub Actions. El texto
    completo siempre se guarda para el correo técnico."""
    _DETALLE_TECNICO.append(completo)
    print(publico if (REGISTRO_PUBLICO and publico is not None) else completo)


def _tipo(error):
    """Solo el nombre del tipo de error (p. ej. TimeoutError), sin su texto,
    que puede traer URLs o nombres de tocas."""
    return type(error).__name__


def _leer_cuentas(texto):
    """Lee el secret BUHOLEGAL_CUENTAS. Acepta también comillas curvas
    (“ ”), que el teclado del iPhone pone solo. Si no se puede leer, avisa
    SIN mostrar el contenido, porque trae contraseñas."""
    for intento in (texto, texto.replace("“", '"').replace("”", '"')):
        try:
            cuentas = json.loads(intento)
        except json.JSONDecodeError:
            continue
        if isinstance(cuentas, list) and all(
                isinstance(c, dict) and c.get("email") and c.get("password") for c in cuentas):
            return cuentas
    sys.exit('El secret BUHOLEGAL_CUENTAS no tiene el formato correcto. Debe verse así: '
             '[{"email": "...", "password": "..."}, {"email": "...", "password": "..."}]')


def _cargar_config():
    """Lee la configuración SOLO de variables de entorno (Secrets de GitHub).
    No existe ningún archivo con contraseñas."""
    e = os.environ
    faltan = [n for n in ("BUHOLEGAL_CUENTAS", "GMAIL_REMITENTE",
                          "GMAIL_APP_PASSWORD", "GMAIL_DESTINATARIO") if not e.get(n)]
    if not (e.get("GOOGLE_SHEET_ID") or e.get("RUTA_EXCEL")):
        faltan.append("GOOGLE_SHEET_ID")
    if faltan:
        sys.exit("Faltan estas variables (Secrets de GitHub): " + ", ".join(faltan))
    return SimpleNamespace(
        CUENTAS_BUHOLEGAL=_leer_cuentas(e["BUHOLEGAL_CUENTAS"]),
        GMAIL_REMITENTE=e["GMAIL_REMITENTE"],
        GMAIL_APP_PASSWORD=e["GMAIL_APP_PASSWORD"],
        GMAIL_DESTINATARIO=e["GMAIL_DESTINATARIO"],
        AVISOS_TECNICOS_DESTINATARIO=e.get("AVISOS_TECNICOS_DESTINATARIO", ""),
        # Google Sheets si hay ID; si no, un Excel local en RUTA_EXCEL.
        FUENTE="sheets" if e.get("GOOGLE_SHEET_ID") else "excel",
        GOOGLE_SHEET_ID=e.get("GOOGLE_SHEET_ID"),
        RUTA_EXCEL=e.get("RUTA_EXCEL"),
        NOMBRE_HOJA=e.get("NOMBRE_HOJA") or "Hoja1",
        WHATSAPP_TOKEN=e.get("WHATSAPP_TOKEN", ""),
        WHATSAPP_PHONE_NUMBER_ID=e.get("WHATSAPP_PHONE_NUMBER_ID", ""),
        WHATSAPP_DESTINATARIO=e.get("WHATSAPP_DESTINATARIO", ""),
        WHATSAPP_PLANTILLA=e.get("WHATSAPP_PLANTILLA", ""),
    )


config = None  # se llena al inicio de main()


# ------------------------------------------------------------------
# CONFIGURACIÓN GENERAL — ajusta aquí si algo de tu hoja cambia
# ------------------------------------------------------------------

URL_LOGIN = "https://www.buholegal.com/login/"

# Columnas de la hoja (A=1, B=2, C=3 ... según el orden de tu archivo)
COL_JUZGADO = 1     # A
COL_ACTOR = 2       # B
COL_DEMANDADO = 3   # C
COL_TIPO_JUICIO = 4 # D
COL_NUM_EXP = 5     # E
COL_FECHA = 6       # F  -> Fecha publicación acuerdo
COL_ACUERDO = 7     # G  -> Ultimo acuerdo
COL_LINK = 11       # K  -> LINKS
COL_FILTRO = 12     # L  -> Filtro Toca (nueva, opcional — solo para asuntos con link compartido)

FILA_INICIO = 2          # desde qué fila empezamos a buscar datos
FILA_FIN = 200           # hasta dónde buscamos

# Deja margen bajo el límite real de 30 consultas gratis por cuenta
LIMITE_POR_CUENTA = 28
# Tiempos de espera seguidos con los que una cuenta se da por agotada en el intento.
SEGUIDOS_PARA_AGOTADA = 2

# True: corre en segundo plano sin abrir ventanas.
# False: muestra el navegador mientras trabaja (útil para revisar que
# todo funcione bien o para diagnosticar un problema).
MODO_SILENCIOSO = True


# ------------------------------------------------------------------
# FUNCIONES
# ------------------------------------------------------------------

def _boton_acceder(page):
    """Devuelve el botón para enviar el login, probando varios selectores en
    orden. BuhoLegal cambió este botón (antes era <input type=submit>, ahora
    es <button class='btn btn-primary'>Acceder</button>), así que probamos
    varias formas para que un cambio chico no vuelva a romper el login."""
    candidatos = [
        "button.btn-primary:has-text('Acceder'):visible",
        "button[type='submit']:has-text('Acceder'):visible",
        "button:has-text('Acceder'):visible",
        "input[type='submit']:visible",
    ]
    for sel in candidatos:
        loc = page.locator(sel).first
        if loc.count() > 0:
            return loc
    # Si ninguno coincide, devolvemos el primero (fallará con mensaje claro y
    # se guardará el HTML de diagnóstico del login).
    return page.locator(candidatos[0]).first


def iniciar_sesion(page, email, password, intentos=3, espera=5):
    """Inicia sesión con el usuario y contraseña dados.

    Reintenta TODO el flujo (abrir la página, llenar el formulario, entrar y
    esperar el redirect), no solo la navegación inicial. Así, si el sitio
    tropieza en cualquier paso (la página tardó, el formulario no apareció a
    tiempo, el redirect se demoró), le damos otra oportunidad en lugar de dar
    la cuenta por perdida al primer tropiezo."""
    ultimo_error = None
    for intento in range(1, intentos + 1):
        try:
            page.goto(URL_LOGIN, wait_until="domcontentloaded", timeout=30000)

            # El sitio repite el formulario de login (versión escritorio y
            # versión móvil) con los mismos "id" en el HTML, por eso filtramos
            # solo el que esté realmente visible, no el primero que aparezca.
            campo_email = page.locator("#txtEmail:visible").first
            campo_password = page.locator("#accesoTxtPassword:visible").first
            boton_entrar = _boton_acceder(page)

            campo_email.wait_for(state="visible", timeout=20000)
            campo_email.fill(email)
            campo_password.fill(password)
            boton_entrar.click()

            # Señal de que el login funcionó: la URL ya no es la de /login/
            page.wait_for_url(lambda url: "/login" not in url, timeout=20000)
            return  # entró bien
        except Exception as e:
            ultimo_error = e
            if intento < intentos:
                print(f"    (intento {intento}/{intentos}) no se pudo entrar con "
                      f"{email}; reintentando en {espera}s...")
                time.sleep(espera)

    raise ultimo_error


def _leer_notatext(page):
    """Lee el texto del primer bloque .notaText; regresa '' si viene vacío."""
    try:
        return page.locator(".notaText").first.inner_text().strip()
    except Exception:
        return ""


def extraer_datos_asunto(page, url, intentos=2):
    """Entra a la página del asunto y regresa (fecha_texto, acuerdo_texto).

    Algunos asuntos abren con el panel del último acuerdo vacío
    (<pre class="notaText"></pre> sin texto) porque el sitio no selecciona
    ningún renglón por default. Antes eso tronaba con Timeout de 20s.
    Ahora: si abre vacío, damos clic al primer renglón para poblarlo y,
    como último recurso, recargamos la página una vez."""
    for intento in range(1, intentos + 1):
        page.goto(url, wait_until="domcontentloaded")

        # Esperamos a que el bloque EXISTA en el HTML (aunque venga oculto
        # o vacío). state="attached", no "visible": así no nos colgamos 20s
        # cuando el <pre> está vacío.
        page.wait_for_selector(".notaText", state="attached", timeout=20000)
        acuerdo_texto = _leer_notatext(page)

        # Si abrió vacío, casi siempre falta seleccionar un renglón: le
        # damos clic al primero para que se llene el panel de la derecha.
        if not acuerdo_texto:
            renglones = page.locator("div.acuerdo")
            if renglones.count() > 0:
                renglones.first.click()
                try:
                    page.wait_for_function(
                        "() => { const e = document.querySelector('.notaText');"
                        " return e && e.innerText.trim().length > 0; }",
                        timeout=10000,
                    )
                except Exception:
                    pass
                acuerdo_texto = _leer_notatext(page)

        if acuerdo_texto:
            fecha_texto = page.locator(".action-item p").first.inner_text().strip()
            return fecha_texto, acuerdo_texto

        # Vino vacío; si aún quedan intentos, el for recarga y reintenta.

    raise ValueError(
        "la página abrió sin texto de acuerdo "
        "(carga incompleta del sitio o asunto sin acuerdos publicados)"
    )


def _guardar_diagnostico(page, etiqueta, carpeta="diagnostico_tocas", prefijo="toca"):
    """Guarda el HTML de la página actual en una carpeta de diagnóstico para
    poder revisar después cómo se veía cuando falló. Devuelve la ruta del
    archivo, o None si no se pudo guardar."""
    try:
        os.makedirs(carpeta, exist_ok=True)
        marca = datetime.now().strftime("%Y%m%d_%H%M%S")
        segura = re.sub(r"[^A-Za-z0-9_-]+", "_", str(etiqueta))
        ruta = os.path.join(carpeta, f"{prefijo}_{segura}_{marca}.html")
        with open(ruta, "w", encoding="utf-8") as f:
            f.write(page.content())
        return ruta
    except Exception:
        return None


def extraer_datos_asunto_filtrado(page, url, palabra_clave, intentos=2):
    """Para asuntos donde varias 'tocas' comparten el mismo link: recorre
    la lista de Actividad haciendo clic renglón por renglón hasta encontrar
    el primero cuyo texto completo contenga la palabra clave, y regresa
    (fecha_texto, acuerdo_texto) de esa entrada.

    Robusto: espera a que la lista EXISTA (state="attached", no "visible",
    para no colgarse 20s si los renglones abren ocultos) y reintenta con
    recarga. Si aun así no aparece, guarda el HTML de la página en
    'diagnostico_tocas/' para poder revisar la estructura después."""
    ultimo_detalle = ""
    for intento in range(1, intentos + 1):
        page.goto(url, wait_until="domcontentloaded")

        try:
            page.wait_for_selector("div.acuerdo", state="attached", timeout=20000)
        except Exception as e:
            ultimo_detalle = str(e).splitlines()[0]
            continue  # el for recarga y reintenta

        entradas = page.locator("div.acuerdo")
        total = entradas.count()
        if total == 0:
            ultimo_detalle = "la lista de movimientos (div.acuerdo) apareció vacía"
            continue

        for i in range(total):
            entradas.nth(i).click()
            # Esperamos a que el sitio marque este renglón como el activo
            # (así sabemos que el panel de la derecha ya se actualizó).
            expect(entradas.nth(i)).to_have_class(re.compile(r"sombrear"), timeout=20000)

            acuerdo_texto = page.locator(".notaText").first.inner_text().strip()
            if palabra_clave.lower() in acuerdo_texto.lower():
                fecha_texto = page.locator(".action-item p").first.inner_text().strip()
                return fecha_texto, acuerdo_texto

        # La lista sí cargó pero ninguna entrada trae la palabra clave: eso
        # es un problema del filtro, no de carga, así que no reintentamos.
        raise ValueError(f"no se encontró ninguna entrada que contenga '{palabra_clave}'")

    # Se agotaron los intentos sin que apareciera la lista: guardamos el HTML
    # para poder diagnosticar la estructura real de la página.
    ruta = _guardar_diagnostico(page, palabra_clave)
    extra = f" — HTML guardado en {ruta}" if ruta else ""
    raise ValueError(
        f"no cargó la lista de movimientos de la toca '{palabra_clave}' "
        f"({ultimo_detalle}){extra}"
    )


def texto_a_fecha(fecha_texto):
    """Convierte 'DD/MM/AAAA' (como lo muestra BuhoLegal) a un objeto fecha,
    igual que como Excel guarda la fecha en la columna F."""
    return datetime.strptime(fecha_texto, "%d/%m/%Y")


def encontrar_filas_con_datos(hoja):
    """Regresa la lista de números de fila que tienen una URL en la columna LINKS."""
    filas = []
    for fila in range(FILA_INICIO, FILA_FIN + 1):
        link = hoja.valor(fila, COL_LINK)
        if link and str(link).strip().lower().startswith("http"):
            filas.append(fila)
    return filas


def enviar_whatsapp_cambios(cambios):
    """Envía un resumen por WhatsApp usando la API oficial de Meta (Cloud API).
    Requiere que en config.py estén configurados WHATSAPP_TOKEN,
    WHATSAPP_PHONE_NUMBER_ID, WHATSAPP_DESTINATARIO y WHATSAPP_PLANTILLA."""
    resumen = " • ".join(
        f"{c['numero_exp']} ({c['juzgado']}): {c['fecha']}" for c in cambios
    )
    if len(resumen) > 900:  # margen bajo el límite de Meta para parámetros de plantilla
        resumen = resumen[:900] + "..."

    payload = {
        "messaging_product": "whatsapp",
        "to": config.WHATSAPP_DESTINATARIO,
        "type": "template",
        "template": {
            "name": config.WHATSAPP_PLANTILLA,
            "language": {"code": "es_MX"},
            "components": [{
                "type": "body",
                "parameters": [
                    {"type": "text", "text": str(len(cambios))},
                    {"type": "text", "text": resumen},
                ],
            }],
        },
    }

    url = f"https://graph.facebook.com/v21.0/{config.WHATSAPP_PHONE_NUMBER_ID}/messages"
    headers = {"Authorization": f"Bearer {config.WHATSAPP_TOKEN}"}
    respuesta = requests.post(url, headers=headers, json=payload, timeout=15)

    if respuesta.status_code == 200:
        print("Mensaje de WhatsApp enviado.")
    else:
        print(f"No se pudo enviar el WhatsApp ({respuesta.status_code}): {respuesta.text}")


def _datos_asunto(hoja, fila):
    """Los datos que identifican un asunto (para tablas y avisos)."""
    return {
        "fila": fila,
        "numero_exp": hoja.valor(fila, COL_NUM_EXP),
        "juzgado": hoja.valor(fila, COL_JUZGADO),
        "actor": hoja.valor(fila, COL_ACTOR),
        "demandado": hoja.valor(fila, COL_DEMANDADO),
        "tipo_juicio": hoja.valor(fila, COL_TIPO_JUICIO),
    }


def _registrar_fallo(hoja, fila, error):
    """Arma el registro de un asunto que no se pudo leer."""
    datos = _datos_asunto(hoja, fila)
    datos["motivo"] = str(error).splitlines()[0]
    return datos


def _es_timeout(error):
    return "timeout" in type(error).__name__.lower()


def procesar_filas(page, hoja, filas, cambios, fallos, al_consultar=None):
    """Revisa una lista de filas con una página YA logueada. Registra los
    cambios en 'cambios' y los asuntos que no se pudieron leer en 'fallos'.
    El login y el manejo del navegador los hace una_pasada().

    Si la cuenta falla por tiempo de espera SEGUIDOS_PARA_AGOTADA veces
    seguidas, casi siempre es porque ya gastó sus consultas del día (BuhoLegal
    deja de mostrar el acuerdo). Entonces deja de usarse y regresa
    (fallidas, restantes) para que otra cuenta las revise. Si terminó
    normal, regresa None."""
    seguidas = []   # [(fila, error)] tiempos de espera seguidos, aún sin registrar

    def _registrar_seguidas():
        for f, err in seguidas:
            fallos.append(_registrar_fallo(hoja, f, err))
        seguidas.clear()

    for i, fila in enumerate(filas):
        url = hoja.valor(fila, COL_LINK)
        palabra_clave = hoja.valor(fila, COL_FILTRO)
        if al_consultar:
            al_consultar()

        try:
            if palabra_clave and str(palabra_clave).strip():
                # Asunto con link compartido (varias "tocas" en la misma página).
                fecha_texto, acuerdo_nuevo = extraer_datos_asunto_filtrado(
                    page, url, str(palabra_clave).strip())
            else:
                fecha_texto, acuerdo_nuevo = extraer_datos_asunto(page, url)
            fecha_nueva = texto_a_fecha(fecha_texto)
        except Exception as e:
            if palabra_clave and str(palabra_clave).strip():
                completo = f"  Fila {fila}: no se pudo leer con filtro '{palabra_clave}' ({e})"
            else:
                completo = f"  Fila {fila}: no se pudo leer la página ({e})"
            avisar(completo, f"  Fila {fila}: no se pudo leer ({_tipo(e)})")
            if _es_timeout(e):
                seguidas.append((fila, e))
                if len(seguidas) >= SEGUIDOS_PARA_AGOTADA:
                    return list(seguidas), list(filas[i + 1:])
            else:
                _registrar_seguidas()
                fallos.append(_registrar_fallo(hoja, fila, e))
            continue

        _registrar_seguidas()   # la cuenta sí respondió: los timeouts previos eran del asunto
        fecha_actual = hoja.fecha(fila, COL_FECHA)
        acuerdo_actual = hoja.valor(fila, COL_ACUERDO)

        # Se comparan solo día/mes/año (la hoja puede guardar también la hora).
        cambio_fecha = fecha_actual is None or fecha_actual.date() != fecha_nueva.date()
        cambio_acuerdo = str(acuerdo_actual or "").strip() != acuerdo_nuevo.strip()

        if cambio_fecha or cambio_acuerdo:
            hoja.registrar_cambio(fila, fecha_nueva, acuerdo_nuevo)

            cambios.append({
                "fila": fila,
                "numero_exp": hoja.valor(fila, COL_NUM_EXP),
                "juzgado": hoja.valor(fila, COL_JUZGADO),
                "actor": hoja.valor(fila, COL_ACTOR),
                "demandado": hoja.valor(fila, COL_DEMANDADO),
                "tipo_juicio": hoja.valor(fila, COL_TIPO_JUICIO),
                "fecha": fecha_texto,
                "acuerdo": acuerdo_nuevo,
            })
            print(f"  Fila {fila}: CAMBIO detectado.")
        else:
            print(f"  Fila {fila}: sin cambios.")

        time.sleep(1.5)  # pausa breve para no saturar el sitio

    _registrar_seguidas()
    return None


class _Tee:
    """Duplica lo que se imprime: lo manda a la consola Y a un archivo de log,
    para que siempre quede registro de la corrida aunque nadie la esté viendo."""
    def __init__(self, *streams):
        self.streams = streams

    def write(self, dato):
        for s in self.streams:
            try:
                s.write(dato)
                s.flush()
            except Exception:
                pass

    def flush(self):
        for s in self.streams:
            try:
                s.flush()
            except Exception:
                pass


def _configurar_log():
    """Hace que todo lo que se imprime quede también en logs/boletin_<fecha>.log.
    Devuelve la ruta del archivo, o None si no se pudo crear."""
    try:
        os.makedirs("logs", exist_ok=True)
        ruta = os.path.join("logs", f"boletin_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log")
        archivo = open(ruta, "a", encoding="utf-8")
        sys.stdout = _Tee(sys.__stdout__, archivo)
        sys.stderr = _Tee(sys.__stderr__, archivo)
        return ruta
    except Exception:
        return None


def _ocultar_en_log_de_github(cuentas):
    """En GitHub Actions, pide que los correos y contraseñas de BuhoLegal se
    muestren como *** en el registro de la corrida (segunda capa de
    protección, además de no imprimirlos)."""
    if REGISTRO_PUBLICO:
        for c in cuentas:
            for dato in (c.get("email"), c.get("password")):
                if dato:
                    print(f"::add-mask::{dato}")


def abrir_hoja():
    """Abre Google Sheets o el Excel local, según config.FUENTE."""
    if getattr(config, "FUENTE", "excel") == "sheets":
        credenciales = credenciales_google(getattr(config, "GOOGLE_LLAVE_ARCHIVO", None))
        return HojaGoogle(credenciales, config.GOOGLE_SHEET_ID, config.NOMBRE_HOJA,
                          FILA_INICIO, FILA_FIN, COL_FECHA, COL_ACUERDO, COL_LINK,
                          col_ultima=COL_LINK, col_max=COL_FILTRO)
    return HojaExcel(config.RUTA_EXCEL, config.NOMBRE_HOJA, COL_FECHA, COL_ACUERDO,
                     col_ultima=COL_LINK)


# ------------------------------------------------------------------
# REINTENTOS
# ------------------------------------------------------------------

# Si algún asunto no se pudo revisar, se reintenta SOLO ese asunto cada
# hora, hasta 3 veces. Se pueden cambiar con las variables de GitHub
# REINTENTOS y MINUTOS_ENTRE_REINTENTOS (útil para hacer pruebas rápidas).
REINTENTOS = int(os.environ.get("REINTENTOS") or 3)
ESPERA_REINTENTO = int(os.environ.get("MINUTOS_ENTRE_REINTENTOS") or 60) * 60

ZONA_HORARIA = ZoneInfo("America/Mexico_City")


def ahora():
    """Hora de Ciudad de México (el servidor de GitHub usa hora UTC)."""
    return datetime.now(ZONA_HORARIA)


# ------------------------------------------------------------------
# CORREOS
# ------------------------------------------------------------------

FRASE_SIN_CAMBIOS = "Hoy no hubo nuevos asuntos"

_ESTILO_CELDA = ("border:1px solid #999999; padding:6px; font-family:Arial,sans-serif;"
                 " font-size:13px; vertical-align:top;")
_ESTILO_ENCABEZADO = _ESTILO_CELDA + " background-color:#d9d9d9; font-weight:bold; text-align:left;"


def _tabla_html(encabezados, filas):
    cab = "".join(f'<th style="{_ESTILO_ENCABEZADO}">{html.escape(h)}</th>' for h in encabezados)
    cuerpo = "".join(
        "<tr>" + "".join(f'<td style="{_ESTILO_CELDA}">{html.escape(str(v or ""))}</td>' for v in fila) + "</tr>\n"
        for fila in filas)
    return f'<table style="border-collapse:collapse;">\n<tr>{cab}</tr>\n{cuerpo}</table>'


def _tabla_cambios(cambios):
    """La misma tabla que ya recibía el abogado."""
    return _tabla_html(
        ["Juzgado", "Actor", "Demandado", "Tipo de Juicio", "Número Exp",
         "Fecha publicación acuerdo", "Ultimo acuerdo"],
        [[c["juzgado"], c["actor"], c["demandado"], c["tipo_juicio"], c["numero_exp"],
          c["fecha"], c["acuerdo"]] for c in cambios])


def _tabla_pendientes(pendientes):
    """Asuntos que no se pudieron revisar (sin detalles técnicos)."""
    return _tabla_html(
        ["Juzgado", "Actor", "Demandado", "Tipo de Juicio", "Número Exp"],
        [[a["juzgado"], a["actor"], a["demandado"], a["tipo_juicio"], a["numero_exp"]]
         for a in pendientes])


def _p(texto):
    return f"<p>{html.escape(texto)}</p>"


def _html(*bloques):
    return ('<html>\n<body style="font-family:Arial,sans-serif;">\n'
            + "\n".join(bloques) + "\n</body>\n</html>\n")


def _enviar(destinatario, asunto, cuerpo, formato="html"):
    msg = MIMEText(cuerpo, formato, "utf-8")
    msg["From"] = config.GMAIL_REMITENTE
    msg["To"] = destinatario
    msg["Subject"] = asunto
    with smtplib.SMTP("smtp.gmail.com", 587) as servidor:
        servidor.starttls()
        servidor.login(config.GMAIL_REMITENTE, config.GMAIL_APP_PASSWORD)
        servidor.send_message(msg)


def correo_abogado(cambios, pendientes, ya_notificado, es_ultimo, proximo, total):
    """Decide qué recibe el abogado después de cada intento.
    Devuelve (asunto, html) o None si en este intento no le toca nada.

    - Hubo cambios: se mandan de inmediato, y si hay asuntos pendientes se
      listan abajo.
    - No hubo cambios y todo se revisó: "Hoy no hubo nuevos asuntos" (o, si
      ya se le había avisado de pendientes, que ya se revisaron sin cambios).
    - No hubo cambios y quedan pendientes: nada, hasta el último reintento;
      ahí se le avisa qué asuntos no se pudieron revisar."""
    fecha = ahora().strftime("%d/%m/%Y")
    asunto = f"Asuntos {fecha}" if not ya_notificado else f"Asuntos {fecha} (actualización {ahora():%H:%M})"

    bloque_pendientes = []
    if pendientes:
        if es_ultimo:
            nota = (f"Los siguientes {len(pendientes)} asunto(s) no se pudieron revisar hoy "
                    f"después de {REINTENTOS} reintentos. Revísalos directamente en BuhoLegal:")
        else:
            nota = (f"Los siguientes {len(pendientes)} asunto(s) no se pudieron revisar. "
                    f"Se volverán a revisar automáticamente a las {proximo:%H:%M}:")
        bloque_pendientes = [_p(nota), _tabla_pendientes(pendientes)]

    if cambios:
        return asunto, _html(_p(f"Asuntos {fecha}"), _tabla_cambios(cambios), *bloque_pendientes)
    if not pendientes:
        if not ya_notificado:
            return asunto, _html(_p(f"{FRASE_SIN_CAMBIOS}."))
        return asunto, _html(_p("Ya se revisaron los asuntos que estaban pendientes. No tuvieron cambios."))
    if es_ultimo:
        if not ya_notificado:
            revisados = total - len(pendientes)
            return asunto, _html(
                _p(f"Se revisaron {revisados} de {total} asuntos y en ninguno hubo acuerdos nuevos."),
                *bloque_pendientes)
        return asunto, _html(*bloque_pendientes)
    return None


def _nota_cuentas(cuentas):
    """'Nota: la cuenta 2 no pudo...' o 'Nota: las cuentas 2 y 3 no pudieron...'"""
    nums = [c.replace("cuenta ", "") for c in cuentas]
    if len(nums) == 1:
        return f"Nota: la cuenta {nums[0]} no pudo iniciar sesión; la cubrió otra cuenta."
    lista = ", ".join(nums[:-1]) + " y " + nums[-1]
    return f"Nota: las cuentas {lista} no pudieron iniciar sesión; las cubrieron otras cuentas."


def _nota_agotadas(cuentas):
    """'Nota: la cuenta 1 dejó de responder…' o 'Nota: las cuentas 1 y 2…'"""
    nums = [c.replace("cuenta ", "") for c in dict.fromkeys(cuentas)]
    if len(nums) == 1:
        sujeto, verbo = f"la cuenta {nums[0]}", "dejó"
    else:
        sujeto, verbo = f"las cuentas {', '.join(nums[:-1])} y {nums[-1]}", "dejaron"
    return (f"Nota: {sujeto} {verbo} de responder a media revisión (probablemente sin "
            f"consultas disponibles hoy); sus asuntos pasaron a otra cuenta.")


def correo_admin(intento, cambios, pendientes, resueltos, total, es_ultimo, proximo, aviso_abogado,
                 cuentas_fallidas=(), cuentas_agotadas=()):
    """Resumen para AVISOS_TECNICOS_DESTINATARIO después de CADA intento."""
    fecha = ahora().strftime("%d/%m/%Y")
    nombre = "Revisión inicial" if intento == 0 else f"Reintento {intento} de {REINTENTOS}"
    lineas = [f"{nombre} ({ahora():%H:%M}).", ""]

    if not pendientes and intento == 0:
        asunto = f"Boletín {fecha}: todo bien"
        lineas += [f"Se revisaron los {total} asuntos sin fallos.",
                   f"Asuntos con cambios: {len(cambios)}."]
        if cuentas_fallidas:
            lineas += ["", _nota_cuentas(cuentas_fallidas)
                       + " Si se repite, revisa su contraseña o si está bloqueada."]
    elif not pendientes:
        asunto = f"Boletín {fecha}: resuelto en el reintento {intento}"
        lineas += [f"Ya se revisaron todos los asuntos pendientes ({resueltos}).",
                   f"Con cambios: {len(cambios)}."]
        if cuentas_fallidas:
            lineas += ["", _nota_cuentas(cuentas_fallidas)]
    else:
        asunto = f"Boletín {fecha}: {len(pendientes)} asunto(s) sin revisar ({nombre.lower()})"
        if intento > 0:
            lineas.append(f"Resueltos en este reintento: {resueltos}.")
        lineas += [f"Siguen sin revisar: {len(pendientes)}.",
                   f"Asuntos con cambios en este intento: {len(cambios)}.", "", "Detalle:"]
        lineas += _DETALLE_TECNICO or ["  (sin detalle)"]
        lineas.append("")
        lineas.append("Ya no habrá más reintentos hoy." if es_ultimo
                      else f"Próximo reintento: {proximo:%H:%M}.")

    if cuentas_agotadas:
        lineas += ["", _nota_agotadas(cuentas_agotadas)]

    lineas += ["", f"Correo al destinatario: {aviso_abogado}."]
    return asunto, "\n".join(lineas)


def buholegal_inactivo(res, filas, filas_pend):
    """True si en la revisión inicial NO se pudo leer ningún asunto y la
    causa parece ser el sitio, no el script:
      - ninguna cuenta pudo abrir BuhoLegal, o
      - alguna cuenta sí entró, pero ninguna página de asunto cargó.
    Si alguna cuenta falló por otra razón (p. ej. BuhoLegal cambió su página
    de login), NO se considera sitio caído: eso hay que arreglarlo en el
    script, y sigue el flujo normal de reintentos."""
    if not filas or len(filas_pend) < len(filas) or res["cambios"]:
        return False
    if any(not f["sitio_no_respondio"] for f in res["fallos_login"]):
        return False
    return bool(res["fallos_login"] or res["fallos"])


def correos_inactivo(total):
    """(correo abogado, correo admin) cuando BuhoLegal está caído."""
    fecha = ahora().strftime("%d/%m/%Y")
    texto = (f"BuhoLegal está inactivo: la página no respondió y hoy no se pudo revisar "
             f"ninguno de los {total} asuntos. Se revisarán automáticamente en la próxima "
             f"revisión diaria (mañana a las 9:07).")
    abogado = (f"Asuntos {fecha}: BuhoLegal inactivo", _html(_p(texto)))
    admin = (f"Boletín {fecha}: BuhoLegal inactivo",
             "\n".join([texto, "", "No se harán reintentos hoy.", "", "Detalle:"]
                       + (_DETALLE_TECNICO or ["  (sin detalle)"])
                       + ["", f'Correo al destinatario: "{abogado[0]}".']))
    return abogado, admin


# ------------------------------------------------------------------
# UNA PASADA: iniciar sesión, repartir y revisar una lista de filas
# ------------------------------------------------------------------

def _clave(hoja, fila):
    """Identifica un asunto por su link y su filtro, no por su número de
    fila: si alguien inserta o borra filas entre reintentos, lo seguimos
    encontrando."""
    return (str(hoja.valor(fila, COL_LINK) or "").strip(),
            str(hoja.valor(fila, COL_FILTRO) or "").strip())


def _mapa_claves(hoja):
    mapa = {}
    for fila in encontrar_filas_con_datos(hoja):
        mapa.setdefault(_clave(hoja, fila), []).append(fila)
    return mapa


def _entrar(browser, n, cuenta, res):
    """Inicia sesión con una cuenta. Regresa la cuenta activa, o None si no
    pudo entrar (y lo registra en res["fallos_login"])."""
    email, etiqueta = cuenta["email"], f"cuenta {n}"
    context = browser.new_context(viewport={"width": 1366, "height": 768})
    page = context.new_page()
    try:
        iniciar_sesion(page, email, cuenta["password"])
    except Exception as e:
        avisar(f"No se pudo iniciar sesión con {email}. Detalle del error:\n{e}",
               f"No se pudo iniciar sesión con la {etiqueta} ({_tipo(e)}).")
        diag = _guardar_diagnostico(page, etiqueta, carpeta="diagnostico_login", prefijo="login")
        if diag and not REGISTRO_PUBLICO:
            print(f"      (HTML del login guardado en {diag})")
        try:
            context.close()
        except Exception:
            pass
        texto = str(e).lower()
        res["fallos_login"].append({
            "email": email, "etiqueta": etiqueta, "tipo": _tipo(e),
            "motivo": str(e).splitlines()[0],
            "sitio_no_respondio": ("goto" in texto) or ("navigating to" in texto),
        })
        return None
    return {"email": email, "etiqueta": etiqueta, "context": context, "page": page,
            "agotada": False, "fallidas": []}


def una_pasada(hoja, filas, cuentas, uso, agotadas_hoy=None):
    """Revisa 'filas'. 'uso' lleva cuántas consultas lleva cada cuenta HOY
    (entre todos los intentos), para no pasar de LIMITE_POR_CUENTA.
    'agotadas_hoy' son las cuentas que ya se agotaron en intentos anteriores:
    se dejan al final de la fila, para usarlas solo si no hay otra."""
    agotadas_hoy = agotadas_hoy if agotadas_hoy is not None else set()
    res = {"cambios": [], "fallos": [], "fallos_login": [], "sin_cupo": [], "activas": 0,
           "agotadas": []}
    if not filas:
        return res

    def cupo(a):
        return max(0, LIMITE_POR_CUENTA - uso[a["email"]])

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=MODO_SILENCIOSO)
        por_entrar = sorted(enumerate(cuentas, start=1),
                            key=lambda x: (x[1]["email"] in agotadas_hoy, uso[x[1]["email"]]))
        activas = []
        movidas = set()    # filas que ya pasaron de una cuenta agotada a otra
        cola = list(filas)

        while cola:
            # --- Iniciar sesión solo con las cuentas necesarias para la cola ---
            utiles = [a for a in activas if not a["agotada"]]
            while por_entrar and sum(cupo(a) for a in utiles) < len(cola):
                n, cuenta = por_entrar.pop(0)
                if uso[cuenta["email"]] >= LIMITE_POR_CUENTA:
                    continue
                a = _entrar(browser, n, cuenta, res)
                if a:
                    activas.append(a)
                    utiles.append(a)

            # --- Repartir parejo sin pasar el límite de cada cuenta ---
            reparto = {a["etiqueta"]: [] for a in utiles}
            for fila in cola:
                libres = [a for a in utiles if len(reparto[a["etiqueta"]]) < cupo(a)]
                if not libres:
                    res["sin_cupo"].append(fila)
                    continue
                reparto[min(libres, key=lambda a: len(reparto[a["etiqueta"]]))["etiqueta"]].append(fila)
            cola = []

            # --- Revisar ---
            for a in utiles:
                mias = sorted(reparto[a["etiqueta"]])
                if not mias:
                    continue
                print(f"\nRevisando {len(mias)} asuntos con la {a['etiqueta']}...")

                def contar(email=a["email"]):
                    uso[email] += 1

                agotada = procesar_filas(a["page"], hoja, mias, res["cambios"], res["fallos"], contar)
                if not agotada:
                    continue
                fallidas, restantes = agotada
                a["agotada"] = True
                a["fallidas"] = [f for f, _ in fallidas]
                agotadas_hoy.add(a["email"])
                for f, err in fallidas:
                    if f in movidas:     # ya había fallado en otra cuenta: se queda como fallo
                        res["fallos"].append(_registrar_fallo(hoja, f, err))
                    else:
                        movidas.add(f)
                        cola.append(f)
                cola.extend(restantes)
                avisar(f"  La {a['etiqueta']} dejó de responder ({SEGUIDOS_PARA_AGOTADA} tiempos de "
                       f"espera seguidos); puede que haya agotado sus consultas del día. "
                       f"{len(fallidas) + len(restantes)} asunto(s) pasan a otra cuenta.")
            cola.sort()

        # Solo se reporta como agotada la cuenta cuyos asuntos fallidos SÍ los
        # pudo leer otra cuenta: eso confirma que el problema era la cuenta y
        # no esos asuntos (o el sitio entero).
        no_leidas = {f["fila"] for f in res["fallos"]} | set(res["sin_cupo"])
        res["agotadas"] = [a["etiqueta"] for a in activas
                           if a["agotada"] and any(f not in no_leidas for f in a["fallidas"])]
        res["activas"] = len(activas)
        for a in activas:
            try:
                a["context"].close()
            except Exception:
                pass
        browser.close()
    return res


def _reporte_consola(res):
    """Resumen de problemas de una pasada. En GitHub solo muestra filas y
    tipos de error; el detalle completo va al correo técnico."""
    if res["fallos_login"]:
        print("\n" + "!" * 64)
        if res["activas"] == 0:
            if all(f["sitio_no_respondio"] for f in res["fallos_login"]):
                print("LA PÁGINA DE BUHOLEGAL PARECE ESTAR CAÍDA O NO RESPONDE.")
            else:
                print("NINGUNA cuenta pudo iniciar sesión. Si se repite, puede que")
                print("BuhoLegal haya cambiado su página de login.")
            print("No se revisó ningún asunto en este intento. Detalle por cuenta:")
        else:
            print("AVISO: algunas cuentas no pudieron iniciar sesión:")
        for f in res["fallos_login"]:
            avisar(f"  - {f['email']}: {f['motivo']}", f"  - {f['etiqueta']}: {f['tipo']}")
        print("!" * 64)

    if res["sin_cupo"]:
        print("\n" + "=" * 64)
        avisar(f"{len(res['sin_cupo'])} asunto(s) NO se revisaron por falta de cupo en las "
               f"cuentas que sí entraron. Filas: " + ", ".join(str(x) for x in sorted(res["sin_cupo"])))
        print("=" * 64)

    if res["fallos"]:
        print("\n" + "=" * 64)
        print(f"ATENCIÓN: {len(res['fallos'])} asunto(s) NO se pudieron leer:")
        for f in res["fallos"]:
            avisar(f"  - Exp {f['numero_exp']}  (fila {f['fila']}) - {f['juzgado']}"
                   f"\n      Motivo: {f['motivo']}",
                   f"  - Fila {f['fila']}")
        print("=" * 64)


# ------------------------------------------------------------------
# PROGRAMA PRINCIPAL
# ------------------------------------------------------------------

def main():
    global config
    config = _cargar_config()
    cuentas = config.CUENTAS_BUHOLEGAL
    _ocultar_en_log_de_github(cuentas)

    ruta_log = _configurar_log()
    if ruta_log:
        print(f"(Registro de esta corrida: {ruta_log})")

    admin = config.AVISOS_TECNICOS_DESTINATARIO
    uso = {c["email"]: 0 for c in cuentas}   # consultas usadas hoy por cuenta
    agotadas_hoy = set()                     # cuentas que dejaron de responder hoy
    abogado_notificado = False
    claves_pendientes = None                 # None = primera pasada (revisar todo)
    total = 0

    for intento in range(REINTENTOS + 1):
        _DETALLE_TECNICO.clear()

        if intento > 0:
            print(f"\nEsperando hasta las {ahora() + timedelta(seconds=ESPERA_REINTENTO):%H:%M}"
                  f" para el reintento {intento} de {REINTENTOS}...")
            time.sleep(ESPERA_REINTENTO)

        # Se vuelve a abrir la hoja en cada intento para leer lo más reciente
        # (alguien pudo editarla mientras tanto).
        hoja = abrir_hoja()
        mapa = _mapa_claves(hoja)

        if claves_pendientes is None:
            filas = sorted(f for fs in mapa.values() for f in fs)
            total = len(filas)
            print(f"Se encontraron {total} asuntos con URL en la hoja.")
            if not filas:
                print("No hay nada que revisar.")
                if admin:
                    _enviar(admin, f"Boletín {ahora():%d/%m/%Y}: la hoja no tiene asuntos con URL",
                            "No se encontraron asuntos con link en la columna K. "
                            "No se envió nada al destinatario.", "plain")
                return
        else:
            filas = sorted(f for c in claves_pendientes for f in mapa.get(c, []))
            print(f"\n=== Reintento {intento} de {REINTENTOS}: {len(filas)} asunto(s) pendiente(s) ===")
            borrados = sum(1 for c in claves_pendientes if c not in mapa)
            if borrados:
                print(f"{borrados} asunto(s) pendiente(s) ya no están en la hoja; se omiten.")

        res = una_pasada(hoja, filas, cuentas, uso, agotadas_hoy)

        saltadas = hoja.guardar() or []
        if saltadas:
            # Alguien movió filas durante la revisión: no se escribieron (para no
            # ponerlas en el asunto equivocado) y se vuelven a revisar.
            print(f"\nAVISO: las filas {saltadas} cambiaron de lugar durante la revisión;"
                  " se volverán a revisar.")
            res["cambios"] = [c for c in res["cambios"] if c["fila"] not in saltadas]

        _reporte_consola(res)

        filas_pend = sorted({f["fila"] for f in res["fallos"]} | set(res["sin_cupo"]) | set(saltadas))
        pendientes = [_datos_asunto(hoja, f) for f in filas_pend]
        claves_pendientes = list(dict.fromkeys(_clave(hoja, f) for f in filas_pend))
        resueltos = len(filas) - len(filas_pend)
        es_ultimo = not pendientes or intento == REINTENTOS
        proximo = None if es_ultimo else ahora() + timedelta(seconds=ESPERA_REINTENTO)

        print(f"\nCambios en este intento: {len(res['cambios'])}. Sin revisar: {len(pendientes)}.")

        # --- BuhoLegal caído: avisar a los dos y no reintentar ---
        if intento == 0 and buholegal_inactivo(res, filas, filas_pend):
            print("\nBUHOLEGAL ESTÁ INACTIVO: no se pudo leer ningún asunto."
                  " No se reintentará hoy; se revisa en la corrida de mañana.")
            correo_ab, correo_adm = correos_inactivo(total)
            _enviar(config.GMAIL_DESTINATARIO, *correo_ab)
            if admin:
                try:
                    _enviar(admin, *correo_adm, "plain")
                except Exception as e:
                    print(f"No se pudo enviar el correo técnico ({_tipo(e)}).")
            return

        # --- Abogado ---
        correo = correo_abogado(res["cambios"], pendientes, abogado_notificado,
                                es_ultimo, proximo, total)
        if correo:
            _enviar(config.GMAIL_DESTINATARIO, *correo)
            abogado_notificado = True
            aviso_abogado = f'"{correo[0]}"'
            print("Correo enviado al destinatario.")
        else:
            aviso_abogado = "no se envió (se espera al siguiente reintento)"
            print("No se envió correo al destinatario en este intento.")

        # --- Administrador: después de cada intento ---
        if admin:
            try:
                _enviar(admin, *correo_admin(intento, res["cambios"], pendientes, resueltos,
                                             total, es_ultimo, proximo, aviso_abogado,
                                             [f["etiqueta"] for f in res["fallos_login"]],
                                             res["agotadas"]), "plain")
            except Exception as e:
                print(f"No se pudo enviar el correo técnico ({_tipo(e)}).")

        if es_ultimo:
            break

    if not claves_pendientes:
        print("\nSin pendientes: todos los asuntos se revisaron correctamente.")
    else:
        print(f"\n{len(claves_pendientes)} asunto(s) quedaron sin revisar hoy.")


if __name__ == "__main__":
    main()
