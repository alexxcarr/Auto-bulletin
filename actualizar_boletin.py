"""
actualizar_boletin.py

Revisa automáticamente los 46 asuntos del boletín judicial en BuhoLegal
y actualiza el Excel de control SOLO cuando detecta un cambio en la
fecha de publicación o en el último acuerdo.

Cómo funciona, en resumen:
  1. Abre el Excel y busca todas las filas que tengan una URL en la
     columna LINKS (columna K).
  2. Reparte esas filas entre tus 2 cuentas de BuhoLegal (para no
     pasarte del límite de 30 consultas gratis por cuenta al día).
  3. Con un navegador automático (Playwright) inicia sesión y visita
     cada URL, leyendo la fecha y el texto del último acuerdo.
  4. Si algo cambió respecto a lo que ya había en el Excel, actualiza
     esas dos celdas, pinta la fila y la agrega a la lista de cambios.
  5. Al final guarda el Excel y, si hubo cambios, te envía un correo
     de Gmail con el resumen.

Antes de usarlo:
  - Instala las librerías:  pip install openpyxl playwright
  - Instala el navegador de Playwright:  playwright install chromium
  - Copia config_ejemplo.py como config.py y llena tus datos reales
    (NUNCA compartas ni subas config.py a ningún lado público).
"""

import os
import sys
import re
import time
import html
from datetime import datetime

import openpyxl
from openpyxl.styles import PatternFill
from playwright.sync_api import sync_playwright, expect
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

import config  # tus credenciales y rutas (archivo local, no se comparte)


# ------------------------------------------------------------------
# CONFIGURACIÓN GENERAL — ajusta aquí si algo de tu Excel cambia
# ------------------------------------------------------------------

URL_LOGIN = "https://www.buholegal.com/login/"

# Columnas del Excel (A=1, B=2, C=3 ... según el orden de tu archivo)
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
FILA_FIN = 200            # hasta dónde buscamos (de sobra para 46 asuntos)

# Deja margen bajo el límite real de 30 consultas gratis por cuenta
LIMITE_POR_CUENTA = 28

# Ver el navegador mientras trabaja (útil la primera vez para revisar
# que todo funcione bien). Cuando ya confíes en que funciona, cambia
# esto a True para que corra en segundo plano sin abrir ventanas.
MODO_SILENCIOSO = True

RELLENO_CAMBIO = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")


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


def encontrar_filas_con_datos(ws):
    """Regresa la lista de números de fila que tienen una URL en la columna LINKS."""
    filas = []
    for fila in range(FILA_INICIO, FILA_FIN + 1):
        link = ws.cell(row=fila, column=COL_LINK).value
        if link and str(link).strip().lower().startswith("http"):
            filas.append(fila)
    return filas


def construir_tabla_html(cambios):
    """Arma una tabla HTML con los asuntos que cambiaron, igual al formato
    que ya usas para avisarle al abogado."""
    encabezados = ["Juzgado", "Actor", "Demandado", "Tipo de Juicio", "Número Exp",
                   "Fecha publicación acuerdo", "Ultimo acuerdo"]

    estilo_celda = "border:1px solid #999999; padding:6px; font-family:Arial,sans-serif; font-size:13px; vertical-align:top;"
    estilo_encabezado = estilo_celda + " background-color:#d9d9d9; font-weight:bold; text-align:left;"

    filas_html = ""
    for c in cambios:
        valores = [c["juzgado"], c["actor"], c["demandado"], c["tipo_juicio"],
                   c["numero_exp"], c["fecha"], c["acuerdo"]]
        celdas = "".join(f'<td style="{estilo_celda}">{html.escape(str(v or ""))}</td>' for v in valores)
        filas_html += f"<tr>{celdas}</tr>\n"

    encabezado_html = "".join(f'<th style="{estilo_encabezado}">{html.escape(h)}</th>' for h in encabezados)

    return f"""\
<html>
<body style="font-family:Arial,sans-serif;">
<p>Asuntos {datetime.now().strftime('%d/%m/%Y')}</p>
<table style="border-collapse:collapse;">
<tr>{encabezado_html}</tr>
{filas_html}
</table>
</body>
</html>
"""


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


def enviar_correo_cambios(cambios):
    """Envía por Gmail un correo con una tabla de los asuntos que cambiaron hoy."""
    msg = MIMEMultipart()
    msg["From"] = config.GMAIL_REMITENTE
    msg["To"] = config.GMAIL_DESTINATARIO
    msg["Subject"] = f"Asuntos {datetime.now().strftime('%d/%m/%Y')}"
    msg.attach(MIMEText(construir_tabla_html(cambios), "html"))

    with smtplib.SMTP("smtp.gmail.com", 587) as servidor:
        servidor.starttls()
        servidor.login(config.GMAIL_REMITENTE, config.GMAIL_APP_PASSWORD)
        servidor.send_message(msg)


def _registrar_fallo(ws, fila, error):
    """Arma el registro de un asunto que no se pudo leer, para el aviso en
    consola (NO para el correo, que va al abogado principal)."""
    return {
        "fila": fila,
        "numero_exp": ws.cell(row=fila, column=COL_NUM_EXP).value,
        "juzgado": ws.cell(row=fila, column=COL_JUZGADO).value,
        "motivo": str(error).splitlines()[0],
    }


def procesar_filas(page, ws, filas, cambios, fallos):
    """Revisa una lista de filas con una página YA logueada. Registra los
    cambios en 'cambios' y los asuntos que no se pudieron leer en 'fallos'.
    El login y el manejo del navegador los hace main()."""
    for fila in filas:
        url = ws.cell(row=fila, column=COL_LINK).value
        palabra_clave = ws.cell(row=fila, column=COL_FILTRO).value

        if palabra_clave and str(palabra_clave).strip():
            # Asunto con link compartido (varias "tocas" en la misma página).
            try:
                fecha_texto, acuerdo_nuevo = extraer_datos_asunto_filtrado(page, url, str(palabra_clave).strip())
                fecha_nueva = texto_a_fecha(fecha_texto)
            except Exception as e:
                print(f"  Fila {fila}: no se pudo leer con filtro '{palabra_clave}' ({e})")
                fallos.append(_registrar_fallo(ws, fila, e))
                continue
        else:
            try:
                fecha_texto, acuerdo_nuevo = extraer_datos_asunto(page, url)
                fecha_nueva = texto_a_fecha(fecha_texto)
            except Exception as e:
                print(f"  Fila {fila}: no se pudo leer la página ({e})")
                fallos.append(_registrar_fallo(ws, fila, e))
                continue

        fecha_actual = ws.cell(row=fila, column=COL_FECHA).value
        acuerdo_actual = ws.cell(row=fila, column=COL_ACUERDO).value

        cambio_fecha = fecha_actual != fecha_nueva
        cambio_acuerdo = (acuerdo_actual or "").strip() != acuerdo_nuevo.strip()

        if cambio_fecha or cambio_acuerdo:
            ws.cell(row=fila, column=COL_FECHA).value = fecha_nueva
            ws.cell(row=fila, column=COL_ACUERDO).value = acuerdo_nuevo
            for col in range(1, COL_LINK + 1):
                ws.cell(row=fila, column=col).fill = RELLENO_CAMBIO

            cambios.append({
                "numero_exp": ws.cell(row=fila, column=COL_NUM_EXP).value,
                "juzgado": ws.cell(row=fila, column=COL_JUZGADO).value,
                "actor": ws.cell(row=fila, column=COL_ACTOR).value,
                "demandado": ws.cell(row=fila, column=COL_DEMANDADO).value,
                "tipo_juicio": ws.cell(row=fila, column=COL_TIPO_JUICIO).value,
                "fecha": fecha_texto,
                "acuerdo": acuerdo_nuevo,
            })
            print(f"  Fila {fila}: CAMBIO detectado.")
        else:
            print(f"  Fila {fila}: sin cambios.")

        time.sleep(1.5)  # pausa breve para no saturar el sitio


def repartir(lista, partes):
    """Reparte una lista en 'partes' grupos lo más parejos posible."""
    grupos = [[] for _ in range(partes)]
    for i, elemento in enumerate(lista):
        grupos[i % partes].append(elemento)
    return grupos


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


def _redistribuir(pendientes, trabajadores, no_revisadas):
    """Reparte las filas 'pendientes' (de cuentas que no entraron) entre las
    cuentas activas, sin pasar del límite seguro por cuenta. Las que no quepan
    se registran en 'no_revisadas'."""
    for fila in pendientes:
        candidatos = [t for t in trabajadores if len(t["filas"]) < LIMITE_POR_CUENTA]
        if not candidatos:
            no_revisadas.append(fila)
            continue
        elegido = min(candidatos, key=lambda t: len(t["filas"]))
        elegido["filas"].append(fila)


def main():
    ruta_log = _configurar_log()
    if ruta_log:
        print(f"(Registro de esta corrida: {ruta_log})")

    wb = openpyxl.load_workbook(config.RUTA_EXCEL)
    ws = wb[config.NOMBRE_HOJA]

    filas = encontrar_filas_con_datos(ws)
    print(f"Se encontraron {len(filas)} asuntos con URL en el Excel.")

    cuentas = config.CUENTAS_BUHOLEGAL
    if len(filas) > LIMITE_POR_CUENTA * len(cuentas):
        print(f"AVISO: tienes más asuntos que el límite seguro de {len(cuentas)} cuenta(s) combinadas.")

    grupos = repartir(filas, len(cuentas))

    cambios = []
    fallos = []
    fallos_login = []
    no_revisadas_capacidad = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=MODO_SILENCIOSO)

        # --- Fase 1: iniciar sesión en cada cuenta que tiene asuntos ---
        trabajadores = []   # cuentas que SÍ entraron, con su página y sus filas
        pendientes = []     # filas de cuentas que NO entraron (para redistribuir)

        for cuenta, filas_cuenta in zip(cuentas, grupos):
            if not filas_cuenta:
                continue
            email = cuenta["email"]
            context = browser.new_context(viewport={"width": 1366, "height": 768})
            page = context.new_page()
            try:
                iniciar_sesion(page, email, cuenta["password"])
            except Exception as e:
                print(f"No se pudo iniciar sesión con {email}. Detalle del error:\n{e}")
                diag = _guardar_diagnostico(page, email, carpeta="diagnostico_login", prefijo="login")
                if diag:
                    print(f"      (HTML del login guardado en {diag})")
                try:
                    context.close()
                except Exception:
                    pass
                texto = str(e).lower()
                fallos_login.append({
                    "email": email,
                    "num_asuntos": len(filas_cuenta),
                    "motivo": str(e).splitlines()[0],
                    "sitio_no_respondio": ("goto" in texto) or ("navigating to" in texto),
                })
                pendientes.extend(filas_cuenta)
                continue
            trabajadores.append({"email": email, "context": context,
                                 "page": page, "filas": list(filas_cuenta)})

        # --- Redistribuir las filas de las cuentas que no entraron ---
        if pendientes:
            if trabajadores:
                print(f"\nRedistribuyendo {len(pendientes)} asunto(s) de cuenta(s) que no "
                      f"entraron entre las {len(trabajadores)} cuenta(s) activa(s)...")
                _redistribuir(pendientes, trabajadores, no_revisadas_capacidad)
            else:
                no_revisadas_capacidad.extend(pendientes)  # no entró nadie

        # --- Fase 2: revisar las filas de cada cuenta activa ---
        for t in trabajadores:
            print(f"\nRevisando {len(t['filas'])} asuntos con la cuenta {t['email']}...")
            procesar_filas(t["page"], ws, sorted(t["filas"]), cambios, fallos)
            try:
                t["context"].close()
            except Exception:
                pass

        browser.close()

    wb.save(config.RUTA_EXCEL)
    print(f"\nExcel guardado. Total de cambios detectados: {len(cambios)}")

    if cambios:
        enviar_correo_cambios(cambios)
        print("Correo de aviso enviado.")
    else:
        print("No hubo cambios hoy, no se envió correo.")

    # ----------------------------------------------------------------
    # Avisos SOLO en consola (el correo es para el abogado principal).
    # ----------------------------------------------------------------
    ninguna_entro = len(trabajadores) == 0 and len(fallos_login) > 0
    sitio_caido = ninguna_entro and all(f["sitio_no_respondio"] for f in fallos_login)

    # 1) Cuentas que no pudieron iniciar sesión.
    if fallos_login:
        print("\n" + "!" * 64)
        if sitio_caido:
            print("LA PÁGINA DE BUHOLEGAL PARECE ESTAR CAÍDA O NO RESPONDE.")
            print("Ninguna cuenta pudo abrir el sitio, así que NO se revisó ningún")
            print("asunto y el Excel quedó igual. Vuelve a correr el programa más")
            print("tarde, cuando el sitio se recupere.")
        elif ninguna_entro:
            print("NINGUNA cuenta pudo iniciar sesión: NO se revisó ningún asunto y el")
            print("Excel quedó igual. Esto suele pasar cuando BuhoLegal cambia la página")
            print("de login. Revisa el HTML guardado en la carpeta diagnostico_login\\")
            print("y avisa a quien mantiene el script. Detalle por cuenta:")
            for f in fallos_login:
                print(f"  - {f['email']}: {f['motivo']}")
        else:
            print("AVISO: algunas cuentas no pudieron iniciar sesión:")
            for f in fallos_login:
                print(f"  - {f['email']}: no entró ({f['num_asuntos']} asunto(s) suyos).")
                print(f"      Motivo: {f['motivo']}")
            print("  -> Sus asuntos se redistribuyeron a las cuentas que sí entraron.")
        print("!" * 64)

    # 2) Asuntos que no cupieron en ninguna cuenta activa (por límite de consultas).
    if no_revisadas_capacidad and len(trabajadores) > 0:
        print("\n" + "=" * 64)
        print(f"ATENCIÓN: {len(no_revisadas_capacidad)} asunto(s) NO se revisaron por falta")
        print("de cupo en las cuentas activas (límite de consultas por cuenta).")
        print("  Filas: " + ", ".join(str(x) for x in sorted(no_revisadas_capacidad)))
        print("Revísalos a mano o corre de nuevo cuando la otra cuenta vuelva a entrar.")
        print("=" * 64)

    # 3) Asuntos que sí se intentaron pero no se pudieron leer.
    if fallos:
        print("\n" + "=" * 64)
        print(f"ATENCIÓN: {len(fallos)} asunto(s) NO se pudieron revisar hoy.")
        print("Revísalos a mano en BuhoLegal:")
        for f in fallos:
            print(f"  - Exp {f['numero_exp']}  (fila {f['fila']}) - {f['juzgado']}")
            print(f"      Motivo: {f['motivo']}")
        print("=" * 64)

    # 4) Éxito real: solo si no hubo NINGÚN problema.
    if not fallos and not fallos_login and not no_revisadas_capacidad:
        print("Sin fallos: todos los asuntos se revisaron correctamente.")


if __name__ == "__main__":
    main()
