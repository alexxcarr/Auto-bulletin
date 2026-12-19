# Correr el boletín en la nube (GitHub Actions + Google Sheets)

Resultado final: todos los días a las 9:07 am (hora del centro de México) GitHub corre el script en sus servidores, actualiza la hoja de Google Sheets y manda el correo. Tu computadora puede estar apagada.

## Qué cuenta hace qué

| Cuenta | Para qué se usa | Qué NO debe tener |
|---|---|---|
| **Cuenta principal** (la tuya con la que trabajas los asuntos; si el despacho tiene cuenta propia de Google, esa) | Es dueña de la hoja de Google Sheets y del proyecto de Google Cloud | — |
| **Cuenta extra** (la que creaste) | Solo **envía** los correos, con una contraseña de aplicación | Acceso a la hoja. Así, si esa contraseña se filtrara, solo expondría un buzón vacío, no los expedientes |
| **Bot** (`boletin-bot@...`), se crea en el paso 2 | Lee y escribe la hoja | Acceso a cualquier otro archivo de tu Drive |

## Cómo quedan protegidos los datos (también con el repo público)

| Qué | Dónde vive | ¿Visible si el repo es público? |
|---|---|---|
| Código del script | GitHub | Sí. No contiene ningún dato privado |
| Contraseñas de BuhoLegal y Gmail | *Secrets* de GitHub (cifrados) | No. Nadie los puede leer de vuelta, ni tú. Los forks y los *pull requests* de otras personas no los reciben |
| Hoja con expedientes, nombres y acuerdos | Google Sheets, con acceso restringido | No. Solo las personas que agregues y el bot |
| Acceso del bot a Google | No existe llave ni archivo | No. Google solo acepta corridas de **este** repositorio (por su número de ID), desde la rama `main`. Un fork tiene otro ID y no obtiene acceso |
| Registro de cada corrida | GitHub Actions | **Sí, es público.** Por eso el script solo imprime números de fila y tipos de error. Nunca imprime expedientes, juzgados, tocas, correos ni URLs |
| Detalle de los problemas (qué expediente falló y por qué) | Correo a `AVISOS_TECNICOS_DESTINATARIO` | No, llega a tu correo |
| HTML de diagnóstico | No se guarda: el servidor de GitHub se borra al terminar | — |

Dos cosas que solo pasan con un repo **público**:

- **Pausa de la programación por inactividad.** Si en 60 días nadie hace un cambio en el repo, GitHub pausa la programación diaria. Te avisa por correo antes; para reactivarla, entra a **Actions → Boletín diario → Enable workflow**.
- **El ID del repo.** Google identifica al repo por su número de ID, que no cambia si solo cambias la visibilidad de privado a público. Si en vez de eso creas un repo nuevo, cambia el `REPO_ID` en el paso 2.

## Paso 1. Pasar el Excel a Google Sheets (en tu cuenta principal)

1. Entra a [drive.google.com](https://drive.google.com) con tu **cuenta principal**. Revisa arriba a la derecha que sea esa y no la extra.
2. Clic en **+ Nuevo → Subir archivo** y elige tu `Control_Asuntos.xlsx`.
3. Cuando termine de subir, dale doble clic. Se abre una vista previa con el letrero `.XLSX` junto al nombre.
4. Menú **Archivo → Guardar como Hojas de cálculo de Google**. Se abre una pestaña nueva con la versión de Google, sin el letrero `.XLSX`. **Desde ahora trabajas solo en esta.**
5. En esa versión nueva, menú **Archivo → Configuración** (este menú no existe en la app de Hojas de cálculo del celular: hazlo desde un navegador; en iPhone, Safari con "Solicitar sitio web de escritorio"):
   - **Configuración regional:** México.
   - **Zona horaria:** (GMT-06:00) Ciudad de México.
   - Clic en **Guardar configuración**.
6. Revisa las fechas de la columna F:
   - Clic en la letra **F** (selecciona la columna completa).
   - Menú **Formato → Número → Fecha**.
   - Mira las fechas: una fecha real se alinea a la **derecha**. Si alguna queda a la izquierda es texto, y el script pensaría que cambió todos los días. Vuelve a escribirla a mano (por ejemplo `14/12/2026`).
7. Mira el nombre de la pestaña abajo a la izquierda (por ejemplo `Hoja1`). Anótalo **exacto**, con mayúsculas y espacios.
8. Copia el **ID** de la hoja. Está en la barra de direcciones, entre `/d/` y `/edit`:
   `https://docs.google.com/spreadsheets/d/`**`1AbC...xYz`**`/edit`
   Guárdalo; lo pegas en el paso 5.
9. Regresa a Drive y borra el archivo `.xlsx` que subiste (el que tiene el ícono verde de Excel). Clic derecho → **Mover a la papelera**. Luego ve a **Papelera → Vaciar papelera**. Así no quedan dos copias.
10. Revisa quién tiene acceso: en la hoja, botón **Compartir** (arriba a la derecha).
    - **Acceso general** debe decir **Restringido**. **No** uses "Cualquier persona que tenga el vínculo": cualquiera que reciba o encuentre el enlace vería los expedientes, sin dejar rastro de quién fue.
    - Agrega por correo, una por una, a las personas que deben verla (por ejemplo el abogado).
    - Clic en el engrane ⚙ de esa ventana y desmarca **"Los editores pueden cambiar permisos y compartir"**. Así nadie más puede reenviar el acceso.

## Paso 2. Crear el bot en Google Cloud (en tu cuenta principal, ~10 min)

### 2.1 Crear el proyecto

1. Entra a [console.cloud.google.com](https://console.cloud.google.com) con tu **cuenta principal**. Si es la primera vez, acepta los términos. **No** necesitas poner tarjeta: nada de lo que vamos a crear tiene costo.
2. Arriba a la izquierda, junto al logo de Google Cloud, hay un selector de proyecto. Clic ahí → **Proyecto nuevo**.
3. **Nombre del proyecto:** `boletin-judicial`. Deja "Ubicación" como está. Clic en **Crear**.
4. Espera unos segundos a que aparezca la notificación y vuelve a abrir el selector de proyecto. Elige `boletin-judicial`.
5. En la página de inicio del proyecto, busca la tarjeta **Información del proyecto** y copia el **ID del proyecto**. Puede ser distinto del nombre, por ejemplo `boletin-judicial-448812`.

### 2.2 Abrir Cloud Shell

1. Arriba a la derecha, clic en el ícono **`>_`** ("Activar Cloud Shell").
2. Abajo se abre una terminal. La primera vez pide **Continuar** y luego **Autorizar**: acéptalo. Es tu propia cuenta autorizando a esa terminal.
3. Espera a que aparezca una línea que termina en `$`.

### 2.3 Pegar los comandos

1. Copia **todo** el bloque de abajo en un editor de texto (Notas, Bloc de notas).
2. En la primera línea, cambia `PEGA_AQUI_EL_ID_DEL_PROYECTO` por el ID que copiaste en 2.1.5. Deja las comillas.
3. Pega el bloque completo en Cloud Shell (clic derecho → Pegar, o Ctrl+V / Cmd+V) y presiona **Enter**.

```bash
PROJECT_ID="PEGA_AQUI_EL_ID_DEL_PROYECTO"
REPO_ID=1459733292   # número fijo del repo alexxcarr/Auto-bulletin

gcloud config set project "$PROJECT_ID"
PROJECT_NUMBER=$(gcloud projects describe "$PROJECT_ID" --format='value(projectNumber)')

# 1) Encender las APIs necesarias (Sheets y las de identidad)
gcloud services enable sheets.googleapis.com iam.googleapis.com iamcredentials.googleapis.com sts.googleapis.com

# 2) Crear el bot (cuenta de servicio). No tiene ningún permiso propio.
gcloud iam service-accounts create boletin-bot --display-name="Bot boletín judicial"

# 3) Decirle a Google que confíe en GitHub Actions...
gcloud iam workload-identity-pools create github \
  --location=global --display-name="GitHub Actions"

# 4) ...pero SOLO en este repo y SOLO desde la rama main
gcloud iam workload-identity-pools providers create-oidc auto-bulletin \
  --location=global --workload-identity-pool=github --display-name="Auto-bulletin" \
  --issuer-uri="https://token.actions.githubusercontent.com" \
  --attribute-mapping="google.subject=assertion.sub,attribute.repository_id=assertion.repository_id" \
  --attribute-condition="assertion.repository_id=='${REPO_ID}' && assertion.ref=='refs/heads/main'"

# 5) Permitir que las corridas de ese repo actúen como el bot
gcloud iam service-accounts add-iam-policy-binding \
  "boletin-bot@${PROJECT_ID}.iam.gserviceaccount.com" \
  --role=roles/iam.workloadIdentityUser \
  --member="principalSet://iam.googleapis.com/projects/${PROJECT_NUMBER}/locations/global/workloadIdentityPools/github/attribute.repository_id/${REPO_ID}"

echo
echo "=============== COPIA ESTAS DOS LÍNEAS ==============="
echo "GCP_WORKLOAD_IDENTITY_PROVIDER = projects/${PROJECT_NUMBER}/locations/global/workloadIdentityPools/github/providers/auto-bulletin"
echo "GCP_SERVICE_ACCOUNT            = boletin-bot@${PROJECT_ID}.iam.gserviceaccount.com"
```

### 2.4 Revisar que salió bien

- Verás varias líneas como `Operation ... finished successfully` o `Created ...`.
- Al final aparecen las dos líneas bajo `COPIA ESTAS DOS LÍNEAS`. Cópialas en tus notas: las usas en los pasos 3 y 5.
- Si aparece **`already exists`**, es porque ese paso ya se había hecho (por ejemplo, si pegaste el bloque dos veces). No pasa nada.
- Si aparece **`PERMISSION_DENIED`** o **`billing`**, revisa que el ID del proyecto de la primera línea sea correcto y que estés con tu cuenta principal.

## Paso 3. Compartir la hoja con el bot

En la hoja: **Compartir** y pega el correo `boletin-bot@...iam.gserviceaccount.com` (la segunda línea del paso 2). Elige **Editor**, desmarca **Notificar a las personas** y da clic en **Compartir**.

## Paso 4. Contraseña de aplicación en la cuenta extra

1. Entra con la **cuenta extra** a [myaccount.google.com/security](https://myaccount.google.com/security) y activa la **Verificación en 2 pasos**.
2. Ve a [myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords), escribe un nombre (por ejemplo `Boletin`) y da clic en **Crear**.
3. Copia las 16 letras que aparecen. Google no las vuelve a mostrar.

## Paso 5. Guardar los secretos en GitHub

En tu repo: **Settings → Secrets and variables → Actions**.

Pestaña **Secrets → New repository secret**, uno por uno:

| Nombre | Valor |
|---|---|
| `BUHOLEGAL_CUENTAS` | `[{"email": "cuenta1@...", "password": "..."}, {"email": "cuenta2@...", "password": "..."}]` (con comillas dobles, tal cual) |
| `GMAIL_REMITENTE` | el correo de la cuenta extra |
| `GMAIL_APP_PASSWORD` | las 16 letras del paso 4 |
| `GMAIL_DESTINATARIO` | quien recibe el aviso de cambios. **Para la primera corrida pon tu propio correo** |
| `AVISOS_TECNICOS_DESTINATARIO` | tu correo: aquí llega el resumen de cada corrida y el detalle cuando algo falla |
| `GOOGLE_SHEET_ID` | el ID del paso 1.8 |
| `GCP_WORKLOAD_IDENTITY_PROVIDER` | la primera línea del paso 2 |
| `GCP_SERVICE_ACCOUNT` | la segunda línea del paso 2 |

Pestaña **Variables → New repository variable**: `NOMBRE_HOJA` = el nombre de la pestaña del paso 1.7. Si se llama `Hoja1`, puedes omitirla.

Después:

- **Borra cualquier `config.py` de tu computadora.** El script ya no lo usa, y así no queda ningún archivo con tus contraseñas.
- Activa la verificación en 2 pasos en tu cuenta de GitHub.
- No agregues colaboradores con permiso de escritura. Quien pueda modificar el workflow podría hacer que imprima los secretos.

## Paso 6. Llevar los cambios a `main`

GitHub solo corre las programaciones que están en la rama principal, y Google (paso 2) solo acepta corridas desde `main`. Une la rama `claude/adoring-allen-k61z68` a `main` con un *Pull Request* y **Merge**.

## Paso 7. Primera corrida (a mano)

1. En el repo: pestaña **Actions → Boletín diario → Run workflow → Run workflow**.
2. Abre la corrida y luego el paso **Revisar boletín**. Debes ver `Se encontraron N asuntos con URL en la hoja` y una línea por fila.
3. Revisa la hoja: las filas que cambiaron quedan en amarillo, con fecha y acuerdo nuevos.
4. Revisa tu correo. La primera vez puede llegar a spam: márcalo como "No es spam".
5. Si todo está bien, cambia el secret `GMAIL_DESTINATARIO` al correo del abogado.

Desde ese momento corre solo todos los días a las 9:07 am. Puede empezar unos minutos tarde si GitHub está saturado. Si GitHub no la lanza, el mismo workflow lo vuelve a intentar a las 9:37 y a las 10:37; si ese día ya hubo una corrida exitosa, esos respaldos terminan sin hacer nada. Si lo corres a mano (**Run workflow**), siempre corre y gasta consultas de BuhoLegal: evita hacerlo si ese día ya corrió. Si una corrida falla, GitHub te avisa por correo.

## Qué correos llegan y a quién

Si un asunto no se puede revisar, el script vuelve a intentar **solo ese asunto** cada hora, hasta 3 veces (9:07, 10:07, 11:07 y 12:07).

| Qué pasó | Abogado (`GMAIL_DESTINATARIO`) | Tú (`AVISOS_TECNICOS_DESTINATARIO`) |
|---|---|---|
| Todo se revisó, sin cambios | "Hoy no hubo nuevos asuntos" | "Todo bien" |
| Todo se revisó, con cambios | Tabla de cambios | "Todo bien" |
| Algo falló y nada cambió | Nada mientras se reintenta. Si se resuelve: su correo normal. Si sigue fallando en el 3.er reintento: qué asuntos no se pudieron revisar | Un correo después de cada intento: si ya se resolvió o no, con el detalle |
| Algo cambió y algo falló | Desde el primer correo: los cambios y la lista de los que fallaron. Después, una actualización cuando un pendiente se resuelve o al llegar al 3.er reintento | Un correo después de cada intento |
| **BuhoLegal caído** (no se pudo leer ningún asunto) | "BuhoLegal está inactivo…". No hay reintentos ese día: se revisa en la corrida del día siguiente | El mismo aviso, con el detalle técnico |

Al abogado nunca le llegan detalles técnicos (motivos de error). Para probar sin esperar horas, crea las variables `REINTENTOS` y `MINUTOS_ENTRE_REINTENTOS` (por ejemplo `1` y `2`) y bórralas después.

## Si algo falla

| Lo que ves | Causa probable |
|---|---|
| `Faltan estas variables...` | Falta ese secret, o tiene otro nombre (revisa mayúsculas) |
| Falla en "Acceso a Google Sheets" | Revisa los dos secrets `GCP_*`, y que corriste el workflow desde `main` |
| `PERMISSION_DENIED` / `403` al abrir la hoja | No compartiste la hoja con el bot (paso 3) |
| `WorksheetNotFound` | `NOMBRE_HOJA` no coincide con el nombre de la pestaña |
| Ninguna cuenta pudo iniciar sesión | BuhoLegal podría estar bloqueando servidores en la nube. El detalle llega a `AVISOS_TECNICOS_DESTINATARIO` |
| Todas las filas salen como "CAMBIO" cada día | Alguna fecha de la columna F es texto, no fecha (paso 1.6) |
