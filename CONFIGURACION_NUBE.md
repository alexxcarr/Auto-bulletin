# Correr el boletín en la nube (GitHub Actions + Google Sheets)

Resultado final: todos los días a las 10:00 am (hora del centro de México) GitHub corre el script en sus servidores, actualiza la hoja de Google Sheets y manda el correo. Tu computadora puede estar apagada.

## Cómo quedan protegidos los datos

| Qué | Dónde vive | Quién lo puede ver |
|---|---|---|
| Hoja con expedientes, nombres y acuerdos | Google Sheets, con acceso **restringido** | Las personas que tú agregues y el bot, que solo ve **esta hoja** |
| Contraseñas de BuhoLegal y Gmail | *Secrets* de GitHub (cifrados) | Nadie los puede leer de vuelta, ni tú. Solo el workflow los recibe al correr, y en el registro aparecen como `***` |
| Acceso del bot a Google | No hay llave ni archivo de contraseña | Google le da acceso solo a corridas de **este repositorio**, desde la rama `main`, y ese acceso caduca en 1 hora |

Decisiones que tomamos y por qué:

- **No se descarga ninguna llave JSON de Google.** Usamos *Workload Identity Federation*: GitHub demuestra ante Google que la corrida viene de tu repo y Google le presta acceso temporal. Si alguien copiara el repo, no obtendría acceso a nada.
- **El bot no tiene acceso a tu Drive.** Es una "cuenta de servicio" (un usuario robot de Google) sin permisos propios. Solo puede abrir lo que compartas con él, y vas a compartirle una sola hoja.
- **El diagnóstico se borra solo.** El HTML de diagnóstico, que puede contener datos de asuntos, se guarda únicamente si algo falla, y GitHub lo borra a los 3 días.

## Paso 1. Pasar el Excel a Google Sheets

1. En [drive.google.com](https://drive.google.com): **Nuevo → Subir archivo** y elige `Control_Asuntos.xlsx`.
2. Ábrelo y ve a **Archivo → Guardar como Hojas de cálculo de Google**. Desde ahora trabajas en esa copia.
3. En **Archivo → Configuración**, pon la **Configuración regional** en "México" y la **Zona horaria** en "(GMT-06:00) Ciudad de México".
4. Revisa la columna F: selecciónala y aplica **Formato → Número → Fecha**. Si algún valor queda alineado a la izquierda, es texto y no fecha: vuelve a escribirlo.
5. Anota el nombre de la pestaña de abajo (por ejemplo `Hoja1`).
6. Copia el **ID** de la hoja. Es la parte de la URL entre `/d/` y `/edit`:
   `https://docs.google.com/spreadsheets/d/`**`ESTE_ES_EL_ID`**`/edit`
7. Borra el `.xlsx` que subiste a Drive y vacía la papelera, para que no queden dos copias.
8. Revisa el acceso: botón **Compartir → Acceso general: Restringido**. En el engrane ⚙ de esa ventana, desmarca "Los editores pueden cambiar permisos y compartir".

## Paso 2. Crear el bot en Google Cloud (una sola vez, ~10 min)

1. Entra a [console.cloud.google.com](https://console.cloud.google.com) con tu cuenta de Google y crea un proyecto (por ejemplo `boletin-judicial`). Es gratis: este uso no genera cobros.
2. Arriba a la derecha abre **Cloud Shell** (el ícono `>_`). Es una terminal en tu navegador.
3. Pega este bloque completo y presiona Enter:

```bash
PROJECT_ID=$(gcloud config get-value project)
PROJECT_NUMBER=$(gcloud projects describe "$PROJECT_ID" --format='value(projectNumber)')
REPO_ID=1459733292   # ID fijo del repo alexxcarr/Auto-bulletin (no cambia aunque lo renombres)

gcloud services enable sheets.googleapis.com iam.googleapis.com iamcredentials.googleapis.com sts.googleapis.com

gcloud iam service-accounts create boletin-bot --display-name="Bot boletín judicial"

gcloud iam workload-identity-pools create github \
  --location=global --display-name="GitHub Actions"

gcloud iam workload-identity-pools providers create-oidc auto-bulletin \
  --location=global --workload-identity-pool=github --display-name="Auto-bulletin" \
  --issuer-uri="https://token.actions.githubusercontent.com" \
  --attribute-mapping="google.subject=assertion.sub,attribute.repository_id=assertion.repository_id" \
  --attribute-condition="assertion.repository_id=='${REPO_ID}' && assertion.ref=='refs/heads/main'"

gcloud iam service-accounts add-iam-policy-binding \
  "boletin-bot@${PROJECT_ID}.iam.gserviceaccount.com" \
  --role=roles/iam.workloadIdentityUser \
  --member="principalSet://iam.googleapis.com/projects/${PROJECT_NUMBER}/locations/global/workloadIdentityPools/github/attribute.repository_id/${REPO_ID}"

echo
echo "GCP_WORKLOAD_IDENTITY_PROVIDER = projects/${PROJECT_NUMBER}/locations/global/workloadIdentityPools/github/providers/auto-bulletin"
echo "GCP_SERVICE_ACCOUNT            = boletin-bot@${PROJECT_ID}.iam.gserviceaccount.com"
```

4. Copia las dos líneas que imprime al final. Las usas en los pasos 3 y 5.

## Paso 3. Compartir la hoja con el bot

En la hoja: **Compartir**, pega el correo `boletin-bot@...iam.gserviceaccount.com`, elige **Editor**, desmarca "Notificar" y comparte.

## Paso 4. Contraseña de Gmail para enviar el correo

El script envía con una **contraseña de aplicación** de Google (requiere tener verificación en 2 pasos). Recomendación: usa una cuenta de Gmail **dedicada** solo para enviar estos avisos, no tu correo principal. Una contraseña de aplicación da acceso completo al buzón de esa cuenta; si fuera una cuenta separada y vacía, una filtración no expondría tu correo real.

Se crea en [myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords).

## Paso 5. Guardar los secretos en GitHub

En GitHub, en tu repo: **Settings → Secrets and variables → Actions**.

Pestaña **Secrets → New repository secret**, uno por uno:

| Nombre | Valor |
|---|---|
| `BUHOLEGAL_CUENTAS` | `[{"email": "cuenta1@...", "password": "..."}, {"email": "cuenta2@...", "password": "..."}]` (con comillas dobles, tal cual) |
| `GMAIL_REMITENTE` | el Gmail que envía |
| `GMAIL_APP_PASSWORD` | la contraseña de aplicación del paso 4 |
| `GMAIL_DESTINATARIO` | quien recibe el aviso. **Para la primera corrida pon tu propio correo** |
| `GOOGLE_SHEET_ID` | el ID del paso 1.6 |
| `GCP_WORKLOAD_IDENTITY_PROVIDER` | la primera línea del paso 2 |
| `GCP_SERVICE_ACCOUNT` | la segunda línea del paso 2 |

Pestaña **Variables → New repository variable**: `NOMBRE_HOJA` = el nombre de la pestaña (paso 1.5). Si es `Hoja1`, puedes omitirla.

Además:
- Activa la verificación en 2 pasos en tu cuenta de GitHub. Quien entre a tu GitHub con permiso de escritura en el repo podría modificar el workflow para sacar los secretos.
- No agregues colaboradores con permiso de escritura a este repo.

## Paso 6. Llevar los cambios a `main`

GitHub solo corre las programaciones que están en la rama principal, y Google (paso 2) solo acepta corridas desde `main`. Une la rama `claude/adoring-allen-k61z68` a `main`: abre un *Pull Request* y dale **Merge**.

## Paso 7. Primera corrida (a mano)

1. En el repo: pestaña **Actions → Boletín diario → Run workflow → Run workflow**.
2. Abre la corrida y luego el paso **Revisar boletín**. Debes ver `Se encontraron N asuntos con URL en la hoja` y una línea por asunto.
3. Revisa la hoja: las filas que cambiaron quedan en amarillo, con fecha y acuerdo nuevos.
4. Revisa que te haya llegado el correo.
5. Si todo está bien, cambia el secret `GMAIL_DESTINATARIO` al correo del abogado.

Desde ese momento corre solo todos los días a las 10:00 am. Puede empezar unos minutos tarde si GitHub está saturado. Si una corrida falla, GitHub te manda un correo.

## Si algo falla

| Lo que ves | Causa probable |
|---|---|
| Falla en "Acceso a Google Sheets" | Revisa los dos secrets `GCP_*`, y que corriste el workflow desde `main` |
| `PERMISSION_DENIED` / `403` al abrir la hoja | No compartiste la hoja con el bot (paso 3) |
| `WorksheetNotFound` | `NOMBRE_HOJA` no coincide con el nombre de la pestaña |
| Ninguna cuenta pudo iniciar sesión | BuhoLegal podría estar bloqueando servidores en la nube. Descarga el artefacto `diagnostico` de la corrida para ver qué página mostró |
| Todos los asuntos salen como "CAMBIO" cada día | Alguna fecha de la columna F es texto, no fecha (paso 1.4) |

## Correr en tu computadora

Sigue funcionando igual: `config.py` con `FUENTE = "excel"` usa el Excel local. Con `FUENTE = "sheets"` usa la misma hoja de Google (ver comentarios en `config_ejemplo.py`).
