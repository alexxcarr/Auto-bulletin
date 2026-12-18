"""
hoja_control.py

La "hoja de control" donde viven los asuntos puede ser:
  - HojaGoogle: una hoja de Google Sheets (para correr en la nube, sin tu
    computadora, y sin chocar versiones porque todos editan la misma hoja).
  - HojaExcel: el archivo .xlsx local de siempre (para correr en tu compu).

Las dos ofrecen los mismos métodos, así que actualizar_boletin.py no
necesita saber cuál está usando:
  valor(fila, col)        -> lo que muestra la celda
  fecha(fila, col)        -> la celda como fecha (o None)
  registrar_cambio(fila, fecha, acuerdo)
  guardar()
"""

from datetime import datetime, timedelta

import openpyxl
from openpyxl.styles import PatternFill


def _texto_a_fecha(valor):
    try:
        return datetime.strptime(str(valor).strip(), "%d/%m/%Y")
    except ValueError:
        return None


class HojaExcel:
    def __init__(self, ruta, nombre_hoja, col_fecha, col_acuerdo, col_ultima):
        self.ruta = ruta
        self.wb = openpyxl.load_workbook(ruta)
        self.ws = self.wb[nombre_hoja]
        self.col_fecha = col_fecha
        self.col_acuerdo = col_acuerdo
        self.col_ultima = col_ultima
        self.relleno = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")

    def valor(self, fila, col):
        return self.ws.cell(row=fila, column=col).value

    def fecha(self, fila, col):
        v = self.valor(fila, col)
        if isinstance(v, datetime):
            return v
        return _texto_a_fecha(v) if v else None

    def registrar_cambio(self, fila, fecha, acuerdo):
        self.ws.cell(row=fila, column=self.col_fecha).value = fecha
        self.ws.cell(row=fila, column=self.col_acuerdo).value = acuerdo
        for col in range(1, self.col_ultima + 1):
            self.ws.cell(row=fila, column=col).fill = self.relleno

    def guardar(self):
        self.wb.save(self.ruta)


# Google Sheets guarda las fechas como "número de serie": días desde el 30/12/1899.
_EPOCA_SHEETS = datetime(1899, 12, 30)


def _letra(col):
    """1 -> A, 2 -> B, ... 27 -> AA"""
    letras = ""
    while col:
        col, resto = divmod(col - 1, 26)
        letras = chr(65 + resto) + letras
    return letras


class HojaGoogle:
    """Lee toda la hoja UNA vez al inicio y escribe TODOS los cambios juntos
    al final (en guardar). Así el script toca la hoja lo menos posible
    mientras otras personas la tienen abierta."""

    ALCANCE = ["https://www.googleapis.com/auth/spreadsheets"]

    def __init__(self, credenciales, sheet_id, nombre_hoja, fila_inicio, fila_fin,
                 col_fecha, col_acuerdo, col_link, col_ultima, col_max):
        import gspread  # solo se necesita si usas Google Sheets

        cliente = gspread.authorize(credenciales)
        self.ws = cliente.open_by_key(sheet_id).worksheet(nombre_hoja)

        self.fila_inicio = fila_inicio
        self.col_fecha = col_fecha
        self.col_acuerdo = col_acuerdo
        self.col_link = col_link
        self.col_ultima = col_ultima
        self.rango = f"A{fila_inicio}:{_letra(col_max)}{fila_fin}"

        # Dos lecturas: el texto tal como se ve (para todo) y el valor crudo
        # (para la columna de fecha, que llega como número de serie).
        self._visible = self.ws.get(self.rango)
        self._crudo = self.ws.get(self.rango,
                                  value_render_option="UNFORMATTED_VALUE",
                                  date_time_render_option="SERIAL_NUMBER")
        self._pendientes = []  # (fila, link_esperado, fecha, acuerdo)

    @staticmethod
    def _celda(tabla, i, j):
        if i < len(tabla) and j < len(tabla[i]):
            v = tabla[i][j]
            return v if v != "" else None
        return None

    def valor(self, fila, col):
        return self._celda(self._visible, fila - self.fila_inicio, col - 1)

    def fecha(self, fila, col):
        v = self._celda(self._crudo, fila - self.fila_inicio, col - 1)
        if isinstance(v, (int, float)):
            return _EPOCA_SHEETS + timedelta(days=v)
        return _texto_a_fecha(v) if v else None

    def registrar_cambio(self, fila, fecha, acuerdo):
        self._pendientes.append((fila, self.valor(fila, self.col_link), fecha, acuerdo))

    def guardar(self):
        """Escribe los cambios. Antes revisa que cada fila siga teniendo el
        mismo link: si alguien insertó o borró filas durante la corrida, esa
        fila se salta en lugar de escribir en el asunto equivocado.
        Devuelve la lista de filas que se saltaron."""
        if not self._pendientes:
            return []

        col_l = _letra(self.col_link)
        links_hoy = self.ws.get(f"{col_l}{self.fila_inicio}:{col_l}")
        saltadas, valores, formatos = [], [], []
        f, g, ult = _letra(self.col_fecha), _letra(self.col_acuerdo), _letra(self.col_ultima)

        for fila, link_esperado, fecha, acuerdo in self._pendientes:
            i = fila - self.fila_inicio
            link_actual = links_hoy[i][0] if i < len(links_hoy) and links_hoy[i] else None
            if link_actual != link_esperado:
                saltadas.append(fila)
                continue
            serie = (fecha - _EPOCA_SHEETS).days
            valores.append({"range": f"{f}{fila}:{g}{fila}", "values": [[serie, acuerdo]]})
            formatos.append({"range": f"{f}{fila}",
                             "format": {"numberFormat": {"type": "DATE", "pattern": "dd/mm/yyyy"}}})
            formatos.append({"range": f"A{fila}:{ult}{fila}",
                             "format": {"backgroundColor": {"red": 1, "green": 0.96, "blue": 0.62}}})

        if valores:
            self.ws.batch_update(valores, value_input_option="RAW")
            self.ws.batch_format(formatos)
        self._pendientes = []
        return saltadas


def credenciales_google(archivo_llave=None):
    """Credenciales para Google Sheets.
    - En GitHub Actions no hay llave: la acción oficial de Google deja unas
      credenciales temporales (Workload Identity Federation) y aquí se leen
      con google.auth.default().
    - Si corres en tu compu con un archivo de llave, pasa su ruta."""
    if archivo_llave:
        from google.oauth2.service_account import Credentials
        return Credentials.from_service_account_file(archivo_llave, scopes=HojaGoogle.ALCANCE)
    import google.auth
    credenciales, _ = google.auth.default(scopes=HojaGoogle.ALCANCE)
    return credenciales
