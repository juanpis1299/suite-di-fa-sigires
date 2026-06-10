"""
convertir_seguimiento.py  —  Convierte el archivo de seguimiento de AUXILIAR_4 al formato
estándar de Demanda Inducida (DI) para SIGIRES.

Hojas de entrada:
  PSA   — encabezados fila 1, datos desde fila 2, 3 seguimientos (cols 48-59)
  SOMF  — sección fila 1, encabezados fila 2, datos desde fila 3, 4 seguimientos (cols 39-54)

Salida: AUXILIAR_4_DI_AAAAMM.xlsx  —  hoja "Estructura DI", headers en fila 3, datos desde fila 4.

INSTRUCCIONES:
  1. Cambia MODO = "diagnostico" y ejecuta para ver la estructura completa de cada hoja.
  2. Cambia MODO = "conversion" y ejecuta para generar el archivo de salida.
  3. Añade la entrada AUXILIAR_4 en tabular_nuevas_fuentes.py (ya está incluida como hoja "Estructura DI").
"""

import os
import sys
import re
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

# ─── Importar lógica compartida del script principal ─────────────────────────
BASE_DIR = r"C:\202 NEW\DI Y FA\DEMANDA INDUCIDA"
sys.path.insert(0, BASE_DIR)
import generar_demanda_inducida as gdi

# ============================================================
# CONFIGURACIÓN  <-- editar aquí antes de ejecutar
# ============================================================

MES  = 5
ANIO = 2026

MODO = "diagnostico"   # "diagnostico"  |  "conversion"

ARCHIVO_ENTRADA = os.path.join(BASE_DIR, "AUXILIAR_4", "DEMANDA INDUCIDA.xlsx")
CARPETA_SALIDA  = os.path.join(BASE_DIR, "AUXILIAR_4")

# Nombre completo de la auxiliar (se usa cuando la hoja no trae el nombre en esa llamada)
PERSONA_DEFAULT = "NOMBRE AUXILIAR"   # <-- cambiar al nombre real

DEPARTAMENTO = "Cundinamarca"
MUNICIPIO    = "Bogotá D.C."

# ============================================================
# ESTRUCTURA DE COLUMNAS POR HOJA
# ============================================================

# PSA: encabezados fila 1, datos desde fila 2
# Columnas básicas del paciente
PSA_COL = dict(
    eapb=2, tipo_doc=3, num_doc=4,
    barrio=16, tel1=19, tel2=20, correo=21,
)
# Grupos de seguimiento: (col_quien, col_fecha, col_obs, col_tipo)
#   tipo: 0=FALLIDA → No efectivo, 1=EFECTIVA → Efectivo
PSA_SEGUIMIENTOS = [
    (48, 49, 50, 51),   # primera llamada
    (52, 53, 54, 55),   # segunda llamada
    (56, 57, 58, 59),   # tercera llamada
]
PSA_AREA     = "PYMS"
PSA_PROGRAMA = "DT cancer prostata"

# SOMF: fila 1 = título de sección, encabezados fila 2, datos desde fila 3
SOMF_COL = dict(
    eapb=2, tipo_doc=3, num_doc=4,
    barrio=13, tel1=16, tel2=17, correo=18,
)
SOMF_SEGUIMIENTOS = [
    (42, 39, 41, 40),   # primera  (col_quien, col_fecha, col_obs, col_tipo)
    (46, 43, 45, 44),   # segunda
    (50, 47, 49, 48),   # tercera
    (54, 51, 53, 52),   # cuarta
]
SOMF_AREA     = "PYMS"
SOMF_PROGRAMA = "DT cancer colorectal"

# ============================================================
# NORMALIZACIÓN EPS
# ============================================================

EPS_ALIAS = {
    "famisanar": "Famisanar",
    "coosalud":  "Coosalud",
    "sanitas":   "Sanitas",
    "capital salud": "Capital Salud",
    "capital":       "Capital Salud",
}

def normalizar_eapb(val):
    if not val:
        return str(val or "")
    n = gdi.norm(str(val))
    for clave, nombre in EPS_ALIAS.items():
        if clave in n:
            return nombre
    return str(val).strip()

# ============================================================
# UTILIDADES
# ============================================================

# Años que actúan como centinela "NO APLICA / SIN DATO" en las hojas de AUXILIAR_4
ANIOS_CENTINELA = {1800, 1805, 1825, 1830, 1845}

def es_fecha_real(v):
    """True solo si v es una fecha de llamada real (no un código centinela ni vacío)."""
    if v is None:
        return False
    if isinstance(v, (datetime, date)):
        return v.year not in ANIOS_CENTINELA and v.year > 1900
    s = str(v).strip()
    m = re.match(r'^(\d{4})[-/]', s)
    if m:
        yr = int(m.group(1))
        return yr not in ANIOS_CENTINELA and yr > 1900
    return False

def extraer_fecha(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return gdi.normalizar_fecha(v)

def limpiar_num_doc(v):
    if v is None:
        return None
    s = str(v).strip()
    if re.match(r'^\d+\.0$', s):
        s = s[:-2]
    return s.strip() or None

def limpiar_telefono(v):
    if not v:
        return None
    s = str(v).strip()
    if re.match(r'^\d{7,10}$', s):
        return s
    solo = re.sub(r'[^\d]', '', s)
    if 7 <= len(solo) <= 10:
        return solo
    return solo[:10] if solo else None

def tipo_a_clasif(val):
    """0 / 'FALLIDA' -> 'No efectivo'  |  1 / 'EFECTIVA' -> 'Efectivo'."""
    if val is None:
        return None
    v = str(val).strip().lower()
    if v in ("0", "fallida", "no efectivo", "no efectiva"):
        return "No efectivo"
    if v in ("1", "efectiva", "efectivo"):
        return "Efectivo"
    return None

# Patron para extraer la fecha de cita asignada desde el texto de observacion.
# Solo activa cuando el texto indica que SE ASIGNO/AGENDO una cita (no que el paciente "ira").
# Ejemplos validos: "SE ASIGNA CITA DE M.GENERAL PARA EL 21-05-2026"
#                   "SE AGENDA CITA PARA EL 26/05/2026"
_PAT_FECHA_CITA = re.compile(
    r'(?:se asigna?|se agend[ao]|asign[ao] cita|agend[ao] cita|cita asignada|cita programada)'
    r'.{0,80}?(?:para el|el dia)\s+(\d{1,2}[-/]\d{1,2}[-/]\d{2,4})',
    re.IGNORECASE
)

def extraer_fecha_cita_texto(texto):
    """Extrae la fecha de cita asignada del texto solo si hay indicador claro de asignacion."""
    if not texto:
        return None
    m = _PAT_FECHA_CITA.search(str(texto))
    if not m:
        return None
    raw = m.group(1).replace('-', '/').replace('/', '-').replace('-', '/')
    return gdi.normalizar_fecha(raw)


# ============================================================
# FASE 1: DIAGNÓSTICO
# ============================================================

def diagnostico(wb):
    print("\n" + "=" * 70)
    print("  DIAGNÓSTICO  —  estructura completa de hojas")
    print("=" * 70)
    for sh in wb.sheetnames:
        ws = wb[sh]
        print(f"\n{'-' * 70}")
        print(f"  HOJA: {sh}   (max_row={ws.max_row}, max_col={ws.max_column})")
        print(f"{'-' * 70}")
        for r in range(1, min(4, ws.max_row + 1)):
            vals_encontrados = []
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if v is not None:
                    sv = str(v).replace('\n', ' ')[:80]
                    vals_encontrados.append(f"    col{c:>3}: {sv!r}")
            if vals_encontrados:
                print(f"  Fila {r}:")
                for line in vals_encontrados:
                    print(line)
            else:
                print(f"  Fila {r}: (vacía)")

        # 3 filas de muestra (primeras 15 columnas)
        data_start = 3 if sh == "SOMF" else 2
        count = 0
        for r in range(data_start, ws.max_row + 1):
            row_vals = [ws.cell(r, c).value for c in range(1, min(16, ws.max_column + 1))]
            if any(v is not None for v in row_vals):
                print(f"  Muestra fila {r} (cols 1-15): {row_vals}")
                count += 1
                if count >= 3:
                    break

    print("\n" + "=" * 70)
    print("  Cambia MODO = 'conversion' y vuelve a ejecutar para generar el archivo.")
    print("=" * 70 + "\n")

# ============================================================
# FASE 2: CONVERSIÓN
# ============================================================

def leer_seguimientos(ws, data_row_start, col_conf, segs, area, programa, hoja_nombre):
    """
    Itera las filas de la hoja y genera una fila DI por cada seguimiento con
    fecha real registrada.

    col_conf : dict con claves eapb, tipo_doc, num_doc, barrio, tel1, tel2, correo
    segs     : lista de (col_quien, col_fecha, col_obs, col_tipo)
    """
    filas = []
    sin_fecha = 0

    for r in range(data_row_start, ws.max_row + 1):
        num_doc = limpiar_num_doc(ws.cell(r, col_conf['num_doc']).value)
        if not num_doc:
            continue

        tipo_doc = str(ws.cell(r, col_conf['tipo_doc']).value or "").strip().upper()
        eapb     = normalizar_eapb(ws.cell(r, col_conf['eapb']).value)
        barrio   = ws.cell(r, col_conf['barrio']).value
        tel1     = limpiar_telefono(ws.cell(r, col_conf['tel1']).value)
        tel2     = limpiar_telefono(ws.cell(r, col_conf['tel2']).value)
        correo   = ws.cell(r, col_conf['correo']).value
        telefono = tel1 or tel2

        for (c_quien, c_fecha, c_obs, c_tipo) in segs:
            fecha_raw = ws.cell(r, c_fecha).value
            if not es_fecha_real(fecha_raw):
                sin_fecha += 1
                continue

            fecha  = extraer_fecha(fecha_raw)
            obs    = ws.cell(r, c_obs).value
            tipo   = ws.cell(r, c_tipo).value
            quien  = ws.cell(r, c_quien).value
            clasif = tipo_a_clasif(tipo)
            persona = str(quien).strip() if quien else PERSONA_DEFAULT

            texto_obs = str(obs).strip() if obs else None

            # Intentar extraer la fecha de cita asignada del texto de observacion
            # (evita el error de validacion "Gestion de citas + comodin")
            fecha_cita = extraer_fecha_cita_texto(texto_obs)

            fila = {
                1:       tipo_doc,
                2:       num_doc,
                3:       fecha,
                4:       "Llamada telefonica",
                5:       "Comunicacion telefonica",
                6:       "Seguimiento",
                7:       telefono,
                8:       clasif,
                11:      fecha,
                13:      texto_obs,
                18:      "VIVO",
                20:      DEPARTAMENTO,
                21:      MUNICIPIO,
                22:      str(barrio).strip() if barrio else None,
                23:      telefono,
                24:      str(correo).strip() if correo else None,
                32:      persona,
                33:      area,
                34:      programa,
                "eapb":  eapb,
                "_origen": f"AUXILIAR_4[{hoja_nombre}]",
                "_fila":   r,
            }
            if fecha_cita:
                fila[35] = fecha_cita
            filas.append(fila)

    print(f"    '{hoja_nombre}': {len(filas)} llamadas DI generadas  |  {sin_fecha} seguimientos sin fecha real (omitidos)")
    return filas


def conversion(wb):
    todas = []

    # PSA — cáncer de próstata
    if "PSA" in wb.sheetnames:
        filas = leer_seguimientos(
            ws=wb["PSA"],
            data_row_start=2,
            col_conf=PSA_COL,
            segs=PSA_SEGUIMIENTOS,
            area=PSA_AREA,
            programa=PSA_PROGRAMA,
            hoja_nombre="PSA",
        )
        todas.extend(filas)
    else:
        print("  AVISO: hoja 'PSA' no encontrada.")

    # SOMF — cáncer colorectal
    if "SOMF" in wb.sheetnames:
        filas = leer_seguimientos(
            ws=wb["SOMF"],
            data_row_start=3,
            col_conf=SOMF_COL,
            segs=SOMF_SEGUIMIENTOS,
            area=SOMF_AREA,
            programa=SOMF_PROGRAMA,
            hoja_nombre="SOMF",
        )
        todas.extend(filas)
    else:
        print("  AVISO: hoja 'SOMF' no encontrada.")

    if not todas:
        print("\n  Sin filas para procesar. Verifica que el archivo tenga datos.")
        return

    print(f"\n  Total filas leídas: {len(todas)}")

    # ── Auto-correcciones (misma lógica que el script principal) ──────────────
    print("  Aplicando auto-correcciones...")
    n_resumen = n_cita = n_resultado = n_hora = n_obj = n_clasif = n_persona = n_relac = 0
    for fila in todas:
        for c in gdi.autocompletar_fila(fila):
            if "Resumen"       in c: n_resumen  += 1
            if "01/01/1800"    in c: n_cita      += 1
            if "Resultado"     in c: n_resultado += 1
            if "Hora"          in c: n_hora      += 1
            if "Objetivo"      in c: n_obj       += 1
            if "Clasificacion" in c: n_clasif    += 1
            if "Persona"       in c: n_persona   += 1
            if "Relacion"      in c: n_relac     += 1
    if n_resumen:   print(f"    Resumen inferido por texto   : {n_resumen}")
    if n_cita:      print(f"    Fecha cita -> 01/01/1800     : {n_cita}")
    if n_resultado: print(f"    Resultado llamada inferido   : {n_resultado}")
    if n_hora:      print(f"    Hora generada aleatoriamente : {n_hora}")
    if n_obj:       print(f"    Objetivo -> Seguimiento      : {n_obj}")
    if n_clasif:    print(f"    Clasificacion inferida       : {n_clasif}")
    if n_persona:   print(f"    Persona recibe -> Usuario    : {n_persona}")
    if n_relac:     print(f"    Relacion -> Usuario          : {n_relac}")

    # ── Validación rápida ─────────────────────────────────────────────────────
    print("\n  Validando filas...")
    errores = 0
    for fila in todas:
        errs = gdi.validar_fila(fila, eps_clave=gdi.detectar_eps(fila))
        if errs:
            errores += 1
    print(f"    Filas sin errores : {len(todas) - errores}")
    print(f"    Filas con errores : {errores}")
    if errores:
        print("    (Ejecuta generar_demanda_inducida.py para el reporte detallado de errores)")

    # ── Generar archivo de salida ──────────────────────────────────────────────
    nombre_salida = f"AUXILIAR_4_DI_{ANIO}{MES:02d}.xlsx"
    ruta_salida   = os.path.join(CARPETA_SALIDA, nombre_salida)

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Estructura DI"

    # Encabezado visual (filas 1-3) idéntico al de los demás auxiliares
    gdi.aplicar_encabezado(ws_out)

    # Columna EAPB en col 36 (para que generar_demanda_inducida.py pueda filtrar por EPS)
    ws_out.cell(3, 36).value     = "EAPB"
    ws_out.cell(3, 36).font      = Font(name="Calibri", bold=True, size=10)
    ws_out.cell(3, 36).alignment = Alignment(horizontal="center", vertical="center")
    ws_out.column_dimensions[get_column_letter(36)].width = 18

    for i, fila in enumerate(todas, start=4):
        for col_final in range(1, 36):
            gdi._set_cell(
                ws_out.cell(i, col_final),
                fila.get(col_final),
                es_fecha =(col_final in gdi.COLS_FECHA),
                es_hora  =(col_final in gdi.COLS_HORA),
                mayuscula=(col_final == 1),
                es_canon =(col_final in gdi.COLS_CANON),
            )
        ws_out.cell(i, 36).value = fila.get("eapb")
        ws_out.cell(i, 36).font  = Font(name="Calibri", size=10)

    for col, ancho in gdi.ANCHOS.items():
        ws_out.column_dimensions[get_column_letter(col)].width = ancho
    ws_out.freeze_panes = "A4"

    wb_out.save(ruta_salida)
    print(f"\n  Archivo generado: {ruta_salida}")
    print(f"  Filas DI escritas: {len(todas)}")
    print(
        "\n  SIGUIENTE PASO: verifica el nombre completo de la auxiliar en PERSONA_DEFAULT,\n"
        "  luego este archivo puede leerse directamente desde tabular_nuevas_fuentes.py\n"
        "  con hoja='Estructura DI' (la entrada AUXILIAR_4 ya está configurada en FUENTES)."
    )
    return ruta_salida

# ============================================================
# MAIN
# ============================================================

def main():
    print("\n" + "=" * 70)
    print(f"  convertir_seguimiento.py  |  MODO: {MODO.upper()}  |  {MES:02d}/{ANIO}")
    print("=" * 70)
    print(f"  Archivo de entrada: {ARCHIVO_ENTRADA}")

    if not os.path.exists(ARCHIVO_ENTRADA):
        print("  ERROR: archivo no encontrado. Verifica la ruta en ARCHIVO_ENTRADA.")
        return

    wb = openpyxl.load_workbook(ARCHIVO_ENTRADA, data_only=True)
    print(f"  Hojas disponibles : {wb.sheetnames}")

    if MODO == "diagnostico":
        diagnostico(wb)
    elif MODO == "conversion":
        conversion(wb)
    else:
        print(f"  ERROR: MODO desconocido: {MODO!r}  (usa 'diagnostico' o 'conversion')")


if __name__ == "__main__":
    main()
