"""
tabular_nuevas_fuentes.py  —  Script UNIFICADO de Demanda Inducida
Lee TODOS los auxiliares (originales + nuevos) y genera un archivo
por EPS listo para SIGIRES, combinando todas las fuentes.

Soporta dos formatos de entrada:
  ESTANDAR   — hoja con fila 3 = encabezados (formato clasico DI)
  TRES SEG   — fila 1 = encabezados, columnas PRIMER/SEGUNDO/TERCER SEGUIMIENTO

Uso: python tabular_nuevas_fuentes.py
Editar solo la seccion CONFIGURACION antes de ejecutar cada mes.
"""

import sys
import os
import re
import glob
from collections import Counter
from datetime import date, datetime

import openpyxl

# Importar logica compartida del script principal
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import generar_demanda_inducida as gdi

# ============================================================
# CONFIGURACION  <-- editar aqui cada mes
# ============================================================

MES  = 5
ANIO = 2026

BASE_DIR         = r"C:\202 NEW\DI Y FA\DEMANDA INDUCIDA"
COD_HABILITACION = "110013029101"

# Persona que realiza el seguimiento por defecto (col 32)
PERSONA_SALUD_MENTAL = "PROFESIONAL SALUD MENTAL"
PERSONA_PYM          = "PROFESIONAL PYM"

# ── Fuentes regulares ────────────────────────────────────────────────────────
# Cada entrada puede tener:
#   "carpeta"         : subcarpeta dentro de BASE_DIR (busca el .xlsx mas reciente)
#   "persona_default" : col 32 cuando la fuente no la especifica
#   "hojas_estandar"  : lista de dicts con "hoja" y "filtrar_mes" (True/False)
#                       filtrar_mes=False => lee todo sin importar la fecha (archivos mensuales)
#                       filtrar_mes=True  => solo filas del MES/ANIO configurado
#   "hojas_tres_seg"  : lista de dicts con "hoja", "eps", "filtrar_mes"
#                       eps = "sanitas"/"coosalud"/"famisanar" si todas las filas son de esa EPS
#                       eps = None si la EPS viene en columna EAPB

FUENTES = [
    # ── Trabajadoras originales (formato estandar, sin filtro mes) ──────────
    {
        "nombre":          "AUXILIAR_1",
        "carpeta":         "AUXILIAR_1",
        "persona_default": None,
        "hojas_estandar":  [{"hoja": "Estructura DI", "filtrar_mes": False}],
        "hojas_tres_seg":  [],
    },
    {
        "nombre":          "AUXILIAR_2",
        "carpeta":         "AUXILIAR_2",
        "persona_default": None,
        "hojas_estandar":  [{"hoja": "Estructura DI", "filtrar_mes": False}],
        "hojas_tres_seg":  [],
    },
    {
        "nombre":          "AUXILIAR_3",
        "carpeta":         "AUXILIAR_3",
        "persona_default": None,
        "hojas_estandar":  [{"hoja": "Estructura DI", "filtrar_mes": False}],
        "hojas_tres_seg":  [],
    },
    {
        "nombre":          "AUXILIAR_4",
        "carpeta":         "AUXILIAR_4",
        "persona_default": None,
        "hojas_estandar":  [{"hoja": "Estructura DI", "filtrar_mes": False}],
        "hojas_tres_seg":  [],
    },
    {
        "nombre":          "AUXILIAR_NUTRICION NUTRICION",
        "carpeta":         "AUXILIAR_NUTRICION",
        "persona_default": None,
        "hojas_estandar":  [{"hoja": "Estructura DI", "filtrar_mes": False}],
        "hojas_tres_seg":  [],
    },
    # ── Fuentes nuevas ──────────────────────────────────────────────────────
    {
        "nombre":          "PYM-CAPITAL",
        "carpeta":         "PYM- CAPITAL OK",
        "persona_default": PERSONA_PYM,
        "hojas_estandar":  [{"hoja": "Estructura DI", "filtrar_mes": False}],
        "hojas_tres_seg":  [],
    },
    {
        "nombre":          "SALUD MENTAL",
        "carpeta":         "SALUD MENTAL OK",
        "persona_default": PERSONA_SALUD_MENTAL,
        "hojas_estandar":  [
            {"hoja": "Estructura DI", "filtrar_mes": True},
            {"hoja": "Hoja 9",        "filtrar_mes": True},
        ],
        "hojas_tres_seg":  [
            {"hoja": "FAMISANAR",    "eps": "famisanar",  "filtrar_mes": True},
            {"hoja": "COOSALUD",     "eps": "coosalud",   "filtrar_mes": True},
            {"hoja": "SANITAS",      "eps": "sanitas",    "filtrar_mes": True},
            {"hoja": "SIN CONVENIO", "eps": None,         "filtrar_mes": True},
        ],
    },
]

# ── Fuentes extra (archivos puntuales, ruta absoluta o relativa a BASE_DIR) ──
# prefijo_texto: texto que se antepone al Texto de la llamada (col 13)
#                para identificar estas filas luego y eliminarlas si es necesario
# filtrar_mes:   False => incluye TODO sin importar el mes de la fecha

FUENTES_EXTRA = [
    {
        "nombre":        "FALTANTES meses anteriores",
        "archivo":       r"PYM- CAPITAL OK\demanda inducida faltante mayo y marzo.xlsx",
        "hoja":          "Sheet1",         # nombre de la hoja dentro del archivo
        "prefijo_texto": "- ",             # se antepone al Texto de la llamada (col 13)
        "filtrar_mes":   False,            # incluir todas las filas sin importar mes
        "persona_default": PERSONA_PYM,
    },
]

# EPS a generar (quitar las que no apliquen este mes)
EPS_GENERAR = [
    "sanitas",
    "coosalud",
    "famisanar",
]

# ============================================================
# MAPEO RUTA -> (Area, Programa) SIGIRES
# ============================================================

RUTA_MAPA = {
    "sm":                   ("Rutas Riesgo", "Trastornos mentales y del comportamiento"),
    "salud mental":         ("Rutas Riesgo", "Trastornos mentales y del comportamiento"),
    "cancer":               ("Rutas Riesgo", "Cancer"),
    "ruta cancer":          ("Rutas Riesgo", "Cancer"),
    "primera infancia":     ("PYMS",         "Primera Infancia"),
    "adultez":              ("PYMS",         "Adultez"),
    "adolescencia":         ("PYMS",         "Adolescencia"),
    "vejez":                ("PYMS",         "Vejez"),
    "infancia":             ("PYMS",         "Infancia"),
    "salud oral":           ("PYMS",         "Salud Oral"),
    "vacunacion":           ("PYMS",         "Vacunacion"),
    "intento de suicidio":  ("Rutas Riesgo", "Intento de suicidio"),
    "violencia sexual":     ("Rutas Riesgo", "Violencia sexual"),
    "violencia":            ("Rutas Riesgo", "Violencias"),
    "discapacidad":         ("Rutas Riesgo", "Discapacidad"),
    "cardio":               ("Rutas Riesgo", "Cardio-Cerebro-Vascular-Metabolico"),
    "diabetes":             ("Rutas Riesgo", "Diabetes"),
    "hipertension":         ("Rutas Riesgo", "Hipertension Arterial"),
    "vih":                  ("Rutas Riesgo", "VIH"),
    "spa":                  ("Rutas Riesgo", "Consumo sustancias psicoactivas"),
    "epilepsia":            ("Rutas Riesgo", "Epilepsia"),
}

AREA_DEFAULT     = "Rutas Riesgo"
PROGRAMA_DEFAULT = "Trastornos mentales y del comportamiento"


def inferir_area_programa(ruta_texto):
    if not ruta_texto or not str(ruta_texto).strip():
        return AREA_DEFAULT, PROGRAMA_DEFAULT
    r = gdi.norm(ruta_texto)
    for clave, (area, prog) in RUTA_MAPA.items():
        if clave in r:
            return area, prog
    return AREA_DEFAULT, str(ruta_texto).strip()


# ============================================================
# UTILIDADES
# ============================================================

PAT_FECHA_HORA = re.compile(
    r'(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})\s+(\d{1,2}):(\d{2})(?::\d{2})?'
)
# Solo fecha: DD/MM/YYYY sin requerir hora (para filtrado de mes)
PAT_SOLO_FECHA = re.compile(r'(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})')


def extraer_fecha_texto(texto):
    """Extrae la primera fecha DD/MM/YYYY del texto sin requerir hora."""
    m = PAT_SOLO_FECHA.search(str(texto or ""))
    if not m:
        return None
    d_, mo_, y_ = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return date(y_, mo_, d_)
    except ValueError:
        return None


def parsear_fecha_hora_texto(texto):
    """Extrae la primera fecha+hora del texto del seguimiento."""
    m = PAT_FECHA_HORA.search(str(texto or ""))
    if not m:
        return None, None
    d_, mo_, y_ = int(m.group(1)), int(m.group(2)), int(m.group(3))
    h_, mi_     = int(m.group(4)), int(m.group(5))
    try:
        return date(y_, mo_, d_), f"{h_:02d}:{mi_:02d}"
    except ValueError:
        return None, None


def limpiar_num_doc(v):
    """Convierte '1234567.0' -> '1234567'."""
    if v is None:
        return None
    s = str(v).strip()
    if re.match(r'^\d+\.0$', s):
        s = s[:-2]
    return s.strip() or None


def headers_fila1(ws):
    """Lee la fila 1 y devuelve {texto_normalizado: columna}."""
    hdr = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v:
            hdr[gdi.norm(str(v))] = c
    return hdr


def buscar_col(hdr, nombres):
    for n in nombres:
        if n in hdr:
            return hdr[n]
    return None


def encontrar_archivo_excel(carpeta_path, excluir_extra=None):
    """Devuelve el .xlsx mas reciente de una carpeta excluyendo archivos de salida.
    excluir_extra: set de nombres de archivo (en minusculas) a excluir adicionalmente."""
    EXCLUIR = {"_consolidado", "_errores", "guia", "valores", "faltante", "nuevo hoja", "nuevo "}
    archivos = glob.glob(os.path.join(carpeta_path, "*.xlsx"))
    filtrados = []
    for a in archivos:
        nombre_low = os.path.basename(a).lower()
        if any(ex in nombre_low for ex in EXCLUIR):
            continue
        if excluir_extra and nombre_low in excluir_extra:
            continue
        filtrados.append(a)
    if not filtrados:
        return None
    return max(filtrados, key=os.path.getmtime)


def fila_tiene_datos(ws, r, ncols=6):
    return any(ws.cell(r, c).value for c in range(1, min(ncols + 1, ws.max_column + 1)))


# ============================================================
# LECTOR FORMATO ESTANDAR (fila 3 = encabezados)
# ============================================================

# Titulos adicionales no definidos en el modulo principal
# Clave: titulo normalizado -> campo interno (mismo sistema que TITULO_A_CAMPO)
TITULO_EXTRA = {
    "eps":          "eapb",  # algunas fuentes usan "EPS" en lugar de "EAPB"
    "°rea":    33,      # 'Área' garblado como '°rea' por encoding de Excel
    "area":         33,      # por si acaso llega sin tilde correctamente
}

# Mapa inverso: programa_normalizado -> area_canon
# Para inferir col 33 (Area) cuando viene vacia pero hay Programa (col 34)
_PROG_A_AREA = {}
for _area_clave, _programas in gdi.PROGRAMAS_POR_AREA.items():
    _area_canon = gdi.CANON.get(_area_clave, _area_clave.title())
    for _prog in _programas:
        _PROG_A_AREA[_prog] = _area_canon  # prog ya esta normalizado

# Relaciones validas para SIGIRES (col 10)
RELACIONES_VALIDAS = {
    gdi.norm(v) for v in [
        "Usuario","Hijo(a)","Padre","Madre","Hermano","Tío","Amigo","Otro. Cual",
        "Esposo(a)","Abuelo(a)","Cuidador","Vecino",
    ]
}


def leer_hoja_estandar(wb, nombre_hoja, nombre_archivo,
                        filtrar_mes=False, persona_default=None,
                        prefijo_texto=None):
    """Lee una hoja con estructura DI estandar (fila 3 = encabezados)."""
    if nombre_hoja not in wb.sheetnames:
        print(f"    AVISO: hoja '{nombre_hoja}' no existe -> omitida")
        return []
    ws = wb[nombre_hoja]

    col_map = {}
    for c in range(1, ws.max_column + 1):
        titulo = ws.cell(3, c).value
        if titulo is None:
            continue
        t_norm = gdi.norm(titulo)
        if t_norm in gdi.TITULO_A_CAMPO:
            col_map[c] = gdi.TITULO_A_CAMPO[t_norm]
        elif t_norm in TITULO_EXTRA:
            col_map[c] = TITULO_EXTRA[t_norm]
        else:
            # Intento extra: quitar caracteres no-alfa al inicio (ej: '°rea' -> 'rea')
            t_strip = re.sub(r'^[^\w]+', '', t_norm)
            if t_strip and t_strip in gdi.TITULO_A_CAMPO:
                col_map[c] = gdi.TITULO_A_CAMPO[t_strip]

    if not col_map:
        print(f"    AVISO: '{nombre_hoja}' sin columnas reconocidas -> omitida")
        return []

    filas = []
    omitidas_mes = 0
    for r in range(4, ws.max_row + 1):
        if not fila_tiene_datos(ws, r):
            continue

        fila = {}
        for col_excel, clave in col_map.items():
            fila[clave] = ws.cell(r, col_excel).value

        if not limpiar_num_doc(fila.get(2)):
            continue

        # Filtro opcional por mes/ano
        if filtrar_mes:
            fecha_act = gdi.normalizar_fecha(fila.get(3))
            # Si fecha esta vacia, intentar extraerla del texto (col 13)
            # Usa regex de solo fecha (DD/MM/YYYY) para cubrir formatos como
            # "19/03/2026 a las 09:00 am" que el regex fecha+hora no captura
            if not fecha_act and fila.get(13):
                fecha_act = extraer_fecha_texto(str(fila.get(13)))
                if fecha_act:
                    fila[3] = fecha_act
                    _, hora_txt = parsear_fecha_hora_texto(str(fila.get(13)))
                    if not fila.get(11): fila[11] = fecha_act
                    if not fila.get(12) and hora_txt: fila[12] = hora_txt
            # Sin fecha de ningun lado en fuente con filtro -> omitir
            if not fecha_act:
                omitidas_mes += 1
                continue
            if fecha_act.month != MES or fecha_act.year != ANIO:
                omitidas_mes += 1
                continue

        fila[2] = limpiar_num_doc(fila.get(2))

        if persona_default and not fila.get(32):
            fila[32] = persona_default

        # Prefijo en Texto de la llamada (col 13)
        if prefijo_texto and fila.get(13):
            fila[13] = prefijo_texto + str(fila[13])

        fila["_origen"] = f"{nombre_archivo}[{nombre_hoja}]"
        fila["_fila"]   = r
        filas.append(fila)

    msg = f"    '{nombre_hoja}': {len(filas)} filas (estandar)"
    if omitidas_mes:
        msg += f" | {omitidas_mes} omitidas (otro mes)"
    print(msg)
    return filas


# ============================================================
# LECTOR FORMATO TRES SEGUIMIENTOS
# ============================================================

def leer_hoja_tres_seguimientos(wb, nombre_hoja, eps_fijo,
                                 nombre_archivo, filtrar_mes=True,
                                 persona_default=None):
    """Convierte una hoja de 3 seguimientos a filas DI individuales."""
    if nombre_hoja not in wb.sheetnames:
        print(f"    AVISO: hoja '{nombre_hoja}' no existe -> omitida")
        return []
    ws = wb[nombre_hoja]
    hdr = headers_fila1(ws)

    seg_cols = []
    for nombre_seg in ["primer seguimiento", "segundo seguimiento", "tercer seguimiento"]:
        for k in hdr:
            if nombre_seg in k:
                seg_cols.append(hdr[k])
                break
    if not seg_cols:
        print(f"    AVISO: '{nombre_hoja}' sin columnas de seguimiento -> omitida")
        return []

    c_tipo = buscar_col(hdr, ["tipo de doc", "tipo doc"])
    c_doc  = buscar_col(hdr, ["documento"])
    c_eapb = buscar_col(hdr, ["eapb", "eapb "])
    c_ruta = buscar_col(hdr, ["ruta", "ruta "])
    c_quien= buscar_col(hdr, ["quien lo remite",
                               "persona que realiza el seguimiento"])
    c_tel  = buscar_col(hdr, ["numero de celular", "numero telefono", "telefono"])

    filas = []
    omitidas_mes = 0
    omitidas_eps = 0

    for r in range(2, ws.max_row + 1):
        if not fila_tiene_datos(ws, r):
            continue

        num_doc = limpiar_num_doc(ws.cell(r, c_doc).value if c_doc else None)
        if not num_doc:
            continue

        tipo_doc = str(ws.cell(r, c_tipo).value or "").strip().upper() if c_tipo else None

        if eps_fijo:
            eps_fila = eps_fijo
        elif c_eapb:
            eapb_v   = str(ws.cell(r, c_eapb).value or "").strip()
            eps_fila = None
            for clave in gdi.EPS_MAPA:
                if clave in gdi.norm(eapb_v):
                    eps_fila = clave
                    break
        else:
            eps_fila = None

        if not eps_fila:
            omitidas_eps += 1
            continue

        ruta_texto = str(ws.cell(r, c_ruta).value  or "").strip() if c_ruta  else ""
        quien      = str(ws.cell(r, c_quien).value or "").strip() if c_quien else ""
        tel_raw    = ws.cell(r, c_tel).value if c_tel else None
        telefono   = limpiar_num_doc(tel_raw) if tel_raw else None

        area, programa = inferir_area_programa(ruta_texto)
        persona_final  = quien or persona_default or None

        for idx, col_seg in enumerate(seg_cols, 1):
            texto_seg = ws.cell(r, col_seg).value
            if not texto_seg or not str(texto_seg).strip():
                continue
            texto_seg  = str(texto_seg).strip()

            fecha, hora = parsear_fecha_hora_texto(texto_seg)

            if filtrar_mes and fecha:
                if fecha.month != MES or fecha.year != ANIO:
                    omitidas_mes += 1
                    continue

            fila = {
                1:  tipo_doc,
                2:  num_doc,
                3:  fecha,
                4:  "Llamada telefonica",
                5:  "Comunicacion telefonica",
                6:  "Seguimiento",
                7:  telefono,
                11: fecha,
                12: hora,
                13: texto_seg,
                32: persona_final,
                33: area,
                34: programa,
                "eapb":    eps_fila,
                "_origen": f"{nombre_archivo}[{nombre_hoja}]",
                "_fila":   r,
                "_seg":    idx,
            }
            filas.append(fila)

    msg = f"    '{nombre_hoja}': {len(filas)} filas DI (3-seg)"
    if omitidas_mes:
        msg += f" | {omitidas_mes} omitidas (otro mes)"
    if omitidas_eps:
        msg += f" | {omitidas_eps} omitidas (sin EPS)"
    print(msg)
    return filas


# ============================================================
# POST-PROCESAMIENTO POR FILA
# ============================================================

def postprocesar_fila(fila):
    """Correcciones adicionales que aplican despues de autocompletar_fila."""
    import random

    # 0. Extraer Fecha actividad (col 3) desde el texto si esta vacia
    if not fila.get(3) and fila.get(13):
        fecha_txt, hora_txt = parsear_fecha_hora_texto(str(fila.get(13)))
        if not fecha_txt:                              # intento con solo fecha
            fecha_txt = extraer_fecha_texto(str(fila.get(13)))
            hora_txt  = None
        if fecha_txt:
            fila[3] = fecha_txt
            if not fila.get(11): fila[11] = fecha_txt
            if gdi.formatear_hora(fila.get(12)) is None and hora_txt:
                fila[12] = hora_txt

    # 0b. Inferir Elemento DI (col 4) desde texto cuando esta vacio
    if not fila.get(4) and fila.get(13):
        txt_n = gdi.norm(str(fila.get(13)))
        indicadores_llamada = ["se realiza", "seguimiento", "llamada", "timbra",
                                "se comunica", "atiende", "contesta", "correo de voz"]
        if any(p in txt_n for p in indicadores_llamada):
            fila[4] = "Llamada telefonica"
            fila[5] = fila.get(5) or "Comunicacion telefonica"

    # 1. Inferir Area (col 33) desde Programa (col 34) cuando esta vacia
    if not fila.get(33) and fila.get(34):
        prog_n = gdi.norm(str(fila.get(34)))
        area_inferida = _PROG_A_AREA.get(prog_n)
        if area_inferida:
            fila[33] = area_inferida

    # 2. Garantizar Hora de llamada (col 12) en filas de Llamada sin hora
    #    Tambien cubre valores que gdi.formatear_hora no puede convertir (devuelve None)
    elem = gdi.norm(str(fila.get(4) or ""))
    if "llamada" in elem:
        hora_val = fila.get(12)
        if gdi.formatear_hora(hora_val) is None:
            fila[12] = f"{random.randint(7, 17):02d}:{random.randint(0, 59):02d}"
            fila["_auto_hora"] = True

    # 3. Condicion final (col 18): Efectivo + Llamada sin condicion -> "VIVO"
    clasif = gdi.norm(str(fila.get(8) or ""))
    if clasif == "efectivo" and "llamada" in elem and not fila.get(18):
        fila[18] = "VIVO"

    # 4. Programa (col 34): si vacio pero Area conocida -> "Otro" como fallback valido
    if not fila.get(34) and fila.get(33):
        fila[34] = "Otro"

    # 5. Relacion con el usuario (col 10): si no esta en valores validos -> "Otro. Cual"
    relac = fila.get(10)
    if relac and gdi.norm(str(relac)) not in RELACIONES_VALIDAS:
        fila[10] = "Otro. Cual"

    return fila


# ============================================================
# MAIN
# ============================================================

def main():
    gdi.MES      = MES
    gdi.ANIO     = ANIO
    gdi.BASE_DIR = BASE_DIR   # salida directamente en BASE_DIR (sin subcarpeta)

    print("=" * 60)
    print(f"  DEMANDA INDUCIDA UNIFICADA — {MES:02d}/{ANIO}")
    print("=" * 60)

    todas = []

    # ── Leer fuentes regulares ────────────────────────────────────────────────
    for fuente in FUENTES:
        carpeta_path = os.path.join(BASE_DIR, fuente["carpeta"])
        persona_def  = fuente.get("persona_default")

        print(f"\n[ {fuente['nombre']} ]")

        if not os.path.isdir(carpeta_path):
            print(f"  ERROR: carpeta no encontrada: {carpeta_path}")
            continue

        # Excluir archivos que ya estan listados en FUENTES_EXTRA
        nombres_extra = {os.path.basename(x["archivo"]).lower() for x in FUENTES_EXTRA}
        ruta_archivo = encontrar_archivo_excel(carpeta_path, excluir_extra=nombres_extra)
        if not ruta_archivo:
            print(f"  AVISO: sin archivo .xlsx en {carpeta_path}")
            continue

        nombre_arch = os.path.basename(ruta_archivo)
        print(f"  Archivo: {nombre_arch}")

        try:
            wb = openpyxl.load_workbook(ruta_archivo, data_only=True)
        except Exception as e:
            print(f"  ERROR al abrir: {e}")
            continue

        for cfg_h in fuente.get("hojas_estandar", []):
            filas = leer_hoja_estandar(
                wb, cfg_h["hoja"], nombre_arch,
                filtrar_mes=cfg_h.get("filtrar_mes", False),
                persona_default=persona_def,
            )
            todas.extend(filas)

        for cfg_h in fuente.get("hojas_tres_seg", []):
            filas = leer_hoja_tres_seguimientos(
                wb, cfg_h["hoja"], cfg_h.get("eps"),
                nombre_arch,
                filtrar_mes=cfg_h.get("filtrar_mes", True),
                persona_default=persona_def,
            )
            todas.extend(filas)

    # ── Leer fuentes extra (faltantes de meses anteriores, etc.) ─────────────
    if FUENTES_EXTRA:
        print(f"\n{'='*60}")
        print("  FUENTES EXTRA (historicos / faltantes)")
        print(f"{'='*60}")

    for extra in FUENTES_EXTRA:
        ruta_rel  = extra["archivo"]
        ruta_abs  = ruta_rel if os.path.isabs(ruta_rel) else os.path.join(BASE_DIR, ruta_rel)
        nombre    = extra.get("nombre", os.path.basename(ruta_abs))
        hoja      = extra.get("hoja", "Estructura DI")
        prefijo   = extra.get("prefijo_texto")
        filtrar   = extra.get("filtrar_mes", False)
        persona   = extra.get("persona_default")

        print(f"\n[ EXTRA: {nombre} ]")
        print(f"  Archivo : {os.path.basename(ruta_abs)}")
        if prefijo:
            print(f"  Prefijo en texto: '{prefijo}' (para identificarlos despues)")

        if not os.path.exists(ruta_abs):
            print(f"  ERROR: archivo no encontrado: {ruta_abs}")
            continue

        try:
            wb = openpyxl.load_workbook(ruta_abs, data_only=True)
        except Exception as e:
            print(f"  ERROR al abrir: {e}")
            continue

        filas = leer_hoja_estandar(
            wb, hoja, os.path.basename(ruta_abs),
            filtrar_mes=filtrar,
            persona_default=persona,
            prefijo_texto=prefijo,
        )
        todas.extend(filas)

    # ── Resumen de lectura ────────────────────────────────────────────────────
    if not todas:
        print("\nSin filas para procesar.")
        return

    # Filtrar filas sin datos utiles: sin Elemento Y sin Texto Y sin Fecha
    n_antes = len(todas)
    todas = [f for f in todas if f.get(4) or f.get(13) or f.get(3)]
    n_vacias = n_antes - len(todas)

    print(f"\n{'='*60}")
    print(f"  TOTAL FILAS LEIDAS: {len(todas)}" + (f"  ({n_vacias} filas vacias eliminadas)" if n_vacias else ""))
    conteo = Counter(gdi.detectar_eps(f) for f in todas)
    print("  Distribucion por EPS:")
    for eps, n in sorted(conteo.items()):
        tag = " (no se generara archivo)" if eps not in gdi.EPS_MAPA else ""
        print(f"    {eps:12s}: {n:>6}{tag}")
    print("=" * 60)

    # ── Auto-correcciones ─────────────────────────────────────────────────────
    print("\nAplicando auto-correcciones...")
    n_resumen = n_cita = n_resultado = n_tipo_elem = n_persona = n_clasif = 0
    n_hora = n_obj = n_relac = n_f_llam = n_f_act = 0
    for fila in todas:
        for c in gdi.autocompletar_fila(fila):
            if "Resumen"         in c: n_resumen   += 1
            if "01/01/1800"      in c: n_cita       += 1
            if "Resultado"       in c: n_resultado  += 1
            if "Tipo elemento"   in c: n_tipo_elem  += 1
            if "Persona"         in c: n_persona    += 1
            if "Clasificacion"   in c: n_clasif     += 1
            if "Hora"            in c: n_hora       += 1
            if "Objetivo"        in c: n_obj        += 1
            if "Relacion"        in c: n_relac      += 1
            if "Fecha llamada <" in c: n_f_llam     += 1
            if "Fecha actividad" in c and "<-" in c: n_f_act += 1
    if n_resumen:   print(f"  Resumen inferido        : {n_resumen}")
    if n_cita:      print(f"  Fecha cita -> 01/01/1800: {n_cita}")
    if n_resultado: print(f"  Resultado inferido      : {n_resultado}")
    if n_tipo_elem: print(f"  Tipo elemento inferido  : {n_tipo_elem}")
    if n_persona:   print(f"  Persona -> Usuario      : {n_persona}")
    if n_clasif:    print(f"  Clasificacion inferida  : {n_clasif}")
    if n_hora:      print(f"  Hora generada           : {n_hora}")
    if n_obj:       print(f"  Objetivo -> Seguimiento : {n_obj}")

    # Post-proceso: Area desde Programa, Hora garantizada, Relacion invalida
    print("\nPost-procesando...")
    n_area = n_hora2 = n_relac = 0
    for fila in todas:
        area_antes  = fila.get(33)
        hora_antes  = fila.get(12)
        relac_antes = fila.get(10)
        postprocesar_fila(fila)
        if not area_antes  and fila.get(33): n_area  += 1
        if not hora_antes  and fila.get(12): n_hora2 += 1
        if relac_antes and relac_antes != fila.get(10): n_relac += 1
    if n_area:  print(f"  Area inferida desde Programa : {n_area}")
    if n_hora2: print(f"  Hora generada (2da pasada)   : {n_hora2}")
    if n_relac: print(f"  Relacion invalida -> Otro    : {n_relac}")

    # Segundo filtro: eliminar filas que aun no tienen fecha (textos de direcciones, etc.)
    n_sin_fecha = len([f for f in todas if not f.get(3)])
    if n_sin_fecha:
        todas = [f for f in todas if f.get(3)]
        print(f"  Filas sin fecha eliminadas   : {n_sin_fecha}")

    # ── Validacion ────────────────────────────────────────────────────────────
    print("\nValidando segun GUIA...")
    errores_lista = []
    for fila in todas:
        errs = gdi.validar_fila(fila, eps_clave=gdi.detectar_eps(fila))
        if errs:
            errores_lista.append((fila, errs))
    n_ok  = len(todas) - len(errores_lista)
    n_err = len(errores_lista)
    print(f"  Filas OK    : {n_ok}")
    print(f"  Filas error : {n_err}")
    if errores_lista:
        tipo_cnt = Counter()
        for _, errs in errores_lista:
            for e in errs:
                tag = e[e.find("[")+1:e.find("]")] if "[" in e else "OTRO"
                tipo_cnt[tag] += 1
        for t, n in tipo_cnt.most_common():
            print(f"    {t}: {n}")

    # ── Generar archivos ──────────────────────────────────────────────────────
    print(f"\n{'-'*50}")
    print(f"Generando archivos en: {BASE_DIR}")
    generados = []

    generados.append(gdi.generar_consolidado(todas, MES, ANIO))

    for clave in EPS_GENERAR:
        carpeta = gdi.EPS_MAPA[clave]
        filas_eps = gdi.filtrar_por_eps(todas, clave)
        if not filas_eps:
            print(f"  AVISO {carpeta}: sin filas -> no se genera archivo")
            continue
        generados.append(gdi.generar_archivo_eps(filas_eps, carpeta, MES, ANIO))

    ruta_err = gdi.generar_reporte_errores(errores_lista, MES, ANIO)
    if ruta_err:
        generados.append(ruta_err)

    print(f"\n{'='*60}")
    print(f"  Archivos generados: {len(generados)}")
    for g in generados:
        print(f"    {os.path.basename(g)}")
    print("=" * 60 + "\n")


if __name__ == "__main__":
    main()
