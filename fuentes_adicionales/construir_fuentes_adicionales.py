# -*- coding: utf-8 -*-
"""
Script: construir_fuentes_adicionales.py
Uso: python construir_fuentes_adicionales.py
Genera: DI Y FA/FUENTES ADICIONALES/FUENTES ADICIONALES ACTUAL.xlsx
Actualizar la ruta BASE cada mes si cambia.
"""

import pandas as pd
import numpy as np
import re
import os
import io
import unicodedata

def quitar_tildes(s):
    """Elimina tildes/diacriticos para comparacion robusta."""
    return ''.join(c for c in unicodedata.normalize('NFD', str(s))
                   if unicodedata.category(c) != 'Mn')

BASE = r"C:\202 NEW"
OUT  = os.path.join(BASE, "DI Y FA", "FUENTES ADICIONALES", "FUENTES ADICIONALES ACTUAL.xlsx")

COLS = ['Tipo_de_documento', 'Número_de_identificación', 'Código_de_actividad',
        'Fecha_de_actividad', 'Resultado_del_procedimiento', 'Anular', 'PLAN_BENEFICIOS']

# ── Mapeo de tipos de documento a códigos admitidos ──────────────────────────
MAPA_TIPO_DOC = {
    # RC
    'REGISTROCIVÍL': 'RC', 'REGISTROCIVIL': 'RC',
    'REGISTRO CIVIL': 'RC', 'REGISTRO_CIVIL': 'RC',
    # TI
    'TARJETA_DE_IDENTIDAD': 'TI', 'TARJETA DE IDENTIDAD': 'TI',
    # CC
    'CÉDULA_CIUDADANÍA': 'CC', 'CEDULA_CIUDADANIA': 'CC',
    'CÉDULA CIUDADANÍA': 'CC', 'CEDULA CIUDADANIA': 'CC',
    # CC (variantes con "DE")
    'CÉDULA DE CIUDADANÍA': 'CC', 'CEDULA DE CIUDADANIA': 'CC',
    # CE
    'CÉDULA_EXTRANJERÍA': 'CE', 'CEDULA_EXTRANJERIA': 'CE',
    'CÉDULA EXTRANJERÍA': 'CE', 'DE': 'CE', 'DOCUMENTO EXTRANJERO': 'CE',
    # PA
    'PASAPORTE': 'PA',
    # MS
    'MENOR_SIN_IDENTIFICACIÓN': 'MS', 'MENOR SIN IDENTIFICACIÓN': 'MS',
    'MENOR_SIN_IDENTIFICACION': 'MS',
    # AS
    'ADULTO_SIN_IDENTIFICACIÓN': 'AS', 'ADULTO SIN IDENTIFICACIÓN': 'AS',
    'ADULTO_SIN_IDENTIFICACION': 'AS',
    # NV
    'CER_NACIDO_VIVO': 'NV', 'CNV': 'NV', 'CERTIFICADO_NACIDO_VIVO': 'NV',
    'CERTIFICADO NACIDO VIVO': 'NV', 'NACIDO VIVO': 'NV', 'NACIDO_VIVO': 'NV',
    # PE
    'PERMISO_ESPECIAL_PERMANENCIA': 'PE', 'PERMISO ESPECIAL PERMANENCIA': 'PE',
    # SC
    'SALVOCONDUCTO': 'SC',
    # PT
    'PPT': 'PT', 'PERMISO PROTECCION': 'PT', 'PERMISO_PROTECCION': 'PT',
    'PERMISO_ESPECIAL_PERMANENCIA_TEMPORAL': 'PT',
    'PERMISO POR PROTECCIÓN TEMPORAL': 'PT', 'PERMISO POR PROTECCION TEMPORAL': 'PT',
}

def leer_bytes(path):
    """Lee el archivo y descarta bytes nulos extra que Excel agrega tras el EOCD del ZIP."""
    with open(path, 'rb') as f:
        data = f.read()
    eocd = data.rfind(b'PK\x05\x06')
    if eocd != -1 and eocd + 22 < len(data):
        data = data[:eocd + 22]
    return io.BytesIO(data)

def leer_excel(path, sheet_name=0, **kwargs):
    """pd.read_excel usando leer_bytes. Si la hoja no existe usa la primera."""
    bio = leer_bytes(path)
    try:
        return pd.read_excel(bio, sheet_name=sheet_name, **kwargs)
    except ValueError:
        # La hoja no existe — usar la primera disponible
        bio.seek(0)
        xl = pd.ExcelFile(bio)
        primera = xl.sheet_names[0]
        print(f"   (hoja '{sheet_name}' no encontrada, usando '{primera}')")
        bio.seek(0)
        return pd.read_excel(bio, sheet_name=primera, **kwargs)

def normalizar_tipo_doc(serie):
    return (serie.astype(str).str.strip().str.upper()
            .map(lambda x: MAPA_TIPO_DOC.get(x, x)))

def limpiar_numerico(serie):
    """Convierte resultados como '<50' o '>70' al valor numérico límite.
    '<50' -> 50 (mínimo reportable),  '>70' -> 70 (máximo reportable).
    Valores ya numéricos se conservan.  Texto sin número -> NaN.
    """
    def _parse(v):
        if pd.isna(v):
            return np.nan
        try:
            return float(v)
        except (ValueError, TypeError):
            s = str(v).strip()
            m = re.search(r'[\d]+(?:[.,][\d]+)?', s)
            if m:
                return float(m.group().replace(',', '.'))
            return np.nan
    return serie.apply(_parse)

dfs = []

def buscar_excel(carpeta_raiz, nombre_raiz, subcarpeta=None):
    """Intenta abrir el archivo raíz; si falla busca el más reciente en la subcarpeta."""
    import zipfile
    ruta_raiz = os.path.join(BASE, carpeta_raiz, nombre_raiz) if carpeta_raiz else os.path.join(BASE, nombre_raiz)
    # Validar que el ZIP esté completo
    try:
        with open(ruta_raiz, 'rb') as f:
            data = f.read()
        if data.rfind(b'PK\x05\x06') != -1:
            return ruta_raiz
    except Exception:
        pass
    # Buscar en subcarpeta el xlsx más reciente
    if subcarpeta:
        sub = os.path.join(BASE, subcarpeta)
        candidatos = [os.path.join(sub, f) for f in os.listdir(sub) if f.upper().endswith('.XLSX')]
        candidatos = sorted(candidatos, key=os.path.getmtime, reverse=True)
        for c in candidatos:
            try:
                with open(c, 'rb') as f:
                    data = f.read()
                if data.rfind(b'PK\x05\x06') != -1:
                    print(f"   (usando: {os.path.basename(c)})")
                    return c
            except Exception:
                continue
    raise FileNotFoundError(f"No se encontró archivo válido para: {nombre_raiz}")

def bloque(df_in, col_tipo, col_id, actividad, col_fecha, col_resultado=None, col_plan=None):
    """Extrae y estandariza un bloque de datos hacia el formato TOTAL."""
    out = pd.DataFrame()
    out['Tipo_de_documento']         = df_in[col_tipo]
    out['Número_de_identificación']  = df_in[col_id].astype(str).replace({'nan': None, 'None': None, '': None})
    out['Código_de_actividad']       = actividad if isinstance(actividad, str) else df_in[actividad]
    out['Fecha_de_actividad']        = df_in[col_fecha]
    out['Resultado_del_procedimiento'] = df_in[col_resultado] if col_resultado and col_resultado in df_in.columns else None
    out['Anular']                    = None
    out['PLAN_BENEFICIOS']           = df_in[col_plan] if col_plan and col_plan in df_in.columns else None
    # Siempre requerir tipo doc, ID y fecha
    drop_cols = ['Tipo_de_documento', 'Número_de_identificación', 'Fecha_de_actividad']
    # Si la actividad tiene resultado, también descartar los que están en blanco
    if col_resultado:
        drop_cols.append('Resultado_del_procedimiento')
    return out.dropna(subset=drop_cols)

print("Leyendo archivos fuente...\n")

# ─────────────────────────────────────────────
# 1. TAMIZAJE VISUAL -> AGUDEZA_VISUAL
# ─────────────────────────────────────────────
print("1. TAMIZAJE VISUAL...")
tv = leer_excel(buscar_excel(None, "TAMIZAJE VISUAL.xlsx", "TAMIZAJE VISUAL"),
                sheet_name='DGDATATABLE')
dfs.append(bloque(tv, 'Tipo Identificación', 'DOC_PACIENTE',
                  'AGUDEZA_VISUAL', 'FEC_FOLIO', col_plan='PLAN_BENEFICIOS'))

# ─────────────────────────────────────────────
# 2. ODONTOLOGIA INDICE COP -> ATENCION_BUCAL_ODONT + SALUD_BUCAL
# ─────────────────────────────────────────────
print("2. ODONTOLOGIA INDICE COP...")
cop = leer_excel(buscar_excel(None, "ODONTOLOGIA INDICE COP.xlsx", "ODONTOLOGIA INDICE COP"),
                 sheet_name='DGDATATABLE')
dfs.append(bloque(cop, 'Tipo Identificación', 'DOC_PACIENTE',
                  'ATENCION_BUCAL_ODONT', 'FEC_FOLIO', col_plan='PLAN_BENEFICIOS'))
dfs.append(bloque(cop, 'Tipo Identificación', 'DOC_PACIENTE',
                  'SALUD_BUCAL', 'FEC_FOLIO', col_resultado='Column1', col_plan='PLAN_BENEFICIOS'))

# ─────────────────────────────────────────────
# 3. DYNAMIC PRODUCTION -> múltiples actividades
# ─────────────────────────────────────────────
print("3. DYNAMIC PRODUCTION...")
dp = leer_excel(os.path.join(BASE, "DYNAMIC PRODUCTION.xlsx"), sheet_name="PRODUCCION RQ")

MAPA_DP = {
    'SELLANTES':                  'SELLANTES',
    'PLACA':                      'PLACA',
    'FLUOR':                      'FLUOR',
    'EDUCACION GRUPAL':              'EDUCACION_GRUPAL',
    'EDUCACION POR AGENTE EDUCATIVO':'EDUCACION_GRUPAL',
    'NUTRICION CONTROL':          'NUTRICION',
    'NUTRICION PVEZ':             'NUTRICION',
    # MAMOGRAFIA viene de RUTA CANCER (sección 10) con resultado BIRADS — no usar DYNAMIC
    # 'MAMOGRAFIA':               'MAMOGRAFIA',
    'EDUCACIONES':                'EDUCACION_INDIVIDUAL',
    'EDUCACION POR ODONTOLOGIA':  'EDUCACION_INDIVIDUAL',
    'EDUCACION POR HIGIENE ORAL': 'EDUCACION_INDIVIDUAL',
    # Pendiente agregar si aparecen: 'CONS_PRECONCEPCIONAL'
}
dp_f = dp[dp['Cups.ACTIVIDAD'].isin(MAPA_DP)].copy()
dp_f['_CODIGO'] = dp_f['Cups.ACTIVIDAD'].map(MAPA_DP)

df_dp = pd.DataFrame({
    'Tipo_de_documento':          dp_f['TIPO_DOC'],
    'Número_de_identificación':   dp_f['DOC_PACIENTE'].astype(str),
    'Código_de_actividad':        dp_f['_CODIGO'],
    'Fecha_de_actividad':         dp_f['FEC_SERVICIO'],
    'Resultado_del_procedimiento': None,
    'Anular':                     None,
    'PLAN_BENEFICIOS':            dp_f['NOM_PLAN'],
})
dfs.append(df_dp.dropna(subset=['Tipo_de_documento', 'Número_de_identificación', 'Fecha_de_actividad']))

# ─────────────────────────────────────────────
# 4. ATENCION CONSULTA EXTERNA -> PSICOLOGIA + PSIQUIATRIA
# ─────────────────────────────────────────────
print("4. ATENCION CONSULTA EXTERNA...")
ce = leer_excel(os.path.join(BASE, "ATENCION CONSULTA EXTERNA.xlsx"),
                sheet_name='ATENCION CONSULTA EXTERNA')
for keyword, actividad in [('PSICOLOG', 'PSICOLOGIA'), ('PSIQUIAT', 'PSIQUIATRIA'),
                           ('TRABAJO SOCIAL', 'TRABAJO_SOCIAL'),
                           ('INTERCONSULTA TRABAJO', 'TRABAJO_SOCIAL')]:
    filt = ce[ce['NOM_HISTORIA'].str.upper().str.contains(keyword, na=False)]
    dfs.append(bloque(filt, 'Tipo Identificación', 'DOC_PACIENTE',
                      actividad, 'FEC_FOLIO', col_plan='PLAN_BENEFICIOS'))

# ─────────────────────────────────────────────
# 5. HC CONSOLIDADA -> tests clínicos múltiples
#    ANTIGENO_GESTANTES se agrega en una fase posterior
# ─────────────────────────────────────────────
print("5. HC CONSOLIDADA...")
hc = leer_excel(os.path.join(BASE, "HC CONSOLIDADA.xlsx"))

CONV_APGAR = {
    'NORMAL': 4, 'DISFUNCIÓN LEVE': 1, 'DISFUNCIÓN MODERADA': 2, 'DISFUNCIÓN SEVERA': 3,
}
CONV_LAWTON = {
    'DEPENDENCIA TOTAL': 1, 'DEPENDENCIA SEVERA': 2, 'DEPENDENCIA MODERADA': 3,
    'DEPENDENCIA LIGERA': 4, 'INDEPENDIENTE': 5,
}

CONV_BARTHEL = {
    'DEPENDENCIA TOTAL':    1,
    'DEPENDENCIA MODERADA': 3,
    'DEPENDENCIA LEVE':     4,
    'INDEPENDENCIA':        5,
}
CONV_EPOC = {'NEGATIVO': 1, 'POSITIVO': 2}
CONV_RIESGO = {'RIESGO ALTO': 4, 'RIESGO BAJO': 5, 'RIESGO MODERADO': 6}

# BARTHEL — columna correcta con conversión
hc_barthel = hc.copy()
hc_barthel['_BARTHEL'] = (hc_barthel['GRADO DE DEPENDENCIA ÍNDICE DE BARTHEL']
                           .astype(str).str.strip().str.upper().map(CONV_BARTHEL))
dfs.append(bloque(hc_barthel, 'Tipo Identificación', 'DOC_PACIENTE',
                  'TEST_BARTHEL', 'FEC_FOLIO', col_resultado='_BARTHEL', col_plan='PLAN_BENEFICIOS'))

# EPOC
hc_epoc = hc.copy()
hc_epoc['_EPOC'] = (hc_epoc['CUESTIONARIO TAMIZAJE DE EPOC']
                    .astype(str).str.strip().str.upper().map(CONV_EPOC))
dfs.append(bloque(hc_epoc, 'Tipo Identificación', 'DOC_PACIENTE',
                  'TEST_EPOC', 'FEC_FOLIO', col_resultado='_EPOC', col_plan='PLAN_BENEFICIOS'))

# FINDRISC y FRAMINGHAM
for actividad, col_res in [('TEST_FINNISH_RISK', 'FINDRISC'), ('TEST_FRAMINGHAN', 'FRAMINGHAM')]:
    hc_r = hc.copy()
    hc_r['_RIESGO'] = hc_r[col_res].astype(str).str.strip().str.upper().map(CONV_RIESGO)
    dfs.append(bloque(hc_r, 'Tipo Identificación', 'DOC_PACIENTE',
                      actividad, 'FEC_FOLIO', col_resultado='_RIESGO', col_plan='PLAN_BENEFICIOS'))

# Tests sin conversión (numérico directo)
for actividad, col_res in [
    ('VALORACION_INTEGRAL', None),
]:
    dfs.append(bloque(hc, 'Tipo Identificación', 'DOC_PACIENTE',
                      actividad, 'FEC_FOLIO', col_resultado=col_res, col_plan='PLAN_BENEFICIOS'))

# TA_SISTOLICA y TA_DIASTOLICA — desde HC CONSOLIDADA
hc_ta = hc[['Tipo Identificación', 'DOC_PACIENTE', 'FEC_FOLIO', 'PLAN_BENEFICIOS',
            'Tension arterial sistolica', 'Tension arterial diastolica']].copy()
for act, col_ta in [('TA_SISTOLICA', 'Tension arterial sistolica'),
                    ('TA_DIASTOLICA', 'Tension arterial diastolica')]:
    # Excluir sin valor, con 0 o con 1 (valores no válidos)
    _ta_num = pd.to_numeric(hc_ta[col_ta], errors='coerce')
    hc_ta_f = hc_ta[hc_ta[col_ta].notna() & ~_ta_num.isin([0, 1])].copy()
    dfs.append(bloque(hc_ta_f, 'Tipo Identificación', 'DOC_PACIENTE',
                      act, 'FEC_FOLIO', col_resultado=col_ta, col_plan='PLAN_BENEFICIOS'))

# TEST_APGAR_FAMILIAR — convertir texto a código numérico
hc_apgar = hc.copy()
hc_apgar['APGAR_F'] = hc_apgar['APGAR_F'].astype(str).str.strip().str.upper().map(CONV_APGAR)
dfs.append(bloque(hc_apgar, 'Tipo Identificación', 'DOC_PACIENTE',
                  'TEST_APGAR_FAMILIAR', 'FEC_FOLIO', col_resultado='APGAR_F', col_plan='PLAN_BENEFICIOS'))

# TEST_LAWTON_BRODY — convertir texto a código numérico
hc_lawton = hc.copy()
hc_lawton['LAWTON BRODY resultado'] = hc_lawton['LAWTON BRODY resultado'].astype(str).str.strip().str.upper().map(CONV_LAWTON)
dfs.append(bloque(hc_lawton, 'Tipo Identificación', 'DOC_PACIENTE',
                  'TEST_LAWTON_BRODY_(DEPENDENCIA)', 'FEC_FOLIO',
                  col_resultado='LAWTON BRODY resultado', col_plan='PLAN_BENEFICIOS'))

# ─────────────────────────────────────────────
# 6. LABORATORIOS 2026 -> cada hoja por separado
#    Resultado: columna RESULTADO (nueva) o ALFA_ALFA (respaldo)
#    Labs de texto -> código numérico | Labs numéricos -> limpiar_numerico
# ─────────────────────────────────────────────
print("6. LABORATORIOS 2026...")
LAB_PATH = os.path.join(BASE, "LABORATORIOS", "REPORTE MES.xlsx")

# (hoja_excel, Código_de_actividad, col_resultado, conversion_texto)
# conversion_texto: None = numérico directo, dict = mapeo texto->número
CONV_REACTIVO  = {'REACTIVO': 4, 'NO REACTIVO': 5, 'REACTIVA': 4, 'NO REACTIVA': 5,
                  'POSITIVO': 4, 'POSITIVA': 4, 'NEGATIVO': 5, 'NEGATIVA': 5}
CONV_SOMF      = {'POSITIVO': 4, 'NEGATIVO': 5}
CONV_EMBARAZO  = {'POSITIVO': 1, 'POSITIVA': 1, 'NEGATIVO': 2, 'NEGATIVA': 2, 'INDETERMINADO': 3}

COL_FALLBACK = 'Hojas.Data.ALFA_ALFA'   # columna de respaldo si no existe RESULTADO

LABS = [
    # (hoja_excel,               Código_actividad,       col_resultado_fijo,  conversion)
    # col_resultado_fijo=None -> busca automáticamente RESULTADO o ALFA_ALFA
    ('HEMOGLOBINA',               'HEMOGLOBINA',          None,                None),
    ('HEMOGLOBINA (HEMOGRAMA B)', 'HEMOGLOBINA',          None,                None),
    ('GLUCOSA EN SUERO',          'GLICEMIA_BASAL',       None,                None),
    ('HDL',                       'HDL',                  None,                None),
    ('LDL',                       'LDL',                  'RESULTADO LDL',     None),
    ('TRIGLICERIDOS',             'TRIGLICERIDOS',        None,                None),
    ('HEMATOCRITO',               'HEMATOCRITO',          None,                None),
    ('COLESTEROL TOTAL',          'COLESTEROL_TOTAL',     None,                None),
    ('CRETININA EN SUERO',        'CREATININA',           None,                None),
    ('CREATININA',                'CREATININA',           None,                None),
    ('HEMOGLOBINA GLICOSILADA',   'HEMOGLOBINA_GLICOSIL', None,                None),
    ('MICROALBUMINURIA',          'MICROALBUMINURIA',     None,                None),
    ('ANTIGENO PROSTATICO PSA',   'PSA',                  None,                None),
    ('ACIDO FOLICO',              'ACIDO_FOLICO',         None,                None),
    ('SIFILIS Y POST',            'SEROLOGIA_SIFILIS',    None,                CONV_REACTIVO),
    ('TREPONEMICA SIFILIS',       'SEROLOGIA_SIFILIS',    None,                CONV_REACTIVO),
    ('VIH Y  POST',               'ELISA_VIH',            None,                CONV_REACTIVO),
    ('VIH ',                      'ELISA_VIH',            None,                CONV_REACTIVO),
    ('HEPATITIS C',               'HEPATITIS_C',          None,                CONV_REACTIVO),
    # TODO: HEPATITIS_B — excluida para revisión en la próxima edición (valores numéricos a validar)
    # ('HEPATITIS B',             'HEPATITIS_B',          None,                None),
    ('SANGRE OCULTA EN MATERIA FE', 'SOMF',               None,                CONV_SOMF),
    ('GONADOTROPINA',             'PRUEBA_EMBARAZO',      None,                CONV_EMBARAZO),
    ('BACILOSCOPIA',              'BACILOSCOPIA',         None,                None),
]

def _col_resultado(df, col_fijo):
    """Devuelve la columna de resultado correcta:
       1. col_fijo si está definida y existe
       2. 'RESULTADO' si existe en el df
       3. 'Hojas.Data.ALFA_ALFA' como fallback
    """
    if col_fijo and col_fijo in df.columns:
        return col_fijo
    if 'RESULTADO' in df.columns:
        return 'RESULTADO'
    if COL_FALLBACK in df.columns:
        return COL_FALLBACK
    return None

for hoja, actividad, col_fijo, conv in LABS:
    try:
        df_l = leer_excel(LAB_PATH, sheet_name=hoja)
        col_res = _col_resultado(df_l, col_fijo)
        resultado = df_l[col_res] if col_res else None
        if conv and resultado is not None:
            resultado = resultado.astype(str).str.upper().str.strip().map(conv)
        elif resultado is not None:
            # Numérico: convierte '<50' / '>70' al valor límite
            resultado = limpiar_numerico(resultado)
        row = pd.DataFrame({
            'Tipo_de_documento':           df_l['Hojas.Data.Tipo de documento'],
            'Número_de_identificación':    df_l['Hojas.Data.Numero de documento'].astype(str),
            'Código_de_actividad':         actividad,
            'Fecha_de_actividad':          df_l['Hojas.Data.Fecha de validación del resultado'],
            'Resultado_del_procedimiento': resultado,
            'Anular':                      None,
            'PLAN_BENEFICIOS':             df_l['Hojas.Data.Afiliación (EPS)'],
        })
        # Descartar sin fecha y sin resultado
        drop_cols = ['Tipo_de_documento', 'Número_de_identificación',
                     'Fecha_de_actividad', 'Resultado_del_procedimiento']
        dfs.append(row.dropna(subset=drop_cols))
    except Exception as e:
        print(f"   [!] Hoja '{hoja}' no encontrada: {e}")

# ─────────────────────────────────────────────
# 7. HC PRIMERA INFANCIA E INFANCIA -> TAMIZAJE_VALE
# ─────────────────────────────────────────────
print("7. HC PRIMERA INFANCIA...")
CONV_VALE = {'PASA': 5, 'FALLA': 4}
hcpi = leer_excel(buscar_excel(None, "HC PRIMERA INFANCIA E INFANCIA.xlsx", "HC PRIMER INFANCIA"),
                  sheet_name='DGDATATABLE')
hcpi['INTERPRETACION VALE'] = (hcpi['INTERPRETACION VALE']
                                .astype(str).str.strip().str.upper()
                                .str.extract(r'^(PASA|FALLA)', expand=False)
                                .map(CONV_VALE))
dfs.append(bloque(hcpi, 'Tipo Identificación', 'DOC_PACIENTE',
                  'TAMIZAJE_VALE', 'FEC_FOLIO',
                  col_resultado='INTERPRETACION VALE', col_plan='PLAN_BENEFICIOS'))

# ─────────────────────────────────────────────
# 8. LACTANCIA MATERNA -> LACTANCIA_MATERNA + EDAD_LACTANCIA_EXC
# ─────────────────────────────────────────────
print("8. LACTANCIA MATERNA...")
lm = leer_excel(buscar_excel(None, "LACTANCIA MATERNA.xlsx", "LACTANCIA MATERNA"),
                sheet_name='DGDATATABLE')
dfs.append(bloque(lm, 'Tipo Identificación', 'DOC_PACIENTE',
                  'LACTANCIA_MATERNA', 'FEC_FOLIO', col_plan='PLAN_BENEFICIOS'))
dfs.append(bloque(lm, 'TIPO DE DOCUMENTO RN:', 'NUMERO DE DOCUMENTO RN:',
                  'EDAD_LACTANCIA_EXC', 'FEC_FOLIO',
                  col_resultado='EDAD DEL BEBE', col_plan='PLAN_BENEFICIOS'))

# ─────────────────────────────────────────────
# 9. BASE MATERNO -> EVENTO_OBSTETRICO
#    Fuente: CONSOLIDADO NACIDO VIVO
#    Tipo Parto: ESPONTÁNEO/INSTRUMENTADO=1(Parto) | CESÁREA=2
# ─────────────────────────────────────────────
print("9. BASE MATERNO - EVENTO OBSTETRICO...")
CONV_PARTO = {
    'ESPONTANEO':    1,
    'INSTRUMENTADO': 1,
    'CESAREA':       2,
    'ABORTO':        3,
    'IVE':           4,
}
try:
    bm_path = os.path.join(BASE, "BASE NACIDOS VIVOS", "NACIMIENTOS_MAYO_2026.xlsx")
    bm = leer_excel(bm_path, sheet_name='NACIDOS VIVOS')
    bm['_PARTO'] = (bm['Tipo Parto'].astype(str).str.strip().str.upper()
                    .apply(quitar_tildes).map(CONV_PARTO))
    # Fecha viene con espacio inicial (' 2026-05-13') — limpiar antes de bloque
    bm['Fecha Nacimiento'] = pd.to_datetime(
        bm['Fecha Nacimiento'].astype(str).str.strip(), errors='coerce'
    )
    dfs.append(bloque(bm, 'Tipo Documento Madre', 'Numero Documento Madre',
                      'EVENTO_OBSTETRICO', 'Fecha Nacimiento',
                      col_resultado='_PARTO'))
except FileNotFoundError as e:
    print(f"   [!] EVENTO_OBSTETRICO omitido: {e}")

# ─────────────────────────────────────────────
# 10. RUTA CANCER -> MAMOGRAFIA + COLPOSCOPIA
#     Fuente: RES 202 SUBRED NORTE - ABRIL 2026 CANCER.xlsx
# ─────────────────────────────────────────────
print("10. RUTA CANCER - MAMOGRAFIA / COLPOSCOPIA...")
CANCER_PATH = os.path.join(BASE, "RUTA CANCER", "RES 202 SUBRED NORTE - ABRIL 2026 CANCER.xlsx")

# MAMOGRAFIA (hoja 'MAMOGRAFIA ' — tiene espacio al final)
try:
    mamo = leer_excel(CANCER_PATH, sheet_name='MAMOGRAFIA ')
    COL_FECHA_MAMO   = '96. \nFecha de toma de mamografía'
    COL_RES_MAMO     = '97. \nResultado de mamografía'
    COL_TIPO_MAMO    = 'Tipo de identificación del usuario'
    COL_ID_MAMO      = 'Numero de Identificacion'
    COL_PLAN_MAMO    = 'FINANCIADOR'
    # Solo filas con fecha de mamografía
    mamo_f = mamo[mamo[COL_FECHA_MAMO].notna()].copy()
    mamo_f['_RES'] = limpiar_numerico(mamo_f[COL_RES_MAMO])
    dfs.append(bloque(mamo_f, COL_TIPO_MAMO, COL_ID_MAMO,
                      'MAMOGRAFIA', COL_FECHA_MAMO,
                      col_resultado='_RES', col_plan=COL_PLAN_MAMO))
    print(f"   MAMOGRAFIA: {len(mamo_f):,} registros")
except Exception as e:
    print(f"   [!] MAMOGRAFIA: {e}")

# COLPOSCOPIA — se activa cuando haya datos en la misma hoja
# Resultado: 1=Positivo, 2=Negativo, 21=Sin dato
CONV_COLPO = {'POSITIVO': 1, 'POSITIVA': 1, 'NEGATIVO': 2, 'NEGATIVA': 2, 'SIN DATO': 21}
try:
    colpo = leer_excel(CANCER_PATH, sheet_name='MAMOGRAFIA ')
    COL_FECHA_COLPO = '91. \nFecha de colposcopia'
    colpo_f = colpo[colpo[COL_FECHA_COLPO].notna()].copy()
    if colpo_f.empty:
        print("   COLPOSCOPIA: sin datos por ahora (se activará automáticamente).")
    else:
        colpo_f['_COLPO'] = colpo_f[COL_FECHA_COLPO].astype(str).str.upper().map(CONV_COLPO)
        dfs.append(bloque(colpo_f, COL_TIPO_MAMO, COL_ID_MAMO,
                          'COLPOSCOPIA', COL_FECHA_COLPO,
                          col_resultado='_COLPO', col_plan=COL_PLAN_MAMO))
        print(f"   COLPOSCOPIA: {len(colpo_f):,} registros")
except Exception as e:
    print(f"   [!] COLPOSCOPIA: {e}")

# ─────────────────────────────────────────────
# 11. PLANIFICACION FAMILIAR -> PLANIFICACION
# ─────────────────────────────────────────────
print("11. PLANIFICACION FAMILIAR...")
pf = leer_excel(os.path.join(BASE, "PLANIFICACION FAMILIAR DEFINITIVO.xlsx"),
                sheet_name='PLANIFICACION FAMILIAR')
dfs.append(bloque(pf, 'Tipo Identificación', 'DOC_PACIENTE',
                  'PLANIFICACION', 'FEC_FOLIO', col_plan='PLAN_BENEFICIOS'))

# ─────────────────────────────────────────────
# 12. BUSQUEDAS -> ANTIGENO_GESTANTES
#     Fuente: BASE MATERNO/Busquedas Mayo 26.xlsx, hoja 202
#     Resultado: col CB -> 4=Reactivo, 5=No reactivo
# ─────────────────────────────────────────────
print("12. ANTIGENO GESTANTES...")
ag_raw = leer_excel(os.path.join(BASE, "BASE MATERNO", "Busquedas Mayo 26.xlsx"),
                    sheet_name='202', header=1)
# Acceso por índice de columna para evitar conflictos de codificación con tildes
# D=3 (tipo doc), E=4 (ID), CA=78 (fecha), CB=79 (resultado)
ag = pd.DataFrame({
    'TipoDoc':    ag_raw.iloc[:, 3],
    'NumDoc':     ag_raw.iloc[:, 4],
    'Fecha':      ag_raw.iloc[:, 78],
    'Resultado':  ag_raw.iloc[:, 79],
})
# Valores ya numericos (5=No reactivo, 4=Reactivo, 21=Sin dato)
ag['_ANTIGENO'] = pd.to_numeric(ag['Resultado'], errors='coerce')
dfs.append(bloque(ag, 'TipoDoc', 'NumDoc',
                  'ANTIGENO_GESTANTES', 'Fecha',
                  col_resultado='_ANTIGENO'))

# ─────────────────────────────────────────────
# 13. BUSQUEDAS -> CONS_PRECONCEPCIONAL
#     Fuente: BASE MATERNO/Busquedas Mayo 26.xlsx, hoja 202
#     D=3 (tipo doc), E=4 (ID), AI=34 (Fecha Probable de Parto)
#     Filtro: Fecha Probable de Parto > 2026-06-30
# ─────────────────────────────────────────────
print("13. CONS_PRECONCEPCIONAL...")
# ag_raw ya fue cargado en sección 12 (mismo archivo y hoja)
cp = pd.DataFrame({
    'TipoDoc': ag_raw.iloc[:, 3],
    'NumDoc':  ag_raw.iloc[:, 4],
    'Fecha':   ag_raw.iloc[:, 34],   # AI = Fecha Probable de Parto
})
cp['Fecha'] = pd.to_datetime(cp['Fecha'], errors='coerce')
cp_f = cp[cp['Fecha'] > pd.Timestamp('2026-06-30')].copy()
print(f"   Registros con Fecha Probable Parto > jun-2026: {len(cp_f):,}")
dfs.append(bloque(cp_f, 'TipoDoc', 'NumDoc',
                  'CONS_PRECONCEPCIONAL', 'Fecha'))

# ─────────────────────────────────────────────
# CONSOLIDAR Y GUARDAR
# ─────────────────────────────────────────────
print("\nConsolidando...")
total = pd.concat(dfs, ignore_index=True)[COLS]

# Limpiar IDs que quedaron como string 'nan' por el astype(str)
total['Número_de_identificación'] = total['Número_de_identificación'].replace({'nan': None, 'None': None, '': None})

# Primer filtro: tipo_doc, ID y código de actividad obligatorios
total = total.dropna(subset=['Tipo_de_documento', 'Número_de_identificación', 'Código_de_actividad'])
total = total[total['Código_de_actividad'].astype(str).str.strip() != '']

total['Tipo_de_documento'] = normalizar_tipo_doc(total['Tipo_de_documento'])

# TODO: revisar si estos tipos de documento deben mapearse a un código válido
# Por ahora se descartan los registros cuyo tipo de documento contiene '_'
total = total[~total['Tipo_de_documento'].str.contains('_', na=False)]

# Formatear fecha como YYYY-MM-DD (texto)
total['Fecha_de_actividad'] = pd.to_datetime(
    total['Fecha_de_actividad'], errors='coerce', dayfirst=True
).dt.strftime('%Y-%m-%d')

# Segundo filtro: eliminar filas donde la fecha no pudo parsearse
total = total[total['Fecha_de_actividad'].notna()]
total = total[total['Fecha_de_actividad'].astype(str).str.strip().isin(['', 'NaT', 'None', 'nan']) == False]

total.to_excel(OUT, index=False, sheet_name='Sheet1')

print(f"\n[OK] Archivo consolidado generado: {OUT}")
print(f"   Total registros: {len(total):,}")

# ─────────────────────────────────────────────
# MALLAMAS — sin cruce de capita (archivo completo)
# MALLAMAS no maneja archivo de capitación mensual
# ─────────────────────────────────────────────
ruta_mallamas = os.path.join(BASE, "DI Y FA", "FUENTES ADICIONALES", "MALLAMAS",
                             "FUENTES ADICIONALES_MALLAMAS_ACTUAL.xlsx")
total.to_excel(ruta_mallamas, index=False, sheet_name='Sheet1')
print(f"   [OK] MALLAMAS (sin capita): {len(total):,} registros -> {ruta_mallamas}")


# ─────────────────────────────────────────────
# SEPARAR POR EPS (cruce con CAPITA)
# ─────────────────────────────────────────────
print("\nCruzando con CAPITA y separando por EPS...")

FA_DIR = os.path.join(BASE, "DI Y FA", "FUENTES ADICIONALES")
CAPITA_PATH = os.path.join(FA_DIR, "CAPITA.xlsx")

capita = leer_excel(CAPITA_PATH, sheet_name='CAPITA')
capita['NUMERO_ID'] = capita['NUMERO_ID'].astype(str).str.strip()
# Deduplicar CAPITA: si un ID aparece varias veces conservar solo el primero
# (evita inflar registros en el merge)
capita = capita.drop_duplicates(subset='NUMERO_ID', keep='first')
print(f"   CAPITA: {len(capita):,} afiliados unicos cargados")

# Cruce por número de documento
total_merge = total.merge(
    capita[['NUMERO_ID', 'ASEGURADOR']],
    left_on='Número_de_identificación',
    right_on='NUMERO_ID',
    how='left'
)

# CAPITAL SALUD -> FUERA DE CAPITA
EPS_CARPETAS = {
    'COOSALUD':  'COOSALUD',
    'FAMISANAR': 'FAMISANAR',
    'SANITAS':   'SANITAS',
    # MALLAMAS: sin capita — archivo completo (ver sección arriba)
}

# Guardar cada EPS en su carpeta
for eps, carpeta in EPS_CARPETAS.items():
    df_eps = total_merge[total_merge['ASEGURADOR'] == eps][COLS].reset_index(drop=True)
    if df_eps.empty:
        print(f"   [!] {eps}: sin registros, se omite.")
        continue
    ruta = os.path.join(FA_DIR, carpeta, f"FUENTES ADICIONALES_{eps}_ACTUAL.xlsx")
    df_eps.to_excel(ruta, index=False, sheet_name='Sheet1')
    print(f"   [OK] {eps}: {len(df_eps):,} registros -> {ruta}")

# Fuera de capita: CAPITAL SALUD + sin match
df_fuera = total_merge[
    total_merge['ASEGURADOR'].isna() | (total_merge['ASEGURADOR'] == 'CAPITAL SALUD')
][COLS].reset_index(drop=True)
ruta_fuera = os.path.join(FA_DIR, "FUENTES ADICIONALES_FUERA DE CAPITA_ACTUAL.xlsx")
df_fuera.to_excel(ruta_fuera, index=False, sheet_name='Sheet1')
print(f"   [OK] FUERA DE CAPITA: {len(df_fuera):,} registros -> {ruta_fuera}")

print(f"\nRegistros por actividad (total):")
print(total['Código_de_actividad'].value_counts().to_string())
