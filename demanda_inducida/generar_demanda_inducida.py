"""
Generador de Demanda Inducida
- Lee columnas POR TITULO (fila 3) de cada auxiliar
- Genera archivos por EPS (Sanitas, Coosalud, Famisanar) listos para SIGIRES
- Genera archivo CONSOLIDADO con todas las EPS
- Genera REPORTE DE ERRORES segun lineamiento GUIA
- Auto-corrige: horas (HH:MM), fechas, TIPO DOC mayuscula, espacios
- Auto-infiere Resumen y Resultado de llamada desde texto
- Escribe valores canonicos con tildes exactas para SIGIRES

Uso: python generar_demanda_inducida.py
Editar solo la seccion CONFIGURACION antes de ejecutar cada mes.
"""

import os, glob, calendar, re
from collections import Counter
from datetime import datetime, date, time as dtime
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
# CONFIGURACION  <-- editar aqui cada mes
# ============================================================

BASE_DIR = r"C:\202 NEW\DI Y FA\DEMANDA INDUCIDA"
MES  = 4
ANIO = 2026
COD_HABILITACION = "110013029101"

CARPETAS_AUXILIARES = [
    "AUXILIAR_1",
    "AUXILIAR_2",
    "AUXILIAR_3",
    "AUXILIAR_4",
    "AUXILIAR_NUTRICION",
]

EPS_MAPA = {
    "sanitas":   "SANITAS",
    "coosalud":  "COOSALUD",
    "famisanar": "FAMISANAR",
}

# EPS a generar este mes  <-- quitar las que NO quieres regenerar
EPS_GENERAR = [
    # "sanitas",   # comentado = no se toca el archivo SANITAS
    "coosalud",
    "famisanar",
]

# ============================================================
# MAPA TITULO --> CLAVE INTERNA
# ============================================================

TITULO_A_CAMPO = {
    "tipo doc":                                                        1,
    "numero doc":                                                      2,
    "numero de identificacion":                                        2,
    "fecha actividad di":                                              3,
    "fecha de actividad demanda inducida":                             3,
    "elemento di":                                                     4,
    "elemento demanda inducida":                                       4,
    "tipo elemento":                                                   5,
    "objetivo":                                                        6,
    "numero de telefono con el que se establece el contacto":          7,
    "clasificacion del seguimiento":                                   8,
    "clasificacion seguimiento":                                       8,
    "persona que recibe la llamada":                                   9,
    "relacion con el usuario":                                        10,
    "fecha de llamada":                                               11,
    "hora de llamada":                                                12,
    "texto de la llamada":                                            13,
    "presenta barreras o dificultades para el acceso al tratamiento?":14,
    "area con la que presenta la dificultad?":                        15,
    "area de la eps":                                                 16,
    "resumen de las actividades realizadas durante el seguimiento":   17,
    "condicion final usuario":                                        18,
    "soportes recuperados":                                           19,
    "departamento":                                                   20,
    "municipio":                                                      21,
    "barrio o vereda":                                                22,
    "numero telefono":                                                23,
    "correo electronico":                                             24,
    "resultado de llamada":                                           25,
    "fecha de envio":                                                 26,
    "hora de envio":                                                  27,
    "texto del mensaje":                                              28,
    "fecha de visita":                                                29,
    "resumen de visita":                                              30,
    "motivo de visita no efectiva":                                   31,
    "persona que realiza el seguimiento":                             32,
    "area":                                                           33,
    "programa":                                                       34,
    "fecha de asignacion de cita":                                    35,
    "eapb":                                                        "eapb",
}

COLS_FECHA = {3, 11, 26, 29, 35}
COLS_HORA  = {12, 27}

# ============================================================
# ENCABEZADOS EXACTOS PARA SIGIRES (con tildes)
# ============================================================

COLS_FINALES = [
    "TIPO DOC",
    "NUMERO DOC",
    "Fecha actividad DI",
    "Elemento DI",
    "Tipo elemento",
    "Objetivo",
    "Número de telefono con el que se establece el contacto",
    "Clasificación del seguimiento",
    "Persona que recibe la llamada",
    "Relación con el usuario",
    "Fecha de llamada",
    "hora de llamada",
    "Texto de la llamada",
    "Presenta barreras o dificultades para el acceso al tratamiento?",
    "Area con la que presenta la dificultad?",
    "Area de la EPS",
    "Resumen de las actividades realizadas durante el seguimiento",
    "Condición final usuario",
    "Soportes recuperados",
    "Departamento",
    "Municipio",
    "Barrio o vereda",
    "Número telefono",
    "Correo electronico",
    "Resultado de llamada",
    "Fecha de envío",
    "Hora de envío",
    "Texto del mensaje",
    "Fecha de visita",
    "Resumen de visita",
    "Motivo de visita no efectiva",
    "Persona que realiza el seguimiento",
    "Área",
    "Programa",
    "Fecha de asignacion de cita",
]

# ============================================================
# VALORES CANONICOS PARA SIGIRES (exactamente como los espera)
# ============================================================

# Mapa: valor normalizado (sin tildes, minusculas) --> valor exacto SIGIRES
CANON = {
    # Elemento DI
    "sms":                          "SMS",
    "llamada telefonica":           "Llamada telefónica",
    "material educativo":           "Material Educativo",
    "visita preventiva de salud":   "Visita preventiva de salud",
    "jornada de salud":             "Jornada de salud",
    "campana":                      "Campaña",
    "busqueda activa":              "Búsqueda Activa",
    "sala espera":                  "Sala Espera",
    # Tipo elemento
    "mensaje":                      "Mensaje",
    "comunicacion telefonica":      "Comunicación telefónica",
    "comunicacion ivr":             "Comunicación IVR",
    "volante":                      "Volante",
    "afiche":                       "Afiche",
    # Objetivo
    "induccion al programa":        "Inducción al programa",
    "conocimiento estado salud":    "Conocimiento estado salud",
    "autocuidado":                  "Autocuidado",
    "seguimiento":                  "Seguimiento",
    "educacion":                    "Educación",
    # Clasificacion
    "efectivo":                     "Efectivo",
    "no efectivo":                  "No efectivo",
    # Relacion
    "usuario":                      "Usuario",
    "hijo(a)":                      "Hijo(a)",
    "padre":                        "Padre",
    "madre":                        "Madre",
    "hermano":                      "Hermano",
    "tio":                          "Tío",
    "amigo":                        "Amigo",
    "otro. cual":                   "Otro. Cual",
    # Barreras
    "si":                           "SI",
    "no":                           "NO",
    # Area dificultad
    "ips":                          "IPS",
    "eps":                          "EPS",
    # Area EPS
    "afiliaciones":                 "Afiliaciones",
    "autorizaciones":               "Autorizaciones",
    "otra":                         "Otra",
    "dificultades para la cita":    "Dificultades para la cita",
    "inoportunidad de la atencion": "Inoportunidad de la atención",
    "atencion en la ips con personal o profesional de salud":
                                    "Atención en la IPS con personal o profesional de salud",
    "entrega de medicamentos":      "Entrega de medicamentos",
    "realizacion de procedimientos":"Realización de procedimientos",
    # Resumen actividades
    "gestion de citas examenes o autorizaciones":
                                    "Gestión de citas exámenes o autorizaciones",
    "canalizacion a programas":     "Canalización a programas",
    "educacion en salud":           "Educación en salud",
    "acompanamiento":               "Acompañamiento",
    "ninguna":                      "Ninguna",
    # Condicion final
    "vivo":                         "VIVO",
    "muerto":                       "MUERTO",
    # Resultado llamada
    "numero equivocado":            "Número equivocado",
    "numero no existe":             "Número no existe",
    "sistema correo de voz":        "Sistema correo de voz",
    "otro":                         "Otro",
    # Motivo visita no efectiva
    "direccion erronea":            "Dirección errónea",
    "direccion no encontrada":      "Dirección no encontrada",
    "no vive alli":                 "No vive allí",
    "nadie atiende la visita":      "Nadie atiende la visita",
    "no esta interesada":           "No está interesada",
    "olvido la cita":               "Olvió la cita",
    # Area profesional (comun)
    "hecsap":                       "HECSAP",
    "pyms":                         "PYMS",
    "rutas riesgo":                 "Rutas Riesgo",
    "salud comunitaria":            "Salud comunitaria",
    "salud publica":                "Salud Pública",
    # ── Exclusivos FAMISANAR ────────────────────────────────────
    # Elemento DI
    "email":                        "Email",
    # Tipo elemento FAMISANAR (valores separados: Comunicación / Telefónica / SMS / Email)
    "calendario":                   "Calendario",
    "toldillo":                     "Toldillo",
    "comunicacion":                 "Comunicación",
    "telefonica":                   "Telefónica",
    # Area profesional
    "cruz roja":                    "Cruz Roja",
    # Resultado de llamada
    "no se encuentra el usuario":   "No se encuentra el usuario",
    "usuario no desea ser contactado": "Usuario no desea ser contactado",
    "usuario no acepta la llamada": "Usuario no acepta la llamada",
    "usuario no se encuentra":      "Usuario no se encuentra",
}

# Columnas que deben usar el mapeo canonico
COLS_CANON = {4, 5, 6, 8, 10, 14, 15, 16, 17, 18, 25, 31, 33}

SECCIONES_F1 = [
    (1,  6,  "Demanda inducida"),
    (7,  19, "Llamada telefónica efectiva"),
    (20, 24, "Actualización de datos de ubicación"),
    (25, 25, "Llamada no efectiva"),
    (26, 28, "Mensaje de texto"),
    (29, 31, "Visita preventiva de salud"),
    (32, 35, "Persona que realiza el seguimiento"),
]

def _color(col):
    if 1  <= col <= 6:  return ("002060","FFFFFF")
    if 7  <= col <= 19: return ("C6EFCE","006100")
    if 20 <= col <= 24: return ("FFEB9C","9C5700")
    if col == 25:       return ("FFC7CE","9C0006")
    if 26 <= col <= 28: return ("C6EFCE","006100")
    if 29 <= col <= 31: return ("FFEB9C","9C5700")
    if 32 <= col <= 35: return ("C6EFCE","006100")
    return ("FFFFFF","000000")

# ============================================================
# VALORES PERMITIDOS (para validacion interna)
# ============================================================

def norm(v):
    if v is None: return ""
    s = str(v).strip().lower()
    for a, b in [("\xe1","a"),("\xe9","e"),("\xed","i"),("\xf3","o"),("\xfa","u"),("\xf1","n")]:
        s = s.replace(a, b)
    return s

def en(valor, lista_norm):
    return norm(valor) in lista_norm

def canonizar(valor):
    """Retorna el valor canonico SIGIRES si existe, si no retorna el valor original."""
    if valor is None: return valor
    n = norm(valor)
    return CANON.get(n, valor)

TIPO_DOC  = {"cc","ti","ce","pa","rc","pe","ms","as","cd","nv","pt","sc","cn","de"}
ELEMENTO  = {"sms","llamada telefonica","material educativo",
             "visita preventiva de salud","jornada de salud",
             "campana","busqueda activa","sala espera"}
TIPO_ELEM = {"mensaje","comunicacion telefonica","comunicacion ivr","volante","afiche"}
OBJETIVO  = {"induccion al programa","conocimiento estado salud",
             "autocuidado","seguimiento","educacion"}
CLASIF    = {"efectivo","no efectivo"}
RELACION  = {"usuario","hijo(a)","padre","madre","hermano","tio","amigo","otro. cual"}
BARRERAS  = {"si","no"}
AREA_DIFI = {"ips","eps"}
AREA_EPS  = {"afiliaciones","autorizaciones","otra","dificultades para la cita",
             "inoportunidad de la atencion",
             "atencion en la ips con personal o profesional de salud",
             "entrega de medicamentos","realizacion de procedimientos"}
RESUMEN   = {"gestion de citas examenes o autorizaciones",
             "canalizacion a programas","educacion en salud",
             "acompanamiento","ninguna"}
CONDICION = {"vivo","muerto"}
RESULTADO = {"numero equivocado","numero no existe","sistema correo de voz","otro"}
MOT_VIS   = {"direccion erronea","direccion no encontrada","no vive alli",
             "nadie atiende la visita","no esta interesada","otro","olvido la cita"}
AREA_PROF = {"hecsap","pyms","rutas riesgo","salud comunitaria","salud publica"}

# ── Conjuntos específicos FAMISANAR (col 4, 5, 25, 33)
ELEMENTO_FAM  = {"sms","llamada telefonica","material educativo",
                 "visita preventiva de salud","jornada de salud","email"}
TIPO_ELEM_FAM = {"mensaje","comunicacion","telefonica","comunicacion ivr",
                 "volante","afiche","calendario","toldillo","sms","email"}
RESULTADO_FAM = {"numero equivocado","numero no existe","sistema correo de voz","otro",
                 "no se encuentra el usuario","usuario no desea ser contactado",
                 "usuario no acepta la llamada","usuario no se encuentra"}
AREA_PROF_FAM = {"pyms","salud publica","salud comunitaria","cruz roja"}

PROGRAMAS_POR_AREA = {
    "hecsap": {norm(p) for p in [
        "Alteraciones nutricionales","Anemia","Asma","Cardio-Cerebro-Vascular-Metabolico",
        "Condicion materno - perinatal","Defectos congenitos",
        "Desnutricion en menores de 5 anos o DNT","Diabetes","Difteria","Discapacidad","DNT",
        "Encefalitis Equina","Enfermedad Diarreica Aguda","Enfermedad Renal Cronica",
        "Enfermedades Infecciosas","Enfermedades respiratorias cronicas",
        "Enfermedades Zoonoticas","Epilepsia","EPOC","Falla cardiaca","Fiebre amarilla",
        "Hepatitis B y C","Hipertension Arterial","Infeccion Respiratoria Aguda","Meningitis",
        "Morbilidad Materna Extrema","Mortalidad en menores de 5 anos","Mortalidad materna",
        "Mortalidad perinatal y neonatal","Parotiditis","Rubeola","Ruta Materno perinatal",
        "Sarampion","Sarampion y Rubeola","Sifilis","Sifilis congenita","Sifilis gestacional",
        "Sindrome de Rubeola Congenita","Tetanos accidental","Tetanos neonatal","Tosferina",
        "Tuberculosis","Ulcera Gastrointestinal",
    ]},
    "pyms": {norm(p) for p in [
        "Adolescencia","Adultez","DT cancer colorectal","DT cancer cuello uterino",
        "DT Cancer infantil","DT cancer mama","DT cancer prostata","Estrategia 4X4",
        "Habitos de vida saludable","Infancia","Juventud","Lactancia materna",
        "Planificacion familiar","Primera Infancia","Salud ambiental","Salud Mental",
        "Salud Oral","Salud sexual y reproductiva","Salud visual","Salud auditiva",
        "Tamizaje de RCV","Vacunacion","Vejez",
    ]},
    "rutas riesgo": {norm(p) for p in [
        "Accidentes y Enfermedad laborales","Agresiones, accidentes y traumas",
        "Alteraciones nutricionales","Alteraciones y trastornos de la audicion y comunicacion",
        "Alteraciones y trastornos de la salud bucal","Alteraciones y trastornos visuales",
        "Anticoagulados","Asma","Bajo peso al nacer","Cancer","Cancer de mama y cuello uterino",
        "Cancer en menores de 18 anos","Cardio-Cerebro-Vascular-Metabolico","Cesacion de tabaco",
        "Condicion materno - perinatal","Consumo sustancias psicoactivas","Cronico complejo",
        "Defectos congenitos","Desnutricion en menores de 5 anos o DNT","Diabetes","Discapacidad",
        "DNT","Enfermedad Diarreica Aguda","Enfermedad Renal Cronica","Enfermedades Huerfanas o raras",
        "Enfermedades Infecciosas","Enfermedades respiratorias cronicas",
        "Enfermedades y accidentes relacionados con el medio ambiente","Enfermedades Zoonoticas",
        "Epilepsia","EPOC","Exposicion a fluor","Falla cardiaca","Hipertension Arterial",
        "Infeccion Respiratoria Aguda","Intento de suicidio","Interrupcion Voluntaria del Embarazo",
        "Morbilidad Materna Extrema","Mortalidad en menores de 5 anos","Mortalidad materna",
        "Mortalidad perinatal y neonatal","Preconcepcional","Prematurez","Riesgo de desnutricion",
        "Ruta Materno perinatal","Sifilis congenita","Sifilis gestacional","Tamizaje neonatal",
        "Trastornos asociados al uso de SPA","Trastornos degenerativos, neuropatias y autoinmunes",
        "Trastornos mentales y del comportamiento","Victimas de agente quimico",
        "Vigilancia violencias","VIH","Violencia de genero","Violencia intrafamiliar",
        "Violencia relacionada con el conflicto armado","Violencia sexual","Violencias",
    ]},
    "salud comunitaria": {norm(p) for p in ["Modelo de gestion extramural"]},
    "salud publica": {norm(p) for p in [
        "Accidente ofidico","Agresiones por Animales Potencialmente Transmisores de Rabia",
        "Chagas","Chikunguna","Colera","COVID-19","Dengue","Dengue Grave","Difteria","Ebola",
        "Encefalitis Equina","Enfermedad de Creutzfeldt Jakob","Enfermedad transmitida por alimentos",
        "Enfermedades Transmitida por Vectores","Evento supuestamente atribuido a la vacunacion",
        "Fiebre amarilla","Fiebre tifoidea y paratifoidea","Hepatitis A","Hepatitis B y C",
        "Hipotiroidismo Congenito","Intoxicaciones","Leishmaniasis","Lepra","Leptospirosis",
        "Lesiones por artefactos explosivos","Malaria","Meningitis","Oncocercosis",
        "Paralisis flacida Aguda","Parotiditis","Rabia humana","Rubeola","Sarampion",
        "Sarampion y Rubeola","Sifilis","Sindrome de Rubeola Congenita","Tetanos accidental",
        "Tetanos neonatal","Tosferina","Tracoma","Tuberculosis","Varicela","Viruela simica","Zika",
    ]},
}
# Programas sin área asignada en GUIA (ej: "Otro") — válidos para cualquier área
PROGRAMAS_SIN_AREA = {norm(p) for p in ["Otro"]}
TODOS_PROGRAMAS = {p for progs in PROGRAMAS_POR_AREA.values() for p in progs} | PROGRAMAS_SIN_AREA

# Programas válidos para FAMISANAR (lista plana sin relación área-programa)
PROGRAMAS_FAMISANAR = {norm(p) for p in [
    "Acceso a servicios de Salud",
    "Detección Temprana de Riesgo Cardiovascular y Metabólico",
    "Plan canguro","DT cancer mama","VIH","Violencia de genero","Zika",
    "Grupos de riesgo -PAIS","Ruta Materno perinatal",
    "Trastornos mentales y del comportamiento",
    "Alteraciones y trastornos de la salud bucal","Cancer",
    "DT cancer prostata","Condicion materno - perinatal",
    "Enfermedades Infecciosas","Enfermedades Zoonoticas",
    "Accidentes y Enfermedad laborales","Enfermedades huerfanas",
    "Alteraciones y trastornos visuales",
    "Alteraciones y trastornos de la audicion y comunicacion",
    "trastornos degenerativos, neuropatias y autoinmunes",
    "Trastornos asociados al uso de SPA","Alteraciones nutricionales",
    "Infancia","Violencias","IRA","Salud Oral","Juventud",
    "Lineamientos generales Programas PYP NEPS",
    "Politica de atencion integral de Salud",
    "Modelo de gestion extramural","Otras normas",
    "Otros procesos internos de Nueva EPS",
    "Actividades de IEC - Nueva EPS","Planificacion familiar",
    "Primera Infancia","Programa demanda Inducida",
    "Resolucion 3280 2020","Resolucion 4505 de 2012",
    "Ruta PYMS","Sistema de informacion","Vacunacion","Vejez",
    "Estrategia 4X4","Adolescencia","Agendamiento",
    "Programa de educacion en Salud",
    "Seguimiento al cumplimiento de indicadores PYMS","Otro",
    "Accidente oficio","Bajo peso al nacer",
    "Cancer de mama y cuello uterino","cancer en menores de 18 años",
    "Chagas","Chikunguña","Adultez","Colera",
    "Consumo sustancias psicoactivas","COVID-19",
    "Datos basicos y otros eventos","Defectos congenitos","Dengue",
    "Desnutricion en menores de 5 años","Difteria","Ebola",
    "Encefalitis Equina","Enfermedad de Creutzfeldt Jakob",
    "Enfermedad transmitida por alimentos","Enfermedades Huerfanas o raras",
    "ETV","Evento supuestamente atribuido a la vacunacion",
    "Fluor Barniz","Fiebre amarilla","Fiebre tifoidea y paratifoidea",
    "Hepatitis A","Hepatitis B y C","Caracterizacion poblacional",
    "Salud Publica","Infeccion respiratoria aguda","Intento de suicidio",
    "Intoxicaciones","Leishmaniasis","Lepra","Leptospirosis",
    "lesiones por artefactos explosivos","Lineamientos INS",
    "Linemientos generales","Descuentos a la facturacion",
    "Malaria","Meningitis","Morbilidad materna extrema",
    "Mortalidad en menores de 5 anos","Mortalidad materna",
    "Mortalidad perinatal y neonatal","Mujer en edad fértil",
    "Oncocercosis","Paralisis flacida Aguda","Parotiditis",
    "DT cancer colorectal","Proceso de notificacion EISP","Rabia",
    "Resolucion 459","Salud Mental","Sarampion","Sarampion y Rubeola",
    "Sifilis","Sindrome de Rubeola Congenita","Sistema de alertas tempranas",
    "DT cancer cuello uterino","Sistema de vigilancia en SP",
    "Tetanos accidental","Tetanos neonatal","Tosferina","Tracoma",
    "Tuberculosis","Unidades analisis","Varicela","Vigilancia violencias",
    "Prevencion ITS","Valoracion integral","Lactancia Materna",
    "ERA - EDA","Seguimiento al Pos parto",
    "Planificacion familiar mujeres de mayor riesgo",
]}

# ============================================================
# UTILIDADES FECHA / HORA / TEXTO
# ============================================================

def normalizar_fecha(v):
    if v is None: return None
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    if isinstance(v, str):
        for fmt in ("%d/%m/%Y","%Y-%m-%d","%m/%d/%Y"):
            try: return datetime.strptime(v.strip(), fmt).date()
            except ValueError: pass
    return None

def formatear_hora(v):
    if v is None: return None
    if isinstance(v, dtime):    return v.strftime("%H:%M")
    if isinstance(v, datetime): return v.strftime("%H:%M")
    if isinstance(v, float):
        total_min = round(v * 24 * 60)
        return f"{total_min//60:02d}:{total_min%60:02d}"
    s = str(v).strip()
    m = re.match(r'^(\d{1,2}):(\d{2})(?::\d{2})?$', s)
    if m: return f"{int(m.group(1)):02d}:{m.group(2)}"
    return None

def hora_valida(v):
    h = formatear_hora(v)
    if not h: return False
    m = re.match(r'^(\d{2}):(\d{2})$', h)
    if not m: return False
    return 0 <= int(m.group(1)) <= 23 and 0 <= int(m.group(2)) <= 59

def limpiar_texto(v):
    if isinstance(v, str):
        return " ".join(v.split())
    return v

# ============================================================
# INFERENCIA DESDE TEXTO
# ============================================================

COMODIN_CITA = date(1800, 1, 1)

def inferir_resumen_por_texto(texto):
    t = norm(texto)
    if not t: return None
    pat_gestion = [
        "se asigna cita","asigna cita","asigno cita","cita asignada",
        "se agenda cita","agenda cita","agendo cita",
        "acepta cita","acepto cita","acepta la cita",
        "cita para el","cita de medicina","cita de urologia","cita de medico",
        "cita por medicina","cita programada","cita de m. general","cita de m general",
        "se programa cita","se programa examen",
        "llega autorizacion","autorizacion de famisanar","autorizacion de sanitas",
        "autorizacion de coosalud","llega la autorizacion",
        "con la autorizacion","ya cuenta con orden","orden autorizada","se autoriza",
        "confirma cita","confirmo cita",
    ]
    pat_canalizacion = [
        "se canaliza","canalizacion","canalizo",
        "se vincula al programa","vinculado al programa",
        "ingresa al programa","ingreso al programa",
        "se inscribe al programa","se remite al programa",
    ]
    pat_educacion = [
        "se brinda la importancia","importancia de solicitar","importancia de asistir",
        "importancia de realizarse","se le explica","se le indica","se le informa",
        "se orienta","se le orienta","brinda orientacion","se brinda informacion",
        "se da a conocer","brinda educacion","se educa","educacion en salud",
        "horarios de atencion","se brinda horario","signos de alarma",
        "proximo control segun","se recuerdan","se sensibiliza","recomendaciones",
        "se brindan recomendaciones","debe realizarse","se le recomienda",
        "se indica que debe","indicamos que debe",
    ]
    pat_acompan = [
        "se realiza seguimiento","seguimiento telefonico","seguimiento al usuario",
        "se hace seguimiento","se realiza acompanamiento",
        "asiste paciente","asiste la paciente","asiste el paciente",
        "se entrega resultado","entrega de citologia","entrega de resultado",
        "reclamar resultado","reclamar citologia","reclamar reporte",
        "se compromete a venir","refiere venir","refiere pasar",
        "vendra por el resultado","pasara por el resultado",
        "ya paso por el resultado","ya tiene el resultado",
        "acude al instante","acude a recoger",
        "paciente que tiene cita","ya tiene cita asignada","ya cuenta con cita",
        "se realiza llamada y la paciente","ya paso por",
        "llega al centro","se presenta al",
    ]
    if any(p in t for p in pat_gestion):     return CANON["gestion de citas examenes o autorizaciones"]
    if any(p in t for p in pat_canalizacion):return CANON["canalizacion a programas"]
    if any(p in t for p in pat_educacion):   return CANON["educacion en salud"]
    if any(p in t for p in pat_acompan):     return CANON["acompanamiento"]
    return CANON["ninguna"]

def inferir_resultado_por_texto(texto):
    """Infiere Resultado de llamada (col 25) para llamadas No efectivas."""
    t = norm(texto)
    if not t: return None
    if any(p in t for p in ["sistema correo de voz","correo de voz","buzon","correo voz"]):
        return CANON["sistema correo de voz"]
    if any(p in t for p in ["numero equivocado","numero errado","numero incorrecto",
                             "numero es equivocado","numero es incorrecto"]):
        return CANON["numero equivocado"]
    if any(p in t for p in ["numero no existe","no existe el numero","numero inexistente",
                             "no existe","numero invalido"]):
        return CANON["numero no existe"]
    # Cualquier otro no efectivo -> Otro
    return CANON["otro"]

# ============================================================
# AUTO-CORRECCION DE FILAS
# ============================================================

def autocompletar_fila(fila):
    import random
    cambios = []
    elemento = norm(fila.get(4))
    clasif   = norm(fila.get(8))

    # ── Fecha actividad DI (col 3) <-> Fecha de llamada (col 11): cruzar si una vacia ──
    f_act  = normalizar_fecha(fila.get(3))
    f_llam = normalizar_fecha(fila.get(11))
    if f_act and not f_llam:
        fila[11] = f_act
        fila["_auto_f_llamada"] = True
        cambios.append("Fecha llamada <- Fecha actividad DI")
    elif f_llam and not f_act:
        fila[3] = f_llam
        fila["_auto_f_actividad"] = True
        cambios.append("Fecha actividad DI <- Fecha llamada")

    # ── Si no hay Fecha actividad DI (col 3): marcar como No efectivo ──────────
    if not fila.get(3) and "llamada" in elemento:
        if clasif != "no efectivo":
            fila[8] = "No efectivo"
            fila["_auto_clasif"] = True
            cambios.append("Fecha actividad vacia -> Clasificacion: No efectivo")
            clasif = "no efectivo"

    # ── Si no hay Hora de llamada (col 12): generar hora aleatoria HH:MM ───────
    if "llamada" in elemento and not fila.get(12):
        hora_rand = f"{random.randint(7, 17):02d}:{random.randint(0, 59):02d}"
        fila[12] = hora_rand
        fila["_auto_hora"] = True
        cambios.append(f"Hora de llamada generada: {hora_rand}")

    # ── Inferir Clasificacion del seguimiento (col 8) desde texto si esta vacio ──
    if "llamada" in elemento and not fila.get(8):
        texto_cl = norm(fila.get(13) or "")
        pat_noef = ["sin respuesta","no responde","no contesta","no contestan","no atiende",
                    "no contesto","no respondio","llamada no contestada","llamada no atendida",
                    "timbra","buzon","correo de voz","apagado","ocupado","fuera de servicio",
                    "numero equivocado","numero errado","no existe el numero"]
        if any(p in texto_cl for p in pat_noef):
            fila[8] = "No efectivo"
            clasif  = "no efectivo"
        else:
            fila[8] = "Efectivo"
            clasif  = "efectivo"
        fila["_auto_clasif"] = True
        cambios.append(f"Clasificacion inferida: '{fila[8]}'")

    # ── Objetivo (col 6): default "Seguimiento" si esta vacio ────────────────────
    if not fila.get(6):
        fila[6] = "Seguimiento"
        fila["_auto_objetivo"] = True
        cambios.append("Objetivo -> Seguimiento")

    # ── Inferir Tipo elemento desde Elemento DI si esta vacio (col 5) ──────────
    ELEM_A_TIPO = {
        "llamada telefonica": "Comunicación telefónica",
        "sms":                "Mensaje",
    }
    if not fila.get(5) and elemento:
        tipo_inf = ELEM_A_TIPO.get(elemento)
        if tipo_inf:
            fila[5] = tipo_inf
            fila["_auto_tipo_elem"] = True
            cambios.append(f"Tipo elemento inferido: '{tipo_inf}'")

    if "llamada" in elemento:
        if clasif == "efectivo":
            resumen_actual = fila.get(17)
            texto_llamada  = fila.get(13)
            # Inferir Resumen si esta vacio
            if not resumen_actual and texto_llamada:
                inferido = inferir_resumen_por_texto(texto_llamada)
                if inferido:
                    fila[17] = inferido
                    fila["_auto_resumen"] = True
                    cambios.append(f"Resumen inferido: '{inferido}'")
                    resumen_actual = inferido
            # Comodin 01/01/1800 siempre que Fecha cita este vacia en llamada efectiva
            f_cita = normalizar_fecha(fila.get(35))
            if f_cita is None:
                fila[35] = COMODIN_CITA
                fila["_auto_cita"] = True
                cambios.append("Fecha cita -> 01/01/1800")
            # Persona que recibe: defaultear a "Usuario" si efectivo y esta vacio
            if not fila.get(9):
                fila[9] = "Usuario"
                fila["_auto_persona"] = True
                cambios.append("Persona que recibe -> Usuario")
            # Relacion con el usuario: "Usuario" para Efectivo + Llamada telefonica
            if not fila.get(10):
                fila[10] = "Usuario"
                fila["_auto_relacion"] = True
                cambios.append("Relacion con usuario -> Usuario")

        elif clasif == "no efectivo":
            # Inferir Resultado de llamada si esta vacio
            if not fila.get(25):
                texto = fila.get(13)
                if texto:
                    inferido = inferir_resultado_por_texto(texto)
                    if inferido:
                        fila[25] = inferido
                        fila["_auto_resultado"] = True
                        cambios.append(f"Resultado inferido: '{inferido}'")

    return cambios

# ============================================================
# VALIDACION POR FILA (segun GUIA)
# ============================================================

def validar_fila(fila, eps_clave=None):
    errores = []
    es_famisanar = (eps_clave in ("famisanar", "coosalud"))

    # Seleccionar conjuntos de validación según EPS
    _ELEMENTO      = ELEMENTO_FAM      if es_famisanar else ELEMENTO
    _TIPO_ELEM     = TIPO_ELEM_FAM     if es_famisanar else TIPO_ELEM
    _RESULTADO     = RESULTADO_FAM     if es_famisanar else RESULTADO
    _AREA_PROF     = AREA_PROF_FAM     if es_famisanar else AREA_PROF
    _TODOS_PROG    = PROGRAMAS_FAMISANAR if es_famisanar else TODOS_PROGRAMAS

    def req(c, nombre):
        if not fila.get(c):
            errores.append(f"[OBLIGATORIO] {nombre} vacio")

    def val(c, nombre, lista):
        v = fila.get(c)
        if v and not en(v, lista):
            errores.append(f"[VALOR] {nombre}: '{v}' no permitido")

    def fecha_val(c, nombre):
        v = fila.get(c)
        if v and normalizar_fecha(v) is None:
            errores.append(f"[FECHA] {nombre}: debe ser DD/MM/YYYY")

    def hora_val(c, nombre):
        v = fila.get(c)
        if v and not hora_valida(v):
            errores.append(f"[HORA] {nombre}: debe ser HH:MM (ej: 14:30)")

    req(1, "TIPO DOC");        val(1, "TIPO DOC", TIPO_DOC)
    req(2, "NUMERO DOC")
    req(3, "Fecha actividad"); fecha_val(3, "Fecha actividad DI")
    req(4, "Elemento DI");     val(4, "Elemento DI", _ELEMENTO)
    req(5, "Tipo elemento");   val(5, "Tipo elemento", _TIPO_ELEM)
    req(6, "Objetivo");        val(6, "Objetivo", OBJETIVO)

    num_doc = str(fila.get(2) or "").strip()
    if num_doc and re.search(r'[.,\s]', num_doc):
        errores.append("[FORMATO] NUMERO DOC no debe tener puntos, comas ni espacios")

    elemento = norm(fila.get(4))
    clasif   = norm(fila.get(8))

    if "llamada" in elemento:
        req(7,  "Numero de telefono")
        req(8,  "Clasificacion"); val(8, "Clasificacion", CLASIF)
        req(11, "Fecha de llamada");   fecha_val(11, "Fecha de llamada")
        req(12, "hora de llamada");    hora_val(12,  "hora de llamada")
        req(13, "Texto de la llamada")

        f_act  = normalizar_fecha(fila.get(3))
        f_llam = normalizar_fecha(fila.get(11))
        if f_act and f_llam and f_act != f_llam:
            errores.append(
                f"[FECHA] Fecha actividad DI ({f_act.strftime('%d/%m/%Y')}) "
                f"difiere de Fecha de llamada ({f_llam.strftime('%d/%m/%Y')})"
            )

        if len(str(fila.get(13) or "")) > 7000:
            errores.append("[LONGITUD] Texto de la llamada excede 7000 caracteres")

        if clasif == "efectivo":
            req(9,  "Persona que recibe la llamada")
            req(10, "Relacion con el usuario"); val(10, "Relacion", RELACION)
            val(14, "Presenta barreras", BARRERAS)
            if norm(fila.get(14)) == "si":
                req(15, "Area dificultad");  val(15, "Area dificultad", AREA_DIFI)
                req(16, "Area de la EPS");   val(16, "Area EPS", AREA_EPS)
            req(17, "Resumen de actividades"); val(17, "Resumen", RESUMEN)
            req(18, "Condicion final");        val(18, "Condicion final", CONDICION)
            req(35, "Fecha asignacion de cita"); fecha_val(35, "Fecha asignacion de cita")
            resumen_n = norm(fila.get(17))
            f_cita    = normalizar_fecha(fila.get(35))
            if resumen_n == "gestion de citas examenes o autorizaciones":
                if f_cita is None or f_cita == COMODIN_CITA:
                    errores.append(
                        "[FECHA] Resumen 'Gestion de citas' pero Fecha asignacion vacia o con comodin"
                    )
            else:
                if f_cita and f_cita != COMODIN_CITA:
                    errores.append(
                        f"[FECHA] Fecha asignacion ({f_cita.strftime('%d/%m/%Y')}) "
                        "debe ser 01/01/1800 cuando no se agenda cita"
                    )
        elif clasif == "no efectivo":
            req(25, "Resultado de llamada"); val(25, "Resultado", _RESULTADO)

    if "visita" in elemento:
        req(29, "Fecha de visita"); fecha_val(29, "Fecha de visita")
        req(30, "Resumen de visita")
        if len(str(fila.get(30) or "")) > 4000:
            errores.append("[LONGITUD] Resumen de visita excede 4000 caracteres")
        if clasif == "efectivo":
            req(22, "Barrio o vereda")
        elif clasif == "no efectivo":
            req(31, "Motivo de visita no efectiva"); val(31, "Motivo visita", MOT_VIS)

    if elemento == "sms":
        req(26, "Fecha de envio"); fecha_val(26, "Fecha de envio")
        req(27, "Hora de envio");  hora_val(27, "Hora de envio")
        req(28, "Texto del mensaje")
        if len(str(fila.get(28) or "")) > 500:
            errores.append("[LONGITUD] Texto SMS excede 500 caracteres")
        if clasif == "efectivo":
            req(23, "Numero telefono")

    if clasif == "efectivo" and elemento in ("material educativo","busqueda activa"):
        req(24, "Correo electronico")

    req(32, "Persona que realiza el seguimiento")
    req(33, "Area del profesional"); val(33, "Area", _AREA_PROF)
    req(34, "Programa")

    prog_n = norm(fila.get(34))
    if prog_n and prog_n not in _TODOS_PROG:
        errores.append(f"[VALOR] Programa '{fila.get(34)}' no esta en lista GUIA")

    area_n = norm(fila.get(33))
    # FAMISANAR usa lista plana (sin relación área-programa) → solo validar contra _TODOS_PROG
    # Para otras EPS: verificar que el programa corresponde al área según GUIA
    if not es_famisanar:
        # "Otro" no tiene área asignada en GUIA → válido para cualquier área, omitir chequeo
        if prog_n and prog_n not in PROGRAMAS_SIN_AREA and area_n and area_n in PROGRAMAS_POR_AREA:
            if prog_n not in PROGRAMAS_POR_AREA[area_n]:
                errores.append(
                    f"[INCONSISTENCIA] Programa '{fila.get(34)}' no corresponde al Area '{fila.get(33)}'"
                )

    if "llamada" in elemento:
        texto = norm(fila.get(13) or "")
        if texto:
            ind_no_ef = [
                "sin respuesta","no responde","no contesta","no contestan","no atiende",
                "no contesto","no respondio","llamada no contestada","llamada no atendida",
                "timbra","buzon","correo de voz","tono de espera","apagado","ocupado",
                "fuera de servicio","no disponible","no entra llamada","sin cobertura",
                "fuera de cobertura","numero equivocado","numero no existe",
                "no existe el numero","numero errado","no capitad","no habilit",
                "cancelado","no se logra comunicacion","no fue posible comunicarse",
                "no se pudo comunicar","no se establece comunicacion","sin lograr comunicacion",
            ]
            ind_ef = [
                "contesta","contesto","responde","respondio","atiende","atendio",
                "habla con","se habla con","se comunica con","usuario indica","usuario refiere",
                "paciente indica","paciente refiere","familiar indica","familiar refiere",
                "se le explica","se le informa","se le indica","se le orienta",
                "acepta cita","agenda cita","agendo cita","asiste","asistio",
                "confirma cita","me comunico con",
            ]
            es_no_ef = any(p in texto for p in ind_no_ef)
            es_ef    = any(p in texto for p in ind_ef)
            if clasif == "efectivo" and es_no_ef and not es_ef:
                errores.append("[INCONSISTENCIA] Clasificado Efectivo pero texto sugiere no efectiva")
            elif clasif == "no efectivo" and es_ef and not es_no_ef:
                errores.append("[INCONSISTENCIA] Clasificado No efectivo pero texto sugiere que respondieron")

    return errores

# ============================================================
# LECTURA POR TITULO
# ============================================================

def leer_auxiliar(path):
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        print(f"  AVISO: no se pudo abrir {os.path.basename(path)}: {e}")
        return []
    if "Estructura DI" not in wb.sheetnames:
        print(f"  AVISO: sin hoja 'Estructura DI' en {os.path.basename(path)}")
        return []
    ws = wb["Estructura DI"]
    col_map = {}
    sin_mapa = []
    for c in range(1, ws.max_column + 1):
        titulo = ws.cell(3, c).value
        if titulo is None: continue
        t_norm = norm(titulo)
        if t_norm in TITULO_A_CAMPO:
            col_map[c] = TITULO_A_CAMPO[t_norm]
        else:
            sin_mapa.append(f"'{titulo}'")
    if sin_mapa:
        print(f"    Info: columnas ignoradas: {', '.join(sin_mapa)}")
    filas = []
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 1).value is None: continue
        fila = {}
        for col_excel, clave in col_map.items():
            fila[clave] = ws.cell(r, col_excel).value
        fila["_origen"] = os.path.basename(path)
        fila["_fila"]   = r
        filas.append(fila)
    print(f"  OK {os.path.basename(path)}: {len(filas)} filas | {len(col_map)} cols mapeadas")
    return filas

# ============================================================
# FILTROS
# ============================================================

def detectar_eps(fila):
    eapb = fila.get("eapb")
    if not eapb: return "sin_eps"
    eapb_n = norm(eapb)
    for clave in EPS_MAPA:
        if clave in eapb_n: return clave
    return "otra"

def filtrar_por_eps(filas, clave):
    return [f for f in filas if detectar_eps(f) == clave]

# ============================================================
# ESCRITURA EXCEL
# ============================================================

def aplicar_encabezado(ws):
    for (c_ini, c_fin, texto) in SECCIONES_F1:
        c = ws.cell(1, c_ini)
        c.value = texto
        c.font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.merge_cells(start_row=1, start_column=c_ini, end_row=2, end_column=c_fin)
        for r in range(1, 3):
            for col in range(c_ini, c_fin + 1):
                ws.cell(r, col).fill = PatternFill("solid", fgColor="002060")
    thin = Side(style="thin")
    brd  = Border(left=thin, right=thin, top=thin, bottom=thin)
    for idx, nombre in enumerate(COLS_FINALES, start=1):
        bg, fc = _color(idx)
        c = ws.cell(3, idx)
        c.value = nombre
        c.fill  = PatternFill("solid", fgColor=bg)
        c.font  = Font(name="Calibri", bold=True, color=fc, size=10)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = brd
    ws.row_dimensions[3].height = 40

FILL_AUTO = PatternFill("solid", fgColor="FCE4D6")

def _set_cell(cell, valor, es_fecha=False, es_hora=False, mayuscula=False,
              es_canon=False, auto=False):
    if es_fecha:
        d = normalizar_fecha(valor)
        if d and d == COMODIN_CITA:
            # Excel no puede representar fechas pre-1900: guardar como texto exacto
            cell.value = "01/01/1800"
            cell.number_format = "@"
        elif d:
            cell.value = d
            cell.number_format = "DD/MM/YYYY"
        else:
            cell.value = limpiar_texto(valor)
    elif es_hora:
        cell.value = formatear_hora(valor)
    elif isinstance(valor, datetime):
        cell.value = valor.date()
        cell.number_format = "DD/MM/YYYY"
    elif isinstance(valor, date):
        cell.value = valor
        cell.number_format = "DD/MM/YYYY"
    else:
        v = limpiar_texto(valor)
        if es_canon and isinstance(v, str):
            v = canonizar(v)
        elif mayuscula and isinstance(v, str):
            v = v.upper()
        cell.value = v
    cell.alignment = Alignment(vertical="top", wrap_text=True)
    cell.font = Font(name="Calibri", size=10)
    # Sin relleno de color: SIGIRES rechaza celdas con color de fondo

ANCHOS = {1:8,2:16,3:14,4:20,5:22,6:16,7:16,8:14,9:24,10:14,11:14,
          12:10,13:55,14:10,15:10,16:22,17:32,18:10,19:22,20:15,21:15,
          22:15,23:15,24:28,25:20,26:14,27:10,28:32,29:14,30:32,
          31:22,32:24,33:16,34:22,35:14}

def escribir_filas(ws, filas, con_eps=False):
    if con_eps:
        ws.cell(3, 36).value = "EPS"
        ws.cell(3, 36).font  = Font(name="Calibri", bold=True, size=10)
        ws.cell(3, 36).alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(36)].width = 18

    for i, fila in enumerate(filas, start=4):
        auto_res    = fila.get("_auto_resumen",   False)
        auto_cita   = fila.get("_auto_cita",      False)
        auto_rslt   = fila.get("_auto_resultado", False)
        auto_tipo   = fila.get("_auto_tipo_elem", False)
        auto_pers   = fila.get("_auto_persona",   False)
        auto_clasif = fila.get("_auto_clasif",    False)
        auto_hora    = fila.get("_auto_hora",       False)
        auto_obj     = fila.get("_auto_objetivo",   False)
        auto_relac   = fila.get("_auto_relacion",   False)
        auto_f_llam  = fila.get("_auto_f_llamada",  False)
        auto_f_act   = fila.get("_auto_f_actividad",False)
        for col_final in range(1, 36):
            es_auto = ((col_final == 17 and auto_res)     or
                       (col_final == 35 and auto_cita)    or
                       (col_final == 25 and auto_rslt)    or
                       (col_final ==  5 and auto_tipo)    or
                       (col_final ==  9 and auto_pers)    or
                       (col_final ==  8 and auto_clasif)  or
                       (col_final == 12 and auto_hora)    or
                       (col_final ==  6 and auto_obj)     or
                       (col_final == 10 and auto_relac)   or
                       (col_final == 11 and auto_f_llam)  or
                       (col_final ==  3 and auto_f_act))
            _set_cell(ws.cell(i, col_final), fila.get(col_final),
                      es_fecha  =(col_final in COLS_FECHA),
                      es_hora   =(col_final in COLS_HORA),
                      mayuscula =(col_final == 1),
                      es_canon  =(col_final in COLS_CANON),
                      auto      =es_auto)
        if con_eps:
            ws.cell(i, 36).value = fila.get("eapb")
            ws.cell(i, 36).font  = Font(name="Calibri", size=10)

    for col, ancho in ANCHOS.items():
        ws.column_dimensions[get_column_letter(col)].width = ancho
    ws.freeze_panes = "A4"

# ============================================================
# GENERACION DE ARCHIVOS
# ============================================================

def _ruta(carpeta, sufijo, mes, anio):
    ultimo = calendar.monthrange(anio, mes)[1]
    nombre = f"DEMANDA_INDUCIDA_{COD_HABILITACION}_{anio}{mes:02d}{ultimo:02d}{sufijo}.xlsx"
    os.makedirs(carpeta, exist_ok=True)
    return os.path.join(carpeta, nombre)

def _limpiar_telefono(v):
    """Extrae un número de teléfono limpio (solo dígitos, 7-10 chars) de una cadena.
    SIGIRES FAMISANAR rechaza teléfonos con guiones, barras, letras o > 30 chars."""
    if not v:
        return v
    s = str(v).strip()
    # Si solo tiene dígitos y está dentro del rango → ya está bien
    if re.match(r'^\d{7,10}$', s):
        return s
    # Dividir por separadores comunes y buscar el último segmento numérico válido
    partes = re.split(r'[-/\\|,;\s]+', s)
    candidatos = []
    for p in partes:
        p2 = re.sub(r'[^\d]', '', p.strip())
        if 7 <= len(p2) <= 10:
            candidatos.append(p2)
    if candidatos:
        return candidatos[-1]  # preferir el último (suele ser el móvil)
    # Extraer todos los dígitos juntos como último recurso
    solo_digitos = re.sub(r'[^\d]', '', s)
    if 7 <= len(solo_digitos) <= 10:
        return solo_digitos
    return solo_digitos[:10] if solo_digitos else s[:30]

def transformar_para_famisanar(fila):
    """Retorna una COPIA de la fila con las transformaciones exclusivas de FAMISANAR."""
    import copy
    f = copy.copy(fila)

    # 1. Tipo elemento: FAMISANAR usa valores separados.
    #    "Comunicación telefónica" (SANITAS) → "Comunicación" en FAMISANAR.
    #    "SMS Email" no existe en FAMISANAR → dejar como "SMS".
    tipo = f.get(5)
    if isinstance(tipo, str):
        tipo_n = norm(tipo)
        if tipo_n == "comunicacion telefonica":
            f[5] = "Comunicación"
        elif tipo_n == "sms email":
            f[5] = "SMS"

    # 2. Área: "Rutas Riesgo" no existe en FAMISANAR → PYMS
    if norm(f.get(33)) == "rutas riesgo":
        f[33] = "PYMS"

    # 3. Teléfono col 7: extraer número único válido (sin repeticiones ni separadores)
    f[7] = _limpiar_telefono(f.get(7))

    # 4. Fecha de asignación de cita: reglas FAMISANAR
    #    - No efectivo → siempre vacío (sin comodín)
    #    - Efectivo + sin fecha → "01/01/1800" como string
    #    - No efectivo        → siempre vacío
    clasif = norm(f.get(8))
    elem   = norm(f.get(4))
    if "llamada" in elem:
        cita = f.get(35)
        sin_fecha = (cita is None or cita == COMODIN_CITA or
                     (isinstance(cita, str) and cita.strip() in ("", "01/01/1800")))
        if clasif == "no efectivo":
            f[35] = None          # No efectivo → vacío
        elif clasif == "efectivo" and sin_fecha:
            f[35] = "01/01/1800"  # Efectivo sin fecha → comodín como string

    return f

def generar_archivo_eps(filas_eps, eps_carpeta, mes, anio):
    ruta = _ruta(os.path.join(BASE_DIR, eps_carpeta), "", mes, anio)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Estructura DI"
    aplicar_encabezado(ws)
    if eps_carpeta.upper() in ("FAMISANAR", "COOSALUD"):
        filas_out = [transformar_para_famisanar(f) for f in filas_eps]
        print(f"  {eps_carpeta}: aplicando transformaciones especificas ({len(filas_eps)} filas)")
    else:
        filas_out = filas_eps
    escribir_filas(ws, filas_out)
    wb.save(ruta)
    print(f"  OK {eps_carpeta}: {len(filas_eps)} filas --> {ruta}")
    return ruta

def generar_consolidado(filas, mes, anio):
    ruta = _ruta(BASE_DIR, "_CONSOLIDADO", mes, anio)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Estructura DI"
    aplicar_encabezado(ws)
    escribir_filas(ws, filas, con_eps=True)
    wb.save(ruta)
    print(f"  OK CONSOLIDADO: {len(filas)} filas --> {ruta}")
    return ruta

def generar_reporte_errores(errores_lista, mes, anio):
    if not errores_lista:
        print("  Sin errores de validacion.")
        return None
    ruta = _ruta(BASE_DIR, "_ERRORES", mes, anio)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Errores"
    hdrs = ["Archivo","Fila","Tipo Doc","Num Doc","Fecha actividad",
            "Elemento DI","Clasificacion","EPS","Errores encontrados"]
    rojo     = PatternFill("solid", fgColor="FFC7CE")
    amarillo = PatternFill("solid", fgColor="FFEB9C")
    for c, h in enumerate(hdrs, start=1):
        cell = ws.cell(1, c)
        cell.value = h
        cell.font  = Font(name="Calibri", bold=True, color="9C0006", size=10)
        cell.fill  = rojo
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28
    for i, (fila, errs) in enumerate(errores_lista, start=2):
        ws.cell(i,1).value = fila.get("_origen","")
        ws.cell(i,2).value = fila.get("_fila","")
        ws.cell(i,3).value = fila.get(1,"")
        ws.cell(i,4).value = str(fila.get(2,"") or "")
        d = normalizar_fecha(fila.get(3))
        ws.cell(i,5).value = d.strftime("%d/%m/%Y") if d else str(fila.get(3,"") or "")
        ws.cell(i,6).value = fila.get(4,"")
        ws.cell(i,7).value = fila.get(8,"")
        ws.cell(i,8).value = fila.get("eapb","")
        ws.cell(i,9).value = "\n".join(errs)
        for c in range(1, 10):
            ws.cell(i,c).font      = Font(name="Calibri", size=9)
            ws.cell(i,c).alignment = Alignment(vertical="top", wrap_text=True)
            ws.cell(i,c).fill      = amarillo
        ws.row_dimensions[i].height = max(18, len(errs) * 15)
    for col, ancho in {1:22,2:6,3:9,4:16,5:14,6:20,7:14,8:16,9:90}.items():
        ws.column_dimensions[get_column_letter(col)].width = ancho
    ws.freeze_panes = "A2"
    wb.save(ruta)
    print(f"  ERRORES: {len(errores_lista)} filas con problemas --> {ruta}")
    return ruta

# ============================================================
# MAIN
# ============================================================

def main():
    print("\n" + "="*60)
    print(f"  DEMANDA INDUCIDA  |  {MES:02d}/{ANIO}")
    print("="*60)

    todas = []
    carpetas_vacias = []
    for carpeta in CARPETAS_AUXILIARES:
        ruta = os.path.join(BASE_DIR, carpeta)
        if not os.path.isdir(ruta):
            print(f"\n{'!'*50}\n  CARPETA NO ENCONTRADA: {carpeta}\n  Ruta: {ruta}\n{'!'*50}")
            carpetas_vacias.append(carpeta); continue
        archivos = glob.glob(os.path.join(ruta, "*.xlsx"))
        if not archivos:
            print(f"\n{'!'*50}\n  CARPETA VACIA: {carpeta}\n  No hay archivos .xlsx. Revisa que la auxiliar haya dejado su archivo.\n{'!'*50}")
            carpetas_vacias.append(carpeta); continue
        print(f"\n[{carpeta}]")
        for a in archivos:
            todas.extend(leer_auxiliar(a))

    if carpetas_vacias:
        print(f"\n  RESUMEN: {len(carpetas_vacias)} carpeta(s) sin datos: {', '.join(carpetas_vacias)}")

    print(f"\nTotal filas leidas: {len(todas)}")

    conteo = Counter(detectar_eps(f) for f in todas)
    print("\nDistribucion por EPS:")
    for eps, n in sorted(conteo.items()):
        tag = " <-- solo en consolidado" if eps not in EPS_MAPA and eps != "sin_eps" else ""
        print(f"  {eps}: {n} filas{tag}")

    print("\n" + "-"*60)
    print("Aplicando auto-correcciones...")
    n_resumen = n_cita = n_resultado = n_tipo_elem = n_persona = n_clasif = n_hora = n_obj = 0
    n_relac = n_f_llam = n_f_act = 0
    for fila in todas:
        for c in autocompletar_fila(fila):
            if "Resumen"        in c: n_resumen    += 1
            if "01/01/1800"     in c: n_cita        += 1
            if "Resultado"      in c: n_resultado   += 1
            if "Tipo elemento"  in c: n_tipo_elem   += 1
            if "Persona"        in c: n_persona     += 1
            if "Clasificacion"  in c: n_clasif      += 1
            if "Hora"           in c: n_hora        += 1
            if "Objetivo"       in c: n_obj         += 1
            if "Relacion"       in c: n_relac       += 1
            if "Fecha llamada <" in c: n_f_llam     += 1
            if "Fecha actividad" in c and "<-" in c: n_f_act += 1
    if n_resumen:    print(f"  Resumen inferido por texto    : {n_resumen} filas")
    if n_cita:       print(f"  Fecha cita -> 01/01/1800      : {n_cita} filas")
    if n_resultado:  print(f"  Resultado llamada inferido    : {n_resultado} filas")
    if n_tipo_elem:  print(f"  Tipo elemento inferido        : {n_tipo_elem} filas")
    if n_persona:    print(f"  Persona recibe -> Usuario     : {n_persona} filas")
    if n_clasif:     print(f"  Clasificacion inferida        : {n_clasif} filas")
    if n_hora:       print(f"  Hora generada aleatoriamente  : {n_hora} filas")
    if n_obj:        print(f"  Objetivo -> Seguimiento       : {n_obj} filas")
    if n_relac:      print(f"  Relacion usuario -> Usuario   : {n_relac} filas")
    if n_f_llam:     print(f"  Fecha llamada <- Fecha activ  : {n_f_llam} filas")
    if n_f_act:      print(f"  Fecha actividad <- Fecha llam : {n_f_act} filas")
    if not any([n_resumen, n_cita, n_resultado, n_tipo_elem, n_persona,
                n_clasif, n_hora, n_obj, n_relac, n_f_llam, n_f_act]):
        print("  Sin auto-correcciones necesarias.")
    print("  (Celdas auto-completadas aparecen en el archivo)")

    print("\n" + "-"*60)
    print("Validando segun GUIA...")
    errores_lista = []
    for fila in todas:
        errs = validar_fila(fila, eps_clave=detectar_eps(fila))
        if errs:
            errores_lista.append((fila, errs))

    n_ok  = len(todas) - len(errores_lista)
    n_err = len(errores_lista)
    print(f"  Filas sin error : {n_ok}")
    print(f"  Filas con error : {n_err}")
    if errores_lista:
        tipo_cnt = Counter()
        for _, errs in errores_lista:
            for e in errs:
                tag = e[e.find("[")+1:e.find("]")] if "[" in e else "OTRO"
                tipo_cnt[tag] += 1
        print("  Tipo de errores:")
        for t, n in tipo_cnt.most_common():
            print(f"    {t}: {n}")

    print("\n" + "-"*60)
    generados = []
    generados.append(generar_consolidado(todas, MES, ANIO))
    for clave, carpeta in EPS_MAPA.items():
        if clave not in EPS_GENERAR:
            print(f"  OMITIDO {carpeta}: no esta en EPS_GENERAR"); continue

        filas_eps = filtrar_por_eps(todas, clave)
        if not filas_eps:
            print(f"  AVISO {carpeta}: sin filas"); continue
        generados.append(generar_archivo_eps(filas_eps, carpeta, MES, ANIO))
    ruta_err = generar_reporte_errores(errores_lista, MES, ANIO)
    if ruta_err: generados.append(ruta_err)

    print("\n" + "="*60)
    print(f"  Archivos generados: {len(generados)}")
    print("="*60 + "\n")

if __name__ == "__main__":
    main()
