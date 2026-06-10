# Suite DI y FA — Demanda Inducida y Fuentes Adicionales para SIGIRES

> **EN:** Automation suite that turns heterogeneous clinical tracking files (13+ sources, multiple formats) into validated, regulation-compliant submission files for Bogotá's SIGIRES health platform. Includes auto-correction, error reporting, and binary-level repair of corrupted Excel files.

Suite de automatización que genera los archivos oficiales de **Demanda Inducida** y **Fuentes Adicionales** que una IPS debe cargar mensualmente a SIGIRES (Secretaría Distrital de Salud de Bogotá), separados por EPS y conformes al lineamiento oficial.

## ¿Qué problema resuelve?

Cada mes, los seguimientos clínicos llegan en archivos Excel de más de 13 fuentes distintas: auxiliares de enfermería, salud mental, nutrición, laboratorios, odontología, tamizajes, ruta de cáncer, etc. Cada fuente usa su propia estructura, sus propios nombres de columnas y sus propios vicios de formato. Consolidar todo a mano en el formato exacto que exige SIGIRES (tildes canónicas incluidas) tomaba días y producía rechazos. Esta suite lo hace en minutos y además genera el reporte de errores para retroalimentar a cada fuente.

## Componentes

### `demanda_inducida/generar_demanda_inducida.py`
- Lee los auxiliares de seguimiento **por título de columna** (tolerante a columnas movidas).
- **Autocorrección:** horas a `HH:MM`, fechas, tipo de documento en mayúscula, espacios sobrantes.
- **Inferencia:** deduce "Resumen" y "Resultado de llamada" desde texto libre.
- Escribe los **valores canónicos con tildes exactas** que exige SIGIRES.
- Genera un archivo por EPS + consolidado + **reporte de errores** según la guía oficial.

### `demanda_inducida/tabular_nuevas_fuentes.py`
- Unifica fuentes en dos formatos de entrada distintos (clásico y "tres seguimientos").
- **Reutiliza la lógica del generador principal como módulo** (`import generar_demanda_inducida`).

### `fuentes_adicionales/construir_fuentes_adicionales.py` (la pieza central)
- Integra **13 fuentes clínicas heterogéneas**: tamizaje visual, índice COP odontológico, producción dinámica, psicología/psiquiatría, historia clínica consolidada, laboratorios, primera infancia, lactancia materna, eventos obstétricos, ruta de cáncer (mamografía/colposcopia), planificación familiar y búsquedas activas.
- **Reparación binaria de Excel corruptos:** detecta y trunca bytes nulos que Excel agrega después del marcador EOCD del ZIP, archivos que pandas no puede abrir de otro modo.
- **Normalización de tipos de documento:** más de 30 variantes textuales mapeadas a los códigos oficiales (RC, TI, CC, CE, PA, MS, AS, NV, PE, SC, PT).
- **Limpieza de valores clínicos:** convierte resultados como `<50` o `>70` a su límite numérico reportable.
- Cruza contra la base de cápita, separa por EPS y genera además el archivo de población fuera de cápita.

## Flujo

```
Auxiliares (5+ digitadoras)      13 fuentes clínicas (HC, labs, tamizajes...)
        │                                      │
        ▼                                      ▼
generar_demanda_inducida.py      construir_fuentes_adicionales.py
tabular_nuevas_fuentes.py                      │
        │                                      ▼
        ▼                          cruce con base de cápita
archivo por EPS + consolidado                  │
+ reporte de errores                           ▼
        │                          archivo por EPS + fuera de cápita
        └──────────────┬───────────────────────┘
                       ▼
              carga mensual a SIGIRES
```

## Datos

Este repositorio contiene **solo código**. Los archivos de pacientes están protegidos por la Ley 1581 de 2012 y nunca se versionan (`.gitignore`). Los nombres de personal en la configuración fueron reemplazados por placeholders (`AUXILIAR_1`, etc.).

## Stack

Python 3.10+ · pandas · numpy · openpyxl

```bash
pip install -r requirements.txt
```

Cada script se configura editando su sección `CONFIGURACION` (mes, año, fuentes activas) y se ejecuta con `python <script>.py`.
