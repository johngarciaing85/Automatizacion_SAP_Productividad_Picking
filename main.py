# main.py
# ─────────────────────────────────────────────────────────
# Responsabilidad: coordinar el flujo completo.
# No procesa datos, no habla con SAP — solo orquesta.
# ─────────────────────────────────────────────────────────

import sys
import subprocess
import logging
from datetime import datetime, date, timedelta
from pathlib import Path

from config import (
    BASE_DIR, CARPETA_CRUDOS,
    CARPETA_LOGS, CARPETA_RED,
    nombre_crudo
)

# ─── LOGGING ─────────────────────────────────────────────
hoy = date.today().strftime("%Y%m%d")
CARPETA_LOGS.mkdir(exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.FileHandler(
            CARPETA_LOGS / f"picking_{hoy}.log",
            encoding="utf-8"
        ),
        logging.StreamHandler(sys.stdout),
    ]
)
log = logging.getLogger(__name__)

# ─── RUTAS ───────────────────────────────────────────────
ARCHIVO_CRUDO = CARPETA_CRUDOS / nombre_crudo()
EXCEL_MAESTRO = CARPETA_RED / "Productividad_Picking.xlsx"


# ─── PASO 1: EXTRAER DE SAP ──────────────────────────────
def extraer_de_sap() -> Path:
    """
    Llama al VBScript que entra a SAP y descarga el Excel.
    Si el VBS falla, lanza excepción y el proceso se detiene.
    """
    CARPETA_CRUDOS.mkdir(parents=True, exist_ok=True)

    log.info("PASO 1: Extrayendo datos de SAP (LT23)...")
    log.info(f"  VBS     : {BASE_DIR / 'sap_extractor.vbs'}")
    log.info(f"  Destino : {ARCHIVO_CRUDO}")

    resultado = subprocess.run(
        ["cscript", "//Nologo", str(BASE_DIR / "sap_extractor.vbs"), str(ARCHIVO_CRUDO)],
        capture_output=True,
        text=True,
        cwd=str(BASE_DIR)
    )

    # Mostrar en log todo lo que imprimió el VBS
    for linea in resultado.stdout.splitlines():
        log.info(f"  {linea}")
    if resultado.stderr:
        for linea in resultado.stderr.splitlines():
            log.warning(f"  [STDERR] {linea}")

    if resultado.returncode != 0:
        raise RuntimeError(
            f"sap_extractor.vbs terminó con error "
            f"(exit code {resultado.returncode})"
        )

    if not ARCHIVO_CRUDO.exists():
        raise FileNotFoundError(
            f"VBS reportó éxito pero el archivo no existe: {ARCHIVO_CRUDO}"
        )

    log.info("  Descarga completada ✓")
    return ARCHIVO_CRUDO


# ─── PASO 2 y 3: PROCESAR Y PEGAR ────────────────────────
def procesar(ruta_crudo: Path):
    """
    Procesa el Excel crudo y pega los datos en el Excel maestro.
    El Excel maestro acumula los datos de todos los días.
    """
    from procesador import procesar_archivo_excel, guardar_resultados

    log.info("PASO 2: Procesando datos...")
    hoja1, hoja2 = procesar_archivo_excel(str(ruta_crudo))

    log.info(f"  Registros    : {len(hoja1):,}")
    log.info(f"  Usuarios     : {hoja1['Usuario'].nunique()}")
    log.info(f"  Productividad: {len(hoja2):,} registros")

    log.info("PASO 3: Pegando datos en Excel maestro...")

    if not EXCEL_MAESTRO.exists():
        log.error(f"  Excel maestro no encontrado: {EXCEL_MAESTRO}")
        raise FileNotFoundError(f"No existe: {EXCEL_MAESTRO}")

    guardar_resultados(hoja1, hoja2, str(EXCEL_MAESTRO))
    log.info(f"  Datos agregados en: {EXCEL_MAESTRO.name} ✓")

    return hoja1


# ─── MAIN ─────────────────────────────────────────────────
def main():
    ayer = (date.today() - timedelta(days=1)).strftime('%d/%m/%Y')

    log.info("=" * 55)
    log.info("AUTOMATIZACIÓN PICKING — INICIO")
    log.info(f"Ejecutando : {date.today().strftime('%d/%m/%Y %H:%M:%S')}")
    log.info(f"Procesando : {ayer}")
    log.info("=" * 55)

    # Paso 1: SAP → Excel crudo
    try:
        ruta_crudo = extraer_de_sap()
    except Exception as e:
        log.error(f"FALLO en extracción SAP: {e}")
        log.error("Proceso abortado.")
        sys.exit(1)

    # Paso 2 y 3: Procesar y pegar en Excel maestro
    try:
        procesar(ruta_crudo)
    except Exception as e:
        log.error(f"FALLO en procesamiento: {e}")
        log.error("Proceso abortado.")
        sys.exit(1)

    log.info("=" * 55)
    log.info("PROCESO COMPLETADO ✓")
    log.info(f"  Excel maestro : {EXCEL_MAESTRO}")
    log.info("=" * 55)


if __name__ == "__main__":
    main()