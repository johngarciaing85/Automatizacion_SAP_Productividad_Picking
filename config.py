# config.py
# ─────────────────────────────────────────────────────────
# Archivo de configuración central del proyecto.
# Todos los parámetros que pueden cambiar viven aquí.
# ─────────────────────────────────────────────────────────

from pathlib import Path
from datetime import date
from datetime import date, timedelta

# ─── RUTAS ───────────────────────────────────────────────
# Path(__file__).parent = la carpeta donde está este archivo
# Es mejor que escribir rutas absolutas porque funciona
# en cualquier máquina sin importar dónde esté el proyecto.

BASE_DIR        = Path(__file__).parent
CARPETA_CRUDOS  = BASE_DIR / "descargas_sap"
CARPETA_REPORTES = BASE_DIR / "reportes"
CARPETA_LOGS    = BASE_DIR / "logs"

# Carpeta de red donde los líderes encuentran el reporte
CARPETA_RED = Path(r"Z:\Análisis ingreso de lineas por semana\KPIS Operatividad")

#   SAP 
SAP_ALMACEN  = "CED"
SAP_TIPO_OT1 = "3000"
SAP_TIPO_OT2 = "3001"

# FECHAS 
# Estas funciones calculan la fecha del día en que se ejecuta.
# No hay fechas hardcodeadas — siempre usa "hoy".

def fecha_hoy_sap():
   # """Fecha de AYER en formato SAP: YYYYMMDD"""
    #ayer = date.today() - timedelta(days=1)
    return "20260418" #ayer.strftime("%Y%m%d")  Fechaconfig

def nombre_crudo():
    """Nombre del archivo Excel que descarga SAP"""
    return f"sap_crudo_{fecha_hoy_sap()}.xlsx"

def nombre_reporte():
    """Nombre del reporte final procesado"""
    return f"reporte_picking_{fecha_hoy_sap()}.xlsx"

# ─── USUARIOS VÁLIDOS ────────────────────────────────────
# Solo se procesan datos de estos usuarios.
# Si entra un operario nuevo, se agrega aquí y listo.

USUARIOS_VALIDOS = {
   'DAJARAMILLOR', 'GCARDONA', 'GHERNANDEZC', 'HGRISALES',
    'JVALENCIAV', 'JZAPATAM', 'NZAPATA', 'SGUTIERREZ',
    'SLOPEZ', 'IQUINTERO', 'LCARDENAS', 'APEREZB',
    'LCARE', 'LCARDENASC'
}
