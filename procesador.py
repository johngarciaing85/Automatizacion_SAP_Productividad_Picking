# procesador.py
import pandas as pd
from datetime import timedelta, time
from config import USUARIOS_VALIDOS

META_UNIDADES = 640
META_LINEAS   = 68
TIEMPO_MINIMO = 0.0167  # 1 minuto mínimo para calcular UXH/LXH
TIEMPO_MAXIMO = 12.0    # máximo 12 horas por orden — más de esto es registro inválido


def hora_a_timedelta(hora_val):
    try:
        if isinstance(hora_val, timedelta):
            return hora_val
        if isinstance(hora_val, time):
            return timedelta(hours=hora_val.hour, minutes=hora_val.minute, seconds=hora_val.second)

        hora_str = str(hora_val).lower().strip()
        hora_str = hora_str.replace('a. m.', 'am').replace('p. m.', 'pm')
        hora_str = hora_str.replace('.', '').strip()

        if 'am' in hora_str or 'pm' in hora_str:
            hora_limpia = hora_str.replace('am', '').replace('pm', '').strip()
            es_pm = 'pm' in hora_str
            partes = hora_limpia.split(':')
            h = int(partes[0])
            m = int(partes[1]) if len(partes) > 1 else 0
            s = int(float(partes[2])) if len(partes) > 2 else 0
            if es_pm and h != 12:
                h += 12
            elif not es_pm and h == 12:
                h = 0
        else:
            partes = hora_str.split(':')
            h = int(partes[0])
            m = int(partes[1]) if len(partes) > 1 else 0
            s = int(float(partes[2])) if len(partes) > 2 else 0

        return timedelta(hours=h, minutes=m, seconds=s)
    except:
        return None


def calcular_tiempo_total(hi, hf):
    """
    Calcula HF - HI en horas decimales.
    Maneja turnos de trasnoche: si HF < HI suma 24h.
    Si supera TIEMPO_MAXIMO → registro inválido → retorna 0.
    """
    try:
        td_hi = hora_a_timedelta(hi)
        td_hf = hora_a_timedelta(hf)
        if td_hi is None or td_hf is None:
            return 0.0

        diff = td_hf - td_hi

        # Turno de trasnoche: HF < HI → sumar 24h
        if diff.total_seconds() < 0:
            diff += timedelta(hours=24)

        horas = round(diff.total_seconds() / 3600, 6)

        # Más de TIEMPO_MAXIMO horas = registro inválido en SAP
        if horas > TIEMPO_MAXIMO:
            return 0.0

        return horas
    except:
        return 0.0


def hora_a_str(hora_val):
    try:
        if isinstance(hora_val, timedelta):
            total = int(hora_val.total_seconds())
            h = total // 3600
            m = (total % 3600) // 60
            s = total % 60
            return f"{h:02d}:{m:02d}:{s:02d}"
        if isinstance(hora_val, time):
            return hora_val.strftime("%H:%M:%S")
        return str(hora_val)
    except:
        return str(hora_val)


def procesar_archivo_excel(ruta_archivo):
    print(f"\n{'='*50}")
    print("PROCESANDO DATOS...")
    print(f"{'='*50}")

    # 1. LEER
    df = pd.read_excel(ruta_archivo, dtype={15: str})
    print(f"   {len(df):,} registros crudos leídos")

    # 2. SELECCIONAR COLUMNAS POR POSICIÓN
    # Col A(0)  = Número de orden de transporte
    # Col B(1)  = Material
    # Col N(13) = Ctd teórica 'desde' → cantidad
    # Col P(15) = Ubicación de destino
    # Col G(6)  = Fecha creación
    # Col S(18) = Hora inicio picking → first (SAP registra en orden cronológico)
    # Col U(20) = Usuario.2
    # Col I(8)  = Hora fin confirmación → first (igual en todas las filas)
    df = df.iloc[:, [0, 1, 13, 15, 6, 18, 20, 8]].copy()
    df.columns = [
        'orden', 'material', 'cantidad', 'ubicacion_destino',
        'fecha', 'hora_inicio', 'usuario', 'hora_fin'
    ]

    # 3. LIMPIEZA
    df['usuario'] = df['usuario'].fillna('SIN ASIGNAR')
    df.loc[df['usuario'].astype(str).str.strip() == '', 'usuario'] = 'SIN ASIGNAR'
    df['cantidad'] = pd.to_numeric(df['cantidad'], errors='coerce').fillna(0).astype(int)
    df['fecha'] = pd.to_datetime(df['fecha'], dayfirst=True, errors='coerce')
    df['fecha_str'] = df['fecha'].dt.strftime('%d/%m/%Y').fillna('01/01/2026')
    df['orden'] = df['orden'].astype(str).str.replace('.0', '', regex=False).str.strip()
    df['ubicacion_destino'] = df['ubicacion_destino'].astype(str).str.strip()

    # 4. FILTRAR UBICACIONES VÁLIDAS
    antes_filtro = len(df)
    df = df[
        df['ubicacion_destino'].str.startswith(('098', '20000'))
    ].reset_index(drop=True)
    df['ubicacion_destino'] = df['ubicacion_destino'].str.zfill(10)
    print(f"   Filtro ubicación: {antes_filtro:,} → {len(df):,} ({antes_filtro - len(df):,} eliminados)")

    # 5. FILTRAR USUARIOS
    antes = len(df)
    df = df[df['usuario'].isin(USUARIOS_VALIDOS)].reset_index(drop=True)
    print(f"   Filtro usuarios: {antes:,} → {len(df):,} ({antes - len(df):,} excluidos)")

    # 6. CLASIFICAR TIPO DE OT
    df['tipo_ot'] = df['ubicacion_destino'].apply(
        lambda u: 'Picking Consolidado' if str(u).startswith('20000')
        else 'Picking Uno a Uno' if str(u).startswith('098')
        else 'Otro'
    )

    # 7. AGRUPAR por orden + usuario
    # hora_inicio = first (SAP registra filas en orden cronológico)
    # hora_fin    = first (col I igual en todas las filas de la orden)
    agg = df.groupby(['orden', 'usuario'], sort=False).agg(
        fecha_str         = ('fecha_str',        'first'),
        hora_inicio       = ('hora_inicio',       'first'),
        hora_fin          = ('hora_fin',          'first'),
        total_unidades    = ('cantidad',          'sum'),
        total_lineas      = ('material',          'count'),
        tipo_ot           = ('tipo_ot',           'first'),
        ubicacion_destino = ('ubicacion_destino', 'first'),
        fecha_dt          = ('fecha',             'first'),
    ).reset_index()

    agg = agg.sort_values(['fecha_dt', 'orden']).reset_index(drop=True)

    # 8. TIEMPO POR ORDEN
    # Mismo cálculo para Consolidado y Uno a Uno:
    # suma de tiempos individuales por orden
    # Maneja trasnoche y tiempo máximo automáticamente
    agg['tiempo_total'] = agg.apply(
        lambda r: calcular_tiempo_total(r['hora_inicio'], r['hora_fin']), axis=1
    )

    # Convertir horas a string HH:MM:SS para Excel
    agg['hora_inicio_str'] = agg['hora_inicio'].apply(hora_a_str)
    agg['hora_fin_str']    = agg['hora_fin'].apply(hora_a_str)

    # 9. COLUMNAS DERIVADAS
    agg['tpicking'] = agg['ubicacion_destino'].apply(
        lambda u: 'Picking Uno a Uno' if str(u).startswith('098')
        else 'Picking Consolidado'
    )

    MESES_ES = {
        1:'Enero', 2:'Febrero', 3:'Marzo', 4:'Abril',
        5:'Mayo', 6:'Junio', 7:'Julio', 8:'Agosto',
        9:'Septiembre', 10:'Octubre', 11:'Noviembre', 12:'Diciembre'
    }
    agg['mes_nombre'] = agg['fecha_dt'].dt.month.map(MESES_ES)
    agg['anio']       = agg['fecha_dt'].dt.year

    # ── HOJA 1: Datos con Tiempos ─────────────────────────
    hoja1 = pd.DataFrame({
        'Fecha confirmacion':            agg['fecha_str'],
        'Numero de orden de transporte': agg['orden'],
        'Usuario':                       agg['usuario'],
        'Hora de confirmacion HI':       agg['hora_inicio_str'],
        'Hora de confirmacion HF':       agg['hora_fin_str'],
        'Tiempo Total':                  agg['tiempo_total'],
        'TPicking':                      agg['tpicking'],
        'Ubicacion de destino':          agg['ubicacion_destino'],
        'Mes':                           agg['mes_nombre'],
        'Año':                           agg['anio'],
        'Total Unidades':                agg['total_unidades'],
        'Total Lineas':                  agg['total_lineas'],
        'Meta Unidades':                 META_UNIDADES,
        'Meta Lineas':                   META_LINEAS,
    })
    print(f"   Hoja1: {len(hoja1):,} órdenes | {hoja1['Usuario'].nunique()} usuarios")

    # ── HOJA 2: Productividad ────────────────────────────
    # Tiempo = suma de tiempos individuales por orden
    # Aplica igual para Consolidado y Uno a Uno
    prod = hoja1.groupby(
        ['Fecha confirmacion', 'Usuario'],
        sort=False, as_index=False
    ).agg(
        suma_lineas   = ('Total Lineas',   'sum'),
        suma_unidades = ('Total Unidades', 'sum'),
        suma_tiempo   = ('Tiempo Total',   'sum'),
    )

    # VALIDACIÓN: tiempo mínimo para calcular UXH/LXH
    prod['UXH'] = prod.apply(
        lambda r: round(r['suma_unidades'] / r['suma_tiempo'], 2)
        if r['suma_tiempo'] >= TIEMPO_MINIMO else 0, axis=1
    )
    prod['LXH'] = prod.apply(
        lambda r: round(r['suma_lineas'] / r['suma_tiempo'], 2)
        if r['suma_tiempo'] >= TIEMPO_MINIMO else 0, axis=1
    )

    hoja2 = pd.DataFrame({
        'Fecha confirmacion':     prod['Fecha confirmacion'],
        'Usuario':                prod['Usuario'],
        'Suma de Total Lineas':   prod['suma_lineas'],
        'Suma de Total Unidades': prod['suma_unidades'],
        'Suma de Tiempot/Des':    prod['suma_tiempo'],
        'UXH':                    prod['UXH'],
        'LXH':                    prod['LXH'],
        'Desempeño':              prod['UXH'].apply(
            lambda uxh: 'Cumpliendo' if uxh >= META_UNIDADES else 'Incumpliendo'
        ),
    }).sort_values(['Fecha confirmacion', 'Usuario']).reset_index(drop=True)
    print(f"   Hoja2 (Productividad): {len(hoja2):,} registros")

    return hoja1, hoja2


def guardar_resultados(hoja1, hoja2, ruta_excel_existente):
    """Agrega filas nuevas al final del Excel existente."""
    from openpyxl import load_workbook

    wb = load_workbook(ruta_excel_existente)

    def agregar_filas(ws, df):
        for _, fila in df.iterrows():
            ws.append(fila.tolist())

    agregar_filas(wb['Datos con Tiempos'], hoja1)
    agregar_filas(wb['Productividad'],     hoja2)

    wb.save(ruta_excel_existente)
    print(f"   Datos agregados en: {ruta_excel_existente}")