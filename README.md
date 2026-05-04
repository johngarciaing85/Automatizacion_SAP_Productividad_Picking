#  Automatización de Productividad de Picking — SAP LT23

> Sistema de automatización end-to-end desarrollado en Python y VBScript que extrae diariamente datos operativos desde SAP, calcula KPIs de productividad por operario y consolida los resultados en un Excel maestro conectado a un dashboard de Power BI.

---

##  Descripción

Automatización desarrollada para el área de operaciones logísticas que elimina el procesamiento manual diario de datos de picking. El sistema entra a SAP de forma autónoma, descarga el reporte de órdenes de transporte del día anterior, calcula métricas de productividad considerando turnos de trasnoche y tipos de picking, y almacena los resultados acumulados para análisis en Power BI.

**Desarrollado en contexto empresarial real.**

---

##  ¿Qué hace?

```
Ejecución diaria automática (Task Scheduler)
         ↓
1. VBScript entra a SAP GUI
   → Login automático con credenciales de entorno
   → Ejecuta transacción LT23 con fecha de ayer
   → Aplica filtros y exporta Excel crudo
         ↓
2. Python procesa el Excel crudo
   → Filtra operarios válidos
   → Clasifica Picking Consolidado / Uno a Uno
   → Calcula tiempos reales (maneja turnos de trasnoche)
   → Calcula UXH, LXH y Desempeño por operario
         ↓
3. Resultado
   → Agrega filas al Excel maestro acumulado
   → Power BI se actualiza automáticamente
```

---

##  KPIs calculados

| Métrica | Descripción | Meta |
|---|---|---|
| **UXH** | Unidades por hora trabajada | ≥ 640 |
| **LXH** | Líneas por hora trabajada | ≥ 68 |
| **Desempeño** | Cumpliendo / Incumpliendo | UXH ≥ 640 |

---

##  Lógica de negocio destacada

**Tipos de picking:**
- `Picking Consolidado` → ubicaciones `20000XXXXX` → tiempo = HF - HI por orden
- `Picking Uno a Uno` → ubicaciones `098XXXXXXX` → tiempo = HF - HI por orden

**Manejo de turnos de trasnoche:**
```
HI = 23:53:40 (PM)
HF = 00:22:14 (AM siguiente día)
→ diff negativo → +24h → tiempo real = 28.57 min ✅
```

**Validaciones:**
- Tiempo mínimo: 1 minuto — evita divisiones por valores irreales
- Tiempo máximo: 12 horas — descarta registros inválidos de SAP
- `hora_inicio = first` — SAP registra filas en orden cronológico garantizando el primer picking real

---

## 🛠️ Stack tecnológico

| Capa | Tecnología |
|---|---|
| **Lenguaje principal** | Python 3.11 |
| **Automatización SAP** | VBScript (SAP GUI Scripting) |
| **Procesamiento de datos** | pandas 2.1, NumPy |
| **Generación de Excel** | openpyxl 3.1 |
| **Visualización** | Power BI Desktop |
| **Programación de tareas** | Windows Task Scheduler |

---

##  Arquitectura

```
AutomatizacionSAP_Productividad/
│
├── sap_extractor.vbs   → Controla SAP GUI (login + LT23 + exportar)
├── procesador.py       → Transforma Excel crudo en reportes procesados
├── main.py             → Orquestador principal
├── config.py           → Configuración central (rutas, usuarios, metas)
├── requirements.txt    → Dependencias Python
│
├── descargas_sap/      → Excel crudo temporal descargado de SAP
├── reportes/           → Reportes procesados locales
└── logs/               → Log diario picking_YYYYMMDD.log
```

---

##  Instalación y configuración

### 1. Instalar dependencias

```bash
pip install -r requirements.txt
```

### 2. Configurar credenciales SAP (variables de entorno)

Las credenciales nunca se escriben en el código:

```cmd
setx SAP_USUARIO "tu_usuario"
setx SAP_PASSWORD "tu_password"
```

Cerrar y reabrir CMD para que tomen efecto.

### 3. Ajustar config.py

```python
# Ruta de red donde se guarda el Excel maestro
CARPETA_RED = Path(r"\\servidor\carpeta\reportes")

# Lista de operarios a procesar
USUARIOS_VALIDOS = {'USUARIO1', 'USUARIO2', ...}
```

### 4. Ejecutar manualmente

```cmd
python main.py
```

### 5. Automatizar con Task Scheduler

```
Trigger:  Diario — hora deseada (ej: 6:00 AM)
Acción:   python.exe main.py
Carpeta:  ruta\del\proyecto
```

---

##  Estructura del Excel maestro

### Hoja: `Datos con Tiempos`

| Columna | Descripción |
|---|---|
| Fecha confirmacion | Fecha del picking |
| Numero de orden de transporte | OT de SAP |
| Usuario | Operario |
| Hora de confirmacion HI | Hora inicio (primer picking) |
| Hora de confirmacion HF | Hora fin (confirmación final) |
| Tiempo Total | Horas decimales (ej: 1.5 = 1h 30min) |
| TPicking | Consolidado / Uno a Uno |
| Total Unidades | Unidades procesadas |
| Total Lineas | Referencias procesadas |
| Meta Unidades | 640 (estático) |
| Meta Lineas | 68 (estático) |

### Hoja: `Productividad`

| Columna | Descripción |
|---|---|
| Fecha confirmacion | Fecha |
| Usuario | Operario |
| Suma de Total Lineas | Total líneas del día |
| Suma de Total Unidades | Total unidades del día |
| Suma de Tiempot/Des | Total horas trabajadas |
| UXH | Unidades por hora |
| LXH | Líneas por hora |
| Desempeño | Cumpliendo / Incumpliendo |

---

##  Dependencias

```txt
pandas==2.1.4
openpyxl==3.1.2
```

---

##  Seguridad

- Credenciales SAP almacenadas como variables de entorno del sistema — nunca en el código
- Proyecto no publicado en repositorios públicos por acuerdo de confidencialidad
- Datos operativos excluidos del repositorio via `.gitignore`

---

##  Autor

**John Esteban García Cely**
Desarrollador de Software — Medellín, Colombia
[LinkedIn](www.linkedin.com/in/john-garcía-cely) 

---

> Proyecto desarrollado en contexto empresarial real para automatización de operaciones logísticas — 2026