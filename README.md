# 🏭 Food Factory Analytics — Demo Técnica

> **Demo de Business Intelligence** aplicada a una fábrica de productos alimenticios (aditivos de fruta para lácteos).
> Cubre el ciclo completo: generación de datos → Excel automatizado → Dashboard interactivo.

[![Live Demo](https://img.shields.io/badge/▶%20Ver%20Demo%20en%20Vivo-0078D4?style=for-the-badge&logo=googlechrome&logoColor=white)](https://gaston-raimundo.github.io/food-factory-analytics/)
[![Excel](https://img.shields.io/badge/Excel-Automatizado-217346?style=flat-square&logo=microsoft-excel&logoColor=white)](./excel/reporte_produccion.xlsx)
[![Python](https://img.shields.io/badge/Python-3.10+-3776AB?style=flat-square&logo=python&logoColor=white)](./scripts/)
[![Chart.js](https://img.shields.io/badge/Chart.js-4.4-FF6384?style=flat-square)](https://www.chartjs.org/)

---

## 📸 Vista previa

### Dashboard Interactivo (Power BI mockup)
El dashboard replica la experiencia de Power BI Desktop con navegación por páginas, filtros dinámicos y gráficos interactivos — todo en un único archivo HTML autocontenido.

| Página | Contenido |
|--------|-----------|
| 📊 Resumen Ejecutivo | KPIs globales, producción mensual, eficiencia, distribución de paros |
| 🏭 Producción | Producción diaria vs. meta, cumplimiento por línea, tabla de detalle |
| ⚙️ Eficiencia & OEE | Gauges OEE por línea, componentes (Disponibilidad × Rendimiento × Calidad), merma |
| 🔧 Paros | Diagrama de Pareto, clasificación ABC, minutos por tipo y línea |

---

## 🗂 Estructura del proyecto

```
food-factory-analytics/
├── dashboard/
│   └── index.html          # Dashboard interactivo (autocontenido, ~314 KB)
├── data/
│   └── datos_produccion.json   # 694 registros mock (Ene–Mar 2026)
├── excel/
│   └── reporte_produccion.xlsx # Libro Excel con 6 hojas + fórmulas dinámicas
├── scripts/
│   ├── generar_datos.py    # Generador de datos mock con estándares industriales
│   └── build_excel.py      # Constructor del libro Excel con openpyxl
├── vba/
│   └── macro_actualizar.bas    # Macro VBA "un botón" para actualizar el Excel
└── .github/
    └── workflows/
        └── deploy.yml      # GitHub Actions → GitHub Pages automático
```

---

## ⚡ Tecnologías utilizadas

### Dashboard HTML
- **Chart.js 4.4** — gráficos de barras, líneas, donut, Pareto con doble eje Y
- **HTML5 + CSS3 + JavaScript vanilla** — sin frameworks, sin dependencias locales
- **Datos embebidos** — funciona offline, no requiere servidor

### Excel Automatizado
- **openpyxl** — generación programática del libro con fórmulas Excel reales
- **Power Query M** — conexión a JSON para actualización con un clic
- **SUMPRODUCT / SUMIFS / IFERROR** — cálculos dinámicos sin tablas dinámicas
- **ColorScaleRule** — formato condicional automático en columnas de eficiencia

### Macro VBA
- **`ActualizarTodo`** — refresca conexiones Power Query + recalcula fórmulas + actualiza pivots
- **Manejo de errores** — mensajes descriptivos al usuario en caso de falla
- Subs auxiliares para cambiar filtros de fecha/mes programáticamente

### Generación de datos
- **Python 3** — simulación realista de 4 líneas de producción, 2 turnos/día, 90 días
- Distribución de paros basada en **estándares industriales** alimenticios
- KPIs incluidos: OEE, MTBF/MTTR implícitos, merma, rendimiento, disponibilidad

---

## 🚀 Cómo usar

### Ver el dashboard online
👉 **[https://gaston-raimundo.github.io/food-factory-analytics/](https://gaston-raimundo.github.io/food-factory-analytics/)**

### Correr localmente (sin servidor)
```bash
# Simplemente abrir en el navegador:
open dashboard/index.html   # macOS
start dashboard/index.html  # Windows
```

### Regenerar los datos mock
```bash
pip install -r requirements.txt
python scripts/generar_datos.py
# Output: data/datos_produccion.json (694 registros)
```

### Reconstruir el Excel
```bash
python scripts/build_excel.py
# Output: excel/reporte_produccion.xlsx
```

### Importar la macro VBA
1. Abrir `excel/reporte_produccion.xlsx`
2. `Alt + F11` → Archivo → Importar archivo → seleccionar `vba/macro_actualizar.bas`
3. Cerrar editor VBA
4. Click derecho sobre la forma "▶ ACTUALIZAR TODO ◀" → Asignar macro → `ActualizarTodo`

---

## 📊 KPIs del dataset (Ene–Mar 2026)

| Indicador | L1 Frutilla | L2 Durazno | L3 Frutos Rojos | L4 Cítricos |
|-----------|-------------|------------|-----------------|-------------|
| Meta turno | 1.400 kg | 1.200 kg | 1.100 kg | 950 kg |
| Turnos/día | 2 | 2 | 2 | 2 |
| Productos | 3 SKUs | 3 SKUs | 3 SKUs | 3 SKUs |

**Tipos de paro simulados:** Mecánico · Eléctrico · Calidad · Limpieza CIP · Planificado · Abastecimiento MP

---

## 🧩 Hojas del Excel

| Hoja | Descripción |
|------|-------------|
| `CONFIG` | Parámetros de líneas, clasificación de paros, guía Power Query |
| `RAW_DATA` | 694 filas de datos crudos, conectadas via Power Query |
| `REPORTE_DIARIO` | Filtro por fecha (celda B3), producción vs meta por línea |
| `EFICIENCIA_LINEAS` | OEE mensual: Disponibilidad × Rendimiento × Calidad |
| `PAROS` | Pareto por tipo, clasificación ABC, filtro por mes (F3) |
| `DASHBOARD` | Resumen ejecutivo trimestral + botón de actualización |

---

## 👤 Autor

**Gaston Pablo Raimundo** — Data Analyst Senior
📍 Corrientes, Argentina
📧 gaston.rai28@gmail.com
🔗 [linkedin.com/in/gaston-raimundo-3a287a213](https://linkedin.com/in/gaston-raimundo-3a287a213/)
🌐 [gaston-raimundo.github.io](https://gaston-raimundo.github.io)

**Stack:** Power BI · Excel Avanzado (Power Query, DAX, VBA) · SQL · Python · .NET

---

## 📄 Licencia

MIT — libre para usar, modificar y distribuir con atribución al autor.
