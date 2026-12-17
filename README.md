# Sales Dashboard Interactivo (Excel + VBA)

Dashboard de ventas construido en Excel con tablas y gráficos dinámicos, segmentadores y macros VBA que automatizan las tareas repetitivas: restablecer filtros, actualizar datos, exportar a PDF y generar un resumen ejecutivo de KPIs.

![Vista del dashboard](images/images/dashboard.png)

## Objetivo

Analizar las órdenes, ventas y rentabilidad de una tienda por periodo, región y segmento, y permitir que cualquier usuario explore los datos sin tocar fórmulas, usando segmentadores y botones.

## Qué incluye

- **Tablas y gráficos dinámicos** con segmentadores para filtrar el análisis de forma interactiva.
- **Análisis trimestral** de órdenes, ventas y rentabilidad.
- **Distribución por región y segmento.**
- **4 macros VBA** asignadas a botones dentro del dashboard.
- **Hoja "Resumen"** con KPIs calculados con fórmulas (SUMIFS), que se recalculan solos.

## Macros (VBA)

| Botón | Macro | Qué hace |
|---|---|---|
| Limpiar filtros | `LimpiarFiltros` | Restablece todos los segmentadores y la línea de tiempo con un clic. |
| Actualizar datos | `ActualizarDashboard` | Actualiza las tablas dinámicas y los gráficos. |
| Exportar a PDF | `ExportarDashboardPDF` | Exporta el dashboard a PDF respetando el área de impresión, con la fecha en el nombre del archivo. |
| Resumen ejecutivo | `GenerarResumenEjecutivo` | Crea la hoja "Resumen" con ventas totales, ganancia, margen y detalle por región. |

La macro auxiliar `CrearBotones` genera los botones en la hoja del dashboard. El código completo está en [`macros/Macros_Sales_Dashboard.bas`](images/macros/Macros_Sales_Dashboard.bas).

![Hoja Resumen](images/images/resumen.png)

## Estructura del repositorio

```
sales-dashboard-excel/
├── README.md
├── Sales_Dashboard_Superstore.xlsm
├── macros/
│   └── Macros_Sales_Dashboard.bas
└── images/
    ├── dashboard.png
    └── resumen.png
```

## Cómo usarlo

1. Descarga `Sales_Dashboard_Superstore.xlsm`.
2. Ábrelo en Excel y pulsa **Habilitar contenido** (macros) cuando aparezca el aviso de seguridad.
3. Usa los segmentadores para filtrar y los botones para ejecutar las macros.

Si quieres reinstalar las macros en otro libro: `Alt + F11` → Archivo → Importar archivo → `Macros_Sales_Dashboard.bas`, y luego ejecuta `CrearBotones` desde `Alt + F8`.

**Requisitos:** Excel para Windows (Microsoft 365 o 2016 en adelante). Las macros y segmentadores no funcionan igual en Excel Online.

## Datos

Se usa el dataset público de práctica **Sample - Superstore** (aprox. 9,994 registros de órdenes). Los datos son ficticios y se emplean solo con fines de aprendizaje.

## Créditos

La estructura base del libro proviene de una plantilla de un curso de Excel. La personalización del dashboard, los segmentadores y las macros VBA son de mi autoría.

## Autor

**Anderson Benonits Urrutia Moreyra**
Estudiante de Ingeniería de Sistemas e Informática (UTP) | Business Intelligence y Análisis de Datos
[GitHub](https://github.com/Andersonu1290) · andersonmolles129@gmail.com