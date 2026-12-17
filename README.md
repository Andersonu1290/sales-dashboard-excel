# Sales Dashboard Interactivo (Excel + VBA)

Dashboard de ventas construido en Excel con tablas y gráficos dinámicos, segmentadores y macros VBA que automatizan las tareas repetitivas: restablecer filtros, actualizar datos, exportar a PDF y generar un resumen ejecutivo de KPIs.

![Vista del dashboard](images/dashboard.png)

## Objetivo

Analizar las órdenes, ventas y rentabilidad de una tienda por periodo, región y segmento, y permitir que cualquier usuario explore los datos sin tocar fórmulas, usando segmentadores y botones.

## Qué incluye

- **Tablas y gráficos dinámicos** con segmentadores (categoría, subcategoría y línea de tiempo por fecha) para filtrar el análisis de forma interactiva.
- **Evolución de órdenes, ventas y ganancia** a lo largo del tiempo.
- **Distribución de ventas por región y segmento.**
- **4 macros VBA** asignadas a botones dentro del dashboard.
- **Hoja "Resumen"** con KPIs calculados con fórmulas (SUMIFS), que se recalculan solos.

## Hallazgos

Análisis sobre el dataset completo (2014 - 2019): ventas de $2.30 M, ganancia de $286 K y margen global de 12.5%.

1. **La región Central tiene el margen más bajo: 7.9%**, frente a 14.9% en West, 13.5% en East y 11.9% en South (hoja "Resumen").
2. **Furniture casi no deja ganancia:** 2.5% de margen sobre $742 K en ventas, contra 17.4% en Technology y 17.0% en Office Supplies. Dentro de Furniture, **Tables pierde dinero (-8.6%, unos -$17.7 K)** y Bookcases también (-3.0%).
3. **Los descuentos altos destruyen rentabilidad:** las ventas con descuento de 30% o más suman una pérdida de unos $135 K, mientras que las ventas sin descuento generan unos $321 K de ganancia.

![Subcategoría Tables filtrada](images/dashboard_tables.png)

*Con el segmentador en la subcategoría Tables, la ganancia se mantiene casi siempre por debajo de cero en el gráfico "Sales and Profit over time".*

### Mejoras propuestas (a validar)

- Revisar la política de descuentos en Furniture, sobre todo en Tables y Bookcases.
- Analizar costos y precios en la región Central para entender por qué su margen es casi la mitad que el de West.
- Priorizar el impulso comercial en Technology y Office Supplies, las categorías con mejor margen.

## Macros (VBA)

| Botón | Macro | Qué hace |
|---|---|---|
| Limpiar filtros | `LimpiarFiltros` | Restablece todos los segmentadores y la línea de tiempo con un clic. |
| Actualizar datos | `ActualizarDashboard` | Actualiza las tablas dinámicas y los gráficos. |
| Exportar a PDF | `ExportarDashboardPDF` | Exporta el dashboard a PDF respetando el área de impresión, con la fecha en el nombre del archivo. |
| Resumen ejecutivo | `GenerarResumenEjecutivo` | Crea la hoja "Resumen" con ventas totales, ganancia, margen y detalle por región. |

La macro auxiliar `CrearBotones` genera los botones en la hoja del dashboard. El código completo está en [`macros/Macros_Sales_Dashboard.bas`](macros/Macros_Sales_Dashboard.bas).

![Hoja Resumen](images/resumen.png)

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