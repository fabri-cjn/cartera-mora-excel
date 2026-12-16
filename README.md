# Reporte automatizado de cartera en mora (Excel)

Reporte mensual de mora crediticia que se actualiza con un solo botón:
1. Power Query junta y limpia los archivos de cada cierre
2. DAX calcula los indicadores
3. Una macro actualiza, alerta y exporta el PDF.

![demo](img/demo.gif)

## ¿Qué hace?
- **Power Query:** Combina una carpeta de archivos mensuales, quita los duplicados, corrige textos y montos, y también cruza con la tabla de oficinas.
- **Power Pivot y DAX:** Saldo de cartera, cartera atrasada y ratio de mora, se trata el saldo como una foto mensual.
- **Dashboard:** Indicadores. tendencia, tramos de atraso, top 5 oficinas y mapa de calor.
- **VBA:** Actualización con un click, alerta con un mensaje si la mora supera la meta y exporta a PDF.

## Hallazgos (datos simulados)
La mora subió de 1.02% a 6.71% entre Julio de 2025 y Noviembre de 2026 y superó la meta de 6%. Se encuentra en Piura (más de 20%) y en Agropecuario de la región Norte.

## ¿Cómo probarlo?
Requiere Excel para Windows.
1. Descarga el repositorio
2. Click derecho en `Reporte_Mora.xlsm` > Propiedades > Desbloquear > abrir el libro
3. En Power Query cambiar la ruta de la carpeta (Datos > Obtener datos > Configuración de origen de datos)

