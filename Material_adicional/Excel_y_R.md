# Excel y R: guía breve de openxlsx

Abrir `Excel_R_PGPE.Rproj`. Todos los ejemplos usan rutas relativas al proyecto. Instalar `openxlsx` una sola vez.

```r
# install.packages("openxlsx")
library(openxlsx)
```

## 1. Lectura y escritura

```r
ventas <- read.xlsx("Data/ventas_seminario.xlsx", sheet = "Ventas",
                    colNames = TRUE, detectDates = TRUE)
head(ventas)
ventas$Total <- ventas$Quantity * ventas$Price
write.xlsx(ventas, file = "Resultados/ventas_con_total.xlsx", overwrite = TRUE)
```

El argumento de hoja se llama `sheet`; `colNames` indica si la primera fila contiene nombres de variables. No usar `sheetIndex` ni `header` (argumentos de otros paquetes). No asignar el resultado de escritura al nombre `write.xlsx`, para no ocultar la función.

## 2. Generar un libro con varias hojas

```r
resumen <- aggregate(Total ~ Country, data = ventas, FUN = sum)
wb <- createWorkbook()
addWorksheet(wb, "Ventas")
writeDataTable(wb, "Ventas", ventas)
addWorksheet(wb, "Resumen")
writeDataTable(wb, "Resumen", resumen)
freezePane(wb, "Resumen", firstRow = TRUE)
setColWidths(wb, "Resumen", cols = 1:2, widths = "auto")
moneda <- createStyle(numFmt = "0.00")
addStyle(wb, "Resumen", moneda, rows = 2:(nrow(resumen)+1),
         cols = 2, gridExpand = TRUE, stack = TRUE)
saveWorkbook(wb, "Resultados/resumen_ejemplo.xlsx", overwrite = TRUE)
```

## 3. Formato condicional

```r
conditionalFormatting(wb, "Resumen", cols = 2,
                      rows = 2:(nrow(resumen)+1),
                      type = "colourScale",
                      style = c("#D9E7F0", "#FFFFFF", "#DB795F"))
saveWorkbook(wb, "Resultados/resumen_ejemplo.xlsx", overwrite = TRUE)
```

## 4. Actualizar una plantilla existente

```r
plantilla <- loadWorkbook("Plantillas/informe_ventas_plantilla.xlsx")
writeData(plantilla, sheet = "Indicadores", x = resumen,
          startRow = 4, startCol = 1, colNames = TRUE)
saveWorkbook(plantilla, "Resultados/plantilla_rellenada.xlsx", overwrite = TRUE)
```

Las celdas fuera del área de escritura conservan su contenido. Si se usa otra base que produzca menos filas que la anterior, partir de la plantilla vacía para no conservar datos antiguos. Las tablas dinámicas o gráficos complejos pueden requerir actualización manual en Excel.

Los scripts 01 y 02 desarrollan los casos de diagnóstico de regresión y generación de informes del seminario.

## 5. Caso práctico: actualizar una plantilla con series temporales

El script `Scripts/04_Plantilla_serie_temporal.R` recupera el ejemplo de `airquality` del seminario anterior. Abre `Material_adicional/serie_temporal_plantilla.xlsx`, que ya contiene el gráfico de viento y temperatura, imputa siete temperaturas ausentes mediante la media de las observadas (77.6575 °F), y escribe exclusivamente la columna D. Conserva el fichero original y guarda una copia en `Resultados/serie_temporal_plantilla_edit.xlsx`. Comprueba los datos y el gráfico al abrir la copia; según la versión de Excel puede ser necesario actualizar el gráfico.

Con `forecast` (`install.packages("forecast")`), ajusta dos ARIMA mediante `auto.arima()` y predice tres días. Exporta las previsiones y los intervalos de predicción del 95 % a una nueva hoja de la misma copia. Cierra la copia de Excel antes de volver a guardarla desde R. La imputación por la media es un ejemplo sencillo, no una recomendación general; las previsiones son futuras, no resultados de una evaluación fuera de muestra.
