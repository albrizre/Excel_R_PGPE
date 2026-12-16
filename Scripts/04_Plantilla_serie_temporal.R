# Excel + R: actualizar una plantilla existente y predecir con ARIMA
# Abrir Excel_R_PGPE.Rproj y ejecutar los bloques en orden.
# Instalar una sola vez: install.packages(c("openxlsx", "forecast"))

# 1. Leer los datos y abrir la plantilla original
library(openxlsx)
archivo <- "Material_adicional/serie_temporal_plantilla.xlsx"
datos <- read.xlsx(archivo, sheet = 1, skipEmptyRows = FALSE)
plantilla <- loadWorkbook(archivo)
dir.create("Resultados", showWarnings = FALSE)
salida <- "Resultados/serie_temporal_plantilla_edit.xlsx"
colSums(is.na(datos))
plot.ts(datos$Temp, ylab = "Temperatura (F)")

# 2. Imputar temperaturas ausentes mediante la media observada
# Es una ilustracion sencilla, no necesariamente la mejor imputacion temporal.
faltan <- is.na(datos$Temp)
media <- mean(datos$Temp, na.rm = TRUE)
datos$Temp[faltan] <- media
plot.ts(datos$Temp, ylab = "Temperatura (F)")
# Escribir solo la columna Temp: D2:D154; conservar el resto del libro.
writeData(plantilla, sheet = 1, x = datos$Temp,
          startCol = 4, startRow = 2, colNames = FALSE)
saveWorkbook(plantilla, salida, overwrite = TRUE)
# Abrir la copia en Excel y comprobar las celdas y el grafico.
# Cerrar el fichero antes de continuar para que R pueda guardarlo de nuevo.

# 3. Ajustar modelos ARIMA y predecir tres dias futuros
library(forecast)
modelo_viento <- auto.arima(ts(datos$Wind), seasonal = FALSE)
modelo_temp <- auto.arima(ts(datos$Temp), seasonal = FALSE)
summary(modelo_viento)
summary(modelo_temp)
pred_viento <- forecast(modelo_viento, h = 3, level = 95)
pred_temp <- forecast(modelo_temp, h = 3, level = 95)
plot(pred_viento)
plot(pred_temp)

# 4. Incorporar las previsiones a una nueva hoja de la misma plantilla
fechas <- seq(as.Date("1973-10-01"), by = "day", length.out = 3)
previsiones <- data.frame(
  Fecha = fechas,
  Wind = as.numeric(pred_viento$mean),
  Wind_inf95 = as.numeric(pred_viento$lower[, 1]),
  Wind_sup95 = as.numeric(pred_viento$upper[, 1]),
  Temp = as.numeric(pred_temp$mean),
  Temp_inf95 = as.numeric(pred_temp$lower[, 1]),
  Temp_sup95 = as.numeric(pred_temp$upper[, 1])
)
addWorksheet(plantilla, "Previsiones")
writeData(plantilla, "Previsiones", previsiones)
addStyle(plantilla, "Previsiones", createStyle(numFmt = "dd/mm/yyyy"),
         rows = 2:4, cols = 1, gridExpand = TRUE, stack = TRUE)
addStyle(plantilla, "Previsiones", createStyle(numFmt = "0.00"),
         rows = 2:4, cols = 2:7, gridExpand = TRUE, stack = TRUE)
setColWidths(plantilla, "Previsiones", cols = 1:7, widths = 15)
saveWorkbook(plantilla, salida, overwrite = TRUE)
print(previsiones)
# Son previsiones futuras, no una evaluacion con datos observados.
