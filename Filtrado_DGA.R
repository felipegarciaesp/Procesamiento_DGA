# =====================================================================
# Codigo para filtrar los datos de estaciones DGA / Felipe Garcia
#
# Aplica los criterios ingresados por el usuario en
#     Outputs\<VARIABLE>\Criterios_<VARIABLE>.xlsx
# (planilla creada por Procesamiento_DGA.R) y genera
#     Outputs_Filtrado\<VARIABLE>\Resumen_<VARIABLE>_Filtrado.xlsx
# con exactamente las mismas tablas y graficos que el Resumen sin filtrar.
#
# Orden de uso:
#   1. Ejecutar Procesamiento_DGA.R (crea Criterios_<VARIABLE>.xlsx).
#   2. Completar los criterios de cada estacion.
#   3. Ejecutar este codigo.
#
# Este codigo solo necesita Inputs y los Criterios_<VARIABLE>.xlsx; no usa los
# Resumen sin filtrar. La configuracion compartida (año hidrologico, años de
# las tablas del Resumen) esta en funciones_DGA.R.
#
# ORDEN DEL FILTRO (por estacion):
#   1. Se eliminan las fechas puntuales y los rangos (inclusive). Un dato
#      eliminado queda como faltante (#N/A), NO como 0.
#   2. Datos diarios: recien despues se cuentan los dias de cada mes. En los
#      meses de "Meses a aplicar", si hay menos dias con dato que "Dias minimos",
#      se descartan TODOS los datos del mes. (Si "Meses a aplicar" esta vacio,
#      este filtro no se aplica.)
#   3. Se recorta al periodo "Año inicio" - "Año fin" (vacio = toda la serie).
#      Año calendario: de enero del año inicial a diciembre del final (serie
#      original y Resumen). Año hidrologico: años completos que contienen algun
#      mes de ese periodo (con ABR-MAR, 1980-2026 -> 1979/80 a 2026/27, es decir
#      abril 1979 a marzo 2027). La pestaña muestra ademas la serie filtrada
#      para el año hidrologico. Hay dos series continuas: la de año calendario
#      (enero del primer año a diciembre del ultimo, sin columna Hydro YEAR) y
#      la de año hidrologico (años hidrologicos completos, sin columna YEAR),
#      ambas con #N/A donde no hay datos, cada una con su tabla de estadigrafos (un solo grafico: el hidrologico).
#   4. Criterios anuales ("Meses minimos" y "Meses obligatorios"): se evaluan
#      sobre los meses que quedan validos y valen igual para el año calendario
#      y el hidrologico. En los semestres del año hidrologico solo se exigen
#      los meses obligatorios que caen dentro del semestre (no el minimo).
#
# Datos mensuales (caudal): cada dato es un mes completo, asi que una fecha
# eliminada (o un rango) descarta el mes entero y no existen Dias minimos.
#
# Estacion sin criterios (o sin pestaña en Criterios): se procesa sin filtro.
# Si falta el archivo Criterios de una variable, esa variable se omite.
# =====================================================================

## Limpiar ambiente
#-------------------
rm(list=ls())
graphics.off()
cat("\014")

## Directorio de trabajo
#-------------------
setwd("C:/Codigos/Procesamiento_DGA")

## Variables a procesar
#-------------------
# Mismas reglas que en Procesamiento_DGA.R: solo se procesan las variables de
# este vector; los archivos de Outputs_Filtrado de las demas no se tocan.
# Ejemplo con todas las variables: c("PP", "TMEDIA", "TMAX", "TMIN", "CAUDAL")
variables_a_procesar <- c("PP", "TMEDIA", "TMAX", "TMIN", "CAUDAL")

source("funciones_DGA.R")

# =====================================================================
# LECTURA DE CRITERIOS
# =====================================================================

normalizar <- function(x) trimws(tolower(iconv(x, to = "ASCII//TRANSLIT")))

# Convierte a fecha: Date, numero de Excel o texto (dd/mm/yyyy o yyyy-mm-dd)
a_fecha <- function(x) {
  if (inherits(x, "Date")) return(x)
  if (inherits(x, "POSIXt")) return(as.Date(x))
  if (is.numeric(x)) return(as.Date(x, origin = "1899-12-30"))
  x <- trimws(as.character(x))
  f <- as.Date(x, format = "%d/%m/%Y")
  i <- is.na(f) & !is.na(x) & x != ""
  f[i] <- as.Date(x[i], format = "%Y-%m-%d")
  f
}

# Criterios de una pestaña: lista con los valores ya limpios
leer_criterios_hoja <- function(wb_crit, hoja) {
  df <- wb_to_df(wb_crit, sheet = hoja, detect_dates = TRUE, check_names = FALSE)
  if (is.null(df) || nrow(df) == 0) df <- data.frame()
  nom <- normalizar(names(df))
  col <- function(patron) {
    i <- which(nom == patron)
    if (length(i) == 0) return(NULL)
    df[[i[1]]]
  }
  escalar <- function(x) {
    x <- suppressWarnings(as.numeric(x))
    x <- x[!is.na(x)]
    if (length(x) == 0) NA_real_ else x[1]
  }
  meses <- function(x) {
    x <- suppressWarnings(as.integer(x))
    sort(unique(x[!is.na(x) & x >= 1 & x <= 12]))
  }
  # Columnas 1 y 2: Año inicio y Año fin (columnas fijas de la planilla)
  anio <- function(i) if (ncol(df) >= i) escalar(df[[i]]) else NA_real_

  r_ini <- a_fecha(col("rango: inicio")); r_fin <- a_fecha(col("rango: fin"))
  if (is.null(r_ini)) r_ini <- as.Date(character(0))
  if (is.null(r_fin)) r_fin <- as.Date(character(0))
  n <- max(length(r_ini), length(r_fin))
  r_ini <- r_ini[seq_len(n)]; r_fin <- r_fin[seq_len(n)]
  incompleto <- xor(is.na(r_ini), is.na(r_fin))
  if (any(incompleto)) {
    warning("Pestaña ", hoja, ": hay rangos con solo una fecha (inicio o fin); se ignoran.",
            call. = FALSE)
  }
  completo <- !is.na(r_ini) & !is.na(r_fin)

  fechas <- a_fecha(col("fechas a eliminar"))
  if (is.null(fechas)) fechas <- as.Date(character(0))

  list(anio_ini     = anio(1),
       anio_fin     = anio(2),
       dias_min     = escalar(col("dias minimos")),
       meses_aplicar = meses(col("meses a aplicar")),
       meses_min    = escalar(col("meses minimos para anual")),
       meses_oblig  = meses(col("meses obligatorios para anual")),
       fechas       = fechas[!is.na(fechas)],
       rangos       = data.frame(ini = r_ini[completo], fin = r_fin[completo]))
}

# =====================================================================
# FILTRO
# =====================================================================

# Fecha del dia 1 de un mes (año, mes pueden ser vectores)
dia1 <- function(anio, mes) as.Date(sprintf("%04d-%02d-01", anio, mes))

# Aplica los criterios a una estacion (ver ORDEN DEL FILTRO al inicio)
filtrar_estacion <- function(hoja, datos, frecuencia, crit) {

  serie <- datos$serie
  validos_ini <- sum(!is.na(serie$VALOR))
  mes_serie <- as.Date(format(serie$FECHA, "%Y-%m-01"))

  # 1. Fechas puntuales y rangos -> NA
  borrar <- rep(FALSE, nrow(serie))
  if (frecuencia == "mensual") {
    borrar <- !is.na(mes_serie) & mes_serie %in% as.Date(format(crit$fechas, "%Y-%m-01"))
    for (k in seq_len(nrow(crit$rangos))) {
      desde <- as.Date(format(crit$rangos$ini[k], "%Y-%m-01"))
      borrar <- borrar | (!is.na(mes_serie) & mes_serie >= desde & mes_serie <= crit$rangos$fin[k])
    }
  } else {
    borrar <- !is.na(serie$FECHA) & serie$FECHA %in% crit$fechas
    for (k in seq_len(nrow(crit$rangos))) {
      borrar <- borrar | (!is.na(serie$FECHA) &
                            serie$FECHA >= crit$rangos$ini[k] & serie$FECHA <= crit$rangos$fin[k])
    }
  }
  n_borrados <- sum(borrar & !is.na(serie$VALOR))
  serie$VALOR[borrar] <- NA

  # 2. Dias minimos por mes (solo datos diarios)
  n_meses_desc <- 0
  if (frecuencia == "diaria" && !is.na(crit$dias_min) && length(crit$meses_aplicar) > 0) {
    ym      <- format(serie$FECHA, "%Y-%m")
    mes_num <- as.integer(format(serie$FECHA, "%m"))
    con_dato <- tapply(!is.na(serie$VALOR), ym, sum)
    pocos   <- names(con_dato)[con_dato < crit$dias_min]
    descartar <- !is.na(ym) & ym %in% pocos & mes_num %in% crit$meses_aplicar
    n_meses_desc <- length(unique(ym[descartar & !is.na(serie$VALOR)]))
    serie$VALOR[descartar] <- NA
  }

  # 3. Periodo de analisis
  tiene_ini <- !is.na(crit$anio_ini); tiene_fin <- !is.na(crit$anio_fin)
  desfase   <- as.integer(mes_inicio_hidro > 1)
  desde_cal <- if (tiene_ini) dia1(crit$anio_ini, 1) else as.Date(-Inf)
  hasta_cal <- if (tiene_fin) dia1(crit$anio_fin + 1, 1) - 1 else as.Date(Inf)
  # Año hidrologico: años completos que contienen algun mes del periodo
  desde_hid <- if (tiene_ini) dia1(crit$anio_ini - desfase, mes_inicio_hidro) else as.Date(-Inf)
  hasta_hid <- if (tiene_fin) dia1(crit$anio_fin + 1, mes_inicio_hidro) - 1 else as.Date(Inf)

  en_rango <- function(d, a, b) !is.na(d) & d >= a & d <= b
  serie_cal <- serie[en_rango(serie$FECHA, desde_cal, hasta_cal), , drop = FALSE]
  serie_hid <- serie[en_rango(serie$FECHA, desde_hid, hasta_hid), , drop = FALSE]

  message("  ", hoja, ": ", n_borrados, " datos eliminados",
          if (frecuencia == "diaria") paste0(", ", n_meses_desc, " meses descartados por dias minimos"),
          " (", validos_ini, " -> ", sum(!is.na(serie_cal$VALOR)), " datos validos en el periodo)")

  if (!any(!is.na(serie_cal$VALOR)) || !any(!is.na(serie_hid$VALOR))) return(NULL)

  # Serie continua hidrologica: del primer dia del primer año hidrologico al ultimo dia del ultimo
  # (con #N/A donde no hay datos). Sin Año inicio/fin, se parte de las fechas de la serie.
  ini <- if (tiene_ini) desde_hid else min(serie$FECHA, na.rm = TRUE)
  fin <- if (tiene_fin) hasta_hid else max(serie$FECHA, na.rm = TRUE)
  anio_h <- function(f) as.integer(format(f, "%Y")) - as.integer(as.integer(format(f, "%m")) < mes_inicio_hidro)
  if (!tiene_ini) ini <- dia1(anio_h(ini), mes_inicio_hidro)
  if (!tiene_fin) fin <- dia1(anio_h(fin) + 1, mes_inicio_hidro) - 1

  # Serie continua de año calendario: de enero del primer año a diciembre del ultimo
  anio_c <- function(f) as.integer(format(f, "%Y"))
  cal_ini <- if (tiene_ini) desde_cal else dia1(anio_c(min(serie$FECHA, na.rm = TRUE)), 1)
  cal_fin <- if (tiene_fin) hasta_cal else dia1(anio_c(max(serie$FECHA, na.rm = TRUE)) + 1, 1) - 1

  list(serie = serie_cal, serie_cal = serie_cal, serie_hid = serie_hid,
       cal_ini = cal_ini, cal_fin = cal_fin, cont_ini = ini, cont_fin = fin,
       meses_min = crit$meses_min, meses_oblig = crit$meses_oblig)
}

# Devuelve el filtro de una variable (o NULL si no existe su Criterios)
fabricar_filtro <- function(codigo) {

  ruta <- file.path(dir_outputs, codigo, paste0("Criterios_", codigo, ".xlsx"))
  if (!file.exists(ruta)) {
    warning("No existe ", ruta, ": se omite ", codigo,
            ". Ejecute primero Procesamiento_DGA.R.", call. = FALSE)
    return(NULL)
  }
  wb_crit  <- wb_load(ruta)
  hojas_cr <- unname(wb_get_sheet_names(wb_crit))

  function(hoja, datos, frecuencia) {
    if (!(hoja %in% hojas_cr)) {
      message("  ", hoja, ": no esta en Criterios, se procesa sin filtro")
      crit <- list(anio_ini = NA_real_, anio_fin = NA_real_, dias_min = NA_real_,
                   meses_aplicar = integer(0), meses_min = NA_real_, meses_oblig = integer(0),
                   fechas = as.Date(character(0)),
                   rangos = data.frame(ini = as.Date(character(0)), fin = as.Date(character(0))))
      return(filtrar_estacion(hoja, datos, frecuencia, crit))
    }
    crit <- leer_criterios_hoja(wb_crit, hoja)
    filtrar_estacion(hoja, datos, frecuencia, crit)
  }
}

# =====================================================================
# EJECUCION
# =====================================================================
procesar_planillas(variables_a_procesar, dir_filtrado, fabricar_filtro)
