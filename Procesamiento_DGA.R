# =====================================================================
# Codigo para procesar los datos de estaciones DGA / Felipe Garcia
#
# Lee las planillas de Inputs y genera, para cada variable, en
# Outputs\<VARIABLE>:
#   - Resumen_<VARIABLE>.xlsx   (datos tal cual vienen en Inputs)
#   - Criterios_<VARIABLE>.xlsx (planilla para que el usuario indique los
#                                filtros; se crea solo si no existe)
# Luego se ejecuta Filtrado_DGA.R, que aplica esos criterios.
#
# Las funciones y la configuracion compartida (año hidrologico, años de las
# tablas del Resumen, configuracion por variable) estan en funciones_DGA.R.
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
# IMPORTANTE: en este vector deben ir SIEMPRE TODAS las variables que se
# quieren procesar en esta ejecucion. Solo se procesan las planillas de
# Inputs cuya variable este aqui; las demas se omiten.
#
#   - Cada variable procesada genera (o sobrescribe) su Resumen en Outputs:
#     "PP" -> Outputs\PP\Resumen_PP.xlsx, "TMEDIA" -> Outputs\TMEDIA\Resumen_TMEDIA.xlsx, etc.
#   - Los archivos de las variables que NO estan en el vector NO se borran ni
#     se actualizan: quedan tal como estaban de una ejecucion anterior.
#   - Si se cambia algo que afecta a todas las variables (por ejemplo, el año
#     hidrologico, en funciones_DGA.R), se deben incluir TODAS las variables.
#
# Codigos disponibles: los nombres de config_variables (funciones_DGA.R).
# Ejemplo con todas las variables: c("PP", "TMEDIA", "TMAX", "TMIN", "CAUDAL")
variables_a_procesar <- c("PP", "TMEDIA", "TMAX", "TMIN", "CAUDAL")

source("funciones_DGA.R")

# =====================================================================
# EJECUCION
# =====================================================================
procesar_planillas(variables_a_procesar, dir_outputs)