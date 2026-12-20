# Procesamiento_DGA
Codigo para procesar los datos de estaciones DGA. Este codigo toma como inputs los outputs del codigo Datos_DGA

## Archivos y flujo de trabajo

| Archivo | Para qué sirve |
|---|---|
| `Procesamiento_DGA.R` | Genera `Outputs\<VARIABLE>\Resumen_<VARIABLE>.xlsx` (datos tal cual) y `Criterios_<VARIABLE>.xlsx`. |
| `Filtrado_DGA.R` | Aplica los criterios y genera `Outputs_Filtrado\<VARIABLE>\Resumen_<VARIABLE>_Filtrado.xlsx` (mismas tablas y gráficos, con los datos filtrados). |
| `funciones_DGA.R` | Funciones y configuración comunes. No se ejecuta solo: lo cargan los otros dos con `source()`. Los tres archivos deben estar en la misma carpeta. |

Orden de uso: **1)** ejecutar `Procesamiento_DGA.R`; **2)** completar
`Criterios_<VARIABLE>.xlsx` revisando los gráficos del Resumen; **3)** ejecutar `Filtrado_DGA.R`.
`Filtrado_DGA.R` solo necesita `Inputs` y los `Criterios_<VARIABLE>.xlsx`.

**La configuración compartida** (`mes_inicio_hidro`, `mes_fin_hidro`, `anio_inicio_resumen`,
`anio_fin_resumen`) está en la sección 1 de `funciones_DGA.R`, para que ambos códigos usen
siempre los mismos valores. `variables_a_procesar` y `setwd()` están al inicio de cada script
(el directorio de trabajo hay que fijarlo en ambos).

## ⚠️ Importante: variables a procesar y carpeta Outputs

Al inicio del script está el vector `variables_a_procesar`:

```r
variables_a_procesar <- c("PP", "TMEDIA", "TMAX", "TMIN", "CAUDAL")
```

**En este vector deben ir siempre TODAS las variables que se quieren procesar
en cada ejecución.** Por ejemplo, para procesar todo:

```r
variables_a_procesar <- c("PP", "TMEDIA", "TMAX", "TMIN", "CAUDAL")
```

Cómo funciona la carpeta `Outputs`:

- La carpeta **no se borra** al ejecutar el código; se crea solo si no existe.
- Cada variable tiene su **propia subcarpeta** dentro de `Outputs` con el nombre de
  la variable, y ahí se guardan sus dos archivos: `Outputs\PP\Resumen_PP.xlsx` y
  `Outputs\PP\Criterios_PP.xlsx`; igual para `TMEDIA`, `TMAX`, `TMIN` y `CAUDAL`.
- Cada variable del vector genera o **sobrescribe** su `Resumen_<VARIABLE>.xlsx`.
  (`Criterios_<VARIABLE>.xlsx` nunca se sobrescribe, ver "Planilla de criterios").
- Los archivos de las variables que **no** están en el vector **no se tocan**:
  quedan tal como estaban de una ejecución anterior.

Por lo tanto:

- Para reprocesar solo una variable (por ejemplo, tras corregir algo de
  temperatura), basta con dejar solo esa variable en el vector; las demás
  conservan su archivo.
- **Si se cambia algo que afecta a todas las variables** (por ejemplo, el año
  hidrológico `mes_inicio_hidro` / `mes_fin_hidro`, o el formato de las tablas o
  gráficos), **se deben incluir todas las variables en el vector**. De lo
  contrario, en `Outputs` quedarán archivos generados con configuraciones
  distintas.
- Si un `Resumen_*.xlsx` está abierto en Excel, Windows no permite
  sobrescribirlo y el código se detiene con un mensaje: hay que cerrarlo y
  volver a ejecutar.
- Si una variable del vector no tiene planilla en `Inputs`, el código lo avisa
  al terminar.

## Estructura del código

El archivo `funciones_DGA.R` está organizado en secciones:

1. **Configuración compartida**: año hidrológico (`mes_inicio_hidro`, `mes_fin_hidro`)
   y años de las tablas del Resumen. Las variables a procesar (`variables_a_procesar`,
   ver sección "Importante") se definen al inicio de cada script.
2. **Configuración por variable** (`config_variables`): para cada variable se
   define cómo reconocer su planilla en `Inputs`, la columna de valores, el tipo
   de agregación (`"suma"` o `"promedio"`), la unidad y los rótulos de tablas y
   gráficos, y el tipo (`grafico_tipo`: barras o líneas) y color (`color_grafico`)
   de los gráficos. Para agregar una variable nueva basta con agregar un elemento
   a esta lista.
3. **Lectura**: cada planilla de `Inputs` se carga una sola vez.
4. **Cálculo**: `calcular_periodo()` calcula todas las tablas de un periodo
   anual. Se usa dos veces por estación: año calendario (mes de inicio ENE) y año
   hidrológico (mes de inicio configurado, con sus dos semestres).
5. **Armado de tablas y disposición**: todas las tablas se arman primero como
   data.frames y luego se calcula automáticamente dónde va cada una (ver
   "Disposición automática de las tablas").
6. **Escritura en Excel** y **gráficos**, en funciones separadas.

Se genera un archivo `Resumen_<VARIABLE>.xlsx` por planilla procesada
(por ejemplo, `Resumen_PP.xlsx`). Ver la sección "Importante" al inicio de
este documento.

### Disposición automática de las tablas

Las tablas y gráficos de cada pestaña se ubican automáticamente de izquierda a
derecha, uno a continuación del otro, según el ancho real de cada tabla. No hay
letras de columna fijas en el código: si se agrega, quita o ensancha una tabla,
las demás se desplazan solas y los gráficos siguen apuntando a las celdas
correctas.

- El orden de los bloques se define en `disponer_hoja()` (información de la
  estación, serie original, bloque año calendario, bloque año hidrológico y, por cada serie
  continua, su tabla de estadígrafos; el gráfico diario/mensual va solo después de la última serie continua. En `Filtrado_DGA.R` hay dos series continuas y por tanto dos tablas, pero un solo gráfico: el de la serie de año hidrológico, la más extensa).
- Dentro de cada bloque de periodo, el orden se define en `disponer_periodo()`.
- Las separaciones y tamaños (columnas entre tablas, ancho y alto de los
  gráficos) se configuran en la sección 3 del script (`separacion_tablas`,
  `separacion_tras_serie`, `ancho_grafico`, `alto_grafico`, etc.).

La posición exacta de cada bloque depende del ancho de las tablas (en `Procesamiento_DGA.R` el bloque
año calendario parte en la columna K y el año hidrológico en BK).

### Datos diarios y datos mensuales

Cada variable de `config_variables` tiene un campo `frecuencia`:

- `"diaria"` (PP, TMEDIA, TMAX, TMIN): la planilla trae la columna `FECHA` con un dato por día.
- `"mensual"` (CAUDAL, caudal medio mensual): la planilla no trae fecha; trae las columnas `Año` y
  `Mes` con un dato por mes. El código arma internamente el día 1 de cada mes.

**Verificación automática:** al abrir cada planilla, el código revisa sus primeras filas
(función `detectar_frecuencia`): si la columna `FECHA` tiene datos es diaria; si no, y existen
`Año` y `Mes`, es mensual. Si no coincide con lo configurado, avisa con una advertencia y usa la
frecuencia detectada; si no puede determinarla, se detiene con un mensaje.

Diferencias en los datos **mensuales**:

- **Pestañas de estación:** el valor mensual es el dato original (no se suma ni se promedia).
  "Cantidad de registros por mes" solo contiene 0 o 1 (rojo = 0, verde = 1). La serie original
  muestra `Año` y `Mes`, la serie continua es mensual (columnas FECHA, MES, YEAR, Hydro YEAR,
  valor y Unidad; sin columna DIA) y, a su derecha, un gráfico de línea de esa serie mensual continua (mismo formato que el gráfico diario). El valor anual es el promedio de los
  meses con dato (ignora `#N/A`) y el promedio anual es el promedio de esos años. El año
  hidrológico mantiene toda la lógica (incluidos los dos semestres).
- **Máximo y mínimo mensual (solo caudal):** junto a la tabla de promedio mensual se agregan dos
  columnas, "Q máximo" y "Q mínimo": el mayor y el menor valor registrado en cada mes del año
  (todos los enero, todos los febrero, etc.). Bajo ellas, en la misma fila del "Promedio anual", se calcula el promedio de
  los 12 máximos y de los 12 mínimos (en año hidrológico, también por semestre). El gráfico de promedio mensual, en año calendario e
  hidrológico, muestra las tres series con marcadores y una leyenda inferior: **MAX** (azul oscuro),
  **MIN** (celeste) y **MEDIO** (azul).
- **Pestaña "Resumen":** la primera tabla muestra **meses con dato por año** (escala de color con
  verde = 12) en lugar de días con dato (verde = 366). La segunda tabla (semáforo y su leyenda)
  se mantiene igual.
- **Criterios:** sí se genera `Criterios_CAUDAL.xlsx`, sin las columnas "Dias minimos" ni "Meses a
  aplicar" (ver "Planilla de criterios").

### Gráficos por variable

| Variable | Gráficos | Color |
|---|---|---|
| `PP` | Barras (relleno y borde) | Celeste (Light Blue) |
| `TMAX` | Líneas con marcadores (mensual y anual); línea simple (diario) | Rojo |
| `TMIN` | Líneas con marcadores (mensual y anual); línea simple (diario) | Azul |
| `TMEDIA` | Líneas con marcadores (mensual y anual); línea simple (diario) | Verde |
| `CAUDAL` | Líneas con marcadores (promedio mensual y anual); serie mensual continua (línea simple) | Azul |

Los marcadores tienen el mismo color de relleno y borde que la línea. Se aplica a los gráficos de promedio mensual, anuales y de la serie diaria. En los gráficos de líneas, cada `#N/A` se muestra como un salto (sin línea que una los puntos vecinos): el código activa en cada gráfico la opción de Excel "Mostrar #N/A como celda vacía", disponible en Excel 365 y 2019 en adelante. En versiones antiguas de Excel o en LibreOffice se unirían los puntos. Para
cambiarlo, editar `grafico_tipo` y `color_grafico` en `config_variables`.

### Agregación según la variable

| Cálculo | `"suma"` (PP) | `"promedio"` (temperaturas) |
|---|---|---|
| Valor mensual a partir de los datos diarios | Suma | Promedio (no el máximo ni mínimo del mes) |
| Valor anual y semestral a partir de los meses | Suma | Promedio |
| "Promedio anual" a partir de los promedios mensuales | Suma | Promedio |
| Promedio mensual y promedio de las series anuales entre años | Promedio | Promedio |

En las temperaturas, el valor anual es el promedio de los valores mensuales del año
y el "promedio anual" es el promedio de todos los años.

**TMAX y TMIN:** el valor mensual es el promedio de las temperaturas máximas (en `TMAX`) o
mínimas (en `TMIN`) diarias de ese mes. No es la temperatura máxima absoluta ni la mínima
absoluta del mes. Por eso las tablas y gráficos de estas variables muestran promedios mensuales
de las máximas o de las mínimas diarias, y lo mismo vale para el valor anual y el promedio anual.

Los valores sin datos se escriben en Excel como `#N/A` (valor de error nativo,
sin fórmulas).

## Pestaña "Resumen"

Es la **primera pestaña** de cada `Resumen_<VARIABLE>.xlsx` y da una vista global de la
disponibilidad de datos de todas las estaciones. Se arma con lo ya calculado (no se
vuelve a leer ninguna pestaña). De izquierda a derecha:

1. **Tabla de estaciones**: ID (`E1`, `E2`… = nombre de su pestaña), nombre, código,
   coordenadas UTM, altitud y periodo de registro (`mes/año - mes/año`).
2. **Días con dato por año**, agrupados por década, con escala de color
   (rojo = 0 días, amarillo = 183, verde = 366). En datos mensuales (caudal) esta tabla muestra
   los **meses con dato** (rojo = 0, amarillo = 6, verde = 12). Abajo, la misma tabla en **año hidrológico**.
3. **Meses con dato por año**, también por década, con semáforo y su misma versión
   en año hidrológico justo debajo. La celda queda vacía si no hay datos.
   La leyenda (al final) indica:
   - 🟢 12 meses: año completo
   - 🟡 ≥ 7 meses con información
   - 🔴 < 7 meses con información
   - vacío: sin información

Notas:
- Los años parten en `anio_inicio_resumen` (por defecto 1960, sección 1 del código);
  si alguna estación tiene datos anteriores, la tabla se extiende hacia atrás.
- El último año de las tablas lo define `anio_fin_resumen` (sección 1 del código, inicialmente **2026**).
  Solo fija hasta qué año se arman estas tablas; **no filtra datos**. Debe actualizarse a mano
  (2027, 2028…) cuando se agreguen datos más recientes. Si alguna estación tiene datos posteriores,
  la tabla se extiende sola. En año hidrológico cada columna se ubica bajo el año en que termina
  (1959/60 bajo 1960); con 2026 el último es 2026/27.
- Las tablas se ubican automáticamente según la cantidad de estaciones y años.

## Planilla de criterios

Junto a cada `Resumen_<VARIABLE>.xlsx` se genera `Criterios_<VARIABLE>.xlsx`
(por ejemplo, `Criterios_PP.xlsx`) con una pestaña por estación, igual a las de
Resumen (si una estación no aparece en Resumen, tampoco en Criterios). El
usuario la completa tras revisar los resultados y `Filtrado_DGA.R` la usa
(junto con `Inputs`) para generar el Resumen filtrado.

**Importante: el archivo no se sobrescribe.** Si `Criterios_PP.xlsx` ya existe,
el código lo deja tal cual para no perder lo que el usuario ya ingresó. Para
regenerarlo (por ejemplo, si cambian las estaciones o el formato) hay que
borrar el archivo y volver a ejecutar.

| Columna | Encabezado | Contenido |
|---|---|---|
| A, B | Año inicio / Año fin | Periodo de análisis (años calendario, inclusive). Vacío = toda la serie. |
| D | Dias minimos | Un número. Días con dato que debe tener un mes para ser válido; si tiene menos, se descartan todos sus datos. |
| E | Meses a aplicar | Números de mes (1-12), uno por fila, donde aplica "Dias minimos". Vacío = no se aplica el filtro. |
| F | Meses minimos para anual | Un número. Mínimo de meses válidos para calcular el valor anual; si no se alcanza, el anual queda `#N/A`. Vacío = sin mínimo (se ignoran los `#N/A`). |
| G | Meses obligatorios para anual | Números de mes (1-12), uno por fila, que deben tener valor para calcular el anual; si falta alguno, queda `#N/A`. Vacío = da lo mismo cuáles meses estén completos. |
| I | Fechas a eliminar | Fechas puntuales (dd/mm/yyyy), una por fila. |
| J, K | Rango: inicio / Rango: fin | Periodo a eliminar (inclusive). |
| L | Comentario | Motivo de la eliminación, para mantener la trazabilidad. |

**Datos mensuales (`Criterios_CAUDAL.xlsx`):** no tiene "Dias minimos" ni "Meses a aplicar"
(cada dato ya es un mes completo). Las demás columnas se corren a la izquierda: A y B (años),
D = Meses minimos para anual, E = Meses obligatorios para anual, G = Fechas a eliminar,
H e I = Rango inicio y fin, J = Comentario. En las fechas y rangos basta una fecha
cualquiera dentro del mes que se quiere eliminar.

Cómo completarla:

- Los datos de las columnas D a G son criterios de la estación: "Dias minimos"
  y "Meses minimos para anual" van en la fila 2; los meses, uno por fila hacia
  abajo.
- En I:L cada fila es una eliminación: una fecha puntual (I) o un rango (J y K),
  con su comentario en L.
- F y G pueden usarse juntas: el valor anual se calcula solo si se cumplen
  ambas condiciones. G puede quedar vacía sin problema.

Reglas para el código que use esta planilla:

1. **Orden del filtro:** primero se eliminan fechas puntuales y rangos, y
   después se cuentan los días del mes (si se eliminan 12 datos de un mes y
   quedan 18 días, el mes se descarta con un mínimo de 20).
2. Un dato eliminado queda como faltante (`#N/A`), no como 0.
3. Los criterios del valor anual (F y G) se aplican igual al año calendario y
   al hidrológico, sobre los meses que queden válidos tras el paso 1. En los semestres
   del año hidrológico solo se exigen los meses obligatorios que caen en el semestre y no
   se aplica el mínimo (detalle y ejemplo en la sección "Filtrado_DGA.R").
4. **Periodo de análisis y año hidrológico:** al indicar los años X e Y se
   entiende que se quiere analizar desde enero de X hasta diciembre de Y (año calendario).
   Como ENE-MAR de X pertenecen al año hidrológico anterior, el año hidrológico incluye los años
   completos que contienen ese periodo. Ejemplo con ABR-MAR: el periodo 1980-2026 es
   ENE 1980 - DIC 2026 en año calendario y 1979/80 - 2026/27 (ABR 1979 - MAR 2027) en año hidrológico.

## Supuestos de funcionamiento

### Serie diaria continua

En cada pestaña de estación, las columnas de la serie continua (columnas DO:DU en Procesamiento_DGA.R) contienen una serie diaria
continua desde la fecha mínima hasta la máxima de la serie original de D:F,
incluyendo las fechas sin valor. Los encabezados son FECHA, DIA, MES, YEAR,
Hydro YEAR, `<variable> diaria` (por ejemplo, Pp diaria) y Unidad.

- DIA, MES, YEAR y Hydro YEAR se calculan en R a partir de FECHA y se escriben
  como valores. Hydro YEAR sigue el mes inicial configurado en el script y usa el
  formato `1999/00`.
- La columna de la variable contiene una copia del valor original de la columna
  E. Cuando no existe un registro o su valor es `NA`, contiene `#N/A`; si falta
  el registro, la unidad queda vacía.
- Si existen fechas duplicadas en la serie original, se usa el primer registro.
- Al modificar las fechas o valores originales es necesario volver a ejecutar el
  script.

### Tabla de estadígrafos

A continuación de cada serie continua (una columna de separación) y antes del gráfico, la pestaña
tiene una tabla con encabezados "Estadígrafo", "Todos los datos", los 12 meses abreviados con 3 letras
(ENE ... DIC; en la tabla de año hidrológico parten por el mes de inicio, p. ej. ABR ... MAR) y "Unidad".
La columna "Todos los datos" calcula cada estadígrafo con toda la serie continua; cada columna de mes, solo con los
datos de ese mes (columna MES de la serie continua). Son los mismos valores que se dibujan en cada boxplot. Es la misma tabla en `Procesamiento_DGA.R`
(una, sobre la serie continua) y en `Filtrado_DGA.R` (una para la serie de año calendario y otra para la de año
hidrológico, ver más abajo). La unidad es la de la variable (mm, °C, m3/s); el N° de outliers va en "N°".

**Los valores son fórmulas de Excel** sobre la columna de valores de la serie continua (filas 2 a la última),
así se puede ver exactamente qué rango se usa. Los `#N/A` se ignoran. Los valores se calculan cuando se abre el
archivo en Excel; un programa que lea el archivo sin calcular (por ejemplo `openxlsx2` en R) verá las celdas vacías.

| Estadígrafo | Fórmula en "Todos los datos" (R = rango de valores) | Unidad |
|---|---|---|
| Desviación estándar | `AGGREGATE(7,6,R)` (muestral, n-1) | La de la variable |
| Mínimo local / Máximo local | `AGGREGATE(5,6,R)` / `AGGREGATE(4,6,R)` | La de la variable |
| Percentil 25 (Q1), Mediana (Q2), Percentil 75 (Q3) | `AGGREGATE(17,6,R,1)`, `2`, `3` (cuartil inclusivo, igual a `CUARTIL.INC`) | La de la variable |
| Promedio | `AGGREGATE(1,6,R)` | La de la variable |
| IQR | Q3 - Q1 | La de la variable |
| N° de outliers | `CONTAR.SI(R,"<"&Límite inferior)+CONTAR.SI(R,">"&Límite superior)` | N° |
| Límite Inferior / Límite Superior | Q1 - 1,5·IQR y Q3 + 1,5·IQR (criterio de Tukey) | La de la variable |

Columnas de cada mes (k = número del mes, M = rango de la columna MES): los cuartiles usan la forma matricial
`AGGREGATE(17,6,R/(M=k),q)`, el mínimo y el máximo `AGGREGATE(15,6,R/(M=k),1)` y `AGGREGATE(14,6,R/(M=k),1)`, el
promedio `PROMEDIO.SI.CONJUNTO(R,M,k,R,">-1E+300")`, la desviación estándar la fórmula matricial
`DESVEST(SI(M=k,SI(ESNUMERO(R),R)))` y los outliers `CONTAR.SI.CONJUNTO(M,k,R,"<"&Límite inferior)+CONTAR.SI.CONJUNTO(M,k,R,">"&Límite superior)`.
IQR y límites se calculan con las celdas de la misma columna. Si un mes no tiene datos, el resultado es `#N/A`.

`AGGREGATE` con la opción 6 ignora las celdas con error (`#N/A`); las funciones normales (`MIN`, `PROMEDIO`, etc.)
devolverían `#N/A`. Los estadígrafos 2 a 11 son los que se ven en un boxplot (ver "Cómo leer un boxplot"; caja = Q1 a Q3, línea = mediana,
bigotes y outliers según los límites), por eso la tabla tiene bordes, encabezado resaltado y formato numérico
(2 decimales, 3 en datos mensuales, entero en el N° de outliers).

#### Criterio especial para precipitación diaria

En precipitación diaria **todos los estadígrafos y boxplots se calculan solo con los días con lluvia (valor > 0)**;
los días en 0 y los `#N/A` se ignoran. Se agrega una nota bajo la tabla. Motivo: la mayoría de los días son 0, por lo que Q1,
la mediana y a menudo Q3 valen 0, el IQR es 0 y los límites coinciden con Q1 y Q3; con el criterio normal **todo día con lluvia
sería un outlier** y la tabla no serviría para detectar datos anómalos. Considerando solo los días lluviosos, el
IQR describe la dispersión de las lluvias y los outliers son realmente lluvias extremas.

Las fórmulas de "Todos los datos" cambian así (en las columnas de mes se agrega la condición `R>0` a las mismas fórmulas; se guardan como fórmulas de Excel; la desviación estándar es una fórmula matricial):
`AGGREGATE(15,6,R/(R>0),1)` (mínimo), `AGGREGATE(17,6,R/(R>0),k)` (cuartiles), `AGGREGATE(14,6,R/(R>0),1)` (máximo),
`PROMEDIO.SI(R,">0")`, `DESVEST(SI(ESNUMERO(R),SI(R>0,R)))` y
`CONTAR.SI.CONJUNTO(R,">0",R,"<"&Límite inferior)+CONTAR.SI(R,">"&Límite superior)`. En el código se activa con
`stats_solo_positivos = TRUE` en `config_variables` (hoy solo PP); las demás variables usan todos los datos.

### Boxplots

#### Cómo leer un boxplot

![Cómo leer un boxplot](docs/boxplot_lectura.png)

| Componente | Cómo se ve | Qué significa |
|---|---|---|
| **Mediana (Q2)** | Línea negra gruesa dentro de la caja | Valor central: la mitad de los datos está por debajo y la otra mitad por encima. |
| **Promedio** | Rombo blanco con borde negro (sin leyenda) | Media aritmética. Si queda sobre la mediana, hay valores altos que la arrastran (distribución sesgada hacia valores altos); si queda bajo, al revés. |
| **Caja** | Rectángulo celeste | Va de Q1 a Q3: contiene el 50 % central de los datos. |
| **Q1 (percentil 25)** | Borde inferior de la caja | El 25 % de los datos es menor o igual a este valor. |
| **Q3 (percentil 75)** | Borde superior de la caja | El 75 % de los datos es menor o igual a este valor. |
| **IQR** | Alto de la caja | Q3 − Q1: dispersión del 50 % central. |
| **Límites inferior y superior** | No se dibujan; están en la tabla | Q1 − 1,5·IQR y Q3 + 1,5·IQR. |
| **Bigotes** | Líneas que salen de la caja | Llegan al menor y mayor dato que **está dentro de los límites** (no necesariamente hasta el límite). |
| **Outliers** | Puntos individuales | Datos fuera de los límites (muy altos o muy bajos). Se cuentan en "N° de outliers". |

Cómo interpretarlo: una caja alta indica mucha variabilidad; una mediana pegada a un borde de la caja indica asimetría;
bigotes largos hacia un lado indican cola larga hacia ese lado; muchos outliers hacia arriba (típico en caudales y
precipitación) indican eventos extremos. Un outlier no es necesariamente un error: es un dato inusual que conviene revisar
en el gráfico de la serie y, si corresponde, eliminar en `Criterios_<VARIABLE>.xlsx`.

Cada figura tiene dos paneles: **izquierda**, "Todos los datos" (la misma columna de la tabla de estadígrafos) y
**derecha**, un boxplot por mes (las demás columnas de la tabla). Ambos comparten el eje vertical.

#### Archivos generados

Cada ejecución guarda además un boxplot (PNG) por estación, generado con `ggplot2` (nueva dependencia:
`install.packages("ggplot2")`; si está instalado `ragg` se usa para guardar las imágenes). Cada figura tiene dos
paneles con el mismo eje vertical: **a la izquierda** un boxplot con todos los datos de la estación y **a la derecha** un
boxplot por cada mes. El título es el **nombre de la estación** (no su ID) y el eje vertical indica la variable
(por ejemplo "Precipitación diaria (mm)", "Caudal mensual (m3/s)"). Los bigotes llegan a 1,5·IQR, igual que la tabla de
estadígrafos, y en PP solo se grafican los valores > 0 (se indica en la figura). Los datos son los de la serie continua.

- `Procesamiento_DGA.R`: carpeta `Outputs\<VARIABLE>\Boxplots` (junto a `Criterios_<VARIABLE>.xlsx` y `Resumen_<VARIABLE>.xlsx`),
  con archivos `E1.png`, `E2.png`, `E12.png`, etc. (ID de la estación). Meses de ENE a DIC.
- `Filtrado_DGA.R`: carpeta `Outputs_Filtrado\<VARIABLE>\Boxplots` (junto a `Resumen_<VARIABLE>_Filtrado.xlsx`), con
  **`E1_C.png` = año calendario** (meses ENE-DIC) y **`E1_H.png` = año hidrológico** (meses desde el mes de inicio, ABR-MAR).
  La `_C` usa la serie continua de año calendario y la `_H` la de año hidrológico.
- Los boxplots se sobrescriben en cada ejecución; se crean solo para las variables de `variables_a_procesar`.
### Rango de años de las tablas de conteo

Las tablas "Cantidad de registros por mes" y "Cantidad de meses con información" (año calendario e hidrológico) se construyen a partir de la serie diaria de cada estación.

**Cómo se define el vector de años:**

- Se consideran solo las fechas con un valor **distinto de `NA`**. Las celdas vacías en la planilla de entrada se leen como `NA`, por lo que se tratan igual.
- El vector de años va desde el **primer** hasta el **último** año con al menos un valor, es decir, `seq(min(anios), max(anios))`.
- El vector es **continuo**: incluye los años intermedios sin registros, que aparecen con `0` en todos los meses de la tabla de conteo y con `0` en la cantidad de meses con información.
- Ambas tablas usan el mismo vector de años, por lo que tienen la misma cantidad de filas.

**Ejemplo:** si la planilla de una estación tiene fechas desde 1980 hasta 2020, pero:

- En 1980 y 1981 la precipitación está vacía (`NA`).
- Los primeros valores reales aparecen en 1982.
- Los últimos valores reales terminan en 2018, y 2019-2020 vienen vacíos.

Las tablas se construyen desde **1982 hasta 2018**.

**Consideraciones:**

- Si la planilla de entrada solo trae filas cuando hay dato, el rango de años coincide con el período completo de las fechas de la planilla.
- Los años del inicio o del final de la serie que solo tengan valores vacíos no aparecen en las tablas.
- Si una estación no tiene ningún valor válido, el código se detiene con el mensaje "La serie no tiene valores validos."

## Filtrado_DGA.R

Lee `Outputs\<VARIABLE>\Criterios_<VARIABLE>.xlsx` y escribe en
`Outputs_Filtrado\<VARIABLE>\Resumen_<VARIABLE>_Filtrado.xlsx` (no genera Criterios). Igual que
Procesamiento, solo procesa las variables de su vector `variables_a_procesar`.

- Orden del filtro por estación: (1) fechas y rangos eliminados pasan a `#N/A`; (2) en datos
  diarios, se descartan los meses de "Meses a aplicar" con menos días con dato que "Dias
  minimos"; (3) se recorta al periodo Año inicio - Año fin; (4) se aplican los criterios anuales.
- **Periodo:** hay dos periodos, y cada tabla es consistente con el vector que le corresponde.
  - *Año calendario* (y hoja Resumen): de enero del año inicial a diciembre del final. Con 1980-2026:
    ENE 1980 - DIC 2026. Es el vector "filtrado" que sigue a la tabla de información de la estación.
  - *Año hidrológico*: años hidrológicos completos que contienen ese periodo. Con 1980-2026 y
    ABR-MAR: ABR 1979 - MAR 2027 (1979/80 a 2026/27), porque ENE-MAR 1980 pertenecen al 1979/80
    y ABR-DIC 2026 al 2026/27. Los datos se recortan a este rango (no antes de ABR 1979 ni después de MAR 2027).
  - *Segundo vector filtrado*: en cada pestaña, a continuación del vector filtrado del año calendario
    (separado por una columna vacía) se agrega el vector filtrado del periodo del año hidrológico,
    justo antes de las tablas de "Cantidad de registros por mes - Año calendario". Las tablas de año
    hidrológico se calculan a partir de este vector, así no hay confusiones.
  - *Vectores continuos* (antes de los gráficos diarios o mensuales): el hidrológico cubre el periodo, desde el
    primer día del primer año hidrológico hasta el último día del último (ej. 01/04/1979 - 31/03/2027),
    con `#N/A` donde no hay datos (al inicio, al final o en el medio).
  - *Dos vectores continuos* (cada uno seguido de su tabla de estadígrafos, con "Todos los datos" y los 12 meses; el de año hidrológico parte en el mes de inicio, ABR-MAR). El **gráfico de la serie completa es uno solo**, el de año hidrológico (la serie más extensa), y va después de la segunda tabla:
    1. **Año calendario**: de enero del primer año a diciembre del último (ej. 01/01/1980 - 31/12/2026),
       con columnas FECHA, DIA, MES, YEAR (sin "Hydro YEAR").
    2. **Año hidrológico**: ABR 1979 - MAR 2027 (ejemplo anterior), con columnas FECHA, DIA, MES, Hydro YEAR (sin "YEAR").
    Ambos se rellenan con `#N/A`. Con años vacíos, el calendario va de enero del primer año con dato a diciembre del último.
  - Años vacíos = toda la serie; el vector continuo parte entonces del inicio del año hidrológico del
    primer dato y termina al final del año hidrológico del último dato.
  - Los valores anuales que necesiten meses sin datos se calculan con los meses disponibles, salvo
    que los criterios anuales lo impidan.
- **Criterios anuales** ("Meses minimos" y "Meses obligatorios"): valen igual para el año
  calendario y el hidrológico. Si no se cumplen, el valor anual queda `#N/A` y el promedio
  anual lo ignora. En el año hidrológico se calculan tres valores (año completo, semestre 1 y
  semestre 2) y cada uno se evalúa por separado:
  - **Año completo:** se aplican ambos criterios (mínimo de meses y meses obligatorios).
  - **Semestres:** solo se exigen los meses obligatorios que caen dentro de ese semestre. El
    mínimo de meses **no** se aplica a los semestres.
  - Los semestres no dependen del año completo: un semestre con todos sus meses obligatorios
    tiene valor aunque el año completo quede en `#N/A`.
  - Ejemplo (ABR-MAR) con mínimo = 10 y obligatorio = mes 12: el año completo exige 10 meses
    con dato y diciembre; ABR-SEP se calcula siempre (diciembre no está en él); OCT-MAR solo
    se calcula si hay dato en diciembre.
- **Datos mensuales (caudal):** una fecha o rango eliminado descarta los meses completos que toca.
- Estación sin criterios (o sin pestaña en Criterios): se procesa sin filtro. Si falta el archivo
  `Criterios_<VARIABLE>.xlsx`, esa variable se omite con una advertencia.
- Los boxplots se guardan en `Outputs_Filtrado\<VARIABLE>\Boxplots` como `E1_C.png` (año calendario) y `E1_H.png`
  (año hidrológico); ver "Boxplots".
- Por estación se informa en consola cuántos datos se eliminaron y cuántos meses se descartaron.
