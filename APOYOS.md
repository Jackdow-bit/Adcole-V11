# ENGICOM | GODZILLA · Revisión de Apoyos

[Descargar muestra sintética](examples/Engicom_Acumulado.xlsx). Conservar el nombre y abrir **Dashboard Apoyos**. Los datos son de prueba y no acreditan capacidad de producción.

## Diagnóstico inicial del PR #1

La base `7a5b686` ya producía siete hojas de datos y resumen, cuatro paneles con tabla y gráfica dinámicas, cuatro cachés y 23 segmentadores (5 + 6 + 6 + 6). El orden físico estaba en el generador. Faltaban la separación visual entre rechazo y desviación, FTQ local, comparación de capacidades y puntos de alarma en el perfil. La gráfica inicial resumía por pieza y posición mediante promedio, máximo superior y mínimo inferior. La selección de características por columnas separaba las series.

La vista Acumulado de Streamlit añade automáticamente Daily Quality Report y conserva 12 hojas. La muestra sin informe diario conserva 11. No se tocaron los otros tres paneles, el parser, SQLite, la reanudación de cargas, las descargas ni la recuperación del libro base ante memoria insuficiente o fallo de integración. No se encontró un flujo independiente de copia y restauración de SQLite en esta rama. Se usaron las dos referencias visuales y el XLSX versionado. No había otro prototipo XLSX disponible en los adjuntos del entorno.

## Lectura del panel

- Las tarjetas y la clasificación de Ppk son el corte de **Apoyos** al exportar. Para comparar una línea completa se exporta su ámbito desde Streamlit. Las cifras son celdas editables y las barras apuntan a la tabla del panel. Una nueva carga requiere regenerar el libro. Los segmentadores no recalculan el FTQ ni la capacidad del lote.
- Cada pieza con lectura numérica o marca se cuenta una vez. Basta un resultado Nok derivado de `#` en Apoyos para contarla como NOK local. FTQ = piezas sin marca / piezas con lectura o marca. El resumen general puede incluir rechazos de otras familias. Los registros sin número ni marca se excluyen. Un # sin número conserva el rechazo y cuenta en el total oficial. Solo se usan números para el perfil, los límites y los índices. El rojo corresponde a un valor estrictamente fuera de un límite disponible. La igualdad está dentro.
- El perfil usa la primera característica visible de Control1 y los límites locales por punto en mm. Eje de lectura por pieza, desde Aux:G, 1:A L, 1:A R, 2:C, 3:D, 4:E hasta 5:B. Las fórmulas auxiliares AA y AB generan los puntos rojos y etiquetas. Los rangos locales usan INDEX. La distribución en ocho intervalos y el desglose por apoyo siguen la misma columna de mediciones. Para consultar varias características, ver las series separadas de la gráfica dinámica inferior. Resultado filtra también la distribución y el desglose.
- Pp y Ppk usan lecturas OK y NOK agrupadas por característica, área y par exacto de límites. Las características del catálogo de Apoyos están en mm. El origen carece de columna independiente de unidad. Runout aparece dos veces por sus límites de 0,03 y 0,05. Se mantiene la definición del backend con desviación muestral s (n−1), calculada aquí con statistics.stdev. Pp = (LSE−LIE)/(6s). Ppk es la menor distancia firmada de la media a los límites disponibles dividida entre 3s. Con un solo límite se informa únicamente Ppk. Sin límites, con n menor de dos o con s cero se muestra N/D. La comparación con 1,33 usa el valor sin redondear. Es descriptiva, sin prueba de estabilidad.
- La vista principal muestra los ocho grupos del catálogo actual, ordenados por Ppk descendente. Si aparecen más, el resto se lista desde AD55. Los auxiliares se dimensionan para las piezas y apoyos exportados. Al agregar piezas directamente en Excel es necesario regenerar para ampliar esos rangos. La tabla dinámica presupone una lectura por pieza, apoyo y característica, con especificación única para esa clave, como en el parser actual. No usar revisiones de dibujo o unidades distintas bajo una misma clave. No se implementó un mapa de calor independiente.
- La muestra tiene 15 piezas, 570 mediciones de apoyos, cinco piezas NOK, cinco mediciones NOK y FTQ de 66,67 %. Hay 15 diámetros fuera sin marca y cinco lecturas de Roundness con marca dentro del límite. Las cuatro familias suman 5.970 registros. No usar esta muestra para producción.

## Rendimiento

Una ejecución por tamaño y versión con Python 3.12, SQLite en disco y dos CPU de cuota. Se cronometró export_excel sin el diario, como en [INDUSTRIAL.md](INDUSTRIAL.md). RSS incluye la preparación. Para la base se desactivó daily_report en una copia temporal del benchmark. Las cifras históricas son de otro entorno y tuvieron competencia de CPU.

| Piezas | Registros | INDUSTRIAL s / MiB | Base local s / MiB | Apoyos s / MiB | Bytes base → nuevos |
|---:|---:|---:|---:|---:|---:|
| 15 | 5.970 | 2,40 / 160,0 | 1,59 / 141,5 | 1,67 / 142,3 | 446.850 → 459.684 |
| 60 | 23.880 | 8,48 / 171,4 | 5,88 / 152,8 | 6,19 / 153,0 | 1.596.814 → 1.631.468 |
| 500 | 199.000 | 148,39 / 234,9 | 49,27 / 216,6 | 49,13 / 217,0 | 12.787.077 → 13.067.610 |

En los lotes pequeños se observó un coste adicional de 0,08 y 0,31 s (aproximadamente 5 %). En 500 piezas la diferencia fue de −0,14 s y +0,4 MiB. Una ejecución no permite distinguir variación normal y regresión sostenida. No se repitieron 1.000 ni 2.500 piezas ni se midió el tiempo de recálculo de Excel.

## Verificación reproducible

Desde la raíz con requirements.txt instalado, en Linux.

```bash
set -e
out=$(mktemp -d)
python test_supports.py
python -c 'import test_excel as t; t.test_export(); t.test_pdf()'
python test_industrial.py
python test_streamlit_export.py
python bench_industrial.py 15 "$out/diario/15"
python test_industrial.py "$out/diario/15"
python -c 'from test_daily_quality_report import test_directional_defects; test_directional_defects()'
for n in 15 60 500; do
    python bench_industrial.py "$n" "$out/$n" --without-daily
    python -c 'from test_industrial import verify; import sys; verify(sys.argv[1], range(1, int(sys.argv[2])+1))' "$out/$n/Engicom_Acumulado.xlsx" "$n"
done
```

La excepción forced comprueba la recuperación ante error. La prueba de 11 hojas invoca verify directamente porque el comando con carpeta también exige el diario. Se comprueban los registros, conexiones, cachés, series, orden físico, marcas y cálculos iniciales. Streamlit AppTest usa la ruta de Acumulado con y sin presupuesto para dashboards. No guardar con openpyxl, que pierde extensiones.

**Pendiente en Excel de escritorio.** Comprobar apertura sin reparación, los 23 controles, orden tras actualizar, tamaños y recálculo al guardar y reabrir. Seleccionar Diametro y pieza 1 para ver el rojo de Aux:G en 0,0156 frente a 0,013. Cambiar a Roundness y resultado Nok para verificar el caso inverso. Revisar ambos límites de Runout, selección múltiple, filtros sin coincidencias y restauración del lote. La inspección OOXML no ejecuta Excel.

## Resultado de la revisión

Pasaron los controles de 15, 60 y 500 piezas (5.970, 23.880 y 199.000 registros), con los 23 segmentadores en cada archivo. AppTest devolvió 12 hojas con presupuesto suficiente, 8 con aviso al limitar a 1 MiB y 8 sin aviso al desactivar los paneles. También pasaron las pruebas de PDF, duplicados, incremento, reporte diario y recuperación. Los XML específicos de los tres paneles restantes coincidieron con la base de 15 piezas. Tras ajustar el caso de marca sin número, se repitieron test_supports y verify sobre la muestra de 15 piezas (1,66 s, 141,6 MiB y 459.682 bytes). No se ejecutó Excel de escritorio.


## Ajuste del reporte revisado el 18-dic-2026

Se conserva la distribución aprobada: un perfil grande a la izquierda, histograma y Ppk a la derecha, y concentrado inferior. El perfil de Apoyos es una gráfica nativa de Excel alimentada por la tabla dinámica Control1 (sin segunda gráfica duplicada). Los rangos definidos locales y auxiliares de AA:AK permiten recalcular los puntos rojos al cambiar un segmentador; no se fijan colores por índice de punto en un PivotChart. Las otras tres gráficas principales siguen siendo PivotCharts. Seleccionar una sola característica para interpretar correctamente el perfil y su histograma; la advertencia identifica la selección múltiple.

La gráfica Ppk apunta a AD15:AD22 (valores), AB15:AB22 (etiquetas) y AC15:AC22 (meta 1,33), todos fuera de la superficie visual. Mantiene la capacidad descriptiva del lote y límites originales. El histograma incluye los límites comunes disponibles en su dominio, con líneas verticales discontinuas; si los límites varían entre posiciones o faltan, no se dibuja una línea engañosa. Su frecuencia y estadísticas corresponden a la primera característica visible.

Los concentrados de Apoyos y Levas usan exclusivamente el resultado Nok de la fuente, no una comparación con el dibujo. Se conservan cuatro cachés y 23 segmentadores; se incorporan dos tablas dinámicas auxiliares ocultas (`Rechazos1`/`Rechazos2`) con el mismo caché de cada familia y los mismos segmentadores. Por eso el número total de tablas dinámicas es seis, aunque solo hay cuatro paneles. Los conteos visibles usan GETPIVOTDATA y formato condicional; se listan siete apoyos en orden físico y 16 levas en una fila. La prevalencia se expresa como posiciones físicas afectadas / posiciones físicas totales de la familia; se identifica también el total oficial del lote (no filtrado).

Validación automatizada: muestra industrial sintética de 15 piezas / 5.970 mediciones, comprobación independiente de Ppk, perfil rojo, histograma, conteo NOK positivo, generación incremental global y por línea, y lectura OOXML/openpyxl sin guardar. Pendiente la validación interactiva en Excel de escritorio: abrir sin reparación, probar cambio de característica, selección múltiple, filtro Resultado, selección de piezas, línea, posición y restauración de los filtros; verificar visualmente las líneas verticales y la recoloración de los concentrados, guardar y reabrir. No se ha ejecutado Streamlit en este entorno y las funciones de visualización Plotly no son parte de estas pruebas.

## Rediseño visual del 21-dic-2026 — referencia ejecutiva del usuario

Se conserva el generador nativo; el lienzo A:X de Apoyos utiliza encabezado de
marca, cinco segmentadores en la parte superior (Línea primero), seis KPI del
lote claramente identificados, perfil de 2/3 del ancho, histograma de 16 bins,
y tres bloques inferiores: desviación superior/inferior, Ppk descendente y
concentración de NOK con tabla de variación por apoyo. Las gráficas tienen
fondo oscuro, texto claro y marcadores rojos para valores fuera de dibujo.
El Ppk colorea las barras por los cortes 1.33, 1.66 y 3.00; conserva la meta
1.33 y abrevia nombres largos para evitar truncarlos (RO = Runout).

La gráfica de desviación cuenta la selección del perfil (medición > LSE o
medición < LIE), no los rechazos oficiales. El concentrado mantiene el conteo
GETPIVOTDATA de NOK según #. Los KPI y Ppk representan el lote exportado, no
los segmentadores. Para Ppk por línea, exportar Línea 1 o Línea 2 por separado.
No se cambia cálculo de capacidad, parser, límites ni fuente; no se modifica
el flujo Streamlit. El rediseño de las otras familias espera aprobación visual.

Pruebas de aceptación: test_supports, test_industrial, test_excel y archivo
sintético de 30 piezas / 11,940 registros, con cuatro cachés, seis tablas
dinámicas y 23 segmentadores existentes. Verificar en Excel de escritorio
que la nueva versión abra sin reparación y que el recálculo durante filtros
mantenga perfil, histograma, desviación y concentrado. La vista auxiliar de
renderizado no ejecuta los segmentadores ni las líneas scatter secundarias.

### Revisión puntual del encabezado — 21-dic-2026

Se rediseñaron exclusivamente las filas 1–2 del dashboard Apoyos conforme a
la referencia visual: azul marino, texto blanco, subtítulo dorado
«ANÁLISIS DIMENSIONAL», metadato de generación del reporte Adcole en hora local
America/Monterrey y tres formas diagonales DrawingML editables (bandas con
degradado y acento dorado). La fecha es la de exportación, no la fecha de
medición. El lienzo y las posiciones de los segmentadores y gráficas se
mantienen; se incrementó únicamente la altura de la fila 2. Se confirmó por
comparación de las partes XML que los datos, las gráficas, los cachés y los
23 segmentadores no cambiaron. Pendiente comprobar las formas y el texto
en Excel de escritorio; el renderizador auxiliar no dibuja esas geometrías.

### Encabezado gráfico — revisión visual
Por solicitud del usuario, únicamente las dos filas de encabezado de Apoyos
se cubren con una imagen de alta resolución (3072 × 182 px) que incluye la
identidad gráfica, el título, el acento diagonal y una ilustración de árbol
de levas basada en la fotografía proporcionada (no es un plano técnico).
Se superpone un único cuadro de texto nativo de Excel con fecha y hora real
de exportación (America/Monterrey). Se conserva el texto original en las
celdas debajo del encabezado y no se mueven los segmentadores ni las gráficas.
El jpg va incluido en el repositorio; no se requiere generar imágenes en
cada exportación. Validar en Excel de escritorio la superposición y el
escalado del cuadro de fecha. El resto de las hojas no cambia.

### Refinamiento del encabezado gráfico
Tras la revisión visual en Excel, se elimina la leyenda «01 / APOYOS · mm»
del encabezado y de sus celdas subyacentes. Se incorpora una ilustración
de árbol de levas en perspectiva de tres cuartos y se refina la iluminación
y el degradado de la línea diagonal. Los tres textos secundarios usan Arial
11 pt normal y color azul grisáceo C6D7E6; la fecha se alinea con el reporte
Adcole y sigue siendo un cuadro nativo, actualizado en cada exportación.
Se conserva el tamaño A1:X2. En el archivo sintético, las filas 3 en adelante,
todas las gráficas y los 23 segmentadores son idénticos a la revisión anterior.

### Integración fotográfica del camshaft real
Se reemplaza la ilustración sintética por una composición de la fotografía
original del usuario, con rotación de la escena, encuadre del segundo
árbol de levas, gradación cromática azul y desvanecido de bordes. No se
generan ni alteran los detalles dimensionales de la pieza fotografiada.
El repositorio contiene exclusivamente el banner final; no la fotografía
original del área de producción. Se preserva la tipografía y el cuadro nativo
de la fecha, así como todas las celdas de análisis y dibujos posteriores.

### Revisión de integración de estudio
La prueba de la fotografía original en Excel reveló una resolución y
una integración visual insuficientes. Se sustituye exclusivamente la imagen
de encabezado por una ilustración de estudio inspirada en el camshaft de
referencia, con iluminación lateral, reflejos y sombras sobre un fondo
navy continuo. El fundido se aplica a la escena completa, no a una silueta
recortada. No es una reproducción dimensional certificada de la pieza.
La estructura A1:X2, la fecha nativa y las métricas no se modifican.

### Referencia frontal de tres cuartos — integración de estudio
Se sustituye solo la imagen del encabezado por una escena de estudio basada
en la nueva fotografía de referencia: extremo frontal perforado, hombros
escalonados y perfiles excéntricos de levas. El acero tiene reflejos blancos
y azules con un acento cálido; la iluminación y el fondo se funden de forma
continua con el degradado del encabezado. Es una ilustración, no un modelo
dimensional de ingeniería. El cuadro de fecha y el resto del dashboard
conservan sus posiciones y formatos.

### Segmentadores nativos — estilo navy/cian (encabezado congelado)
Se conserva íntegramente el JPG aprobado y las filas 1–2. Se compacta
la zona de filtros de 88 a 72 puntos de alto; los cinco controles conservan
sus conexiones y selección inicial. Las columnas de botones son 2 para
Línea, 2 para Característica, 4 para Pieza, 3 para Apoyo y 2 para Resultado.
Se agrega un estilo nativo de segmentadores personalizado, EngicomGodzillaNavy,
con fondo navy, bordes azul acero, selección cian y ocho estados de botones;
se especifican Arial, negrita y tamaños 10–11 pt mediante DXF, sujeto al
renderizado de Excel. Se preservan selección múltiple, desplazamiento y
borrado de filtros. No se simula una lista desplegable ni se incorporan macros:
los segmentadores nativos no admiten dicho modo. No se cambian las otras
tres hojas de dashboard, fórmulas, gráficos ni cachés. Pendiente validación
visual e interacción en Excel de escritorio.

### Revisión de selección — turquesa aprobado
En Excel de escritorio el estilo anterior filtraba correctamente, pero los
elementos activos e inactivos no se diferenciaban visualmente. La revisión
adopta RGB(16,199,239) / #10C7EF exacto para selección con datos, azul acero
#365D78 para elementos disponibles no seleccionados, texto oscuro sobre
turquesa y blanco sobre azul acero. Se usa fondo #142D43 y borde #6388A5.
Se amplían los botones de Línea y Resultado a 30 pt, y los de los demás
segmentadores a 17 pt, dentro del mismo espacio A3:X10.
La colección x14:dxfs se emite antes de x14:slicerStyles, con prefijo x14
explícito y relleno diferencial de fondo (bgColor) sin patrón solid de celda.
Esta corrección sigue la convención de serialización documentada por EPPlus.
Se valida automáticamente el valor exacto del RGB, orden de extensiones,
estados y conexiones. Es necesario comprobar el contraste y la interacción
en Excel de escritorio para confirmar la corrección visual; las otras
hojas, encabezado, gráficos, cálculos y cachés permanecen intactos.
