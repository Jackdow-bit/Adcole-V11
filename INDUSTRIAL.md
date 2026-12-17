# PR #1 · Validación industrial del exportador

**Estado** — Pruebas de generación y de contenido OOXML. Falta ejecutar la prueba interactiva en Microsoft Excel. La rama de trabajo es `feature/excel-native-pivot-dashboards` y el punto de partida fue `ee690d5`.

[Descargar el libro sintético](examples/Engicom_Acumulado.xlsx) · [Preparar otra aplicación en Streamlit](STREAMLIT_PR1.md)

## Datos y alcance

Se contó el detalle del archivo de referencia por familia. El generador usa las características y las especificaciones de `engicom_core.py` y alterna Línea 1 y Línea 2. Los valores son sintéticos y deterministas. No reproducen una distribución de proceso ni justifican decisiones de capacidad.

| Familia | Composición | Por pieza | Muestra de 15 | Lote de 2.500 |
|---|---|---:|---:|---:|
| Apoyos | Aux:G, 1:A L, 1:A R, 2:C, 3:D, 4:E y 5:B, con 4, 5, 2, 7, 7, 7 y 6 características respectivamente | 38 | 570 | 95.000 |
| Levas | 16 levas × 10 características | 160 | 2.400 | 400.000 |
| Chatter Levas | 16 levas × Base Circle y Lift Area × 5 regiones FFT | 160 | 2.400 | 400.000 |
| Chatter Apoyos | 5 apoyos × 8 regiones FFT | 40 | 600 | 100.000 |
| **Total contabilizado** | | **398** | **5.970** | **995.000** |

Las filas repetidas en Nok y la vista derivada Chatter Journal Ford se excluyen del total. Los dos PDF de prueba pasan por el parser, incluida la generación auxiliar Ford. Los ensayos de volumen llenan SQLite directamente con las cuatro familias contabilizadas.

## Rendimiento

| Piezas | Registros | Exportación (s) | RSS máximo (MiB) | Archivo (bytes) |
|---:|---:|---:|---:|---:|
| 15 | 5.970 | 2,40 | 160,0 | 443.961 |
| 60 | 23.880 | 8,48 | 171,4 | 1.593.439 |
| 500 | 199.000 | 148,39 | 234,9 | 12.780.670 |
| 1.000 | 398.000 | 277,64 | 304,9 | 25.486.679 |
| 2.500 | 995.000 | 597,13 | 511,9 | 63.612.850 |

Una ejecución por tamaño en procesos Python 3.12.14 independientes, con SQLite en disco. El tiempo de pared abarca `export_excel` hasta devolver los bytes, incluidos cálculos, las siete hojas, las cuatro cachés y los dashboards. Excluye generar las entradas, leer PDF, guardar la descarga en disco y verificarla. RSS máximo del proceso Linux completo, incluida la preparación. El entorno tenía dos CPU de cuota y 8 GiB de memoria. Se solaparon procesos y verificaciones, por lo que hubo competencia por CPU. Estas cifras no son garantías de latencia en Community Cloud.

## Comprobaciones automáticas

Los cinco lotes pasaron. Se compararon 1.621.850 registros de detalle y sus cuatro cachés por libro. Los 23 controles de cada libro pasaron la prueba de conexión exclusiva. Se comprobaron también las etiquetas de los dos niveles del eje en cada serie. El resultado se limita al contenido generado antes de que Excel lo abra.

- Se decodifican índices y valores de las cuatro cachés. Se contrastan en secuencia las doce columnas con el XML de detalle y las entradas deterministas. Se verifican los conteos, el rango de las tablas, la identidad de pieza y la ausencia de duplicados por familia, pieza, punto, característica y área.
- Cada uno de los 23 controles debe tener su propia caché, una sola tabla dinámica de destino, el identificador de su hoja y el identificador extendido de su caché de datos. Se siguen las relaciones del libro, hojas, tablas dinámicas, dibujos y gráficos. Se cotejan índices, selecciones iniciales y los tres conjuntos de valores de cada gráfica.
- Característica y, donde corresponde, Área son dimensiones de columna junto a los valores. Una selección múltiple conserva grupos distintos. El promedio, máximo y mínimo operan dentro de cada grupo. Si una fuente futura aporta varias lecturas o revisiones de tolerancia para la **misma** clave completa, esas funciones todavía pueden resumirlas. Ninguna clave se repitió en estos lotes.
- Las levas numéricas se exportan como números. Las tablas dinámicas y las listas generadas mantienen el orden de pieza y de leva de 1 a 16. Para los apoyos se sigue el orden físico de la referencia, con Aux:G primero y los dos lados de A diferenciados. La visualización que Excel decida tras actualizar necesita prueba manual.
- Se incluyen lecturas fuera de tolerancia sin marca y lecturas dentro de tolerancia con `#`. Se comprueba la clasificación del parser, la hoja Nok y las cachés. Se reabrió SQLite entre cargas de dos PDF completos y se volvió a presentar el primer archivo. Se aceptó uno nuevo y se omitió el duplicado. Se comprobaron los cambios de ámbito y el aumento de dos a cuatro piezas en una segunda prueba.
- En la muestra de 15 piezas se validaron con XSD ECMA-376 Transitional los 18 componentes de libro, estilos, hojas nuevas, PivotTables, definiciones y registros, y las cuatro gráficas. La extensión de segmentadores de Microsoft no está cubierta por ese esquema.

## Memoria y respaldo

Se reutilizan celdas formateadas dentro de cada hoja de escritura secuencial. Un índice de SQLite por pieza acelera la búsqueda de rechazos. La sesión libera su referencia a la exportación anterior al solicitar otra. Las cachés se escriben secuencialmente, pero los bytes del libro, los diccionarios de valores y los árboles XML de las vistas iniciales aún consumen memoria.

Después de generar el libro base se compara una reserva estimada de 64 MiB + cuatro veces el tamaño base + 160 KiB por pieza con el margen del cgroup v2, descontando la caché de archivos inactiva. Si existe `ENGICOM_DASHBOARD_MIB`, también se aplica ese tope al presupuesto adicional. Sin información del contenedor ni tope se intenta la integración. La estimación es preventiva. No garantiza que el sistema pueda completar la exportación base, sobrevivir a un cierre por falta de memoria o atender muchas descargas simultáneas.

Streamlit 1.68.0 AppTest, con las 15 piezas en SQLite, verificó tres rutas. Con presupuesto adicional de 1.024 MiB obtuvo once hojas. Con 1 MiB obtuvo siete y el aviso. Desactivando los dashboards obtuvo siete sin aviso. También se forzó un error de integración. No se provocó una terminación por OOM ni se midió una instancia alojada. Para un servidor pequeño, reducir el lote, seleccionar una línea o desactivar los dashboards.

## Prueba manual en Excel de escritorio

1. Abrir el archivo conservando el nombre. Registrar versión y plataforma. Rechazar el resultado si Excel repara contenido o muestra vínculos externos inesperados. Confirmar once hojas, cinco segmentadores en Apoyos y seis en cada tablero restante.
2. Verificar 15 piezas, 8 de Línea 1 y 7 de Línea 2, 5 piezas NOK y 20 mediciones NOK. Para la pieza 1 en Aux:G, Diametro de 0,0156 es OK con máximo 0,013. Roundness de 0,00985487 es NOK aun con máximo 0,012. Comparar con el valor completo de la celda.
3. Elegir Runout en Apoyos. El límite superior es 0,05 para Aux:G y 0,03 para 1:A L. Seleccionar a la vez otra característica y comprobar que quedan series separadas. En Chatter Levas, pieza 1, leva 1 y región 1, comprobar 0,00004461 en Base Circle y 0,00027871 en Lift Area. Seleccionar ambas y verificar que no se promedian entre sí.
4. Probar los 23 controles de uno en uno, limpiar filtros y comprobar que las otras hojas no cambian. Verificar el paso de 9 a 10, los ejes jerárquicos, los marcadores y las líneas azul, roja y amarilla oscura.
5. En una copia, añadir una fila de prueba con un identificador nuevo a cada tabla estructurada. Pulsar **Actualizar todo**, guardar y reabrir. Confirmar que cada tablero incorpora solo sus filas nuevas. La actualización de Excel no vuelve a ejecutar el parser ni los cálculos Python.
6. Verificar también los lotes grandes. Con 2.500 piezas una vista de 16 levas tiene 40.000 puntos por serie. Comprobar los límites y la legibilidad en la versión instalada, además del comportamiento al filtrar por pieza o línea.

## Reproducción local

Desde la raíz de la rama en Linux, con `requirements.txt` instalado y espacio temporal disponible. Las carpetas de salida deben ser independientes de cualquier informe de producción.

```bash
set -e
out=$(mktemp -d)
for n in 15 60 500 1000 2500; do
    python bench_industrial.py "$n" "$out/$n"
    python test_industrial.py "$out/$n"
done
python test_industrial.py
python test_streamlit_export.py
python -c 'import test_excel as t; t.test_export(); t.test_pdf()'
```

La excepción `forced` del último comando es intencional. No guardar el libro con openpyxl, que descarta extensiones de segmentadores.
