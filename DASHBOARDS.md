# Dashboards de Excel

[Revisión ejecutiva de Apoyos y pruebas del PR #1](APOYOS.md)

**Fase 2** — Consultar [resultados industriales y protocolo de validación](INDUSTRIAL.md) y [despliegue temporal](STREAMLIT_PR1.md). Las cifras de ocho mediciones por pieza de esta página son históricas.

En Exportar, «Incluir dashboards dinámicos de Excel» activa las cuatro hojas. Si la integración lanza una excepción, se conserva el XLSX original y se muestra un aviso. Desmarcar la casilla permite obtenerlo también si el problema aparece solo al abrir Excel.

[Libro de prueba](examples/Engicom_Acumulado.xlsx) con 15 piezas sintéticas, 5.970 mediciones, dos líneas, 16 levas y dos áreas de chatter de levas. Conservar el nombre al descargar para comprobar la referencia de PivotChart.

## Implementación

La referencia tenía tres PivotTables, tres PivotCharts, tres cachés, cuatro segmentadores y una hoja Resumen REG 5. Sus orígenes eran rangos de 11 columnas. Solo se reutilizó el dibujo de anclaje depurado. El exportador de Streamlit usa las tablas de 12 columnas del backend y conserva las siete hojas. No se modificó el exportador histórico de engicom_core.py.

Tras cerrar openpyxl se copian las partes originales y se generan relaciones, tipos de contenido, extensiones, estilos de segmentador, tablas dinámicas y gráficas. Cada caché se reconstruye leyendo en secuencia el XML del detalle del mismo libro. La memoria crece con los bytes del libro, valores distintos y puntos de la vista inicial. No volver a guardar con openpyxl porque elimina extensiones.

Cada vista inicia con la primera característica y, si corresponde, su área. Desde la fase 2 las características y áreas seleccionadas se separan por columnas. Consultar el detalle para lecturas repetidas de una misma clave. Los huecos se dejan vacíos. La clasificación se conserva desde el PDF.

## Rendimiento de la fase 1 (ee690d5)

Una ejecución por caso y modo en procesos Linux independientes, SQLite en memoria, ocho mediciones sintéticas por pieza. Tiempo de exportación sin carga PDF, máximo RSS del proceso incluida la importación y tamaño en bytes. La densidad de un PDF industrial puede ser mucho mayor.

| Piezas | s base | s con tableros | MiB base | MiB con tableros | Bytes base | Bytes con tableros |
|---:|---:|---:|---:|---:|---:|---:|
| 1 | 0.17 | 0.21 | 157.8 | 156.3 | 17736 | 56708 |
| 15 | 0.25 | 0.28 | 155.5 | 156.6 | 24060 | 68079 |
| 60 | 0.45 | 0.73 | 155.8 | 157.3 | 43144 | 102856 |
| 500 | 3.26 | 4.44 | 156.8 | 164.3 | 221617 | 463266 |
| 1000 | 6.32 | 8.17 | 157.9 | 172.3 | 426361 | 873417 |
| 2500 | 17.86 | 24.23 | 160.9 | 196.3 | 1033516 | 2089086 |

## Pruebas automatizadas

Pasaron los seis tamaños. Se compararon los XML de las siete hojas y tablas byte por byte con el modo base, las doce columnas de cada registro de caché con su fila, los conteos NOK y puntos duplicados, los destinos de relaciones ZIP, los índices de segmentadores, las series y las referencias a tablas. Se comprobó la regeneración tras cambiar característica y línea, el respaldo ante una excepción y la lectura de cuatro tablas y cuatro gráficas en openpyxl. Dos PDF sintéticos permitieron comprobar el marcador, las dos líneas y la deduplicación al reabrir SQLite entre cargas. No se simuló una caída a mitad de transacción.

Para reproducir con requirements.txt instalado en Linux, desde la raíz del repositorio, con espacio para los libros temporales en /tmp

```bash
for mode in base native; do
    for n in 1 15 60 500 1000 2500; do
        python bench_excel.py "$n" "$mode" || exit 1
    done
done
python test_excel.py
```

La excepción «forced» es intencional. En la muestra también se validaron workbook, styles, las cuatro hojas nuevas, PivotTables, definiciones, registros y gráficas con los XSD Transitional de ECMA-376. El esquema de dibujo estándar no reconoce la extensión de segmentadores de Microsoft. Sus vínculos se comprobaron por código.

## Pendiente en Microsoft Excel de escritorio

1. Abrir la muestra sin reparaciones. Revisar los 23 segmentadores y los ejes de pieza y punto. Confirmar colores, marcadores y límites.
2. Filtrar línea, pieza, punto, área cuando exista, característica y resultado. Comparar la tabla y las series con el detalle. Probar también familias vacías y límites ausentes.
3. Agregar filas a cada tabla de origen, usar Actualizar todo, guardar y reabrir. Revisar filtros y vínculos tras renombrar el archivo.
4. Medir con lotes reales y comprobar la legibilidad y límites de puntos por serie de la versión de Excel utilizada. No se certificó la interacción ni la actualización en Excel.
