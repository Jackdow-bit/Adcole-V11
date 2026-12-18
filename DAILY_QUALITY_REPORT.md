# Daily Quality Report | GODZILLA

## Uso diario

1. En el programa Adcole, inicia una base nueva **solo si ya guardaste el reporte anterior** y carga los PDF/ZIP de las dos líneas correspondientes al corte de 24 h.
2. Selecciona **Acumulado → Exportar**. La hoja `Daily Quality Report` se incluye automáticamente en el mismo Excel completo. No es una imagen y no requiere otra captura de las mediciones.
3. Si toda la base cargada corresponde al corte de 24 h, marca la confirmación del periodo e indica fecha/hora de cierre (Saltillo). El programa todavía no filtra por timestamp de inspección; si no se confirma, la hoja se identifica como periodo no confirmado.
4. Presiona **Preparar Excel completo** y descarga. El libro abre en `Daily Quality Report`; los demás reportes y cuatro dashboards se conservan. Para compartir en V5, selecciona el rango `B2:Z66` en Excel y usa Copiar como imagen, o recorta desde Excel. Para compartir únicamente la matriz y los dos Top 5, usa `B2:Z19`. No se exportan imágenes desde este módulo.

## Criterios de cálculo

- Línea 1 = Adcole 1; Línea 2 = Adcole 2 según identificación ya existente. Global = ambas líneas identificadas; FTQ ponderado por piezas únicas de la base. Archivos sin línea e incidencias se indican aparte. No son piezas NOK por sí mismos.
- NOK se conserva conforme al marcador `#` original de Adcole. Top 5 en cada línea: piezas únicas por componente (leva/apoyo) y característica; una pieza puede estar en varios defectos. Base Circle y Lift Area se deduplican para el Top 5 de chatter de levas.
- Pp/Ppk usa el cálculo existente, separado por línea, área, característica y límites de ingeniería. No se promedian índices ni se mezclan materiales de las dos líneas. Incluye los 36 grupos previstos por dibujo y cualquier grupo observado adicional. Si no se puede calcular, aparece N/D y no se dibuja una barra falsa. Las gráficas se ordenan de mayor a menor y comparten escala Y, sin truncar valores negativos. Datos, límites, N y Pp/Ppk quedan en las columnas AB:AK de la misma hoja.
- Colores: ≥3 verde militar, ≥1.67 verde intenso, ≥1.33 verde claro, ≥1 amarillo, ≥0.67 naranja y valores inferiores rojo. Línea de referencia fija de 1.33. Los índices describen el conjunto medido; no sustituyen una evaluación de estabilidad, independencia ni representatividad de las mediciones.
- Gráficas V3.1: eje horizontal explícito con todas las características, eje vertical con escala visible, Ppk numérico sobre las barras y referencia 1.33 etiquetada. Se reserva altura adicional para las etiquetas inclinadas y espacio para valores extremos.
- V3.2: etiquetas numéricas sin cuadros de leyenda, referencia 1.33 etiquetada al extremo derecho.
- V4: encabezado compacto con marca y título, cuatro tarjetas globales diferenciadas y anillo sin marco, paneles por línea con FTQ/rechazo y piezas en colores semánticos, tabla Top 5 de menor altura, encabezados de Ppk separados en línea, número de grupos calculables y número que alcanza 1.33. Se conserva el ancho completo para las características, escala común, etiquetas y colores; las gráficas tienen menor altura y cuadrícula más discreta. El rango de recorte sigue siendo B2:Z76. No se modifican cálculos ni fuente de datos.
- V5 (opción 3 aprobada): la matriz sustituye las tarjetas y los dos paneles separados. Tres filas global/L1/L2, seis indicadores (FTQ, inspeccionadas, OK, NOK, distribución, rechazo), barras nativas apiladas con eje fijo 0–100% y etiquetas de porcentaje en segmentos que tienen ancho suficiente. En ausencia de piezas no se dibuja una barra, se muestra N/D. Los porcentajes exactos permanecen en las columnas FTQ/rechazo. Top 5 alineados, barras de datos con escala común, brecha de FTQ y encabezado Ppk. Los gráficos Ppk conservan cálculos, etiquetas y bandas de V4; el rango completo se reduce a B2:Z66.

## Verificación

`python test_daily_quality_report.py` verifica casos sintéticos, separación de líneas, conteo único, periodos sin confirmar, ausencia de imágenes, geometría compacta, fracciones exactas de la matriz y degradación por memoria. `python bench_industrial.py 15 salida` genera el Excel de ejemplo; `python test_industrial.py salida` valida también las tablas dinámicas y segmentadores anteriores. `python test_daily_quality_report.py --visual salida/V5_PRUEBA.xlsx` genera un ejemplo con mediciones sintéticas que cubren las seis bandas de Ppk en ambas líneas. Los Excel de ejemplo usan datos sintéticos, no un corte real.
