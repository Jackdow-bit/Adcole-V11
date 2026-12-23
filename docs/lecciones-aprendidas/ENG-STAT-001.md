# ENG-STAT-001 — Reglas estadísticas
Recuperadas del historial, pendientes de contrastar con implementación.
- NOK oficial identificado por # del reporte Adcole; separar piezas únicas NOK y características NOK.
- FTQ = piezas OK / piezas evaluadas; global ponderado por piezas, no promedio simple de líneas. Definir tratamiento de duplicados y remediciones antes de certificar.
- L1 y L2 separados para Ppk por material distinto. Pp=(USL-LSL)/(6s); Ppk=min((USL-media)/(3s),(media-LSL)/(3s)); s muestral global. No calcular si datos insuficientes o s=0; tratar límites unilaterales explícitamente. No confundir con Cp/Cpk.
- Diferenciar sobre/bajo medida en diámetro, ángulo y radio. Ppk por característica, orden descendente según solicitud, referencia 1.33. Colores reportados: >=3 verde fuerte; 1.66 a <3 verde; 1.33 a <1.66 amarillo; <1.33 rojo; naranja intermedio pendiente de definir sin solapamiento.
- Validar denominadores, unidades, límites de dibujo, estabilidad, faltantes y filtros; no inventar mediciones.

## Aclaración 2026-12-21
Separar dos métricas: NOK oficial por # y fuera de especificación calculado por límites del dibujo. Un punto rojo puede no tener #; no convertirlo automáticamente en rechazo oficial ni alterar FTQ. Mostrar ambos conteos con denominadores explícitos. Validar filtros contra cálculo independiente y mantener Ppk por línea.

## Auditoría y decisión | 2026-12-21 | 9c0fb24

Usuario confirma unilateral superior para Roundness, Concentricity, Runout, Parallelism y Cylindricity en esta plantilla. El cero del detalle en esas características corresponde al piso físico. Pp bilateral no aplica, Ppk usa Ppu. No generalizar a otros catálogos. Mantener límites firmados para Diametro y Taper. Usar n−1 y no estimar índices con n menor de dos o s cero. Se reprodujeron independientemente los 76 grupos de la muestra sintética, incluidos dos constantes no evaluables. La lectura bilateral alternativa discrepa en Ppk en 26 grupos y en Pp en 52. Valores parecidos cerca de 0,59 son compatibles con la onda sintética escalada a cada tolerancia. No constituyen evidencia de capacidad industrial, normalidad o estabilidad. Faltan los PDF originales y nominales de ingeniería.

Ppk inferior = mínimo descriptivo por característica entre apoyos evaluables de una sola línea, dos decimales de presentación. Clasificación sin redondear, cuatro rangos aprobados sin naranja. El filtro de resultado no interviene. Umbral de 50 % para un máximo único de participación es operativo. Comparar exposición antes de inferir concentración. El módulo de salud sigue como propuesta. Conservar la prioridad de las anomalías observadas y no convertir 30 observaciones en certificación de suficiencia.


## Aclaración | 2026-12-22 | Análisis 3, V13–V15
Concentrado y Top 5 dimensionales usan piezas únicas fuera de límites aplicables; KPI oficiales y FTQ conservan #. Top 5 por apoyo/característica, porcentaje con denominador evaluado de esa combinación. Velocímetro V15: menor índice aplicable Pp/Ppk bilateral, Ppk unilateral, selección única de línea/característica; umbrales orientativos <1.00 crítico, 1.00 a <1.33 condicionado, 1.33 a <1.67 monitoreo, >=1.67 favorable. No modificar escala de gráfica Ppk por característica, que es distinta. Excedencias e insuficiencia de datos impiden condición normal; no equivale a liberación. Reconciliar con fuente de KPI superior antes de certificar; Top 1/2 por excedencias, menor Ppk y orden reproducible, sin inventar causas. Mantener precisión completa para clasificación y dos decimales visibles. Mejora de fuente común pendiente de implementación.


## Aclaración de clasificación visual | 2026-12-23 | LA-0022
El objetivo 1.33 determina color: valor 1.62 cumple y corresponde a verde. Bandas visuales unificadas: <1.33 rojo, 1.33–<1.66 verde, 1.66–<3 esmeralda, >=3 verde fuerte. Comparación sin redondear; no cambiar cálculo estadístico, población, límites, reglas de #, FTQ ni clasificación dimensional. Alerta por excedencias o cobertura incompleta separada del color numérico, no se declara liberación de producción por cumplir Pp/Ppk. Arco saturado en 3, texto muestra valor exacto incluso negativo o >3. Ausente no equivale a cero.


## Criterio vigente confirmado por usuario | 2026-12-23 | LA-0023
Restaurar seis bandas originales del 18/12, reconfirmadas expresamente. Ppk/Pp <0.67 rojo #F04458; 0.67–<1.00 naranja #FF963B; 1.00–<1.33 amarillo #F7D24E; 1.33–<1.67 verde claro #86D957; 1.67–<3.00 verde intenso #16A34A; >=3.00 verde militar #6B8E23. Clasificar sin redondear. El objetivo permanece 1.33, el corte superior es 1.67 (no 1.66). Sustituye los cuatro rangos de 21/12 y LA-0022. No cambia fórmulas, límites, población, FTQ, # ni regla de alertas dimensionales. Capacidad no equivale a liberación de producción.


## Agrupación física de concentración | 2026-12-23 | LA-0024
Nariz=Aux:G, independiente de cinco apoyos físicos. Apoyo 1 agrega por suma posiciones 1:A L + 1:A R con el criterio explícito del usuario; 2:C, 3:D, 4:E, 5:B individuales. El resumen de apoyos afectados excluye Nariz y cuenta grupos físicos positivos, no posiciones. Top 2 por incidencias dimensionales fuera de especificación (incluyendo Nariz como grupo candidato), participación individual/conjunta sobre total de incidencias de los seis grupos. Top 5 por combinación grupo físico/característica, suma L/R tanto numerador como exposición del grupo. Una pieza puede contar en varias posiciones; no equivale a piezas únicas NOK ni al marcador # o FTQ. Mantener detalle por posición y estadística de capacidad original, no mezclar muestras L/R para Pp/Ppk. Desempate reproducible, no datos ≠ cero.


## Criterios de aceptación homologación | 2026-12-23 | LA-0025
No extender automáticamente la interpretación unilateral de Apoyos a Levas/Chatter: verificar especificación por característica, área y posición. Mantener Pp/Ppk por lote homogéneo línea/área/característica/posición, sin filtrar por resultado NOK #; N insuficiente, s=0 o límites incompatibles no evaluables con motivo específico. Reconciliar índice crítico bilateral con mínimo aplicable Pp/Ppk y unilateral con Ppk, mismo universo de KPI y diagnóstico, sin mezclar líneas ni ocultar cobertura faltante. No confundir conteos por medición, piezas únicas, agrupación física L/R e incidencias dimensionales; FTQ y KPI oficiales conservan # y denominador de piezas evaluadas. En el borrador V16 genérico hay conteos por medición y Ppk por lote; no equivalen a KPI oficiales V15 hasta reconciliación. Concentración Levas debe mostrar 16 posiciones individuales, Top 2/5 con denominador explícito; conservar separado el rechazo dimensional del oficial. Histogramas: estadísticas de todas las mediciones, colas fuera de escala explícitas, límites inexistentes ocultos, cobertura heterogénea señalada. Pruebas independientes por familia y filtros obligatorias antes de liberar; seis bandas LA-0023 vigentes.


## Presentación de Levas y separación de universos | 2026-12-23 | LA-0027
No modificar cálculos ni umbrales de capacidad por una mejora de etiquetas: conservar Ppk/Pp por posición homogénea, seis bandas LA-0023 y objetivo 1.33. Etiquetar Ppk a dos decimales, clasificar sin redondear; N/D ausente, nunca cero ficticio. AngleErr se presenta en grados; verificar unidades de otras características antes de asignarlas. Piezas únicas con # siguen determinando NOK oficial y FTQ; el concentrado refleja levas/posiciones fuera de especificación, la prioridad dimensional Top 2 no equivale necesariamente al ranking de rechazo oficial ni al porcentaje de piezas únicas. Mantener media/desviación estándar, exposición y límites existentes. QA003 materializado privadamente, pendiente validación de filtros y recálculo Excel. No extrapolar cambios a Chatter sin revisión.
