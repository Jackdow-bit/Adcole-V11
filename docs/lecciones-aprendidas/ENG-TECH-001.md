# ENG-TECH-001 — Soluciones técnicas
## TEC-001 | Segmentadores sin cambio visible
Síntoma reportado: color no cambia y selección difícil de ver. Causa no confirmada. Diagnóstico propuesto: inspeccionar estilos de slicer y referencias OOXML, estados seleccionados/no seleccionados, compatibilidad y preservación al exportar. Validar en Excel escritorio; no considerar inspección XML suficiente.
## TEC-002 | Versión antigua / regresión
Síntoma: salida no contiene dashboards o gráficas aprobadas. Causa no confirmada. Verificar rama, SHA, entrypoint Streamlit, caché, ruta de exportación y archivo generado; comparar con plantilla aprobada. Registrar solución real cuando se reproduzca.
## TEC-003 | Restricciones de entorno
Historial: Codespaces no disponible para usuario. Priorizar flujo navegador/GitHub/Streamlit. No afirmar despliegue o ejecución sin evidencia.
Cada solución futura incluirá pasos reproducibles, evidencia antes/después y prevención.

## TEC-004 | Reparación al abrir Excel
Reporte histórico 18/12: Excel solicitó reparación. Revisar relaciones XML, gráficos dinámicos, slicer caches, estilos y partes del paquete. Obtener log de reparación y probar apertura sin aviso, guardar y reabrir; causa no comprobada.
## TEC-005 | Filtros no recalculan indicadores
Reporte histórico: segmentadores conectados pero FTQ/Ppk no recalculaban. Probar cada filtro y combinaciones contra cálculo independiente; distinguir conexión de tabla dinámica de actualización de fórmulas y gráficos. No declarar corregido sin evidencia.
## Trazabilidad histórica
Commit 5f2564b reportado el 18/12; 1866c26 reportado el 21/12, PR #1 abierto según conversación. Verificar estado actual en GitHub antes de implementar. No se reejecutaron pruebas.


## TEC-006 | Corrección visual de segmentadores
Módulo tools/fix_slicer_styles.py, rama feature/excel-native-pivot-dashboards, commit 35b8faa. Piloto con ocho estados explícitos y estilo EngicomGodzillaNavy. Fotografía del usuario confirma contraste visual seleccionado/no seleccionado; usuario congela diseño. Barra de desplazamiento nativa no configurable mediante estilo de segmentador. No se certifica recálculo ni apertura sin reparación por esta fotografía.

## TEC-007 | 2026-12-21 | Paquete aprobado y pruebas de compatibilidad

Piloto 9c0fb24. La base aprobada ya contenía anclajes cuyo mc:Fallback vacío no aportaba el objeto requerido antes de clientData en lectores que no seleccionan a14. El SDK 2.20.0 reportó 23 incidencias en Office2019 y cero en Office2010. Tras completar únicamente esa rama con una forma oculta inerte, ambos perfiles dan cero. Se verificó igualdad de cada dibujo fuera de esa alternativa. No se ha demostrado que fuera la causa única del aviso histórico de Android.

Se editaron sheet8, chart2 a chart4 y estilos por adición. Se invalidó calcChain y se pidió recálculo completo. Se comprobaron 90 relaciones, 23 controles, las seis tablas dinámicas, cuatro cachés y ocho gráficas. BA55 contiene un error previo en Rechazos1. El concentrado evita convertirlo en ceros mediante cruce de las claves visibles de Control1 con el estado de origen. Verificar BB51 y BA55 al cambiar filtros en Excel. Los 15 casos del laboratorio sobre salidas de tabla simuladas no certifican interacción. El generador privado no es la ruta de descarga Streamlit.


## TEC-008 | ENG-V15-REPAIR-007 | Tabla vacía / referencia cruzada de auxiliares
Archivo privado antes de reparación: Excel elimina tabla3.xml y su autofiltro; OOXML muestra ref A1:L1 en detalle chatter Levas, sin registros. No generar tablas estructuradas sin filas; conservar encabezados, resolver tabla por relación sheetN.xml.rels y validar que ausencia solo ocurra en hoja vacía. Verificar que no haya partes ni relaciones huérfanas, incluyendo cuando NOK no contiene registros. Segunda causa confirmada en fórmulas: auxiliares BF17:BF22 de concentración sobrescritos por histograma en actualización anterior; separar auxiliares FT:FW, comprobar referencias de tarjetas, ranking y denominadores. Ver LA-0024; validación Excel real pendiente.


## TEC-009 | ENG-V16-ALL-DRAFT-001 | Transferencia segura de OOXML
Adaptación local del generador: nexus_signature.py, v16_family.py, excel_dashboards.py, daily_quality_report.py, Reporte_NoK_Engicom.py y test_nexus_family_draft.py. Firma en celdas combinadas fuera de pivots, área de impresión diaria ampliada. Conservar anexos OOXML nativos, relaciones y caches; reservar auxiliares fuera de rango de expansión de pivots, no reutilizar referencias de histograma/concentración. Revisión de Excel nativo necesaria: probar todos los filtros y combinaciones, cambio de línea/área/característica, pieza/resultado, vacíos y multiselección, recalcular, confirmar información y colores, guardar/reabrir sin reparación. Prueba final local sintética 15 piezas: cinco firmas, 12 hojas, 23 caches, 16 gráficas, 11 partes pivot, ZIP/XML/relaciones y lectura íntegros; no prueba de Excel escritorio. Tres escenarios de familias vacías previos a ajustes finales; repetir con versión final, más volúmenes y regresiones específicas. Evitar perder borrador privado: verificar hash y base antes de reaplicar. Sin push de fuentes ni despliegue; actualización documental únicamente.


## TEC-010 | ENG-V16-LEVAS-003 | Etiquetas nativas y firma flotante
Sustituir pie en celdas por imagen PNG embebida y ancla de dibujo dentro del encabezado, sin incorporar filas. Reutilizar activo [nexus_titanium.png](assets/nexus_titanium.png) con SHA256 8be836f03d70286422d44448361053004f9291d0d742bb2297c39c43f39dde6b. Para Levas conservar series de bandas y degradados, usar séptima serie de barras transparente ligada al Ppk real, sin relleno ni línea; únicamente ella muestra valores con numFmt 0.00, leyenda/categoría/serie/porcentaje desactivados; mantener línea objetivo. En otros dashboards no alterar series de Ppk. Resolver relaciones OOXML según hoja, no asumir IDs de dibujo. Regresión: primer test falló al asumir drawing1 de Daily; corrigió relación y pasó. 15 piezas sintéticas y tres escenarios vacíos aprobados; 23 caches, 16 gráficas dashboards, 5 firmas, XML/ZIP/relaciones verificados; no añadió filas visibles. Render auxiliar muestra etiquetas legibles y ubicación de logo, no certifica Excel. No guardar mediante conversor que elimine extensiones. Validar apertura sin reparación, segmentadores, recálculo y guardar/reabrir. QA003 privado, ver checkpoint en STATUS.
