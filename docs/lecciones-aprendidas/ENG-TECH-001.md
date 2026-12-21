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
