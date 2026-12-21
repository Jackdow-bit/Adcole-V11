# ENG-STATUS-001 — Continuidad
Actualización 2026-12-21. Base: resumen de conversaciones, no auditoría del binario.
Último archivo mencionado en Análisis 1: Engicom_Acumulado(8)-1.xlsx; existe referencia a versiones posteriores, última efectiva por confirmar.
Aprobado: título congelado, diseño ejecutivo, Excel nativo, AUX G primero, concentrados por apoyo/leva, histograma, Ppk por línea.
Pendiente: obtener último Excel y referencias visuales; verificar segmentadores y colores en escritorio; extraer ficha exacta de identidad; validar respuesta dinámica de gráficos y tablas; certificar Apoyos antes de replicar a Levas y Chatter; integrar reporte diario.
No certificar número de hojas, segmentadores, mediciones o pruebas de rendimiento sin evidencia del archivo/commit correspondiente.
Al iniciar nuevo chat: leer ENG-KB-001, este estado y módulos relevantes; informar último avance confirmado, bloqueos y siguiente acción.

## Actualización de recuperación ampliada 2026-12-21
Último commit reportado en conversación: 1866c26, PR #1 abierto, main sin fusionar (estado histórico, no verificado en rama de código). Se reportó perfil ampliado, histograma, concentrados y 23 segmentadores. Existen reportes de pruebas con diferentes alcances y resultados; no combinar cifras de archivos distintos. Bloqueos: apertura sin reparación, selección y color efectivos, recálculo FTQ/Ppk, Ppk por línea, identidad exacta. Próximo paso: identificar archivo y commit efectivos y certificar en Excel escritorio. No se recuperó conversación íntegra ni referencias visuales originales.


## Actualización 2026-12-21 | Segmentadores congelados
Título y apariencia de segmentadores aprobados. Pendiente replicar estilo a restantes 18 segmentadores e integrar exportación Streamlit, verificar apertura sin reparación y recálculo FTQ/Ppk. No rediseñar componentes congelados.


## Actualización | Barra KPI
Pilotos visuales V1 y V2 no aprobados por falta de fidelidad de líneas divisorias. Siguiente paso: V3 fiel a referencia y propuesta, sin tocar título ni segmentadores congelados. Integración y recálculo dinámico pendientes.


## Histograma Apoyos — diseño aprobado 2026-12-21, implementación diferida a Codex
Base: Engicom_Apoyos_KPI_SPC.xlsx. Mantener título, segmentadores y barra KPI congelados; Pp/Ppk con aprobación condicionada a auditoría de 76 grupos. Histograma nativo editable, fondo #0B1C2B, Arial, título superior centrado blanco. Cuatro recuadros superiores en orden LIE, MEDIA, DESV. EST., LSE; límites con fondo #41232E y borde #F15C69; estadísticos fondo #142D43, borde #365D78, valores #32B8F2. Barras contiguas con degradado vertical ligero #32B8F2 a #175D99. Líneas verticales rojas continuas #F15C69 en límites reales, línea dorada discontinua #E8BA55 en media real. Cuadrícula discreta #294153, ejes #8EA8BB, etiquetas #B6C9D9. Recuadros de límites alineados con líneas cuando sea viable sin solapamiento. Media y desviación estándar muestral calculadas sobre la población del histograma, precisión dimensional suficiente (no limitar a dos decimales). Límites y estadísticas dinámicos según selección; ocultar límite inexistente en especificación unilateral; no mezclar nominales/tolerancias incompatibles. Ejemplo ilustrativo: LIE 5.100, media 5.120, s 0.0042, LSE 5.140; no usar como datos reales. Editar selectivamente Open XML preservando slicers, caches, relaciones y demás gráficas; no guardar con bibliotecas que eliminen extensiones. Verificar integridad, apertura en Excel, recálculo, alineación y filtros. Diseño aprobado, archivo modificado NO generado. Cuando usuario solicite retomar con Codex, recuperar esta especificación y preparar prompt de implementación. No tocar Main.
