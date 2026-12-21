# ENG-LA-001 — Historial acumulativo
## LA-0001 | 2026-12-21 | Recuperación de conversaciones previas
Fuente: resumen de chats Análisis 1, Reporte diario y Programa en Colab. Evidencia original no revalidada.
- Título integrado con imagen e iluminación de estudio: aprobado y congelado por usuario.
- Segmentadores funcionan según usuario, pero selección poco visible sobre negro; cambio de azul no se reflejó. Causa técnica no confirmada. No declarar resuelto.
- Se reportó ejecución de versión antigua y pérdida de gráficas aprobadas. Verificar rama/commit y salida antes de modificar.
- Eliminar gráfica sin utilidad, ampliar gráfica seleccionada, sustituir tabla por histograma y agregar concentrados por apoyo y leva. Referencias exactas pendientes de recuperar.
- Mantener Excel nativo; no sustituir gráficas por imágenes.
Siguiente acción: auditar último archivo real y registrar pruebas de escritorio. No borrar entradas previas; añadir correcciones fechadas.

## Recuperación ampliada | 2026-12-21
Fuente: recuperación parcial de Análisis 1 y chats relacionados; reportes históricos, no pruebas nuevas.
- LA-0002: título integrado, iluminación fotográfica, congelado por usuario.
- LA-0003: segmentadores filtran pero selección no visible; no aprobar hasta comprobar estados.
- LA-0004: cambio de azul no reflejado; verificar estilo efectivo en Excel escritorio.
- LA-0005: preservar gráficas aprobadas; quitar duplicada, ampliar perfil, sustituir tabla por histograma, concentrados por apoyo y leva.
- LA-0006: Excel solicitó reparación tras exportación reportada el 18/12; bloquear liberación y revisar relaciones OOXML. Causa y solución definitiva no recuperadas.
- LA-0007: verificar rama, SHA, versión Streamlit y salida antes de cambiar código.
- LA-0008: se reportó que segmentadores no recalculaban FTQ/Ppk; conexión de filtros no prueba recálculo. Pendiente.
- LA-0009: separar NOK oficial # de fuera de especificación por límites, incluso sin #.
- LA-0010: registrar identidad exacta desde archivo aprobado; no inventar HEX ni fuentes.


## LA-0011 | 2026-12-21 | Segmentadores aprobados
Usuario confirma apariencia correcta mediante fotografía del piloto y ordena congelar segmentadores. Selección turquesa y no selección azul distinguibles. Barra blanca nativa de desplazamiento: limitación visual aceptada; no sustituir por macros ni desplegables sin autorización. Validación visual aprobada; recálculo integral y replicación pendientes. Código piloto commit 35b8faa.


## LA-0012 | 2026-12-21 | Fidelidad de barra KPI
Piloto inicial omitió divisores; V2 añadió bordes pero no reprodujo la propuesta según usuario. No aprobar V2. Lección: contrastar cada elemento con la referencia antes de entregar. Corregir marco fino azul grisáceo, acento vertical por KPI, diagonal dorada inicial, divisor fino entre contexto e indicadores, espacios y proporciones. Pendiente nueva prueba visual.


## Histograma Apoyos — diseño aprobado 2026-12-21, implementación diferida a Codex
Base: Engicom_Apoyos_KPI_SPC.xlsx. Mantener título, segmentadores y barra KPI congelados; Pp/Ppk con aprobación condicionada a auditoría de 76 grupos. Histograma nativo editable, fondo #0B1C2B, Arial, título superior centrado blanco. Cuatro recuadros superiores en orden LIE, MEDIA, DESV. EST., LSE; límites con fondo #41232E y borde #F15C69; estadísticos fondo #142D43, borde #365D78, valores #32B8F2. Barras contiguas con degradado vertical ligero #32B8F2 a #175D99. Líneas verticales rojas continuas #F15C69 en límites reales, línea dorada discontinua #E8BA55 en media real. Cuadrícula discreta #294153, ejes #8EA8BB, etiquetas #B6C9D9. Recuadros de límites alineados con líneas cuando sea viable sin solapamiento. Media y desviación estándar muestral calculadas sobre la población del histograma, precisión dimensional suficiente (no limitar a dos decimales). Límites y estadísticas dinámicos según selección; ocultar límite inexistente en especificación unilateral; no mezclar nominales/tolerancias incompatibles. Ejemplo ilustrativo: LIE 5.100, media 5.120, s 0.0042, LSE 5.140; no usar como datos reales. Editar selectivamente Open XML preservando slicers, caches, relaciones y demás gráficas; no guardar con bibliotecas que eliminen extensiones. Verificar integridad, apertura en Excel, recálculo, alineación y filtros. Diseño aprobado, archivo modificado NO generado. Cuando usuario solicite retomar con Codex, recuperar esta especificación y preparar prompt de implementación. No tocar Main.


## Paquete conjunto para Codex — Histograma y concentración de rechazo por apoyo (2026-12-21)
Aprobado por usuario, implementación pendiente. Integrar ambos módulos en una sola intervención sobre Engicom_Apoyos_KPI_SPC.xlsx, exclusivamente Dashboard Apoyos; conservar título, selectores, KPI y demás componentes congelados. Histograma: aplicar especificación aprobada en entrada anterior. Debajo, concentrado fiel a fotografía de referencia del usuario: título CONCENTRACIÓN DE RECHAZO POR APOYO y subtítulo dinámico de característica; tabla horizontal de dos filas, encabezado Apoyo y fila NOK (mediciones), AUX G primero, orden y nombres reales del archivo; fondo azul oscuro, bordes discretos, números blancos, rojo #C92D42 si NOK>0, azul #182D47 si cero. Bloque inferior izquierdo con acento vertical dorado #E4A33B, número de apoyos con rechazo y total de mediciones NOK; divisor vertical gris azulado; bloque derecho únicamente Concentración: X.X% y Tendencia: Y.Y% en [apoyo], sin repetir listado de apoyos. Concentración = apoyos afectados / apoyos efectivamente evaluados; tendencia operativa = NOK del apoyo predominante / total NOK; mostrar predominancia si máximo único y >=50%, de lo contrario Sin tendencia predominante a un apoyo; sin NOK mostrar Sin rechazos; sin datos distinguir de cero. Umbral operativo aprobado como propuesta, no prueba estadística; comprobar exposición comparable por apoyo. NOK únicamente según marcador # del reporte. Ejemplo sintético 2,0,0,5,0,3,0: 3 apoyos, 10 mediciones NOK, concentración 42.9% (7 evaluados), tendencia 50.0% en cuarto apoyo. Conectar a filtros y característica; validar selección, empate, cero, sin datos, cambios de línea, preservar segmentadores y Excel nativo. No tocar Levas ni Main. No se ha generado Excel modificado. Cuando usuario solicite Codex, entregar un solo prompt para ambos módulos con criterios de aceptación y pruebas, no rediseñar. Fotografía original permanece en conversación; no publicar imagen industrial en repo público.


## Tercer módulo del paquete Codex — Ppk por característica, Apoyos (2026-12-21)
Usuario aprueba diseño panorámico y comportamiento. Agregar al paquete conjunto de histograma y concentración de rechazos, un solo prompt futuro. Gráfica nativa Excel de columnas verticales, fondo #0B1C2B, título PPK POR CARACTERÍSTICA, subtítulo dinámico LÍNEA 1 o LÍNEA 2 · APOYOS, etiquetas de características en eje inferior, valores blancos con dos decimales, orden descendente recalculado al cambiar línea. Cuadrícula #294153, etiquetas #B6C9D9, referencia horizontal roja discontinua #F15C69 en 1.33 con etiqueta. Degradados verticales (base a extremo): Ppk>=3 #126B43 a #36C879; 1.66<=Ppk<3 #4B8428 a #9DD65B; 1.33<=Ppk<1.66 #B58A17 a #F7D24E; Ppk<1.33 #98263B a #F05265. Leyenda inferior con cuatro rangos. Ajustar dimensiones al espacio horizontal real. Únicamente selector de línea afecta esta gráfica; característica, apoyo, pieza y resultado OK/NOK no la modifican. Mostrar todas las características disponibles de la línea seleccionada; recalcular valores, orden y colores sin mezclar L1/L2 (materiales distintos). Ambas líneas o ninguna: mostrar Seleccione una línea, no capacidad combinada. No filtrar por resultado para calcular capacidad. Conservar criterio estadístico de grupos homogéneos y auditar fuente Ppk; no usar datos ilustrativos como reales ni ocultar valores negativos o no calculables. Diseño aprobado, implementación y validación Excel pendientes. No tocar Levas, Main ni componentes congelados. Recuperar los tres módulos al solicitar prompt para Codex.
