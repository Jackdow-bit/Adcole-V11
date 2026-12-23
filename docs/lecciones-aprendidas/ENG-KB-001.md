# ENG-KB-001 — Manual maestro vivo
Fecha inicial: 2026-12-21. Proyecto Engicom / Adcole V11.
## Protocolo obligatorio
Antes de diagnosticar, diseñar o programar, incluso al iniciar otro chat, consultar este manual y los documentos vinculados. Buscar síntomas, decisiones, soluciones y pendientes. Si no hay acceso, declararlo; no inventar evidencia.
Cuando el usuario diga «LA» o «lecciones aprendidas», revisar el trabajo de la conversación, contrastar con el repositorio y registrar decisiones, intentos fallidos, causa comprobada o hipótesis, solución, pruebas, pendientes y siguiente paso. Actualizar los documentos pertinentes conservando historial; no convertir propuestas en aprobaciones. Confirmar commit y lectura posterior.
No modificar main ni producción sin autorización. No repetir pruebas certificadas salvo regresión justificada. Antes de cambios identificar rama, commit, versión ejecutada y archivo de salida. Preservar diseños y datos aprobados. La última instrucción explícita del usuario prevalece; documentar cambios y su justificación.
## Índice
- [Historial](ENG-LA-001.md)
- [Identidad visual](ENG-UI-001.md)
- [Estadística](ENG-STAT-001.md)
- [Soluciones técnicas](ENG-TECH-001.md)
- [Continuidad](ENG-STATUS-001.md)
## Formato de registro
Folio, fecha, módulo, fuente, síntoma, intento fallido, causa (confirmada/hipótesis), decisión y responsable, solución, rama/commit/archivo, evidencia, estado (propuesto/aprobado/implementado/validado/pendiente), regresión, siguiente acción.
## Confidencialidad
El repositorio se ha reportado público. No guardar datos de cliente, mediciones reales, credenciales, imágenes propietarias ni información industrial sensible sin autorización y revisión de visibilidad. Usar datos sintéticos y referencias internas.

## Regla obligatoria de fidelidad visual (2026-12-21)
Toda decisión de diseño debe partir de la imagen de referencia aprobada por el usuario y la propuesta aceptada. Comparar proporciones, tipografía, colores, líneas divisorias, acentos, espacios y jerarquía antes de entregar. No sustituir elementos por simplificaciones arbitrarias. Si Excel limita la reproducción, explicar la diferencia y solicitar aprobación antes de congelar. Mantener componentes ya congelados.


## Identidad oficial y secuencia de revisión (2026-12-23)
Consultar [ENG-UI-001](ENG-UI-001.md) y el [logo Nexus Titanium aprobado](assets/nexus_titanium.png). El logo constituye el activo oficial seleccionado por el propietario, no autorización para alterar otros encabezados. Revisar dashboards uno por uno, primero Levas; no propagar modificaciones estadísticas/visuales específicas de una familia sin autorización. Distinguir el checkpoint privado vigente de la rama de código publicada; consultar ENG-STATUS-001. No publicar el borrador de código ni desplegar Streamlit hasta autorización.
