# ENG-STAT-001 — Reglas estadísticas
Recuperadas del historial, pendientes de contrastar con implementación.
- NOK oficial identificado por # del reporte Adcole; separar piezas únicas NOK y características NOK.
- FTQ = piezas OK / piezas evaluadas; global ponderado por piezas, no promedio simple de líneas. Definir tratamiento de duplicados y remediciones antes de certificar.
- L1 y L2 separados para Ppk por material distinto. Pp=(USL-LSL)/(6s); Ppk=min((USL-media)/(3s),(media-LSL)/(3s)); s muestral global. No calcular si datos insuficientes o s=0; tratar límites unilaterales explícitamente. No confundir con Cp/Cpk.
- Diferenciar sobre/bajo medida en diámetro, ángulo y radio. Ppk por característica, orden descendente según solicitud, referencia 1.33. Colores reportados: >=3 verde fuerte; 1.66 a <3 verde; 1.33 a <1.66 amarillo; <1.33 rojo; naranja intermedio pendiente de definir sin solapamiento.
- Validar denominadores, unidades, límites de dibujo, estabilidad, faltantes y filtros; no inventar mediciones.

## Aclaración 2026-12-21
Separar dos métricas: NOK oficial por # y fuera de especificación calculado por límites del dibujo. Un punto rojo puede no tener #; no convertirlo automáticamente en rechazo oficial ni alterar FTQ. Mostrar ambos conteos con denominadores explícitos. Validar filtros contra cálculo independiente y mantener Ppk por línea.
