# Prueba temporal del PR #1 en Streamlit Community Cloud

Objetivo: ejecutar una segunda aplicación con datos de prueba. La aplicación actual permanece en su rama y URL. No se requiere fusionar el PR, cambiar el despliegue actual ni abrir acceso al repositorio.

1. Entrar en [Community Cloud](https://share.streamlit.io/) con la cuenta que tenga acceso a `Jackdow-bit/Adcole-V11`. Si el repositorio es privado, comprobar los permisos de GitHub para esa cuenta y el espacio de trabajo.
2. Desde el panel usar **Create app** y la opción para desplegar desde GitHub. Dejar intacta la aplicación en producción.
3. Indicar el repositorio `Jackdow-bit/Adcole-V11`, la rama `feature/excel-native-pivot-dashboards` y el archivo principal `Reporte_NoK_Engicom.py`. Elegir una URL nueva y disponible, por ejemplo `adcole-v11-pr1-qa`. En opciones avanzadas elegir Python 3.12. Las dependencias se instalan desde `requirements.txt` de la rama.
4. Confirmar los tres campos antes de desplegar. Restringir el acceso a los revisores cuando esté disponible. Evitar subir informes de producción a una app pública. No copiar secretos de producción. Cada actualización de esta rama puede reiniciar la prueba.
5. Comprobar en los registros de la aplicación nueva que el arranque termine sin errores. Cargar PDF sintéticos de ambas líneas, repetir uno, comprobar que se omite y revisar **Acumulado**, **Línea 1** y **Línea 2**. El XLSX de ejemplo se abre directamente en Excel. La aplicación acepta PDF o ZIP.
6. En **Exportar**, mantener activada la casilla de dashboards, pulsar **Preparar Excel completo** y descargar. Repetir con la casilla desactivada. Esperar once y siete hojas, respectivamente, salvo aviso de memoria. Añadir otra pieza y regenerar el libro para verificar su inclusión. Anotar la revisión probada y los tiempos.
7. Opcionalmente, solo en la aplicación temporal, configurar el secreto de nivel raíz `ENGICOM_DASHBOARD_MIB = "1"`, reiniciar y generar el Excel con dashboards. Se debe mostrar el aviso y ofrecer las siete hojas originales. Eliminar la clave y reiniciar antes de continuar. El valor limita el presupuesto adicional estimado, sin imponer una cuota real al proceso.
8. Probar por lotes crecientes y vigilar memoria, espacio temporal, tiempo y reinicios. SQLite y los PDF temporales son locales y pueden perderse al reiniciar la instancia. Conservar los PDF originales fuera del servidor.
9. Al finalizar, descargar la evidencia y eliminar únicamente la aplicación temporal desde su menú de administración. Confirmar el dominio de prueba antes de eliminarla. Mantener el PR abierto hasta la autorización.

## Generar dos PDF de prueba localmente

Con las dependencias de la rama instaladas, ejecutar desde la raíz del repositorio en un directorio de trabajo propio. El comando falla si ya existe la carpeta de salida para evitar sobrescrituras.

```bash
python - <<'PY'
from pathlib import Path
from test_industrial import industrial_pdf
folder = Path('pdf_pr1')
folder.mkdir()
for i in (1, 2):
    industrial_pdf(folder / f'ADCOLE_{i:06d}.pdf', i)
PY
```

El primer PDF pertenece a la Línea 1 y contiene cuatro marcas de rechazo. El segundo pertenece a la Línea 2 y no tiene marcas. Juntos aportan 796 mediciones contabilizadas. La vista auxiliar Chatter Journal Ford queda excluida del conteo.
