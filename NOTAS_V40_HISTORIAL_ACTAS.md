# V40 — Historial de actas de entrega

## Funcionalidades

- Nuevo módulo **Actas de entrega** en el menú y acceso rápido en Inicio.
- Generación inmediata: el flujo de Salida conserva su carrito, confirmación y el formato institucional del PDF. El PDF se guarda en un archivo persistente antes de liberar el bloqueo de descarga.
- Generación diferida: desmarque «Generar acta de entrega en PDF» al confirmar la salida. Se guarda una fotografía documental de los datos de la entrega, el texto personalizado y la firma de quien entrega que estaba disponible en ese momento. La salida queda pendiente de emisión.
- Filtros por fecha de entrega, sitio, identificador, responsable y estado. Seleccione una entrega, revise sus líneas y genere o descargue el documento correspondiente.
- Una entrega nueva conserva un identificador común por despacho con sufijo aleatorio para reducir colisiones. Se mantiene el ID de todas las salidas anteriores.
- Los documentos generados se descargan desde el archivo sin volver a construirlos. No se crean nuevos movimientos ni se descuentan existencias al generar o descargar.
- Los PDF anteriores a V40 que nunca se archivaron no pueden recuperarse byte por byte; se permite reconstruir una salida con ID de acta, fecha, sitio y líneas consistentes. Se confirma categoría y cargo histórico; no se aplica una firma digital actual. El PDF indica que es una reconstrucción y debe validarse con firma y sello.
- Las devoluciones y otros movimientos no forman parte de las líneas del acta de salida, aunque compartan el ID.
- Salidas sin ID se informan y no se agrupan automáticamente. Salidas anuladas total o parcialmente, modificadas, inconsistentes o con archivo incompleto/dañado se bloquean para emisión/descarga vigente. La copia archivada no se borra; su revisión corresponde a administración.

## Implementación y seguridad

- Se usa la nueva pestaña **Actas_Archivo**, independiente de `Movimientos`, `Kardex_Consolidado` y catálogos. No se añaden columnas ni se reescriben datos históricos en esas pestañas.
- El archivo documental usa fragmentos Base64 de 24 000 caracteres, identificador de versión y SHA-256 para validar integridad. El PDF original y el snapshot se conservan. Los metadatos incluyen usuario y fecha. La generación registra una acción de auditoría mediante el mecanismo existente.
- Google Sheets: la pestaña se crea cuando se abre el módulo o se archiva una salida, si la cuenta tiene permisos de edición y la migración automática está habilitada para lectura (`AUTO_MIGRATE_GOOGLE_SHEETS=true`). La escritura documental usa RAW para evitar conversiones de datos. No es una dependencia del arranque; no se modifica el flujo general de almacenamiento. Excel local: se crea la pestaña faltante en la base existente.
- Para consultar y descargar se usa el permiso existente `exportar_reportes`; para generar desde el historial se requiere también `registrar_movimientos`. No se agregan roles ni se modifican los permisos existentes.
- Si el archivo persistente falla, la salida ya guardada no debe repetirse. Se muestra una advertencia. Si hay PDF únicamente en sesión, se conserva el bloqueo de descarga de seguridad previo. Si no se guardaron ni el PDF ni el snapshot, la entrega solo puede reconstruirse con sus datos históricos disponibles. Descargue el PDF de sesión antes de cerrar sesión.
- La huella de la salida se compara antes de emitir y al consultar un documento archivado; no se presenta un documento como vigente si los datos de impresión cambiaron. No se implementa una transacción distribuida entre operaciones simultáneas; para uso concurrente intenso, conviene validar el comportamiento en el entorno real.
- El archivo conserva el PDF emitido, no la copia física firmada y sellada por el receptor. Mantenga el procedimiento institucional para obtener y archivar esa evidencia. Restringir acceso directo a la hoja de datos (contiene documentos y firmas codificadas); Base64 no es cifrado. Respaldar la base y vigilar crecimiento/cuota de Google Sheets, especialmente con gran volumen de PDF.

## Instalación sin pérdida de datos

1. Respaldar el Google Sheet o Excel activo y guardar la versión anterior del código.
2. Actualizar **app.py** y agregar **actas_archivo.py** en la misma raíz del repositorio. El ZIP incluye el proyecto completo y pruebas. No sustituir el archivo de base de datos ni eliminar los Secrets existentes. No hay dependencias nuevas.
3. Si el almacenamiento es Google Sheets, verificar que la cuenta de servicio pueda crear pestañas y que `AUTO_MIGRATE_GOOGLE_SHEETS = true` esté habilitado. Alternativamente, el administrador puede crear una pestaña `Actas_Archivo` con encabezados exactos definidos en `actas_archivo.py` antes de abrir el módulo. No editar los fragmentos del archivo.
4. Reiniciar la aplicación, abrir el módulo, verificar que aparecen entregas históricas y probar primero con una copia de la base.
5. Registrar una salida de prueba con PDF activado; descargarla, salir e ingresar, verificar recuperación y saldo. Repetir con la opción PDF desmarcada; generar después y verificar que el stock no se descuenta nuevamente. Verificar una devolución y una anulación en la copia de prueba.
6. Una vez confirmadas las pruebas en la base de prueba, desplegar en producción.

## Validación realizada

`python -m py_compile app.py actas_archivo.py`.
`python -m unittest discover -s tests -v` (requiere instalar `requirements.txt`).

En el entorno de preparación se ejecutaron nueve pruebas de lógica/almacenamiento, usando Excel temporal real, ReportLab real y un sustituto mínimo de la interfaz Streamlit porque Streamlit no estaba instalado. Se comprobó la recuperación exacta del PDF al reabrir la base, conservación de movimientos/stock/Kardex, migración no destructiva, clasificación de estados, seguridad ante archivos dañados, reconstrucción sin firma digital actual, agrupación correcta, bloqueo de sesión ante fallo de archivo y construcción del request RAW de Google Sheets simulado. No se ejecutó la interfaz real ni se conectó al Google Sheet de producción; validar los permisos y el flujo en copia antes del despliegue.
