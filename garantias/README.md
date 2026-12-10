# Sanver · Garantías

App web instalable (celular y tablet) para capturar y actualizar órdenes de trabajo de garantías.

- Cada registro se guarda al instante en una Google Sheet privada por medio de un Apps Script protegido con clave.
- La macro `SincronizarApp` del Excel de la matriz lee esos registros al abrir el archivo y los pasa a la tabla
  `MATRIZ`: agrega las OT nuevas con sus fórmulas y aplica los cambios de estatus, fechas y dictamen.
- Sin señal, los registros quedan en el teléfono y se envían solos al volver la conexión.
- La URL del servidor y la clave llegan con el enlace de instalación (`#cfg=...`) y se guardan solo en el
  dispositivo; ningún dato de la matriz ni la clave están en este repositorio.
