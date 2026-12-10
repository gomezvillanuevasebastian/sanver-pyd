# Sanver · Garantías

App web instalable (celular y tablet) para capturar y actualizar órdenes de trabajo directamente en la tabla
`MATRIZ` del Excel de garantías guardado en OneDrive / SharePoint. Usa Microsoft Graph con la cuenta de
Microsoft 365 de cada persona; ningún dato de la matriz se guarda en este repositorio.

- Altas: agrega la fila al final de la tabla, copia formatos y vuelve a poner las fórmulas (mes, año, tiempos,
  descripción, costo, horas hábiles) tomadas de las filas anteriores.
- Ediciones: solo escribe las celdas que cambiaron, después de confirmar que el folio sigue en esa fila.
- Sin señal: las altas quedan en el teléfono y se envían al volver la conexión (sin duplicar folios).
- Listas (estatus, empresa, responsable, tipo de servicio) se leen de la hoja `VALIDACION DATOS`.

Configuración: `config.js` (`clientId` y `tenantId` del registro en Microsoft Entra, tipo SPA, con
URI de redirección `https://gomezvillanuevasebastian.github.io/sanver-pyd/garantias/`).
