/* Configuración de la conexión con Microsoft 365.
   clientId y tenantId salen del registro de la app en Microsoft Entra (no son secretos).
   Mientras estén vacíos, la app pide pegarlos en la pantalla de configuración. */
window.SANVER_CFG = {
  clientId: '',
  tenantId: '',
  tabla: 'MATRIZ',
  hojaListas: 'VALIDACION DATOS',
  filasRecientes: 250
};
