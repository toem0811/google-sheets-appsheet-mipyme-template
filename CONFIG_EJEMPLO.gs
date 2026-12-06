/**
 * CONFIG_EJEMPLO.gs
 * Plantilla de configuración inicial para adaptar el sistema a una nueva MiPyME.
 * Duplica este archivo como CONFIG.gs (o integra estas variables en tu módulo principal)
 * y reemplaza todos los valores de ejemplo antes de pasar a producción.
 */

const CONFIG_NEGOCIO = {
  // Identidad general del negocio / plantilla
  NOMBRE_NEGOCIO: 'NOMBRE_DE_TU_EMPRESA',
  MONEDA: 'COP', // Ej.: COP, USD, MXN
  ZONA_HORARIA: 'America/Bogota',

  // IDs de archivos en Google Drive (extraídos de la URL entre /d/ y /edit)
  ID_HOJA_OPERATIVA: 'REEMPLAZAR_CON_ID_HOJA_OPERATIVA',
  ID_HOJA_CONTABLE: 'REEMPLAZAR_CON_ID_HOJA_CONTABLE',
  ID_PLANTILLA_DOCUMENTO: 'REEMPLAZAR_CON_ID_PLANTILLA_SLIDES_O_DOCS',
  ID_CARPETA_COMPROBANTES: 'REEMPLAZAR_CON_ID_CARPETA_DRIVE',

  // Correos administrativos y de notificación
  CORREO_ADMINISTRACION: 'admin@tu-empresa.com',
  CORREO_CONTABILIDAD: 'contabilidad@tu-empresa.com',

  // Rangos y estructura base de Libro_Diario
  PRIMERA_FILA_DATOS_DIARIO: 5,
  ULTIMA_FILA_RESERVADA_DIARIO: 3000,

  // Nombres de hojas / tablas principales (ajustar según el modelo de la MiPyME)
  HOJAS: {
    CLIENTES_O_USUARIOS: 'Clientes',
    SERVICIOS_O_AGENDA: 'Agenda_Servicios',
    FACTURACION: 'Control_Facturacion',
    PAGOS: 'Pagos_Registrados',
    LIBRO_DIARIO: 'Libro_Diario',
    LIBRO_MAYOR: 'Libro_Mayor',
    PLAN_CUENTAS: 'Plan_Cuentas'
  },

  // Códigos contables de ejemplo (adaptar al Plan de Cuentas local de la empresa)
  CUENTAS: {
    CAJA_GENERAL: '1105',
    BANCOS: '1110',
    CARTERA_CLIENTES: '1305',
    INGRESOS_SERVICIOS: '4135',
    CUENTAS_POR_PAGAR: '2205'
  }
};

const MESES_ES = [
  'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
  'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
];
