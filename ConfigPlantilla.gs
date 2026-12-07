/**
 * ============================================================
 * CONFIGURACIÓN GENERAL DE LA PLANTILLA (APPS SCRIPT)
 * ------------------------------------------------------------
 * Centraliza los parámetros editables de la solución para evitar
 * tener valores fijos repartidos en múltiples archivos .gs.
 * ============================================================
 */

const CONFIG_SISTEMA = {
  // Nombre genérico de la organización o negocio en correos y reportes
  NOMBRE_EMPRESA: 'Mi Negocio / Organización',
  CORREO_ADMINISTRACION: 'administracion@tunegocio.com',
  ZONA_HORARIA: 'GMT-5',

  // ID del archivo contable central (entre /d/ y /edit en la URL de Google Sheets)
  // Déjalo vacío o configura un ID válido antes de ejecutar procesos contables.
  ID_ARCHIVO_CONTABLE: 'TU_ID_ARCHIVO_CONTABLE_AQUI',

  // ID de plantilla de presentación (Google Slides) para generar PDFs con tablas
  ID_PLANTILLA_PDF_SLIDES: 'TU_ID_PLANTILLA_SLIDES_AQUI',

  // ID de archivo de imagen (logo) en Google Drive para correos HTML (opcional)
  ID_LOGO_DRIVE: '',

  // Nombres de hojas del archivo operativo (Agenda / Facturación / Cobros)
  HOJAS_OPERATIVAS: {
    ALTAS_FORM: 'BD_Altas_Forms',
    CLIENTES: 'BD_Clientes',
    PRECIOS_TARIFAS: 'Config_Tarifas',
    AGENDA_GRUPAL: 'Agenda_Grupal',
    ASISTENCIA_GRUPAL: 'Agenda_Asistencia',
    SERVICIOS_INDIVIDUALES: 'Agenda_Servicios_Individuales',
    FACTURACION: 'Control_Facturacion',
    PAGOS_CLIENTES: 'Pagos_Registrados',
    PROVEEDORES: 'BD_Proveedores',
    CONTROL_PROVEEDORES: 'Control_Pago_Proveedores',
    PAGOS_PROVEEDORES: 'Registro_Pagos_Proveedores',
    CONTROL_GASTOS: 'Control_Gastos',
    LOG_ERRORES: 'Log_Errores',
    LOG_SINCRONIZACION: 'Log_Sincronizacion'
  },

  // Nombres de hojas del archivo contable
  HOJAS_CONTABLE: {
    LIBRO_DIARIO: 'Libro_Diario',
    LIBRO_MAYOR: 'Libro_Mayor',
    ESTADOS_FINANCIEROS: 'Estados_Financieros',
    CHECKLIST_CIERRE: 'Checklist_Cierre',
    MODULOS_AUXILIARES: 'Modulos_Auxiliares',
    LOG_ERRORES: 'Log_Errores'
  },

  // Cuentas contables (ajustables al PUC de tu país/empresa)
  CUENTAS: {
    CAJA: '1105',
    BANCOS: '1110',
    CARTERA_CLIENTES: '1305',
    DEPRECIACION_ACUMULADA: '1592',
    CUENTAS_POR_PAGAR_PROV: '2335',
    INGRESOS_GRUPAL: '4135',
    INGRESOS_INDIVIDUAL: '4140',
    HONORARIOS_GRUPAL: '5105',
    HONORARIOS_INDIVIDUAL: '5106',
    DEPRECIACIONES: '5155'
  },

  // Carpetas en Google Drive para organización automática
  CARPETAS_DRIVE: {
    FACTURAS_RAIZ: 'Facturas_Emitidas',
    VOLANTES_RAIZ: 'Volantes_Pago',
    BACKUPS_OCULTA: '.Backups_Sistema'
  }
};
