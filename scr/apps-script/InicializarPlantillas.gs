/**
 * ============================================================
 * INICIALIZADOR AUTOMÁTICO DE PLANTILLAS (OPERATIVA Y CONTABLE)
 * ------------------------------------------------------------
 * Crea las hojas faltantes y configura encabezados base en:
 *  1) Libro Operativo  -> inicializarPlantillaOperativa()
 *  2) Libro Contable   -> inicializarPlantillaContable()
 *
 * Reglas de seguridad:
 *  - No borra ni sobrescribe hojas que ya existan con datos.
 *  - Si una hoja ya tiene encabezados en la fila 1, respeta su
 *    estructura y solo reporta qué se creó o completó.
 * ============================================================
 */

function agregarMenuInicializacion_() {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('🛠️ Inicializar Plantilla')
      .addItem('Crear/Completar Hojas Operativas', 'inicializarPlantillaOperativa')
      .addItem('Crear/Completar Hojas Contables', 'inicializarPlantillaContable')
      .addToUi();
  } catch (e) {
    // Ignorar si se ejecuta fuera de un contexto de UI
  }
}

function ip_asegurarHoja_(ss, nombre, encabezados, filasEjemplo) {
  let hoja = ss.getSheetByName(nombre);
  let creada = false;

  if (!hoja) {
    hoja = ss.insertSheet(nombre);
    creada = true;
  }

  const ultimaCol = Math.max(hoja.getLastColumn(), encabezados.length);
  const fila1Actual = hoja.getLastRow() >= 1 && ultimaCol >= 1
    ? hoja.getRange(1, 1, 1, ultimaCol).getValues()[0]
    : [];
  const tieneEncabezados = fila1Actual.some(c => c !== '' && c !== null);

  if (!tieneEncabezados && encabezados.length > 0) {
    hoja.getRange(1, 1, 1, encabezados.length)
      .setValues([encabezados])
      .setFontWeight('bold');
    hoja.setFrozenRows(1);
  }

  const tieneDatosDebajo = hoja.getLastRow() > 1;
  if (!tieneDatosDebajo && Array.isArray(filasEjemplo) && filasEjemplo.length > 0) {
    hoja.getRange(2, 1, filasEjemplo.length, encabezados.length).setValues(filasEjemplo);
  }

  return creada ? 'creada' : (!tieneEncabezados ? 'encabezados añadidos' : 'ya existía');
}

function inicializarPlantillaOperativa() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const H = CONFIG_SISTEMA.HOJAS_OPERATIVAS;

  const definiciones = [
    {
      nombre: H.ALTAS_FORM,
      headers: [
        'Marca_Temporal', 'Nombre_Cliente', 'Fecha_Nacimiento', 'Zona_Barrio',
        'Nivel', 'Referencia_Institucion', 'Contacto_Responsable', 'Telefono_Contacto',
        'Correo_Contacto', 'Modalidad', 'Items_Lista', 'Grupo_Principal',
        'Procesado', 'ID_Generado'
      ],
      ejemplos: []
    },
    {
      nombre: H.CLIENTES,
      headers: [
        'ID_Cliente', 'Nombre_Cliente', 'Fecha_Nacimiento', 'Zona_Barrio',
        'Nivel', 'Referencia_Institucion', 'Contacto_Responsable', 'Telefono_Contacto',
        'Correo_Contacto', 'Modalidad', 'Fecha_Ingreso', 'Estado',
        'Fecha_Retiro', 'Motivo_Retiro', 'Grupo_Principal',
        'Grupo_1', 'Grupo_2', 'Item_Extra'
      ],
      ejemplos: [
        ['CLI-0001', 'Cliente Ejemplo', new Date(), 'Centro', 'Inicial', '', 'Contacto Ejemplo', '3000000000', 'cliente@ejemplo.com', 'Mixta', new Date(), 'Activo', '', '', 'GRP-01', 'GRP-01', '', '']
      ]
    },
    {
      nombre: H.PRECIOS_TARIFAS,
      headers: ['ID_Grupo_o_Concepto', 'Tipo', 'Descripcion', 'Valor_Por_Sesion', 'Sesiones_Mes'],
      ejemplos: [
        ['GRP-01', 'Grupo', 'Grupo base mensual', 25000, 4],
        ['SRV-IND', 'Individual', 'Sesión individual por hora', 40000, 0]
      ]
    },
    {
      nombre: H.AGENDA_GRUPAL,
      headers: ['ID_Grupo', 'Sesión_Número', 'Fecha', 'Hora_Inicio', 'Responsable_1', 'Responsable_2', 'Nombre_Reemplazo', 'Notas'],
      ejemplos: []
    },
    {
      nombre: H.ASISTENCIA_GRUPAL,
      headers: ['ID_Cliente', 'Nombre_Cliente', 'ID_Grupo', 'Sesión_Número', 'Planifica_Asistir', 'Fecha_Sesion', 'Mes_Periodo', 'Año_Periodo'],
      ejemplos: []
    },
    {
      nombre: H.SERVICIOS_INDIVIDUALES,
      headers: ['ID_Cliente', 'Nombre_Cliente', 'Concepto', 'Fecha', 'Hora_Inicio', 'Horas_Servicio', 'Valor_Hora', 'Total_Servicio', 'Mes_Periodo', 'Año_Periodo'],
      ejemplos: []
    },
    {
      nombre: H.FACTURACION,
      headers: [
        'ID_Factura', 'ID_Cliente', 'Nombre_Cliente', 'Mes_Facturado', 'Año_Facturado',
        'Total_Grupal', 'Descuento_Sesiones', 'Total_Individual', 'Total_A_Pagar',
        'Estado_Aprobación', 'Estado_Pago_Auto', 'Saldo_Pendiente',
        'Fecha_Limite_Pago', 'Fecha_Envio', 'Link_PDF'
      ],
      ejemplos: []
    },
    {
      nombre: H.PAGOS_CLIENTES,
      headers: ['ID_Pago', 'ID_Factura', 'Nombre_Cliente', 'Fecha_Pago', 'Monto_Pagado', 'Metodo_Pago', 'Soporte', 'Notas'],
      ejemplos: []
    },
    {
      nombre: H.PROVEEDORES,
      headers: ['ID_Proveedor', 'Nombre_Proveedor', 'Especialidad', 'Telefono_Proveedor', 'Correo_Proveedor', 'Estado'],
      ejemplos: []
    },
    {
      nombre: H.CONTROL_PROVEEDORES,
      headers: [
        'ID_Volante', 'ID_Proveedor', 'Nombre_Proveedor', 'Mes_Pagado', 'Año_Pagado',
        'Monto_Grupal', 'Monto_Individual', 'Total_A_Pagar', 'Estado_Aprobación',
        'Estado_Pago_Auto', 'Saldo_Pendiente', 'Fecha_Envio', 'Link_PDF'
      ],
      ejemplos: []
    },
    {
      nombre: H.PAGOS_PROVEEDORES,
      headers: ['ID_Pago', 'ID_Volante', 'Nombre_Proveedor', 'Fecha_Pago', 'Monto_Pagado', 'Metodo_Pago', 'Soporte', 'Notas'],
      ejemplos: []
    },
    {
      nombre: H.CONTROL_GASTOS,
      headers: ['Mes', 'Concepto_General', 'Detalle', 'Monto_Presupuestado', 'Monto_Ejecutado'],
      ejemplos: []
    },
    {
      nombre: H.LOG_ERRORES,
      headers: ['Fecha', 'Función', 'Referencia', 'Error'],
      ejemplos: []
    },
    {
      nombre: H.LOG_SINCRONIZACION,
      headers: ['Fecha', 'Resumen', 'Detalle'],
      ejemplos: []
    }
  ];

  const resumen = definiciones.map(d => d.nombre + ': ' + ip_asegurarHoja_(ss, d.nombre, d.headers, d.ejemplos));
  ui.alert('Plantilla Operativa lista:\n\n' + resumen.join('\n'));
}

function inicializarPlantillaContable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const H = CONFIG_SISTEMA.HOJAS_CONTABLE;
  const C = CONFIG_SISTEMA.CUENTAS;

  const definiciones = [
    {
      nombre: H.LIBRO_DIARIO,
      headers: [
        'Ref', 'Fecha', 'Comprobante', 'Código cuenta', 'Nombre cuenta',
        'Detalle', 'Tercero', 'Debe', 'Haber', 'Mes', 'Año'
      ],
      ejemplos: []
    },
    {
      nombre: H.LIBRO_MAYOR,
      headers: ['Código cuenta', 'Nombre cuenta', 'Saldo inicial', 'Débitos', 'Créditos', 'Saldo final'],
      ejemplos: [
        [C.CAJA, 'Caja', 0, 0, 0, 0],
        [C.BANCOS, 'Bancos', 0, 0, 0, 0],
        [C.CARTERA_CLIENTES, 'Clientes / Cartera', 0, 0, 0, 0],
        [C.DEPRECIACION_ACUMULADA, 'Depreciación acumulada', 0, 0, 0, 0],
        [C.CUENTAS_POR_PAGAR_PROV, 'Cuentas por pagar', 0, 0, 0, 0],
        [C.INGRESOS_GRUPAL, 'Ingresos servicios grupales', 0, 0, 0, 0],
        [C.INGRESOS_INDIVIDUAL, 'Ingresos servicios individuales', 0, 0, 0, 0],
        [C.HONORARIOS_GRUPAL, 'Honorarios servicios grupales', 0, 0, 0, 0],
        [C.HONORARIOS_INDIVIDUAL, 'Honorarios servicios individuales', 0, 0, 0, 0],
        [C.DEPRECIACIONES, 'Depreciaciones', 0, 0, 0, 0]
      ]
    },
    {
      nombre: H.ESTADOS_FINANCIEROS,
      headers: ['Concepto', 'Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic', 'Total Año'],
      ejemplos: [
        ['Total Ingresos', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
        ['Total Gastos y Costos', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
        ['Utilidad Neta', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]
      ]
    },
    {
      nombre: H.CHECKLIST_CIERRE,
      headers: ['Actividad de Cierre', 'Responsable', 'Estado', 'Observaciones'],
      ejemplos: [
        ['Conciliación Caja y Bancos', 'Administración', 'Pendiente', ''],
        ['Revisión de facturas y pagos del periodo', 'Administración', 'Pendiente', ''],
        ['Revisión de causaciones de proveedores', 'Contabilidad', 'Pendiente', ''],
        ['Validación de depreciaciones y reversión de ajustes', 'Contabilidad', 'Pendiente', '']
      ]
    },
    {
      nombre: H.MODULOS_AUXILIARES,
      headers: ['ID_Activo', 'Activo', 'Fecha_Compra', 'Valor_Compra', 'Vida_Util_Meses', 'Depreciacion_Mensual', 'Depreciacion_Acumulada', 'Valor_En_Libros', 'Depreciacion_Contabilizada'],
      ejemplos: []
    },
    {
      nombre: H.LOG_ERRORES,
      headers: ['Fecha', 'Función', 'Referencia', 'Error'],
      ejemplos: []
    }
  ];

  const resumen = definiciones.map(d => d.nombre + ': ' + ip_asegurarHoja_(ss, d.nombre, d.headers, d.ejemplos));
  ui.alert('Plantilla Contable lista:\n\n' + resumen.join('\n'));
}
