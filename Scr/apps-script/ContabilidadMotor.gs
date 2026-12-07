/**
 * ============================================================
 * AUTOMATIZACIÓN CONTABLE — MODELO DE CAUSACIÓN Y PARTIDA DOBLE
 * ============================================================
 */

function getIdContable_() {
  const id = CONFIG_SISTEMA.ID_ARCHIVO_CONTABLE;
  if (!id || id.indexOf('TU_ID_') === 0) {
    throw new Error('Configura CONFIG_SISTEMA.ID_ARCHIVO_CONTABLE en ConfigPlantilla.gs');
  }
  return id;
}

const HOJA_ORIGEN_FACT = CONFIG_SISTEMA.HOJAS_OPERATIVAS.FACTURACION;
const HOJA_DESTINO_DIARIO = CONFIG_SISTEMA.HOJAS_CONTABLE.LIBRO_DIARIO;
const HOJA_PAGOS_CLIENTES = CONFIG_SISTEMA.HOJAS_OPERATIVAS.PAGOS_CLIENTES;
const HOJA_MOVIMIENTOS = 'Registro_Movimientos';

const CUENTA_CAJA = CONFIG_SISTEMA.CUENTAS.CAJA;
const CUENTA_BANCOS = CONFIG_SISTEMA.CUENTAS.BANCOS;
const CUENTA_CARTERA = CONFIG_SISTEMA.CUENTAS.CARTERA_CLIENTES;
const CUENTA_INGRESOS_GRUPAL = CONFIG_SISTEMA.CUENTAS.INGRESOS_GRUPAL;
const CUENTA_INGRESOS_INDIVIDUAL = CONFIG_SISTEMA.CUENTAS.INGRESOS_INDIVIDUAL;
const TOLERANCIA_CUADRE = 1;

const PRIMERA_FILA_DATOS_DIARIO = 5;
const ULTIMA_FILA_RESERVADA_DIARIO = 3000;

const COLUMNAS_FACTURA = [
  'ID_Factura', 'Nombre_Cliente', 'Total_Grupal', 'Descuento_Sesiones',
  'Total_Individual', 'Total_A_Pagar', 'Estado_Aprobación', 'Estado_Pago_Auto',
  'Mes_Facturado', 'Año_Facturado'
];

const COLUMNAS_PAGO = ['ID_Pago', 'ID_Factura', 'Nombre_Cliente', 'Monto_Pagado', 'Metodo_Pago'];

function safeRegistrarError(origen, referencia, mensaje) {
  try {
    if (typeof registrarError === 'function') registrarError(origen, referencia, mensaje);
    else Logger.log('[' + origen + '] ' + referencia + ' -> ' + mensaje);
  } catch (e) {
    Logger.log('[' + origen + '] ' + referencia + ' -> ' + mensaje);
  }
}

function mapearColumnas(encabezados, nombres) {
  const idx = {};
  nombres.forEach(n => {
    const c = encabezados.indexOf(n);
    if (c === -1) throw new Error('No se encontró la columna requerida: ' + n);
    idx[n] = c;
  });
  return idx;
}

function crearContextoLibroDiario(hojaDiario) {
  const nFilas = ULTIMA_FILA_RESERVADA_DIARIO - PRIMERA_FILA_DATOS_DIARIO + 1;
  const datos = hojaDiario.getRange(PRIMERA_FILA_DATOS_DIARIO, 2, nFilas, 2).getValues();
  const set = new Set();
  let siguienteFilaLibre = -1;

  for (let i = 0; i < datos.length; i++) {
    if (datos[i][1]) set.add(datos[i][1]);
    if (siguienteFilaLibre === -1 && (datos[i][0] === '' || datos[i][0] === null)) {
      siguienteFilaLibre = PRIMERA_FILA_DATOS_DIARIO + i;
    }
  }
  return { set, siguienteFilaLibre };
}

function yaContabilizada(hojaDiario, comprobante, contexto) {
  if (contexto && contexto.set) return contexto.set.has(comprobante);
  const nFilas = ULTIMA_FILA_RESERVADA_DIARIO - PRIMERA_FILA_DATOS_DIARIO + 1;
  return hojaDiario.getRange(PRIMERA_FILA_DATOS_DIARIO, 3, nFilas, 1).getValues().some(r => r[0] === comprobante);
}

function escribirLineas(hojaDiario, comprobante, detalle, nombre, lineas, fechaAsiento, contexto) {
  let filaInicio = contexto ? contexto.siguienteFilaLibre : -1;
  if (!contexto) {
    const nFilas = ULTIMA_FILA_RESERVADA_DIARIO - PRIMERA_FILA_DATOS_DIARIO + 1;
    const fechas = hojaDiario.getRange(PRIMERA_FILA_DATOS_DIARIO, 2, nFilas, 1).getValues();
    for (let i = 0; i < fechas.length; i++) {
      if (fechas[i][0] === '' || fechas[i][0] === null) {
        filaInicio = PRIMERA_FILA_DATOS_DIARIO + i;
        break;
      }
    }
  }
  if (filaInicio === -1 || filaInicio + lineas.length - 1 > ULTIMA_FILA_RESERVADA_DIARIO) {
    throw new Error('Se agotaron las filas reservadas del Libro Diario.');
  }

  const fecha = fechaAsiento || new Date();
  lineas.forEach((linea, i) => {
    const fila = filaInicio + i;
    hojaDiario.getRange(fila, 4, 1, 1).setNumberFormat('@');
    hojaDiario.getRange(fila, 2, 1, 3).setValues([[fecha, comprobante, String(linea.cuenta)]]);
    hojaDiario.getRange(fila, 6, 1, 4).setValues([[detalle, nombre, linea.debe, linea.haber]]);
  });

  if (contexto) {
    contexto.siguienteFilaLibre += lineas.length;
    contexto.set.add(comprobante);
  }
  return true;
}

function extraerFactura(fila, idx) {
  const nombre = fila[idx.Nombre_Cliente];
  const totalGrupal = Number(fila[idx.Total_Grupal]) || 0;
  const descuento = Number(fila[idx.Descuento_Sesiones]) || 0;
  const totalIndividual = Number(fila[idx.Total_Individual]) || 0;
  const totalAPagar = Number(fila[idx.Total_A_Pagar]) || 0;
  if (!totalAPagar) return null;

  const mesFacturado = parseInt(fila[idx.Mes_Facturado], 10);
  const anoFacturado = parseInt(fila[idx.Año_Facturado], 10);
  const fechaCausacion = (mesFacturado && anoFacturado) ? new Date(anoFacturado, mesFacturado - 1, 1, 12, 0, 0) : new Date();

  return {
    nombre,
    creditoGrupal: Math.max(totalGrupal - descuento, 0),
    creditoIndividual: Math.max(totalIndividual, 0),
    totalAPagar,
    fechaCausacion
  };
}

function insertarAsientoCausacion(hojaDiario, idFactura, factura, comprobante, contexto) {
  const lineas = [{ cuenta: CUENTA_CARTERA, debe: factura.totalAPagar, haber: '' }];
  if (factura.creditoGrupal > 0) lineas.push({ cuenta: CUENTA_INGRESOS_GRUPAL, debe: '', haber: factura.creditoGrupal });
  if (factura.creditoIndividual > 0) lineas.push({ cuenta: CUENTA_INGRESOS_INDIVIDUAL, debe: '', haber: factura.creditoIndividual });
  if (lineas.length === 1) lineas.push({ cuenta: CUENTA_INGRESOS_GRUPAL, debe: '', haber: factura.totalAPagar });

  const sumaCreditos = lineas.slice(1).reduce((acc, l) => acc + (Number(l.haber) || 0), 0);
  if (Math.abs(sumaCreditos - factura.totalAPagar) > TOLERANCIA_CUADRE) {
    safeRegistrarError('insertarAsientoCausacion', idFactura, 'Descuadre en causación.');
    return false;
  }
  return escribirLineas(hojaDiario, comprobante, 'Causación factura ' + idFactura + ' - ' + factura.nombre, factura.nombre, lineas, factura.fechaCausacion, contexto);
}

function procesarFacturacion() {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (e) { safeRegistrarError('procesarFacturacion', 'lock', e.message); return; }

  try {
    const hojaOrigen = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_ORIGEN_FACT);
    const datos = hojaOrigen.getDataRange().getValues();
    const idx = mapearColumnas(datos[0], COLUMNAS_FACTURA);
    const mapaFacturas = {};
    for (let i = 1; i < datos.length; i++) {
      if (datos[i][idx.ID_Factura]) mapaFacturas[datos[i][idx.ID_Factura]] = datos[i];
    }

    const hojaDiario = SpreadsheetApp.openById(getIdContable_()).getSheetByName(HOJA_DESTINO_DIARIO);
    const contexto = crearContextoLibroDiario(hojaDiario);
    const resumen = { causadas: 0, pagadas: 0, omitidas: 0, errores: 0 };

    for (let i = 1; i < datos.length; i++) {
      const idF = datos[i][idx.ID_Factura];
      if (!idF) continue;
      try {
        const factura = extraerFactura(datos[i], idx);
        if (factura && datos[i][idx.Estado_Aprobación] === 'Aprobado' && !yaContabilizada(hojaDiario, idF + '-CXC', contexto)) {
          if (insertarAsientoCausacion(hojaDiario, idF, factura, idF + '-CXC', contexto)) resumen.causadas++;
          else resumen.omitidas++;
        }
      } catch (err) {
        resumen.errores++;
        safeRegistrarError('procesarFacturacion', idF, err.message);
      }
    }

    const hojaPagos = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_PAGOS_CLIENTES);
    if (hojaPagos && hojaPagos.getLastRow() > 1) {
      const datosPagos = hojaPagos.getDataRange().getValues();
      const idxPago = mapearColumnas(datosPagos[0], COLUMNAS_PAGO);
      for (let i = 1; i < datosPagos.length; i++) {
        const idPago = datosPagos[i][idxPago.ID_Pago];
        if (!idPago) continue;
        try {
          const idFactura = datosPagos[i][idxPago.ID_Factura];
          const nombre = datosPagos[i][idxPago.Nombre_Cliente] || '';
          const monto = Number(datosPagos[i][idxPago.Monto_Pagado]) || 0;
          const metodo = String(datosPagos[i][idxPago.Metodo_Pago] || '').trim().toLowerCase();
          if (!idFactura || monto <= 0) continue;

          const compPago = idPago + '-PAGO';
          if (yaContabilizada(hojaDiario, compPago, contexto)) continue;

          if (!yaContabilizada(hojaDiario, idFactura + '-CXC', contexto) && mapaFacturas[idFactura]) {
            const fac = extraerFactura(mapaFacturas[idFactura], idx);
            if (fac && insertarAsientoCausacion(hojaDiario, idFactura, fac, idFactura + '-CXC', contexto)) resumen.causadas++;
          }

          const ctaDestino = (metodo === 'caja' || metodo === 'efectivo') ? CUENTA_CAJA : CUENTA_BANCOS;
          const lineas = [
            { cuenta: ctaDestino, debe: monto, haber: '' },
            { cuenta: CUENTA_CARTERA, debe: '', haber: monto }
          ];
          if (escribirLineas(hojaDiario, compPago, 'Pago factura ' + idFactura + ' - ' + nombre, nombre, lineas, null, contexto)) resumen.pagadas++;
        } catch (err) {
          resumen.errores++;
          safeRegistrarError('procesarPagos', idPago, err.message);
        }
      }
    }
    Logger.log(JSON.stringify(resumen));
  } finally {
    lock.releaseLock();
  }
}

const SUFIJO_VERSION = '-V';
const SUFIJO_REVERSION = '-REV';

function obtenerUltimaVersion(setComprobantes, idBase, sufijoBase) {
  const base = idBase + '-' + sufijoBase;
  if (!setComprobantes.has(base)) return null;
  let version = 2, ultima = base;
  while (setComprobantes.has(base + SUFIJO_VERSION + version)) {
    ultima = base + SUFIJO_VERSION + version;
    version++;
  }
  return ultima;
}

function obtenerComprobanteActivo(setComprobantes, idBase, sufijoBase) {
  const ultima = obtenerUltimaVersion(setComprobantes, idBase, sufijoBase);
  if (!ultima) return null;
  return setComprobantes.has(ultima + SUFIJO_REVERSION) ? null : ultima;
}

function numeroVersion(comprobanteActivo, base) {
  if (comprobanteActivo === base) return 1;
  const m = comprobanteActivo.match(/-V(\d+)$/);
  return m ? parseInt(m[1], 10) : 1;
}

function leerLineasComprobante(hojaDiario, comprobante) {
  const nFilas = ULTIMA_FILA_RESERVADA_DIARIO - PRIMERA_FILA_DATOS_DIARIO + 1;
  const datos = hojaDiario.getRange(PRIMERA_FILA_DATOS_DIARIO, 2, nFilas, 8).getValues();
  const lineas = [];
  for (let i = 0; i < datos.length; i++) {
    if (datos[i][1] === comprobante) {
      lineas.push({ cuenta: datos[i][2], detalle: datos[i][4], tercero: datos[i][5], debe: datos[i][6], haber: datos[i][7] });
    }
  }
  return lineas;
}

function reversarComprobante(hojaDiario, comprobanteActivo, comprobanteReversion, motivo, contexto) {
  const lineasOriginales = leerLineasComprobante(hojaDiario, comprobanteActivo);
  if (!lineasOriginales.length) throw new Error('No se encontraron líneas para reversar de ' + comprobanteActivo);
  const lineasInvertidas = lineasOriginales.map(l => ({ cuenta: l.cuenta, debe: l.haber, haber: l.debe }));
  return escribirLineas(hojaDiario, comprobanteReversion, 'REVERSIÓN (' + motivo + ') de ' + comprobanteActivo, lineasOriginales[0].tercero || '', lineasInvertidas, null, contexto);
}

function sincronizarCausacionesFacturas(hojaDiario, contexto) {
  const setComprobantes = contexto.set;
  const hojaOrigen = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_ORIGEN_FACT);
  const datosFact = hojaOrigen.getDataRange().getValues();
  const idx = mapearColumnas(datosFact[0], COLUMNAS_FACTURA);
  const mapaActual = {};
  for (let i = 1; i < datosFact.length; i++) {
    if (datosFact[i][idx.ID_Factura]) mapaActual[datosFact[i][idx.ID_Factura]] = datosFact[i];
  }

  const idsConCausacion = new Set();
  setComprobantes.forEach(c => {
    if (typeof c !== 'string') return;
    if (c.endsWith('-CXC')) idsConCausacion.add(c.slice(0, -4));
    const m = c.match(/^(.+)-CXC-V\d+$/);
    if (m) idsConCausacion.add(m[1]);
  });

  const r = { corregidas: 0, reversadas: 0, errores: 0, log: [] };
  idsConCausacion.forEach(idFactura => {
    try {
      const filaActual = mapaActual[idFactura];
      const estadoAprob = filaActual ? filaActual[idx.Estado_Aprobación] : null;
      const facturaActual = filaActual ? extraerFactura(filaActual, idx) : null;
      const activo = obtenerComprobanteActivo(setComprobantes, idFactura, 'CXC');

      if (!activo) {
        const ultimo = obtenerUltimaVersion(setComprobantes, idFactura, 'CXC');
        if (ultimo && filaActual && facturaActual && estadoAprob === 'Aprobado') {
          const nuevoComp = idFactura + '-CXC' + SUFIJO_VERSION + (numeroVersion(ultimo, idFactura + '-CXC') + 1);
          if (insertarAsientoCausacion(hojaDiario, idFactura, facturaActual, nuevoComp, contexto)) {
            r.corregidas++;
            r.log.push(idFactura + ': recausada (' + nuevoComp + ')');
          }
        }
        return;
      }

      if (!filaActual || !facturaActual || estadoAprob !== 'Aprobado') {
        reversarComprobante(hojaDiario, activo, activo + SUFIJO_REVERSION, 'inactiva o eliminada', contexto);
        r.reversadas++;
        return;
      }

      const totalContab = leerLineasComprobante(hojaDiario, activo)
        .filter(l => String(l.cuenta) === CUENTA_CARTERA)
        .reduce((acc, l) => acc + (Number(l.debe) || 0), 0);

      if (Math.abs(totalContab - facturaActual.totalAPagar) > TOLERANCIA_CUADRE) {
        reversarComprobante(hojaDiario, activo, activo + SUFIJO_REVERSION, 'ajuste de valores', contexto);
        const nuevoComp = idFactura + '-CXC' + SUFIJO_VERSION + (numeroVersion(activo, idFactura + '-CXC') + 1);
        if (insertarAsientoCausacion(hojaDiario, idFactura, facturaActual, nuevoComp, contexto)) r.corregidas++;
      }
    } catch (err) {
      r.errores++;
      safeRegistrarError('sincronizarCausacionesFacturas', idFactura, err.message);
    }
  });
  return r;
}

function sincronizarTodo() {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (e) { safeRegistrarError('sincronizarTodo', 'lock', e.message); return; }
  try {
    const hojaDiario = SpreadsheetApp.openById(getIdContable_()).getSheetByName(HOJA_DESTINO_DIARIO);
    const contexto = crearContextoLibroDiario(hojaDiario);
    const rFact = sincronizarCausacionesFacturas(hojaDiario, contexto);
    Logger.log('Sincronización finalizada: ' + JSON.stringify(rFact));
  } finally {
    lock.releaseLock();
  }
}

function contabilizarDepreciacionPeriodo(ano, mes) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(getIdContable_());
    const hojaAux = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_CONTABLE.MODULOS_AUXILIARES);
    const hojaDiario = ss.getSheetByName(HOJA_DESTINO_DIARIO);
    const contexto = crearContextoLibroDiario(hojaDiario);
    const datos = hojaAux.getDataRange().getValues();

    let filaHeader = -1;
    for (let i = 0; i < datos.length; i++) {
      if (String(datos[i][1]).trim() === 'Activo' && String(datos[i][8]).indexOf('Contabilizada') !== -1) {
        filaHeader = i;
        break;
      }
    }
    if (filaHeader === -1) throw new Error('No se encontró el encabezado de activos fijos en ' + CONFIG_SISTEMA.HOJAS_CONTABLE.MODULOS_AUXILIARES);

    const fechaAsiento = new Date(ano, mes, 0, 12, 0, 0);
    const periodo = ano + String(mes).padStart(2, '0');

    for (let i = filaHeader + 1; i < datos.length; i++) {
      const nombre = String(datos[i][1] || '').trim();
      if (!nombre) break;
      const fechaCompra = datos[i][2];
      const valor = Number(datos[i][3]) || 0;
      const mensual = Number(datos[i][5]) || 0;
      const acumContab = Number(datos[i][8]) || 0;
      if (!(fechaCompra instanceof Date) || !valor || !mensual || fechaCompra > fechaAsiento) continue;

      const comprobante = 'DEP-' + nombre.replace(/\s+/g, '') + '-' + periodo;
      if (yaContabilizada(hojaDiario, comprobante, contexto)) continue;

      const dep = Math.min(mensual, valor - acumContab);
      if (dep <= 0) continue;

      const lineas = [
        { cuenta: CONFIG_SISTEMA.CUENTAS.DEPRECIACIONES, debe: dep, haber: '' },
        { cuenta: CONFIG_SISTEMA.CUENTAS.DEPRECIACION_ACUMULADA, debe: '', haber: dep }
      ];
      escribirLineas(hojaDiario, comprobante, 'Depreciación acumulada - ' + nombre, nombre, lineas, fechaAsiento, contexto);
      hojaAux.getRange(i + 1, 9).setValue(acumContab + dep);
    }
  } finally {
    lock.releaseLock();
  }
}
