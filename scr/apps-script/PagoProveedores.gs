/**
 * ============================================================
 * PAGO A PROVEEDORES / COLABORADORES — GENÉRICO
 * ------------------------------------------------------------
 * Genera volantes o liquidaciones mensuales a partir de la hoja
 * de control de gastos, asigna reemplazos ocasionales si aplica
 * y contabiliza causación (-CXP) y pagos (-PAGO) en el diario.
 * ============================================================
 */

const HOJA_CONTROL_GASTOS_PROV = CONFIG_SISTEMA.HOJAS_OPERATIVAS.CONTROL_GASTOS;
const HOJA_CONTROL_PAGOS_PROV = CONFIG_SISTEMA.HOJAS_OPERATIVAS.CONTROL_PROVEEDORES;
const HOJA_BD_PROVEEDORES = CONFIG_SISTEMA.HOJAS_OPERATIVAS.PROVEEDORES;
const HOJA_REGISTRO_PAGOS_PROV = CONFIG_SISTEMA.HOJAS_OPERATIVAS.PAGOS_PROVEEDORES;
const HOJA_AGENDA_GRUPAL_PROV = CONFIG_SISTEMA.HOJAS_OPERATIVAS.AGENDA_GRUPAL;

const PRIMERA_FILA_RESUMEN_MES = 24;
const COL_PAGO_REEMPLAZO_RESUMEN = 8;
const COL_EXCEDENTE_UTILIDAD_RESUMEN = 22;

const CUENTA_HONORARIOS_GRUPAL = CONFIG_SISTEMA.CUENTAS.HONORARIOS_GRUPAL;
const CUENTA_HONORARIOS_INDIVIDUAL = CONFIG_SISTEMA.CUENTAS.HONORARIOS_INDIVIDUAL;
const CUENTA_POR_PAGAR_PROV = CONFIG_SISTEMA.CUENTAS.CUENTAS_POR_PAGAR_PROV;
const CUENTA_BANCOS_PROV = CONFIG_SISTEMA.CUENTAS.BANCOS;

// Claves en minúsculas y sin tildes. Ajusta las columnas según tu hoja de resumen.
const COLUMNAS_RESUMEN_POR_PROVEEDOR = {
  'proveedor_1': { grpCol: 6, indCol: 11 },
  'proveedor_2': { grpCol: 7, indCol: 13 },
  'proveedor_3': { grpCol: null, indCol: 15 },
  'proveedor_4': { grpCol: null, indCol: 17 }
};

const COLUMNAS_VOLANTE_PROV = [
  'ID_Volante',
  'Nombre_Proveedor',
  'Monto_Grupal',
  'Monto_Individual',
  'Total_A_Pagar',
  'Estado_Aprobación'
];

const COLUMNAS_PAGO_PROV = [
  'ID_Pago',
  'ID_Volante',
  'Nombre_Proveedor',
  'Fecha_Pago',
  'Monto_Pagado'
];

function claveProveedor_(nombre, mapa) {
  const normalizado = String(nombre || '').trim().toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ');
  if (Object.prototype.hasOwnProperty.call(mapa, normalizado)) return normalizado;
  const primerNombre = normalizado.split(' ')[0];
  if (Object.prototype.hasOwnProperty.call(mapa, primerNombre)) return primerNombre;
  return normalizado;
}

function buscarNombreReemplazo_(hojaAgenda, mes, ano) {
  const datos = hojaAgenda.getDataRange().getValues();
  const encabezados = datos[0];
  const idxFecha = encabezados.indexOf('Fecha');
  const idxReemplazo = encabezados.indexOf('Nombre_Reemplazo');
  if (idxFecha === -1 || idxReemplazo === -1) return null;

  for (let i = 1; i < datos.length; i++) {
    const fecha = datos[i][idxFecha];
    const nombreRep = datos[i][idxReemplazo];
    if (nombreRep && fecha instanceof Date && (fecha.getMonth() + 1) === mes && fecha.getFullYear() === ano) {
      return nombreRep.toString().trim();
    }
  }
  return null;
}

function detectarSesionesSinCobertura_(hojaAgenda, mes, ano) {
  const datos = hojaAgenda.getDataRange().getValues();
  const encabezados = datos[0];
  const idxGrupo = encabezados.indexOf('ID_Grupo');
  const idxSesion = encabezados.indexOf('Sesión_Número');
  const idxFecha = encabezados.indexOf('Fecha');
  const idxResp1 = encabezados.indexOf('Responsable_1');
  const idxResp2 = encabezados.indexOf('Responsable_2');
  const idxReemplazo = encabezados.indexOf('Nombre_Reemplazo');

  if ([idxGrupo, idxSesion, idxFecha, idxResp1, idxResp2, idxReemplazo].some(i => i === -1)) {
    return [];
  }

  const sinCobertura = [];
  for (let i = 1; i < datos.length; i++) {
    const fecha = datos[i][idxFecha];
    if (!(fecha instanceof Date)) continue;
    if ((fecha.getMonth() + 1) !== mes || fecha.getFullYear() !== ano) continue;

    const r1 = String(datos[i][idxResp1] || '').trim().toLowerCase();
    const r2 = String(datos[i][idxResp2] || '').trim().toLowerCase();
    const rep = datos[i][idxReemplazo];

    if (r1 === 'reemplazo' && r2 === 'reemplazo' && !rep) {
      const fStr = Utilities.formatDate(fecha, CONFIG_SISTEMA.ZONA_HORARIA, 'dd/MM/yyyy');
      sinCobertura.push(datos[i][idxGrupo] + ' - Sesión ' + datos[i][idxSesion] + ' (' + fStr + ')');
    }
  }
  return sinCobertura;
}

function primeraFilaLibreControlPago_(hoja) {
  const totalFilas = hoja.getMaxRows();
  const datos = hoja.getRange(2, 1, totalFilas - 1, 1).getValues();
  for (let i = 0; i < datos.length; i++) {
    if (!datos[i][0]) return i + 2;
  }
  return totalFilas + 1;
}

function obtenerCarpetaDestinoVolantes_(mes, ano) {
  const nombresMeses = ['01-Enero', '02-Febrero', '03-Marzo', '04-Abril', '05-Mayo', '06-Junio',
    '07-Julio', '08-Agosto', '09-Septiembre', '10-Octubre', '11-Noviembre', '12-Diciembre'];
  const raiz = obtenerOCrearCarpeta(DriveApp.getRootFolder(), CONFIG_SISTEMA.CARPETAS_DRIVE.VOLANTES_RAIZ);
  const carpetaAno = obtenerOCrearCarpeta(raiz, ano.toString());
  return obtenerOCrearCarpeta(carpetaAno, nombresMeses[mes - 1]);
}

function generarVolantesPago() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  const respMes = ui.prompt('Volantes de Pago', 'Mes a pagar (1-12):', ui.ButtonSet.OK_CANCEL);
  const respAno = ui.prompt('Volantes de Pago', 'Año a pagar (Ej: 2026):', ui.ButtonSet.OK_CANCEL);
  if (respMes.getSelectedButton() !== ui.Button.OK || respAno.getSelectedButton() !== ui.Button.OK) return;

  const mes = parseInt(respMes.getResponseText(), 10);
  const ano = parseInt(respAno.getResponseText(), 10);

  const hojaGastos = ss.getSheetByName(HOJA_CONTROL_GASTOS_PROV);
  const hojaPago = ss.getSheetByName(HOJA_CONTROL_PAGOS_PROV);
  const hojaProv = ss.getSheetByName(HOJA_BD_PROVEEDORES);
  if (!hojaGastos || !hojaPago || !hojaProv) {
    ui.alert('Verifica que existan las hojas de control de gastos, control de pagos y proveedores.');
    return;
  }

  const filaResumen = PRIMERA_FILA_RESUMEN_MES + (mes - 1);
  const montoGrupalPorProv = {};
  const montoIndividualPorProv = {};

  Object.keys(COLUMNAS_RESUMEN_POR_PROVEEDOR).forEach(clave => {
    const cols = COLUMNAS_RESUMEN_POR_PROVEEDOR[clave];
    montoGrupalPorProv[clave] = cols.grpCol ? Number(hojaGastos.getRange(filaResumen, cols.grpCol).getValue()) || 0 : 0;
    montoIndividualPorProv[clave] = cols.indCol ? Number(hojaGastos.getRange(filaResumen, cols.indCol).getValue()) || 0 : 0;
  });

  let alertaReemplazo = null;
  let excedenteUtilidad = 0;
  let sesionesSinCobertura = [];

  try {
    const hojaAgenda = ss.getSheetByName(HOJA_AGENDA_GRUPAL_PROV);
    const pagoReemplazoTotal = Number(hojaGastos.getRange(filaResumen, COL_PAGO_REEMPLAZO_RESUMEN).getValue()) || 0;
    excedenteUtilidad = Number(hojaGastos.getRange(filaResumen, COL_EXCEDENTE_UTILIDAD_RESUMEN).getValue()) || 0;
    if (hojaAgenda) sesionesSinCobertura = detectarSesionesSinCobertura_(hojaAgenda, mes, ano);

    if (hojaAgenda && pagoReemplazoTotal > 0) {
      const nombreReemplazo = buscarNombreReemplazo_(hojaAgenda, mes, ano);
      if (!nombreReemplazo) {
        alertaReemplazo = 'Hay Pago Reemplazo = $' + pagoReemplazoTotal.toLocaleString() + ' en ' + mes + '/' + ano +
          ', pero no se encontró Nombre_Reemplazo en la agenda.';
        safeRegistrarError('generarVolantesPago', 'Reemplazo', alertaReemplazo);
      } else {
        const profDatos = hojaProv.getDataRange().getValues();
        const idxProvVerif = obtenerMapaEncabezados(hojaProv);
        let activo = false;
        for (let v = 1; v < profDatos.length; v++) {
          const nProv = profDatos[v][idxProvVerif['Nombre_Proveedor']];
          const estProv = profDatos[v][idxProvVerif['Estado']];
          if (nProv && nProv.toString().trim().toLowerCase() === nombreReemplazo.toLowerCase()) {
            if (estProv === 'Activo') activo = true;
            else alertaReemplazo = 'El proveedor "' + nombreReemplazo + '" no está Activo.';
            break;
          }
        }
        if (activo) {
          const claveRep = claveProveedor_(nombreReemplazo, COLUMNAS_RESUMEN_POR_PROVEEDOR);
          montoGrupalPorProv[claveRep] = (montoGrupalPorProv[claveRep] || 0) + pagoReemplazoTotal;
        } else if (!alertaReemplazo) {
          alertaReemplazo = 'El proveedor "' + nombreReemplazo + '" no está registrado en ' + HOJA_BD_PROVEEDORES + '.';
          safeRegistrarError('generarVolantesPago', 'Reemplazo', alertaReemplazo);
        }
      }
    }
  } catch (errRep) {
    alertaReemplazo = errRep.message;
    safeRegistrarError('generarVolantesPago', 'Reemplazo', errRep.message);
  }

  const profDatos = hojaProv.getDataRange().getValues();
  const idxProv = obtenerMapaEncabezados(hojaProv);
  const pagoDatos = hojaPago.getDataRange().getValues();
  const idxPago = obtenerMapaEncabezados(hojaPago);

  const volantesExistentes = {};
  let maxConsecutivo = 0;
  for (let i = 1; i < pagoDatos.length; i++) {
    const idVol = pagoDatos[i][idxPago['ID_Volante']];
    if (idVol) {
      const partes = idVol.toString().split('-');
      const num = parseInt(partes[partes.length - 1], 10);
      if (!isNaN(num) && num > maxConsecutivo) maxConsecutivo = num;
    }
    const idProvFila = pagoDatos[i][idxPago['ID_Proveedor']];
    if (idProvFila && parseInt(pagoDatos[i][idxPago['Mes_Pagado']], 10) === mes && parseInt(pagoDatos[i][idxPago['Año_Pagado']], 10) === ano) {
      volantesExistentes[idProvFila] = {
        fila: i + 1,
        estado: pagoDatos[i][idxPago['Estado_Aprobación']],
        enviada: !!pagoDatos[i][idxPago['Fecha_Envio']]
      };
    }
  }

  let consecutivo = maxConsecutivo + 1;
  const periodoStr = 'PAG-' + ano + '-' + String(mes).padStart(2, '0') + '-';
  let nuevos = 0, actualizados = 0, omitidos = 0, errores = 0;

  for (let i = 1; i < profDatos.length; i++) {
    const nombreProveedor = profDatos[i][idxProv['Nombre_Proveedor']];
    const idProveedor = profDatos[i][idxProv['ID_Proveedor']];
    if (!idProveedor || profDatos[i][idxProv['Estado']] !== 'Activo') continue;

    try {
      const clave = claveProveedor_(nombreProveedor, COLUMNAS_RESUMEN_POR_PROVEEDOR);
      const mGrupal = montoGrupalPorProv[clave] || 0;
      const mInd = montoIndividualPorProv[clave] || 0;
      const total = mGrupal + mInd;
      if (total <= 0) continue;

      const existente = volantesExistentes[idProveedor];
      if (existente) {
        if (existente.estado === 'Aprobado' || existente.enviada) {
          omitidos++;
          continue;
        }
        hojaPago.getRange(existente.fila, idxPago['Monto_Grupal'] + 1, 1, 3).setValues([[mGrupal, mInd, total]]);
        actualizados++;
      } else {
        const idVolante = periodoStr + String(consecutivo).padStart(3, '0');
        const filaDestino = primeraFilaLibreControlPago_(hojaPago);
        hojaPago.getRange(filaDestino, 1, 1, 9).setValues([[
          idVolante, idProveedor, nombreProveedor, mes, ano, mGrupal, mInd, total, 'Pendiente'
        ]]);
        consecutivo++;
        nuevos++;
      }
    } catch (err) {
      errores++;
      safeRegistrarError('generarVolantesPago', nombreProveedor, err.message);
    }
  }

  let msg = 'Volantes ' + mes + '/' + ano + ' — Nuevos: ' + nuevos + ' | Actualizados: ' + actualizados + ' | Omitidos: ' + omitidos;
  if (alertaReemplazo) msg += '\n\n🔶 ' + alertaReemplazo;
  if (excedenteUtilidad > 0) msg += '\n\n💰 Excedente a utilidad: $' + excedenteUtilidad.toLocaleString();
  if (sesionesSinCobertura.length > 0) msg += '\n\n🚨 Sesiones sin cobertura:\n' + sesionesSinCobertura.join('\n');
  if (errores > 0) msg += '\n\n⚠️ ' + errores + ' error(es) — revisa Log_Errores.';
  ui.alert(msg);
}

function enviarVolantesAprobados() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaPago = ss.getSheetByName(HOJA_CONTROL_PAGOS_PROV);
  const hojaProv = ss.getSheetByName(HOJA_BD_PROVEEDORES);
  const idxPago = obtenerMapaEncabezados(hojaPago);
  const idxProv = obtenerMapaEncabezados(hojaProv);

  const mapaCorreos = {};
  const profDatos = hojaProv.getDataRange().getValues();
  for (let i = 1; i < profDatos.length; i++) {
    if (profDatos[i][idxProv['ID_Proveedor']]) {
      mapaCorreos[profDatos[i][idxProv['ID_Proveedor']]] = profDatos[i][idxProv['Correo_Proveedor']];
    }
  }

  const nombresMeses = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
    'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
  const datos = hojaPago.getDataRange().getValues();
  let enviados = 0, errores = 0;

  for (let i = 1; i < datos.length; i++) {
    const idVolante = datos[i][idxPago['ID_Volante']];
    let docId = null;
    try {
      if (datos[i][idxPago['Estado_Aprobación']] !== 'Aprobado' || datos[i][idxPago['Fecha_Envio']]) continue;

      const idProv = datos[i][idxPago['ID_Proveedor']];
      const nombreProv = datos[i][idxPago['Nombre_Proveedor']];
      const mesPagado = datos[i][idxPago['Mes_Pagado']];
      const anoPagado = datos[i][idxPago['Año_Pagado']];
      const mGrupal = datos[i][idxPago['Monto_Grupal']];
      const mInd = datos[i][idxPago['Monto_Individual']];
      const total = datos[i][idxPago['Total_A_Pagar']];
      const correo = mapaCorreos[idProv];

      if (!correo) throw new Error('Proveedor sin correo registrado (' + nombreProv + ')');

      const doc = DocumentApp.create('Temp_' + idVolante);
      docId = doc.getId();
      const body = doc.getBody();
      body.appendParagraph(CONFIG_SISTEMA.NOMBRE_EMPRESA).setHeading(DocumentApp.ParagraphHeading.TITLE);
      body.appendParagraph('Volante de Pago — ' + idVolante).setHeading(DocumentApp.ParagraphHeading.HEADING1);
      body.appendParagraph('Proveedor: ' + nombreProv);
      body.appendParagraph('Periodo: ' + nombresMeses[mesPagado - 1] + ' ' + anoPagado);
      body.appendTable([
        ['Concepto', 'Valor'],
        ['Servicio Grupal', '$' + Number(mGrupal).toLocaleString()],
        ['Servicio Individual', '$' + Number(mInd).toLocaleString()],
        ['TOTAL A PAGAR', '$' + Number(total).toLocaleString()]
      ]);
      doc.saveAndClose();

      const blobPDF = DriveApp.getFileById(docId).getAs(MimeType.PDF).setName(idVolante + '.pdf');
      const archivoPDF = obtenerCarpetaDestinoVolantes_(mesPagado, anoPagado).createFile(blobPDF);

      MailApp.sendEmail({
        to: correo,
        subject: 'Volante de Pago - ' + idVolante,
        body: 'Hola ' + nombreProv + ',\n\nAdjuntamos tu volante ' + idVolante + ' (' + nombresMeses[mesPagado - 1] + ' ' + anoPagado +
          ').\nTotal a pagar: $' + Number(total).toLocaleString() + '\n\n' + CONFIG_SISTEMA.NOMBRE_EMPRESA,
        attachments: [blobPDF]
      });

      hojaPago.getRange(i + 1, idxPago['Fecha_Envio'] + 1).setValue(new Date());
      hojaPago.getRange(i + 1, idxPago['Link_PDF'] + 1).setValue(archivoPDF.getUrl());
      enviados++;
    } catch (err) {
      errores++;
      safeRegistrarError('enviarVolantesAprobados', idVolante, err.message);
    } finally {
      if (docId) {
        try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) { /* ignorar */ }
      }
    }
  }

  SpreadsheetApp.getUi().alert('Volantes enviados: ' + enviados + (errores > 0 ? '\n⚠️ Errores: ' + errores : ''));
}

function insertarCausacionHonorarios_(hojaDiario, idVolante, nombre, mGrupal, mInd, total, comprobante, contexto) {
  const lineas = [];
  if (mGrupal > 0) lineas.push({ cuenta: CUENTA_HONORARIOS_GRUPAL, debe: mGrupal, haber: '' });
  if (mInd > 0) lineas.push({ cuenta: CUENTA_HONORARIOS_INDIVIDUAL, debe: mInd, haber: '' });
  if (lineas.length === 0) lineas.push({ cuenta: CUENTA_HONORARIOS_GRUPAL, debe: total, haber: '' });
  lineas.push({ cuenta: CUENTA_POR_PAGAR_PROV, debe: '', haber: total });

  const sumaDebitos = lineas.slice(0, -1).reduce((acc, l) => acc + (Number(l.debe) || 0), 0);
  if (Math.abs(sumaDebitos - total) > TOLERANCIA_CUADRE) {
    safeRegistrarError('insertarCausacionHonorarios_', idVolante, 'Descuadre en volante.');
    return false;
  }
  return escribirLineas(hojaDiario, comprobante, 'Causación ' + idVolante + ' - ' + nombre, nombre, lineas, null, contexto);
}

function procesarPagoProveedores() {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (e) { safeRegistrarError('procesarPagoProveedores', 'lock', e.message); return; }

  try {
    const ssOrigen = SpreadsheetApp.getActiveSpreadsheet();
    const hojaVolantes = ssOrigen.getSheetByName(HOJA_CONTROL_PAGOS_PROV);
    const hojaPagos = ssOrigen.getSheetByName(HOJA_REGISTRO_PAGOS_PROV);
    if (!hojaVolantes || !hojaPagos) return;

    const hojaDiario = SpreadsheetApp.openById(getIdContable_()).getSheetByName(HOJA_DESTINO_DIARIO);
    const contexto = crearContextoLibroDiario(hojaDiario);

    const datosVolantes = hojaVolantes.getDataRange().getValues();
    if (datosVolantes.length < 2) return;
    const idxVol = mapearColumnas(datosVolantes[0], COLUMNAS_VOLANTE_PROV);

    const mapaVolantes = {};
    for (let i = 1; i < datosVolantes.length; i++) {
      const idV = datosVolantes[i][idxVol.ID_Volante];
      if (!idV) continue;
      mapaVolantes[String(idV).trim()] = datosVolantes[i];

      const total = Number(datosVolantes[i][idxVol.Total_A_Pagar]) || 0;
      const estado = String(datosVolantes[i][idxVol.Estado_Aprobación] || '').trim();
      const compCXP = String(idV).trim() + '-CXP';
      if (total > 0 && estado === 'Aprobado' && !yaContabilizada(hojaDiario, compCXP, contexto)) {
        insertarCausacionHonorarios_(
          hojaDiario,
          idV,
          datosVolantes[i][idxVol.Nombre_Proveedor] || '',
          Number(datosVolantes[i][idxVol.Monto_Grupal]) || 0,
          Number(datosVolantes[i][idxVol.Monto_Individual]) || 0,
          total,
          compCXP,
          contexto
        );
      }
    }

    const datosPagos = hojaPagos.getDataRange().getValues();
    if (datosPagos.length < 2) return;
    const idxPago = mapearColumnas(datosPagos[0], COLUMNAS_PAGO_PROV);

    for (let i = 1; i < datosPagos.length; i++) {
      const idPago = String(datosPagos[i][idxPago.ID_Pago] || '').trim();
      const idVolante = String(datosPagos[i][idxPago.ID_Volante] || '').trim();
      const monto = Number(datosPagos[i][idxPago.Monto_Pagado]) || 0;
      if (!idPago || !idVolante || monto <= 0) continue;

      const compPago = idPago + '-PAGO';
      if (yaContabilizada(hojaDiario, compPago, contexto)) continue;

      const filaVol = mapaVolantes[idVolante];
      if (!filaVol) {
        safeRegistrarError('procesarPagoProveedores', idPago, 'Volante no encontrado: ' + idVolante);
        continue;
      }

      const nombre = filaVol[idxVol.Nombre_Proveedor] || datosPagos[i][idxPago.Nombre_Proveedor] || '';
      const compCXP = idVolante + '-CXP';
      if (!yaContabilizada(hojaDiario, compCXP, contexto)) {
        if (String(filaVol[idxVol.Estado_Aprobación] || '').trim() !== 'Aprobado') {
          safeRegistrarError('procesarPagoProveedores', idPago, 'Volante no aprobado: ' + idVolante);
          continue;
        }
        insertarCausacionHonorarios_(
          hojaDiario,
          idVolante,
          nombre,
          Number(filaVol[idxVol.Monto_Grupal]) || 0,
          Number(filaVol[idxVol.Monto_Individual]) || 0,
          Number(filaVol[idxVol.Total_A_Pagar]) || 0,
          compCXP,
          contexto
        );
      }

      const fechaPago = datosPagos[i][idxPago.Fecha_Pago] instanceof Date ? datosPagos[i][idxPago.Fecha_Pago] : new Date();
      escribirLineas(
        hojaDiario,
        compPago,
        'Pago volante ' + idVolante + ' - ' + nombre + ' (' + idPago + ')',
        nombre,
        [
          { cuenta: CUENTA_POR_PAGAR_PROV, debe: monto, haber: '' },
          { cuenta: CUENTA_BANCOS_PROV, debe: '', haber: monto }
        ],
        fechaPago,
        contexto
      );
    }
  } finally {
    lock.releaseLock();
  }
}
