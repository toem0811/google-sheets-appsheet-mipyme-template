/**
 * ============================================================
 * OPERACIÓN, AGENDA, FACTURACIÓN Y COMUNICACIONES (GENÉRICO)
 * ============================================================
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📋 Gestión Operativa')
    .addItem('1. Procesar Registros Nuevos', 'procesarAltasNuevas')
    .addItem('2. Generar Agenda de Asistencia', 'generarAgendaAsistencia')
    .addItem('3. Generar Pre-Facturación del Mes', 'generarPreFacturacion')
    .addItem('4. Revisar y Enviar Facturas Aprobadas', 'enviarFacturasAprobadas')
    .addItem('📲 Generar Recordatorios de Facturas Vencidas', 'generarRecordatoriosWhatsApp')
    .addSeparator()
    .addItem('5. Generar Volantes de Pago', 'generarVolantesPago')
    .addItem('6. Enviar Volantes de Pago Aprobados', 'enviarVolantesAprobados')
    .addItem('🔁 Recontabilizar Método de Pago (Caja/Bancos)', 'recontabilizarMetodoPago')
    .addSeparator()
    .addItem('📅 Reclasificar Fechas de Causación', 'reclasificarFechasCausacion')
    .addItem('📂 Abrir Panel de Navegación de Hojas', 'mostrarSidebarNavegacion')
    .addItem('🪵 Ver Registro de Errores', 'mostrarLogErrores')
    .addSeparator()
    .addItem('📊 Abrir Dashboard Financiero', 'mostrarDashboard')
    .addItem('🛠️ Inicializar Hojas Operativas', 'inicializarPlantillaOperativa')
    .addToUi();
}

function registrarError(origen, referencia, mensaje) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const nombreHoja = CONFIG_SISTEMA.HOJAS_OPERATIVAS.LOG_ERRORES;
    let hoja = ss.getSheetByName(nombreHoja);
    if (!hoja) {
      hoja = ss.insertSheet(nombreHoja);
      hoja.appendRow(['Fecha', 'Función', 'Referencia', 'Error']);
      hoja.setFrozenRows(1);
    }
    hoja.appendRow([new Date(), origen, referencia || '', mensaje || '']);
  } catch (e) {
    Logger.log('No se pudo escribir en Log_Errores: ' + e.message);
  }
  Logger.log('[' + origen + '] ' + referencia + ' -> ' + mensaje);
}

function mostrarLogErrores() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.LOG_ERRORES);
  if (!hoja) {
    SpreadsheetApp.getUi().alert('Todavía no hay errores registrados.');
    return;
  }
  ss.setActiveSheet(hoja);
}

function agregarFilaSegura(hoja, filaDatos) {
  const ultimaFilaConDatos = hoja.getRange('A:A').getValues().filter(String).length;
  hoja.getRange(ultimaFilaConDatos + 1, 1, 1, filaDatos.length).setValues([filaDatos]);
}

function obtenerMapaEncabezados(hoja) {
  const fila1 = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  const mapa = {};
  for (let j = 0; j < fila1.length; j++) {
    if (fila1[j]) mapa[fila1[j].toString().trim()] = j;
  }
  return mapa;
}

function procesarAltasNuevas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaForm = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.ALTAS_FORM);
  const hojaCli = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.CLIENTES);
  if (!hojaForm || !hojaCli) {
    SpreadsheetApp.getUi().alert('Verifica que existan las hojas de altas y clientes.');
    return;
  }

  const datosForm = hojaForm.getDataRange().getValues();
  const ultimaFilaCli = hojaCli.getLastRow();

  let ultimoIdNum = 0;
  if (ultimaFilaCli > 1) {
    const idsExistentes = hojaCli.getRange(2, 1, ultimaFilaCli - 1, 1).getValues();
    for (let i = 0; i < idsExistentes.length; i++) {
      const idActual = idsExistentes[i].toString();
      const num = parseInt(idActual.replace('CLI-', ''), 10);
      if (!isNaN(num) && num > ultimoIdNum) ultimoIdNum = num;
    }
  }

  let procesados = 0;
  let errores = 0;

  for (let i = 1; i < datosForm.length; i++) {
    const procesado = datosForm[i][12];
    if (procesado === true || procesado === 'TRUE' || datosForm[i][1] === '') continue;

    try {
      ultimoIdNum++;
      const nuevoID = 'CLI-' + String(ultimoIdNum).padStart(4, '0');

      const nombre = datosForm[i][1];
      const fechaNac = datosForm[i][2];
      const zona = datosForm[i][3];
      const nivel = datosForm[i][4];
      const referenciaInst = datosForm[i][5];
      const contacto = datosForm[i][6];
      const tel = datosForm[i][7];
      const correo = datosForm[i][8];
      const modalidad = datosForm[i][9];
      const itemsLista = datosForm[i][10] ? datosForm[i][10].toString().split(',') : ['', '', ''];
      const grupoPrincipal = datosForm[i][11];

      while (itemsLista.length < 3) itemsLista.push('');

      agregarFilaSegura(hojaCli, [
        nuevoID, nombre, fechaNac, zona, nivel, referenciaInst, contacto, tel, correo,
        modalidad, new Date(), 'Activo', '', '', grupoPrincipal,
        itemsLista[0].trim(), itemsLista[1].trim(), itemsLista[2].trim()
      ]);

      hojaForm.getRange(i + 1, 13).setValue(true);
      hojaForm.getRange(i + 1, 14).setValue(nuevoID);
      procesados++;
    } catch (err) {
      errores++;
      ultimoIdNum--;
      registrarError('procesarAltasNuevas', 'Fila ' + (i + 1) + ' (' + datosForm[i][1] + ')', err.message);
    }
  }

  let msg = 'Registros procesados: ' + procesados + '.';
  if (errores > 0) msg += '\n⚠️ ' + errores + ' fila(s) con error — revisa Log_Errores.';
  SpreadsheetApp.getUi().alert(msg);
}

function generarAgendaAsistencia() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaCli = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.CLIENTES);
  const hojaAsis = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.ASISTENCIA_GRUPAL);

  const ui = SpreadsheetApp.getUi();
  const respMes = ui.prompt('Generar Agenda', 'Introduce el número del MES (1-12):', ui.ButtonSet.OK_CANCEL);
  const respAno = ui.prompt('Generar Agenda', 'Introduce el AÑO (Ej: 2026):', ui.ButtonSet.OK_CANCEL);
  if (respMes.getSelectedButton() !== ui.Button.OK || respAno.getSelectedButton() !== ui.Button.OK) return;

  const mes = parseInt(respMes.getResponseText(), 10);
  const ano = parseInt(respAno.getResponseText(), 10);

  const idxCli = obtenerMapaEncabezados(hojaCli);
  const idxAsis = obtenerMapaEncabezados(hojaAsis);

  const asisDatos = hojaAsis.getDataRange().getValues();
  const combosExistentes = {};
  for (let i = 1; i < asisDatos.length; i++) {
    const idCliAsis = asisDatos[i][idxAsis['ID_Cliente']];
    const idGrupoAsis = asisDatos[i][idxAsis['ID_Grupo']] ? asisDatos[i][idxAsis['ID_Grupo']].toString().trim() : '';
    const mesAsis = asisDatos[i][idxAsis['Mes_Periodo']];
    const anoAsis = asisDatos[i][idxAsis['Año_Periodo']];
    combosExistentes[idCliAsis + '_' + idGrupoAsis + '_' + mesAsis + '_' + anoAsis] = true;
  }

  const clientes = hojaCli.getDataRange().getValues();
  let gruposAgregados = 0;
  let gruposOmitidos = 0;
  let errores = 0;

  for (let i = 1; i < clientes.length; i++) {
    const idCli = clientes[i][idxCli['ID_Cliente']];
    try {
      if (clientes[i][idxCli['Estado']] !== 'Activo') continue;

      const grupos = [clientes[i][idxCli['Grupo_1']], clientes[i][idxCli['Grupo_2']]];
      grupos.forEach(gRaw => {
        if (!gRaw) return;
        const g = gRaw.toString().trim();
        const clave = idCli + '_' + g + '_' + mes + '_' + ano;
        if (!combosExistentes[clave]) {
          insertarSesionesGrupo(hojaAsis, idCli, g, mes, ano);
          combosExistentes[clave] = true;
          gruposAgregados++;
        } else {
          gruposOmitidos++;
        }
      });
    } catch (err) {
      errores++;
      registrarError('generarAgendaAsistencia', idCli, err.message);
    }
  }

  let msg = 'Agenda actualizada para ' + mes + '/' + ano + '.\n' +
    'Grupos nuevos agregados: ' + gruposAgregados + '\n' +
    'Grupos ya existentes (omitidos): ' + gruposOmitidos;
  if (errores > 0) msg += '\n⚠️ ' + errores + ' registro(s) con error — revisa Log_Errores.';
  ui.alert(msg);
}

function insertarSesionesGrupo(hoja, idCliente, idGrupo, mes, ano) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaAgenda = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.AGENDA_GRUPAL);
  if (!hojaAgenda) return;

  const datosAgenda = hojaAgenda.getDataRange().getValues();
  for (let i = 1; i < datosAgenda.length; i++) {
    const grupoAgenda = datosAgenda[i][0] ? datosAgenda[i][0].toString().trim() : '';
    const numSesion = datosAgenda[i][1];
    const fechaG = datosAgenda[i][2];

    if (fechaG instanceof Date) {
      if (grupoAgenda === idGrupo && (fechaG.getMonth() + 1) === mes && fechaG.getFullYear() === ano) {
        agregarFilaSegura(hoja, [idCliente, '', idGrupo, numSesion, true, '', mes, ano]);
      }
    }
  }
}

function generarPreFacturacion() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaCli = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.CLIENTES);
  const hojaTarifas = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.PRECIOS_TARIFAS);
  const hojaAsis = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.ASISTENCIA_GRUPAL);
  const hojaInd = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.SERVICIOS_INDIVIDUALES);
  const hojaFact = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.FACTURACION);

  const ui = SpreadsheetApp.getUi();
  const respMes = ui.prompt('Pre-Facturación', 'Mes a facturar (1-12):', ui.ButtonSet.OK_CANCEL);
  const respAno = ui.prompt('Pre-Facturación', 'Año a facturar (Ej: 2026):', ui.ButtonSet.OK_CANCEL);
  if (respMes.getSelectedButton() !== ui.Button.OK || respAno.getSelectedButton() !== ui.Button.OK) return;

  const mes = parseInt(respMes.getResponseText(), 10);
  const ano = parseInt(respAno.getResponseText(), 10);
  const periodoStr = 'FAC-' + ano + '-' + String(mes).padStart(2, '0') + '-';

  const idxCli = obtenerMapaEncabezados(hojaCli);
  const idxTarifas = obtenerMapaEncabezados(hojaTarifas);
  const idxAsis = obtenerMapaEncabezados(hojaAsis);
  const idxInd = obtenerMapaEncabezados(hojaInd);
  const idxFact = obtenerMapaEncabezados(hojaFact);

  const tarifasDatos = hojaTarifas.getDataRange().getValues();
  const mapaValorSesionGrupo = {};
  for (let i = 1; i < tarifasDatos.length; i++) {
    if (tarifasDatos[i][idxTarifas['Tipo']] === 'Grupo') {
      const idGrp = tarifasDatos[i][idxTarifas['ID_Grupo_o_Concepto']];
      if (idGrp) {
        mapaValorSesionGrupo[idGrp.toString().trim()] = parseFloat(tarifasDatos[i][idxTarifas['Valor_Por_Sesion']]) || 0;
      }
    }
  }

  const asisDatos = hojaAsis.getDataRange().getValues();
  const sesionesAsistidas = {};
  for (let i = 1; i < asisDatos.length; i++) {
    const mesAsis = parseInt(asisDatos[i][idxAsis['Mes_Periodo']], 10);
    const anoAsis = parseInt(asisDatos[i][idxAsis['Año_Periodo']], 10);
    const asistira = asisDatos[i][idxAsis['Planifica_Asistir']];
    const fSesion = asisDatos[i][idxAsis['Fecha_Sesion']];

    if (mesAsis === mes && anoAsis === ano && (asistira === true || asistira === 'TRUE' || asistira === '') && fSesion instanceof Date) {
      const cli = asisDatos[i][idxAsis['ID_Cliente']];
      const grp = asisDatos[i][idxAsis['ID_Grupo']].toString().trim();
      if (!sesionesAsistidas[cli]) sesionesAsistidas[cli] = {};
      sesionesAsistidas[cli][grp] = (sesionesAsistidas[cli][grp] || 0) + 1;
    }
  }

  const indDatos = hojaInd.getDataRange().getValues();
  const totalIndividuales = {};
  for (let i = 1; i < indDatos.length; i++) {
    if (parseInt(indDatos[i][idxInd['Mes_Periodo']], 10) === mes && parseInt(indDatos[i][idxInd['Año_Periodo']], 10) === ano) {
      const cli = indDatos[i][idxInd['ID_Cliente']];
      totalIndividuales[cli] = (totalIndividuales[cli] || 0) + (parseFloat(indDatos[i][idxInd['Total_Servicio']]) || 0);
    }
  }

  const factDatos = hojaFact.getDataRange().getValues();
  const facturasExistentes = {};
  let maxConsecutivo = 0;
  const colIdFactura = idxFact['ID_Factura'];

  for (let i = 1; i < factDatos.length; i++) {
    const idFactExistente = factDatos[i][colIdFactura];
    if (idFactExistente) {
      const partes = idFactExistente.toString().split('-');
      const numFinal = parseInt(partes[partes.length - 1], 10);
      if (!isNaN(numFinal) && numFinal > maxConsecutivo) maxConsecutivo = numFinal;
    }
    const idCliFact = factDatos[i][idxFact['ID_Cliente']];
    if (idCliFact && parseInt(factDatos[i][idxFact['Mes_Facturado']], 10) === mes && parseInt(factDatos[i][idxFact['Año_Facturado']], 10) === ano) {
      facturasExistentes[idCliFact] = {
        fila: i + 1,
        estadoAprobacion: factDatos[i][idxFact['Estado_Aprobación']],
        yaEnviada: !!factDatos[i][idxFact['Fecha_Envio']]
      };
    }
  }

  let consecutivo = maxConsecutivo + 1;
  const clientes = hojaCli.getDataRange().getValues();
  let nuevas = 0, actualizadas = 0, omitidas = 0, errores = 0;

  for (let i = 1; i < clientes.length; i++) {
    const idCli = clientes[i][idxCli['ID_Cliente']];
    try {
      if (clientes[i][idxCli['Estado']] !== 'Activo') continue;

      const grupo1 = clientes[i][idxCli['Grupo_1']] ? clientes[i][idxCli['Grupo_1']].toString().trim() : '';
      const grupo2 = clientes[i][idxCli['Grupo_2']] ? clientes[i][idxCli['Grupo_2']].toString().trim() : '';

      let totalGrupal = 0;
      if (grupo1 && mapaValorSesionGrupo[grupo1] != null) {
        totalGrupal += ((sesionesAsistidas[idCli] && sesionesAsistidas[idCli][grupo1]) || 0) * mapaValorSesionGrupo[grupo1];
      }
      if (grupo2 && mapaValorSesionGrupo[grupo2] != null) {
        totalGrupal += ((sesionesAsistidas[idCli] && sesionesAsistidas[idCli][grupo2]) || 0) * mapaValorSesionGrupo[grupo2];
      }

      const tInd = totalIndividuales[idCli] || 0;
      if (totalGrupal <= 0 && tInd <= 0) continue;

      const existente = facturasExistentes[idCli];
      if (existente) {
        if (existente.estadoAprobacion === 'Aprobado' || existente.yaEnviada) {
          omitidas++;
          continue;
        }
        hojaFact.getRange(existente.fila, 4, 1, 6).setValues([[mes, ano, totalGrupal, 0, tInd, totalGrupal + tInd]]);
        actualizadas++;
      } else {
        const idFacturaFinal = periodoStr + String(consecutivo).padStart(3, '0');
        const filaDestino = hojaFact.getRange('A:A').getValues().filter(String).length + 1;
        hojaFact.getRange(filaDestino, 1, 1, 2).setValues([[idFacturaFinal, idCli]]);
        hojaFact.getRange(filaDestino, 4, 1, 6).setValues([[mes, ano, totalGrupal, 0, tInd, totalGrupal + tInd]]);
        hojaFact.getRange(filaDestino, 10, 1, 1).setValue('Pendiente');
        consecutivo++;
        nuevas++;
      }
    } catch (err) {
      errores++;
      registrarError('generarPreFacturacion', idCli, err.message);
    }
  }

  let msg = 'Pre-facturación de ' + mes + '/' + ano + ' actualizada.\n' +
    'Nuevas: ' + nuevas + '\nRecalculadas (Pendientes): ' + actualizadas + '\nOmitidas: ' + omitidas;
  if (errores > 0) msg += '\n⚠️ ' + errores + ' error(es) — revisa Log_Errores.';
  ui.alert(msg);
}

function obtenerOCrearCarpeta(carpetaPadre, nombreCarpeta) {
  const subcarpetas = carpetaPadre.getFoldersByName(nombreCarpeta);
  return subcarpetas.hasNext() ? subcarpetas.next() : carpetaPadre.createFolder(nombreCarpeta);
}

function obtenerCarpetaDestino(mes, ano) {
  const nombresMeses = ['01-Enero', '02-Febrero', '03-Marzo', '04-Abril', '05-Mayo', '06-Junio',
    '07-Julio', '08-Agosto', '09-Septiembre', '10-Octubre', '11-Noviembre', '12-Diciembre'];
  const raiz = obtenerOCrearCarpeta(DriveApp.getRootFolder(), CONFIG_SISTEMA.CARPETAS_DRIVE.FACTURAS_RAIZ);
  const carpetaAno = obtenerOCrearCarpeta(raiz, ano.toString());
  return obtenerOCrearCarpeta(carpetaAno, nombresMeses[mes - 1]);
}

function enviarFacturasAprobadas() {
  const idPlantilla = CONFIG_SISTEMA.ID_PLANTILLA_PDF_SLIDES;
  if (!idPlantilla || idPlantilla.indexOf('TU_ID_') === 0) {
    SpreadsheetApp.getUi().alert('Configura CONFIG_SISTEMA.ID_PLANTILLA_PDF_SLIDES antes de enviar facturas.');
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaFact = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.FACTURACION);
  const hojaCli = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.CLIENTES);
  const hojaInd = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.SERVICIOS_INDIVIDUALES);
  const hojaAsis = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.ASISTENCIA_GRUPAL);
  const hojaGrupal = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.AGENDA_GRUPAL);
  const hojaTarifas = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.PRECIOS_TARIFAS);

  const facturas = hojaFact.getDataRange().getValues();
  const clientes = hojaCli.getDataRange().getValues();
  const servicios = hojaInd.getDataRange().getValues();
  const asistencia = hojaAsis.getDataRange().getValues();
  const agendaGrupos = hojaGrupal.getDataRange().getValues();
  const tarifasConfig = hojaTarifas.getDataRange().getValues();

  const nombresMeses = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
    'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

  const idxFact = obtenerMapaEncabezados(hojaFact);
  const idxCli = obtenerMapaEncabezados(hojaCli);
  const idxInd = obtenerMapaEncabezados(hojaInd);
  const idxAsis = obtenerMapaEncabezados(hojaAsis);
  const idxTarifas = obtenerMapaEncabezados(hojaTarifas);

  const mapaClientes = {};
  for (let i = 1; i < clientes.length; i++) {
    const id = clientes[i][idxCli['ID_Cliente']];
    if (id) {
      mapaClientes[id] = {
        contacto: clientes[i][idxCli['Contacto_Responsable']],
        correo: clientes[i][idxCli['Correo_Contacto']],
        nombreCliente: clientes[i][idxCli['Nombre_Cliente']]
      };
    }
  }

  const mapaHorasGrupos = {};
  for (let g = 1; g < agendaGrupos.length; g++) {
    const fechaG = agendaGrupos[g][2];
    if (!(fechaG instanceof Date)) continue;
    mapaHorasGrupos[agendaGrupos[g][0] + '_' + agendaGrupos[g][1] + '_' + (fechaG.getMonth() + 1) + '_' + fechaG.getFullYear()] = agendaGrupos[g][3];
  }

  const mapaValorSesionGrupo = {};
  for (let p = 1; p < tarifasConfig.length; p++) {
    if (tarifasConfig[p][idxTarifas['Tipo']] === 'Grupo') {
      const idGrupoP = tarifasConfig[p][idxTarifas['ID_Grupo_o_Concepto']];
      if (idGrupoP) mapaValorSesionGrupo[idGrupoP.toString().trim()] = parseFloat(tarifasConfig[p][idxTarifas['Valor_Por_Sesion']]) || 0;
    }
  }

  let logoDataUri = null;
  if (CONFIG_SISTEMA.ID_LOGO_DRIVE) {
    try {
      const blobLogo = DriveApp.getFileById(CONFIG_SISTEMA.ID_LOGO_DRIVE).getBlob();
      logoDataUri = 'data:' + blobLogo.getContentType() + ';base64,' + Utilities.base64Encode(blobLogo.getBytes());
    } catch (errLogo) {
      registrarError('enviarFacturasAprobadas', 'LOGO', errLogo.message);
    }
  }

  let enviadas = 0, errores = 0;
  const erroresDetalle = [];
  const empresa = CONFIG_SISTEMA.NOMBRE_EMPRESA;
  const tz = CONFIG_SISTEMA.ZONA_HORARIA;

  for (let i = 1; i < facturas.length; i++) {
    const idFactura = facturas[i][idxFact['ID_Factura']];
    let copiaId = null;

    try {
      if (facturas[i][idxFact['Estado_Aprobación']] !== 'Aprobado' || facturas[i][idxFact['Fecha_Envio']]) continue;

      const idCli = facturas[i][idxFact['ID_Cliente']];
      const mesFact = facturas[i][idxFact['Mes_Facturado']];
      const anoFact = facturas[i][idxFact['Año_Facturado']];
      const totalFactura = facturas[i][idxFact['Total_A_Pagar']];
      const infoCliente = mapaClientes[idCli];

      if (!infoCliente || !infoCliente.correo) {
        throw new Error('Cliente sin correo registrado (ID_Cliente=' + idCli + ')');
      }

      const archivoCopiado = Drive.Files.copy({ title: 'Temp_' + idFactura }, idPlantilla);
      copiaId = archivoCopiado.id;

      const presentacionCopia = SlidesApp.openById(copiaId);
      const diapositiva = presentacionCopia.getSlides()[0];

      const bloquesHorarios = {};
      const dineroPorConcepto = {};

      for (let k = 1; k < servicios.length; k++) {
        if (servicios[k][idxInd['ID_Cliente']] === idCli && servicios[k][idxInd['Mes_Periodo']] == mesFact && servicios[k][idxInd['Año_Periodo']] == anoFact) {
          const concepto = servicios[k][idxInd['Concepto']];
          const hServ = servicios[k][idxInd['Hora_Inicio']] || 'Horario por definir';
          const fServ = servicios[k][idxInd['Fecha']];
          const dServ = (fServ instanceof Date) ? fServ.getDate() : fServ;
          const totalSesion = servicios[k][idxInd['Total_Servicio']];
          const horasSesion = parseFloat(servicios[k][idxInd['Horas_Servicio']]) || 1;
          const valorHoraSesion = parseFloat(servicios[k][idxInd['Valor_Hora']]) || 0;

          if (!bloquesHorarios[concepto]) bloquesHorarios[concepto] = { dias: [], hora: hServ };
          if (bloquesHorarios[concepto].dias.indexOf(dServ) === -1) bloquesHorarios[concepto].dias.push(dServ);

          if (!dineroPorConcepto[concepto]) dineroPorConcepto[concepto] = { cantidad: 0, total: 0, valorHora: valorHoraSesion };
          dineroPorConcepto[concepto].cantidad += horasSesion;
          dineroPorConcepto[concepto].total += totalSesion;
        }
      }

      for (let a = 1; a < asistencia.length; a++) {
        if (asistencia[a][idxAsis['ID_Cliente']] === idCli && asistencia[a][idxAsis['Mes_Periodo']] == mesFact && asistencia[a][idxAsis['Año_Periodo']] == anoFact) {
          const asistira = asistencia[a][idxAsis['Planifica_Asistir']];
          const fSesion = asistencia[a][idxAsis['Fecha_Sesion']];
          if ((asistira === true || asistira === 'TRUE' || asistira === '') && fSesion instanceof Date) {
            const idGrupo = asistencia[a][idxAsis['ID_Grupo']].toString().trim();
            const numSesion = asistencia[a][idxAsis['Sesión_Número']];
            const diaS = fSesion.getDate();
            const horaS = mapaHorasGrupos[idGrupo + '_' + numSesion + '_' + mesFact + '_' + anoFact] || 'Horario por definir';
            const nombreGrupo = 'Grupo ' + idGrupo;

            if (!bloquesHorarios[nombreGrupo]) bloquesHorarios[nombreGrupo] = { dias: [], hora: horaS };
            if (bloquesHorarios[nombreGrupo].dias.indexOf(diaS) === -1) bloquesHorarios[nombreGrupo].dias.push(diaS);
          }
        }
      }

      const nombreMesFactura = nombresMeses[mesFact - 1];
      const filasFechas = [];
      Object.keys(bloquesHorarios).forEach(encabezado => {
        const g = bloquesHorarios[encabezado];
        const diasOrdenados = g.dias.sort((a, b) => a - b).join(', ');
        filasFechas.push([encabezado + ': ' + diasOrdenados + ' de ' + nombreMesFactura, g.hora.toString()]);
      });

      const filasFinancieras = [];
      Object.keys(bloquesHorarios).forEach(keyGrp => {
        if (keyGrp.indexOf('Grupo ') === 0) {
          const idGrupoActual = keyGrp.replace('Grupo ', '');
          const cantidadGrupo = bloquesHorarios[keyGrp].dias.length;
          const valorSesionGrupo = mapaValorSesionGrupo[idGrupoActual] || 0;
          const totalGrupo = cantidadGrupo * valorSesionGrupo;
          filasFinancieras.push([keyGrp, cantidadGrupo.toString(), '$' + valorSesionGrupo.toLocaleString(), '$' + totalGrupo.toLocaleString()]);
        }
      });

      Object.keys(dineroPorConcepto).forEach(conceptoClave => {
        const dConc = dineroPorConcepto[conceptoClave];
        filasFinancieras.push([conceptoClave, dConc.cantidad.toString(), '$' + dConc.valorHora.toLocaleString(), '$' + dConc.total.toLocaleString()]);
      });

      const fechaHoyStr = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy');
      const fechaLimite = new Date();
      fechaLimite.setDate(fechaLimite.getDate() + 11);
      const fechaLimiteStr = Utilities.formatDate(fechaLimite, tz, 'dd/MM/yyyy');

      diapositiva.replaceAllText('{{Factura}}', idFactura);
      diapositiva.replaceAllText('{{Emision}}', fechaHoyStr);
      diapositiva.replaceAllText('{{Limite}}', fechaLimiteStr);
      diapositiva.replaceAllText('{{Contacto}}', infoCliente.contacto || '');
      diapositiva.replaceAllText('{{Cliente}}', infoCliente.nombreCliente || '');
      diapositiva.replaceAllText('{{Empresa}}', empresa);
      diapositiva.replaceAllText('{{Total_Final}}', '$' + Number(totalFactura).toLocaleString());

      const tablas = diapositiva.getTables();
      let tablaConceptos = null, tablaFechas = null;
      for (let t = 0; t < tablas.length; t++) {
        if (tablas[t].getNumColumns() === 4) tablaConceptos = tablas[t];
        else if (tablas[t].getNumColumns() === 2) tablaFechas = tablas[t];
      }
      if (!tablaConceptos || !tablaFechas) {
        throw new Error('La plantilla de Slides debe incluir tablas de 4 y 2 columnas.');
      }

      for (let f = 0; f < filasFinancieras.length; f++) {
        for (let c = 0; c < 4; c++) tablaConceptos.getCell(f + 1, c).getText().setText(filasFinancieras[f][c]);
      }
      for (let fv = filasFinancieras.length + 1; fv < tablaConceptos.getNumRows(); fv++) {
        for (let cv = 0; cv < 4; cv++) tablaConceptos.getCell(fv, cv).getText().setText('');
      }

      for (let fh = 0; fh < filasFechas.length; fh++) {
        tablaFechas.getCell(fh + 1, 0).getText().setText(filasFechas[fh][0]);
        tablaFechas.getCell(fh + 1, 1).getText().setText(filasFechas[fh][1]);
      }
      for (let fvh = filasFechas.length + 1; fvh < tablaFechas.getNumRows(); fvh++) {
        tablaFechas.getCell(fvh, 0).getText().setText('');
        tablaFechas.getCell(fvh, 1).getText().setText('');
      }

      presentacionCopia.saveAndClose();

      const blobPDF = DriveApp.getFileById(copiaId).getAs(MimeType.PDF).setName(idFactura + '.pdf');
      const carpetaDestino = obtenerCarpetaDestino(mesFact, anoFact);
      const archivoPDF = carpetaDestino.createFile(blobPDF);

      const asunto = 'Factura de Servicio - ' + idFactura + ' (' + empresa + ')';
      const cuerpoTexto = 'Hola ' + (infoCliente.contacto || '') + ',\n\nAdjuntamos la factura ' + idFactura +
        ' correspondiente a ' + (infoCliente.nombreCliente || '') + '.\nFecha límite de pago: ' + fechaLimiteStr +
        '\nTotal a pagar: $' + Number(totalFactura).toLocaleString() + '\n\nAtentamente,\n' + empresa;

      const cuerpoHTML = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;">' +
        '<div style="padding:18px;text-align:center;border-bottom:2px solid #1a4d8f;">' +
        (logoDataUri ? '<img src="' + logoDataUri + '" alt="' + empresa + '" style="max-width:220px;height:auto;">' : '<strong>' + empresa + '</strong>') +
        '</div><div style="padding:20px;border:1px solid #e0e0e0;border-top:none;">' +
        '<p>Hola <strong>' + (infoCliente.contacto || '') + '</strong>,</p>' +
        '<p>Adjuntamos la factura correspondiente a <strong>' + (infoCliente.nombreCliente || '') + '</strong>.</p>' +
        '<p><b>N° Factura:</b> ' + idFactura + '<br><b>Fecha límite:</b> ' + fechaLimiteStr +
        '<br><b>Total a pagar:</b> $' + Number(totalFactura).toLocaleString() + '</p>' +
        '<p>Atentamente,<br><strong>' + empresa + '</strong></p></div></div>';

      MailApp.sendEmail({
        to: infoCliente.correo,
        subject: asunto,
        body: cuerpoTexto,
        htmlBody: cuerpoHTML,
        attachments: [blobPDF]
      });

      hojaFact.getRange(i + 1, idxFact['Fecha_Envio'] + 1).setValue(new Date());
      hojaFact.getRange(i + 1, idxFact['Link_PDF'] + 1).setValue(archivoPDF.getUrl());
      hojaFact.getRange(i + 1, idxFact['Fecha_Limite_Pago'] + 1).setValue(fechaLimite);
      enviadas++;
    } catch (err) {
      errores++;
      erroresDetalle.push(idFactura + ': ' + err.message);
      registrarError('enviarFacturasAprobadas', idFactura, err.message);
    } finally {
      if (copiaId) {
        try { DriveApp.getFileById(copiaId).setTrashed(true); } catch (e) { /* ignorar */ }
      }
    }
  }

  let msg = 'Facturas enviadas: ' + enviadas + '.';
  if (errores > 0) msg += '\n⚠️ ' + errores + ' con error:\n' + erroresDetalle.slice(0, 10).join('\n');
  SpreadsheetApp.getUi().alert(msg);
}

function generarRecordatoriosWhatsApp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaFact = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.FACTURACION);
  const hojaCli = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.CLIENTES);
  const ui = SpreadsheetApp.getUi();
  if (!hojaFact || !hojaCli) return;

  const idxFact = obtenerMapaEncabezados(hojaFact);
  const idxCli = obtenerMapaEncabezados(hojaCli);

  let colWhatsApp = idxFact['Link_WhatsApp'] === undefined ? hojaFact.getLastColumn() + 1 : idxFact['Link_WhatsApp'] + 1;
  hojaFact.getRange(1, colWhatsApp).setValue('Link_WhatsApp').setFontWeight('bold');

  const facturas = hojaFact.getDataRange().getValues();
  const clientes = hojaCli.getDataRange().getValues();
  const mapaClientes = {};
  for (let i = 1; i < clientes.length; i++) {
    const idC = clientes[i][idxCli['ID_Cliente']];
    if (idC) {
      mapaClientes[idC.toString().trim()] = {
        nombre: clientes[i][idxCli['Nombre_Cliente']],
        contacto: clientes[i][idxCli['Contacto_Responsable']],
        telefono: clientes[i][idxCli['Telefono_Contacto']]
      };
    }
  }

  const tz = CONFIG_SISTEMA.ZONA_HORARIA;
  const partesHoy = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd').split('-');
  const hoy = new Date(parseInt(partesHoy[0], 10), parseInt(partesHoy[1], 10) - 1, parseInt(partesHoy[2], 10));
  const empresa = CONFIG_SISTEMA.NOMBRE_EMPRESA;

  let vencidas = 0, enlaces = 0;

  for (let f = 1; f < facturas.length; f++) {
    const idFactura = facturas[f][idxFact['ID_Factura']];
    if (!idFactura) continue;
    const filaReal = f + 1;
    const fechaLimite = facturas[f][idxFact['Fecha_Limite_Pago']];
    const saldo = Number(facturas[f][idxFact['Saldo_Pendiente']]) || 0;

    if (!(fechaLimite instanceof Date) || saldo <= 0) {
      hojaFact.getRange(filaReal, colWhatsApp).clearContent();
      continue;
    }
    const fVenc = new Date(fechaLimite.getFullYear(), fechaLimite.getMonth(), fechaLimite.getDate());
    if (fVenc >= hoy) {
      hojaFact.getRange(filaReal, colWhatsApp).clearContent();
      continue;
    }

    vencidas++;
    const diasVencida = Math.floor((hoy.getTime() - fVenc.getTime()) / 86400000);
    const info = mapaClientes[(facturas[f][idxFact['ID_Cliente']] || '').toString().trim()];
    let tel = info && info.telefono ? info.telefono.toString().replace(/[^\d]/g, '') : '';
    if (tel.indexOf('0057') === 0) tel = tel.substring(4);
    if (tel.indexOf('57') === 0 && tel.length === 12) tel = tel.substring(2);
    if (!/^3\d{9}$/.test(tel)) {
      hojaFact.getRange(filaReal, colWhatsApp).setValue('⚠️ Sin teléfono válido');
      continue;
    }

    const msg = 'Hola ' + ((info && info.contacto) || '') + ', te recordamos que la factura ' + idFactura +
      ' de ' + ((info && info.nombre) || '') + ' tiene saldo pendiente de $' + Math.round(saldo).toLocaleString() +
      ' (vencida hace ' + diasVencida + ' día(s)). ' + empresa;

    const url = 'https://api.whatsapp.com/send?phone=57' + tel + '&text=' + encodeURIComponent(msg);
    const rich = SpreadsheetApp.newRichTextValue().setText('📲 Enviar WhatsApp').setLinkUrl(url).build();
    hojaFact.getRange(filaReal, colWhatsApp).setRichTextValue(rich);
    enlaces++;
  }

  hojaFact.autoResizeColumn(colWhatsApp);
  ui.alert('Vencidas: ' + vencidas + ' | Enlaces generados: ' + enlaces);
}

function mostrarSidebarNavegacion() {
  const html = HtmlService.createHtmlOutputFromFile('SidebarNavegacion').setTitle('Ir a hoja').setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

function obtenerListaDeHojas() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().map(h => ({ nombre: h.getName(), oculta: h.isSheetHidden() }));
}

function irAHoja(nombreHoja) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName(nombreHoja);
  if (hoja) {
    if (hoja.isSheetHidden()) hoja.showSheet();
    ss.setActiveSheet(hoja);
  }
}

function alertarFalloBackup(origenBackup, mensajeError) {
  try {
    MailApp.sendEmail({
      to: CONFIG_SISTEMA.CORREO_ADMINISTRACION,
      subject: '⚠️ Alerta: falló el respaldo automático — ' + origenBackup,
      body: 'Respaldo: ' + origenBackup + '\nFecha: ' + new Date().toLocaleString() + '\nError: ' + mensajeError
    });
  } catch (e) {
    Logger.log('No se pudo enviar alerta de backup: ' + e.message);
  }
}

function realizarCopiaSeguridad() {
  try {
    const nombreCopia = 'Backup_' + Utilities.formatDate(new Date(), CONFIG_SISTEMA.ZONA_HORARIA, 'yyyy-MM-dd');
    const raiz = DriveApp.getRootFolder();
    const carpetaBackup = obtenerOCrearCarpeta(raiz, CONFIG_SISTEMA.CARPETAS_DRIVE.BACKUPS_OCULTA);
    SpreadsheetApp.getActiveSpreadsheet().copy(nombreCopia);
    const archivos = raiz.getFilesByName(nombreCopia);
    if (archivos.hasNext()) {
      const archivo = archivos.next();
      carpetaBackup.addFile(archivo);
      raiz.removeFile(archivo);
    }
  } catch (err) {
    registrarError('realizarCopiaSeguridad', 'backup semanal', err.message);
    alertarFalloBackup('realizarCopiaSeguridad', err.message);
  }
}

function programarBackupSemanal() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'realizarCopiaSeguridad') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('realizarCopiaSeguridad').timeBased().everyWeeks(1).onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(2).create();
}

function mostrarDashboard() {
  const html = HtmlService.createTemplateFromFile('Index').evaluate().setTitle('Dashboard Financiero').setWidth(1200).setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'Dashboard Financiero');
}
