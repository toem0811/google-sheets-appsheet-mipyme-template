/**
 * ============================================================
 * CIERRE CONTABLE Y AUDITORÍA MENSUAL — GENÉRICO
 * ============================================================
 */

const CIERRE_CORREO_ADMIN = CONFIG_SISTEMA.CORREO_ADMINISTRACION;
const CIERRE_PERIODO = ''; // 'AAAA-MM' (ej. '2026-10'). Vacío = periodo automático.
const CIERRE_TOLERANCIA = 1;
const CIERRE_CUENTA_CARTERA = CONFIG_SISTEMA.CUENTAS.CARTERA_CLIENTES;
const CIERRE_CUENTA_CXP = CONFIG_SISTEMA.CUENTAS.CUENTAS_POR_PAGAR_PROV;

const CIERRE_ABREV_MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
const CIERRE_MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
  'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

const CIERRE_ETIQUETAS_EF = {
  ingresos: [/^total ingresos/, /^ingresos operacionales/, /^ingresos$/],
  utilidad: [/utilidad neta/, /resultado del ejercicio/, /utilidad \(perdida\)/]
};

function ejecutarCierreContableMensual() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(120000);
  } catch (lockErr) {
    cc_registrarError_('ejecutarCierreContableMensual', 'lock', lockErr.message);
    return;
  }

  try {
    const per = cc_periodo_();
    const ssC = SpreadsheetApp.openById(getIdContable_());

    const requeridas = [
      CONFIG_SISTEMA.HOJAS_CONTABLE.LIBRO_DIARIO,
      CONFIG_SISTEMA.HOJAS_CONTABLE.LIBRO_MAYOR,
      CONFIG_SISTEMA.HOJAS_CONTABLE.ESTADOS_FINANCIEROS,
      CONFIG_SISTEMA.HOJAS_CONTABLE.CHECKLIST_CIERRE
    ];
    const faltantes = requeridas.filter(n => !ssC.getSheetByName(n));
    if (faltantes.length) throw new Error('Faltan hojas en el archivo contable: ' + faltantes.join(', '));

    const items = [];
    const ok = t => items.push({ estado: 'ok', texto: t });
    const alerta = t => items.push({ estado: 'alerta', texto: t });

    const d = cc_analizarDiario_(ssC, per);
    const utilidad = d.ingresos - d.gastos - d.costos;
    const may = cc_leerSaldosMayor_(ssC);

    [
      [CONFIG_SISTEMA.CUENTAS.CAJA, 'Caja', 'caja', 'cajaTotal'],
      [CONFIG_SISTEMA.CUENTAS.BANCOS, 'Bancos', 'bancos', 'bancosTotal']
    ].forEach(([cod, nombre, kCierre, kTotal]) => {
      const m = may[cod];
      if (!m) {
        alerta('No se encontró la cuenta ' + cod + ' en Libro_Mayor para ' + nombre + '.');
        return;
      }
      d[kCierre] += m.inicial;
      const esperado = m.inicial + d[kTotal];
      if (Math.abs(esperado - m.final) > CIERRE_TOLERANCIA) {
        alerta(nombre + ': Mayor ' + cc_formatearMoneda(m.final) + ' vs Diario+Inicial ' + cc_formatearMoneda(esperado) + '.');
      } else {
        ok(nombre + ' cuadra con Libro_Mayor (' + cc_formatearMoneda(m.final) + ').');
      }
    });

    if (d.filasPeriodo === 0) {
      alerta('Sin movimientos en ' + per.etiqueta + ' dentro del Libro_Diario.');
    } else {
      const dif = Math.abs(d.debePeriodo - d.haberPeriodo);
      if (dif > CIERRE_TOLERANCIA) {
        alerta('Libro_Diario NO cuadra en ' + per.etiqueta + ': Debe ' + cc_formatearMoneda(d.debePeriodo) + ' vs Haber ' + cc_formatearMoneda(d.haberPeriodo));
      } else {
        ok('Libro_Diario cuadrado en ' + per.etiqueta + ': ' + cc_formatearMoneda(d.debePeriodo) + '.');
      }
      if (d.comprobantesDescuadrados.length) {
        alerta('Comprobantes descuadrados: ' + d.comprobantesDescuadrados.slice(0, 8).join(', '));
      }
    }

    const ef = cc_leerEstadosFinancieros_(ssC, per);
    [['ingresos', 'Ingresos', d.ingresos], ['utilidad', 'Utilidad neta', utilidad]].forEach(([k, nombre, calc]) => {
      if (!ef[k]) {
        alerta('No se halló "' + nombre + '" en Estados_Financieros.');
      } else if (Math.abs(ef[k].valor - calc) > CIERRE_TOLERANCIA) {
        alerta(nombre + ': EF ' + cc_formatearMoneda(ef[k].valor) + ' vs Diario ' + cc_formatearMoneda(calc) + '.');
      } else {
        ok(nombre + ' coincide entre Estados_Financieros y Libro_Diario (' + cc_formatearMoneda(calc) + ').');
      }
    });

    cc_enviarReporte_(per, d, utilidad, items);
  } catch (err) {
    cc_registrarError_('ejecutarCierreContableMensual', 'Proceso General', err.message);
    GmailApp.sendEmail(CIERRE_CORREO_ADMIN, '⚠️ ERROR EN CIERRE CONTABLE - ' + CONFIG_SISTEMA.NOMBRE_EMPRESA, err.message);
  } finally {
    try { lock.releaseLock(); } catch (e) { /* ignorar */ }
  }
}

function cc_analizarDiario_(ss, per) {
  const t = cc_leerTabla_(ss.getSheetByName(CONFIG_SISTEMA.HOJAS_CONTABLE.LIBRO_DIARIO), [/debe/, /haber/]);
  const iFecha = cc_columna_(t, [/fecha/], 'Fecha');
  const iCuenta = cc_columna_(t, [/codigo/, /^cuenta$/, /puc/], 'Código');
  const iDebe = cc_columna_(t, [/debe/], 'Debe');
  const iHaber = cc_columna_(t, [/haber/], 'Haber');
  const iComp = cc_columnaOpcional_(t, [/comprobante/, /asiento/, /^n(o|°|umero)/]);

  const r = {
    debePeriodo: 0, haberPeriodo: 0, ingresos: 0, gastos: 0, costos: 0,
    caja: 0, bancos: 0, cajaTotal: 0, bancosTotal: 0,
    filasPeriodo: 0, comprobantesDescuadrados: []
  };
  const porComp = {};

  t.filas.forEach(f => {
    const cuenta = String(f[iCuenta] == null ? '' : f[iCuenta]).trim();
    if (!/^\d{4,}/.test(cuenta)) return;
    const debe = cc_numero_(f[iDebe]);
    const haber = cc_numero_(f[iHaber]);
    const fecha = cc_aFecha_(f[iFecha]);
    if (!fecha) return;

    if (cuenta.startsWith(CONFIG_SISTEMA.CUENTAS.CAJA)) r.cajaTotal += debe - haber;
    if (cuenta.startsWith(CONFIG_SISTEMA.CUENTAS.BANCOS)) r.bancosTotal += debe - haber;
    if (fecha >= per.fin) return;

    if (cuenta.startsWith(CONFIG_SISTEMA.CUENTAS.CAJA)) r.caja += debe - haber;
    if (cuenta.startsWith(CONFIG_SISTEMA.CUENTAS.BANCOS)) r.bancos += debe - haber;
    if (fecha < per.inicio) return;

    r.filasPeriodo++;
    r.debePeriodo += debe;
    r.haberPeriodo += haber;

    if (cuenta.startsWith('4')) r.ingresos += haber - debe;
    else if (cuenta.startsWith('59')) { /* cierre excluido */ }
    else if (cuenta.startsWith('5')) r.gastos += debe - haber;
    else if (cuenta.startsWith('6') || cuenta.startsWith('7')) r.costos += debe - haber;

    if (iComp >= 0) {
      const c = String(f[iComp]).trim() || '(sin número)';
      porComp[c] = porComp[c] || { d: 0, h: 0 };
      porComp[c].d += debe;
      porComp[c].h += haber;
    }
  });

  Object.keys(porComp).forEach(c => {
    if (Math.abs(porComp[c].d - porComp[c].h) > CIERRE_TOLERANCIA) r.comprobantesDescuadrados.push(c);
  });
  return r;
}

function cc_leerEstadosFinancieros_(ss, per) {
  const datos = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_CONTABLE.ESTADOS_FINANCIEROS).getDataRange().getValues();
  let iEnc = -1, iCol = -1;
  for (let i = 0; i < datos.length; i++) {
    const enc = datos[i].map(cc_normalizar_);
    if (enc.includes('ene') && enc.includes('dic')) {
      iEnc = i;
      iCol = enc.indexOf(CIERRE_ABREV_MES[per.mes]);
      break;
    }
  }
  if (iEnc < 0 || iCol < 0) throw new Error('No se encontró la fila de meses en Estados_Financieros.');

  const res = { ingresos: null, utilidad: null };
  datos.slice(iEnc + 1).forEach(fila => {
    const iEt = fila.findIndex(c => typeof c === 'string' && c.trim() !== '');
    if (iEt < 0) return;
    const etiqueta = cc_normalizar_(fila[iEt]);
    Object.keys(CIERRE_ETIQUETAS_EF).forEach(k => {
      if (!res[k] && CIERRE_ETIQUETAS_EF[k].some(p => p.test(etiqueta))) {
        res[k] = { etiqueta: String(fila[iEt]).trim(), valor: cc_numero_(fila[iCol]) };
      }
    });
  });
  return res;
}

function cc_leerSaldosMayor_(ss) {
  const t = cc_leerTabla_(ss.getSheetByName(CONFIG_SISTEMA.HOJAS_CONTABLE.LIBRO_MAYOR), [/codigo/, /saldo inicial/, /saldo final/]);
  const iCod = cc_columna_(t, [/codigo/], 'Código');
  const iIni = cc_columna_(t, [/saldo inicial/], 'Saldo Inicial');
  const iFin = cc_columna_(t, [/saldo final/], 'Saldo Final');
  const res = {};
  t.filas.forEach(f => {
    const cod = String(f[iCod] == null ? '' : f[iCod]).trim();
    if (cod) res[cod] = { inicial: cc_numero_(f[iIni]), final: cc_numero_(f[iFin]) };
  });
  return res;
}

function cc_enviarReporte_(per, d, utilidad, items) {
  const todoOk = items.every(i => i.estado !== 'alerta');
  const asunto = 'Cierre Contable ' + (todoOk ? 'Exitoso' : 'con Alertas') + ' - ' + per.etiqueta;
  const filas = items.map(i => '<li>' + (i.estado === 'ok' ? '✅' : '⚠️') + ' ' + cc_escaparHtml_(i.texto) + '</li>').join('');
  const html = '<h2>Reporte de Cierre Contable - ' + cc_escaparHtml_(CONFIG_SISTEMA.NOMBRE_EMPRESA) + '</h2>' +
    '<p>Periodo: <b>' + per.etiqueta + '</b></p>' +
    '<ul><li>Ingresos: ' + cc_formatearMoneda(d.ingresos) + '</li><li>Gastos: ' + cc_formatearMoneda(d.gastos) +
    '</li><li>Costos: ' + cc_formatearMoneda(d.costos) + '</li><li>Utilidad neta: ' + cc_formatearMoneda(utilidad) + '</li></ul>' +
    '<ul>' + filas + '</ul>';
  GmailApp.sendEmail(CIERRE_CORREO_ADMIN, asunto, '', { htmlBody: html });
}

function crearActivadorMensual() {
  const existe = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'ejecutarCierreContableMensual');
  if (!existe) ScriptApp.newTrigger('ejecutarCierreContableMensual').timeBased().onMonthDay(1).atHour(7).create();
}

function cc_periodo_() {
  const hoy = new Date();
  let anio = hoy.getFullYear(), mes = hoy.getMonth();
  if (!CIERRE_PERIODO && hoy.getDate() <= 5) {
    mes -= 1;
    if (mes < 0) { mes = 11; anio -= 1; }
  }
  if (CIERRE_PERIODO) {
    const p = CIERRE_PERIODO.split('-');
    anio = parseInt(p[0], 10);
    mes = parseInt(p[1], 10) - 1;
  }
  return { inicio: new Date(anio, mes, 1), fin: new Date(anio, mes + 1, 1), mes, anio, etiqueta: CIERRE_MESES[mes] + ' ' + anio };
}

function cc_normalizar_(s) {
  return String(s == null ? '' : s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
}

function cc_leerTabla_(hoja, patrones) {
  const valores = hoja.getDataRange().getValues();
  for (let i = 0; i < Math.min(valores.length, 20); i++) {
    const enc = valores[i].map(cc_normalizar_);
    if (patrones.every(p => enc.some(c => p.test(c)))) {
      return { encabezados: enc, filas: valores.slice(i + 1) };
    }
  }
  throw new Error('No se halló la fila de encabezados en "' + hoja.getName() + '".');
}

function cc_columnaOpcional_(tabla, patrones) {
  for (const p of patrones) {
    const idx = tabla.encabezados.findIndex(c => p.test(c));
    if (idx >= 0) return idx;
  }
  return -1;
}

function cc_columna_(tabla, patrones, nombre) {
  const idx = cc_columnaOpcional_(tabla, patrones);
  if (idx < 0) throw new Error('No se encontró la columna "' + nombre + '".');
  return idx;
}

function cc_numero_(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).replace(/[^\d,.\-]/g, '');
  if (!s) return 0;
  const n = parseFloat(s.replace(/\./g, '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

function cc_aFecha_(v) {
  if (v instanceof Date) return v;
  const txt = String(v == null ? '' : v).trim();
  const m = txt.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (m) return new Date(parseInt(m[3], 10), parseInt(m[2], 10) - 1, parseInt(m[1], 10));
  const iso = txt.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return new Date(+iso[1], +iso[2] - 1, +iso[3]);
  return null;
}

function cc_formatearMoneda(monto) {
  const n = Math.round(monto || 0);
  return (n < 0 ? '-$' : '$') + Math.abs(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function cc_escaparHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function cc_registrarError_(origen, referencia, mensaje) {
  try {
    const ss = SpreadsheetApp.openById(getIdContable_());
    const nombreHoja = CONFIG_SISTEMA.HOJAS_CONTABLE.LOG_ERRORES;
    let hoja = ss.getSheetByName(nombreHoja);
    if (!hoja) {
      hoja = ss.insertSheet(nombreHoja);
      hoja.appendRow(['Fecha', 'Función', 'Referencia', 'Error']);
      hoja.setFrozenRows(1);
    }
    hoja.appendRow([new Date(), origen, referencia || '', mensaje || '']);
  } catch (e) {
    Logger.log('No se pudo registrar el error en Log_Errores: ' + e.message);
  }
}
