/**
 * ============================================================
 * BACKEND DE DASHBOARD FINANCIERO INTERACTIVO (GENÉRICO)
 * ============================================================
 */

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Dashboard Financiero - ' + CONFIG_SISTEMA.NOMBRE_EMPRESA)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function db_norm_(s) {
  return String(s == null ? '' : s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
}

function db_num_(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).replace(/[^\d,.\-]/g, '');
  if (!s) return 0;
  const n = parseFloat(s.replace(/\./g, '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

function db_fecha_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  const t = String(v == null ? '' : v).trim();
  let m = t.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = t.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  return null;
}

function db_moneda_(monto) {
  const n = Math.round(monto || 0);
  return (n < 0 ? '-$' : '$') + Math.abs(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function db_saldosIniciales_(ss, alertas) {
  const res = {};
  try {
    const v = ss.getSheetByName(CONFIG_SISTEMA.HOJAS_CONTABLE.LIBRO_MAYOR).getDataRange().getValues();
    let iEnc = -1;
    for (let i = 0; i < Math.min(v.length, 20); i++) {
      const e = v[i].map(db_norm_);
      if (e.some(c => /saldo inicial/.test(c)) && e.some(c => /^codigo/.test(c))) {
        iEnc = i;
        break;
      }
    }
    if (iEnc < 0) throw new Error('no se halló la fila de encabezados');
    const enc = v[iEnc].map(db_norm_);
    const iCod = enc.findIndex(c => /^codigo/.test(c));
    const iIni = enc.findIndex(c => /saldo inicial/.test(c));
    for (let i = iEnc + 1; i < v.length; i++) {
      const cod = String(v[i][iCod] == null ? '' : v[i][iCod]).trim();
      if (/^\d{4,}$/.test(cod)) res[cod] = db_num_(v[i][iIni]);
    }
  } catch (e) {
    alertas.push('No se pudo leer el saldo inicial del Libro_Mayor (' + e.message + ').');
  }
  return res;
}

function getDashboardData(filtroMes, filtroAno) {
  const fMes = filtroMes === 'ALL' ? null : parseInt(filtroMes, 10);
  const fAno = filtroAno === 'ALL' ? null : parseInt(filtroAno, 10);
  const alertas = [];

  const ssAgenda = SpreadsheetApp.getActiveSpreadsheet();
  const datosFact = ssAgenda.getSheetByName(CONFIG_SISTEMA.HOJAS_OPERATIVAS.FACTURACION).getDataRange().getValues();
  const hf = datosFact[0].map(db_norm_);
  const colF = nombre => hf.indexOf(db_norm_(nombre));

  const idxId = colF('ID_Factura');
  const idxTotal = colF('Total_A_Pagar');
  const idxSaldo = colF('Saldo_Pendiente');
  const idxFechaLimite = colF('Fecha_Limite_Pago');
  const idxMes = colF('Mes_Facturado');
  const idxAno = colF('Año_Facturado');
  const idxApr = colF('Estado_Aprobación');

  let totalFacturado = 0, totalRecaudado = 0, totalCartera = 0;
  let cantidadPendientes = 0, cantidadVencidas = 0;
  const facturacionPorMes = {};

  const hoy = new Date();
  hoy.setHours(0, 0, 0, 0);

  for (let i = 1; i < datosFact.length; i++) {
    const fila = datosFact[i];
    if (!fila[idxId]) continue;
    if (idxApr >= 0 && db_norm_(fila[idxApr]) !== 'aprobado') continue;

    const total = db_num_(fila[idxTotal]);
    const saldo = db_num_(fila[idxSaldo]);
    const recaudo = total - saldo;
    const mesFactura = parseInt(fila[idxMes], 10);
    const anoFactura = parseInt(fila[idxAno], 10);

    if (saldo > 0) {
      totalCartera += saldo;
      cantidadPendientes++;
      const fechaLimite = idxFechaLimite >= 0 ? db_fecha_(fila[idxFechaLimite]) : null;
      if (fechaLimite && fechaLimite < hoy) cantidadVencidas++;
    }

    if ((fMes ? mesFactura === fMes : true) && (fAno ? anoFactura === fAno : true)) {
      totalFacturado += total;
      totalRecaudado += recaudo;
    }

    if (fAno ? anoFactura === fAno : true) {
      const mesLabel = String(mesFactura || '0');
      facturacionPorMes[mesLabel] = (facturacionPorMes[mesLabel] || 0) + total;
    }
  }

  const ssContable = SpreadsheetApp.openById(getIdContable_());
  const datosDiario = ssContable.getSheetByName(CONFIG_SISTEMA.HOJAS_CONTABLE.LIBRO_DIARIO).getDataRange().getValues();

  let iEnc = -1;
  for (let i = 0; i < Math.min(datosDiario.length, 20); i++) {
    const e = datosDiario[i].map(db_norm_);
    if (e.some(c => /^debe/.test(c)) && e.some(c => /^haber/.test(c))) {
      iEnc = i;
      break;
    }
  }
  if (iEnc < 0) throw new Error('Libro_Diario: no se encontró la fila de encabezados.');

  const enc = datosDiario[iEnc].map(db_norm_);
  const colD = re => enc.findIndex(c => re.test(c));
  const iFecha = colD(/^fecha/);
  const iCuenta = colD(/^codigo/);
  const iDebe = colD(/^debe/);
  const iHaber = colD(/^haber/);
  const iMesD = colD(/^mes$/);
  const iAnoD = colD(/^ano$/);

  let ingresosAcumulados = 0, gastosAcumulados = 0, costosAcumulados = 0;
  let movCaja = 0, movBancos = 0, carteraDiario = 0;

  for (let i = iEnc + 1; i < datosDiario.length; i++) {
    const f = datosDiario[i];
    const cuenta = String(f[iCuenta] == null ? '' : f[iCuenta]).trim();
    if (!/^\d{4,}/.test(cuenta)) continue;

    const debe = db_num_(f[iDebe]);
    const haber = db_num_(f[iHaber]);

    if (cuenta.startsWith(CONFIG_SISTEMA.CUENTAS.CAJA)) movCaja += debe - haber;
    if (cuenta.startsWith(CONFIG_SISTEMA.CUENTAS.BANCOS)) movBancos += debe - haber;
    if (cuenta.startsWith(CONFIG_SISTEMA.CUENTAS.CARTERA_CLIENTES)) carteraDiario += debe - haber;

    let mesAsiento = iMesD >= 0 ? parseInt(f[iMesD], 10) : NaN;
    let anoAsiento = iAnoD >= 0 ? parseInt(f[iAnoD], 10) : NaN;
    if (isNaN(mesAsiento) || isNaN(anoAsiento)) {
      const fecha = db_fecha_(f[iFecha]);
      if (fecha) {
        mesAsiento = fecha.getMonth() + 1;
        anoAsiento = fecha.getFullYear();
      }
    }

    if (!((fMes ? mesAsiento === fMes : true) && (fAno ? anoAsiento === fAno : true))) continue;

    if (cuenta.startsWith('4')) ingresosAcumulados += haber - debe;
    else if (cuenta.startsWith('59')) { /* cierre excluido */ }
    else if (cuenta.startsWith('5')) gastosAcumulados += debe - haber;
    else if (cuenta.startsWith('6') || cuenta.startsWith('7')) costosAcumulados += debe - haber;
  }

  const ini = db_saldosIniciales_(ssContable, alertas);
  const liquidezCaja = (ini[CONFIG_SISTEMA.CUENTAS.CAJA] || 0) + movCaja;
  const liquidezBancos = (ini[CONFIG_SISTEMA.CUENTAS.BANCOS] || 0) + movBancos;
  const gastosTotales = gastosAcumulados + costosAcumulados;
  const utilidadNeta = ingresosAcumulados - gastosTotales;

  const difCartera = totalCartera - carteraDiario;
  if (Math.abs(difCartera) > 1) {
    alertas.push('Cartera: agenda ' + db_moneda_(totalCartera) + ' vs Diario ' + db_moneda_(carteraDiario) + '.');
  }
  const difIngresos = ingresosAcumulados - totalFacturado;
  if (Math.abs(difIngresos) > 1) {
    alertas.push('Ingresos: Diario ' + db_moneda_(ingresosAcumulados) + ' vs agenda ' + db_moneda_(totalFacturado) + '.');
  }

  return {
    summary: {
      totalFacturado,
      totalRecaudado,
      totalCartera,
      cantidadPendientes,
      cantidadVencidas,
      ingresosAcumulados,
      gastosAcumulados: gastosTotales,
      utilidadNeta,
      liquidezCaja,
      liquidezBancos
    },
    facturacionPorMes,
    controles: {
      carteraDiario,
      diferenciaCartera: difCartera,
      diferenciaIngresos: difIngresos,
      alertas
    }
  };
}
