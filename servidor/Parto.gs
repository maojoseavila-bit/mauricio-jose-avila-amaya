/**
 * PARTO.gs (01/01/27) - archivo APARTE. Módulo PARTO de la app: registra partos y da el consecutivo
 * de las terneras (NNNN S7) en el servidor, con bloqueo, para que nunca se repita ni se salte.
 * Solo para quien tenga SI en ACCESOS columna I (PARTO). Prueba: solo Mauricio.
 * El doPost de Chequeo.gs llama a obtenerPartos y registrarPartos.
 *
 * Regla (control diario RCB, confirmada por Mauricio 01/01/27):
 *  - UN solo consecutivo para toda la regional RCB (sin EL AGRADO). Último usado en 2026: 3199 S6.
 *  - Formato "NNNN Sx": x = año de nacimiento - 2020 (2027 = S7). El número NO se reinicia con el año.
 *  - Reciben número: hembras de leche vivas, también las dos de unas mellizas hembra.
 *  - No reciben: machos, mortinatos, abortos, hembras de carne (H-Angus), freemartin (mellizos H y M)
 *    y la hembra débil que se vende (H-débil VEN).
 */
const HOJA_PAR = 'PARTOS';
const HOJA_CONSEC = 'CONSECUTIVO';
const ENC_PAR = ['ID','REGISTRADO','FINCA','FECHA PARTO','MADRE','CRIA','SEXO','ESTADO','CARNE','MELLIZOS',
                 'NUMERO CRIA','LINEA CONTROL DIARIO','OBSERVACIONES','ESTADO INTERHERD','NOTA CARGA','REGISTRADO POR','ACTUALIZADO'];
const FINCAS_CONSEC = ['BACHUE','CAMPO DAVID','EL BOLO','ESPLENDOR','LA AUSTRALIA','LA VIRGEN','LAS VEGAS','MATULA',
                       'MIÑA','PUNTA DE VEGA','SAN JUAN','SANTA TERESA','VERAGUAS','VILLA ROMANA'];

/** Permiso: ACCESOS columna I = SI en la fila del código. */
function accesoParto_(codigo) {
  const a = acceso_(codigo);
  const c = String(codigo || '').trim().toUpperCase();
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_ACC);
  const filas = sh.getLastColumn() >= 9 ? sh.getRange(2,1,sh.getLastRow()-1,9).getDisplayValues() : [];
  const f = filas.find(r => r[0].trim().toUpperCase() === c);
  if (!f || f[8].trim().toUpperCase() !== 'SI') throw new Error('SIN PERMISO DE PARTO');
  return a;
}

function hojaPartos_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(HOJA_PAR);
  if (!sh) {
    sh = ss.insertSheet(HOJA_PAR);
    sh.getRange(1,1,1,ENC_PAR.length).setValues([ENC_PAR]).setFontWeight('bold').setBackground('#d9d9d9');
    sh.setFrozenRows(1);
    sh.getRange('E:E').setNumberFormat('@'); sh.getRange('K:K').setNumberFormat('@');
  }
  return sh;
}

/** Partos registrados de las fincas de la persona (últimos 120 días) + último consecutivo. */
function obtenerPartos(codigo) {
  const a = accesoParto_(codigo);
  const ss = SpreadsheetApp.getActive();
  const cs = ss.getSheetByName(HOJA_CONSEC);
  const ultimo = cs ? Number(cs.getRange('B1').getValue()) : null;
  const sh = ss.getSheetByName(HOJA_PAR);
  let filas = [];
  if (sh && sh.getLastRow() > 1) {
    const d = sh.getRange(2,1,sh.getLastRow()-1,ENC_PAR.length).getValues();
    const lim = new Date(); lim.setDate(lim.getDate() - 120);
    filas = d.filter(r => a.fincas.includes(r[2]) && r[3] instanceof Date && r[3] >= lim).map(r => ({
      id: String(r[0]), finca: r[2], fecha: Utilities.formatDate(r[3], 'America/Bogota', 'yyyy-MM-dd'), madre: String(r[4]),
      cria: r[5], sexo: r[6], estado: r[7], carne: r[8], mellizos: r[9], numero: String(r[10] || ''), linea: r[11],
      obs: r[12], ih: r[13] }));
  }
  return { ultimo: ultimo, fincasConsec: FINCAS_CONSEC, filas: filas };
}

/**
 * Recibe partos del celular: [{id, finca, fecha 'yyyy-mm-dd', madre, crias:[{sexo:'H'|'M', estado:'VIVA'|'MORTINATO'|'ABORTO', carne:bool, vende:bool}], obs}].
 * Un parto que ya llegó (mismo id) no se vuelve a numerar: devuelve lo que ya tiene (reintentos sin señal).
 * Devuelve [{id, ok, numeros[], linea, error}].
 */
function registrarPartos(codigo, lista) {
  const a = accesoParto_(codigo);
  const ss = SpreadsheetApp.getActive();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = hojaPartos_();
    const cs = ss.getSheetByName(HOJA_CONSEC);
    if (!cs) throw new Error('FALTA LA HOJA CONSECUTIVO');
    let ultimo = Number(cs.getRange('B1').getValue());
    if (!ultimo) throw new Error('CONSECUTIVO SIN NÚMERO');
    const n = sh.getLastRow();
    const viejas = n > 1 ? sh.getRange(2,1,n-1,ENC_PAR.length).getValues() : [];
    const res = [], nuevas = [];
    const hoy = new Date();
    (lista || []).forEach(p => {
      const previas = viejas.filter(r => String(r[0]).split('#')[0] === String(p.id));
      if (previas.length) {       // ya estaba: no se numera otra vez
        res.push({ id: p.id, ok: true, numeros: previas.map(r => String(r[10] || '')).filter(Boolean), linea: previas[0][11] });
        return;
      }
      try {
        if (!a.fincas.includes(p.finca)) throw new Error('FINCA NO PERMITIDA');
        const f = String(p.fecha || '').split('-');
        const fecha = new Date(Number(f[0]), Number(f[1]) - 1, Number(f[2]));
        if (isNaN(fecha) || fecha > new Date(hoy.getTime() + 86400000)) throw new Error('FECHA NO VÁLIDA');
        if ((hoy - fecha) / 86400000 > 60) throw new Error('FECHA DE HACE MÁS DE 60 DÍAS');
        const madre = up_(p.madre);
        if (!madre) throw new Error('FALTA LA MADRE');
        // misma madre con parto en los últimos 200 días = repetido
        const rep = viejas.concat(nuevas).find(r => r[2] === p.finca && String(r[4]) === madre && r[13] !== 'ANULADO' &&
                                           r[3] instanceof Date && Math.abs(fecha - r[3]) / 86400000 < 200);
        if (rep) throw new Error('LA ' + madre + ' YA TIENE PARTO DEL ' + Utilities.formatDate(rep[3], 'America/Bogota', 'dd/MM/yy'));
        const crias = (p.crias || []).slice(0, 3);
        if (!crias.length) throw new Error('FALTA LA CRÍA');
        const consec = FINCAS_CONSEC.includes(p.finca);
        const hayM = crias.some(c => c.sexo === 'M'), hayH = crias.some(c => c.sexo === 'H');
        const freemartin = crias.length > 1 && hayM && hayH;
        const serie = ' S' + (fecha.getFullYear() - 2020);
        const numeros = [], partes = [];
        const filasP = crias.map((c, i) => {
          const est = ['VIVA','MORTINATO','ABORTO'].includes(c.estado) ? c.estado : 'VIVA';
          let num = '', txt;
          if (est === 'ABORTO') txt = 'Aborto';
          else if (est === 'MORTINATO') txt = 'Mortinato';
          else if (c.sexo === 'M') txt = 'Macho';
          else if (c.carne) txt = 'H-Angus';
          else if (c.vende) txt = 'H-débil VEN';
          else if (freemartin) txt = 'H freemartin';
          else if (!consec) txt = 'Hembra';
          else { ultimo += 1; num = ultimo + serie; numeros.push(num); txt = 'H(' + num + ')'; }
          partes.push(txt);
          return [p.id + '#' + (i + 1), new Date(p.creado || Date.now()), p.finca, fecha, madre, i + 1,
                  c.sexo === 'M' ? 'MACHO' : 'HEMBRA', est, c.carne ? 'SI' : (c.vende && c.sexo !== 'M' ? 'DEBIL VEN' : ''), crias.length > 1 ? 'SI' : '',
                  num, '', up_(p.obs), 'PENDIENTE', '', a.operario, new Date()];
        });
        const linea = 'Parto ' + madre + ' ' + (freemartin ? 'gemelos H y M freemartin' : partes.join(', '));
        filasP.forEach(r => { r[11] = linea; nuevas.push(r); });
        res.push({ id: p.id, ok: true, numeros: numeros, linea: linea });
      } catch (err) {
        res.push({ id: p.id, ok: false, error: String(err && err.message || err) });
      }
    });
    if (nuevas.length) {
      sh.getRange(sh.getLastRow()+1, 1, nuevas.length, ENC_PAR.length).setValues(nuevas);
      cs.getRange('B1').setValue(ultimo);
      cs.getRange('B2').setValue(new Date());
    }
    return res;
  } finally { lock.releaseLock(); }
}
