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
 *
 * Bajas de terneras (Mauricio 01/01/27): los periodos de cierre son la línea gruesa de Observaciones del
 * control diario (igual en todas las fincas), anotados en la hoja CIERRES (col A = último día del periodo).
 *  - Si la ternera muere en el MISMO periodo en que nació: para la empresa nunca existió. El parto se
 *    reporta como mortinato (ENT o VEN) y el número se pierde (ya estaba en la orejera; no se vuelve a usar).
 *  - Abortos: TODOS se registran en la app (Mauricio 01/01/27; nada a mano). Se pregunta si entra a ordeño y los días que le
 *    faltaban al parto. Entra a ordeño: cuenta como parto sin número, "Parto 219 ABO-38" (en InterHerd PAR + ABO el mismo día).
 *    No entra: "Aborto 219 ABO-38 no entra a ordeño" (no suma en Partos). Los casos con cambio de grupo se consultan al subir.
 *  - Si muere después de un cierre: baja normal el día de la muerte ("Muerte ternera 3200 S7 Neumonia ENT").
 */
const HOJA_PAR = 'PARTOS';
const HOJA_CONSEC = 'CONSECUTIVO';
const ENC_PAR = ['ID','REGISTRADO','FINCA','FECHA PARTO','MADRE','CRIA','SEXO','ESTADO','CARNE','MELLIZOS',
                 'NUMERO CRIA','LINEA CONTROL DIARIO','OBSERVACIONES','ESTADO INTERHERD','NOTA CARGA','REGISTRADO POR','ACTUALIZADO',
                 'BAJA FECHA','BAJA DESTINO','BAJA CAUSA','BAJA TIPO','LINEA BAJA','BAJA REGISTRADA POR','ABORTO ENTRA A ORDEÑO'];
const HOJA_CIERRES = 'CIERRES';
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
  if (sh.getLastColumn() < ENC_PAR.length)   // hoja creada antes de las columnas de baja
    sh.getRange(1,1,1,ENC_PAR.length).setValues([ENC_PAR]).setFontWeight('bold').setBackground('#d9d9d9');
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
      obs: r[12], ih: r[13],
      bajaFecha: r[17] instanceof Date ? Utilities.formatDate(r[17], 'America/Bogota', 'yyyy-MM-dd') : '',
      bajaDestino: r[18] || '', bajaCausa: r[19] || '', bajaTipo: r[20] || '', lineaBaja: r[21] || '', ordeno: r[23] || '' }));
  }
  const ci = cierres_();
  return { ultimo: ultimo, fincasConsec: FINCAS_CONSEC, filas: filas,
           cierres: ci.map(c => Utilities.formatDate(c, 'America/Bogota', 'yyyy-MM-dd')) };
}

/** Fechas de cierre (último día de cada periodo), de menor a mayor. */
function cierres_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_CIERRES);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,1).getValues().map(r => r[0]).filter(d => d instanceof Date)
           .map(d => new Date(d.getFullYear(), d.getMonth(), d.getDate())).sort((a, b) => a - b);
}

/**
 * Baja de una ternera con número registrada en la app.
 * b = {id: 'idParto#n', fecha: 'yyyy-mm-dd', destino: 'ENT'|'VEN', causa}
 * Mismo periodo (ningún cierre entre el nacimiento y la muerte) = nunca existió: el parto pasa a
 * "Mortinato ENT/VEN" y el número queda perdido. Si hubo cierre en medio = baja normal.
 * Devuelve {ok, tipo: 'PERIODO'|'NORMAL', linea, lineaBaja}.
 */
function bajaCria(codigo, b) {
  const a = accesoParto_(codigo);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = hojaPartos_();
    const n = sh.getLastRow();
    if (n < 2) throw new Error('NO HAY PARTOS');
    const d = sh.getRange(2,1,n-1,ENC_PAR.length).getValues();
    const i = d.findIndex(r => String(r[0]) === String(b && b.id));
    if (i < 0) throw new Error('NO ENCONTRÉ ESA TERNERA');
    const r = d[i];
    if (!a.fincas.includes(r[2])) throw new Error('FINCA NO PERMITIDA');
    const num = String(r[10] || '');
    if (!num || r[7] !== 'VIVA') throw new Error('SOLO PARA TERNERAS VIVAS CON NÚMERO');
    if (r[17] instanceof Date) return { ok: true, tipo: r[20] === 'NORMAL' ? 'NORMAL' : 'PERIODO', linea: r[11], lineaBaja: r[21], ya: true };
    const destino = b.destino === 'VEN' ? 'VEN' : 'ENT';
    const f = String(b.fecha || '').split('-');
    const fecha = new Date(Number(f[0]), Number(f[1]) - 1, Number(f[2]));
    const nac = new Date(r[3].getFullYear(), r[3].getMonth(), r[3].getDate());
    const hoy = new Date();
    if (isNaN(fecha) || fecha > new Date(hoy.getTime() + 86400000)) throw new Error('FECHA NO VÁLIDA');
    if (fecha < nac) throw new Error('LA FECHA ES ANTES DEL PARTO');
    const causa = up_(b.causa);
    const medio = cierres_().filter(c => c >= nac && c < fecha);
    const dd = x => Utilities.formatDate(x, 'America/Bogota', 'dd/MM/yy');
    const fila = i + 2;
    let tipo, linea = r[11], lineaBaja;
    if (!medio.length) {
      tipo = 'PERIODO';
      linea = String(r[11]).replace('H(' + num + ')', 'Mortinato ' + destino);
      lineaBaja = 'Corregir el parto del ' + dd(nac) + ': ' + linea + ' (número ' + num + ' perdido, murió en el periodo)';
      // todas las filas del mismo parto llevan la misma línea
      const base = String(r[0]).split('#')[0];
      d.forEach((x, j) => { if (String(x[0]).split('#')[0] === base) sh.getRange(j + 2, 12).setValue(linea); });
    } else {
      tipo = 'NORMAL';
      lineaBaja = 'Muerte ternera ' + num + (causa ? ' ' + causa.charAt(0) + causa.slice(1).toLowerCase() : '') + ' ' + destino;
    }
    const estIH = String(r[13] || '');
    sh.getRange(fila, 18, 1, 6).setValues([[fecha, destino, causa,
      tipo === 'PERIODO' ? 'MURIO EN EL PERIODO (NUMERO PERDIDO)' : 'NORMAL', lineaBaja, a.operario]]);
    if (estIH === 'CARGADO') sh.getRange(fila, 14, 1, 2).setValues([['CAMBIÓ DESPUÉS DE CARGADO', 'BAJA ' + dd(fecha) + ' ' + destino]]);
    sh.getRange(fila, 17).setValue(new Date());
    return { ok: true, tipo: tipo, linea: linea, lineaBaja: lineaBaja };
  } finally { lock.releaseLock(); }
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
          if (est === 'ABORTO') txt = Number(c.faltan) > 0 ? 'ABO-' + Math.round(Number(c.faltan)) : 'ABO';   // aborto que entra a ordeño: días que faltaban al parto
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
                  num, '', [est === 'ABORTO' && Number(c.faltan) > 0 ? 'ABORTO, FALTABAN ' + Math.round(Number(c.faltan)) + ' DIAS AL PARTO' : '', up_(p.obs)].filter(Boolean).join(' - '), 'PENDIENTE', '', a.operario, new Date(), '', '', '', '', '', '', ''];
        });
        const soloAborto = crias.every(c => c.estado === 'ABORTO'), ordeno = !soloAborto || crias.some(c => c.ordeno);
        const linea = soloAborto && !ordeno ? 'Aborto ' + madre + ' ' + partes.join(', ') + ' no entra a ordeño'
                    : 'Parto ' + madre + ' ' + (freemartin ? 'gemelos H y M freemartin' : partes.join(', '));
        filasP.forEach(r => { r[23] = soloAborto ? (ordeno ? 'SI' : 'NO') : ''; });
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
