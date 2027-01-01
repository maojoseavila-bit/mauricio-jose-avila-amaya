/**
 * CHEQUEO.gs (29/12/26) - archivo APARTE de Code.gs, no cambia nada de lo que ya funciona.
 * Este doPost reemplaza al de Code.gs (en Apps Script vale el último archivo) y agrega
 * obtenerChequeo y guardarChequeo. Las 4 funciones de los inseminadores siguen iguales.
 */
function doPost(e) {
  let r;
  try {
    const b = JSON.parse(e.postData.contents);
    const f = { entrar: entrar, obtenerVacas: obtenerVacas, guardarServicios: guardarServicios, serviciosFinca: serviciosFinca,
                obtenerChequeo: obtenerChequeo, guardarChequeo: guardarChequeo,
                obtenerPartos: obtenerPartos, registrarPartos: registrarPartos, bajaCria: bajaCria }[b.fn];   // PARTO: en Parto.gs (01/01/27)
    if (!f) throw new Error('FUNCION NO VALIDA');
    r = { ok: true, data: f.apply(null, b.args || []) };
  } catch (err) {
    r = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

/* ===================== MÓDULO CHEQUEO (v5, 29/12/26) =====================
 * Solo para quien tenga SI en ACCESOS columna H (CHEQUEO). El servidor lo revisa en cada llamada:
 * a los demás no les entrega el listado ni les deja guardar.
 * LISTA CHEQUEO: el listado de chequeo de cada finca (lo carga Claude desde CHEQUEO-FINCA-DD MM AA.xlsx).
 * RESULTADOS CHEQUEO: lo que se anota en campo, una fila por vaca y chequeo. Si se corrige en el celular,
 * llega con el mismo ID y se reescribe la fila (vale lo último).
 */
const HOJA_LCHQ = 'LISTA CHEQUEO';
const HOJA_RCHQ = 'RESULTADOS CHEQUEO';
const ENC_RCHQ = ['ID','REGISTRADO','FINCA','FECHA CHEQUEO','NUMERO','GRUPO','EVENTO PROGRAMADO','RESULTADO',
                  'DIAS PREÑEZ','TRATAMIENTO','COMENTARIO','EN LISTADO','ESTADO INTERHERD','NOTA CARGA','REGISTRADO POR','ACTUALIZADO'];

/** Permiso: ACCESOS columna H = SI en la fila del código. */
function accesoChequeo_(codigo) {
  const a = acceso_(codigo);
  const c = String(codigo || '').trim().toUpperCase();
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_ACC);
  const filas = sh.getLastColumn() >= 8 ? sh.getRange(2,1,sh.getLastRow()-1,8).getDisplayValues() : [];
  const f = filas.find(r => r[0].trim().toUpperCase() === c);
  if (!f || f[7].trim().toUpperCase() !== 'SI') throw new Error('SIN PERMISO DE CHEQUEO');
  return a;
}

/** Listado de chequeo de las fincas de la persona: {c: encabezados, r: filas}. */
function obtenerChequeo(codigo) {
  const a = accesoChequeo_(codigo);
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_LCHQ);
  if (!sh || sh.getLastRow() < 2) return { c: [], r: [] };
  const d = sh.getRange(1,1,sh.getLastRow(),sh.getLastColumn()).getDisplayValues();
  const c = d[0].map(x => String(x).trim()), iF = c.indexOf('FINCA');
  return { c: c, r: d.slice(1).filter(r => a.fincas.includes(r[iF])) };
}

/** Recibe resultados del celular. Mismo ID = misma vaca y chequeo: se reescribe con lo último. */
function guardarChequeo(codigo, lista) {
  const a = accesoChequeo_(codigo);
  const ss = SpreadsheetApp.getActive();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let sh = ss.getSheetByName(HOJA_RCHQ);
    if (!sh) {
      sh = ss.insertSheet(HOJA_RCHQ);
      sh.getRange(1,1,1,ENC_RCHQ.length).setValues([ENC_RCHQ]).setFontWeight('bold').setBackground('#d9d9d9');
      sh.setFrozenRows(1);
      sh.getRange('E:E').setNumberFormat('@');
    }
    const n = sh.getLastRow();
    const filaDe = {};
    if (n > 1) sh.getRange(2,1,n-1,1).getValues().forEach((r, i) => { filaDe[String(r[0])] = i + 2; });
    const nuevas = [], ok = [];
    lista.forEach(x => {
      if (!a.fincas.includes(x.finca) || !x.id) return;
      const p = String(x.fecha).split('-');
      const fecha = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
      const v = [x.id, new Date(x.creado || Date.now()), x.finca, fecha, up_(x.numero), up_(x.grupo), up_(x.evento),
                 up_(x.resultado), x.dias ? Number(x.dias) : '', up_((x.trat || []).join(', ')), up_(x.obs),
                 x.enListado ? 'SI' : 'NO', 'PENDIENTE', '', a.operario, new Date()];
      const f = filaDe[String(x.id)];
      if (f) {
        const est = String(sh.getRange(f, 13).getValue()).toUpperCase();
        if (est === 'CARGADO') { v[12] = 'CAMBIÓ DESPUÉS DE CARGADO'; }
        sh.getRange(f, 1, 1, v.length).setValues([v]);
      } else nuevas.push(v);
      ok.push({ id: x.id, v: x.v || 0 });
    });
    if (nuevas.length) sh.getRange(sh.getLastRow()+1, 1, nuevas.length, nuevas[0].length).setValues(nuevas);
    return ok;
  } finally { lock.releaseLock(); }
}
