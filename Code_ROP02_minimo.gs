/**
 * Apps Script mínimo para esta app nueva.
 * Reemplazá los IDs de planilla y nombres de hoja por los tuyos.
 * Acciones disponibles: health, rop02_jm, rop02_fs
 */

const CONFIG = {
  rop02_jm: {
    spreadsheetId: 'PEGAR_ID_PLANILLA_ROP02_JM',
    sheetName: 'R_OP02_JM'
  },
  rop02_fs: {
    spreadsheetId: 'PEGAR_ID_PLANILLA_ROP02_FS',
    sheetName: 'R_OP02_FS'
  }
};

function doGet(e) {
  const action = String(e?.parameter?.action || '').trim();

  if (action === 'health') {
    return json_({ ok: true, app: 'Control Equipos y Errores', sources: Object.keys(CONFIG) });
  }

  if (action === 'rop02_jm' || action === 'rop02_fs') {
    return json_(leerFuente_(CONFIG[action]));
  }

  return json_({ ok: false, error: { message: 'Acción no permitida: ' + action } });
}

function leerFuente_(cfg) {
  try {
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const sh = ss.getSheetByName(cfg.sheetName);
    if (!sh) throw new Error('No existe la hoja: ' + cfg.sheetName);

    const values = sh.getDataRange().getValues();
    if (values.length < 2) return { ok: true, data: [] };

    // La app original normaliza ROP02 por estructura; igual enviamos objetos por encabezado.
    const headers = values[0].map(h => String(h || '').trim());
    const data = values.slice(1).filter(r => r.some(c => c !== '' && c != null)).map(row => {
      const obj = {};
      headers.forEach((h, i) => obj[h || ('col_' + (i + 1))] = row[i]);
      return obj;
    });

    return { ok: true, data };
  } catch (err) {
    return { ok: false, error: { message: err.message } };
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
