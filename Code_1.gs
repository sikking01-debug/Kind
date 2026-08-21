/**
 * KIND PHARMACY — CLOUD SYNC BACKEND
 * -----------------------------------
 * Paste this into Extensions > Apps Script of a Google Sheet, then deploy
 * as a Web App (Execute as: Me, Who has access: Anyone).
 * Copy the resulting /exec URL into KP_CLOUD_URL in each HTML file.
 */

function getSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

function sheetToObjects(sh) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  const rows = values.slice(1);
  return rows
    .filter(r => r.join('') !== '') // skip blank rows
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = e.parameter.action;
  try {
    if (action === 'catalog') {
      const sh = getSheet('Catalog', ['id','name','conversionUnit','genericName','manufacturer','netCost','retail']);
      return jsonOut({ ok: true, items: sheetToObjects(sh) });
    }
    if (action === 'sales') {
      const sh = getSheet('Sales', ['id','dateISO','datetime','patient','phone','paymentMode','itemsJSON',
        'subtotal','discountAmount','grand','profit','cashReceived','changeDue','status','returnedAt','creditSettled']);
      const objs = sheetToObjects(sh).map(o => {
        try { o.items = JSON.parse(o.itemsJSON || '[]'); } catch (err) { o.items = []; }
        delete o.itemsJSON;
        return o;
      });
      return jsonOut({ ok: true, sales: objs });
    }
    if (action === 'kv') {
      const sh = getSheet('KV', ['key','value','updatedAt']);
      const rows = sheetToObjects(sh);
      const row = rows.find(r => r.key === e.parameter.key);
      return jsonOut({ ok: true, value: row ? row.value : null });
    }
    if (action === 'table') {
      const sh = getSheet('T_' + e.parameter.name, ['id','json','updatedAt']);
      const rows = sheetToObjects(sh);
      const items = rows.map(r => {
        try { return JSON.parse(r.json); } catch (err) { return null; }
      }).filter(x => x !== null);
      return jsonOut({ ok: true, items: items });
    }
    return jsonOut({ ok: false, error: 'unknown action' });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;

    if (action === 'saveCatalog') {
      const sh = getSheet('Catalog', ['id','name','conversionUnit','genericName','manufacturer','netCost','retail']);
      sh.clearContents();
      sh.appendRow(['id','name','conversionUnit','genericName','manufacturer','netCost','retail']);
      const rows = (body.items || []).map(m => [m.id, m.name, m.conversionUnit, m.genericName, m.manufacturer, m.netCost, m.retail]);
      if (rows.length) sh.getRange(2, 1, rows.length, 7).setValues(rows);
      return jsonOut({ ok: true, count: rows.length });
    }

    if (action === 'addSale') {
      const sh = getSheet('Sales', ['id','dateISO','datetime','patient','phone','paymentMode','itemsJSON',
        'subtotal','discountAmount','grand','profit','cashReceived','changeDue','status','returnedAt','creditSettled']);
      const s = body.sale;
      sh.appendRow([s.id, s.dateISO, s.datetime, s.patient, s.phone, s.paymentMode, JSON.stringify(s.items || []),
        s.subtotal, s.discountAmount, s.grand, s.profit, s.cashReceived, s.changeDue,
        s.status, s.returnedAt || '', s.creditSettled]);
      return jsonOut({ ok: true });
    }

    if (action === 'updateSale') {
      const sh = getSheet('Sales', ['id','dateISO','datetime','patient','phone','paymentMode','itemsJSON',
        'subtotal','discountAmount','grand','profit','cashReceived','changeDue','status','returnedAt','creditSettled']);
      const values = sh.getDataRange().getValues();
      const headers = values[0];
      const idCol = headers.indexOf('id');
      for (let i = 1; i < values.length; i++) {
        if (values[i][idCol] === body.id) {
          Object.keys(body.patch || {}).forEach(k => {
            const col = headers.indexOf(k);
            if (col > -1) sh.getRange(i + 1, col + 1).setValue(body.patch[k]);
          });
          return jsonOut({ ok: true });
        }
      }
      return jsonOut({ ok: false, error: 'sale not found' });
    }

    if (action === 'setKV') {
      const sh = getSheet('KV', ['key','value','updatedAt']);
      const values = sh.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] === body.key) {
          sh.getRange(i + 1, 2, 1, 2).setValues([[body.value, new Date().toISOString()]]);
          return jsonOut({ ok: true });
        }
      }
      sh.appendRow([body.key, body.value, new Date().toISOString()]);
      return jsonOut({ ok: true });
    }

    if (action === 'saveTable') {
      const sh = getSheet('T_' + body.name, ['id','json','updatedAt']);
      sh.clearContents();
      sh.appendRow(['id','json','updatedAt']);
      const now = new Date().toISOString();
      const rows = (body.items || []).map(item => [item.id, JSON.stringify(item), now]);
      if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
      return jsonOut({ ok: true, count: rows.length });
    }

    // Per-row add/update for a T_<name> table. Unlike saveTable (which
    // clobbers the whole sheet), this only ever touches the one row whose
    // id matches — so two devices adding/editing different rows at the
    // same time both survive instead of one overwriting the other.
    if (action === 'upsertTableItem') {
      const item = body.item;
      if (!item || item.id === undefined || item.id === null || item.id === '') {
        return jsonOut({ ok: false, error: 'item.id required' });
      }
      const sh = getSheet('T_' + body.name, ['id','json','updatedAt']);
      const values = sh.getDataRange().getValues();
      const now = new Date().toISOString();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === String(item.id)) {
          sh.getRange(i + 1, 1, 1, 3).setValues([[item.id, JSON.stringify(item), now]]);
          return jsonOut({ ok: true, created: false });
        }
      }
      sh.appendRow([item.id, JSON.stringify(item), now]);
      return jsonOut({ ok: true, created: true });
    }

    // Batch version of upsertTableItem — takes MANY items in ONE request.
    // Bulk-add / import need this: firing one upsertTableItem request per
    // item means dozens of simultaneous doPost executions hitting the same
    // sheet at once, which race each other (each reads the sheet before
    // the others' appends land) and silently drop items. Reading the
    // sheet once, applying every change, then writing once avoids that.
    if (action === 'upsertTableItems') {
      const items = body.items || [];
      const sh = getSheet('T_' + body.name, ['id','json','updatedAt']);
      const values = sh.getDataRange().getValues();
      const now = new Date().toISOString();
      const idToRow = {};
      for (let i = 1; i < values.length; i++) {
        idToRow[String(values[i][0])] = i + 1; // 1-based sheet row number
      }
      const newRows = [];
      items.forEach(item => {
        if (!item || item.id === undefined || item.id === null || item.id === '') return;
        const rowNum = idToRow[String(item.id)];
        if (rowNum) {
          sh.getRange(rowNum, 1, 1, 3).setValues([[item.id, JSON.stringify(item), now]]);
        } else {
          newRows.push([item.id, JSON.stringify(item), now]);
        }
      });
      if (newRows.length) {
        sh.getRange(sh.getLastRow() + 1, 1, newRows.length, 3).setValues(newRows);
      }
      return jsonOut({ ok: true, count: items.length });
    }

    // Per-row delete for a T_<name> table — same reasoning as above.
    if (action === 'deleteTableItem') {
      const sh = getSheet('T_' + body.name, ['id','json','updatedAt']);
      const values = sh.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === String(body.id)) {
          sh.deleteRow(i + 1);
          return jsonOut({ ok: true });
        }
      }
      return jsonOut({ ok: false, error: 'item not found' });
    }

    // Batch version of deleteTableItem — same rationale as upsertTableItems.
    if (action === 'deleteTableItems') {
      const idSet = {};
      (body.ids || []).forEach(id => idSet[String(id)] = true);
      const sh = getSheet('T_' + body.name, ['id','json','updatedAt']);
      const values = sh.getDataRange().getValues();
      // Delete from bottom to top so earlier deletions don't shift the
      // row numbers of rows still waiting to be checked/deleted.
      for (let i = values.length - 1; i >= 1; i--) {
        if (idSet[String(values[i][0])]) {
          sh.deleteRow(i + 1);
        }
      }
      return jsonOut({ ok: true });
    }

    return jsonOut({ ok: false, error: 'unknown action' });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}
