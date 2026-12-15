// ============================================================================
// Склад v2 — серверная часть для Google Таблиц (Apps Script).
//
// Вставьте этот код в таблицу: Расширения → Apps Script.
// Замените TOKEN на свой пароль. Затем: Развернуть → Управление развёртываниями →
// выбрать текущее развёртывание → Изменить → Новая версия → Развернуть.
// (Так URL /exec не меняется.)
//
// Каждая сущность — на отдельном листе. Запись идёт UPSERT по id.
// ============================================================================

const TOKEN = 'ВСТАВЬ_СВОЙ_ТОКЕН';

const TABS = {
  categories: {
    name: 'Категории',
    cols: ['id', 'name', 'fields', 'updatedAt', 'deleted'],
    num: [],
  },
  products: {
    name: 'Товары',
    cols: ['id', 'categoryId', 'categoryName', 'name', 'attrs', 'cost', 'retail', 'stock', 'photo', 'updatedAt', 'deleted'],
    num: ['cost', 'retail', 'stock'],
  },
  movements: {
    name: 'Движения',
    cols: ['id', 'productId', 'delta', 'kind', 'refId', 'date', 'updatedAt', 'deleted'],
    num: ['delta'],
  },
  sales: {
    name: 'Продажи',
    cols: [
      'id', 'productId', 'title', 'category', 'qty', 'unitPrice', 'unitCost',
      'priceType', 'buyer', 'date', 'updatedAt', 'deleted', 'receiptId',
      'payment', 'discountPct',
    ],
    num: ['qty', 'unitPrice', 'unitCost', 'discountPct'],
  },
  orders: {
    name: 'Заказы',
    cols: ['id', 'num', 'supplier', 'status', 'date', 'expected', 'note', 'receivedAt', 'total', 'updatedAt', 'deleted'],
    num: ['num', 'total'],
  },
  items: {
    name: 'Позиции заказов',
    cols: ['id', 'orderId', 'productId', 'title', 'qty', 'unitCost', 'received', 'paidAmount', 'attrs', 'updatedAt'],
    num: ['qty', 'unitCost', 'received', 'paidAmount'],
  },
  reservations: {
    name: 'Брони',
    cols: ['id', 'customer', 'note', 'date', 'items', 'updatedAt', 'deleted'],
    num: [],
  },
  expenses: {
    name: 'Расходы',
    cols: ['id', 'date', 'amount', 'category', 'note', 'orderId', 'updatedAt', 'deleted'],
    num: ['amount'],
  },
};

// ------------------------------------------------------------------ Чтение

function doGet(e) {
  e = e || {};
  const p = e.parameter || {};
  const callback = cleanCallback(p.callback);

  try {
    if (String(p.token || '') !== TOKEN) {
      return render({ error: 'Неверный токен. Проверьте TOKEN в Code.gs и токен в настройках.' }, callback);
    }
    const res = {};
    for (const k in TABS) res[k] = readTab(TABS[k]);
    return render(res, callback);
  } catch (err) {
    return render({ error: 'Ошибка чтения таблицы: ' + String(err && err.message ? err.message : err) }, callback);
  }
}

// ------------------------------------------------------------------- Запись

function doPost(e) {
  e = e || {};
  let body;
  try {
    body = parseBody(e);
    if (!body) throw new Error('Пустой запрос');
  } catch (err) {
    return out({ ok: false, error: 'Некорректный запрос: ' + String(err && err.message ? err.message : err) });
  }

  if (String(body.token || '') !== TOKEN) {
    return out({ ok: false, error: 'Неверный токен' });
  }

  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    lock.waitLock(25000);
    locked = true;

    const d = body.data || {};
    let acceptedOrders = {};
    for (const k in TABS) {
      if (k === 'items') continue;
      const accepted = upsert(TABS[k], Array.isArray(d[k]) ? d[k] : []);
      if (k === 'orders') acceptedOrders = accepted;
    }
    replaceItems(TABS.items, Array.isArray(d.items) ? d.items : [], acceptedOrders);

    // Окончательное удаление: строки стираются из листов.
    const purge = body.purge || {};
    for (const k in TABS) {
      if (k === 'items') continue;
      const ids = Array.isArray(purge[k]) ? purge[k] : [];
      if (ids.length) purgeRows(TABS[k], ids);
    }
    const purgedOrders = Array.isArray(purge.orders) ? purge.orders : [];
    if (purgedOrders.length) purgeRowsBy(TABS.items, 'orderId', purgedOrders);

    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: 'Ошибка записи: ' + String(err && err.message ? err.message : err) });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function parseBody(e) {
  const p = e.parameter || {};
  if (p.payload) return JSON.parse(String(p.payload));
  if (e.postData && e.postData.contents) return JSON.parse(String(e.postData.contents));
  return null;
}

// ------------------------------------------------------------------- Листы

function sheetOf(t) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const n = t.cols.length;
  let sh = ss.getSheetByName(t.name);

  if (sh) {
    const head = sh.getLastColumn() >= n
      ? sh.getRange(1, 1, 1, n).getValues()[0]
      : sh.getLastColumn() > 0
        ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
        : [];
    const trimmed = head.slice();
    while (trimmed.length && trimmed[trimmed.length - 1] === '') trimmed.pop();

    if (trimmed.length && trimmed.length < n && String(trimmed) === String(t.cols.slice(0, trimmed.length))) {
      fillHead(sh, t);
    } else if (String(head.slice(0, n)) !== String(t.cols)) {
      const looksLikeSameTable = trimmed.length > 0 && String(trimmed[0]) === String(t.cols[0]);
      if (looksLikeSameTable) {
        migrateSheet(sh, t, trimmed);
      } else if (sh.getLastRow() > 0 && sh.getLastColumn() > 0 && String(sh.getDataRange().getValues()[0]) !== '') {
        sh.setName(t.name + ' (архив ' + Utilities.formatDate(new Date(), 'GMT+3', 'yyyy-MM-dd HH-mm-ss') + ')');
        sh = null;
      } else {
        sh.clear();
        fillHead(sh, t);
      }
    }
  }

  if (!sh) {
    sh = ss.insertSheet(t.name);
    fillHead(sh, t);
  }
  return sh;
}

function migrateSheet(sh, t, oldHead) {
  const oldCols = oldHead.map(function (h) { return String(h || '').trim(); });
  const n = t.cols.length;
  const oldN = oldCols.length;
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, oldN).getValues() : [];
  const remapped = rows.map(function (row) {
    const obj = {};
    oldCols.forEach(function (c, i) { obj[c] = row[i]; });
    return t.cols.map(function (c) { return obj.hasOwnProperty(c) ? obj[c] : ''; });
  });
  sh.clear();
  fillHead(sh, t);
  if (remapped.length) {
    sh.getRange(2, 1, remapped.length, n).setValues(remapped);
  }
}

function fillHead(sh, t) {
  if (sh.getMaxColumns() < t.cols.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), t.cols.length - sh.getMaxColumns());
  }
  sh.getRange(1, 1, 1, t.cols.length).setValues([t.cols]).setFontWeight('bold');
  t.cols.forEach((c, i) => {
    sh.getRange(1, i + 1, Math.max(sh.getMaxRows() - 1, 1), 1)
      .setNumberFormat(t.num.indexOf(c) >= 0 ? '#,##0.##' : '@');
  });
  sh.getRange(1, 1, 1, t.cols.length).setNumberFormat('@');
  sh.setFrozenRows(1);
}

// ---------------------------------------------------------------- Значения

function cell(t, c, v) {
  if (t.num.indexOf(c) >= 0) {
    const n = Number(v);
    return Number.isFinite(n) ? n : 0;
  }
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v === undefined || v === null ? '' : v);
}

function readTab(t) {
  const sh = sheetOf(t);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const v = sh.getRange(2, 1, last - 1, t.cols.length).getValues();
  return v
    .filter(function (r) { return String(r[0] || '') !== ''; })
    .map(function (r) {
      const o = {};
      t.cols.forEach(function (c, i) { o[c] = r[i]; });
      return o;
    });
}

function upsert(t, items) {
  const accepted = {};
  if (!items.length) return accepted;

  const sh = sheetOf(t);
  const n = t.cols.length;
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, n).getValues() : [];
  const idx = {};
  rows.forEach(function (r, i) {
    const id = String(r[0] || '');
    if (id) idx[id] = i;
  });

  const ts = t.cols.indexOf('updatedAt');
  let changed = false;

  items.forEach(function (o) {
    if (!o || typeof o !== 'object') return;
    const id = String(o.id || '');
    if (!id) return;
    const row = t.cols.map(function (c) { return cell(t, c, o[c]); });

    if (id in idx) {
      const pos = idx[id];
      if (ts >= 0 && Number(rows[pos][ts] || 0) > Number(o.updatedAt || 0)) return;
      rows[pos] = row;
    } else {
      idx[id] = rows.length;
      rows.push(row);
    }
    accepted[id] = true;
    changed = true;
  });

  if (changed) {
    ensureRows(sh, rows.length + 1);
    sh.getRange(2, 1, rows.length, n).setValues(rows);
  }
  return accepted;
}

function replaceItems(t, items, accepted) {
  const orderIds = Object.keys(accepted);
  if (!orderIds.length) return;

  const sh = sheetOf(t);
  const n = t.cols.length;
  const last = sh.getLastRow();
  const old = last > 1 ? sh.getRange(2, 1, last - 1, n).getValues() : [];
  const oi = t.cols.indexOf('orderId');

  const keep = old.filter(function (r) {
    const id = String(r[0] || '');
    if (!id) return false;
    return !accepted[String(r[oi] || '')];
  });

  const add = items
    .filter(function (o) { return o && accepted[String(o.orderId || '')]; })
    .map(function (o) { return t.cols.map(function (c) { return cell(t, c, o[c]); }); });

  const all = keep.concat(add);
  if (last > 1) sh.getRange(2, 1, last - 1, n).clearContent();
  if (all.length) {
    ensureRows(sh, all.length + 1);
    sh.getRange(2, 1, all.length, n).setValues(all);
  }
}

function ensureRows(sh, needed) {
  const have = sh.getMaxRows();
  if (have < needed) sh.insertRowsAfter(have, needed - have);
}

function purgeRows(t, ids) {
  purgeRowsBy(t, t.cols[0], ids);
}

function purgeRowsBy(t, column, ids) {
  if (!ids.length) return;
  const set = {};
  ids.forEach(function (id) { set[String(id)] = true; });

  const sh = sheetOf(t);
  const n = t.cols.length;
  const last = sh.getLastRow();
  if (last < 2) return;

  const col = t.cols.indexOf(column);
  if (col < 0) return;

  const rows = sh.getRange(2, 1, last - 1, n).getValues();
  const keep = rows.filter(function (r) { return !set[String(r[col] || '')]; });
  sh.getRange(2, 1, last - 1, n).clearContent();
  if (keep.length) {
    ensureRows(sh, keep.length + 1);
    sh.getRange(2, 1, keep.length, n).setValues(keep);
  }
}

// ------------------------------------------------------------------ Ответ

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

function render(o, callback) {
  const json = JSON.stringify(o);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function cleanCallback(value) {
  const s = String(value || '');
  return /^[A-Za-z_$][A-Za-z0-9_$]{0,80}$/.test(s) ? s : '';
}