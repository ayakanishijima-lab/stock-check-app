/**
 * 棚卸確認専用アプリ - Google Apps Script
 * 既存スプレッドシートは読み取り専用で参照します。
 *
 * 初回設定:
 * 1. SPREADSHEET_ID に対象スプレッドシートIDを設定
 * 2. 必要に応じて DATA_SHEET_NAME を変更
 * 3. setup() を実行して権限を承認
 * 4. ウェブアプリとしてデプロイ
 */

const SPREADSHEET_ID = '1FxQvFTrzdPvdYo92JCKncunoTYIVUC0Pxwlj8UaFDXE';
const DATA_SHEET_NAME = 'データ';
const CANCEL_SHEET_NAME = '取消ログ';

// 「取消ログ」に登録IDがあるデータを集計から除外します。
// 取消ログの列構成が異なる場合は false にしてください。
const EXCLUDE_CANCELLED = true;

function doGet(e) {
  const callback = e && e.parameter ? e.parameter.callback : '';

  try {
    const action = (e && e.parameter && e.parameter.action) || 'ping';

    if (action === 'ping') {
      return output_({ ok: true, message: '棚卸確認API稼働中' }, callback);
    }

    if (action === 'dates') {
      return output_({ ok: true, dates: getDates_() }, callback);
    }

    if (action === 'report') {
      const date = String(e.parameter.date || '').trim();
      const mode = String(e.parameter.mode || '').trim();

      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
        throw new Error('日付の指定が正しくありません。');
      }
      if (!['producer', 'warehouse'].includes(mode)) {
        throw new Error('集計方法が正しくありません。');
      }

      return output_({ ok: true, report: makeReport_(date, mode) }, callback);
    }

    throw new Error('不明な操作です。');

  } catch (err) {
    return output_({ ok: false, message: String(err.message || err) }, callback);
  }
}

function setup() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) throw new Error('「' + DATA_SHEET_NAME + '」シートが見つかりません。');
  const headers = sheet.getRange(1, 1, 1, Math.max(11, sheet.getLastColumn())).getDisplayValues()[0];
  const expected = ['作業日','倉庫番号','生産者','圃場','栽培方法','品種','サイズ','単位','数量','備考','登録ID'];
  expected.forEach((v, i) => {
    if (String(headers[i] || '').trim() !== v) {
      throw new Error('列見出しを確認してください。' + (i + 1) + '列目は「' + v + '」を想定しています。');
    }
  });
  return '設定確認完了。データシートを読み取れます。'function output_(obj, callback) {
  const json = JSON.stringify(obj);

  if (callback && /^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(callback)) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
};
}

function getSpreadsheet_() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID.indexOf('ここに') === 0) {
    throw new Error('Code.gs の SPREADSHEET_ID を設定してください。');
  }
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function output_(obj, callback) {
  const json = JSON.stringify(obj);

  if (callback && /^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(callback)) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function getRows_() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) throw new Error('「' + DATA_SHEET_NAME + '」シートがありません。');
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const values = sheet.getRange(2, 1, last - 1, 11).getValues();
  const cancelled = getCancelledIds_(ss);
  return values.map((r, i) => {
    const date = toDateKey_(r[0]);
    return {
      date,
      warehouse: clean_(r[1]),
      producer: clean_(r[2]),
      field: clean_(r[3]),
      cultivation: clean_(r[4]),
      variety: clean_(r[5]),
      size: clean_(r[6]),
      unit: clean_(r[7]),
      quantity: toNumber_(r[8]),
      note: clean_(r[9]),
      id: clean_(r[10]),
      rowNumber: i + 2
    };
  }).filter(x => x.date && (!EXCLUDE_CANCELLED || !x.id || !cancelled.has(x.id)));
}

function getCancelledIds_(ss) {
  const ids = new Set();
  if (!EXCLUDE_CANCELLED) return ids;
  const sh = ss.getSheetByName(CANCEL_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return ids;
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const idCol = headers.indexOf('登録ID');
  if (idCol < 0) return ids;
  sh.getRange(2, idCol + 1, sh.getLastRow() - 1, 1).getDisplayValues()
    .forEach(r => { if (r[0]) ids.add(String(r[0]).trim()); });
  return ids;
}

function getDates_() {
  const set = new Set(getRows_().map(r => r.date));
  return [...set].sort().reverse();
}

function makeReport_(date, mode) {
  const rows = getRows_().filter(r => r.date === date);
  if (!rows.length) return { date, mode, warehouses: [], groups: [], total: 0, count: 0 };

  const warehouseNames = [...new Set(rows.map(r => r.warehouse || '（未設定）'))].sort(natural_);
  const groups = new Map();

  rows.forEach(r => {
    const isTKF = normalizeProducer_(r.producer) === 'TKF';
    let keyParts, display;
    if (mode === 'producer') {
      keyParts = isTKF
        ? [r.producer,r.field,r.cultivation,r.variety,r.size,r.unit,r.note]
        : [r.producer,r.variety,r.size,r.unit,r.note];
      display = isTKF
        ? { producer:r.producer, field:r.field, cultivation:r.cultivation, variety:r.variety, size:r.size, unit:r.unit, note:r.note }
        : { producer:r.producer, variety:r.variety, size:r.size, unit:r.unit, note:r.note };
    } else {
      keyParts = isTKF
        ? [r.warehouse,r.producer,r.field,r.cultivation,r.variety,r.size,r.unit,r.note]
        : [r.warehouse,r.producer,r.variety,r.size,r.unit,r.note];
      display = isTKF
        ? { warehouse:r.warehouse, producer:r.producer, field:r.field, cultivation:r.cultivation, variety:r.variety, size:r.size, unit:r.unit, note:r.note }
        : { warehouse:r.warehouse, producer:r.producer, variety:r.variety, size:r.size, unit:r.unit, note:r.note };
    }

    const key = JSON.stringify(keyParts);
    if (!groups.has(key)) groups.set(key, { ...display, byWarehouse:{}, quantity:0 });
    const g = groups.get(key);
    const wh = r.warehouse || '（未設定）';
    g.byWarehouse[wh] = round_(Number(g.byWarehouse[wh] || 0) + r.quantity);
    g.quantity = round_(g.quantity + r.quantity);
  });

  const result = [...groups.values()];
  result.sort((a,b) => {
    const fields = mode === 'producer'
      ? ['producer','field','cultivation','variety','size','unit','note']
      : ['warehouse','producer','field','cultivation','variety','size','unit','note'];
    for (const f of fields) {
      const av = String(a[f] || ''), bv = String(b[f] || '');
      const c = natural_(av,bv);
      if (c) return c;
    }
    return 0;
  });

  const total = round_(rows.reduce((s,r)=>s+r.quantity,0));
  return {
    date, mode, warehouses: warehouseNames, groups: result,
    total, count: rows.length,
    producerTotal: mode === 'producer' ? total : undefined
  };
}

function normalizeProducer_(v) {
  return String(v || '').replace(/\s/g,'').replace(/[Ｔt]/g,'T').replace(/[Ｋk]/g,'K').replace(/[Ｆf]/g,'F').toUpperCase();
}
function clean_(v) { return v == null ? '' : String(v).trim(); }
function toNumber_(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  const n = Number(String(v || '').replace(/,/g,'').trim());
  return Number.isFinite(n) ? n : 0;
}
function round_(n) { return Math.round((n + Number.EPSILON) * 10000) / 10000; }
function toDateKey_(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const s = String(v || '').trim();
  const m = s.match(/^(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  if (m) return m[1] + '-' + ('0'+m[2]).slice(-2) + '-' + ('0'+m[3]).slice(-2);
  return '';
}
function natural_(a,b) {
  return String(a).localeCompare(String(b), 'ja', {numeric:true, sensitivity:'base'});
}
