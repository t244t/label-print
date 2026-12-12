/**
 * ラベルシール作成アプリ  バックエンド（GAS）
 * スプレッドシートの「拡張機能 → Apps Script」に貼り付けて使う（コンテナバインド）。
 * 初回は関数「setup」を一度実行すると、必要なシートと見本データが作られる。
 */
const SPREADSHEET_ID = ''; // コンテナバインドなら空のまま

const SHEETS = {
  item:     { name: '商品',     head: ['名称', 'バーコード', '税抜価格', '産地', '内容量', 'プラマーク', 'メッセージ', '生産者', '税率'] },
  producer: { name: '生産者',   head: ['生産者名', '住所', '表示名', '電話'] },
  origin:   { name: '産地',     head: ['産地名'] },
  setting:  { name: '設定',     head: ['項目', '値'] },
  log:      { name: '印刷履歴', head: ['日時', '名称', 'バーコード', '税抜価格', '税込価格', '産地', '内容量', '出荷日', '生産者', '枚数'] },
};

function ss_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(key) {
  const def = SHEETS[key];
  const ss = ss_();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(key) {
  const sh = sheet_(key);
  const values = sh.getDataRange().getDisplayValues();
  const head = values.shift();
  return values
    .filter(r => r.some(v => v !== ''))
    .map(r => {
      const o = {};
      head.forEach((h, i) => (o[h] = r[i]));
      return o;
    });
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  let res;
  try {
    if (p.action === 'master') {
      res = { ok: true, data: master_() };
    } else if (p.action === 'log') {
      res = { ok: true, data: log_(JSON.parse(p.data || '{}')) };
    } else {
      res = { ok: true, data: 'label app' };
    }
  } catch (err) {
    res = { ok: false, error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function master_() {
  const settings = {};
  rows_('setting').forEach(r => (settings[r['項目']] = r['値']));
  return {
    items: rows_('item'),
    producers: rows_('producer'),
    origins: rows_('origin').map(r => r['産地名']),
    settings: settings,
    today: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'),
  };
}

function log_(d) {
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  sheet_('log').appendRow([now, d.name, "'" + (d.barcode || ''), d.price, d.priceTax, d.origin, d.amount, d.date, d.producer, d.copies]);
  return now;
}

/** 初回に一度だけ実行：シートと見本データを作る */
function setup() {
  Object.keys(SHEETS).forEach(k => sheet_(k));

  const item = sheet_('item');
  if (item.getLastRow() < 2) {
    item.getRange('B:B').setNumberFormat('@'); // バーコードの先頭0が消えないように文字列扱い
    item.appendRow(['伊都国即売会01', '27907659', 10, '福岡県産', '', 'あり', 'お買上げありがとう御座います。', '伊都国即売会', '']);
  }
  const pr = sheet_('producer');
  if (pr.getLastRow() < 2) {
    pr.appendRow(['伊都国即売会', '福岡県糸島市高祖747-1', '伊都国即売会', '092-323-8700']);
  }
  const og = sheet_('origin');
  if (og.getLastRow() < 2) {
    [['福岡県産'], ['糸島市産'], ['佐賀県産'], ['国産']].forEach(r => og.appendRow(r));
  }
  const st = sheet_('setting');
  if (st.getLastRow() < 2) {
    [
      ['税率', '8'],
      ['メッセージ', 'お買上げありがとう御座います。'],
      ['列数', '3'],
      ['行数', '5'],
      ['ラベル幅mm', '60'],
      ['ラベル高さmm', '55'],
      ['上余白mm', '11'],
      ['左余白mm', '15'],
      ['横間隔mm', '0'],
      ['縦間隔mm', '0'],
      ['価格埋込バーコード', 'あり'],
    ].forEach(r => st.appendRow(r));
  }
}
