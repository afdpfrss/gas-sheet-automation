/**
 * 売上集計の自動化(Google Apps Script・スプレッドシートに紐づくスクリプト)
 *
 * メニュー「売上集計」から:
 *   1. サンプルデータを作る(架空)   … 「売上データ」シートに架空の明細を作る
 *   2. 集計してPDFを保存             … 担当者別・商品別に集計し、表とグラフを作り、PDF をドライブに保存
 *   3. 毎月1日に自動実行を設定 / 解除 … 時間主導のトリガー(毎月1日 7時台)
 *
 * メールは送らない。ファイルの共有設定は変えない(作成者だけが見られる「制限付き」のまま)。
 * サンプルデータはすべて架空のものです。
 */

const CONFIG = {
  DATA_SHEET: '売上データ',
  LOG_SHEET: '実行ログ',
  REPORT_PREFIX: '集計_',
  FOLDER_NAME: '売上集計レポート',
  HEADERS: ['日付', '担当者', '商品', '数量', '単価', '金額'],
  SAMPLE_ROWS: 5000,
  SAMPLE_MONTH: '2026-11',
  STAFF: ['青木', '石田', '上野', '江口', '大川', '加藤'],
  PRODUCTS: [
    ['コピー用紙 A4', 480],
    ['ボールペン 10本', 650],
    ['クリアファイル 50枚', 900],
    ['トナー(黒)', 7800],
    ['ファイルボックス', 1200],
    ['付箋セット', 380],
  ],
};

/** スプレッドシートを開いたときに独自メニューを足す */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('売上集計')
    .addItem('サンプルデータを作る(架空)', 'createSampleData')
    .addItem('集計してPDFを保存', 'runMonthlyReport')
    .addSeparator()
    .addItem('毎月1日に自動実行を設定', 'setupMonthlyTrigger')
    .addItem('自動実行を解除', 'removeMonthlyTrigger')
    .addToUi();
}

/** 決まった種から作る疑似乱数(何度作っても同じデータになる) */
function makeRandom_(seed) {
  let s = seed >>> 0;
  return function () {
    s = (Math.imul(s, 1664525) + 1013904223) >>> 0;
    return s / 4294967296;
  };
}

/** 架空の明細(2次元配列)を作る。GAS の外(テスト)からも呼べる純粋な関数 */
function buildSampleRows_(rows, month, seed) {
  const rnd = makeRandom_(seed || 12);
  const [y, m] = month.split('-').map(Number);
  const days = new Date(y, m, 0).getDate();
  const out = [];
  for (let i = 0; i < rows; i++) {
    const day = 1 + Math.floor(rnd() * days);
    const staff = CONFIG.STAFF[Math.floor(rnd() * CONFIG.STAFF.length)];
    const [product, price] = CONFIG.PRODUCTS[Math.floor(rnd() * CONFIG.PRODUCTS.length)];
    const qty = 1 + Math.floor(rnd() * 3); // 1〜3 個(1件あたりの金額を現実的な範囲に)
    out.push([new Date(y, m - 1, day), staff, product, qty, price, qty * price]);
  }
  out.sort((a, b) => a[0] - b[0]);
  return out;
}

function createSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.DATA_SHEET) || ss.insertSheet(CONFIG.DATA_SHEET, 0);
  sh.clear();
  const rows = buildSampleRows_(CONFIG.SAMPLE_ROWS, CONFIG.SAMPLE_MONTH, 12);
  sh.getRange(1, 1, 1, CONFIG.HEADERS.length).setValues([CONFIG.HEADERS])
    .setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
  sh.getRange(2, 1, rows.length, CONFIG.HEADERS.length).setValues(rows);
  sh.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy/mm/dd');
  sh.getRange(2, 4, rows.length, 3).setNumberFormat('#,##0');
  sh.setFrozenRows(1);
  [100, 70, 170, 60, 70, 100].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  // 新しいスプレッドシートにある空の既定のシートは消す
  ['Sheet1', 'シート1'].forEach((n) => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  ss.toast(rows.length + ' 行の架空データを作りました', '売上集計', 5);
}

/**
 * 明細を担当者別・商品別に集計する(純粋な関数。テストあり)。
 * 戻り値: { month, staff[], products[], matrix[担当者][商品], staffTotals[], productTotals[], total, rows, skipped }
 */
function aggregate_(values, month) {
  const staffSet = new Map();
  const productSet = new Map();
  const cell = new Map();
  let rows = 0;
  let skipped = 0;
  for (const r of values) {
    const d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    const amount = Number(r[5]);
    if (isNaN(d) || !r[1] || !r[2] || !isFinite(amount)) { skipped++; continue; }
    const ym = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
    if (month && ym !== month) continue;
    rows++;
    staffSet.set(r[1], (staffSet.get(r[1]) || 0) + amount);
    productSet.set(r[2], (productSet.get(r[2]) || 0) + amount);
    const k = r[1] + '\u0000' + r[2];
    cell.set(k, (cell.get(k) || 0) + amount);
  }
  const staff = [...staffSet.keys()].sort((a, b) => staffSet.get(b) - staffSet.get(a));
  const products = [...productSet.keys()].sort((a, b) => productSet.get(b) - productSet.get(a));
  const matrix = staff.map((s) => products.map((p) => cell.get(s + '\u0000' + p) || 0));
  const staffTotals = staff.map((s) => staffSet.get(s));
  const productTotals = products.map((p) => productSet.get(p));
  const total = staffTotals.reduce((a, b) => a + b, 0);
  return { month, staff, products, matrix, staffTotals, productTotals, total, rows, skipped };
}

/** 明細のうち、いちばん新しい月(yyyy-mm)を返す */
function latestMonth_(values) {
  let max = null;
  for (const r of values) {
    const d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    if (!isNaN(d) && (!max || d > max)) max = d;
  }
  return max && max.getFullYear() + '-' + String(max.getMonth() + 1).padStart(2, '0');
}

/** 集計 → 集計シート(表・グラフ)→ PDF をドライブに保存 → 実行ログ */
function runMonthlyReport() {
  const started = Date.now();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = ss.getSheetByName(CONFIG.DATA_SHEET);
  if (!data || data.getLastRow() < 2) throw new Error('「' + CONFIG.DATA_SHEET + '」シートに明細がありません。先にサンプルデータを作ってください。');
  const values = data.getRange(2, 1, data.getLastRow() - 1, CONFIG.HEADERS.length).getValues();
  const month = latestMonth_(values);
  const agg = aggregate_(values, month);

  const sheet = writeReportSheet_(ss, agg);
  SpreadsheetApp.flush();
  const file = savePdf_(ss, sheet, '売上集計_' + month + '.pdf');

  const seconds = (Date.now() - started) / 1000;
  writeLog_(ss, values.length, agg, seconds, file);
  ss.toast(month + ' を集計し、PDF を「' + CONFIG.FOLDER_NAME + '」に保存しました(' + seconds.toFixed(1) + ' 秒)', '売上集計', 8);
  return { rows: values.length, seconds, file: file.getName() };
}

function writeReportSheet_(ss, agg) {
  const name = CONFIG.REPORT_PREFIX + agg.month;
  let sh = ss.getSheetByName(name);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(name);

  sh.getRange('A1').setValue(agg.month + ' 売上集計(担当者別 × 商品別)').setFontSize(14).setFontWeight('bold');
  sh.getRange('A2').setValue('明細 ' + agg.rows.toLocaleString() + ' 件 / 合計 ' + agg.total.toLocaleString() + ' 円' +
    (agg.skipped ? ' / 読み飛ばし ' + agg.skipped + ' 件' : ''));

  // 担当者 × 商品のクロス集計(行: 担当者、列: 商品、右端と下端に合計)
  const header = ['担当者'].concat(agg.products, ['合計']);
  const body = agg.staff.map((s, i) => [s].concat(agg.matrix[i], [agg.staffTotals[i]]));
  const foot = ['合計'].concat(agg.productTotals, [agg.total]);
  const table = [header].concat(body, [foot]);
  const top = 4;
  const rng = sh.getRange(top, 1, table.length, header.length);
  rng.setValues(table).setBorder(true, true, true, true, true, true, '#999999', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(top, 1, 1, header.length).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff').setWrap(true);
  sh.getRange(top + table.length - 1, 1, 1, header.length).setFontWeight('bold').setBackground('#deeaf6');
  sh.getRange(top + 1, header.length, body.length, 1).setFontWeight('bold').setBackground('#deeaf6');
  sh.getRange(top + 1, 2, table.length - 1, header.length - 1).setNumberFormat('#,##0');
  sh.setColumnWidth(1, 80);
  sh.setColumnWidths(2, header.length - 1, 105);

  // グラフ用の小さな表(担当者別・商品別の合計)。列は隠し、PDF には出さない(グラフは隠した列も読む)
  const side = header.length + 2;
  const staffRows = [['担当者', '売上']].concat(agg.staff.map((s, i) => [s, agg.staffTotals[i]]));
  const prodRows = [['商品', '売上']].concat(agg.products.map((p, i) => [p, agg.productTotals[i]]));
  sh.getRange(top, side, staffRows.length, 2).setValues(staffRows);
  sh.getRange(top + staffRows.length + 1, side, prodRows.length, 2).setValues(prodRows);
  sh.getRange(top, side, staffRows.length + prodRows.length + 1, 2).setFontColor('#888888');
  sh.getRange(top, side + 1, staffRows.length + prodRows.length + 1, 1).setNumberFormat('#,##0');
  sh.hideColumns(side, 2);

  const chartTop = top + table.length + 2;
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(sh.getRange(top, side, staffRows.length, 2)).setNumHeaders(1)
    .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
    .setPosition(chartTop, 1, 0, 0)
    .setOption('title', '担当者別の売上(円)').setOption('legend', { position: 'none' })
    .setOption('vAxis', { format: '#,##0', minValue: 0 })
    .setOption('width', 460).setOption('height', 300).build());
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.PIE)
    .addRange(sh.getRange(top + staffRows.length + 1, side, prodRows.length, 2)).setNumHeaders(1)
    .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
    .setPosition(chartTop, 6, 0, 0)
    .setOption('title', '商品別の構成比').setOption('pieHole', 0.4)
    .setOption('width', 460).setOption('height', 300).build());
  return sh;
}

/** 決まったフォルダ(なければ作る)。共有設定は変えない */
function getFolder_() {
  const it = DriveApp.getRootFolder().getFoldersByName(CONFIG.FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder(CONFIG.FOLDER_NAME);
}

/** シート1枚を A4 横・幅に合わせて PDF にし、フォルダに保存(同じ名前の古い PDF はゴミ箱へ) */
function savePdf_(ss, sheet, fileName) {
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf' +
    '&gid=' + sheet.getSheetId() + '&size=A4&portrait=false&fitw=true&gridlines=false' +
    '&printtitle=false&sheetnames=false&pagenumbers=false&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5';
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('PDF の書き出しに失敗しました(HTTP ' + res.getResponseCode() + ')');
  const folder = getFolder_();
  const old = folder.getFilesByName(fileName);
  while (old.hasNext()) old.next().setTrashed(true);
  return folder.createFile(res.getBlob().setName(fileName));
}

function writeLog_(ss, rowCount, agg, seconds, file) {
  const sh = ss.getSheetByName(CONFIG.LOG_SHEET) || ss.insertSheet(CONFIG.LOG_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['実行日時', '明細の行数', '対象月', '合計(円)', '実行時間(秒)', 'PDF']);
    sh.getRange(1, 1, 1, 6).setFontWeight('bold');
  }
  sh.appendRow([new Date(), rowCount, agg.month, agg.total, Math.round(seconds * 10) / 10, CONFIG.FOLDER_NAME + '/' + file.getName()]);
}

/** 時間主導のトリガー: 毎月1日の 7時台に runMonthlyReport を実行する(重複して作らない) */
function setupMonthlyTrigger() {
  removeMonthlyTrigger(true);
  ScriptApp.newTrigger('runMonthlyReport').timeBased().onMonthDay(1).atHour(7).create();
  SpreadsheetApp.getActiveSpreadsheet().toast('毎月1日 7時台に自動で集計します', '売上集計', 5);
}

function removeMonthlyTrigger(quiet) {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'runMonthlyReport')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  if (quiet !== true) SpreadsheetApp.getActiveSpreadsheet().toast('自動実行を解除しました', '売上集計', 5);
}
