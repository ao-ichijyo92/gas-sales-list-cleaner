/**
 * 営業リスト クレンジングツール（Google Apps Script版）
 *
 * 使い方: スプレッドシートの「拡張機能 > Apps Script」にこのコードを貼り付けて保存 →
 *         スプレッドシートを再読み込みすると、上部に「【自社ツール】リスト整備」メニューが出ます。
 * 対象シートの1行目に「会社名」「住所」「電話番号」の見出しが必要です。
 * ※ 元のシートは変更せず、新しいシートに結果を出力します。
 */

var MENU_NAME = '【自社ツール】リスト整備';
var REQUIRED = ['会社名', '住所', '電話番号'];
var HEADER_COLOR = '#1f4e78';
var OUTPUT_PREFIX = '整形済みリスト_';
var SAMPLE_SHEET = 'サンプルデータ_元';

var PREFECTURES = [
  '北海道', '青森県', '岩手県', '宮城県', '秋田県', '山形県', '福島県', '茨城県', '栃木県', '群馬県',
  '埼玉県', '千葉県', '東京都', '神奈川県', '新潟県', '富山県', '石川県', '福井県', '山梨県', '長野県',
  '岐阜県', '静岡県', '愛知県', '三重県', '滋賀県', '京都府', '大阪府', '兵庫県', '奈良県', '和歌山県',
  '鳥取県', '島根県', '岡山県', '広島県', '山口県', '徳島県', '香川県', '愛媛県', '高知県', '福岡県',
  '佐賀県', '長崎県', '熊本県', '大分県', '宮崎県', '鹿児島県', '沖縄県'
];
var CORP_MAP = { '株': '株式会社', '有': '有限会社', '合': '合同会社', '名': '合名会社', '資': '合資会社' };
var CORP_NAMES = ['株式会社', '有限会社', '合同会社', '合名会社', '合資会社'];
var DASH_CLASS = '[ー―‐‑‒–—−－ｰ]'; // ハイフン・長音・ダッシュ類

var SAMPLE_ROWS = [
  ['(株)山田商事', '東京都千代田区丸の内1-1-1', '03-1234-5678'],
  ['㈱佐藤工業', '大阪府大阪市北区梅田２－４－９', '０６－１２３４－５６７８'],
  ['鈴木製作所(株)', '愛知県名古屋市中区栄３丁目１５−３３', '052-123-4567'],
  ['株式会社田中電機', '北海道札幌市中央区北1条西2丁目', '011-234-5678'],
  ['(有)高橋商店', '福岡県福岡市博多区博多駅前2-1-1', '092-345-6789'],
  ['㈲伊藤フーズ', '神奈川県横浜市西区みなとみらい2-2-1', '045-123-4567'],
  ['渡辺建設株式会社', '埼玉県さいたま市大宮区桜木町1-7-5', '048-123-4567'],
  ['(合)中村企画', '京都府京都市下京区烏丸通七条下ル', '075-123-4567'],
  ['ＡＢＣ(株)', '兵庫県神戸市中央区加納町６丁目５－１', '０７８－１２３－４５６７'],
  ['㈱小林ロジスティクス', '千葉県千葉市美浜区中瀬2-6', '090-1234-5678'],
  ['(株)山田商事', '東京都千代田区丸の内１－１－１', '0312345678'],
  ['株式会社 佐藤工業', '大阪府大阪市北区梅田2-4-9', '06(1234)5678'],
  ['鈴木製作所株式会社', '愛知県名古屋市中区栄３丁目１５−３３', '052-123-4567'],
  ['株式会社加藤システムズ', '静岡県静岡市葵区追手町9-6', '054-221-3456'],
  ['(株)吉田ソフト', '広島県広島市中区基町10-52', '082-228-2111'],
  ['㈱山本運輸', '宮城県仙台市青葉区本町3-8-1', '022-211-1111'],
  ['（株）松本メディカル', '', '03-9999-0000'],
  ['(株)井上デザイン', '東京都渋谷区神宮前1-2-3', ''],
  ['', '東京都港区芝公園4-2-8', '03-3433-5111'],
  ['木村ファーム(有)', '長野県松本市丸の内3-7', '0263-32-1111'],
  ['(株)林商会', '岡山県岡山市北区内山下2-4-6', '086-224-1234'],
  ['㈱清水テック', '新潟県新潟市中央区新光町4-1', '025-285-1111'],
  ['(株)山口物産', '山口県山口市滝町1-1', '083-922-3456'],
  ['(株)森エンジニアリング', '熊本県熊本市中央区水前寺6-18-1', '096-383-1111'],
  ['㈱池田工務店', '鹿児島県鹿児島市山下町14-50', '099-224-1111'],
  ['(株)橋本ホールディングス', '渋谷区道玄坂1-2-3', '03-1111-2222'],
  ['ＡＢＣ株式会社', '兵庫県神戸市中央区加納町6-5-1', '078-123-4567'],
  ['(株)阿部商事', '沖縄県那覇市泉崎1-2-2', '０９８－８６６'],
  ['株式会社　石川鉄工', '石川県金沢市広坂1-1-1', '076-261-1111'],
  ['(株)山田商事', '東京都千代田区丸の内1-1-1', '03-1234-5678']
];

// ============================================================
// メニュー
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(MENU_NAME)
    .addItem('① クレンジング実行（別シートに出力）', 'runCleansing')
    .addItem('② サンプルデータ生成（テスト用）', 'generateSampleData')
    .addToUi();
}

// ============================================================
// ② サンプルデータ生成
// ============================================================
function generateSampleData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SAMPLE_SHEET);
  if (sheet) {
    var ui = SpreadsheetApp.getUi();
    var ans = ui.alert('確認', '「' + SAMPLE_SHEET + '」シートは既にあります。内容を作り直しますか？', ui.ButtonSet.YES_NO);
    if (ans !== ui.Button.YES) return;
    sheet.clear();
  } else {
    sheet = ss.insertSheet(SAMPLE_SHEET);
  }
  var data = [['会社名', '住所', '電話番号']].concat(SAMPLE_ROWS);
  sheet.getRange(1, 1, data.length, 3).setNumberFormat('@'); // 先頭の0が消えないよう文字列に固定
  sheet.getRange(1, 1, data.length, 3).setValues(data);
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#eeeeee');
  sheet.autoResizeColumns(1, 3);
  ss.setActiveSheet(sheet);
  ss.toast('サンプル30件を作成しました。メニューの「① クレンジング実行」を押してください。', 'サンプルデータ', 8);
}

// ============================================================
// ① クレンジング実行
// ============================================================
function runCleansing() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var src = ss.getActiveSheet();
  var values = src.getDataRange().getValues();

  if (values.length < 2) {
    ui.alert('データがありません', '「' + src.getName() + '」シートに、見出し行（1行目）とデータがあるか確認してください。', ui.ButtonSet.OK);
    return;
  }
  var header = values[0].map(function (h) { return String(h).trim(); });
  var idx = {};
  var missing = [];
  REQUIRED.forEach(function (name) {
    idx[name] = header.indexOf(name);
    if (idx[name] < 0) missing.push(name);
  });
  if (missing.length) {
    ui.alert('見出しが見つかりません',
      '1行目に次の見出しが必要です: ' + missing.join('、') + '\n（現在の見出し: ' + header.join('、') + '）',
      ui.ButtonSet.OK);
    return;
  }

  ss.toast('クレンジング中…', '処理中', 5);
  var result = cleanse_(values.slice(1), idx);

  // 出力シート作成（元シートは変更しない）
  var tz = ss.getSpreadsheetTimeZone();
  var name = OUTPUT_PREFIX + Utilities.formatDate(new Date(), tz, 'yyyyMMdd_HHmm');
  if (ss.getSheetByName(name)) name = name + Utilities.formatDate(new Date(), tz, 'ss');
  var out = ss.insertSheet(name);
  writeOutput_(out, result.rows);

  ss.setActiveSheet(out);
  var s = result.summary;
  var msg = '元データ件数: ' + s.total + '件\n'
    + '会社名なしで除外: ' + s.noName + '件\n'
    + '重複削除数: ' + s.dup + '件\n'
    + '有効リスト件数: ' + s.valid + '件\n'
    + '要確認（備考あり）: ' + s.flagged + '件\n\n'
    + '出力シート: ' + name;
  if (result.logs.length) {
    msg += '\n\n【削除の内訳】（元シートの行番号）\n' + result.logs.slice(0, 10).join('\n')
      + (result.logs.length > 10 ? '\n…ほか' + (result.logs.length - 10) + '件' : '');
  }
  ss.toast('元' + s.total + '件 → 重複削除 ' + s.dup + '件 → 有効 ' + s.valid + '件', 'クレンジング完了', 10);
  ui.alert('クレンジング完了', msg, ui.ButtonSet.OK);
}

/** 本処理。rows: データ行の2次元配列。 */
function cleanse_(rows, idx) {
  var logs = [];
  var seen = {};
  var out = [];
  var total = 0, noName = 0, dup = 0;

  rows.forEach(function (r, i) {
    var sheetRow = i + 2; // 元シート上の行番号（見出しが1行目）
    var rawName = r[idx['会社名']], rawAddr = r[idx['住所']], rawTel = r[idx['電話番号']];
    if (isBlank_(rawName) && isBlank_(rawAddr) && isBlank_(rawTel)) return; // 完全な空行は無視
    total++;

    var company = normalizeCompany_(rawName);
    if (!company) {
      noName++;
      logs.push('行' + sheetRow + ': 会社名が空のため除外');
      return;
    }
    var addr = normalizeAddress_(rawAddr);
    var tel = normalizePhone_(rawTel);

    var key = dedupeKey_(company, addr.text);
    if (seen.hasOwnProperty(key)) {
      dup++;
      logs.push('行' + sheetRow + ': ' + company + ' を削除（行' + seen[key] + 'と重複）');
      return;
    }
    seen[key] = sheetRow;

    var notes = [tel.note, addr.note].filter(function (n) { return n; }).join('、');
    out.push([out.length + 1, company, addr.pref, addr.text, tel.text, notes]);
  });

  var flagged = out.filter(function (o) { return o[5] !== ''; }).length;
  return {
    rows: out,
    logs: logs,
    summary: { total: total, noName: noName, dup: dup, valid: out.length, flagged: flagged }
  };
}

// ============================================================
// 正規化ロジック
// ============================================================
function isBlank_(v) {
  return v === null || v === undefined || String(v).trim() === '';
}

/** 全角英数・記号・スペースを半角へ（㈱ → (株) もここで展開される） */
function nfkc_(v) {
  if (isBlank_(v)) return '';
  return String(v).normalize('NFKC').trim();
}

/** 法人格を「株式会社」等に統一。前株・後株は元の位置を維持。 */
function normalizeCompany_(v) {
  var s = nfkc_(v);
  s = s.replace(/\((株|有|合|名|資)\)/g, function (m, k) { return CORP_MAP[k]; });
  s = s.replace(new RegExp('\\s*(' + CORP_NAMES.join('|') + ')\\s*', 'g'), '$1'); // 法人格まわりの空白除去
  return s.replace(/\s+/g, ' ').trim();
}

/** @return {{text:string, note:string}} */
function normalizePhone_(v) {
  // シートが数値に変換して先頭の0が消えている場合の救済（例: 312345678 → 0312345678）
  var raw = v;
  if (typeof v === 'number') {
    raw = String(v);
    if (/^[1-9]\d{8,9}$/.test(raw)) raw = '0' + raw;
  }
  var s = nfkc_(raw);
  if (!s) return { text: '', note: '電話番号欠損' };
  s = s.replace(new RegExp(DASH_CLASS, 'g'), '-');
  s = s.replace(/[()\s.]/g, '-').replace(/-+/g, '-').replace(/^-+|-+$/g, '');
  var digits = s.replace(/\D/g, '');
  if (digits.charAt(0) !== '0' || (digits.length !== 10 && digits.length !== 11)) {
    return { text: s, note: '電話番号要確認' };
  }
  // 既に正しい区切りがあれば尊重（市外局番が4桁の地域など）
  if (/^0\d{1,3}-\d{1,4}-\d{4}$/.test(s)) return { text: s, note: '' };
  var t;
  if (digits.length === 11) {
    t = digits.slice(0, 3) + '-' + digits.slice(3, 7) + '-' + digits.slice(7);
  } else if (digits.indexOf('0120') === 0) {
    t = digits.slice(0, 4) + '-' + digits.slice(4, 7) + '-' + digits.slice(7);
  } else if (digits.slice(0, 2) === '03' || digits.slice(0, 2) === '06') {
    t = digits.slice(0, 2) + '-' + digits.slice(2, 6) + '-' + digits.slice(6);
  } else {
    t = digits.slice(0, 3) + '-' + digits.slice(3, 6) + '-' + digits.slice(6);
  }
  return { text: t, note: '' };
}

/** @return {{text:string, pref:string, note:string}} */
function normalizeAddress_(v) {
  var s = nfkc_(v);
  if (!s) return { text: '', pref: '', note: '住所欠損' };
  s = s.replace(new RegExp('(\\d)' + DASH_CLASS + '(?=\\d)', 'g'), '$1-');
  s = s.replace(/\s+/g, '');
  var pref = '';
  for (var i = 0; i < PREFECTURES.length; i++) {
    if (s.indexOf(PREFECTURES[i]) === 0) { pref = PREFECTURES[i]; break; }
  }
  if (!pref) { // 先頭にない場合（郵便番号付きなど）
    for (var j = 0; j < PREFECTURES.length; j++) {
      if (s.indexOf(PREFECTURES[j]) >= 0) { pref = PREFECTURES[j]; break; }
    }
  }
  return { text: s, pref: pref, note: pref ? '' : '都道府県不明' };
}

/** 重複判定キー: 法人格の位置（前株/後株）・空白・大小文字・丁目表記の違いを無視 */
function dedupeKey_(company, address) {
  var n = company.replace(new RegExp(CORP_NAMES.join('|'), 'g'), '').replace(/\s+/g, '').toLowerCase();
  var a = address.replace(/\s+/g, '').toLowerCase();
  a = a.replace(/(丁目|番地|番)(?=\d)/g, '-'); // 6丁目5番1号 → 6-5-1 のように揃える
  a = a.replace(/(丁目|番地|番|号)$/, '');
  return n + '|' + a;
}

// ============================================================
// 出力シートの整形
// ============================================================
function writeOutput_(sheet, rows) {
  var headers = ['No', '会社名', '都道府県', '住所', '電話番号', '備考'];
  var nCols = headers.length;
  sheet.getRange(1, 1, 1, nCols).setValues([headers]);

  if (rows.length) {
    sheet.getRange(2, 5, rows.length, 1).setNumberFormat('@'); // 電話番号は文字列（先頭の0を保持）
    sheet.getRange(2, 1, rows.length, nCols).setValues(rows);
  }
  var lastRow = rows.length + 1;

  sheet.getRange(1, 1, 1, nCols)
    .setBackground(HEADER_COLOR).setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.getRange(1, 1, lastRow, nCols).setBorder(true, true, true, true, true, true, '#bfbfbf', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, lastRow, nCols).createFilter(); // フィルタ設定

  sheet.autoResizeColumns(1, nCols);
  for (var c = 1; c <= nCols; c++) { // 自動調整後に少し余白を足す
    sheet.setColumnWidth(c, Math.min(sheet.getColumnWidth(c) + 20, 480));
  }
}
