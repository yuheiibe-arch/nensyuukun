/**
 * ============================================================================
 * 01_Config.gs : システム設定・シート初期構築・動的URL解決・共通書式モジュール
 * 対象システム : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則     : 1ファイル195行以内 / 全シート書き込み時は強制「左詰め」統一
 * ============================================================================
 */

const APP_CONST = {
  FALLBACK_SS_ID: '186Kgwu3mc7SCmiqX71mtW0tAMt1DawokzeRf-5gxbs8',
  BRAND_COLOR: '#DF0050',
  BRAND_SOFT: '#FCEDF2',
  HEADER_TEXT: '#6B0026',
  FONT_FAMILY: 'BIZ UDPGothic',
  SUPPORT_EMAIL: 'doctor-support@caps365.jp',
  SHEETS: {
    SETTINGS: '設定',
    EXEMPT: '除外アカウント',
    FY2026: '2026年度',
    FY2027: '2027年度',
    HISTORY: '契約履歴ログ',
    CALENDAR: '年度カレンダー設定',
    DOC_LOG: '帳票出力ログ',
    MAIL_TPL: 'メールテンプレート',
    MAIL_LOG: 'メール送信・返信管理'
  }
};

const YEAR_SHEET_HEADERS = [
  '医籍番号', 'jinjer番号', '医師名', 'フリガナ', '専門', '生年月日', '医師免許取得年', '入職日',
  '主務拠点', '管理医師', '祝日勤務', '年末年始勤務', '週労働時間', '勤務備考', '勤務備考（休憩あり）',
  '前年度基本時給', '人事評価', '定昇額', '評価昇給額', '基本時給', '診療報酬改定加算対象',
  '確定提示年収', '月給総額', '基本給（加算込）', 'うち内加算手当', '役職手当', '診療報酬改定手当',
  '確定理論年収', '平均時給', '年間総労働時間', '前年比（年収増減）',
  '計算シート作成日', '参照元タブ名', 'ステータス', '年収計算PDF', '最終更新日時'
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🌸 年収くん管理')
    .addItem('① 初期シート・設定・メール管理シートを整備する', 'setupInitialSheets')
    .addSeparator()
    .addItem('② 選択行の年収計算PDFを生成', 'exportSelectedRowPdfFromMenu')
    .addItem('③ 2026年度の年収計算PDFを一括出力', 'exportAll2026Pdfs')
    .addItem('④ 2027年度の年収計算PDFを一括出力', 'exportAll2027Pdfs')
    .addToUi();
}

function getHomeSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  return active ? active : SpreadsheetApp.openById(APP_CONST.FALLBACK_SS_ID);
}

function extractGoogleId(urlOrId) {
  if (!urlOrId) return '';
  const str = String(urlOrId).trim();
  const dMatch = str.match(/\/d\/([a-zA-Z0-9-_]+)/);
  if (dMatch) return dMatch[1];
  const fMatch = str.match(/\/folders\/([a-zA-Z0-9-_]+)/);
  if (fMatch) return fMatch[1];
  return str;
}

function getSystemConfig() {
  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(APP_CONST.SHEETS.SETTINGS);
  if (!sh || sh.getLastRow() < 2) {
    throw new Error('『設定』シートが未整備です。setupInitialSheetsを実行してください。');
  }
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  const cfg = {};
  rows.forEach(r => {
    const key = String(r[0] || '').trim();
    if (!key) return;
    const rawVal = String(r[2] || '').trim();
    cfg[key] = {
      sheetName: String(r[1] || '').trim(),
      value: rawVal,
      id: extractGoogleId(rawVal),
      note: String(r[3] || '').trim()
    };
  });
  return cfg;
}

function applyStandardLeftFormat(sh, rowCount, colCount) {
  const r = rowCount || Math.max(1, sh.getLastRow());
  const c = colCount || Math.max(1, sh.getLastColumn());
  sh.getRange(1, 1, r, c)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setFontFamily(APP_CONST.FONT_FAMILY);
}

function formatYearSheetStandard(sh) {
  const lastR = sh.getLastRow();
  const lastC = Math.max(YEAR_SHEET_HEADERS.length, sh.getLastColumn());
  if (lastR >= 2) {
    const dataRows = lastR - 1;
    sh.getRange(2, 16, dataRows, 5).setNumberFormat('#,##0');
    sh.getRange(2, 22, dataRows, 8).setNumberFormat('#,##0');
    sh.getRange(2, 30, dataRows, 1).setNumberFormat('#,##0.#');
  }
  applyStandardLeftFormat(sh, lastR, lastC);
}

function setupInitialSheets() {
  const ss = getHomeSpreadsheet();
  const setSh = getOrCreateSheet_(ss, APP_CONST.SHEETS.SETTINGS);
  const defaultSettings = [
    ['対象年度', '-', '2027', '現在メインで計算・編集する対象年度'],
    ['医師マスタ', '医師マスタ', 'https://docs.google.com/spreadsheets/d/1-Ss0Zo1TZkl01d208_zVpG9DSLWOwLh7DntsvvK81Fc/edit#gid=0', '医籍登録番号からの氏名・メールアドレス照会元'],
    ['医師情報_常勤', '常勤2026年度', 'https://docs.google.com/spreadsheets/d/1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA/edit#gid=629226948', '通常・期中変更時の最優先ソース'],
    ['移行シート', '-', 'https://docs.google.com/spreadsheets/d/13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k/edit#gid=505786170', '次年度更新ハブ（常勤はステータス「確定」のみ対象）'],
    ['医師情報_新規', '常勤・定期非常勤2027年度（新規）', 'https://docs.google.com/spreadsheets/d/1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA/edit#gid=540982635', '新規入職予定者の取り込み元'],
    ['医師情報_非常勤', '定期非常勤2026年度', 'https://docs.google.com/spreadsheets/d/1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA/edit#gid=735145190', '定期非常勤・常勤転換比較'],
    ['卒後年収設定', '卒後年収', 'https://docs.google.com/spreadsheets/d/1YpQ2cbK-oz2XQ3u34sNL8haJ6IMyq7lpWcdJondO0LY/edit#gid=1954206256', '初年度基本時給テーブル'],
    ['時給・拠点マスタ', '拠点名', 'https://docs.google.com/spreadsheets/d/14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs/edit#gid=80595023', '拠点正規化・表記揺れ・非常勤時給マスタ'],
    ['非常勤時給表', '-', 'https://docs.google.com/spreadsheets/d/1eqejNaKWSuHVnRwxaGT-RHgOnlsHkcXYQ5J32B8T_XM/edit', '定期非常勤の年度・期別時給表（特別時給旧年度参照兼用）'],
    ['帳票出力フォルダ', '年収計算', 'https://drive.google.com/drive/folders/1FeM-jMuBTAWx7OTeTEtbkIP4RsuUUQJV', '配下の「年収計算 > YYYY年度」へPDFを上書き保存'],
    ['URL_CAPSメール送信API', '-', '', '任意：caps365メール中継WebアプリURL（空欄時はGmailエイリアス直送信）'],
    ['ファビコンURL', '-', 'https://cdn.jsdelivr.net/gh/twitter/twemoji@14.0.2/assets/72x72/1f338.png', 'ブラウザタブのアイコン']
  ];

  if (setSh.getLastRow() <= 1) {
    const setAll = [['項目名（変更不可）', '対象シート名', 'URL・設定値', '用途・メモ'], ...defaultSettings];
    setSh.getRange(1, 1, setAll.length, 4).setValues(setAll);
    setSh.setColumnWidths(1, 1, 185);
    setSh.setColumnWidths(2, 1, 220);
    setSh.setColumnWidths(3, 1, 380);
    setSh.setColumnWidths(4, 1, 320);
  }
  styleHeaderRow_(setSh, 4);
  applyStandardLeftFormat(setSh);

  if (typeof ensureExemptAccountsSheet_ === 'function') ensureExemptAccountsSheet_(ss);
  if (typeof ensureMailTemplatesSheet_ === 'function') ensureMailTemplatesSheet_(ss);
  if (typeof ensureMailLogSheet_ === 'function') ensureMailLogSheet_(ss);

  [APP_CONST.SHEETS.FY2026, APP_CONST.SHEETS.FY2027].forEach(name => {
    const sh = getOrCreateSheet_(ss, name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, YEAR_SHEET_HEADERS.length).setValues([YEAR_SHEET_HEADERS]);
      sh.setFrozenColumns(3);
    }
    styleHeaderRow_(sh, YEAR_SHEET_HEADERS.length);
    formatYearSheetStandard(sh);
  });

  initSubSheet_(ss, APP_CONST.SHEETS.HISTORY, [
    '履歴ID', '対象年度', '医籍番号', '医師名', '版数', '有効フラグ', '変更理由',
    '適用開始日', '適用終了日', '基本時給', '週労働時間', '確定提示年収', '月給総額',
    '平均時給', '入力JSONスナップショット', '計算結果JSONスナップショット', '登録者', '登録日時'
  ]);
  initSubSheet_(ss, APP_CONST.SHEETS.DOC_LOG, [
    '出力ID', '対象年度', '医籍番号', '医師名', '帳票種別', 'ファイル名', '保存モード', 'ファイルURL', '出力者', '出力日時'
  ]);
  initSubSheet_(ss, APP_CONST.SHEETS.CALENDAR, ['年度', 'パラメータキー', '設定値', '備考']);
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function initSubSheet_(ss, name, headers) {
  const sh = getOrCreateSheet_(ss, name);
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeaderRow_(sh, headers.length);
  applyStandardLeftFormat(sh);
}

function styleHeaderRow_(sh, colCount) {
  sh.getRange(1, 1, 1, colCount)
    .setBackground(APP_CONST.BRAND_SOFT).setFontColor(APP_CONST.HEADER_TEXT)
    .setFontWeight('bold').setFontFamily(APP_CONST.FONT_FAMILY)
    .setHorizontalAlignment('left').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#E4E4E5', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(1, 34);
  sh.setFrozenRows(1);
}