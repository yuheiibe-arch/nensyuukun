/**
 * ============================================================================
 * 06_WebAppRouter.gs : Webアプリ配信（ファビコン対応）・権限連動データ配信
 * 対象システム       : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則           : 1ファイル160行以内 / 未解除時は既存常勤・評価データを一切返さない
 * ============================================================================
 */

function doGet(e) {
  const out = HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('年収くん')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');

  const favUrl = (typeof resolveAppFaviconUrl === 'function') ? resolveAppFaviconUrl() : '';
  if (favUrl) {
    try { out.setFaviconUrl(favUrl); } catch (err) {}
  }
  return out;
}

function include(filename) {
  let content = HtmlService.createHtmlOutputFromFile(filename).getContent().trim();
  if (filename.indexOf('js_') === 0) {
    content = content.replace(/^\s*(<script[^>]*>\s*)+/i, '').replace(/(\s*<\/script>)+\s*$/i, '');
    return '<script>\n' + content + '\n</script>';
  }
  if (filename.indexOf('css_') === 0) {
    content = content.replace(/^\s*(<style[^>]*>\s*)+/i, '').replace(/(\s*<\/style>)+\s*$/i, '');
    return '<style>\n' + content + '\n</style>';
  }
  return content;
}

function detectActiveFiscalYears_() {
  const now = new Date();
  const curMonth = now.getMonth() + 1;
  const curCalendarYear = now.getFullYear();
  const currentFy = curMonth >= 4 ? curCalendarYear : curCalendarYear - 1;
  const defaultTargetFy = curMonth >= 10 ? currentFy + 1 : currentFy;

  const availableYears = [];
  try {
    const ss = getHomeSpreadsheet();
    ss.getSheets().forEach(sh => {
      const m = sh.getName().match(/^(20\d{2})年度$/);
      if (m) availableYears.push(Number(m[1]));
    });
  } catch (e) {}

  availableYears.sort((a, b) => b - a);
  const targetYear = availableYears.length > 0 ? Math.max(availableYears[0], defaultTargetFy) : defaultTargetFy;
  const prevYear = targetYear - 1;

  return {
    targetYear: targetYear,
    prevYear: prevYear,
    availableYears: availableYears.length > 0 ? availableYears : [targetYear, prevYear]
  };
}

/**
 * フロントエンド起動用の一括データ取得
 * ※ 除外アカウント または 暗証番号解除済(optPinToken一致) の場合のみ既存常勤・評価台帳を配信する
 */
function getAppBootstrapData(optTargetYear, optPinToken) {
  const errors = [];
  const fyInfo = detectActiveFiscalYears_();
  const targetYear = Number(optTargetYear) || fyInfo.targetYear;
  const prevYear = targetYear - 1;

  const authStatus = (typeof getCurrentUserAuthStatus === 'function')
    ? getCurrentUserAuthStatus()
    : { email: '', isExempt: false, unlocked: false };
  const canReadProtected = authStatus.isExempt || (typeof isProtectedAccessAllowed_ === 'function' && isProtectedAccessAllowed_(optPinToken));

  let clinics = [];
  let busyShifts = [];
  let prevContracts = [];
  let targetContracts = [];
  let prevRefMap = { prevFiscalYear: prevYear, byMedNo: {}, byNormName: {} };

  try { clinics = getClinicsMaster(); } catch (e) { errors.push('拠点: ' + e.message); }
  try { busyShifts = getBusyShiftsData(); } catch (e) { errors.push('空き枠解析: ' + e.message); }

  if (canReadProtected) {
    try { prevContracts = loadYearContracts(prevYear); } catch (e) { errors.push(prevYear + '年度シート: ' + e.message); }
    try { targetContracts = loadYearContracts(targetYear); } catch (e) { errors.push(targetYear + '年度シート: ' + e.message); }
    try { prevRefMap = getPreviousYearReferenceMap(targetYear, prevContracts); } catch (e) { errors.push('前年参照: ' + e.message); }
  }

  return JSON.parse(JSON.stringify({
    fiscalYear: targetYear,
    prevFiscalYear: prevYear,
    availableYears: fyInfo.availableYears,
    auth: {
      email: authStatus.email,
      isExempt: authStatus.isExempt,
      unlocked: canReadProtected
    },
    clinics: clinics,
    busyShifts: busyShifts,
    contractsPrev: prevContracts,
    contractsTarget: targetContracts,
    contracts2026: prevContracts,
    contracts2027: targetContracts,
    prevRefMap: prevRefMap,
    errors: errors
  }));
}

function getWebAppUrl() {
  const props = PropertiesService.getScriptProperties();
  let url = props.getProperty('WEB_APP_URL') || '';
  if (!url) {
    try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }
  }
  return url;
}

function openNenshuAppDialog() {
  const url = getWebAppUrl();
  const ui = SpreadsheetApp.getUi();
  if (!url) {
    ui.alert('年収くん', '「デプロイ ＞ 新しいデプロイ（種類：ウェブアプリ）」から公開してください。', ui.ButtonSet.OK);
    return;
  }
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;padding:16px;line-height:1.6;">' +
    '<a href="' + escapeAttr_(url) + '" target="_blank" rel="noopener" ' +
    'style="display:inline-block;background:#09090B;color:#fff;text-decoration:none;font-weight:bold;padding:10px 18px;border-radius:6px;">年収くんを別タブで開く</a>' +
    '</div>'
  ).setWidth(360).setHeight(120);
  ui.showModalDialog(html, '年収くん');
}

function exportSelectedRowPdfFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  const m = sh.getName().match(/^(20\d{2})年度$/);
  if (!m) {
    ui.alert('対象外シート', '「〇〇年度」（例：2027年度）の契約シート上で実行してください。', ui.ButtonSet.OK);
    return;
  }
  const row = sh.getActiveRange().getRow();
  if (row < 2) {
    ui.alert('行選択エラー', '2行目以降の医師データ行を選択してください。', ui.ButtonSet.OK);
    return;
  }
  const res = exportPdfBySheetRow(Number(m[1]), row, {});
  ui.alert('PDF出力完了\n' + res.fileName + '\n' + res.url);
}

function escapeAttr_(s) {
  return String(s || '').replace(/[&<>"']/g, function(c) {
    return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
  });
}