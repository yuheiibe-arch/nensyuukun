/**
 * ============================================================================
 * 08_Step2A_LayoutInspector.gs : 18列版・28列版のセル番地マップ出力（読取専用・約5秒）
 * 目的 : 推測を排除し、確定時給・確定年収・シフト時間表の正確なセル番地(A1表記)を特定する
 * ============================================================================
 */
function step2A_inspectSheetLayout() {
  const SRC_SS_ID  = '1dJduea17WMnUKT0YA3Vt9iG8wUDoncwDQAH32J663Yo';
  const HOME_SS_ID = '186Kgwu3mc7SCmiqX71mtW0tAMt1DawokzeRf-5gxbs8';
  const INDEX_GID  = 2084756108;

  const srcSs = SpreadsheetApp.openById(SRC_SS_ID);
  const sheets = srcSs.getSheets().filter(s => s.getSheetId() !== INDEX_GID && s.getName() !== 'シート一覧');

  // 18列版から1枚、28列版(6月改定版)から1枚を代表としてピックアップ
  const sample18 = sheets.find(s => s.getLastColumn() <= 20);
  const sample28 = sheets.find(s => s.getLastColumn() >= 25);

  const homeSs = SpreadsheetApp.openById(HOME_SS_ID);
  const OUT_NAME = '②セル番地マップ確認';
  let outSh = homeSs.getSheetByName(OUT_NAME);
  if (!outSh) outSh = homeSs.insertSheet(OUT_NAME, 0);
  outSh.clear();

  const rows = [
    ['📐 Step 2-A: 確定版計算シート セル番地マップ（代表2フォーマット）', '', '', ''],
    ['フォーマット種別', 'シート名', 'セル番地', '表示値（医師名のみマスクなし確認用）']
  ];

  const dumpSheet = (sh, label) => {
    if (!sh) return;
    const rMax = sh.getLastRow();
    const cMax = sh.getLastColumn();
    const disp = sh.getRange(1, 1, rMax, cMax).getDisplayValues();

    for (let r = 0; r < rMax; r++) {
      const lineItems = [];
      for (let c = 0; c < cMax; c++) {
        const v = String(disp[r][c] || '').replace(/\r?\n/g, ' ').trim();
        if (!v) continue;
        const colLetter = columnToLetter_(c + 1);
        lineItems.push(`${colLetter}${r + 1}: ${v}`);
      }
      if (lineItems.length > 0) {
        rows.push([label, sh.getName(), `${r + 1}行目`, lineItems.join(' ｜ ')]);
      }
    }
  };

  dumpSheet(sample18, '標準版(18列)');
  dumpSheet(sample28, '6月改定版(28列)');

  outSh.getRange(1, 1, rows.length, 4).setValues(rows);
  outSh.getRange(1, 1, 1, 4).setBackground('#09090B').setFontColor('#FFFFFF').setFontWeight('bold');
  outSh.getRange(2, 1, 1, 4).setBackground('#1E293B').setFontColor('#FFFFFF').setFontWeight('bold');
  outSh.setFrozenRows(2);

  console.log(`セル番地マップ出力完了 — 標準版:${sample18 ? sample18.getName() : 'なし'} / 28列版:${sample28 ? sample28.getName() : 'なし'}`);
}

function columnToLetter_(column) {
  let temp, letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}