/**
 * ============================================================================
 * 07_Step1_NameMatcher.gs : 確定版ブック各シート × 2026年度シート 医師名突合のみ
 * ※ 2026年度シートや契約履歴ログは一切書き換えません（読み取り専用）
 * ============================================================================
 */
function step1_matchDoctorNames() {
  const SRC_SS_ID  = '1dJduea17WMnUKT0YA3Vt9iG8wUDoncwDQAH32J663Yo'; // 確定版（個人別シート集）
  const HOME_SS_ID = '186Kgwu3mc7SCmiqX71mtW0tAMt1DawokzeRf-5gxbs8'; // 年収くん本番
  const Y2026_GID  = 1528145535;                                     // 2026年度シートGID
  const INDEX_GID  = 2084756108;                                     // シート一覧GID（除外用）

  // 空白・記号・旧字体(邊/邉→辺, 﨑→崎, 髙→高, 惠→恵 等)だけ揃えるシンプルな正規化
  const normName = s => String(s || '').normalize('NFKC')
    .replace(/^[●★◎▼\s ]+/, '')
    .replace(/(先生|医師|Dr\.?)$/i, '')
    .replace(/[\s ]+/g, '')
    .replace(/[髙]/g, '高').replace(/[﨑嵜]/g, '崎').replace(/[邊邉]/g, '辺')
    .replace(/[齋齊]/g, '斎').replace(/[澤]/g, '沢').replace(/[廣]/g, '広')
    .replace(/[櫻]/g, '桜').replace(/[濱濵]/g, '浜').replace(/[惠]/g, '恵');

  // 1. 年収くん側「2026年度」シート(gid=1528145535)から医師名リストを取得
  const homeSs = SpreadsheetApp.openById(HOME_SS_ID);
  const y2026Sh = homeSs.getSheets().find(s => s.getSheetId() === Y2026_GID) || homeSs.getSheetByName('2026年度');
  if (!y2026Sh) throw new Error('2026年度シートが見つかりません。');

  const yData = y2026Sh.getDataRange().getDisplayValues();
  const headers = yData[0].map(c => String(c || '').trim());
  const iMed = headers.indexOf('医籍番号');
  const iName = headers.indexOf('医師名') !== -1 ? headers.indexOf('医師名') : headers.indexOf('氏名');

  const docs2026 = [];
  for (let r = 1; r < yData.length; r++) {
    const rawName = String(yData[r][iName] || '').trim();
    if (!rawName) continue;
    docs2026.push({
      rowNo: r + 1,
      medNo: iMed >= 0 ? String(yData[r][iMed] || '').trim() : '',
      name: rawName,
      norm: normName(rawName),
      matchedTabs: []
    });
  }

  // 2. 確定版ブックの各個人シートから「シート名」と「シート内の医師名セル」を取得して突合
  const srcSs = SpreadsheetApp.openById(SRC_SS_ID);
  const unmatchedTabs = [];
  const sortedDocs = docs2026.slice().sort((a, b) => b.norm.length - a.norm.length);

  srcSs.getSheets().forEach((sh, idx) => {
    const gid = sh.getSheetId();
    const tabName = sh.getName();
    if (gid === INDEX_GID || tabName === 'シート一覧') return;

    // 上部15行×15列だけ高速読込して、シート内の氏名セルを探す
    const rMax = Math.min(15, Math.max(1, sh.getLastRow()));
    const cMax = Math.min(15, Math.max(1, sh.getLastColumn()));
    const topCells = sh.getRange(1, 1, rMax, cMax).getDisplayValues();

    let cellDoctorName = '';
    let cellAddr = '';
    for (let r = 0; r < topCells.length; r++) {
      for (let c = 0; c < topCells[r].length; c++) {
        const lbl = String(topCells[r][c] || '').replace(/[\s ]+/g, '');
        if (/^(医師氏名|医師名|氏名|先生名)$/.test(lbl)) {
          for (let k = c + 1; k < Math.min(c + 5, topCells[r].length); k++) {
            const val = String(topCells[r][k] || '').trim();
            if (val) {
              cellDoctorName = val;
              cellAddr = sh.getRange(r + 1, k + 1).getA1Notation();
              break;
            }
          }
        }
      }
      if (cellDoctorName) break;
    }

    const normCell = normName(cellDoctorName);
    const normTab = normName(tabName);

    // ①シート内氏名での完全一致 → ②シート内氏名での部分一致 → ③タブ名での部分一致
    let hit = sortedDocs.find(d => normCell && d.norm === normCell)
           || sortedDocs.find(d => normCell && normCell.indexOf(d.norm) !== -1)
           || sortedDocs.find(d => normTab.indexOf(d.norm) !== -1);

    const tabInfo = { sheetOrder: idx + 1, gid: gid, tabName: tabName, cellName: cellDoctorName, cellAddr: cellAddr };
    if (hit) hit.matchedTabs.push(tabInfo);
    else unmatchedTabs.push(tabInfo);
  });

  // 3. 突合確認シート「①医師名突合チェック」に出力
  const OUT_NAME = '①医師名突合チェック';
  let outSh = homeSs.getSheetByName(OUT_NAME);
  if (!outSh) outSh = homeSs.insertSheet(OUT_NAME, 0);
  outSh.clear();

  let ok1to1 = 0, multiHit = 0, noSheet = 0;
  const rows = [];

  docs2026.forEach(d => {
    if (d.matchedTabs.length === 1) {
      ok1to1++;
      const t = d.matchedTabs[0];
      rows.push(['✅ 1対1一致', d.rowNo, d.medNo, d.name, t.tabName, `${t.cellName || '(未検出)'} [${t.cellAddr || '-'}]`, t.gid]);
    } else if (d.matchedTabs.length > 1) {
      multiHit++;
      const names = d.matchedTabs.map(t => `${t.tabName} (gid:${t.gid})`).join(' ／ ');
      rows.push([`⚠️ 複数シート該当(${d.matchedTabs.length}枚)`, d.rowNo, d.medNo, d.name, names, d.matchedTabs[0].cellName, d.matchedTabs[0].gid]);
    } else {
      noSheet++;
      rows.push(['❌ 確定版シートなし', d.rowNo, d.medNo, d.name, '—', '—', '—']);
    }
  });

  unmatchedTabs.forEach(t => {
    rows.push(['❓ 2026年度側に該当名なし', '—', '—', '—', t.tabName, `${t.cellName || '(未検出)'} [${t.cellAddr || '-'}]`, t.gid]);
  });

  const summary = [
    ['🔍 Step 1: 医師名突合チェック結果', `2026年度シート人数: ${docs2026.length}名`, `✅ 1対1一致: ${ok1to1}名`, `⚠️ 複数シート該当: ${multiHit}名`, `❌ シートなし: ${noSheet}名`, `❓ 未紐付けシート: ${unmatchedTabs.length}枚`, ''],
    ['判定', '2026年度 行番号', '医籍番号', '2026年度 医師名', '一致した確定版シート名', 'シート内の医師名セル [番地]', '確定版シートGID']
  ];

  const all = summary.concat(rows);
  outSh.getRange(1, 1, all.length, 7).setValues(all);
  outSh.getRange(1, 1, 1, 7).setBackground('#09090B').setFontColor('#FFFFFF').setFontWeight('bold');
  outSh.getRange(2, 1, 1, 7).setBackground('#1E293B').setFontColor('#FFFFFF').setFontWeight('bold');
  outSh.setFrozenRows(2);

  console.log(`突合完了 — 2026年度:${docs2026.length}名 / 1対1一致:${ok1to1}名 / 複数該当:${multiHit}名 / シートなし:${noSheet}名 / 未紐付けシート:${unmatchedTabs.length}枚`);
}