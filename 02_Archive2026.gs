/**
 * ============================================================================
 * 02_Archive2026.gs : 2026年度 年収計算ブック＋医師情報 アーカイブ統合モジュール
 * ルール            : 1ファイル300行以内 / 複数タブがある医師は最新シート作成日を採用
 * ============================================================================
 */

const SKIP_TAB_REGEX_ = /^(①|②|③|複製|年度カレンダー|ログ|契約書作成歴|内定通知作成歴|労務使用|DS部使用|4月支給控除|日下確認用|（.*申請）|（関数なし)/;

/** メイン実行：2026年度の在籍常勤医師と最新の年収計算タブを結合してアーカイブ */
function archive2026Data() {
  const cfg = getSystemConfig();
  const homeSs = getHomeSpreadsheet();
  const nameMap = loadNameVariantMap_(cfg['時給・拠点マスタ'].id);

  // 1. 『医師情報（常勤2026年度）』から在籍医師リストを取得
  const activeDocs = loadActiveJokin2026_(cfg['医師情報_常勤'], nameMap);
  Logger.log(`📋 医師情報（在籍常勤）読込: ${activeDocs.length}名`);

  // 2. 『2026年収計算シート』から複製情報＆全個人タブを解析し、医師ごとの最新タブを特定
  const calcMap = scanLatest2026CalcTabs_(cfg['2026年収計算シート'].id, activeDocs, nameMap);

  // 3. 『2026年度』シートおよび『契約履歴ログ』用の配列を組み立て
  const yearRows = [];
  const histRows = [];
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const actor = Session.getActiveUser().getEmail() || 'system';
  let matchedCount = 0;
  const unmatchedNames = [];

  activeDocs.forEach(doc => {
    const calc = calcMap[doc.normName];
    if (calc) matchedCount++;
    else unmatchedNames.push(doc.name);

    const base2026 = calc ? calc.baseWage : (doc.hourlyFromInfo || '');
    const statusText = calc
      ? (calc.tabCount > 1 ? `アーカイブ完了（全${calc.tabCount}枚から最新採用）` : 'アーカイブ完了')
      : '⚠️計算タブ未検出（医師情報のみ反映）';

    yearRows.push([
      doc.medNo, doc.jinjerNo, doc.name, doc.kana || (calc ? calc.kana : ''),
      doc.specialty, doc.birthDate, calc ? calc.gradYear : '', doc.hireDate,
      doc.mainClinic, doc.isManager ? '管理' : '',
      calc ? (calc.workHol ? 'あり' : 'なし') : doc.holiday,
      calc ? (calc.workNen ? 'あり' : 'なし') : doc.yearEnd,
      calc ? calc.weekHours : doc.weeklyHours,
      doc.kinmuBiko, doc.kinmuBikoBreak,
      calc ? calc.prevBaseWage : '', calc ? calc.evalRank : '',
      calc ? calc.teisho : '', calc ? calc.evalRaise : '',
      base2026, calc ? (calc.shinryoTarget ? '対象' : '対象外') : '',
      calc ? calc.annualTeiji : '', calc ? calc.monthlyTotal : '',
      calc ? calc.monthlyKihon : '', calc ? calc.monthlyUchikasan : '',
      calc ? calc.monthlyYaku : '', calc ? calc.monthlyKasan : '',
      calc ? calc.annualRiron : '', calc ? calc.avgHourly : '',
      calc ? calc.yearHours : '', '',
      calc ? calc.createdDateStr : '', calc ? calc.tabName : '',
      statusText, '', nowStr
    ]);

    if (calc) {
      histRows.push([
        `H2026_${doc.medNo || doc.normName}_v1`, 2026, doc.medNo, doc.name, 1, true, '2026年度アーカイブ',
        '2026/04/01', '2027/03/31', base2026, calc.weekHours, calc.annualTeiji, calc.monthlyTotal,
        calc.avgHourly, JSON.stringify(calc.inputSnap), JSON.stringify(calc.resultSnap), actor, nowStr
      ]);
    }
  });

  // 4. 『2026年度』シートへ一括書き込み＆数値フォーマット整備
  const sh2026 = homeSs.getSheetByName(APP_CONST.SHEETS.FY2026);
  if (sh2026.getLastRow() > 1) {
    sh2026.getRange(2, 1, sh2026.getLastRow() - 1, sh2026.getLastColumn()).clearContent();
  }
  if (yearRows.length > 0) {
    sh2026.getRange(2, 1, yearRows.length, YEAR_SHEET_HEADERS.length).setValues(yearRows);
    formatYearSheetNumbers_(sh2026, yearRows.length);
  }

  // 5. 『契約履歴ログ』の2026年度アーカイブ分を更新保存
  saveArchiveHistory_(homeSs, histRows);

  Logger.log(`✅ 2026年度アーカイブ完了: 一致 ${matchedCount}名 / 全 ${activeDocs.length}名`);
  if (unmatchedNames.length > 0) {
    Logger.log(`⚠️ 計算シートが見つからなかった医師 (${unmatchedNames.length}名): ${unmatchedNames.join(', ')}`);
  }
}

/** 氏名表記ゆれ辞書（川﨑⇔川崎 等）を読み込み */
function loadNameVariantMap_(masterSsId) {
  const map = {};
  try {
    const sh = SpreadsheetApp.openById(masterSsId).getSheetByName('氏名');
    if (!sh || sh.getLastRow() < 2) return map;
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => {
      const formal = cleanRawName_(r[0]);
      if (!formal) return;
      r.forEach(v => { const cv = cleanRawName_(v); if (cv) map[cv] = formal; });
    });
  } catch (e) { Logger.log('氏名辞書スキップ: ' + e.message); }
  return map;
}

/** 比較用の氏名正規化（注釈・日付・スペース・旧字体ゆれを吸収） */
function cleanRawName_(raw, nameMap) {
  if (!raw) return '';
  let s = String(raw).normalize('NFKC')
    .replace(/^[●★◎▼\s]+/, '')
    .replace(/^\d{1,2}月(から|まで|～|改定)/, '')
    .replace(/^パターン[①-⑳\d]+/, '')
    .replace(/_.*$/, '')
    .replace(/[\(（].*?[\)）]/g, '')
    .replace(/(診療報酬|再計算|改定|手入力|\d{6,8})/g, '')
    .replace(/\s+/g, '');
  if (nameMap && nameMap[s]) s = nameMap[s];
  return s;
}

/** 『医師情報（常勤2026年度）』から在籍医師を取得 */
function loadActiveJokin2026_(srcCfg, nameMap) {
  const sh = SpreadsheetApp.openById(srcCfg.id).getSheetByName(srcCfg.sheetName);
  const vals = sh.getDataRange().getValues();
  const h = vals[0].map(c => String(c).trim());
  const idx = k => h.indexOf(k);
  const list = [];

  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const name = String(r[idx('医師名')] || '').trim();
    if (!name) continue;
    const retire = String(r[idx('退職日')] || '').trim();
    const nextChg = String(r[idx('次年度用 前年度からの変更')] || '').trim();
    if (retire !== '' || nextChg.includes('退職')) continue;

    const wageVal = Number(String(r[idx('時給')] || '').replace(/[^\d]/g, '')) || '';
    list.push({
      medNo: String(r[idx('医籍番号')] || '').trim(),
      jinjerNo: String(r[idx('jinjer番号')] || '').trim(),
      name: name,
      normName: cleanRawName_(name, nameMap),
      kana: String(r[idx('シメイ')] || '').trim(),
      hireDate: fmtDateSlash_(r[idx('入職日')]),
      specialty: String(r[idx('専門')] || '').trim(),
      mainClinic: String(r[idx('主務')] || '').trim(),
      holiday: String(r[idx('祝日')] || '').includes('有') ? 'あり' : 'なし',
      yearEnd: String(r[idx('年末年始')] || '').includes('有') ? 'あり' : 'なし',
      weeklyHours: Number(r[idx('週労働')]) || '',
      kinmuBiko: String(r[idx('勤務備考')] || '').trim(),
      kinmuBikoBreak: String(r[idx('勤務備考（休憩あり）')] || '').trim(),
      isManager: String(r[idx('管理医師')] || '').includes('管理'),
      birthDate: fmtDateSlash_(r[idx('生年月日')]),
      hourlyFromInfo: wageVal
    });
  }
  return list;
}

/** 2026年収計算ブックの全タブを走査し、医師ごとに最新作成日の1枚を選出 */
function scanLatest2026CalcTabs_(calcSsId, activeDocs, nameMap) {
  const ss = SpreadsheetApp.openById(calcSsId);
  const issueMap = loadReplicationMaster_(ss);
  const docNormSet = activeDocs.map(d => d.normName);
  const grouped = {};

  ss.getSheets().forEach((sh, orderIdx) => {
    const tabName = sh.getName();
    if (SKIP_TAB_REGEX_.test(tabName)) return;
    if (sh.getLastRow() < 50 || sh.getLastColumn() < 15) return;

    const vals = sh.getRange(1, 1, Math.min(56, sh.getLastRow()), Math.min(28, sh.getLastColumn())).getValues();
    if (String(vals[1][9] || '').trim() !== '氏名') return;

    const rawK2 = String(vals[1][10] || '').trim();
    const issueNo = Number(vals[0][10]) || 0;
    const repInfo = issueMap[issueNo] || {};
    const parsed = parseSingle2026Tab_(vals, tabName, repInfo, orderIdx);

    // 医師名マッチング（完全一致 → 部分一致フォールバック）
    let targetKey = cleanRawName_(rawK2 || tabName, nameMap);
    if (!docNormSet.includes(targetKey)) {
      const hit = docNormSet.find(dn => dn.length >= 2 && (rawK2.replace(/\s+/g, '').includes(dn) || tabName.replace(/\s+/g, '').includes(dn)));
      if (hit) targetKey = hit;
    }
    if (!targetKey) return;

    if (!grouped[targetKey]) grouped[targetKey] = [];
    grouped[targetKey].push(parsed);
  });

  // 各医師について「シート作成日（K3またはタブ名日付）が最新 → 『〜まで』でない → 発行番号大」の順で決定
  const result = {};
  Object.keys(grouped).forEach(key => {
    const candidates = grouped[key];
    candidates.sort((a, b) => {
      if (b.effectiveMs !== a.effectiveMs) return b.effectiveMs - a.effectiveMs;
      if (a.isEnded !== b.isEnded) return a.isEnded ? 1 : -1;
      if (b.issueNo !== a.issueNo) return b.issueNo - a.issueNo;
      return b.orderIdx - a.orderIdx;
    });
    const best = candidates[0];
    best.tabCount = candidates.length;
    result[key] = best;
  });
  return result;
}

/** 『複製情報（→新しい順）』から卒年・フリガナ・2025時給の辞書を作成 */
function loadReplicationMaster_(ss) {
  const map = {};
  const sh = ss.getSheets().find(s => s.getName().includes('複製情報'));
  if (!sh || sh.getLastRow() < 6) return map;
  const rows = sh.getRange(6, 1, sh.getLastRow() - 5, 26).getValues();
  rows.forEach(r => {
    const no = Number(r[0]);
    if (!no) return;
    map[no] = { kana: String(r[4] || '').trim(), gradYear: r[6] || '', prevWage: toNum_(r[16]) };
  });
  return map;
}

/** 個人計算タブ1枚から全指標・シフト・4パターン表を抽出 */
function parseSingle2026Tab_(vals, tabName, repInfo, orderIdx) {
  const issueNo = Number(vals[0][10]) || 0;
  const k3Ms = parseAnyDateMs_(vals[2][10]);
  const tabDateMatch = tabName.match(/(202\d)(\d{2})(\d{2})/);
  const tabMs = tabDateMatch ? new Date(`${tabDateMatch[1]}/${tabDateMatch[2]}/${tabDateMatch[3]}`).getTime() : 0;
  const effectiveMs = Math.max(k3Ms, tabMs);

  let gradYear = repInfo.gradYear || '', prevBaseWage = repInfo.prevWage || '', evalRank = '', teisho = 0, evalRaise = 0, baseWage = 0, shinryoTarget = false;
  for (let r = 5; r <= 14; r++) {
    const lab = String(vals[r][0] || '').trim();
    const v = vals[r][1];
    if (lab === '卒年' && v) gradYear = Number(v) || gradYear;
    if (lab.includes('卒後年数') && !gradYear && parseInt(v, 10)) gradYear = 2026 - parseInt(v, 10) + 1;
    if (lab.includes('2025年度基本時給')) prevBaseWage = toNum_(v) || prevBaseWage;
    if (lab.includes('評価') && !lab.includes('昇給')) evalRank = String(v || '').trim();
    if (lab.includes('定昇額')) teisho = toNum_(v);
    if (lab.includes('評価昇給額')) evalRaise = toNum_(v);
    if (lab.includes('2026年度基本時給')) baseWage = toNum_(v);
    if (lab.includes('診療報酬改定対象')) shinryoTarget = (v === true || String(v).toUpperCase() === 'TRUE');
  }

  const workNen = toNum_(vals[30][10]) === 1;
  const workHol = toNum_(vals[30][12]) === 1;
  const kanriRank = String(vals[35][1] || '').trim();
  const isMgr = kanriRank !== '';
  const cBase = isMgr ? 14 : 10;

  // シフトグリッド（9〜21時 × 月〜日）抽出
  const shiftGrid = vals.slice(5, 18).map(row => row.slice(10, 17).map(v => Number(v) || 0));

  return {
    tabName: tabName, issueNo: issueNo, orderIdx: orderIdx, effectiveMs: effectiveMs,
    createdDateStr: effectiveMs ? fmtDateSlash_(new Date(effectiveMs)) : fmtDateSlash_(vals[2][10]),
    isEnded: /(まで|旧|取消)/.test(tabName + String(vals[1][10] || '')),
    kana: repInfo.kana || '', gradYear: gradYear, prevBaseWage: prevBaseWage,
    evalRank: evalRank, teisho: teisho, evalRaise: evalRaise, baseWage: baseWage,
    shinryoTarget: shinryoTarget, workHol: workHol, workNen: workNen, kanriRank: kanriRank,
    weekHours: toNum_(vals[37][1]) || toNum_(vals[18][17]),
    yearHours: toNum_(vals[54][0]), avgHourly: Math.round(toNum_(vals[54][2])),
    annualRiron: toNum_(vals[51][cBase]), monthlyTotal: toNum_(vals[52][cBase]),
    monthlyUchikasan: toNum_(vals[52][cBase + 1]), monthlyKihon: toNum_(vals[53][cBase]),
    monthlyKasan: toNum_(vals[53][cBase + 2]), monthlyYaku: isMgr ? (toNum_(vals[54][14]) || toNum_(vals[42][1])) : 0,
    annualTeiji: toNum_(vals[55][cBase]),
    inputSnap: { shiftGrid: shiftGrid, workHol: workHol, workNen: workNen, kanriRank: kanriRank, shinryoTarget: shinryoTarget },
    resultSnap: { fourCases: extractFourCases_(vals, isMgr) }
  };
}

function extractFourCases_(vals, isMgr) {
  const c = isMgr ? 15 : 11;
  return {
    hol_nen: { pay: toNum_(vals[33][c]), hrs: toNum_(vals[38][c]) },
    noHol_nen: { pay: toNum_(vals[33][c + 1]), hrs: toNum_(vals[38][c + 1]) },
    hol_noNen: { pay: toNum_(vals[35][c]), hrs: toNum_(vals[39][c]) },
    noHol_noNen: { pay: toNum_(vals[35][c + 1]), hrs: toNum_(vals[39][c + 1]) }
  };
}

function saveArchiveHistory_(ss, histRows) {
  const sh = ss.getSheetByName(APP_CONST.SHEETS.HISTORY);
  const keep = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, 18).getValues().filter(r => r[6] !== '2026年度アーカイブ')
    : [];
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 18).clearContent();
  const all = [...keep, ...histRows];
  if (all.length > 0) sh.getRange(2, 1, all.length, 18).setValues(all);
}

function formatYearSheetNumbers_(sh, rowCount) {
  sh.getRange(2, 16, rowCount, 5).setNumberFormat('#,##0');
  sh.getRange(2, 22, rowCount, 8).setNumberFormat('#,##0');
  sh.getRange(2, 30, rowCount, 1).setNumberFormat('#,##0.#');
}

function toNum_(v) {
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  const n = Number(String(v || '').replace(/[^\d.-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function parseAnyDateMs_(v) {
  if (!v) return 0;
  if (v instanceof Date) return v.getTime();
  const d = new Date(String(v).replace(/\./g, '/'));
  return isNaN(d.getTime()) ? 0 : d.getTime();
}

function fmtDateSlash_(v) {
  const ms = parseAnyDateMs_(v);
  return ms ? Utilities.formatDate(new Date(ms), 'Asia/Tokyo', 'yyyy/MM/dd') : String(v || '').trim();
}