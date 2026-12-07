/**
 * ============================================================================
 * 03D_ExternalSourceLoader.gs : 『医師情報』（優先）＆『移行シート』（次年度更新用）読込
 * 対象システム                : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則                    : 1ファイル150行以内 / 退職者除外・医師マスタ自動補完
 * ============================================================================
 */

var DEFAULT_SOURCE_IDS_ = {
  ISHI_JOHO: '1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA',
  MIGRATION: '13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k'
};

/**
 * 一括計算用の外部ソース（'ishi_joho' | 'migration'）を読み込む
 * @param {string} sourceType - 'ishi_joho'（医師情報・優先）または 'migration'（移行シート）
 * @param {number} targetFiscalYear - 計算対象年度（例: 2027）
 */
function loadExternalBulkSource(sourceType, targetFiscalYear) {
  const fy = Number(targetFiscalYear) || 2027;
  const cfg = getSystemConfig();
  const isMig = sourceType === 'migration';

  const ssId = isMig
    ? ((cfg['移行シート'] && cfg['移行シート'].id) || DEFAULT_SOURCE_IDS_.MIGRATION)
    : ((cfg['医師情報_常勤'] && cfg['医師情報_常勤'].id) || (cfg['医師情報'] && cfg['医師情報'].id) || DEFAULT_SOURCE_IDS_.ISHI_JOHO);

  const hintSheetName = isMig
    ? ((cfg['移行シート'] && cfg['移行シート'].sheetName) || '')
    : ((cfg['医師情報_常勤'] && cfg['医師情報_常勤'].sheetName) || '');

  const ss = SpreadsheetApp.openById(ssId);
  const picked = pickBestJokinSheet_(ss, fy, hintSheetName, isMig);
  if (!picked) {
    return { ok: false, sourceType: sourceType, sheetName: '', records: [], message: '対象の常勤シートが見つかりません' };
  }

  const records = parseExternalJokinSheet_(picked, fy);
  return JSON.parse(JSON.stringify({
    ok: true,
    sourceType: sourceType,
    sheetName: picked.getName(),
    sheetYear: extractYearFromTabName_(picked.getName()) || fy,
    records: records
  }));
}

/** ブック内から対象年度（なければ最新年度）の「常勤」タブを自動選択（非常勤・新規専用タブは除外） */
function pickBestJokinSheet_(ss, targetFy, hintName, isMig) {
  const sheets = ss.getSheets();
  // 1. 対象年度（例: 2027）を含む常勤タブがあれば最優先（例: 常勤2027年度）
  const exactFy = sheets.find(function(s) {
    const nm = s.getName().normalize('NFKC');
    return nm.indexOf('常勤') !== -1 && nm.indexOf('非常勤') === -1 && nm.indexOf('新規') === -1 && nm.indexOf(String(targetFy)) !== -1;
  });
  if (exactFy) return exactFy;

  // 2. 設定シートで明示指定されたシート名（医師情報の現行常勤タブなど）
  if (!isMig && hintName && hintName !== '-') {
    const byHint = ss.getSheetByName(hintName);
    if (byHint) return byHint;
  }

  // 3. 年度番号が最も新しい常勤タブにフォールバック
  const cands = sheets.filter(function(s) {
    const nm = s.getName().normalize('NFKC');
    return nm.indexOf('常勤') !== -1 && nm.indexOf('非常勤') === -1 && nm.indexOf('新規') === -1;
  });
  if (!cands.length) return null;
  cands.sort(function(a, b) {
    return (extractYearFromTabName_(b.getName()) || 0) - (extractYearFromTabName_(a.getName()) || 0);
  });
  return cands[0];
}

function extractYearFromTabName_(name) {
  const m = String(name || '').normalize('NFKC').match(/(20\d{2})/);
  return m ? Number(m[1]) : 0;
}

/** 医師情報／移行シートの共通列（先頭15列相当）を解析し、医師マスタで生年月日・卒年を補完 */
function parseExternalJokinSheet_(sh) {
  const disp = sh.getDataRange().getDisplayValues();
  if (disp.length < 2) return [];

  let hr = 0;
  for (let r = 0; r < Math.min(5, disp.length); r++) {
    if (disp[r].some(function(c) { return /医師名|氏名/.test(String(c || '')); })) { hr = r; break; }
  }
  const h = disp[hr].map(function(c) { return String(c || '').normalize('NFKC').replace(/[\s\r\n]+/g, ''); });
  const findIdx = function(re, ex) {
    return h.findIndex(function(col) { return col && (!ex || !ex.test(col)) && re.test(col); });
  };

  const iMed = findIdx(/^医籍/), iJin = findIdx(/jinjer/i), iName = findIdx(/^(医師名|氏名)$/);
  const iKana = findIdx(/^(フリガナ|シメイ|セイメイ)$/), iHire = findIdx(/^入職日/), iSpec = findIdx(/^(専門|診療科)/);
  const iRetire = findIdx(/^退職日/), iMain = findIdx(/^主務/), iHol = findIdx(/^祝日/), iNen = findIdx(/^年末年始/);
  const iWeek = findIdx(/^週労働/), iMgr = findIdx(/^管理医師/), iNextChg = findIdx(/前年度からの変更/);
  const iWage = findIdx(/^(基本時給|時給)$/), iBirth = findIdx(/^生年月日/), iGrad = findIdx(/(免許取得|卒年|卒業年)/);
  const iBikoBreak = findIdx(/勤務備考.*休憩/), iBiko = findIdx(/^勤務備考$/);

  const masterDocs = (typeof loadDoctorMasterList_ === 'function') ? loadDoctorMasterList_() : [];
  const masterByMed = {}, masterByName = {};
  const normN = function(s) { return String(s || '').normalize('NFKC').replace(/^[●★◎▼\s]+/, '').replace(/\s+/g, ''); };
  masterDocs.forEach(function(m) {
    if (m.medNo) masterByMed[m.medNo] = m;
    if (m.name) masterByName[normN(m.name)] = m;
  });

  const out = [];
  for (let r = hr + 1; r < disp.length; r++) {
    const row = disp[r];
    const name = iName >= 0 ? String(row[iName] || '').trim() : '';
    if (!name || /^(医師名|氏名|合計|平均)$/.test(name)) continue;

    const retireStr = iRetire >= 0 ? String(row[iRetire] || '').trim() : '';
    const nextChgStr = iNextChg >= 0 ? String(row[iNextChg] || '').trim() : '';
    if (retireStr || nextChgStr.indexOf('退職') !== -1) continue;

    const medNo = iMed >= 0 ? String(row[iMed] || '').replace(/\.0$/, '').trim() : '';
    const mHit = (medNo && masterByMed[medNo]) || masterByName[normN(name)] || null;
    const bikoMain = (iBikoBreak >= 0 && row[iBikoBreak]) ? row[iBikoBreak].trim() : (iBiko >= 0 ? String(row[iBiko] || '').trim() : '');
    const holRaw = iHol >= 0 ? String(row[iHol] || '').trim() : '';
    const nenRaw = iNen >= 0 ? String(row[iNen] || '').trim() : '';
    const holFromBiko = /祝日[：:\s]*勤務あり/.test(bikoMain);
    const nenFromBiko = /年末年始[：:\s]*勤務あり/.test(bikoMain);

    out.push({
      '医籍番号': medNo || (mHit ? mHit.medNo : ''),
      'jinjer番号': iJin >= 0 ? String(row[iJin] || '').replace(/\.0$/, '').trim() : '',
      '医師名': name,
      'フリガナ': (iKana >= 0 && row[iKana]) ? row[iKana].trim() : (mHit ? mHit.kana : ''),
      '専門': (iSpec >= 0 && row[iSpec]) ? row[iSpec].trim() : '小児科',
      '生年月日': (iBirth >= 0 && row[iBirth]) ? row[iBirth].trim() : (mHit ? mHit.birthDate : ''),
      '医師免許取得年': (iGrad >= 0 && Number(row[iGrad])) ? Number(row[iGrad]) : (mHit ? mHit.gradYear : ''),
      '入職日': iHire >= 0 ? String(row[iHire] || '').trim() : '',
      '主務拠点': iMain >= 0 ? String(row[iMain] || '').trim() : '',
      '管理医師': (iMgr >= 0 && /管理/.test(row[iMgr])) ? '管理' : '',
      '祝日勤務': (/(有|あり|○|TRUE)/i.test(holRaw) || (!holRaw && holFromBiko)) ? 'あり' : 'なし',
      '年末年始勤務': (/(有|あり|○|TRUE)/i.test(nenRaw) || (!nenRaw && nenFromBiko)) ? 'あり' : 'なし',
      '週労働時間': iWeek >= 0 ? (Number(String(row[iWeek]).replace(/[^\d.]/g, '')) || '') : '',
      '勤務備考': iBiko >= 0 ? String(row[iBiko] || '').trim() : bikoMain,
      '勤務備考（休憩あり）': bikoMain,
      '基本時給': iWage >= 0 ? (Number(String(row[iWage]).replace(/[^\d]/g, '')) || '') : '',
      '_sourceSheet': sh.getName()
    });
  }
  return out;
}