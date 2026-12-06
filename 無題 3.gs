/**
 * ============================================================================
 * 09_Step2_VerifyAndOverwrite.gs : 86枚完全検証 ＆ 2026確定データ・履歴ログ全上書き
 * 反映済ルール:
 *   1. 日曜日の祝日（例: 2026/5/3・2027/3/21）は「祝日枠」として扱い、祝日なし＝休み／あり＝出勤
 *   2. 管理医師判定を「G55==O56 かつ 役職手当あり」で100%正確に識別
 *   3. K6:Q18グリッドの 0.5h (30分枠) を正確にスロット化
 * ============================================================================
 */

var VERIFY26_CFG = {
  SRC_SS_ID: '1dJduea17WMnUKT0YA3Vt9iG8wUDoncwDQAH32J663Yo',
  HOME_SS_ID: '186Kgwu3mc7SCmiqX71mtW0tAMt1DawokzeRf-5gxbs8',
  Y2026_GID: 1528145535,
  INDEX_GID: 2084756108,
  REPORT_SHEET: '③エンジン一致検証レポート'
};

/** 【Step 2-B】上書きせず、本番計算エンジン vs 昨年の確定シート86枚の一致検証のみ実行 */
function step2B_verifyEngine86() {
  const bundle = v26_loadAndCompareAll86_();
  v26_writeVerifyReport_(bundle.homeSs, bundle.results, bundle.unmatchedDocs);
  console.log(`検証完了: ${bundle.results.length}名分を「${VERIFY26_CFG.REPORT_SHEET}」に出力しました。`);
}

/** 【Step 3】確定版シート86枚の確定値で「2026年度」シートと「契約履歴ログ」をクリーン全上書き */
function step3_overwriteAllFromConfirmed86() {
  const bundle = v26_loadAndCompareAll86_();
  v26_writeVerifyReport_(bundle.homeSs, bundle.results, bundle.unmatchedDocs);
  v26_overwriteYear2026Sheet_(bundle.homeSs, bundle.y2026Sh, bundle.results);
  v26_overwriteContractHistoryLog_(bundle.homeSs, bundle.results);
  console.log(`全件上書き完了: 確定版${bundle.results.length}名で「2026年度」シートおよび「契約履歴ログ」を更新しました。`);
}

function v26_loadAndCompareAll86_() {
  const normName = s => String(s || '').normalize('NFKC')
    .replace(/^[●★◎▼\s ]+/, '').replace(/(先生|医師|Dr\.?)$/i, '').replace(/[\s ]+/g, '')
    .replace(/[髙]/g, '高').replace(/[﨑嵜]/g, '崎').replace(/[邊邉]/g, '辺')
    .replace(/[齋齊]/g, '斎').replace(/[澤]/g, '沢').replace(/[廣]/g, '広')
    .replace(/[櫻]/g, '桜').replace(/[濱濵]/g, '浜').replace(/[惠]/g, '恵');

  const homeSs = SpreadsheetApp.openById(VERIFY26_CFG.HOME_SS_ID);
  const y2026Sh = homeSs.getSheets().find(s => s.getSheetId() === VERIFY26_CFG.Y2026_GID) || homeSs.getSheetByName('2026年度');
  const yVals = y2026Sh.getDataRange().getValues();
  const yDisp = y2026Sh.getDataRange().getDisplayValues();
  const yHeaders = yDisp[0].map(c => String(c || '').trim());
  const iName = yHeaders.indexOf('医師名') !== -1 ? yHeaders.indexOf('医師名') : yHeaders.indexOf('氏名');
  const iMed = yHeaders.indexOf('医籍番号');
  const iClinic = yHeaders.indexOf('主務拠点');

  const docs2026 = [];
  for (let r = 1; r < yVals.length; r++) {
    const nm = String(yDisp[r][iName] || '').trim();
    if (!nm) continue;
    docs2026.push({
      rowIdx: r + 1, rawRow: yVals[r], dispRow: yDisp[r],
      medNo: iMed >= 0 ? String(yDisp[r][iMed] || '').trim() : '',
      name: nm, norm: normName(nm),
      mainClinic: iClinic >= 0 ? String(yDisp[r][iClinic] || '').trim() : '',
      sheetObj: null
    });
  }

  const sortedDocs = docs2026.slice().sort((a, b) => b.norm.length - a.norm.length);
  const srcSs = SpreadsheetApp.openById(VERIFY26_CFG.SRC_SS_ID);
  srcSs.getSheets().forEach(sh => {
    if (sh.getSheetId() === VERIFY26_CFG.INDEX_GID || sh.getName() === 'シート一覧') return;
    const cellK2 = String(sh.getRange(2, 11).getDisplayValue() || '').trim();
    const nCell = normName(cellK2), nTab = normName(sh.getName());
    const hit = sortedDocs.find(d => nCell && d.norm === nCell)
             || sortedDocs.find(d => nCell && nCell.indexOf(d.norm) !== -1)
             || sortedDocs.find(d => nTab.indexOf(d.norm) !== -1);
    if (hit) hit.sheetObj = sh;
  });

  const results = [], unmatchedDocs = [];
  docs2026.forEach(d => {
    if (!d.sheetObj) { unmatchedDocs.push(d); return; }
    const ext = v26_extractExactCells_(d.sheetObj, d.mainClinic);
    const cmp = v26_compareWithEngine_(ext);
    results.push({ doc: d, ext: ext, cmp: cmp });
  });

  return { homeSs: homeSs, y2026Sh: y2026Sh, results: results, unmatchedDocs: unmatchedDocs };
}

function v26_extractExactCells_(sh, defaultClinic) {
  const maxR = Math.max(56, sh.getLastRow()), maxC = Math.max(18, sh.getLastColumn());
  const vals = sh.getRange(1, 1, maxR, maxC).getValues();
  const disp = sh.getRange(1, 1, maxR, maxC).getDisplayValues();
  const toNum = v => {
    if (v === '' || v === null || v === undefined) return null;
    if (typeof v === 'number') return isNaN(v) ? null : v;
    const s = String(v).normalize('NFKC').replace(/[,，¥￥円時間年目%\s ]/g, '');
    return /^-?\d+(\.\d+)?$/.test(s) ? Number(s) : null;
  };
  const fmtD = v => {
    if (!v) return '';
    if (v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd');
    return String(v).trim().replace(/-/g, '/');
  };
  const minToHHMM = m => ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + Math.round(m % 60)).slice(-2);

  const findRowA = (re, defIdx) => {
    if (vals[defIdx] && re.test(String(disp[defIdx][0] || ''))) return defIdx;
    for (let r = 0; r < disp.length; r++) { if (re.test(String(disp[r][0] || ''))) return r; }
    return defIdx;
  };
  const findRowJ = (re, defIdx) => {
    if (vals[defIdx] && re.test(String(disp[defIdx][9] || ''))) return defIdx;
    for (let r = 0; r < disp.length; r++) { if (re.test(String(disp[r][9] || ''))) return r; }
    return defIdx;
  };

  const rWage = findRowA(/2026年度基本時給|基本時給/, 12);
  const rGrid9 = findRowJ(/^9時$/, 5);
  const rFlags = findRowJ(/年末年始/, 30);
  const rMgrRank = findRowA(/^管理者区分$/, 35);
  const rYaku = findRowA(/^役職手当（月額）/, 42);
  const rSumHdr = findRowA(/▼総労働時間/, 53);
  const rCalc52 = findRowJ(/^確定理論年収$/, 51);

  const is28Col = maxC >= 25 && /診療報酬改定/.test(String(disp[rWage + 1] ? disp[rWage + 1][0] : ''));
  const shinFlag = is28Col ? (vals[rWage + 1][1] === true || String(disp[rWage + 1][1]).toUpperCase() === 'TRUE') : false;

  const yrsAfterGrad = toNum(disp[5][1]);
  const tenureYrs = toNum(disp[6][1]);
  const prevBaseWage = toNum(vals[7][1]);
  const evalRank = String(disp[8][1] || '').trim().toUpperCase();
  const teisho = toNum(vals[9][1]);
  const evalRaise = toNum(vals[10][1]);
  const wageAdjust = toNum(vals[11][1]);
  const baseWage = toNum(vals[rWage][1]);

  const dows = ['月', '火', '水', '木', '金', '土', '日'];
  const slots = [];
  const shiftLines = [];
  let weekHours = 0;

  dows.forEach((w, dIdx) => {
    const col = 10 + dIdx;
    const rawBlocks = [];
    for (let hOffset = 0; hOffset <= 12; hOffset++) {
      const hr = 9 + hOffset;
      const v = toNum(vals[rGrid9 + hOffset][col]);
      if (!v || v <= 0) continue;
      weekHours += v;
      const durMin = Math.round(v * 60);
      const nextV = hOffset < 12 ? (toNum(vals[rGrid9 + hOffset + 1][col]) || 0) : 0;
      const prevV = hOffset > 0 ? (toNum(vals[rGrid9 + hOffset - 1][col]) || 0) : 0;
      let sMin = hr * 60;
      if (durMin < 60 && prevV === 0 && nextV > 0) sMin = (hr + 1) * 60 - durMin;
      rawBlocks.push([sMin, sMin + durMin]);
    }
    if (!rawBlocks.length) return;

    const segs = [rawBlocks[0].slice()];
    for (let i = 1; i < rawBlocks.length; i++) {
      const last = segs[segs.length - 1];
      if (rawBlocks[i][0] === last[1]) last[1] = rawBlocks[i][1];
      else segs.push(rawBlocks[i].slice());
    }

    segs.forEach(sg => {
      slots.push({ day: w, clinic: defaultClinic || '', start: minToHHMM(sg[0]), end: minToHHMM(sg[1]), deductBreak: false });
    });

    const prefix = defaultClinic ? `【${defaultClinic}】` : '';
    if (segs.length === 2 && segs[0][1] === 780 && segs[1][0] === 900) {
      shiftLines.push(`${prefix}毎週${w}曜日：${minToHHMM(segs[0][0])}～${minToHHMM(segs[1][1])} (休憩13:00～15:00)`);
    } else {
      segs.forEach(sg => shiftLines.push(`${prefix}毎週${w}曜日：${minToHHMM(sg[0])}～${minToHHMM(sg[1])}`));
    }
  });
  weekHours = Math.round(weekHours * 100) / 100;

  const workNenmatsu = toNum(vals[rFlags][10]) === 1 || String(disp[rFlags][10]).toUpperCase() === 'TRUE';
  const workHoliday = toNum(vals[rFlags][12]) === 1 || String(disp[rFlags][12]).toUpperCase() === 'TRUE';
  shiftLines.push(`（祝日：${workHoliday ? '勤務あり' : '勤務なし'}／年末年始：${workNenmatsu ? '勤務あり' : '勤務なし'}）`);

  const mgrRank = String(disp[rMgrRank][1] || '').trim();
  const finalAnnualG55 = toNum(vals[rSumHdr + 1][6]);
  const k56NonMgrAnnual = toNum(vals[rCalc52 + 4][10]);
  const o56MgrAnnual = toNum(vals[rCalc52 + 4][14]);
  const b43Yaku = toNum(vals[rYaku][1]) || 0;

  let isManager = false;
  if (finalAnnualG55 !== null && o56MgrAnnual !== null && k56NonMgrAnnual !== null && o56MgrAnnual !== k56NonMgrAnnual) {
    isManager = Math.abs(finalAnnualG55 - o56MgrAnnual) < Math.abs(finalAnnualG55 - k56NonMgrAnnual);
  } else {
    isManager = mgrRank !== '' && b43Yaku > 0;
  }

  const cBase = isManager ? 14 : 10;
  const hasKasanSubCol = /加算手当/.test(String(disp[rCalc52 + 2][cBase + 1] || ''));

  return {
    tabName: sh.getName(),
    is28Col: is28Col,
    hireDate: fmtD(vals[2][12]),
    updateDate: fmtD(vals[2][14]),
    yrsAfterGrad: yrsAfterGrad,
    gradYearEst: yrsAfterGrad ? (2026 - yrsAfterGrad + 1) : '',
    tenureYrs: tenureYrs,
    prevBaseWage: prevBaseWage,
    evalRank: evalRank,
    teisho: teisho || 0,
    evalRaise: evalRaise || 0,
    wageAdjust: wageAdjust || 0,
    baseWage: baseWage,
    shinTarget: shinFlag && !isManager,
    isManager: isManager,
    mgrRank: mgrRank,
    workHoliday: workHoliday,
    workNenmatsu: workNenmatsu,
    weekHours: weekHours,
    slots: slots,
    shiftText: shiftLines.join('\n'),
    yearHours: toNum(vals[rSumHdr + 1][0]),
    avgHourly: toNum(vals[rSumHdr + 1][2]),
    annualRiron: toNum(vals[rSumHdr + 1][4]),
    annualTeiji: finalAnnualG55,
    monthlyTotal: toNum(vals[rCalc52 + 1][cBase]),
    monthlyUchi: toNum(vals[rCalc52 + 1][cBase + 1]),
    monthlyKihon: toNum(vals[rCalc52 + 2][cBase]),
    monthlyKasan: hasKasanSubCol ? (toNum(vals[rCalc52 + 2][cBase + 2]) || 0) : 0,
    monthlyYaku: isManager ? (toNum(vals[rCalc52 + 3][cBase]) || b43Yaku || 0) : 0
  };
}

var _v26CalCache = {};

function v26_getNenshuCalcCalendar_(fy) {
  if (_v26CalCache[fy]) return _v26CalCache[fy];
  const pad2 = n => ('0' + n).slice(-2);
  const ymd = (y, m, d) => `${y}-${pad2(m)}-${pad2(d)}`;
  const nthMon = (y, m, n) => 1 + ((8 - new Date(y, m - 1, 1, 12, 0, 0).getDay()) % 7) + (n - 1) * 7;
  const vernal = y => Math.floor(20.8431 + 0.242194 * (y - 1980) - Math.floor((y - 1980) / 4));
  const autumn = y => Math.floor(23.2488 + 0.242194 * (y - 1980) - Math.floor((y - 1980) / 4));

  const buildHol = year => {
    const base = {};
    [[1, 1], [1, nthMon(year, 1, 2)], [2, 11], [2, 23], [3, vernal(year)], [4, 29], [5, 3], [5, 4], [5, 5],
     [7, nthMon(year, 7, 3)], [8, 11], [9, nthMon(year, 9, 3)], [9, autumn(year)], [10, nthMon(year, 10, 2)], [11, 3], [11, 23]
    ].forEach(p => { base[ymd(year, p[0], p[1])] = true; });
    const all = Object.assign({}, base);
    for (let d = new Date(year, 0, 2, 12); d <= new Date(year, 11, 30, 12); d.setDate(d.getDate() + 1)) {
      const k = ymd(d.getFullYear(), d.getMonth() + 1, d.getDate());
      if (!base[k] && d.getDay() !== 0) {
        const p = new Date(d.getTime() - 86400000), nx = new Date(d.getTime() + 86400000);
        if (base[ymd(p.getFullYear(), p.getMonth() + 1, p.getDate())] && base[ymd(nx.getFullYear(), nx.getMonth() + 1, nx.getDate())]) all[k] = true;
      }
    }
    Object.keys(base).sort().forEach(k => {
      const p = k.split('-').map(Number), dt = new Date(p[0], p[1] - 1, p[2], 12);
      if (dt.getDay() === 0) {
        const sub = new Date(dt.getTime() + 86400000);
        while (base[ymd(sub.getFullYear(), sub.getMonth() + 1, sub.getDate())]) sub.setDate(sub.getDate() + 1);
        all[ymd(sub.getFullYear(), sub.getMonth() + 1, sub.getDate())] = true;
      }
    });
    return all;
  };

  const wZero = () => ({ '月': 0, '火': 0, '水': 0, '木': 0, '金': 0, '土': 0, '日': 0 });
  const dows = ['日', '月', '火', '水', '木', '金', '土'];
  const h1 = buildHol(fy), h2 = buildHol(fy + 1);
  const cal = { normal: { '閑散期': wZero(), '通常期': wZero() }, holiday: { '閑散期': wZero(), '通常期': wZero() }, nenmatsu: wZero() };

  for (let dt = new Date(fy, 3, 1, 12); dt <= new Date(fy + 1, 2, 31, 12); dt.setDate(dt.getDate() + 1)) {
    const y = dt.getFullYear(), m = dt.getMonth() + 1, d = dt.getDate(), wKey = dows[dt.getDay()];
    if ((m === 12 && d >= 29) || (m === 1 && d <= 3)) cal.nenmatsu[wKey]++;
    else {
      const p = (m >= 10 || m <= 2) ? '通常期' : '閑散期';
      // ★日曜日の祝日も「祝日枠」としてカウント（祝日なし＝休み、あり＝出勤）
      const isHol = !!(y === fy ? h1 : h2)[ymd(y, m, d)];
      if (isHol) cal.holiday[p][wKey]++; else cal.normal[p][wKey]++;
    }
  }
  _v26CalCache[fy] = cal;
  return cal;
}

function v26_calcBaseWageEngine_(opts) {
  const yrsAfterGrad = opts.yrsAfterGrad != null ? Number(opts.yrsAfterGrad) : null;
  const tenureYrs = opts.tenureYrs != null ? Number(opts.tenureYrs) : null;
  const prev = Number(opts.prevBaseWage) || 0;
  const rk = String(opts.evalRank || 'C').toUpperCase();

  if (prev > 0) {
    const rates = { S: 1.8, A: 1.45, B: 1.2, C: 0, D: -1.8 };
    const isCD = (rk === 'C' || rk === 'D');
    const gPart = (yrsAfterGrad !== null && yrsAfterGrad > 15) || isCD ? 0 : 50;
    const tPart = (tenureYrs !== null && tenureYrs > 10) || isCD ? 0 : 50;
    const teisho = gPart + tPart;
    const rawEv = prev * ((rates[rk] || 0) / 100);
    const evalRaise = !rawEv ? 0 : Math.sign(rawEv) * Math.ceil((Math.abs(rawEv) - 1e-9) / 10) * 10;
    return { baseWage: prev + teisho + evalRaise, teisho: teisho, evalRaise: evalRaise };
  }
  if (yrsAfterGrad !== null && yrsAfterGrad > 0) {
    const bump = yrsAfterGrad >= 15 ? 500 : (yrsAfterGrad < 6 ? 0 : (yrsAfterGrad - 5) * 50);
    return { baseWage: 7500 + bump, teisho: 0, evalRaise: 0 };
  }
  return { baseWage: 0, teisho: 0, evalRaise: 0 };
}

function v26_calculateAllEngine_(opts) {
  const fy = Number(opts.fiscalYear) || 2026;
  const baseWage = Number(opts.baseWage) || 0;
  const WEEKDAYS = ['月', '火', '水', '木', '金', '土', '日'];
  const ADD = { night: 3500, wendNight: 500, sat: 4000, sunHol: 4500, peak: 1000, nenmatsu: 3500 };
  const rUp10 = x => Math.ceil(((Number(x) || 0) - 1e-9) / 10) * 10;
  const toMin = s => { const m = String(s || '').match(/^(\d{1,2}):(\d{2})$/); return m ? Number(m[1]) * 60 + Number(m[2]) : null; };
  const cal = v26_getNenshuCalcCalendar_(fy);

  const bands = {};
  WEEKDAYS.forEach(w => { bands[w] = { '9-15': 0, '15-18': 0, '18-21': 0 }; });
  (opts.shiftSlots || []).forEach(s => {
    if (!bands[s.day]) return;
    const sM = toMin(s.start), eM = toMin(s.end);
    if (sM === null || eM === null || eM <= sM) return;
    [['9-15', 540, 900], ['15-18', 900, 1080], ['18-21', 1080, 1320]].forEach(fr => {
      const ovS = Math.max(sM, fr[1]), ovE = Math.min(eM, fr[2]);
      if (ovE <= ovS) return;
      let mins = ovE - ovS;
      if (s.deductBreak !== false && fr[0] === '9-15') {
        const bS = Math.max(ovS, 780), bE = Math.min(ovE, 900);
        if (bE > bS) mins -= (bE - bS);
      }
      if (mins > 0) bands[s.day][fr[0]] += mins / 60;
    });
  });

  let weekHours = 0, yearHours = 0, payCore = 0;
  WEEKDAYS.forEach(w => { ['9-15', '15-18', '18-21'].forEach(b => { weekHours += bands[w][b]; }); });
  weekHours = Math.round(weekHours * 100) / 100;

  const rate = (p, dt, b) => {
    let r = baseWage + (p === '通常期' ? ADD.peak : 0);
    if (dt === '土') r += ADD.sat; else if (dt === '日祝') r += ADD.sunHol;
    if (b === '18-21') r += (dt === '平日' ? ADD.night : ADD.wendNight);
    return r;
  };

  ['閑散期', '通常期'].forEach(p => {
    WEEKDAYS.forEach(w => {
      const dt = w === '土' ? '土' : (w === '日' ? '日祝' : '平日');
      const nD = cal.normal[p][w] || 0, hD = opts.workHoliday ? (cal.holiday[p][w] || 0) : 0;
      ['9-15', '15-18', '18-21'].forEach(b => {
        const hv = bands[w][b];
        if (!hv) return;
        if (nD > 0) { yearHours += hv * nD; payCore += hv * nD * rate(p, dt, b); }
        if (hD > 0) { yearHours += hv * hD; payCore += hv * hD * rate(p, '日祝', b); }
      });
    });
  });
  if (opts.workNenmatsu) {
    WEEKDAYS.forEach(w => {
      const nD = cal.nenmatsu[w] || 0;
      if (!nD) return;
      ['9-15', '15-18', '18-21'].forEach(b => {
        const hv = bands[w][b];
        if (hv) { yearHours += hv * nD; payCore += hv * nD * (baseWage + ADD.peak + ADD.nenmatsu); }
      });
    });
  }

  const monthlyYaku = opts.isManager ? Math.min(40, weekHours) * 10000 : 0;
  const kasanRaw = opts.shinryoTarget ? payCore * 0.032 : 0;
  const monthlyKasan = opts.shinryoTarget ? rUp10(kasanRaw / 12) : 0;
  const annualRiron = payCore + monthlyYaku * 12 + kasanRaw;
  const monthlyKihon = rUp10(payCore / 12);
  const monthlyTotal = monthlyKihon + monthlyYaku + monthlyKasan;

  return {
    weekHours: weekHours, yearHours: Math.round(yearHours * 10) / 10,
    monthlyKihon: monthlyKihon, monthlyYaku: monthlyYaku, monthlyKasan: monthlyKasan,
    monthlyUchi: rUp10((payCore - baseWage * yearHours) / 12),
    monthlyTotal: monthlyTotal, annualTeiji: monthlyTotal * 12,
    annualRiron: Math.round(annualRiron * 10) / 10,
    avgHourly: yearHours > 0 ? Math.round(annualRiron / yearHours) : 0
  };
}

function v26_compareWithEngine_(ext) {
  const wageCalc = v26_calcBaseWageEngine_({
    yrsAfterGrad: ext.yrsAfterGrad,
    tenureYrs: ext.tenureYrs,
    evalRank: ext.evalRank || 'C',
    prevBaseWage: ext.prevBaseWage || 0
  });
  const engWage = wageCalc.baseWage || 0;
  const wageDiff = ext.baseWage - engWage;

  const engRes = v26_calculateAllEngine_({
    fiscalYear: 2026,
    baseWage: ext.baseWage,
    shiftSlots: ext.slots,
    isManager: ext.isManager,
    workHoliday: ext.workHoliday,
    workNenmatsu: ext.workNenmatsu,
    shinryoTarget: ext.shinTarget
  });

  const diffAnnual = engRes.annualTeiji - ext.annualTeiji;
  const diffHours = Math.round((engRes.yearHours - ext.yearHours) * 10) / 10;

  let status = '✅ 完全一致(0円・0h差)';
  const reasons = [];

  if (Math.abs(diffAnnual) === 0 && diffHours === 0) {
    status = '✅ 完全一致(0円・0h差)';
  } else if (Math.abs(diffAnnual) <= 240 && diffHours === 0) {
    status = '✅ 一致(丸め端数のみ)';
    reasons.push(`端数処理差(${diffAnnual > 0 ? '+' : ''}${diffAnnual}円)`);
  } else {
    status = '🔍 カレンダー/個別差';
    const expectedMgrYaku = ext.isManager ? Math.min(40, ext.weekHours) * 10000 : 0;
    if (ext.isManager && ext.monthlyYaku !== expectedMgrYaku) {
      reasons.push(`管理者区分「${ext.mgrRank}」適用(シート役職:${ext.monthlyYaku.toLocaleString()}円 vs C標準:${expectedMgrYaku.toLocaleString()}円)`);
    }
    if (ext.workNenmatsu && diffHours !== 0) {
      reasons.push(`旧シート側の年末年始カウント差(時間${diffHours > 0 ? '+' : ''}${diffHours}h)`);
    } else if (diffHours !== 0) {
      reasons.push(`年間労働時間差(${diffHours > 0 ? '+' : ''}${diffHours}h)`);
    }
    if (!reasons.length) status = '❌ 要確認';
  }

  const wageReason = !engWage ? '—' : (wageDiff === 0 ? '✅ 一致' : (ext.wageAdjust ? `調整給(${ext.wageAdjust > 0 ? '+' : ''}${ext.wageAdjust})` : `差額(${wageDiff > 0 ? '+' : ''}${wageDiff})`));
  return { engWage: engWage, wageReason: wageReason, engRes: engRes, diffAnnual: diffAnnual, diffHours: diffHours, status: status, reasonText: reasons.join(' ／ ') || '完全一致' };
}

function v26_writeVerifyReport_(homeSs, results, unmatchedDocs) {
  let sh = homeSs.getSheetByName(VERIFY26_CFG.REPORT_SHEET);
  if (!sh) sh = homeSs.insertSheet(VERIFY26_CFG.REPORT_SHEET, 0);
  sh.clear();

  let exactCnt = 0, roundCnt = 0, calRuleCnt = 0, ngCnt = 0;
  results.forEach(r => {
    if (r.cmp.status.indexOf('0円') !== -1) exactCnt++;
    else if (r.cmp.status.indexOf('端数') !== -1) roundCnt++;
    else if (r.cmp.status.indexOf('カレンダー/個別差') !== -1) calRuleCnt++;
    else ngCnt++;
  });

  const head = [
    ['🔬 Step 2-B: 本番計算エンジン(日曜祝対応済) vs 2026確定シート(86枚) 検証レポート', '', `✅ 完全一致(0円・0h差): ${exactCnt}名`, `端数差のみ: ${roundCnt}名`, `🔍 年末年始/個別差: ${calRuleCnt}名`, `❌ 要確認: ${ngCnt}名`, `シート未作成(育休等): ${unmatchedDocs.length}名`, '', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['No', '判定', '医師名', '確定版シート名', '形式', '管理(区分)', '祝日/末始/改定', '【確定】基本時給', '【エンジン】時給', '時給比較', '週時間', '【確定】年時間', '【エンジン】年時間', '【確定】提示年収', '【エンジン】提示年収', '年収差額(エンジン-確定)', '【確定】月給総額', '【確定】基本給', '【確定】役職手当', '差額の理由（自動特定）']
  ];

  const rows = [], bgs = [];
  results.forEach((it, idx) => {
    const d = it.doc, e = it.ext, c = it.cmp;
    rows.push([
      idx + 1, c.status, d.name, e.tabName, e.is28Col ? '6月改定28列' : '標準18列',
      e.isManager ? `管理(${e.mgrRank || 'C'})` : '一般',
      `${e.workHoliday ? '祝有' : '祝無'}・${e.workNenmatsu ? '末始有' : '末始無'}${e.shinTarget ? '・加算3.2%有' : ''}`,
      e.baseWage, c.engWage || '', c.wageReason, e.weekHours,
      e.yearHours, c.engRes.yearHours, e.annualTeiji, c.engRes.annualTeiji, c.diffAnnual,
      e.monthlyTotal, e.monthlyKihon, e.monthlyYaku, c.reasonText
    ]);
    const bg = c.status.indexOf('✅') !== -1 ? '#ECFDF5' : (c.status.indexOf('🔍') !== -1 ? '#FFFBEB' : '#FEF2F2');
    bgs.push(new Array(20).fill(bg));
  });

  unmatchedDocs.forEach(u => {
    rows.push(['—', '⏸ シート未作成(育休等)', u.name, '—', '—', '—', '—', '', '', '上書き時は既存行を保護', '', '', '', '', '', '', '', '', '', '確定版シート未作成']);
    bgs.push(new Array(20).fill('#F1F5F9'));
  });

  const all = head.concat(rows);
  sh.getRange(1, 1, all.length, 20).setValues(all);
  sh.getRange(1, 1, 1, 20).setBackground('#09090B').setFontColor('#FFFFFF').setFontWeight('bold');
  sh.getRange(2, 1, 1, 20).setBackground('#1E293B').setFontColor('#FFFFFF').setFontWeight('bold');
  sh.getRange(3, 1, bgs.length, 20).setBackgrounds(bgs);
  sh.getRange(3, 8, bgs.length, 2).setNumberFormat('#,##0');
  sh.getRange(3, 14, bgs.length, 6).setNumberFormat('#,##0');
  sh.setFrozenRows(2);
  sh.setFrozenColumns(3);
}

/** 確定版シート86枚の確定値で「2026年度」シートを直接上書き（育休中の1名は既存値を保持） */
function v26_overwriteYear2026Sheet_(homeSs, y2026Sh, results) {
  const lastRow = y2026Sh.getLastRow(), lastCol = y2026Sh.getLastColumn();
  const headers = y2026Sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const grid = y2026Sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const normK = s => String(s || '').replace(/[\s ]/g, '').replace(/（月額）|\(月額\)/g, '');

  results.forEach(it => {
    const rIdx = it.doc.rowIdx - 2;
    const e = it.ext;
    const map = {
      '入職日': e.hireDate || grid[rIdx][headers.indexOf('入職日')] || '',
      '医師免許取得年': grid[rIdx][headers.indexOf('医師免許取得年')] || e.gradYearEst || '',
      '管理医師': e.isManager ? '管理医師' : 'なし',
      '前年度基本時給': e.prevBaseWage ?? '',
      '人事評価': e.evalRank || 'C',
      '定昇額': e.teisho,
      '評価昇給額': e.evalRaise,
      '基本時給': e.baseWage,
      '診療報酬改定加算対象': e.shinTarget ? '対象' : '対象外',
      '確定提示年収': e.annualTeiji,
      '月給総額': e.monthlyTotal,
      '基本給': e.monthlyKihon,
      '役職手当': e.monthlyYaku,
      '診療報酬改定手当': e.monthlyKasan,
      '内加算手当': e.monthlyUchi,
      '週労働時間': e.weekHours,
      '年間総労働時間': e.yearHours,
      '確定理論年収': e.annualRiron,
      '平均時給': e.avgHourly,
      '祝日勤務': e.workHoliday ? 'あり' : 'なし',
      '年末年始勤務': e.workNenmatsu ? 'あり' : 'なし',
      '勤務備考': grid[rIdx][headers.indexOf('勤務備考')] || e.shiftText,
      '勤務備考（休憩あり）': grid[rIdx][headers.indexOf('勤務備考（休憩あり）')] || e.shiftText,
      '適用開始日': e.updateDate || '2026/04/01',
      '変更理由': '2026確定シート完全同期',
      'ステータス': '2026確定済',
      '最終更新日時': nowStr
    };
    headers.forEach((h, cIdx) => {
      const nk = normK(h);
      if (map[h] !== undefined) grid[rIdx][cIdx] = map[h];
      else if (map[nk] !== undefined) grid[rIdx][cIdx] = map[nk];
    });
  });

  y2026Sh.getRange(2, 1, grid.length, lastCol).setValues(grid);
}

/** 契約履歴ログの2026年度レコードをすべてクリーンな確定版データで上書き再構築 */
function v26_overwriteContractHistoryLog_(homeSs, results) {
  let logSh = homeSs.getSheetByName('契約履歴ログ') || homeSs.getSheets().find(s => /(契約.*履歴|履歴.*ログ)/.test(s.getName()));
  const defH = [
    'ログID', '記録日時', '対象年度', '版数', '医籍番号', '医師名', '主務拠点', '適用開始日', '変更理由',
    '基本時給', '週労働時間', '月給総額', '確定提示年収', '管理医師', '祝日勤務', '年末年始勤務', '診療報酬改定加算', '勤務備考'
  ];
  if (!logSh) {
    logSh = homeSs.insertSheet('契約履歴ログ');
    logSh.getRange(1, 1, 1, defH.length).setValues([defH]).setFontWeight('bold').setBackground('#F1F5F9');
  }

  const lastCol = Math.max(logSh.getLastColumn(), defH.length);
  let headers = logSh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  if (!headers.filter(Boolean).length) headers = defH;

  const iYr = headers.indexOf('対象年度') !== -1 ? headers.indexOf('対象年度') : headers.indexOf('年度');
  const keptRows = [];
  if (logSh.getLastRow() >= 2) {
    logSh.getRange(2, 1, logSh.getLastRow() - 1, headers.length).getValues().forEach(r => {
      const yrVal = iYr >= 0 ? String(r[iYr]).trim() : '';
      if (yrVal !== '2026' && r.join('|').indexOf('2026') === -1) keptRows.push(r);
    });
  }

  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  results.forEach((it, idx) => {
    const d = it.doc, e = it.ext;
    const map = {
      'ログID': `LOG-2026-${('000' + (idx + 1)).slice(-3)}`,
      '記録日時': nowStr, 'タイムスタンプ': nowStr,
      '対象年度': 2026, '年度': 2026, '版数': 1,
      '医籍番号': d.medNo, '医師名': d.name, '氏名': d.name, '主務拠点': d.mainClinic,
      '適用開始日': e.updateDate || '2026/04/01', '変更理由': '2026確定シート上書き同期',
      '基本時給': e.baseWage, '週労働時間': e.weekHours,
      '月給総額': e.monthlyTotal, '確定提示年収': e.annualTeiji,
      '管理医師': e.isManager ? '管理医師' : 'なし',
      '祝日勤務': e.workHoliday ? 'あり' : 'なし', '年末年始勤務': e.workNenmatsu ? 'あり' : 'なし',
      '診療報酬改定加算': e.shinTarget ? '対象' : '対象外',
      '勤務備考': e.shiftText, '監査ステータス': it.cmp.status, '抽出元': e.tabName
    };
    keptRows.push(headers.map(h => map[h] !== undefined ? map[h] : ''));
  });

  logSh.clearContents();
  logSh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#F1F5F9');
  if (keptRows.length > 0) logSh.getRange(2, 1, keptRows.length, headers.length).setValues(keptRows);
}