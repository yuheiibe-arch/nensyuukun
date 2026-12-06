/**
 * ============================================================================
 * 04_CalcEngine.gs : 常勤医師 年収・時給・役職手当・4パターン純粋計算エンジン
 * 対象システム     : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則         : 1ファイル300行以内 / サーバー・フロント共通の決定論的計算
 * ============================================================================
 */

const CALC_DEFAULTS = {
  FULL_WEEK_HOURS: 40,
  KANRI_HOURLY_RATE: 10000,
  KANRI_MAX_HOURS: 40,
  SHINRYO_RATE: 0.032,
  SHINRYO_START_YM: 2026 * 12 + 5, // 2026年6月（0-indexed月通し番号）
  SHINRYO_END_YM: 2028 * 12 + 4,   // 2028年5月
  EVAL_RATES: { S: 1.8, A: 1.45, B: 1.2, C: 0, D: -1.8 },
  ADDONS: { night: 3500, wendNight: 500, sat: 4000, sunHol: 4500, peak: 1000, nenmatsu: 3500 },
  PEAK_MONTHS: [10, 11, 12, 1, 2], // 通常期（5ヶ月）／その他4〜9・3月は閑散期（7ヶ月）
  WEEKDAYS: ['月', '火', '水', '木', '金', '土', '日'],
  HOURS: [9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21]
};

/** 2027年度（366日：2027/04/01〜2028/03/31）の確定カレンダー日数マスタ */
const CAL_2027 = {
  normal: {
    '閑散期': { '月': 26, '火': 29, '水': 29, '木': 30, '金': 31, '土': 30, '日': 30 },
    '通常期': { '月': 19, '火': 21, '水': 18, '木': 20, '金': 20, '土': 21, '日': 21 }
  },
  holiday: {
    '閑散期': { '月': 4, '火': 1, '水': 2, '木': 2, '金': 0, '土': 0, '日': 0 },
    '通常期': { '月': 2, '火': 1, '水': 2, '木': 0, '金': 1, '土': 0, '日': 0 }
  },
  nenmatsu: { '月': 1, '火': 0, '水': 1, '木': 1, '金': 1, '土': 1, '日': 1 }
};

/**
 * 基本時給（B0）および昇給内訳を算出する
 * @param {Object} p - { fiscalYear, gradYear, hireYearMonth, evalRank, prevBaseWage, baseWageOverride }
 */
function calculateBaseHourlyWage(p) {
  const fy = Number(p.fiscalYear) || 2027;
  const gradYear = Number(p.gradYear) || 0;
  const evalRank = String(p.evalRank || '').trim().toUpperCase();
  const prevBase = Number(p.prevBaseWage) || 0;
  const override = Number(p.baseWageOverride) || 0;

  const yearsAfterGrad = gradYear > 0 ? (fy - gradYear + 1) : null;
  let tenureLabel = null;
  let tenureNum = null;
  let isFirstYear = false;

  if (p.hireYearMonth) {
    const m = String(p.hireYearMonth).match(/^(\d{4})[\/\-](\d{1,2})/);
    if (m) {
      const hy = Number(m[1]);
      const hm = Number(m[2]);
      if (fy - hy === 0) {
        tenureLabel = '初年度';
        isFirstYear = true;
      } else {
        const fiscalHireYear = hm <= 3 ? hy - 1 : hy;
        const c = fy - fiscalHireYear + 1;
        if (c <= 1) {
          tenureLabel = '初年度';
          isFirstYear = true;
        } else {
          tenureLabel = `${c}年目`;
          tenureNum = c;
        }
      }
    }
  }

  let autoBase = null;
  let teisho = null;
  let evalRaise = null;

  if (isFirstYear && yearsAfterGrad !== null) {
    const bump = yearsAfterGrad >= 15 ? 500 : (yearsAfterGrad < 6 ? 0 : (yearsAfterGrad - 5) * 50);
    autoBase = 7500 + bump;
  } else if (!isFirstYear && prevBase > 0) {
    const isCD = (evalRank === 'C' || evalRank === 'D');
    const t1 = (yearsAfterGrad !== null && yearsAfterGrad > 15) || isCD ? 0 : 50;
    const t2 = (tenureNum !== null && tenureNum > 10) || isCD ? 0 : 50;
    teisho = t1 + t2;

    const ratePct = Object.prototype.hasOwnProperty.call(CALC_DEFAULTS.EVAL_RATES, evalRank)
      ? CALC_DEFAULTS.EVAL_RATES[evalRank]
      : 0;
    const rawEval = prevBase * (ratePct / 100);
    evalRaise = roundUp10Signed_(rawEval);
    autoBase = prevBase + teisho + evalRaise;
  }

  const finalBase = override > 0 ? override : autoBase;
  return {
    baseWage: finalBase,
    autoBaseWage: autoBase,
    isOverridden: override > 0,
    yearsAfterGrad: yearsAfterGrad,
    tenureLabel: tenureLabel,
    teisho: teisho,
    evalRaise: evalRaise
  };
}

/** 診療報酬改定加算の支給対象可否および期中切替アラートを判定 */
function evaluateShinryoEligibility(opts) {
  const o = opts || {};
  const fy = Number(o.fiscalYear) || 2027;
  const startStr = o.startDate || `${fy}-04-01`;
  const sm = parseYearMonthIndex_(startStr);
  const fyEndIndex = (fy + 1) * 12 + 2; // 翌年3月

  let stopIndex = Infinity;
  let stopReason = '';

  if (o.birthDate) {
    const bm = String(o.birthDate).match(/^(\d{4})[\/\-](\d{1,2})/);
    if (bm) {
      const age40Index = (Number(bm[1]) + 40) * 12 + (Number(bm[2]) - 1);
      if (age40Index < stopIndex) { stopIndex = age40Index; stopReason = '40歳到達'; }
    }
  }
  if (o.kanriAppointDate) {
    const km = parseYearMonthIndex_(o.kanriAppointDate);
    if (km < stopIndex) { stopIndex = km; stopReason = '管理医師就任'; }
  } else if (o.isManager) {
    stopIndex = -Infinity;
    stopReason = '管理医師';
  }
  if (CALC_DEFAULTS.SHINRYO_END_YM + 1 < stopIndex) {
    stopIndex = CALC_DEFAULTS.SHINRYO_END_YM + 1;
    stopReason = '制度終了（2028年6月以降）';
  }

  let blockedReason = '';
  if (sm < CALC_DEFAULTS.SHINRYO_START_YM) blockedReason = '制度開始前（2026年6月から）のため対象外';
  else if (sm >= stopIndex) blockedReason = `${stopReason}のため対象外`;

  const midChangeYm = (!blockedReason && stopIndex > sm && stopIndex <= fyEndIndex)
    ? `${Math.floor(stopIndex / 12)}年${(stopIndex % 12) + 1}月`
    : '';

  return {
    eligible: !blockedReason,
    blockedReason: blockedReason,
    midChangeYm: midChangeYm,
    midChangeReason: midChangeYm ? stopReason : ''
  };
}

/**
 * 常勤医師の年収・月給・4パターン・平均時給を一括算出するメイン関数
 * @param {Object} input - { baseWage, shiftSlots, isManager, kanriHoursOverride, workHoliday, workNenmatsu, shinryoTarget, shinryoFixedMonthly, addons }
 */
function calculateJokinAnnualCompensation(input) {
  const baseWage = Number(input.baseWage) || 0;
  const slots = Array.isArray(input.shiftSlots) ? input.shiftSlots : [];
  const addons = Object.assign({}, CALC_DEFAULTS.ADDONS, input.addons || {});
  const bandHrs = aggregateShiftBands_(slots);
  const weekHours = sumAllBandHours_(bandHrs);

  const runCase = (wh, wn) => calcSingleScenario_(baseWage, bandHrs, weekHours, input.isManager, input.kanriHoursOverride, wh, wn, input.shinryoTarget, input.shinryoFixedMonthly, addons);

  const current = runCase(!!input.workHoliday, !!input.workNenmatsu);
  const fourCases = {
    hol_nen: runCase(true, true),
    noHol_nen: runCase(false, true),
    hol_noNen: runCase(true, false),
    noHol_noNen: runCase(false, false)
  };

  return Object.assign({}, current, {
    weekHours: weekHours,
    bandHours: bandHrs,
    fourCases: fourCases
  });
}

/** 1つの祝日・年末年始条件における年間労働時間・月額・年収・平均時給を算出 */
function calcSingleScenario_(baseWage, bandHrs, weekHours, isManager, kanriHoursOverride, wh, wn, shinTarget, shinFixedM, addons) {
  const cal = getCalendarMaster_(2027);
  const periods = ['閑散期', '通常期'];
  const bands = ['9-15', '15-18', '18-21'];
  let yearHours = 0;
  let payCore = 0;
  const brk = { base: 0, peak: 0, sat: 0, sunHol: 0, night: 0, wendNight: 0, nenmatsu: 0 };

  periods.forEach(p => {
    CALC_DEFAULTS.WEEKDAYS.forEach(w => {
      const dt = w === '土' ? '土' : (w === '日' ? '日祝' : '平日');
      const nDays = cal.normal[p][w] || 0;
      const hDays = wh ? (cal.holiday[p][w] || 0) : 0;

      bands.forEach(b => {
        const hrs = (bandHrs[w] && bandHrs[w][b]) || 0;
        if (!hrs) return;
        if (nDays > 0) {
          const r = calcSlotRate_(baseWage, p, dt, b, addons);
          yearHours += hrs * nDays;
          payCore += hrs * nDays * r;
          accumulateBreakdown_(brk, hrs * nDays, baseWage, p, dt, b, addons);
        }
        if (hDays > 0) {
          const r = calcSlotRate_(baseWage, p, '日祝', b, addons);
          yearHours += hrs * hDays;
          payCore += hrs * hDays * r;
          accumulateBreakdown_(brk, hrs * hDays, baseWage, p, '日祝', b, addons);
        }
      });
    });
  });

  if (wn) {
    CALC_DEFAULTS.WEEKDAYS.forEach(w => {
      const nDays = cal.nenmatsu[w] || 0;
      if (!nDays) return;
      bands.forEach(b => {
        const hrs = (bandHrs[w] && bandHrs[w][b]) || 0;
        if (!hrs) return;
        const rateNen = baseWage + addons.peak + addons.nenmatsu;
        yearHours += hrs * nDays;
        payCore += hrs * nDays * rateNen;
        brk.base += hrs * nDays * baseWage;
        brk.peak += hrs * nDays * addons.peak;
        brk.nenmatsu += hrs * nDays * addons.nenmatsu;
      });
    });
  }

  // 管理医師の役職手当：週労働時間 × 1万円（上限40時間＝月額40万円）
  let monthlyYaku = 0;
  if (isManager) {
    const effKanriHrs = Math.min(CALC_DEFAULTS.KANRI_MAX_HOURS, Number(kanriHoursOverride) > 0 ? Number(kanriHoursOverride) : weekHours);
    monthlyYaku = effKanriHrs * CALC_DEFAULTS.KANRI_HOURLY_RATE;
  }
  const annualYaku = monthlyYaku * 12;

  // 診療報酬改定加算：理論年収・平均時給は丸めない生値、月給・確定提示年収は10円単位切り上げ月額
  let kasanRaw = 0;
  let monthlyKasan = 0;
  if (shinTarget) {
    if (Number(shinFixedM) > 0) {
      monthlyKasan = Number(shinFixedM);
      kasanRaw = monthlyKasan * 12;
    } else {
      kasanRaw = payCore * CALC_DEFAULTS.SHINRYO_RATE;
      monthlyKasan = roundUp10_(kasanRaw / 12);
    }
  }

  const annualRiron = payCore + annualYaku + kasanRaw;
  const monthlyKihon = roundUp10_((payCore + annualYaku) / 12 - monthlyYaku);
  const monthlyTotal = monthlyKihon + monthlyYaku + monthlyKasan;
  const annualTeiji = monthlyTotal * 12;
  const avgHourly = yearHours > 0 ? Math.round(annualRiron / yearHours) : 0;

  return {
    yearHours: Math.round(yearHours * 10) / 10,
    payCore: payCore,
    addYear: payCore - (baseWage * yearHours),
    monthlyKihon: monthlyKihon,
    monthlyYaku: monthlyYaku,
    monthlyKasan: monthlyKasan,
    monthlyTotal: monthlyTotal,
    annualTeiji: annualTeiji,
    annualRiron: annualRiron,
    avgHourly: avgHourly,
    breakdown: brk
  };
}

/** シフト枠配列 [{ day, start, end, deductBreak }] を曜日・時間帯（9-15 / 15-18 / 18-21）別に集計 */
function aggregateShiftBands_(slots) {
  const res = {};
  CALC_DEFAULTS.WEEKDAYS.forEach(w => { res[w] = { '9-15': 0, '15-18': 0, '18-21': 0 }; });

  slots.forEach(s => {
    const day = String(s.day || '').trim();
    if (!res[day]) return;
    const sMin = timeToMinutes_(s.start);
    const eMin = timeToMinutes_(s.end);
    if (sMin === null || eMin === null || eMin <= sMin) return;

    const deduct = (s.deductBreak !== undefined) ? !!s.deductBreak : true;
    const frames = [
      { key: '9-15', start: 9 * 60, end: 15 * 60 },
      { key: '15-18', start: 15 * 60, end: 18 * 60 },
      { key: '18-21', start: 18 * 60, end: 21 * 60 }
    ];

    frames.forEach(f => {
      const ovStart = Math.max(sMin, f.start);
      const ovEnd = Math.min(eMin, f.end);
      if (ovEnd <= ovStart) return;
      let mins = ovEnd - ovStart;
      if (deduct) {
        const bStart = Math.max(ovStart, 13 * 60);
        const bEnd = Math.min(ovEnd, 15 * 60);
        if (bEnd > bStart) mins -= (bEnd - bStart);
      }
      if (mins > 0) res[day][f.key] += mins / 60;
    });
  });
  return res;
}

function sumAllBandHours_(bandHrs) {
  let tot = 0;
  CALC_DEFAULTS.WEEKDAYS.forEach(w => {
    ['9-15', '15-18', '18-21'].forEach(b => { tot += (bandHrs[w][b] || 0); });
  });
  return Math.round(tot * 100) / 100;
}

function calcSlotRate_(baseWage, period, dayType, band, addons) {
  let r = baseWage + (period === '通常期' ? addons.peak : 0);
  if (dayType === '土') r += addons.sat;
  else if (dayType === '日祝') r += addons.sunHol;
  if (band === '18-21') r += (dayType === '平日' ? addons.night : addons.wendNight);
  return r;
}

function accumulateBreakdown_(brk, hrs, baseWage, period, dayType, band, addons) {
  brk.base += hrs * baseWage;
  if (period === '通常期') brk.peak += hrs * addons.peak;
  if (dayType === '土') brk.sat += hrs * addons.sat;
  else if (dayType === '日祝') brk.sunHol += hrs * addons.sunHol;
  if (band === '18-21') {
    if (dayType === '平日') brk.night += hrs * addons.night;
    else brk.wendNight += hrs * addons.wendNight;
  }
}

function getCalendarMaster_() {
  return CAL_2027;
}

function roundUp10_(x) {
  return Math.ceil(Number(x || 0) / 10) * 10;
}

function roundUp10Signed_(x) {
  const n = Number(x || 0);
  if (!n) return 0;
  return Math.sign(n) * Math.ceil(Math.abs(n) / 10) * 10;
}

function timeToMinutes_(tStr) {
  const m = String(tStr || '').trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return null;
  return Number(m[1]) * 60 + Number(m[2]);
}

function parseYearMonthIndex_(dateStr) {
  const m = String(dateStr || '').trim().match(/^(\d{4})[\/\-](\d{1,2})/);
  if (!m) return 0;
  return Number(m[1]) * 12 + (Number(m[2]) - 1);
}