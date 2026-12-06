/**
 * ============================================================================
 * 03_MasterService.gs : 医師マスタ検索・文字列正規化モジュール（分割スリム版）
 * 対象システム        : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則            : 1ファイル120行以内 / 拠点・シフト解析は 03B, 03C へ分離
 * ============================================================================
 */

var _masterCache = null;

/** 医師マスタから候補者を検索する */
function searchDoctorsFromMaster(opts) {
  const opt = opts || {};
  const q = normalizeSearchKey_(opt.query || '');
  const allowPedVac = !!opt.includePedVaccine;
  const allowInternal = !!opt.includeInternal;
  const limit = opt.limit || 25;

  const docs = loadDoctorMasterList_();
  const filtered = docs.filter(function(d) {
    const deptMatch = d.isPediatrics || (allowPedVac && d.isPedVaccine) || (allowInternal && d.isInternal);
    if (!deptMatch) return false;
    if (!q) return true;
    return d.searchHaystack.indexOf(q) !== -1;
  });

  filtered.sort(function(a, b) {
    if (a.isPediatrics !== b.isPediatrics) return a.isPediatrics ? -1 : 1;
    return a.name.localeCompare(b.name, 'ja');
  });
  return filtered.slice(0, limit);
}

/** 医師マスタ全件読込（姓・名・セイ・メイ個別保持） */
function loadDoctorMasterList_() {
  if (_masterCache) return _masterCache;
  const cfg = getSystemConfig();
  const mCfg = cfg['医師マスタ'];
  const masterId = (mCfg && mCfg.id) ? mCfg.id : '1-Ss0Zo1TZkl01d208_zVpG9DSLWOwLh7DntsvvK81Fc';
  const shName = (mCfg && mCfg.sheetName && mCfg.sheetName !== '-') ? mCfg.sheetName : '医師マスタ';
  const sh = SpreadsheetApp.openById(masterId).getSheetByName(shName);
  if (!sh || sh.getLastRow() < 2) return [];

  const vals = sh.getDataRange().getValues();
  const h = vals[0].map(function(c) { return String(c).trim(); });
  const col = function(k) { return h.indexOf(k); };
  const iFullName = col('姓名'), iKanaFull = col('セイメイ'), iLast = col('姓'), iFirst = col('名');
  const iKanaLast = col('セイ'), iKanaFirst = col('メイ'), iBirth = col('生年月日'), iMedNo = col('医籍登録番号');
  const iDept = col('診療科目'), iClinic = col('現在の主な勤務先名'), iWorkType = col('勤務形態'), iDocNo = col('医師No.');
  const iGrad = col('卒業年') !== -1 ? col('卒業年') : col('卒年');

  const list = [];
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    let lastName = iLast >= 0 ? String(row[iLast] || '').trim() : '';
    let firstName = iFirst >= 0 ? String(row[iFirst] || '').trim() : '';
    const fullRaw = iFullName >= 0 ? String(row[iFullName] || '').trim() : '';
    if (!lastName && !firstName && fullRaw) {
      const sp = fullRaw.split(/[\s ]+/);
      lastName = sp[0] || ''; firstName = sp.slice(1).join('') || '';
    }
    const name = (lastName && firstName) ? (lastName + ' ' + firstName) : (fullRaw || (lastName + firstName));
    if (!name) continue;

    let kanaLast = iKanaLast >= 0 ? String(row[iKanaLast] || '').trim() : '';
    let kanaFirst = iKanaFirst >= 0 ? String(row[iKanaFirst] || '').trim() : '';
    const kanaFullRaw = iKanaFull >= 0 ? String(row[iKanaFull] || '').trim() : '';
    if (!kanaLast && !kanaFirst && kanaFullRaw) {
      const ksp = kanaFullRaw.split(/[\s ]+/);
      kanaLast = ksp[0] || ''; kanaFirst = ksp.slice(1).join('') || '';
    }
    const kana = (kanaLast && kanaFirst) ? (kanaLast + ' ' + kanaFirst) : (kanaFullRaw || (kanaLast + kanaFirst));
    const deptRaw = String(row[iDept] || '').trim();
    const flags = classifyDepartments_(deptRaw);
    const medNo = String(row[iMedNo] || '').trim(), docNo = String(row[iDocNo] || '').trim();

    list.push({
      medNo: medNo, docNo: docNo, name: name, lastName: lastName, firstName: firstName,
      kana: kana, kanaLast: kanaLast, kanaFirst: kanaFirst,
      birthDate: (row[iBirth] instanceof Date && !isNaN(row[iBirth].getTime()))
        ? Utilities.formatDate(row[iBirth], 'Asia/Tokyo', 'yyyy/MM/dd') : String(row[iBirth] || '').trim(),
      gradYear: iGrad >= 0 ? (Number(row[iGrad]) || '') : '',
      deptRaw: deptRaw, isPediatrics: flags.isPediatrics, isPedVaccine: flags.isPedVaccine, isInternal: flags.isInternal,
      mainClinic: iClinic >= 0 ? String(row[iClinic] || '').trim() : '',
      workType: iWorkType >= 0 ? String(row[iWorkType] || '').trim() : '',
      searchHaystack: normalizeSearchKey_(name + ' ' + kana + ' ' + medNo + ' ' + docNo + ' ' + deptRaw)
    });
  }
  _masterCache = list;
  return list;
}

function classifyDepartments_(deptRaw) {
  const clean = String(deptRaw || '').replace(/[\(（]対象[：:][^\)）]*[\)）]/g, '');
  let isPediatrics = false, isPedVaccine = false, isInternal = false;
  clean.split(/[、,／/]+/).forEach(function(item) {
    if (item.indexOf('小児') !== -1 && item.indexOf('ワクチン') !== -1) isPedVaccine = true;
    else if (item.indexOf('小児') !== -1) isPediatrics = true;
    if (item.indexOf('内科') !== -1 && item.indexOf('ワクチン') === -1) isInternal = true;
  });
  return { isPediatrics: isPediatrics, isPedVaccine: isPedVaccine, isInternal: isInternal };
}

function normalizeSearchKey_(str) {
  return String(str || '').normalize('NFKC').toLowerCase()
    .replace(/[\u3041-\u3096]/g, function(ch) { return String.fromCharCode(ch.charCodeAt(0) + 0x60); })
    .replace(/[\s ・/／（）\(\)]+/g, '').trim();
}