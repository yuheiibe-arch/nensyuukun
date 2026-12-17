/**
 * ============================================================================
 * 07B_MailDraftComposer.gs : 動的契約期間（通年・退職日・期中変更）＆文案生成
 * 対象システム             : 年収くん（常勤・定期非常勤 契約連絡モジュール）
 * 設計鉄則                 : 1ファイル250行以内（300行上限厳守）
 * ============================================================================
 */

function isNewHireForFiscalYear_(hireDateStr, fy) {
  const m = String(hireDateStr || '').trim().match(/^(\d{4})[\/\-](\d{1,2})/);
  if (!m) return false;
  return (Number(m[2]) >= 4 ? Number(m[1]) : Number(m[1]) - 1) === Number(fy);
}

/** 日付文字列を yyyy/MM/dd に正規化 */
function normalizeYmdSlash_(rawVal) {
  if (!rawVal) return '';
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, 'Asia/Tokyo', 'yyyy/MM/dd');
  }
  const m = String(rawVal).normalize('NFKC').trim().match(/^(20\d{2})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  if (!m) return '';
  return m[1] + '/' + ('0' + m[2]).slice(-2) + '/' + ('0' + m[3]).slice(-2);
}

/**
 * 常勤の＜ご契約期間＞と＜ご契約シフト＞を動的に解決する
 * - 通常（通年）   : 2027/04/01～2028/03/31（シフト先頭に同じ期間行があれば重複除去）
 * - 期中変更あり   : 適用開始日反映、またはシフト内に2期間以上ある場合は「期中変更あり」明記
 * - 年度途中の退職 : 退職日が年度内に設定されていれば終了日を退職日に動的変更
 */
function resolveJokinPeriodAndShift_(fy, rec, led, rawShiftText) {
  const fyStart = `${fy}/04/01`;
  const fyEnd = `${fy + 1}/03/31`;
  let startStr = fyStart;
  let endStr = fyEnd;

  // 1. 期中変更の適用開始日チェック（台帳の適用開始日・期中変更ステータス）
  const ledStart = normalizeYmdSlash_(led && (led['適用開始日'] || led['変更適用開始日']));
  const isMidStatus = String((led && led['ステータス']) || '').indexOf('期中変更') !== -1;
  if (ledStart && ledStart > fyStart && ledStart <= fyEnd) {
    startStr = ledStart;
  }

  // 2. 退職日チェック（移行シートまたは台帳に年度内の退職日があれば終了日を上書き）
  const retireDate = normalizeYmdSlash_((rec && (rec['退職日'] || rec['契約終了日'])) || (led && (led['退職日'] || led['契約終了日'])));
  let hasMidRetire = false;
  if (retireDate && retireDate >= startStr && retireDate < fyEnd) {
    endStr = retireDate;
    hasMidRetire = true;
  }

  // 3. シフト文字列内の期間ヘッダー解析（複数期間＝期中変更シフトか、単一期間の重複行か）
  const shiftStr = String(rawShiftText || '').replace(/\r\n/g, '\n').trim();
  const periodLineRe = /(20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2})\s*[～~〜\-ー－]\s*(20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2})/g;
  const matches = [];
  let m;
  while ((m = periodLineRe.exec(shiftStr)) !== null) {
    const p1 = normalizeYmdSlash_(m[1]), p2 = normalizeYmdSlash_(m[2]);
    if (p1 && p2) matches.push({ start: p1, end: p2 });
  }

  let contractPeriod = `${startStr}～${endStr}`;
  let cleanedShift = shiftStr;

  if (matches.length >= 2) {
    // シフト内に前期・後期など複数期間がある期中変更ケース：全体期間を出し、シフト内の期間見出しは残す
    const firstStart = matches[0].start >= fyStart ? matches[0].start : startStr;
    const lastEnd = hasMidRetire ? endStr : (matches[matches.length - 1].end || endStr);
    contractPeriod = `${firstStart}～${lastEnd}（※期中変更あり：下記シフト参照）`;
  } else if (matches.length === 1) {
    // 単一期間がシフト1行目に書かれている場合：期間を採用した上でシフト欄からの重複表示を除去
    if (matches[0].start >= fyStart && matches[0].start <= fyEnd && !isMidStatus) {
      startStr = matches[0].start;
    }
    if (!hasMidRetire && matches[0].end >= startStr && matches[0].end <= fyEnd) {
      endStr = matches[0].end;
    }
    contractPeriod = `${startStr}～${endStr}`;
    cleanedShift = shiftStr.replace(/^\s*20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2}\s*[～~〜\-ー－]\s*20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2}\s*\n?/, '').trim();
  } else if (isMidStatus && startStr > fyStart) {
    contractPeriod = `${startStr}～${endStr}（期中変更適用）`;
  }

  return { contractPeriod: contractPeriod, shiftTextForMail: cleanedShift };
}

function formatConfirmBlockForEditor_(confirmCode) {
  return [
    '┏━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━┓',
    ' 【確認受付番号】' + confirmCode,
    ' ' + CONFIRM_BTN_PLACEHOLDER_,
    ' ※開いた公式フォーム内にご提示金額・契約詳細が表示され、【送信】のみで完了します',
    '┗━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━┛'
  ].join('\n');
}

function getContractMailBootstrap(fiscalYear, categoryKey, senderName, pinToken) {
  if (!isProtectedAccessAllowed_(pinToken)) throw new Error('保護タブのロックを解除してください。');
  const fy = Number(fiscalYear) || 2027;
  const cat = String(categoryKey || 'jokin').trim();
  const senderProfile = resolveLoginSenderProfile_(senderName);
  const senderCap = inspectSenderCapability_();
  const formCfg = getConfirmFormConfig_();

  const tpl = loadMailTemplateByKey_(cat);
  const emailMap = buildDoctorEmailLookupMap_();
  const clinicsBundle = getClinicsMasterBundle_();
  const existingLogs = loadMailLogsByFyAndCat_(fy, cat);

  const built = (cat === 'jokin')
    ? buildJokinMailPackages_(fy, senderProfile, tpl, emailMap, existingLogs)
    : buildPartTimeMailPackages_(fy, cat, senderProfile, tpl, emailMap, clinicsBundle, existingLogs);

  return JSON.parse(JSON.stringify({
    ok: true, fiscalYear: fy, categoryKey: cat,
    appliedSenderName: senderProfile.displayInput, appliedCapsEmail: senderProfile.capsEmail,
    senderCapability: senderCap,
    confirmForm: { formReady: Boolean(formCfg.formReady), externalAccessible: formCfg.externalAccessible !== false, editUrl: formCfg.editUrl || '' },
    template: tpl, sourceSheetName: built.sourceSheetName,
    skippedUnconfirmed: built.skippedUnconfirmed || 0, skippedNewHire: built.skippedNewHire || 0,
    skippedUncalculated: built.skippedUncalculated || 0, rateSheetName: built.rateSheetName || '',
    packages: built.packages
  }));
}

function buildJokinMailPackages_(fy, senderProfile, tpl, emailMap, existingLogs) {
  const ext = loadExternalBulkSource('migration', fy);
  if (!ext || !ext.ok) throw new Error((ext && ext.message) || '移行シートの常勤タブを読み込めませんでした。');

  const ledgerRows = loadYearContracts(fy);
  const ledgerByLic = {}, ledgerByName = {};
  const normN = s => String(s || '').normalize('NFKC').replace(/^[●★◎▼\s ]+/, '').replace(/[\s ]+/g, '');
  ledgerRows.forEach(function(r) {
    const lic = normalizeLicenseNo_(r['医籍番号']);
    if (lic) ledgerByLic[lic] = r;
    if (r['医師名']) ledgerByName[normN(r['医師名'])] = r;
  });

  const fmtYen = v => (v === '' || v === null || v === undefined || isNaN(Number(v))) ? '0円' : (Number(v).toLocaleString('ja-JP') + '円');
  let skippedNewHire = 0, skippedUncalculated = 0;
  const packages = [];

  ext.records.forEach(function(rec) {
    if (isNewHireForFiscalYear_(rec['入職日'], fy)) { skippedNewHire++; return; }
    const name = String(rec['医師名'] || '').trim();
    const lic = normalizeLicenseNo_(rec['医籍番号']);
    const mailHit = (lic && emailMap.byLic[lic]) || emailMap.byName[normN(name)] || null;
    const effLic = lic || (mailHit ? mailHit.medNo : '');
    const toEmail = mailHit ? mailHit.email : '';

    const led = (effLic && ledgerByLic[effLic]) || ledgerByName[normN(name)] || null;
    if (!led || !(Number(led['確定提示年収']) > 0)) { skippedUncalculated++; return; }

    const annualNum = Number(led['確定提示年収']), monthlyNum = Number(led['月給総額']), yakuNum = Number(led['役職手当']) || 0;
    const fAnnual = fmtYen(annualNum), fMonthly = fmtYen(monthlyNum), fKihon = fmtYen(monthlyNum - yakuNum), fYaku = fmtYen(yakuNum);

    const rawShift = String(rec['勤務備考'] || led['勤務備考'] || '').trim();
    const ps = resolveJokinPeriodAndShift_(fy, rec, led, rawShift);

    const contractSummaryForForm = [
      '＜ご契約期間＞ ' + ps.contractPeriod,
      '＜ご契約シフト＞',
      ps.shiftTextForMail,
      '',
      '＜ご年収・月額内訳＞',
      '・年収：' + fAnnual,
      ' └月給総額：' + fMonthly + '（基本給：' + fKihon + ' ／ 役職手当：' + fYaku + '）'
    ].join('\n');

    const linkInfo = buildDoctorConfirmLink_({ fy: fy, categoryKey: 'jokin', medNo: effLic, name: name, contractSummary: contractSummaryForForm });
    const confirmBlock = formatConfirmBlockForEditor_(linkInfo.confirmCode);

    const applyTokens = str => String(str || '')
      .replace(/\$\{年度\}|\{年度\}/g, String(fy))
      .replace(/\$\{contractPeriod\}/g, ps.contractPeriod)
      .replace(/\$\{doctorName\}|\{氏名\}/g, name)
      .replace(/\$\{senderFullName\}/g, senderProfile.fullName)
      .replace(/\$\{senderCapsEmail\}/g, senderProfile.capsEmail)
      .replace(/\$\{senderName\}|\{担当者名\}/g, senderProfile.shortName)
      .replace(/\$\{location\}/g, ps.shiftTextForMail)
      .replace(/\$\{confirmBlock\}|\$\{confirmUrl\}/g, confirmBlock);

    packages.push({
      id: `jokin_${fy}_${effLic || normN(name)}`, categoryKey: 'jokin', medNo: effLic, name: name,
      dept: rec['専門'] || '小児科', mainClinic: rec['主務拠点'] || led['主務拠点'] || '',
      to: toEmail,
      subject: sanitizeMailSubjectLine_(applyTokens(tpl.subjectTpl)),
      body: applyTokens(sanitizeMailBodyByCategory_(tpl.bodyTpl, 'jokin')),
      confirmCode: linkInfo.confirmCode, confirmUrl: linkInfo.confirmUrl,
      sentInfo: existingLogs[effLic || normN(name)] || null,
      expectedFacts: {
        isJokin: true, hideMoneyInMail: true, ledgerMatched: true, medNo: effLic, masterEmail: toEmail,
        clinics: extractClinicsFromShiftText_(ps.shiftTextForMail),
        formSummaryLabel: '期間 ' + ps.contractPeriod + ' ／ 年収 ' + fAnnual + '（フォーム格納済）', figures: {}
      }
    });
  });

  return { sourceSheetName: ext.rawSheetName || ext.sheetName, skippedUnconfirmed: ext.skippedUnconfirmed || 0, skippedNewHire: skippedNewHire, skippedUncalculated: skippedUncalculated, packages: packages };
}

function buildPartTimeMailPackages_(fy, cat, senderProfile, tpl, emailMap, clinicsBundle, existingLogs) {
  const cfg = getSystemConfig();
  const migId = (cfg['移行シート'] && cfg['移行シート'].id) || MAIL_EXT_IDS_.MIGRATION;
  const cands = SpreadsheetApp.openById(migId).getSheets().filter(s =>
    !s.isSheetHidden() && !/^[(\（]完了[)\）]/.test(s.getName()) && s.getName().indexOf('非常勤') !== -1 && s.getName().indexOf('文案') === -1
  );
  if (!cands.length) throw new Error('移行シートに表示中の「定期非常勤」シートが見つかりません。');
  cands.sort((a, b) => ((b.getName().indexOf(String(fy)) !== -1 ? 1 : 0) - (a.getName().indexOf(String(fy)) !== -1 ? 1 : 0)) || b.getName().localeCompare(a.getName()));
  const ptSh = cands[0], disp = ptSh.getDataRange().getDisplayValues();
  if (disp.length < 2) return { sourceSheetName: ptSh.getName(), skippedUnconfirmed: 0, skippedNewHire: 0, packages: [] };

  const h = disp[0].map(c => String(c || '').normalize('NFKC').replace(/[\s\r\n]+/g, ''));
  const findC = (re, ex) => h.findIndex(col => col && (!ex || !ex.test(col)) && re.test(col));
  const iMed = findC(/^医籍/), iName = findC(/^(医師名|氏名)$/), iDept = findC(/^(専門|診療科)/);
  const iHire = findC(/^入職日/), iHol = findC(/^祝日/), iNen = findC(/^年末年始/), iRateType = findC(/契約時給/);
  const iShift = findC(/提案シフト|勤務備考/, /休憩|記入例/);
  const iStatus = findC(/^ステータス$/), iMod = findC(/内容修正|対応状況/), iSend = findC(/送信連絡/), iNoNeed = findC(/対応不要/), iRetire = findC(/退職日/);
  if (iShift === -1 || iName === -1) throw new Error(`「${ptSh.getName()}」に医師名または提案シフト列が見つかりません。`);

  const isKamiki = (cat === 'pt_kamiki');
  const termName = isKamiki ? '上期' : '下期';
  const defStart = isKamiki ? `${fy}/04/01` : `${fy}/10/01`;
  const defEnd = isKamiki ? `${fy}/09/30` : `${fy + 1}/03/31`;
  const wageTables = loadPartTimeWageTables_(fy, cat);
  const normN = s => String(s || '').normalize('NFKC').replace(/^[●★◎▼\s ]+/, '').replace(/[\s ]+/g, '');
  const packages = [];
  let skipped = 0, skippedNewHire = 0;

  for (let r = 1; r < disp.length; r++) {
    const row = disp[r], name = String(row[iName] || '').trim();
    if (!name || /^(医師名|氏名|★雛形)$/.test(name)) continue;
    const retireYmd = iRetire >= 0 ? normalizeYmdSlash_(row[iRetire]) : '';
    // 期開始前にすでに退職済みの医師は除外、期途中の退職予定なら終了日に反映
    if (retireYmd && retireYmd < defStart) continue;
    if (iNoNeed >= 0 && /^(TRUE|○|1|済)$/i.test(String(row[iNoNeed] || '').trim())) continue;
    if (iHire >= 0 && isNewHireForFiscalYear_(row[iHire], fy)) { skippedNewHire++; continue; }

    const shiftRaw = String(row[iShift] || '').trim();
    if (!shiftRaw) { skipped++; continue; }
    if (iStatus >= 0) { if (String(row[iStatus] || '').trim() !== '確定') { skipped++; continue; } }
    else if (iMod >= 0 && iSend >= 0) { if (!/(修正済|完了|確定)/.test(String(row[iMod] || '').trim()) || (row[iSend] && String(row[iSend]).trim() !== '連絡許可')) { skipped++; continue; } }

    const lic = iMed >= 0 ? normalizeLicenseNo_(row[iMed]) : '';
    const mailHit = (lic && emailMap.byLic[lic]) || emailMap.byName[normN(name)] || null;
    const effLic = lic || (mailHit ? mailHit.medNo : ''), toEmail = mailHit ? mailHit.email : '';
    const dept = iDept >= 0 && row[iDept] ? String(row[iDept]).trim() : '小児科';
    const hasHol = iHol >= 0 ? /(有|あり|勤務あり|○|TRUE)/i.test(row[iHol]) : /祝日[：:\s]*勤務あり/.test(shiftRaw);
    const hasNen = iNen >= 0 ? /(有|あり|勤務あり|○|TRUE)/i.test(row[iNen]) : /年末年始[：:\s]*勤務あり/.test(shiftRaw);
    const isSpecialRate = (iRateType >= 0 ? String(row[iRateType] || '') : '').indexOf('特別') !== -1;

    const ptEnd = (retireYmd && retireYmd >= defStart && retireYmd < defEnd) ? retireYmd : defEnd;
    const locRender = renderPartTimeLocationBlock_(shiftRaw, dept, hasHol, isSpecialRate, wageTables, clinicsBundle);
    const contractPeriod = `${defStart}～${ptEnd}` + (locRender.periodCount >= 2 ? '（※期中変更あり：下記シフト参照）' : '');
    const yearEndBlock = (!isKamiki) ? `【年末年始勤務】${hasNen ? '勤務あり' : '勤務なし'}` : '';

    const contractSummaryForForm = [
      `＜ご契約期間＞ ${contractPeriod}（${termName}）`,
      locRender.fullTextWithPay,
      `【祝日】${hasHol ? '勤務あり' : '勤務なし'}` + (!isKamiki ? ` ／ 【年末年始】${hasNen ? '勤務あり' : '勤務なし'}` : '')
    ].join('\n\n');
    const linkInfo = buildDoctorConfirmLink_({ fy: fy, categoryKey: cat, medNo: effLic, name: name, contractSummary: contractSummaryForForm });
    const confirmBlock = formatConfirmBlockForEditor_(linkInfo.confirmCode);

    const applyPtTokens = str => String(str || '')
      .replace(/\$\{年度\}|\{年度\}/g, String(fy))
      .replace(/\$\{doctorName\}|\{氏名\}/g, name)
      .replace(/\$\{senderFullName\}/g, senderProfile.fullName)
      .replace(/\$\{senderCapsEmail\}/g, senderProfile.capsEmail)
      .replace(/\$\{senderName\}|\{担当者名\}/g, senderProfile.shortName)
      .replace(/\$\{contractPeriod\}/g, contractPeriod)
      .replace(/\$\{termName\}|\{期\}/g, termName)
      .replace(/\$\{holidayNote\}/g, hasHol ? '勤務あり' : '勤務なし')
      .replace(/\$\{yearEndBlock\}/g, yearEndBlock)
      .replace(/\$\{location\}/g, locRender.mailShiftOnlyText)
      .replace(/\$\{confirmBlock\}|\$\{confirmUrl\}/g, confirmBlock)
      .replace(/\n{3,}/g, '\n\n');

    packages.push({
      id: `${cat}_${fy}_${effLic || normN(name)}`, categoryKey: cat, medNo: effLic, name: name, dept: dept,
      mainClinic: locRender.clinics[0] || '', to: toEmail,
      subject: sanitizeMailSubjectLine_(applyPtTokens(tpl.subjectTpl)),
      body: applyPtTokens(sanitizeMailBodyByCategory_(tpl.bodyTpl, cat)),
      confirmCode: linkInfo.confirmCode, confirmUrl: linkInfo.confirmUrl,
      sentInfo: existingLogs[effLic || normN(name)] || null,
      expectedFacts: {
        isJokin: false, hideMoneyInMail: true, ledgerMatched: !locRender.hasRateError && locRender.shiftCount > 0,
        hasRateError: locRender.hasRateError, medNo: effLic, masterEmail: toEmail,
        clinics: locRender.clinics, formSummaryLabel: '期間 ' + contractPeriod + ' ／ 給与条件フォーム格納済', figures: {}
      }
    });
  }
  return { sourceSheetName: ptSh.getName(), skippedUnconfirmed: skipped, skippedNewHire: skippedNewHire, rateSheetName: wageTables.sheetName, packages: packages };
}

function extractClinicsFromShiftText_(txt) {
  const list = [], re = /【([^】]+)】/g;
  let m;
  while ((m = re.exec(String(txt || ''))) !== null) { const c = m[1].trim(); if (c && list.indexOf(c) === -1) list.push(c); }
  return list;
}

function renderPartTimeLocationBlock_(shiftRaw, dept, hasHol, isSpecialRate, wageTables, clinicsBundle) {
  const periods = [];
  let curP = { periodStr: '', shifts: [] };
  const pRe = /^\s*(20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2}\s*[～~〜\-ー]\s*20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2})/;
  const sRe = /【([^】]+)】\s*([^：:\s]+)?[：:\s]*(\d{1,2}:\d{2})\s*[～~〜\-ー]\s*(\d{1,2}:\d{2})/;
  String(shiftRaw || '').split(/\r?\n/).forEach(function(raw) {
    const line = raw.normalize('NFKC').replace(/[\(（]\s*休憩[^\)）]*[\)）]/g, '').trim();
    if (!line || line.indexOf('（祝日') === 0) return;
    const pm = line.match(pRe);
    if (pm) { if (curP.shifts.length || curP.periodStr) periods.push(curP); curP = { periodStr: pm[1].replace(/[~〜\-ー]/g, '～'), shifts: [] }; return; }
    const sm = line.match(sRe);
    if (sm) {
      const rawLoc = sm[1].trim(), baseKey = normPtClinicKey_(rawLoc);
      const formalLoc = (clinicsBundle.variationMap && clinicsBundle.variationMap[rawLoc]) || (clinicsBundle.byBaseMap && clinicsBundle.byBaseMap[baseKey] && clinicsBundle.byBaseMap[baseKey].base) || rawLoc;
      const dayInfo = String(sm[2] || '').trim(), start = ('0' + sm[3].split(':')[0]).slice(-2) + ':' + sm[3].split(':')[1], end = ('0' + sm[4].split(':')[0]).slice(-2) + ':' + sm[4].split(':')[1];
      curP.shifts.push({ clinic: formalLoc, dayInfo: dayInfo, start: start, end: end });
    }
  });
  if (curP.shifts.length || curP.periodStr) periods.push(curP);

  const clinics = [];
  let hasRateError = false, shiftCount = 0;
  const calcOneShift = function(s, modeCat) {
    shiftCount++;
    if (clinics.indexOf(s.clinic) === -1) clinics.push(s.clinic);
    const isPed = String(dept || '').indexOf('小児') !== -1, baseHourly = isPed ? 10000 : 9000;
    const pool = isSpecialRate && wageTables.previous.length ? wageTables.previous : wageTables.current, targetKey = normPtClinicKey_(s.clinic);
    let rateRow = pool.find(r => (r.normName === targetKey || r.normName.indexOf(targetKey) !== -1 || targetKey.indexOf(r.normName) !== -1) && (isPed ? (/小児/.test(r.dept + r.rawName) || !r.dept) : (/内科/.test(r.dept + r.rawName) || !/小児/.test(r.dept + r.rawName)))) || wageTables.current.find(r => r.normName === targetKey || r.normName.indexOf(targetKey) !== -1);
    const dispName = (!isPed && (s.clinic === '北葛西' || s.clinic === '亀有') && !/内科$/.test(s.clinic)) ? (s.clinic + '内科') : s.clinic;
    const head = `【${dispName}】` + (s.dayInfo ? ` ${s.dayInfo}` : '') + ` ${s.start}-${s.end}`;
    if (!rateRow) { hasRateError = true; return head + `（※時給表未一致）`; }
    const toM = t => Number(t.split(':')[0]) * 60 + Number(t.split(':')[1]), sm = toM(s.start), em = toM(s.end);
    const hrs = [Math.max(0, Math.min(em, 780) - Math.max(sm, 540)) / 60, Math.max(0, Math.min(em, 1080) - Math.max(sm, 900)) / 60, Math.max(0, Math.min(em, 1260) - Math.max(sm, 1080)) / 60];
    const rates = modeCat === 'sun' ? rateRow.hol : (modeCat === 'sat' ? rateRow.sat : rateRow.wd), labels = ['09-13', '15-18', '18-21'];
    let dailyPay = 0; const details = [];
    rates.forEach((rt, i) => {
      if (hrs[i] <= 0) return;
      dailyPay += rt * hrs[i];
      if (rt > 0) details.push(`${labels[i]}:${rt.toLocaleString('ja-JP')}円`); else hasRateError = true;
    });
    return head + `\n 日給：${Math.round(dailyPay).toLocaleString('ja-JP')}円（時給 ${details.join(' / ')}｜基本${baseHourly.toLocaleString('ja-JP')}円含）`;
  };

  // 単一期間なら＜ご契約期間＞と重複するため期間見出しを省略、期中変更（2期間以上）なら各期間見出しを表示
  const showPeriodHead = periods.length >= 2;
  const mailLines = periods.map(p => {
    const hd = (showPeriodHead && p.periodStr) ? `【${p.periodStr}】\n` : '';
    return hd + p.shifts.map(s => `【${s.clinic}】 ${s.dayInfo ? s.dayInfo + '：' : ''}${s.start}～${s.end}`).join('\n');
  }).join('\n\n');

  const formBlocks = periods.map(p => {
    const hd = p.periodStr ? `【${p.periodStr}】\n` : '';
    return hd + p.shifts.map(s => calcOneShift(s, /[月火水木金]/.test(s.dayInfo) ? 'wd' : (/土/.test(s.dayInfo) ? 'sat' : 'sun'))).join('\n');
  }).join('\n\n');

  return { mailShiftOnlyText: mailLines, fullTextWithPay: formBlocks, clinics: clinics, hasRateError: hasRateError, shiftCount: shiftCount, periodCount: periods.length };
}