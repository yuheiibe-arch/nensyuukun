/**
 * ============================================================================
 * 07B_MailDraftComposer.gs : 常勤（計算済のみ）・定期非常勤 文案＆確認URL生成
 * 対象システム             : 年収くん（2タップ契約確認フォーム＆動的署名連動）
 * 設計鉄則                 : 1ファイル250行以内（300行上限厳守）
 * ============================================================================
 */

function isNewHireForFiscalYear_(hireDateStr, fy) {
  const m = String(hireDateStr || '').trim().match(/^(\d{4})[\/\-](\d{1,2})/);
  if (!m) return false;
  const hy = Number(m[1]), hm = Number(m[2]);
  return (hm >= 4 ? hy : hy - 1) === Number(fy);
}

function formatConfirmBlockForEditor_(confirmCode) {
  return [
    '┏━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━┓',
    ' 【確認受付番号】' + confirmCode,
    ' ' + CONFIRM_BTN_PLACEHOLDER_,
    ' ※開いたページにご契約内容が表示され、【送信】を押すだけで完了します',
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
    ok: true,
    fiscalYear: fy,
    categoryKey: cat,
    appliedSenderName: senderProfile.displayInput,
    appliedCapsEmail: senderProfile.capsEmail,
    senderCapability: senderCap,
    confirmForm: {
      formReady: Boolean(formCfg.formReady),
      externalAccessible: formCfg.externalAccessible !== false,
      editUrl: formCfg.editUrl || ''
    },
    template: tpl,
    sourceSheetName: built.sourceSheetName,
    skippedUnconfirmed: built.skippedUnconfirmed || 0,
    skippedNewHire: built.skippedNewHire || 0,
    skippedUncalculated: built.skippedUncalculated || 0,
    rateSheetName: built.rateSheetName || '',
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

    const annualNum = Number(led['確定提示年収']);
    const monthlyNum = Number(led['月給総額']);
    const yakuNum = Number(led['役職手当']) || 0;
    const kasanNum = Number(led['診療報酬改定手当']) || 0;
    const tplHasKasanTag = /\$\{診療報酬改定手当\}/.test(tpl.bodyTpl);
    const rawKihon = (led['基本給（加算込）'] !== '' && led['基本給（加算込）'] !== undefined)
      ? Number(led['基本給（加算込）'])
      : (monthlyNum - yakuNum - kasanNum);
    const kihonForMail = tplHasKasanTag ? rawKihon : (monthlyNum - yakuNum);

    const shiftText = String(rec['勤務備考'] || led['勤務備考'] || '').trim();
    const fAnnual = fmtYen(annualNum), fMonthly = fmtYen(monthlyNum), fKihon = fmtYen(kihonForMail), fYaku = fmtYen(yakuNum), fKasan = fmtYen(kasanNum);

    const contractSummary = [
      '【対象】' + fy + '/04/01～',
      shiftText,
      '【ご提示年収】' + fAnnual + '（月給総額：' + fMonthly + '／基本給：' + fKihon + '／役職手当：' + fYaku + '）'
    ].join('\n');
    const linkInfo = buildDoctorConfirmLink_({ fy: fy, categoryKey: 'jokin', medNo: effLic, name: name, contractSummary: contractSummary });
    const confirmBlock = formatConfirmBlockForEditor_(linkInfo.confirmCode);

    const replaceAll = function(str) {
      return sanitizeLegacyJokinTemplate_(String(str || ''))
        .replace(/\$\{年度\}|\{年度\}/g, String(fy))
        .replace(/\$\{doctorName\}|\{氏名\}/g, name)
        .replace(/\$\{senderFullName\}/g, senderProfile.fullName)
        .replace(/\$\{senderCapsEmail\}/g, senderProfile.capsEmail)
        .replace(/\$\{senderName\}|\{担当者名\}/g, senderProfile.shortName)
        .replace(/\$\{location\}/g, shiftText)
        .replace(/\$\{年収\}/g, fAnnual)
        .replace(/\$\{月給総額\}/g, fMonthly)
        .replace(/\$\{基本給\}/g, fKihon)
        .replace(/\$\{役職手当\}/g, fYaku)
        .replace(/\$\{診療報酬改定手当\}/g, fKasan)
        .replace(/\$\{confirmBlock\}|\$\{confirmUrl\}/g, confirmBlock);
    };

    packages.push({
      id: `jokin_${fy}_${effLic || normN(name)}`,
      categoryKey: 'jokin',
      medNo: effLic,
      name: name,
      dept: rec['専門'] || '小児科',
      mainClinic: rec['主務拠点'] || led['主務拠点'] || '',
      to: toEmail,
      subject: replaceAll(tpl.subjectTpl),
      body: replaceAll(tpl.bodyTpl),
      confirmCode: linkInfo.confirmCode,
      confirmUrl: linkInfo.confirmUrl,
      sentInfo: existingLogs[effLic || normN(name)] || null,
      expectedFacts: {
        isJokin: true, ledgerMatched: true, medNo: effLic, masterEmail: toEmail,
        clinics: extractClinicsFromShiftText_(shiftText),
        figures: { '確定提示年収': fAnnual, '月給総額': fMonthly, '基本給': fKihon }
      }
    });
  });

  return {
    sourceSheetName: ext.rawSheetName || ext.sheetName,
    skippedUnconfirmed: ext.skippedUnconfirmed || 0,
    skippedNewHire: skippedNewHire,
    skippedUncalculated: skippedUncalculated,
    packages: packages
  };
}

function buildPartTimeMailPackages_(fy, cat, senderProfile, tpl, emailMap, clinicsBundle, existingLogs) {
  const cfg = getSystemConfig();
  const migId = (cfg['移行シート'] && cfg['移行シート'].id) || MAIL_EXT_IDS_.MIGRATION;
  const cands = SpreadsheetApp.openById(migId).getSheets().filter(s =>
    !s.isSheetHidden() && !/^[(\（]完了[)\）]/.test(s.getName()) &&
    s.getName().indexOf('非常勤') !== -1 && s.getName().indexOf('文案') === -1
  );
  if (!cands.length) throw new Error('移行シートに表示中の「定期非常勤」シートが見つかりません。');
  cands.sort((a, b) => ((b.getName().indexOf(String(fy)) !== -1 ? 1 : 0) - (a.getName().indexOf(String(fy)) !== -1 ? 1 : 0)) || b.getName().localeCompare(a.getName()));
  const ptSh = cands[0];

  const disp = ptSh.getDataRange().getDisplayValues();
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
  const contractPeriod = isKamiki ? `${fy}年4月1日～${fy}年9月30日` : `${fy}年10月1日～${fy + 1}年3月31日`;
  const wageTables = loadPartTimeWageTables_(fy, cat);
  const normN = s => String(s || '').normalize('NFKC').replace(/^[●★◎▼\s ]+/, '').replace(/[\s ]+/g, '');
  const packages = [];
  let skipped = 0, skippedNewHire = 0;

  for (let r = 1; r < disp.length; r++) {
    const row = disp[r], name = String(row[iName] || '').trim();
    if (!name || /^(医師名|氏名|★雛形)$/.test(name)) continue;
    if (iRetire >= 0 && String(row[iRetire] || '').trim() !== '') continue;
    if (iNoNeed >= 0 && /^(TRUE|○|1|済)$/i.test(String(row[iNoNeed] || '').trim())) continue;
    if (iHire >= 0 && isNewHireForFiscalYear_(row[iHire], fy)) { skippedNewHire++; continue; }

    const shiftRaw = String(row[iShift] || '').trim();
    if (!shiftRaw) { skipped++; continue; }
    if (iStatus >= 0) {
      if (String(row[iStatus] || '').trim() !== '確定') { skipped++; continue; }
    } else if (iMod >= 0 && iSend >= 0) {
      if (!/(修正済|完了|確定)/.test(String(row[iMod] || '').trim()) || (row[iSend] && String(row[iSend]).trim() !== '連絡許可')) { skipped++; continue; }
    }

    const lic = iMed >= 0 ? normalizeLicenseNo_(row[iMed]) : '';
    const mailHit = (lic && emailMap.byLic[lic]) || emailMap.byName[normN(name)] || null;
    const effLic = lic || (mailHit ? mailHit.medNo : '');
    const toEmail = mailHit ? mailHit.email : '';
    const dept = iDept >= 0 && row[iDept] ? String(row[iDept]).trim() : '小児科';
    const hasHol = iHol >= 0 ? /(有|あり|勤務あり|○|TRUE)/i.test(row[iHol]) : /祝日[：:\s]*勤務あり/.test(shiftRaw);
    const hasNen = iNen >= 0 ? /(有|あり|勤務あり|○|TRUE)/i.test(row[iNen]) : /年末年始[：:\s]*勤務あり/.test(shiftRaw);
    const isSpecialRate = (iRateType >= 0 ? String(row[iRateType] || '') : '').indexOf('特別') !== -1;

    const locRender = renderPartTimeLocationBlock_(shiftRaw, dept, hasHol, isSpecialRate, wageTables, clinicsBundle);
    const yearEndBlock = (!isKamiki) ? `【年末年始】\n${hasNen ? '勤務あり' : '勤務なし'}` : '';
    const contractSummary = `【対象期間】${contractPeriod}（${termName}）\n${shiftRaw}\n祝日：${hasHol ? '勤務あり' : '勤務なし'}` + (!isKamiki ? `／年末年始：${hasNen ? '勤務あり' : '勤務なし'}` : '');
    const linkInfo = buildDoctorConfirmLink_({ fy: fy, categoryKey: cat, medNo: effLic, name: name, contractSummary: contractSummary });
    const confirmBlock = formatConfirmBlockForEditor_(linkInfo.confirmCode);

    const replacePt = str => sanitizeLegacyJokinTemplate_(String(str || ''))
      .replace(/\$\{年度\}|\{年度\}/g, String(fy))
      .replace(/\$\{doctorName\}|\{氏名\}/g, name)
      .replace(/\$\{senderFullName\}/g, senderProfile.fullName)
      .replace(/\$\{senderCapsEmail\}/g, senderProfile.capsEmail)
      .replace(/\$\{senderName\}|\{担当者名\}/g, senderProfile.shortName)
      .replace(/\$\{contractPeriod\}/g, contractPeriod)
      .replace(/\$\{termName\}|\{期\}/g, termName)
      .replace(/\$\{holidayNote\}/g, hasHol ? '勤務あり' : '勤務なし')
      .replace(/\$\{yearEndBlock\}/g, yearEndBlock)
      .replace(/\$\{yearEndNote\}/g, hasNen ? '勤務あり' : '勤務なし')
      .replace(/【\$\{location\}（\$\{department\}）】|【\$\{location\}】|\$\{location\}/g, locRender.text)
      .replace(/\$\{department\}/g, dept)
      .replace(/\$\{confirmBlock\}|\$\{confirmUrl\}/g, confirmBlock)
      .replace(/\n{3,}/g, '\n\n');

    packages.push({
      id: `${cat}_${fy}_${effLic || normN(name)}`, categoryKey: cat, medNo: effLic, name: name, dept: dept,
      mainClinic: locRender.clinics[0] || '', to: toEmail, subject: replacePt(tpl.subjectTpl), body: replacePt(tpl.bodyTpl),
      confirmCode: linkInfo.confirmCode, confirmUrl: linkInfo.confirmUrl,
      sentInfo: existingLogs[effLic || normN(name)] || null,
      expectedFacts: { isJokin: false, ledgerMatched: !locRender.hasRateError && locRender.shiftCount > 0, hasRateError: locRender.hasRateError, medNo: effLic, masterEmail: toEmail, clinics: locRender.clinics, figures: {} }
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
      curP.shifts.push({ clinic: formalLoc, dayInfo: dayInfo, start: start, end: end, uniqueKey: `${normPtClinicKey_(formalLoc)}_${dayInfo}_${start}-${end}` });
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
    const head = `【${dispName}】` + (modeCat !== 'hol_sub' && s.dayInfo ? ` ${s.dayInfo}` : '') + `\n${s.start}-${s.end}`;
    if (!rateRow) { hasRateError = true; return head + `\n※エラー: 「${dispName}」の時給が見つかりません`; }
    const toM = t => Number(t.split(':')[0]) * 60 + Number(t.split(':')[1]), sm = toM(s.start), em = toM(s.end);
    const hrs = [Math.max(0, Math.min(em, 780) - Math.max(sm, 540)) / 60, Math.max(0, Math.min(em, 1080) - Math.max(sm, 900)) / 60, Math.max(0, Math.min(em, 1260) - Math.max(sm, 1080)) / 60];
    const rates = (modeCat === 'hol_sub' || modeCat === 'sun') ? rateRow.hol : (modeCat === 'sat' ? rateRow.sat : rateRow.wd), labels = ['09:00-13:00', '15:00-18:00', '18:00-21:00'];
    let dailyPay = 0; const details = [];
    rates.forEach((rt, i) => {
      if (hrs[i] <= 0) return;
      dailyPay += rt * hrs[i];
      if (rt > 0) { const ex = rt - baseHourly; details.push(`（時給${rt.toLocaleString('ja-JP')}円（${labels[i]}）／内訳：基本時給${baseHourly.toLocaleString('ja-JP')}円${ex > 0 ? '＋各種手当' + ex.toLocaleString('ja-JP') + '円' : ''}）`); }
      else { hasRateError = true; details.push(`（※${labels[i]}の時給未設定）`); }
    });
    return head + `\n日給：${Math.round(dailyPay).toLocaleString('ja-JP')}円\n` + details.join('\n');
  };
  const formatShiftsGroup = shifts => {
    const wd = shifts.filter(s => /[月火水木金]/.test(s.dayInfo)), sat = shifts.filter(s => /土/.test(s.dayInfo)), sun = shifts.filter(s => !/[月火水木金土]/.test(s.dayInfo)), chunks = [];
    if (wd.length) { chunks.push((hasHol ? '平日\n' : '') + wd.map(s => calcOneShift(s, 'wd')).join('\n\n')); if (hasHol) chunks.push('祝日については、祝日給与が適用になります。\n' + wd.map(s => calcOneShift(s, 'hol_sub')).join('\n')); }
    if (sat.length) chunks.push(sat.map(s => calcOneShift(s, 'sat')).join('\n\n'));
    if (sun.length) chunks.push(sun.map(s => calcOneShift(s, 'sun')).join('\n\n'));
    return chunks.join('\n\n');
  };
  const outBlocks = periods.map((p, idx) => {
    const str = p.periodStr ? `【${p.periodStr}】\n` : '';
    if (idx === 0) return str + formatShiftsGroup(p.shifts);
    const prevKeys = periods[idx - 1].shifts.map(x => x.uniqueKey), currKeys = p.shifts.map(x => x.uniqueKey);
    const removed = periods[idx - 1].shifts.filter(x => currKeys.indexOf(x.uniqueKey) === -1), added = p.shifts.filter(x => prevKeys.indexOf(x.uniqueKey) === -1), diffs = [];
    if (removed.length) diffs.push('※上記のご勤務から、以下の勤務が【終了】となります。\n' + removed.map(r => `・【${r.clinic}】 ${r.dayInfo} ${r.start}-${r.end}`).join('\n'));
    if (added.length) diffs.push('※上記のご勤務に加えて、以下の勤務が【追加】となります。\n' + formatShiftsGroup(added));
    return str + (diffs.length ? diffs.join('\n\n') : '※変更なし');
  });
  return { text: outBlocks.join('\n\n--------------------------------------------------\n\n'), clinics: clinics, hasRateError: hasRateError, shiftCount: shiftCount };
}