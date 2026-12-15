/**
 * ============================================================================
 * 07A_MailMasterRepo.gs : 医師マスタ照会・除外アカウント動的署名解決・テンプレ管理
 * 対象システム          : 年収くん（常勤・定期非常勤 契約連絡モジュール）
 * 設計鉄則              : 1ファイル240行以内 / 担当者・署名ハードコード完全禁止
 * ============================================================================
 */

var MAIL_EXT_IDS_ = {
  DOCTOR_MASTER: '1-Ss0Zo1TZkl01d208_zVpG9DSLWOwLh7DntsvvK81Fc',
  MIGRATION:     '13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k',
  PT_RATE_BOOK:  '1eqejNaKWSuHVnRwxaGT-RHgOnlsHkcXYQ5J32B8T_XM',
  BASE_WAGE_SS:  '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs'
};

var CAPS_OFFICIAL_SIGNATURE_TPL_ = [
  '－－－－－－－－－－－－－－－－－－－－－－－－CAPS－■',
  'キャップスクリニック  ドクターサポート事務局',
  '${senderFullName}',
  'TEL：050-3187-6647',
  'Email：${senderCapsEmail}',
  '',
  '◇CAPS株式会社：https://caps365.jp/',
  '◇医療社団法人ナイズ：https://www.mnys.jp/?caps365-top-bnr',
  '住所：東京都港区六本木7-18-18住友不動産六本木通ビル 2F',
  'TEL：03-6804-5006 FAX：03-6404-5900',
  '■－CAPS－－－－－－－－－－－－－－－－－－－－－－－■'
].join('\n');

function normalizeLicenseNo_(val) {
  const half = String(val === null || val === undefined ? '' : val)
    .normalize('NFKC')
    .replace(/\.0+$/, '')
    .replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0))
    .replace(/[^0-9]/g, '')
    .trim();
  return half.replace(/^0+/, '') || half;
}

/**
 * ログイン中のアカウントで『除外アカウント』シート（A列:アドレス, B列:表示名）を照会し、
 * ・文中の名乗り（shortName: スペース前の姓）
 * ・署名の氏名（fullName: B列の表示名全文）
 * ・署名のEmail（capsEmail: A列の@前 + @caps365.jp）
 * をハードコードなしで動的に解決する
 */
function resolveLoginSenderProfile_(optOverrideInput) {
  let loginEmail = '';
  try {
    loginEmail = String(Session.getActiveUser().getEmail() || '').normalize('NFKC').trim().toLowerCase();
  } catch (e) {}

  let matchedAddr = loginEmail;
  let sheetDisplayName = '';

  if (loginEmail) {
    try {
      const sh = getHomeSpreadsheet().getSheetByName(APP_CONST.SHEETS.EXEMPT);
      if (sh && sh.getLastRow() >= 1) {
        const maxCol = Math.min(3, Math.max(2, sh.getLastColumn()));
        const rows = sh.getRange(1, 1, sh.getLastRow(), maxCol).getDisplayValues();
        for (let i = 0; i < rows.length; i++) {
          const addrA = String(rows[i][0] || '').normalize('NFKC').trim().toLowerCase();
          if (!addrA) continue;
          const localA = addrA.split('@')[0];
          const localLogin = loginEmail.split('@')[0];
          if (addrA !== loginEmail && localA !== localLogin) continue;

          const rawFlag = rows[i].length >= 3 ? String(rows[i][2] || '').normalize('NFKC').trim().toUpperCase() : '';
          if (rawFlag === 'FALSE' || rawFlag === '0' || rawFlag === '無効' || rawFlag === '×') continue;

          matchedAddr = addrA;
          sheetDisplayName = String(rows[i][1] || '').trim();
          break;
        }
      }
    } catch (e) {}
  }

  const localPart = (matchedAddr && matchedAddr.indexOf('@') !== -1)
    ? matchedAddr.split('@')[0]
    : (matchedAddr || 'doctor-support');
  const capsEmail = localPart + '@caps365.jp';

  const rawName = String(optOverrideInput || '').trim() || sheetDisplayName || '担当者';
  // スペース（半角・全角）があれば前を文中の姓、全体を署名フルネームとする
  const nameTokens = rawName.split(/[\s ]+/).filter(Boolean);
  const shortName = nameTokens.length > 0 ? nameTokens[0] : rawName;
  const fullName = nameTokens.length >= 2 ? nameTokens.join(' ') : rawName;

  return {
    loginEmail: loginEmail,
    localPart: localPart,
    capsEmail: capsEmail,
    shortName: shortName,
    fullName: fullName,
    displayInput: rawName
  };
}

/** 旧文面の不要文言除去・署名および確認ボタン案内の整備 */
function sanitizeLegacyJokinTemplate_(rawBody) {
  if (!rawBody) return '';
  let txt = String(rawBody)
    .replace(/\r\n/g, '\n')
    .split('\n')
    .filter(line => !/評価結果は5月給与より反映/.test(line))
    .join('\n')
    .replace(/(＜対象＞\s*\n)\s*202\d\/04\/01\s*[～~〜]/g, '$1${年度}/04/01～');

  // 旧「ご返信を〜」のまま確認ブロックが無い場合は2タップ確認ブロックへ自動アップグレード
  if (!/\$\{confirmBlock\}|\$\{confirmUrl\}/.test(txt)) {
    txt = txt
      .replace(/内容ご確認いただき、お手数ですがご返信をいただきますようお願い致します。/g,
        '下記ボタン（公式確認フォーム）よりご契約内容をご確認のうえ、【送信】を押して完了していただきますようお願い致します。\n\n${confirmBlock}')
      .replace(/内容確認後のご返信をいただき次第/g, '上記フォームでのご確認完了後');
  }

  // 公式署名がまだ入っていない場合は末尾の単一行署名を公式署名ブロックへ置換または追記
  if (txt.indexOf('CAPS－■') === -1) {
    txt = txt.replace(/\n*ドクターサポート部[\s ]*(\$\{senderName\}|\{担当者名\})\s*$/, '');
    txt = txt.trim() + '\n\n' + CAPS_OFFICIAL_SIGNATURE_TPL_;
  }
  return txt.replace(/\n{3,}/g, '\n\n');
}

function buildDoctorEmailLookupMap_() {
  const cfg = getSystemConfig();
  const ssId = (cfg['医師マスタ'] && cfg['医師マスタ'].id) || MAIL_EXT_IDS_.DOCTOR_MASTER;
  const ss = SpreadsheetApp.openById(ssId);
  const byLic = {}, byName = {};
  const normH = s => String(s || '').normalize('NFKC').replace(/[\r\n\s]+/g, '').trim();
  const normN = s => String(s || '').normalize('NFKC').replace(/[\s ]+/g, '').trim();

  ss.getSheets().forEach(function(sh) {
    if (sh.getLastRow() < 2 || sh.getLastColumn() < 2) return;
    const vals = sh.getDataRange().getDisplayValues();
    let hRow = -1, licCols = [], mailCol = -1, fullCol = -1, lastCol = -1, firstCol = -1;

    for (let r = 0; r < Math.min(8, vals.length); r++) {
      const rn = vals[r].map(normH);
      const hits = [];
      rn.forEach((h, idx) => { if (h === '医籍登録番号' || h === '医籍番号' || h.indexOf('医籍') !== -1) hits.push(idx); });
      if (hits.length) {
        hRow = r; licCols = hits;
        fullCol = rn.findIndex(h => h === '姓名' || h === '氏名' || h === '医師名');
        lastCol = rn.findIndex(h => h === '姓');
        firstCol = rn.findIndex(h => h === '名');
        mailCol = rn.findIndex(h => (h === 'メールアドレス' || /メール|email/i.test(h)) && !/予備|旧/.test(h));
        break;
      }
    }
    if (hRow < 0 || mailCol < 0) return;

    for (let r = hRow + 1; r < vals.length; r++) {
      const row = vals[r];
      const email = String(row[mailCol] || '').normalize('NFKC').trim();
      const name = fullCol >= 0
        ? String(row[fullCol] || '').trim()
        : [lastCol >= 0 ? row[lastCol] : '', firstCol >= 0 ? row[firstCol] : ''].map(x => String(x || '').trim()).filter(Boolean).join(' ');
      if (!email) continue;
      licCols.forEach(function(cIdx) {
        const lic = normalizeLicenseNo_(row[cIdx]);
        if (lic && !byLic[lic]) byLic[lic] = { medNo: lic, email: email, masterName: name };
      });
      if (name && !byName[normN(name)]) byName[normN(name)] = { medNo: licCols.length ? normalizeLicenseNo_(row[licCols[0]]) : '', email: email, masterName: name };
    }
  });
  return { byLic: byLic, byName: byName };
}

function inspectSenderCapability_() {
  let relayUrl = '';
  try {
    const cfg = getSystemConfig();
    if (cfg['URL_CAPSメール送信API']) relayUrl = cfg['URL_CAPSメール送信API'].value;
  } catch (e) {}
  const relaySecret = String(PropertiesService.getScriptProperties().getProperty('CAPS_MAIL_RELAY_SECRET') || '').trim();
  const relayReady = Boolean(relayUrl && relaySecret.length >= 16);

  let aliases = [], activeEmail = '';
  try { activeEmail = String(Session.getActiveUser().getEmail() || '').trim(); } catch (e) {}
  try { aliases = GmailApp.getAliases() || []; } catch (e) {}
  const targetAddr = APP_CONST.SUPPORT_EMAIL;
  const aliasReady = aliases.some(a => String(a || '').trim().toLowerCase() === targetAddr.toLowerCase()) ||
                     activeEmail.toLowerCase() === targetAddr.toLowerCase();
  const profile = resolveLoginSenderProfile_('');

  return {
    supportEmail: targetAddr,
    operatorEmail: activeEmail,
    detectedSenderName: profile.displayInput,
    detectedCapsEmail: profile.capsEmail,
    relayReady: relayReady,
    relayUrl: relayUrl,
    aliasReady: aliasReady,
    canSendAsSupport: relayReady || aliasReady
  };
}

function ensureMailTemplatesSheet_(ssOpt) {
  const ss = ssOpt || getHomeSpreadsheet();
  let sh = ss.getSheetByName(APP_CONST.SHEETS.MAIL_TPL);
  if (sh && sh.getLastRow() >= 2) return sh;
  if (!sh) sh = ss.insertSheet(APP_CONST.SHEETS.MAIL_TPL);

  const defJokin = [
    '${doctorName}先生', '',
    'お疲れ様です。',
    'ドクターサポート部 ${senderName}です。', '',
    'ご連絡させていただいておりました来期ご契約シフトに関し、',
    '全体調整のうえ確定いたしましたためご連絡いたします。', '',
    '＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝',
    '＜対象＞',
    '${年度}/04/01～', '',
    '＜ご契約内容＞',
    '▶契約シフト',
    '${location}', '',
    '▶ご年収',
    ' ・年収： ${年収}',
    '  └月給総額： ${月給総額}',
    '  （内訳）',
    '   ・基本給： ${基本給}',
    '   ・役職手当： ${役職手当}',
    '＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝', '',
    '下記ボタン（キャップス公式確認フォーム）を開いてご契約内容をご確認のうえ、',
    '画面下の【送信】ボタンを押して完了していただきますようお願い致します（ログイン不要・2タップで完了します）。', '',
    '${confirmBlock}', '',
    'ご確認の完了後、順次契約締結やドクターサイトへのシフト反映を進めさせていただきます。',
    '各種お待たせしてしまうご状況にて申し訳ありませんが、何卒ご理解いただきますようお願い申し上げます。', '',
    '以上、ご確認のほどよろしくお願いいたします。', '',
    CAPS_OFFICIAL_SIGNATURE_TPL_
  ].join('\n');

  const defPtBase = [
    '${doctorName}先生', '',
    'お疲れ様です。',
    'ドクターサポート部 ${senderName}です。', '',
    '${contractPeriod}（${termName}）のご契約条件につきまして、下記の通りご案内申し上げます。', '',
    '■ ご勤務シフト・給与条件',
    '${location}', '',
    '【祝日勤務】${holidayNote}',
    '${yearEndBlock}', '',
    '下記ボタン（キャップス公式確認フォーム）を開いてご契約内容をご確認のうえ、',
    '画面下の【送信】ボタンを押して完了していただきますようお願い致します（Googleログイン不要・Yahoo!メール等の方もそのまま開けます）。', '',
    '${confirmBlock}', '',
    '以上、ご確認のほどよろしくお願いいたします。', '',
    CAPS_OFFICIAL_SIGNATURE_TPL_
  ].join('\n');

  const rows = [
    ['種別キー', '件名テンプレート', '本文テンプレート', '利用可能タグ・備考'],
    ['jokin', '【キャップスクリニック】${年度}年度 雇用契約条件のご提示について', defJokin, '${doctorName} ${senderName} ${senderFullName} ${senderCapsEmail} ${年度} ${location} ${年収} ${月給総額} ${基本給} ${役職手当} ${confirmBlock}'],
    ['pt_kamiki', '【キャップスクリニック】${年度}年度上期（4月〜9月）雇用契約条件のご提示について', defPtBase, '${doctorName} ${senderName} ${senderFullName} ${senderCapsEmail} ${contractPeriod} ${termName} ${location} ${holidayNote} ${confirmBlock}'],
    ['pt_shimoki', '【キャップスクリニック】${年度}年度下期（10月〜3月）雇用契約条件のご提示について', defPtBase, '${doctorName} ${senderName} ${senderFullName} ${senderCapsEmail} ${contractPeriod} ${termName} ${location} ${holidayNote} ${yearEndBlock} ${confirmBlock}']
  ];
  sh.getRange(1, 1, rows.length, 4).setValues(rows);
  styleHeaderRow_(sh, 4);
  applyStandardLeftFormat(sh);
  return sh;
}

function loadMailTemplateByKey_(categoryKey) {
  const sh = ensureMailTemplatesSheet_();
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  let hitIdx = rows.findIndex(r => String(r[0]).trim() === categoryKey);
  if (hitIdx < 0) hitIdx = 0;
  const subj = String(rows[hitIdx][1] || '').trim();
  let body = String(rows[hitIdx][2] || '');

  const cleaned = sanitizeLegacyJokinTemplate_(body);
  if (cleaned !== body) {
    body = cleaned;
    sh.getRange(hitIdx + 2, 3).setValue(body);
  }
  return { key: categoryKey, subjectTpl: subj, bodyTpl: body };
}

function saveContractMailTemplate(categoryKey, subjectTpl, bodyTpl, pinToken) {
  if (!isProtectedAccessAllowed_(pinToken)) throw new Error('権限がありません。ロックを解除してください。');
  const sh = ensureMailTemplatesSheet_();
  const cleanBody = sanitizeLegacyJokinTemplate_(bodyTpl);
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === categoryKey) {
      sh.getRange(i + 2, 2, 1, 2).setValues([[String(subjectTpl || '').trim(), cleanBody]]);
      return { ok: true };
    }
  }
  sh.appendRow([categoryKey, String(subjectTpl || '').trim(), cleanBody, '']);
  return { ok: true };
}

function loadPartTimeWageTables_(targetFy, termKey) {
  const cfg = getSystemConfig();
  const rateId = (cfg['非常勤時給表'] && cfg['非常勤時給表'].id) || MAIL_EXT_IDS_.PT_RATE_BOOK;
  const termWord = termKey === 'pt_shimoki' ? '下期' : '上期';
  const parseSheetToMap = function(sh) {
    const map = [];
    if (!sh || sh.getLastRow() < 2) return map;
    const vals = sh.getDataRange().getValues();
    const h = vals[0].map(c => String(c || '').normalize('NFKC').replace(/\s+/g, ''));
    const hasExplicitCols = h.some(c => /平日/.test(c));
    const findC = re => h.findIndex(c => re.test(c));
    const iName = findC(/拠点|正規/) !== -1 ? findC(/拠点|正規/) : 1;
    const iDept = findC(/科目|診療科/) !== -1 ? findC(/科目|診療科/) : 2;
    const iWd = hasExplicitCols ? [findC(/平日.*午前/), findC(/平日.*午後/), findC(/平日.*夜間/)] : [3, 4, 5];
    const hasSat = h.some(c => /土曜/.test(c));
    const iSat = hasSat ? [findC(/土曜.*午前/), findC(/土曜.*午後/), findC(/土曜.*夜間/)] : (hasExplicitCols ? [findC(/日祝.*午前/), findC(/日祝.*午後/), findC(/日祝.*夜間/)] : [6, 7, 8]);
    const iHol = hasExplicitCols ? [findC(/(日祝|休日).*午前/), findC(/(日祝|休日).*午後/), findC(/(日祝|休日).*夜間/)] : (sh.getName().indexOf('2025') !== -1 ? [12, 13, 14] : [6, 7, 8]);
    for (let r = 1; r < vals.length; r++) {
      const row = vals[r], baseRaw = String(row[iName] || '').trim();
      if (!baseRaw || /拠点名|正規記載/.test(baseRaw)) continue;
      map.push({
        rawName: baseRaw, normName: normPtClinicKey_(baseRaw), dept: String(row[iDept] || '').trim(),
        wd: iWd.map(idx => idx >= 0 ? (Number(row[idx]) || 0) : 0),
        sat: iSat.map(idx => idx >= 0 ? (Number(row[idx]) || 0) : 0),
        hol: iHol.map(idx => idx >= 0 ? (Number(row[idx]) || 0) : 0)
      });
    }
    return map;
  };
  let curList = [], prevList = [], curSheetName = '';
  try {
    const ss = SpreadsheetApp.openById(rateId), sheets = ss.getSheets();
    const curSh = sheets.find(s => s.getName().indexOf(String(targetFy)) !== -1 && s.getName().indexOf(termWord) !== -1) ||
                  sheets.find(s => s.getName().indexOf(String(targetFy)) !== -1) ||
                  sheets.filter(s => /20\d{2}年度/.test(s.getName())).sort((a, b) => b.getName().localeCompare(a.getName()))[0];
    if (curSh) { curSheetName = curSh.getName(); curList = parseSheetToMap(curSh); }
    const prevSh = ss.getSheetByName('2025年度（年間）') || sheets.find(s => s.getName().indexOf('2025') !== -1);
    if (prevSh) prevList = parseSheetToMap(prevSh);
  } catch (e) {}
  return { current: curList, previous: prevList, sheetName: curSheetName };
}

function normPtClinicKey_(s) {
  return String(s || '').normalize('NFKC')
    .replace(/[【】\[\]（）()\s ]/g, '')
    .replace(/^キャップス(?:クリニック)?/g, '')
    .replace(/(?:小児科|内科|皮膚科|整形外科)$/g, '')
    .replace(/[ヶケヵ]/g, 'ヶ')
    .trim();
}