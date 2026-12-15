/**
 * ============================================================================
 * 07C_MailSenderService.gs : HTML信頼ボタン付メール送信・送信台帳・フォーム承諾同期
 * 対象システム             : 年収くん（常勤・定期非常勤 契約連絡モジュール）
 * 設計鉄則                 : 1ファイル225行以内（300行上限厳守）
 * ============================================================================
 */

function getMailLogSheet_() {
  const sheetName = (typeof APP_CONST !== 'undefined' && APP_CONST.SHEETS && APP_CONST.SHEETS.MAIL_LOG)
    ? APP_CONST.SHEETS.MAIL_LOG
    : 'メール送信・返信管理';
  const ss = getHomeSpreadsheet();
  let sh = ss.getSheetByName(sheetName);
  const headers = ['送信日時', '対象年度', '区分', '送信モード', '医籍番号', '医師名', '実送信先', '本来宛先', '担当者', '確認受付番号', '承諾ステータス', '確認日時', '医師コメント'];
  if (!sh) {
    sh = ss.insertSheet(sheetName);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow_(sh, headers.length);
    applyStandardLeftFormat(sh);
  } else if (sh.getLastColumn() < headers.length) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

function escapeMailHtml_(s) {
  return String(s || '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

/** フィッシング誤認を防ぎ、スマホでも親指で押しやすい公式HTMLメールを組み立てる */
function buildTrustedHtmlMail_(rawBody, confirmUrl, confirmCode) {
  const safeUrl = String(confirmUrl || '').trim();
  const btnCardHtml = safeUrl
    ? '<div style="margin:18px 0;padding:18px 20px;background:#F0FDF4;border:2px solid #16A34A;border-radius:10px;text-align:center;">' +
        '<div style="font-size:12px;font-weight:bold;color:#166534;margin-bottom:6px;">キャップスクリニック公式 ご契約確認フォーム（確認受付番号：' + escapeMailHtml_(confirmCode) + '）</div>' +
        '<a href="' + escapeMailHtml_(safeUrl) + '" target="_blank" rel="noopener" ' +
           'style="display:inline-block;padding:13px 26px;background:#16A34A;color:#FFFFFF;text-decoration:none;font-size:15px;font-weight:bold;border-radius:8px;">' +
           '✅ ご契約内容を確認・承諾する（2タップで完了）' +
        '</a>' +
        '<div style="font-size:11.5px;color:#334155;margin-top:9px;line-height:1.5;">' +
          '※Google公式フォーム（docs.google.com）が開き、先生のご契約内容が表示されます。<br>' +
          '※Googleアカウント不要（Yahoo!メール・携帯・大学アドレスの方もそのまま【送信】を押すだけで完了します）' +
        '</div>' +
      '</div>'
    : '';

  // エディタ内のボックス枠（┏━━ ... ┗━━）をHTMLでは美しい緑ボタンカードに丸ごと置換
  let bodyForHtml = String(rawBody || '');
  const boxRegex = /┏━+┓[\s\S]*?┗━+┛/;
  const TOKEN = '___CAPS_CONFIRM_BUTTON_CARD___';
  if (safeUrl && boxRegex.test(bodyForHtml)) {
    bodyForHtml = bodyForHtml.replace(boxRegex, TOKEN);
  } else if (safeUrl && bodyForHtml.indexOf(CONFIRM_BTN_PLACEHOLDER_) !== -1) {
    bodyForHtml = bodyForHtml.replace(CONFIRM_BTN_PLACEHOLDER_, TOKEN);
  }

  let htmlLines = escapeMailHtml_(bodyForHtml).replace(/\r?\n/g, '<br>');
  if (safeUrl) {
    htmlLines = htmlLines.indexOf(TOKEN) !== -1
      ? htmlLines.replace(TOKEN, btnCardHtml)
      : (htmlLines + '<br>' + btnCardHtml);
  }

  return '<div style="font-family:\'Hiragino Kaku Gothic ProN\',\'Noto Sans JP\',Meiryo,sans-serif;max-width:680px;color:#0F172A;font-size:14px;line-height:1.72;">' +
    '<div style="padding:10px 14px;background:#0F172A;color:#FFFFFF;border-radius:8px 8px 0 0;font-size:12px;font-weight:bold;">' +
      'キャップスクリニック ドクターサポート事務局 公式ご案内' + (confirmCode ? ' ｜ 受付番号: ' + escapeMailHtml_(confirmCode) : '') +
    '</div>' +
    '<div style="padding:18px 20px;border:1px solid #CBD5E1;border-top:none;border-radius:0 0 8px 8px;background:#FFFFFF;">' +
      htmlLines +
    '</div>' +
  '</div>';
}

function buildPlainBodyWithUrl_(rawBody, confirmUrl) {
  const txt = String(rawBody || '');
  if (!confirmUrl) return txt;
  return txt.replace(CONFIRM_BTN_PLACEHOLDER_, '▼ ご契約確認フォームURL（クリックして開き【送信】を押してください）\n ' + confirmUrl);
}

/** 1通送信（リレーAPI優先 → Gmailエイリアス → ダミー送信時は通常Gmail可） */
function dispatchOneContractEmail_(opts) {
  const cap = inspectSenderCapability_();
  const senderDisplay = 'キャップスクリニック ドクターサポート事務局';

  if (cap.relayReady) {
    const secret = String(PropertiesService.getScriptProperties().getProperty('CAPS_MAIL_RELAY_SECRET') || '').trim();
    const resp = UrlFetchApp.fetch(cap.relayUrl, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify({
        secret: secret,
        to: opts.actualTo,
        cc: opts.cc || '',
        subject: opts.subject,
        body: opts.plainBody,
        htmlBody: opts.htmlBody,
        name: senderDisplay,
        replyTo: cap.supportEmail
      })
    });
    if (resp.getResponseCode() >= 300) {
      throw new Error('メール送信リレーAPIエラー: ' + resp.getContentText());
    }
    return;
  }

  const mailOpts = { name: senderDisplay, htmlBody: opts.htmlBody, replyTo: cap.supportEmail };
  if (opts.cc) mailOpts.cc = opts.cc;
  if (cap.aliasReady) {
    mailOpts.from = cap.supportEmail;
  } else if (!opts.isTestMode) {
    throw new Error('本番送信には doctor-support@caps365.jp の送信エイリアスまたはリレーAPI設定が必要です。');
  }
  GmailApp.sendEmail(opts.actualTo, opts.subject, opts.plainBody, mailOpts);
}

function sendContractEmailsBatch(payload, pinToken) {
  if (!isProtectedAccessAllowed_(pinToken)) throw new Error('保護タブのロックを解除してください。');
  const isTest = Boolean(payload && payload.isTestMode);
  const fy = Number(payload.fiscalYear) || 2027;
  const cat = String(payload.categoryKey || 'jokin');
  const sender = String(payload.senderName || '担当者').trim();
  const items = (payload && payload.items) || [];
  if (!items.length) throw new Error('送信対象が選択されていません。');

  // フォーム未作成なら送信直前に自動セットアップを試行
  let formCfg = getConfirmFormConfig_();
  if (!formCfg.formReady) {
    try { formCfg = setupContractConfirmForm(pinToken); } catch (e) {}
  }

  const supportAddr = (typeof APP_CONST !== 'undefined' && APP_CONST.SUPPORT_EMAIL) ? APP_CONST.SUPPORT_EMAIL : 'doctor-support@caps365.jp';
  const sh = getMailLogSheet_();
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  let sentCount = 0;

  items.forEach(function(it) {
    const origTo = String(it.to || '').trim();
    if (!isTest && !origTo) throw new Error(it.name + ' 先生の宛先メールアドレスが未登録です。');

    const actualTo = isTest ? supportAddr : origTo;
    const subj = (isTest ? '【ダミー送信テスト】' : '') + String(it.subject || '').trim();
    const confirmCode = String(it.confirmCode || '').trim();
    const confirmUrl = String(it.confirmUrl || '').trim();

    const plainBody = buildPlainBodyWithUrl_(it.body, confirmUrl);
    const htmlBody = buildTrustedHtmlMail_(it.body, confirmUrl, confirmCode);

    dispatchOneContractEmail_({
      isTestMode: isTest,
      actualTo: actualTo,
      cc: isTest ? '' : supportAddr,
      subject: subj,
      plainBody: plainBody,
      htmlBody: htmlBody
    });

    sh.appendRow([
      nowStr, fy, cat, isTest ? 'テスト送信' : '本番送信',
      String(it.medNo || ''), String(it.name || ''), actualTo, origTo,
      sender, confirmCode, '⏳ 未確認', '', ''
    ]);
    sentCount++;
  });

  return { ok: true, isTestMode: isTest, sentCount: sentCount };
}

function loadMailLogsByFyAndCat_(fy, cat) {
  const map = {};
  const sh = getMailLogSheet_();
  if (sh.getLastRow() < 2) return map;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(13, sh.getLastColumn())).getDisplayValues();
  const normN = s => String(s || '').normalize('NFKC').replace(/[\s ]+/g, '');
  const answers = collectConfirmFormAnswersMap_(fy);

  rows.forEach(function(r) {
    if (String(r[1]).trim() !== String(fy) || String(r[2]).trim() !== String(cat)) return;
    const lic = normalizeLicenseNo_(r[4]);
    const key = lic || normN(r[5]);
    if (!key) return;
    const code = String(r[9] || '').trim();
    const ans = (code && answers.byCode[code]) || (lic && answers.byMed[lic]) || null;
    map[key] = {
      sentAt: r[0],
      mode: r[3],
      actualTo: r[6],
      confirmCode: code,
      confirmStatus: ans ? ans.status : (r[10] || '⏳ 未確認'),
      confirmedAt: ans ? ans.answeredAt : (r[11] || '')
    };
  });
  return map;
}

/** 送信ログとGoogleフォーム回答を自動突合し、シート更新＆画面表示用リストを返す */
function syncContractMailReplies(fiscalYear, includeAll, pinToken) {
  if (!isProtectedAccessAllowed_(pinToken)) throw new Error('保護タブのロックを解除してください。');
  const fy = Number(fiscalYear) || 2027;
  const sh = getMailLogSheet_();
  if (sh.getLastRow() < 2) return { ok: true, records: [] };

  const answers = collectConfirmFormAnswersMap_(fy);
  const lastRow = sh.getLastRow();
  const range = sh.getRange(2, 1, lastRow - 1, 13);
  const rows = range.getDisplayValues();
  let updated = false;
  const out = [];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[1]).trim() !== String(fy)) continue;
    const lic = normalizeLicenseNo_(r[4]);
    const code = String(r[9] || '').trim();
    const ans = (code && answers.byCode[code]) || (lic && answers.byMed[lic]) || null;

    if (ans && (r[10] !== ans.status || r[11] !== ans.answeredAt || r[12] !== ans.comment)) {
      rows[i][10] = ans.status;
      rows[i][11] = ans.answeredAt;
      rows[i][12] = ans.comment;
      updated = true;
    }
    out.push({
      sentAt: rows[i][0],
      categoryKey: rows[i][2],
      mode: rows[i][3],
      medNo: rows[i][4],
      name: rows[i][5],
      actualTo: rows[i][6],
      origTo: rows[i][7],
      sender: rows[i][8],
      confirmCode: rows[i][9],
      confirmStatus: rows[i][10] || '⏳ 未確認',
      confirmedAt: rows[i][11] || '—',
      comment: rows[i][12] || ''
    });
  }
  if (updated) range.setValues(rows);
  out.reverse();
  return { ok: true, records: out };
}