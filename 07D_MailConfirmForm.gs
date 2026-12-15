/**
 * ============================================================================
 * 07D_MailConfirmForm.gs : 2タップ契約確認Googleフォーム自動構築・プリフィル・回答回収
 * 対象システム           : 年収くん（Yahoo!等Googleアカウント非所持医師もログイン不要）
 * 設計鉄則               : 1ファイル210行以内（300行上限厳守）
 * ============================================================================
 */

var CONFIRM_FORM_PROP_KEY_ = 'CAPS_CONTRACT_CONFIRM_FORM_V1';
var CONFIRM_CHOICE_ACCEPT_ = '上記の契約内容を確認し、承諾いたします';
var CONFIRM_CHOICE_CONSULT_ = '契約内容について確認・相談事項があります（下に内容を記入）';
var CONFIRM_BTN_PLACEHOLDER_ = '≫ 【ご契約内容の確認・承諾ボタン】（送信時に専用ボタンを自動挿入）';

/**
 * 初回セットアップ（GASエディタまたは画面の「フォーム準備」ボタンから実行）
 * ログイン不要設定（Yahoo・携帯・大学アドレス対応）で公式フォームを自動生成する
 */
function setupContractConfirmForm(optPinToken) {
  if (optPinToken !== undefined && !isProtectedAccessAllowed_(optPinToken)) {
    throw new Error('ロックを解除してから実行してください。');
  }
  const props = PropertiesService.getScriptProperties();
  const existing = getConfirmFormConfig_();
  if (existing && existing.formReady) {
    return existing;
  }

  const form = FormApp.create('【キャップスクリニック公式】雇用契約条件のご確認（ドクターサポート事務局）');
  form.setDescription([
    '医療法人社団ナイズ／CAPS株式会社 ドクターサポート事務局の公式契約確認ページです。',
    '（お問い合わせ窓口：050-3187-6647 ／ doctor-support@caps365.jp）',
    '※本ページでパスワードやクレジットカード情報等の入力を求めることは一切ございません。',
    '※Googleアカウントをお持ちでない先生（Yahoo!メール・携帯・大学アドレス等）もログイン不要でご回答いただけます。',
    '',
    'メールに記載の「確認受付番号」および表示されている「ご契約内容」をご確認のうえ、画面一番下の【送信】ボタンを押してください。'
  ].join('\n'));

  let externalAccessible = true;
  try { form.setCollectEmail(false); } catch (e) {}
  try { form.setLimitOneResponsePerUser(false); } catch (e) {}
  try {
    form.setRequireLogin(false);
  } catch (e) {
    externalAccessible = false;
  }
  try {
    if (form.requiresLogin()) externalAccessible = false;
  } catch (e) {}

  form.setConfirmationMessage(
    'ご契約内容の確認を受け付けました。ご協力誠にありがとうございます。\n' +
    '順次、雇用契約締結およびドクターサイトへのシフト反映を進めさせていただきます。\n' +
    '（キャップスクリニック ドクターサポート事務局）'
  );

  const itemCode = form.addTextItem()
    .setTitle('1. 確認受付番号（メール記載の番号と自動照合済・変更不要）')
    .setRequired(true);
  const itemDoc = form.addTextItem()
    .setTitle('2. 対象医師名（自動入力済・変更不要）')
    .setRequired(true);
  const itemSummary = form.addParagraphTextItem()
    .setTitle('3. ご提示契約内容（シフト・給与条件 ※内容をご確認ください）')
    .setRequired(false);
  const itemDecision = form.addMultipleChoiceItem()
    .setTitle('4. ご確認結果（問題なければそのまま一番下の「送信」を押してください）')
    .setChoiceValues([CONFIRM_CHOICE_ACCEPT_, CONFIRM_CHOICE_CONSULT_])
    .setRequired(true);
  const itemComment = form.addParagraphTextItem()
    .setTitle('5. ご質問・ご相談事項（上記で「相談事項があります」を選んだ場合のみご記入ください）')
    .setRequired(false);

  // プリフィル用テンプレートURLを生成して entry.XXXX ID を抽出
  const sampleResp = form.createResponse()
    .withItemResponse(itemCode.createResponse('__CODE__'))
    .withItemResponse(itemDoc.createResponse('__DOC__'))
    .withItemResponse(itemSummary.createResponse('__SUMMARY__'))
    .withItemResponse(itemDecision.createResponse(CONFIRM_CHOICE_ACCEPT_));
  const prefillSampleUrl = sampleResp.toPrefilledUrl();

  const extractEntry = function(marker) {
    const re = new RegExp('(entry\\.\\d+)=' + marker);
    const m = prefillSampleUrl.match(re);
    return m ? m[1] : '';
  };

  const baseViewUrl = prefillSampleUrl.split('?')[0];
  const meta = {
    formReady: true,
    formId: form.getId(),
    editUrl: form.getEditUrl(),
    baseViewUrl: baseViewUrl,
    externalAccessible: externalAccessible,
    entries: {
      code: extractEntry('__CODE__'),
      doc: extractEntry('__DOC__'),
      summary: extractEntry('__SUMMARY__'),
      decision: (function() {
        const m = prefillSampleUrl.match(/(entry\.\d+)=[^&]+$/);
        return m ? m[1] : '';
      })()
    },
    itemIds: {
      code: itemCode.getId(),
      doc: itemDoc.getId(),
      decision: itemDecision.getId(),
      comment: itemComment.getId()
    }
  };

  props.setProperty(CONFIRM_FORM_PROP_KEY_, JSON.stringify(meta));
  return meta;
}

/** 保存済フォーム設定を安全に取得（未作成でもエラーで止めない） */
function getConfirmFormConfig_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(CONFIRM_FORM_PROP_KEY_);
    if (!raw) return { formReady: false, externalAccessible: true };
    const meta = JSON.parse(raw);
    if (!meta || !meta.formId || !meta.baseViewUrl) return { formReady: false, externalAccessible: true };
    return meta;
  } catch (e) {
    return { formReady: false, externalAccessible: true };
  }
}

/** 医師ごとの相互認証コード（確認受付番号）と契約内容プリフィル済URLを生成 */
function buildDoctorConfirmLink_(params) {
  const fy = String(params.fy || '');
  const catPrefix = params.categoryKey === 'jokin' ? 'JK' : (params.categoryKey === 'pt_kamiki' ? 'PK' : 'PS');
  const idSeed = String(params.medNo || params.name || '').replace(/\s+/g, '');
  const shortHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, fy + '_' + catPrefix + '_' + idSeed)
    .slice(0, 3)
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2))
    .join('')
    .toUpperCase();
  const confirmCode = 'CAPS-' + fy + '-' + catPrefix + '-' + (params.medNo || 'DOC') + '-' + shortHash;

  const meta = getConfirmFormConfig_();
  if (!meta.formReady || !meta.entries || !meta.entries.code) {
    return { confirmCode: confirmCode, confirmUrl: '', formReady: false, externalAccessible: true };
  }

  // URL長がメーラー上限（約2,000文字）を超えないよう契約要約を安全サイズに整形
  let cleanSummary = String(params.contractSummary || '').trim();
  if (cleanSummary.length > 340) {
    cleanSummary = cleanSummary.slice(0, 340) + '\n（※詳細はメール本文をご参照ください）';
  }

  const q = [
    'usp=pp_url',
    meta.entries.code + '=' + encodeURIComponent(confirmCode),
    meta.entries.doc + '=' + encodeURIComponent(params.name + ' 先生'),
    meta.entries.summary + '=' + encodeURIComponent(cleanSummary),
    meta.entries.decision + '=' + encodeURIComponent(CONFIRM_CHOICE_ACCEPT_)
  ];

  return {
    confirmCode: confirmCode,
    confirmUrl: meta.baseViewUrl + '?' + q.join('&'),
    formReady: true,
    externalAccessible: meta.externalAccessible !== false
  };
}

/** Googleフォームの回答を直接読み取り、確認受付番号・医籍番号ごとに最新ステータスを返す */
function collectConfirmFormAnswersMap_(fy) {
  const byCode = {}, byMed = {};
  const meta = getConfirmFormConfig_();
  if (!meta.formReady || !meta.formId) return { byCode: byCode, byMed: byMed };

  try {
    const form = FormApp.openById(meta.formId);
    const responses = form.getResponses();
    const fyTag = 'CAPS-' + String(fy || '');

    responses.forEach(function(resp) {
      const ts = Utilities.formatDate(resp.getTimestamp(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      let code = '', decision = '', comment = '';
      resp.getItemResponses().forEach(function(ir) {
        const title = String(ir.getItem().getTitle() || '');
        const val = String(ir.getResponse() || '').trim();
        if (title.indexOf('1.') === 0) code = val;
        else if (title.indexOf('4.') === 0) decision = val;
        else if (title.indexOf('5.') === 0) comment = val;
      });
      if (!code || (fy && code.indexOf(fyTag) === -1)) return;

      const isAccept = decision.indexOf('承諾') !== -1 && !comment;
      const rec = {
        confirmCode: code,
        status: isAccept ? '✅ 承諾完了' : (decision.indexOf('承諾') !== -1 ? '✅ 承諾（メモ有）' : '💬 相談・確認あり'),
        answeredAt: ts,
        comment: comment
      };
      byCode[code] = rec;
      const parts = code.split('-');
      if (parts.length >= 4 && /^\d+$/.test(parts[3])) {
        byMed[parts[3]] = rec;
      }
    });
  } catch (e) {}

  return { byCode: byCode, byMed: byMed };
}