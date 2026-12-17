/**
 * ============================================================================
 * 02B_PdfTemplate.gs : A4縦1ページ年収計算書 HTMLレイアウト＆CAPS公式ロゴ描画
 * 対象システム       : 年収くん（02_PdfGenerator.gs から分離・重複関数ゼロ）
 * 設計鉄則           : 1ファイル195行以内（300行上限厳守）
 * ============================================================================
 */

function pickRowVal_(rowMap, candidates, fallback) {
  for (let i = 0; i < candidates.length; i++) {
    const k = candidates[i];
    if (rowMap[k] !== undefined && rowMap[k] !== '') return rowMap[k];
  }
  const norm = s => String(s || '').replace(/[\s ]/g, '').replace(/（/g, '(').replace(/）/g, ')').replace(/\((?:月額|加算込)\)/g, '');
  const normTargets = candidates.map(norm);
  const keys = Object.keys(rowMap);
  for (let i = 0; i < keys.length; i++) {
    if (normTargets.indexOf(norm(keys[i])) !== -1 && rowMap[keys[i]] !== '') return rowMap[keys[i]];
  }
  return fallback !== undefined ? fallback : '';
}

function alignShiftPeriodHeaderToFy_(rawText, fy, startStr) {
  const txt = String(rawText || '').trim();
  if (!txt) return '—';
  const periodMatches = txt.match(/20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2}\s*[～〜~\-ー－]\s*20\d{2}[\/\-]\d{1,2}[\/\-]\d{1,2}/g);
  if (periodMatches && periodMatches.length >= 2) return txt;

  const targetPeriod = `${startStr || (fy + '/04/01')}～${fy + 1}/03/31`;
  return txt.replace(
    /^(20\d{2})[\/\-](\d{1,2})[\/\-](\d{1,2})\s*[～〜~\-ー－]\s*(20\d{2})[\/\-](\d{1,2})[\/\-](\d{1,2})/m,
    function(full, y1, m1, d1, y2, m2) {
      return (Number(y2) * 100 + Number(m2)) <= (Number(fy) * 100 + 3) ? targetPeriod : full;
    }
  );
}

function calcFiscalEndAge_(fy, birthVal) {
  if (!birthVal) return '';
  let y = 0, m = 0, d = 0;
  if (birthVal instanceof Date && !isNaN(birthVal.getTime())) {
    y = birthVal.getFullYear(); m = birthVal.getMonth() + 1; d = birthVal.getDate();
  } else {
    const mt = String(birthVal).match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (!mt) return '';
    y = Number(mt[1]); m = Number(mt[2]); d = Number(mt[3]);
  }
  let age = (Number(fy) + 1) - y;
  if (m > 3 || (m === 3 && d > 31)) age--;
  return age;
}

function getCapsCorporateLogoHtml_() {
  const CACHE_KEY = 'CAPS365_CORP_LOGO_HTML_V4';
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEY);
  if (cached) return cached;

  try {
    const resp = UrlFetchApp.fetch('https://caps365.jp/', {
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; CAPS-Internal-PDF/1.0)' }
    });
    if (resp.getResponseCode() === 200) {
      const html = resp.getContentText();
      const chunks = [(html.match(/<header[\s\S]*?<\/header>/i) || [''])[0], html];
      let logoUrl = '';
      for (let c = 0; c < chunks.length && !logoUrl; c++) {
        const imgRegex = /<img[^>]+src=["']([^"']+\.(?:svg|png))(?:\?[^"']*)?["'][^>]*>/gi;
        let m;
        while ((m = imgRegex.exec(chunks[c])) !== null) {
          const tag = m[0], src = m[1];
          if (/(white|_w\.|-w\.|wh\.|insta|line|twitter|facebook|banner)/i.test(src)) continue;
          if (/(logo|caps|キャップス)/i.test(tag)) { logoUrl = src; break; }
        }
      }
      if (logoUrl) {
        if (logoUrl.indexOf('//') === 0) logoUrl = 'https:' + logoUrl;
        else if (logoUrl.indexOf('/') === 0) logoUrl = 'https://caps365.jp' + logoUrl;
        else if (logoUrl.indexOf('http') !== 0) logoUrl = 'https://caps365.jp/' + logoUrl;

        const imgResp = UrlFetchApp.fetch(logoUrl, { muteHttpExceptions: true });
        if (imgResp.getResponseCode() === 200) {
          const isSvg = /\.svg$/i.test(logoUrl) || String(imgResp.getHeaders()['Content-Type'] || '').indexOf('svg') !== -1;
          const b64 = Utilities.base64Encode(imgResp.getContent());
          const imgTag = `<img src="data:${isSvg ? 'image/svg+xml' : 'image/png'};base64,${b64}" style="height:28px;width:auto;display:block;" alt="CAPS">`;
          if (imgTag.length < 90000) cache.put(CACHE_KEY, imgTag, 21600);
          return imgTag;
        }
      }
    }
  } catch (e) {}

  return `<svg width="152" height="32" viewBox="0 0 190 40" xmlns="http://www.w3.org/2000/svg" style="display:block;">
    <g fill="none" stroke="#DF0050" stroke-width="2.4" stroke-linecap="square" stroke-linejoin="miter">
      <path d="M14 14 V3 H26 V8.5 H19.5 V14 H37 V26 H26"/><path d="M26 26 V37 H14 V31.5 H20.5 V26 H3 V14 H14"/>
    </g>
    <g fill="none" stroke="#3F3F46" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
      <path d="M72 13.2 A8.5 8.5 0 1 0 72 26.8"/><path d="M92 28.5 V17.5 A6.8 6.8 0 0 1 105.6 17.5 V28.5 M92 22.8 H105.6"/>
      <path d="M123 28.5 V11.5 H130.2 A4.8 4.8 0 0 1 130.2 21.1 H123"/><path d="M161 13.8 C159.2 11.6 154 11.4 152.2 14 C150.4 16.6 152.8 18.8 156.8 19.8 C161.2 20.9 162.8 23.2 161.2 26.2 C159.6 29 154 29 151.5 26.4"/>
    </g></svg>`;
}

function buildPdfHtmlDocument_(fy, rowIndex, r, renderOpt) {
  const ro = renderOpt || {}, isMidChange = !!ro.isMidChange, titlePrefix = isMidChange ? '【期中変更】' : '';
  const fmtN = v => (v === '' || v === null || v === undefined || isNaN(Number(v))) ? '—' : Number(v).toLocaleString('ja-JP');
  const fmtYen = v => fmtN(v) === '—' ? '—' : `${fmtN(v)} 円`;
  const fmtYenZero = v => (v === '' || v === null || v === undefined || isNaN(Number(v))) ? '0 円' : `${Number(v).toLocaleString('ja-JP')} 円`;
  const fmtDec = v => (v === '' || v === null || v === undefined || isNaN(Number(v))) ? '—' : (Number.isInteger(Number(v)) ? `${Number(v).toLocaleString('ja-JP')} 円` : `${Number(Number(v).toFixed(1)).toLocaleString('ja-JP')} 円`);
  const esc = s => String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const fmtDate = v => (!v) ? '—' : ((v instanceof Date && !isNaN(v.getTime())) ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd') : String(v).trim().slice(0, 10).replace(/-/g, '/'));

  const docName = pickRowVal_(r, ['医師名', '氏名']), kana = pickRowVal_(r, ['フリガナ', 'カナ']);
  const birth = pickRowVal_(r, ['生年月日']), gradYr = pickRowVal_(r, ['医師免許取得年', '免許取得年']);
  const ageAtEnd = calcFiscalEndAge_(fy, birth), nameDisp = `${docName}${kana ? '（' + kana + '）' : ''}`;
  const medJinjer = `${pickRowVal_(r, ['医籍番号']) || '—'} / ${pickRowVal_(r, ['jinjer番号', 'jinjer']) || '—'}`;
  const deptClinic = `${pickRowVal_(r, ['専門', '診療科']) || '—'} / ${pickRowVal_(r, ['主務拠点', '主務']) || '—'}`;
  const mgrStr = String(pickRowVal_(r, ['管理医師', '管理医師区分']) || '').includes('管理') ? '管理' : 'なし';

  const prevWage = pickRowVal_(r, ['前年度基本時給']), evalRank = pickRowVal_(r, ['人事評価', '評価']) || '—';
  const teisho = pickRowVal_(r, ['定昇額', '定昇'], 0), evalRaise = pickRowVal_(r, ['評価昇給額', '評価昇給'], 0);
  const evalLine = `${evalRank}（定昇 ${fmtN(teisho) === '—' ? '0' : fmtN(teisho)} 円 / 評価 ${fmtN(evalRaise) === '—' ? '0' : fmtN(evalRaise)} 円）`;
  const baseWage = pickRowVal_(r, ['基本時給', `${fy}年度基本時給`]), shinTarget = pickRowVal_(r, ['診療報酬改定加算対象', '診療報酬改定加算']) || '—';
  const annualTeiji = pickRowVal_(r, ['確定提示年収', '提示年収']), monthlyTotal = pickRowVal_(r, ['月給総額', '月額合計']);
  const monthlyYaku = pickRowVal_(r, ['役職手当', '役職手当（月額）', '役職手当(月額)'], 0);
  const monthlyKasan = pickRowVal_(r, ['診療報酬改定手当', '診療報酬改定手当（月額）', '診療報酬改定手当(月額)'], 0);
  let monthlyKihon = pickRowVal_(r, ['基本給（加算込）', '基本給', '基本給（月額）', '基本給(月額)']);
  if ((monthlyKihon === '' || monthlyKihon === null || monthlyKihon === undefined) && monthlyTotal !== '' && !isNaN(Number(monthlyTotal))) {
    monthlyKihon = Number(monthlyTotal) - (Number(monthlyYaku) || 0) - (Number(monthlyKasan) || 0);
  }
  const monthlyUchi = pickRowVal_(r, ['うち内加算手当', '内加算手当', '内加算手当（月額）', '内加算手当(月額)'], 0);
  const weekHrs = pickRowVal_(r, ['週労働時間', '週所定労働時間']), avgHourly = pickRowVal_(r, ['平均時給']);
  const annualRiron = pickRowVal_(r, ['確定理論年収', '理論年収']), yearHrs = pickRowVal_(r, ['年間総労働時間', '年間労働時間']);

  const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  const startRaw = ro.midChangeDate ? fmtDate(ro.midChangeDate) : fmtDate(pickRowVal_(r, ['適用開始日', '計算シート作成日']));
  const startStr = (startRaw !== '—' && /^\d{4}\/\d{2}\/\d{2}$/.test(startRaw)) ? startRaw : `${fy}/04/01`;
  const dateLabel = isMidChange ? '変更適用開始日' : '計算基準日';
  const shiftTxt = esc(alignShiftPeriodHeaderToFy_(pickRowVal_(r, ['勤務備考（休憩あり）', '勤務備考']), fy, startStr)).replace(/\r?\n/g, '<br>');
  const logoHtml = getCapsCorporateLogoHtml_();

  return `<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><style>
  @page { size: A4 portrait; margin: 11mm 14mm 9mm; }
  body { font-family: "Hiragino Sans", "Hiragino Kaku Gothic ProN", "Noto Sans JP", sans-serif; color: #18181B; font-size: 9.1pt; line-height: 1.42; margin: 0; }
  .top-meta { display: table; width: 100%; border-bottom: 1.5px solid #E4E4E7; padding-bottom: 7px; margin-bottom: 10px; }
  .top-left { display: table-cell; vertical-align: bottom; } .top-right { display: table-cell; vertical-align: middle; text-align: right; width: 170px; }
  .kicker { font-size: 7.8pt; color: #71717A; font-weight: bold; } .doc-title { font-size: 15.5pt; font-weight: bold; color: #DF0050; margin: 2px 0 3px; }
  .sub-meta { font-size: 8pt; color: #52525B; } .sec-h { font-size: 9.6pt; font-weight: bold; border-left: 3.5px solid #DF0050; padding-left: 8px; margin: 10px 0 5px; color: #18181B; }
  table { width: 100%; border-collapse: collapse; table-layout: fixed; }
  th, td { border: 1px solid #E4E4E7; padding: 4.5px 8px; text-align: left; vertical-align: middle; word-wrap: break-word; }
  th { background: #FAFAFA; color: #3F3F46; font-weight: bold; width: 22%; font-size: 8.5pt; } td { width: 28%; font-size: 8.9pt; }
  .hero-box { border: 1px solid #DF0050; border-left: 4.5px solid #DF0050; background: #FFFFFF; padding: 9px 14px; margin-bottom: 5px; display: table; width: 100%; box-sizing: border-box; }
  .hero-cell { display: table-cell; width: 56%; vertical-align: middle; } .hero-cell-r { display: table-cell; width: 44%; vertical-align: middle; padding-left: 12px; }
  .h-lbl { font-size: 8.2pt; font-weight: bold; color: #3F3F46; } .h-val { font-size: 18pt; font-weight: bold; color: #DF0050; margin-top: 2px; }
  .h-val-sub { font-size: 13.2pt; font-weight: bold; color: #18181B; margin-top: 3px; }
  .shift-box { border: 1px solid #E4E4E7; padding: 7px 10px; font-size: 8.2pt; line-height: 1.48; margin-top: 5px; background: #FFFFFF; }
  .doc-footer { margin-top: 10px; padding-top: 5px; border-top: 1px solid #E4E4E7; font-size: 7.3pt; color: #71717A; line-height: 1.38; }
</style></head><body>
  <div class="top-meta"><div class="top-left"><div class="kicker">社内保管用（DS部・労務部）</div><div class="doc-title">${titlePrefix}${fy}年度 常勤医師 年収計算書</div><div class="sub-meta">${dateLabel}：${esc(startStr)} ／ 出力日：${todayStr} ／ 参照：${rowIndex}</div></div><div class="top-right">${logoHtml}</div></div>
  <div class="sec-h">1. 医師基本情報</div>
  <table>
    <tr><th>医師氏名</th><td><b>${esc(nameDisp)}</b></td><th>医籍番号 / jinjer</th><td>${esc(medJinjer)}</td></tr>
    <tr><th>専門診療科 / 主務</th><td>${esc(deptClinic)}</td><th>管理医師区分</th><td>${esc(mgrStr)}</td></tr>
    <tr><th>入職日</th><td>${esc(fmtDate(pickRowVal_(r, ['入職日'])))}</td><th>年度末年齢 / 免許取得</th><td>${ageAtEnd ? ageAtEnd + '歳' : '—'} / ${gradYr ? esc(gradYr) + '年' : '—'}</td></tr>
    <tr><th>前年度基本時給</th><td>${fmtYen(prevWage)}</td><th>評価 / 定昇・昇給</th><td>${esc(evalLine)}</td></tr>
    <tr><th>${fy}年度 基本時給</th><td><b style="color:#DF0050;">${fmtYen(baseWage)}</b></td><th>診療報酬改定加算</th><td>${esc(shinTarget)}</td></tr>
  </table>
  <div class="sec-h">2. 確定給与・月額内訳</div>
  <div class="hero-box"><div class="hero-cell"><div class="h-lbl">確定提示年収（月給総額 × 12ヶ月）</div><div class="h-val">${fmtYen(annualTeiji)}</div></div><div class="hero-cell-r"><div class="h-lbl">月給総額</div><div class="h-val-sub">${fmtYen(monthlyTotal)}</div></div></div>
  <table>
    <tr><th>基本給（月額）</th><td><b>${fmtYen(monthlyKihon)}</b></td><th>役職手当（月額）</th><td>${fmtYenZero(monthlyYaku)}</td></tr>
    <tr><th>診療報酬改定手当</th><td>${fmtYenZero(monthlyKasan)}</td><th>週所定労働時間</th><td>${weekHrs ? esc(weekHrs) + ' 時間' : '—'}</td></tr>
  </table>
  <div class="sec-h">3. 労務・時間単価管理指標（社内限り・非開示）</div>
  <table>
    <tr><th>平均時給（労務単価）</th><td><b>${fmtYen(avgHourly)}</b></td><th>確定理論年収</th><td>${fmtDec(annualRiron)}</td></tr>
    <tr><th>うち内加算手当（月額）</th><td>${fmtYenZero(monthlyUchi)}</td><th>年間総労働時間</th><td>${yearHrs ? esc(yearHrs) + ' 時間' : '—'}</td></tr>
  </table>
  <div class="sec-h">4. 契約勤務シフト・祝日年末年始条件</div>
  <table><tr><th>祝日勤務</th><td>${esc(pickRowVal_(r, ['祝日勤務']) || '—')}</td><th>年末年始勤務</th><td>${esc(pickRowVal_(r, ['年末年始勤務']) || '—')}</td></tr></table>
  <div class="shift-box">${shiftTxt}</div>
  <div class="doc-footer">キャップスクリニック (https://caps365.jp/) ｜ 本書は常勤医師給与規定に基づく${fy}年度の算出明細です。平均時給・理論年収・内加算手当は社内管理指標につき外部非開示です。</div>
</body></html>`;
}