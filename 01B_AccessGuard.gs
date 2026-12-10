/**
 * ============================================================================
 * 01B_AccessGuard.gs : ファビコン解決・『除外アカウント』判定・暗証番号サーバー検証
 * 対象システム       : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則           : 1ファイル140行以内 / メール取得フォールバック＆1行目記載対応
 * ============================================================================
 */

var ACCESS_GUARD_DEFAULTS_ = {
  EXEMPT_SHEET_NAME: '除外アカウント',
  DEFAULT_PIN: '1121',
  DEFAULT_FAVICON_URL: 'https://drive.google.com/thumbnail?id=1N-4aZWM-SJteiHmWAK1xCXp_zjabe_Vg&sz=w64&.png'
};

/** Googleドライブ共有URLまたは画像URLを GAS setFaviconUrl 対応形式へ変換 */
function toGasFaviconUrl_(rawUrl) {
  const s = String(rawUrl || '').trim();
  if (!s) return '';
  const dMatch = s.match(/\/file\/d\/([a-zA-Z0-9_-]+)/) || s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (dMatch && dMatch[1]) {
    return 'https://drive.google.com/thumbnail?id=' + dMatch[1] + '&sz=w64&.png';
  }
  if (/^[a-zA-Z0-9_-]{25,}$/.test(s)) {
    return 'https://drive.google.com/thumbnail?id=' + s + '&sz=w64&.png';
  }
  if (/\.(png|ico|gif)(\?.*)?$/i.test(s)) return s;
  return '';
}

function resolveAppFaviconUrl() {
  try {
    const cfg = getSystemConfig();
    const fav = cfg['ファビコンURL'] || cfg['アイコンURL'];
    const converted = fav && fav.value ? toGasFaviconUrl_(fav.value) : '';
    if (converted) return converted;
  } catch (e) {}
  return ACCESS_GUARD_DEFAULTS_.DEFAULT_FAVICON_URL;
}

function getProtectedTabPin_() {
  try {
    const cfg = getSystemConfig();
    const p = cfg['管理暗証番号'] || cfg['暗証番号'];
    if (p && String(p.value || '').trim() !== '') {
      return String(p.value).normalize('NFKC').trim();
    }
  } catch (e) {}
  return ACCESS_GUARD_DEFAULTS_.DEFAULT_PIN;
}

function ensureExemptAccountsSheet_(ss) {
  const targetSs = ss || getHomeSpreadsheet();
  let sh = targetSs.getSheetByName(ACCESS_GUARD_DEFAULTS_.EXEMPT_SHEET_NAME);
  if (!sh) {
    sh = targetSs.insertSheet(ACCESS_GUARD_DEFAULTS_.EXEMPT_SHEET_NAME);
    const initRows = [
      ['メールアドレス（ロック除外対象）', '氏名・メモ', '有効（FALSE以外は有効）'],
      ['yuhei.ibe@mnys.jp', '初期登録', 'TRUE'],
      ['syoko.murakami@mnys.jp', '初期登録', 'TRUE']
    ];
    sh.getRange(1, 1, initRows.length, 3).setValues(initRows);
    sh.setColumnWidths(1, 1, 280);
    sh.setColumnWidths(2, 1, 200);
    sh.setColumnWidths(3, 1, 220);
    if (typeof styleHeaderRow_ === 'function') styleHeaderRow_(sh, 3);
    if (typeof applyStandardLeftFormat === 'function') applyStandardLeftFormat(sh);
  }
  return sh;
}

/** アクセス中ユーザーのメールアドレスを確実に取得して『除外アカウント』全行・全列と照合 */
function getCurrentUserAuthStatus() {
  let email = '';
  try {
    email = String(Session.getActiveUser().getEmail() || '').normalize('NFKC').trim().toLowerCase();
  } catch (e) {}

  let isExempt = false;
  try {
    const ss = getHomeSpreadsheet();
    const sh = ss.getSheetByName(ACCESS_GUARD_DEFAULTS_.EXEMPT_SHEET_NAME) || ensureExemptAccountsSheet_(ss);
    if (sh && sh.getLastRow() >= 1 && email) {
      // 1行目に直接メールアドレスを書いている場合も救済できるよう 1行目から走査
      const maxCol = Math.min(4, Math.max(1, sh.getLastColumn()));
      const rows = sh.getRange(1, 1, sh.getLastRow(), maxCol).getValues();
      for (let i = 0; i < rows.length; i++) {
        // A列またはB列のどちらかにメールアドレスが入っていれば拾う
        const colA = String(rows[i][0] || '').normalize('NFKC').trim().toLowerCase();
        const colB = rows[i].length >= 2 ? String(rows[i][1] || '').normalize('NFKC').trim().toLowerCase() : '';
        const matchedMail = (colA === email) ? colA : ((colB === email) ? colB : '');
        if (!matchedMail) continue;

        // C列が明示的に FALSE / 無効 / 0 / × のときだけ無効扱い（それ以外・空欄はすべて有効）
        const rawFlag = rows[i].length >= 3 ? rows[i][2] : '';
        const flagStr = String(rawFlag === null || rawFlag === undefined ? '' : rawFlag).normalize('NFKC').trim().toUpperCase();
        const isDisabled = (rawFlag === false || flagStr === 'FALSE' || flagStr === '0' || flagStr === '無効' || flagStr === '×' || flagStr === '✕');
        if (!isDisabled) {
          isExempt = true;
          break;
        }
      }
    }
  } catch (e) {}

  return {
    email: email,
    isExempt: isExempt,
    unlocked: isExempt
  };
}

function isProtectedAccessAllowed_(pinToken) {
  const auth = getCurrentUserAuthStatus();
  if (auth.isExempt) return true;
  const inputPin = String(pinToken || '').normalize('NFKC').trim();
  return inputPin !== '' && inputPin === getProtectedTabPin_();
}

function verifyProtectedTabPin(inputPin) {
  return { ok: isProtectedAccessAllowed_(inputPin) };
}