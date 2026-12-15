/**
 * ============================================================================
 * 05C_IshiJohoAttendance.gs : 『医師情報』単一行マスタ展開＆常勤勤怠シート同期
 * 対象システム              : 年収くん（『医師情報』勤怠シート一括作成ロジック連動）
 * 設計鉄則                  : 1ファイル185行以内 / 該当年度・該当医師列のみ安全更新
 * ============================================================================
 */

var ISHI_CALENDAR_SRC_ID_ = '1WlmirSDOPnIcV2cwY5ClXkMWBFMM-4zrAw4XFDNUPGw';
var ISHI_CALENDAR_API_URL_ = 'https://script.google.com/a/macros/mnys.jp/s/AKfycbzzMGqyKvNvc5daaRAxx0mKE5Ipn5mE2Ghuh6i0j-vOOws1xgFF1HBFC57od09B2-o5/exec';

/** 該当医師1行のみの「週労働」「年度内変更」「当初シフト(期間)〜変更シフトN」を更新 */
function updateSingleMasterRowShiftCols_(jokinSh, rowIndex, headers, plainShift, fy) {
  const blocks = parseIshiShiftBlocks_(plainShift, fy);
  if (!blocks.length) return;

  const iWeek = headers.indexOf('週労働');
  const iMidFlag = headers.indexOf('年度内変更');
  const iStart = headers.indexOf('当初シフト(期間)');

  const latestHrs = blocks[blocks.length - 1].hours.reduce((a, b) => a + b, 0);
  if (iWeek >= 0) jokinSh.getRange(rowIndex, iWeek + 1).setValue(parseFloat(latestHrs.toFixed(2)));
  if (iMidFlag >= 0 && blocks.length >= 2) jokinSh.getRange(rowIndex, iMidFlag + 1).setValue('有');
  if (iStart === -1) return;

  const startCol = iStart + 1;
  const reqCols = startCol + blocks.length * 9 - 1;
  if (jokinSh.getMaxColumns() < reqCols) {
    jokinSh.insertColumnsAfter(jokinSh.getMaxColumns(), reqCols - jokinSh.getMaxColumns());
  }

  // 新規ブロック列が増えた場合のみ1行目ヘッダーを補完
  for (let b = 0; b < blocks.length; b++) {
    const c0 = startCol + b * 9;
    const curHdr = String(jokinSh.getRange(1, c0).getValue() || '').trim();
    if (!curHdr) {
      const lbl = b === 0 ? '当初シフト' : `変更シフト${b}`;
      const sfx = b === 0 ? '' : (b === 1 ? '(B)' : `(${String.fromCharCode(66 + b)})`);
      const hArr = [`${lbl}(期間)`].concat(['月', '火', '水', '木', '金', '土', '日'].map(d => d + sfx)).concat(['合計']);
      jokinSh.getRange(1, c0, 1, 9).setValues([hArr]);
    }
  }

  const cells = [];
  blocks.forEach(function(b) {
    cells.push(`${b.startYmd}～${b.endYmd}`);
    let sum = 0;
    b.hours.forEach(function(h) {
      if (h > 0) { cells.push(parseFloat(h.toFixed(2)) + 'h'); sum += h; }
      else cells.push('休');
    });
    cells.push(sum > 0 ? parseFloat(sum.toFixed(2)) + 'h' : '0h');
  });
  jokinSh.getRange(rowIndex, startCol, 1, cells.length).setValues([cells]);
}

/** 勤務備考テキストを期間ブロック配列へ解析（全角数字・波線揺れ吸収） */
function parseIshiShiftBlocks_(text, fy) {
  const fyStart = `${fy}/04/01`, fyEnd = `${fy + 1}/03/31`;
  const norm = String(text || '')
    .replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/\r\n/g, '\n').replace(/\r/g, '\n');

  const blocks = [];
  let cur = null;
  const padYmd = (y, m, d) => `${y}/${('0' + m).slice(-2)}/${('0' + d).slice(-2)}`;

  norm.split('\n').forEach(function(raw) {
    const line = raw.trim();
    if (!line || line.indexOf('（祝日') === 0) return;
    const dm = line.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})\s*[～〜~\-ー－]\s*(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})/);
    if (dm) {
      if (cur && cur.lines.length) blocks.push(cur);
      cur = { startYmd: padYmd(dm[1], dm[2], dm[3]), endYmd: padYmd(dm[4], dm[5], dm[6]), lines: [], hours: [0, 0, 0, 0, 0, 0, 0] };
      return;
    }
    const clean = line.replace(/[\(（]\s*休憩[^\)）]*[\)）]/g, '');
    const tm = clean.match(/(\d{1,2})[:：](\d{2})\s*[～〜~\-ー－]\s*(\d{1,2})[:：](\d{2})/);
    if (!tm) return;
    if (!cur) cur = { startYmd: fyStart, endYmd: fyEnd, lines: [], hours: [0, 0, 0, 0, 0, 0, 0] };
    cur.lines.push(clean.replace(/[～〜~\-ー－]/g, '～'));

    const sh = parseInt(tm[1], 10), sm = parseInt(tm[2], 10), eh = parseInt(tm[3], 10), em = parseInt(tm[4], 10);
    let mins = (eh * 60 + em) - (sh * 60 + sm);
    if ((sh + sm / 60) <= 13 && (eh + em / 60) >= 15 && !/休憩なし|休憩無/.test(line)) mins -= 120;
    const wh = Math.max(0, Math.round((mins / 60) * 100) / 100);
    const dw = clean.replace(/【.*?】/g, '').match(/(月|火|水|木|金|土|日)曜?日?/);
    if (dw && wh > 0) {
      const idx = { '月': 0, '火': 1, '水': 2, '木': 3, '金': 4, '土': 5, '日': 6 }[dw[1]];
      cur.hours[idx] = Math.max(cur.hours[idx], wh);
    }
  });
  if (cur && cur.lines.length) blocks.push(cur);
  return blocks;
}

/** 『医師情報』の「常勤勤怠YYYY」に対象医師の最新シフトを反映し、カレンダー更新APIを呼ぶ */
function syncIshiJohoAttendanceForDoctor_(ishiSs, jokinSh, fy, masterRowIdx, oldShift, newShift, midChangeDateStr) {
  const attSheetName = `常勤勤怠${fy}`;
  let attSh = ishiSs.getSheetByName(attSheetName);
  if (!attSh) {
    const calSrc = SpreadsheetApp.openById(ISHI_CALENDAR_SRC_ID_).getSheetByName(`${fy}年度`);
    if (calSrc) {
      attSh = ishiSs.insertSheet(attSheetName);
      const srcVals = calSrc.getRange(2, 1, calSrc.getLastRow() - 1, 6).getValues();
      attSh.getRange(2, 1, srcVals.length, 6).setValues(srcVals);
      attSh.getRange(2, 1, 1, 6).setBackground('#d9ead3').setFontWeight('bold').setHorizontalAlignment('center');
    }
  }

  if (attSh) {
    const mHeaders = jokinSh.getRange(1, 1, 1, jokinSh.getLastColumn()).getValues()[0].map(h => String(h || '').trim());
    const mRow = jokinSh.getRange(masterRowIdx, 1, 1, jokinSh.getLastColumn()).getValues()[0];
    const getM = k => { const idx = mHeaders.indexOf(k); return idx >= 0 ? mRow[idx] : ''; };

    const docName = String(getM('医師名') || getM('氏名') || '').trim();
    const medId = normIshiMedId_(getM('医籍番号'));
    const hRule = String(getM('祝日') || '無');
    const nRule = String(getM('年末年始') || '無');
    const entryVal = getM('入職日'), retireVal = getM('退職日');
    const fmtYmd = d => Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd');
    const entryYmd = (entryVal instanceof Date && !isNaN(entryVal.getTime())) ? fmtYmd(entryVal) : `${fy}/04/01`;
    const retireYmd = (retireVal instanceof Date && !isNaN(retireVal.getTime())) ? fmtYmd(retireVal) : `${fy + 1}/03/31`;
    const effEntryYmd = entryYmd > `${fy}/04/01` ? entryYmd : `${fy}/04/01`;
    const protectBeforeYmd = String(midChangeDateStr || '').replace(/-/g, '/').trim();

    // 対象医師の列を特定（なければ末尾列に追加）
    const lastCol = Math.max(6, attSh.getLastColumn());
    const row12 = attSh.getRange(1, 1, 2, lastCol).getValues();
    let docCol = -1;
    for (let c = 6; c < lastCol; c++) {
      if ((medId && normIshiMedId_(row12[1][c]) === medId) || normIshiDocName_(row12[0][c]) === normIshiDocName_(docName)) {
        docCol = c + 1; break;
      }
    }
    if (docCol === -1) {
      docCol = lastCol + 1;
      attSh.getRange(1, docCol).setValue(docName).setBackground('#fff2cc').setFontWeight('bold').setHorizontalAlignment('center');
      attSh.getRange(2, docCol).setValue(medId).setBackground('#fce5cd').setHorizontalAlignment('center');
    }

    const blocks = parseIshiShiftBlocks_(newShift, fy);
    const lastRow = attSh.getLastRow();
    const calMeta = attSh.getRange(3, 1, lastRow - 2, 6).getValues();
    const oldColVals = attSh.getRange(3, docCol, lastRow - 2, 1).getValues();
    const oldColBgs = attSh.getRange(3, docCol, lastRow - 2, 1).getBackgrounds();
    attSh.getRange(3, docCol, lastRow - 2, 1).setDataValidation(null);

    const outVals = [], outBgs = [], monthly = {};
    let calRows = 0, totalHrs = 0, totalDays = 0, holCnt = 0;

    for (let i = 0; i < calMeta.length; i++) {
      const dt = calMeta[i][0];
      if (!(dt instanceof Date) || isNaN(dt.getTime())) break;
      calRows++;
      const dYmd = fmtYmd(dt);
      const isHol = (calMeta[i][3] === '祝日' || calMeta[i][3] === '祝');
      const isNy = (calMeta[i][5] === '年末年始' || calMeta[i][5] === '年末');

      if (dYmd < effEntryYmd || dYmd > retireYmd) {
        outVals.push(['']); outBgs.push(['#d9d9d9']); continue;
      }
      const mKey = `${dt.getFullYear()}年${dt.getMonth() + 1}月`;
      if (!monthly[mKey]) monthly[mKey] = { h: 0, d: 0 };

      const blk = blocks.find(b => dYmd >= b.startYmd && dYmd <= b.endYmd);
      const sTxt = blk ? evalIshiDayShift_(dt, blk.lines, isHol, hRule, isNy, nRule) : '';
      if (sTxt) {
        const hrs = calcIshiCellHours_(sTxt);
        totalHrs += hrs; totalDays++; monthly[mKey].h += hrs; monthly[mKey].d++;
      } else {
        holCnt++;
      }

      // 変更開始日より前の過去日で既に有給・振替・確定実績が入っているセルは表示を保護
      const prevCell = String(oldColVals[i][0] || '');
      if (protectBeforeYmd && dYmd < protectBeforeYmd && /(→|※振替|確定：)/.test(prevCell)) {
        outVals.push([prevCell]); outBgs.push([oldColBgs[i][0]]);
      } else if (sTxt) {
        outVals.push([sTxt]); outBgs.push([null]);
      } else {
        outVals.push(['休']); outBgs.push(['#f3f3f3']);
      }
    }

    if (calRows > 0) {
      attSh.getRange(3, docCol, calRows, 1).setValues(outVals);
      attSh.getRange(3, docCol, calRows, 1).setBackgrounds(outBgs);
    }

    // 下部の月別・年間集計行（対象医師の列のみ）を更新
    const sumStart = 3 + calRows;
    if (lastRow >= sumStart) {
      const labels = attSh.getRange(sumStart, 1, lastRow - sumStart + 1, 1).getDisplayValues();
      const curSum = attSh.getRange(sumStart, docCol, lastRow - sumStart + 1, 1).getValues();
      for (let k = 0; k < labels.length; k++) {
        const lb = String(labels[k][0] || '').trim();
        if (monthly[lb]) curSum[k][0] = `${parseFloat(monthly[lb].h.toFixed(2))}h(${monthly[lb].d}日)`;
        else if (lb.indexOf('年間労働時間') !== -1) curSum[k][0] = `${parseFloat(totalHrs.toFixed(2))}h`;
        else if (lb.indexOf('年間勤務日数') !== -1) curSum[k][0] = `${totalDays}日`;
        else if (lb.indexOf('年間休日数') !== -1) curSum[k][0] = `${holCnt}日`;
      }
      attSh.getRange(sumStart, docCol, curSum.length, 1).setValues(curSum);
    }
  }

  // 差分拠点を抽出してカレンダー更新APIへピンポイント通知
  const changedLocations = extractChangedClinics_(oldShift, newShift);
  if (changedLocations.length > 0) {
    try {
      UrlFetchApp.fetch(`${ISHI_CALENDAR_API_URL_}?year=${fy}&targets=${encodeURIComponent(changedLocations.join(','))}`, {
        method: 'get', muteHttpExceptions: true, headers: { 'Authorization': 'Bearer ' + ScriptApp.getOAuthToken() }
      });
    } catch (e) {}
  }
  return { attSheetName: attSheetName, changedLocations: changedLocations };
}

function evalIshiDayShift_(dt, lines, isHol, hRule, isNy, nRule) {
  if (isHol && /(無|なし|×|不可)/.test(hRule)) return '';
  if (isNy && /(無|なし|×|不可)/.test(nRule)) return '';
  const dow = ['日', '月', '火', '水', '木', '金', '土'][dt.getDay()];
  const weekNum = Math.floor((dt.getDate() - 1) / 7) + 1;
  const out = [];

  lines.forEach(function(ln) {
    if (ln.indexOf(dow + '曜') === -1) return;
    let ok = ln.indexOf('毎週') !== -1;
    if (!ok) {
      const digits = ln.split(dow + '曜')[0].match(/\d/g);
      if (digits && digits.map(Number).indexOf(weekNum) !== -1) ok = true;
    }
    if (!ok) return;
    const loc = (ln.match(/(【.*?】)/) || ['', ''])[1];
    const tm = ln.match(/(\d{1,2})[:：](\d{2})\s*～\s*(\d{1,2})[:：](\d{2})/);
    if (tm) {
      const s = tm[2] === '00' ? String(parseInt(tm[1], 10)) : `${parseInt(tm[1], 10)}:${tm[2]}`;
      const e = tm[4] === '00' ? String(parseInt(tm[3], 10)) : `${parseInt(tm[3], 10)}:${tm[4]}`;
      out.push(`${loc}${s}-${e}`);
    }
  });
  return out.join('\n');
}

function calcIshiCellHours_(shiftText) {
  let tot = 0;
  String(shiftText || '').split('\n').forEach(function(s) {
    const m = s.match(/(\d{1,2})(?::(\d{2}))?-(\d{1,2})(?::(\d{2}))?/);
    if (!m) return;
    const sm = parseInt(m[1], 10) * 60 + (m[2] ? parseInt(m[2], 10) : 0);
    const em = parseInt(m[3], 10) * 60 + (m[4] ? parseInt(m[4], 10) : 0);
    const ov = Math.max(0, Math.min(em, 900) - Math.max(sm, 780));
    tot += Math.max(0, (em - sm - ov) / 60);
  });
  return tot;
}

function extractChangedClinics_(oldTxt, newTxt) {
  const set = {};
  const addFrom = t => (String(t || '').match(/【([^】]+)】/g) || []).forEach(m => { set[m.replace(/[【】]/g, '')] = true; });
  if (String(oldTxt || '').trim() !== String(newTxt || '').trim()) { addFrom(oldTxt); addFrom(newTxt); }
  return Object.keys(set);
}