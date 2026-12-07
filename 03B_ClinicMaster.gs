/**
 * ============================================================================
 * 03B_ClinicMaster.gs : 『正規表現 - 拠点名』完全動的読込（地域順・グループ継承対応）
 * 設計鉄則            : 1ファイル155行以内
 * ============================================================================
 */

var _clinicsCache = null;

function resolveClinicMasterSsId_(cfg) {
  const keys = ['正規表現', '拠点名', '拠点マスタ', '時給・拠点マスタ'];
  for (let i = 0; i < keys.length; i++) {
    if (cfg[keys[i]] && cfg[keys[i]].id) return cfg[keys[i]].id;
  }
  return '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs';
}

function extractPrefFromAddr_(rawAddr) {
  const m = String(rawAddr || '').trim().match(/^(東京都|北海道|(?:京都|大阪)府|.{2,3}県)/);
  return m ? m[1].replace(/[都府県]$/, '') : '';
}

function getServerRegionRank_(groupName, areaName) {
  const order = ['東京', '神奈川', '埼玉', '千葉', '茨城', '関西'];
  const kansai = ['大阪', '兵庫', '京都', '奈良', '滋賀', '和歌山'];
  const g = String(groupName || '').trim(), a = String(areaName || '').trim();
  if (g === '共通' || a === '共通') return 999;
  const idx = order.indexOf(g);
  if (idx !== -1) return idx + 1;
  if (a === '関西' || kansai.indexOf(g) !== -1) return order.indexOf('関西') + 1;
  return 50;
}

function parseOpenDateYmd_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy-MM-dd');
  }
  const m = String(val).normalize('NFKC').trim().match(/(20\d{2})[\/\-\.年]\s*(\d{1,2})[\/\-\.月]\s*(\d{1,2})/);
  return m ? (m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2)) : '';
}

function detectOpenDateColIndex_(headers, data) {
  const idx = headers.findIndex(function(c) { return /(開院|オープン|開設)/.test(c); });
  if (idx !== -1) return idx;
  let bestCol = -1, maxHits = 0;
  for (let col = 0; col < headers.length; col++) {
    let hits = 0;
    for (let r = 1; r < Math.min(data.length, 25); r++) { if (parseOpenDateYmd_(data[r][col])) hits++; }
    if (hits > maxHits && hits >= 3) { maxHits = hits; bestCol = col; }
  }
  return bestCol;
}

function extractCleanAliases_(rawVal, baseName) {
  const s = String(rawVal || '').normalize('NFKC').trim();
  if (!s || s === '【】') return [];
  const out = [];
  const pushUniq = function(v) {
    const t = String(v || '').trim();
    if (t && t !== baseName && out.indexOf(t) === -1) out.push(t);
  };
  pushUniq(s);
  const cleaned = s
    .replace(/※.*$/, '').replace(/^\d+\./, '').replace(/\([A-Z]\)$/i, '')
    .replace(/[【】\[\]()（）]/g, '').replace(/^キャップス(?:クリニック)?/, '')
    .replace(/(?:小児科|内科)$/, '').replace(/\d{4}$/, '').trim();
  pushUniq(cleaned);
  return out;
}

function getClinicsMasterBundle_() {
  if (_clinicsCache) return _clinicsCache;
  const cfg = getSystemConfig();
  const ss = SpreadsheetApp.openById(resolveClinicMasterSsId_(cfg));
  const sh = ss.getSheetByName('拠点名') || ss.getSheets()[0];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return { list: [], variationMap: {} };

  const h = data[0].map(function(c) { return String(c || '').normalize('NFKC').trim(); });
  const findCol = function(kw) { return h.findIndex(function(c) { return c.indexOf(kw) !== -1; }); };

  const iName = findCol('正規') !== -1 ? findCol('正規') : 0;
  const iId = findCol('クリニックNo'), iGroup = findCol('グループ'), iArea = findCol('エリア');
  const iSubj = findCol('診療科') !== -1 ? findCol('診療科') : findCol('科目');
  const iOpen = detectOpenDateColIndex_(h, data), iAddr = findCol('住所'), iClose = findCol('閉院');
  const varIndices = [];
  h.forEach(function(colName, idx) { if (colName.indexOf('表記') !== -1) varIndices.push(idx); });

  // 住所未記入の将来の新拠点向けに、同一拠点グループ（例: 関東第一）の都道府県を事前学習
  const groupPrefHint = {};
  for (let i = 1; i < data.length; i++) {
    const gRaw = iGroup >= 0 ? String(data[i][iGroup] || '').normalize('NFKC').trim() : '';
    const pref = iAddr >= 0 ? extractPrefFromAddr_(data[i][iAddr]) : '';
    if (gRaw && pref && !groupPrefHint[gRaw]) groupPrefHint[gRaw] = pref;
  }

  const byBaseMap = {}, list = [], variationMap = {}, areaOrder = {}, groupOrder = {};
  let areaSeq = 1, groupSeq = 10;

  for (let i = 1; i < data.length; i++) {
    const rawName = String(data[i][iName] || '').normalize('NFKC').replace(/[【】\[\]]/g, '').trim();
    if (!rawName) continue;

    const rowAliases = [];
    varIndices.forEach(function(vIdx) {
      extractCleanAliases_(data[i][vIdx], rawName).forEach(function(al) {
        variationMap[al] = rawName;
        if (rowAliases.indexOf(al) === -1) rowAliases.push(al);
      });
    });

    const subj = (iSubj >= 0 && data[i][iSubj]) ? String(data[i][iSubj]).normalize('NFKC').trim() : '小児科';
    const rowOpenDate = iOpen >= 0 ? parseOpenDateYmd_(data[i][iOpen]) : '';

    if (byBaseMap[rawName]) {
      if (byBaseMap[rawName].subjs.indexOf(subj) === -1) byBaseMap[rawName].subjs.push(subj);
      if (!byBaseMap[rawName].openDate && rowOpenDate) byBaseMap[rawName].openDate = rowOpenDate;
      rowAliases.forEach(function(al) { if (byBaseMap[rawName].aliases.indexOf(al) === -1) byBaseMap[rawName].aliases.push(al); });
      continue;
    }

    const isHidden = rawName.toUpperCase() === 'MQC';
    const rawArea = iArea >= 0 ? String(data[i][iArea] || '').normalize('NFKC').trim() : '';
    const rawGroup = iGroup >= 0 ? String(data[i][iGroup] || '').normalize('NFKC').trim() : '';
    const addrPref = (iAddr >= 0 ? extractPrefFromAddr_(data[i][iAddr]) : '') || groupPrefHint[rawGroup] || '';

    let area = isHidden ? '共通' : (rawArea || addrPref || 'その他');
    let group = isHidden ? '共通' : ((addrPref && (!rawGroup || (rawArea && rawGroup.indexOf(rawArea) === 0))) ? addrPref : (rawGroup || addrPref || area));

    if (!areaOrder[area]) areaOrder[area] = isHidden ? 999 : areaSeq++;
    const stdRank = getServerRegionRank_(group, area);
    if (!groupOrder[group]) groupOrder[group] = stdRank < 50 ? stdRank : groupSeq++;

    const entry = {
      id: iId >= 0 ? String(data[i][iId] || '').replace(/\D/g, '') : '',
      base: rawName, aliases: rowAliases, area: area, group: group,
      areaRank: areaOrder[area], groupRank: groupOrder[group],
      subj: subj, subjs: [subj], openDate: rowOpenDate, isHidden: isHidden,
      closeHour: (iClose >= 0 && Number(data[i][iClose])) ? Number(data[i][iClose]) : 21
    };
    byBaseMap[rawName] = entry;
    list.push(entry);
  }

  list.sort(function(a, b) {
    return (a.groupRank - b.groupRank) || a.base.localeCompare(b.base, 'ja');
  });

  _clinicsCache = { list: list, byBaseMap: byBaseMap, variationMap: variationMap };
  return _clinicsCache;
}

function getClinicsMaster() {
  return getClinicsMasterBundle_().list;
}