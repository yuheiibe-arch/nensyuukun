/**
 * ============================================================================
 * 03B_ClinicMaster.gs : 『正規表現 - 拠点名』シート完全動的読込（開院日列自動検出対応）
 * 対象システム        : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則            : 1ファイル160行以内 / 列名表記揺れ・Date型完全吸収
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

function resolveAreaAndGroupDynamic_(rawArea, rawGroup, rawAddr) {
  let a = String(rawArea || '').trim();
  let g = String(rawGroup || '').trim();
  const addr = String(rawAddr || '').trim();

  const prefMatch = addr.match(/^(東京都|北海道|(?:京都|大阪)府|.{2,3}県)/);
  const addrPref = prefMatch ? prefMatch[1].replace(/[都府県]$/, '') : '';

  if (!a) {
    if (g === '大阪' || g === '関西' || /^(大阪|兵庫|京都|奈良|滋賀|和歌山)$/.test(addrPref)) a = '関西';
    else if (g === '福岡' || g === '九州' || /^(福岡|佐賀|長崎|熊本|大分|宮崎|鹿児島|沖縄)$/.test(addrPref)) a = '九州';
    else a = '関東';
  }

  if (g.indexOf('関東') === 0) g = '東京';
  if (!g) g = addrPref || a;

  return { area: a, group: g };
}

/** セル値（Date型または文字列）を確実に YYYY-MM-DD へ正規化する */
function parseOpenDateYmd_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy-MM-dd');
  }
  const s = String(val).normalize('NFKC').trim();
  const m = s.match(/(20\d{2})[\/\-\.年]\s*(\d{1,2})[\/\-\.月]\s*(\d{1,2})/);
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

/** ヘッダー名および実データ行の日付形式から「開院日」列のインデックスを確実に特定する */
function detectOpenDateColIndex_(headers, data) {
  // 1. 明確なキーワード優先
  let idx = headers.findIndex(function(c) { return /(開院|オープン|開設)/.test(c); });
  if (idx !== -1) return idx;

  // 2. 「日」を含む列（例: PDF上で「日」となっている列）のうち、日付データが入っている列を検証
  for (let col = 0; col < headers.length; col++) {
    if (headers[col] === '日' || headers[col].indexOf('日') !== -1) {
      let dateHits = 0;
      for (let r = 1; r < Math.min(data.length, 15); r++) {
        if (parseOpenDateYmd_(data[r][col])) dateHits++;
      }
      if (dateHits >= 2) return col;
    }
  }

  // 3. フォールバック：全列を走査し、過半数の行に YYYY-MM-DD 日付が入っている列を自動検出
  let bestCol = -1, maxHits = 0;
  const sampleLimit = Math.min(data.length, 25);
  for (let col = 0; col < headers.length; col++) {
    let hits = 0;
    for (let r = 1; r < sampleLimit; r++) {
      if (parseOpenDateYmd_(data[r][col])) hits++;
    }
    if (hits > maxHits && hits >= 3) {
      maxHits = hits;
      bestCol = col;
    }
  }
  return bestCol;
}

/** 『正規表現 - 拠点名』シートから拠点一覧・開院日・表記揺れ辞書を構築 */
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
  const iId = findCol('クリニックNo');
  const iGroup = findCol('グループ');
  const iArea = findCol('エリア');
  const iSubj = findCol('科目');
  const iOpen = detectOpenDateColIndex_(h, data);
  const iAddr = findCol('住所');
  const iClose = findCol('閉院');
  const varIndices = [];
  h.forEach(function(colName, idx) {
    if (colName.indexOf('表記') !== -1) varIndices.push(idx);
  });

  const byBaseMap = {};
  const list = [];
  const variationMap = {};
  const areaOrder = {}, groupOrder = {};
  let areaSeq = 1, groupSeq = 1;

  for (let i = 1; i < data.length; i++) {
    const rawName = String(data[i][iName] || '').normalize('NFKC').replace(/[【】\[\]]/g, '').trim();
    if (!rawName) continue;

    varIndices.forEach(function(vIdx) {
      const v = String(data[i][vIdx] || '').normalize('NFKC').trim();
      if (v && v !== '【】' && v !== rawName) variationMap[v] = rawName;
    });

    const subj = (iSubj >= 0 && data[i][iSubj]) ? String(data[i][iSubj]).normalize('NFKC').trim() : '小児科';
    const rowOpenDate = iOpen >= 0 ? parseOpenDateYmd_(data[i][iOpen]) : '';

    if (byBaseMap[rawName]) {
      if (byBaseMap[rawName].subjs.indexOf(subj) === -1) byBaseMap[rawName].subjs.push(subj);
      if (!byBaseMap[rawName].openDate && rowOpenDate) byBaseMap[rawName].openDate = rowOpenDate;
      continue;
    }

    const rawGroup = iGroup >= 0 ? String(data[i][iGroup] || '').normalize('NFKC').trim() : '';
    const rawArea = iArea >= 0 ? String(data[i][iArea] || '').normalize('NFKC').trim() : '';
    const rawAddr = iAddr >= 0 ? String(data[i][iAddr] || '').normalize('NFKC').trim() : '';
    const isHidden = rawName.toUpperCase() === 'MQC';
    const locMeta = isHidden ? { area: '共通', group: '共通' } : resolveAreaAndGroupDynamic_(rawArea, rawGroup, rawAddr);

    if (!areaOrder[locMeta.area]) areaOrder[locMeta.area] = isHidden ? 999 : areaSeq++;
    if (!groupOrder[locMeta.group]) groupOrder[locMeta.group] = isHidden ? 999 : groupSeq++;

    const closeHour = (iClose >= 0 && Number(data[i][iClose])) ? Number(data[i][iClose]) : (rawName.indexOf('北葛西') !== -1 ? 20 : 21);

    const entry = {
      id: iId >= 0 ? String(data[i][iId] || '').replace(/\D/g, '') : '',
      base: rawName, area: locMeta.area, group: locMeta.group,
      areaRank: areaOrder[locMeta.area], groupRank: groupOrder[locMeta.group],
      subj: subj, subjs: [subj], openDate: rowOpenDate, isHidden: isHidden, closeHour: closeHour
    };
    byBaseMap[rawName] = entry;
    list.push(entry);
  }

  list.sort(function(a, b) {
    if (a.areaRank !== b.areaRank) return a.areaRank - b.areaRank;
    if (a.groupRank !== b.groupRank) return a.groupRank - b.groupRank;
    return a.base.localeCompare(b.base, 'ja');
  });

  _clinicsCache = { list: list, byBaseMap: byBaseMap, variationMap: variationMap };
  return _clinicsCache;
}

function getClinicsMaster() {
  return getClinicsMasterBundle_().list;
}