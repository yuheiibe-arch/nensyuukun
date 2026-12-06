/**
 * ============================================================================
 * 03C_ScheduleAnalyzer.gs : 医師情報シートからの既存シフト（埋まり枠）解析モジュール
 * 対象システム            : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則                : 1ファイル120行以内 / 年度ハードコード排除
 * ============================================================================
 */

function getBusyShiftsData() {
  const bundle = getClinicsMasterBundle_();
  const bases = bundle.list;
  const variationMap = bundle.variationMap;
  const sortedAliases = Object.keys(variationMap).sort(function(a, b) { return b.length - a.length; });

  const cfg = getSystemConfig();
  const ishiCfg = cfg['医師情報'] || cfg['医師情報ソース'];
  const ishiId = (ishiCfg && ishiCfg.id) ? ishiCfg.id : '1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA';

  const minTargetYear = new Date().getFullYear() - 1;
  const extSs = SpreadsheetApp.openById(ishiId);
  const busyShifts = [];
  const timeRegex = /(?:第\d[・\d]*)?[^\d]*?([月火水木金土日])(?:曜|曜日)[^\d]*?(\d{1,2})[:時]\d{0,2}\s*[～~-〜]\s*(\d{1,2})[:時]\d{0,2}/g;
  const periodRegex = /(20\d{2})[\/\-年]([0-1]?\d)[\/\-月]([0-3]?\d)日?\s*[～~-〜]\s*(20\d{2})[\/\-年]([0-1]?\d)[\/\-月]([0-3]?\d)日?/g;

  extSs.getSheets().forEach(function(sheet) {
    const sName = String(sheet.getName()).normalize('NFKC').trim();
    const match = sName.match(/(常勤|定期非常勤|非常勤).*?(\d{4})/);
    if (!match) return;

    const type = match[1] === '非常勤' ? '定期非常勤' : match[1];
    const sheetYear = match[2];
    if (Number(sheetYear) < minTargetYear) return;

    const data = sheet.getDataRange().getDisplayValues();
    if (data.length < 2) return;

    let nameIdx = -1, noteIdx = -1, retireIdx = -1, subjIdx = -1, startRow = 1;
    for (let r = 0; r < Math.min(5, data.length); r++) {
      nameIdx = data[r].findIndex(function(h) { return h.indexOf('医師名') !== -1 || h.indexOf('氏名') !== -1; });
      noteIdx = data[r].findIndex(function(h) { return h.indexOf('勤務備考（休憩あり）') !== -1 || h.indexOf('勤務備考') !== -1; });
      retireIdx = data[r].findIndex(function(h) { return h.indexOf('退職日') !== -1; });
      subjIdx = data[r].findIndex(function(h) { return h.indexOf('専門') !== -1 || h.indexOf('科目') !== -1; });
      if (nameIdx !== -1 && noteIdx !== -1) { startRow = r + 1; break; }
    }
    if (nameIdx === -1 || noteIdx === -1) return;

    for (let i = startRow; i < data.length; i++) {
      const docName = String(data[i][nameIdx] || '').normalize('NFKC').trim();
      let note = String(data[i][noteIdx] || '').normalize('NFKC');
      const docSubj = subjIdx !== -1 ? String(data[i][subjIdx] || '').normalize('NFKC').trim() : '';
      if (!docName || !note || note.indexOf('別表参照') !== -1) continue;

      sortedAliases.forEach(function(al) { note = note.split(al).join(variationMap[al]); });

      let retireDate = '';
      if (retireIdx !== -1 && data[i][retireIdx]) {
        const rm = String(data[i][retireIdx]).match(/(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})/);
        if (rm) retireDate = rm[1] + '-' + ('0' + rm[2]).slice(-2) + '-' + ('0' + rm[3]).slice(-2);
      }

      const mentioned = bases.filter(function(b) { return !b.isHidden && note.indexOf(b.base) !== -1; });
      if (!mentioned.length) continue;

      let m;
      timeRegex.lastIndex = 0;
      while ((m = timeRegex.exec(note)) !== null) {
        const endPos = timeRegex.lastIndex;
        let targetBase = mentioned[0].base, latestPos = -1;
        mentioned.forEach(function(b) {
          const pos = note.lastIndexOf(b.base, endPos);
          if (pos > latestPos) { latestPos = pos; targetBase = b.base; }
        });

        const shiftSubj = (docSubj.indexOf('内科') !== -1 || note.substring(Math.max(0, latestPos - 2), endPos).indexOf('内科') !== -1)
          ? '内科' : '小児科';

        let shiftEnd = '', pm;
        periodRegex.lastIndex = 0;
        const beforeTxt = note.substring(0, endPos);
        while ((pm = periodRegex.exec(beforeTxt)) !== null) {
          shiftEnd = pm[4] + '-' + ('0' + pm[5]).slice(-2) + '-' + ('0' + pm[6]).slice(-2);
        }

        busyShifts.push({
          year: String(sheetYear), base: targetBase, subj: shiftSubj, day: m[1],
          startH: parseInt(m[2], 10), endH: parseInt(m[3], 10),
          isParttime: type.indexOf('非常勤') !== -1, note: type + ': ' + docName,
          retireDate: retireDate, shiftEnd: shiftEnd
        });
      }
    }
  });
  return busyShifts;
}