/**
 * ============================================================================
 * 02_PdfGenerator.gs : PDF帳票出力制御・Googleドライブ保存・台帳ステータス刻印
 * 対象システム       : 年収くん（HTML描画は 02B_PdfTemplate.gs に完全分離）
 * 設計鉄則           : 1ファイル165行以内 / 02B_PdfTemplate.gs と関数重複ゼロ
 * ============================================================================
 */

function exportPdfBySheetRow(fiscalYear, rowIndex, opts) {
  const fy = Number(fiscalYear) || new Date().getFullYear();
  const opt = opts || {};
  const saveToDrive = opt.saveToDrive !== false;
  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(`${fy}年度`);
  if (!sh) throw new Error(`シート「${fy}年度」が見つかりません。`);

  const lastCol = Math.max(YEAR_SHEET_HEADERS.length, sh.getLastColumn());
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const vals = sh.getRange(Number(rowIndex), 1, 1, lastCol).getValues()[0];

  const rowMap = {};
  headers.forEach((h, i) => { if (h) rowMap[h] = vals[i]; });

  const rawName = String(pickRowVal_(rowMap, ['医師名', '氏名']) || '').trim();
  if (!rawName) throw new Error(`${rowIndex}行目に医師名がありません。`);

  const statusStr = String(pickRowVal_(rowMap, ['ステータス']) || '');
  const isMidChange = !!opt.isMidChange || statusStr.indexOf('期中変更') !== -1;
  const prefixTag = isMidChange ? '【期中変更】' : '';

  const cleanNameNoSpace = rawName.replace(/^[●★◎▼\s]+/, '').replace(/[\s ]+/g, '');
  const suffix = opt.customSuffix ? `_${String(opt.customSuffix).trim().replace(/[\\/:*?"<>|]/g, '')}` : '';
  const fileName = `${prefixTag}${fy}${cleanNameNoSpace}_年収計算${suffix}.pdf`;

  // HTML組み立ては 02B_PdfTemplate.gs の buildPdfHtmlDocument_ を呼び出す
  const htmlStr = buildPdfHtmlDocument_(fy, rowIndex, rowMap, {
    isMidChange: isMidChange,
    midChangeDate: opt.midChangeDate || ''
  });
  const pdfBlob = Utilities.newBlob(htmlStr, MimeType.HTML, `${fileName}.html`)
    .getAs(MimeType.PDF)
    .setName(fileName);
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');

  if (!saveToDrive) {
    return {
      ok: true,
      savedToDrive: false,
      fileId: '',
      fileName: fileName,
      url: '',
      folderId: '',
      folderUrl: '',
      base64Pdf: Utilities.base64Encode(pdfBlob.getBytes()),
      updatedAt: nowStr
    };
  }

  const folder = getOrCreateYearPdfFolder_(fy);
  const folderUrl = folder.getUrl();
  const savedFile = saveOrOverwritePdfFile_(folder, fileName, pdfBlob);
  const fileUrl = savedFile.getUrl();
  const fileId = savedFile.getId();

  const pdfColIdx = headers.indexOf('年収計算PDF') + 1;
  const updColIdx = headers.indexOf('最終更新日時') + 1;
  const stColIdx = headers.indexOf('ステータス') + 1;
  if (pdfColIdx > 0) sh.getRange(Number(rowIndex), pdfColIdx).setValue(fileUrl);
  if (updColIdx > 0) sh.getRange(Number(rowIndex), updColIdx).setValue(nowStr);
  if (stColIdx > 0) {
    const nextStatus = isMidChange ? `【期中変更】${fy}年度計算・PDF保存済` : `${fy}年度計算・PDF保存済`;
    sh.getRange(Number(rowIndex), stColIdx).setValue(nextStatus);
  }

  return {
    ok: true,
    savedToDrive: true,
    fileId: fileId,
    fileName: fileName,
    url: fileUrl,
    folderId: folder.getId(),
    folderUrl: folderUrl,
    updatedAt: nowStr
  };
}

/** スプレッドシートメニューからの一括出力（未作成のみ出力＆4分30秒安全ガード付） */
function exportAllYearPdfs(fiscalYear) {
  const fy = Number(fiscalYear) || new Date().getFullYear();
  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(`${fy}年度`);
  if (!sh || sh.getLastRow() < 2) throw new Error(`${fy}年度シートに対象データがありません。`);

  const folder = getOrCreateYearPdfFolder_(fy);
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(YEAR_SHEET_HEADERS.length, sh.getLastColumn());
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const pdfIdx = headers.indexOf('年収計算PDF');
  const rows = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const startMs = Date.now();
  let count = 0, remaining = 0;

  for (let i = 0; i < rows.length; i++) {
    const docName = String(rows[i][2] || '').trim();
    if (!docName) continue;
    const hasPdf = pdfIdx >= 0 && String(rows[i][pdfIdx] || '').indexOf('http') === 0;
    if (hasPdf) continue;
    if (Date.now() - startMs > 270000) {
      remaining++;
      continue;
    }
    exportPdfBySheetRow(fy, i + 2, { saveToDrive: true });
    count++;
  }
  return {
    ok: true,
    fiscalYear: fy,
    exportedCount: count,
    remainingCount: remaining,
    folderId: folder.getId(),
    folderUrl: folder.getUrl()
  };
}

function exportAll2027Pdfs() { return exportAllYearPdfs(2027); }
function exportAll2026Pdfs() { return exportAllYearPdfs(2026); }

function saveOrOverwritePdfFile_(folder, fileName, pdfBlob) {
  const existing = [];
  const it = folder.getFilesByName(fileName);
  while (it.hasNext()) existing.push(it.next());

  if (existing.length > 0) {
    const primary = existing[0];
    for (let i = 1; i < existing.length; i++) {
      try { existing[i].setTrashed(true); } catch (e) {}
    }
    try {
      if (typeof Drive !== 'undefined' && Drive.Files && typeof Drive.Files.update === 'function') {
        Drive.Files.update({ name: fileName, mimeType: MimeType.PDF }, primary.getId(), pdfBlob, { supportsAllDrives: true });
        return DriveApp.getFileById(primary.getId());
      }
    } catch (e) {}
    primary.setTrashed(true);
  }
  return folder.createFile(pdfBlob);
}

function getOrCreateYearPdfFolder_(fy) {
  const cache = CacheService.getScriptCache();
  const cacheKey = `CAPS_PDF_FOLDER_${fy}`;
  const cachedId = cache.get(cacheKey);
  if (cachedId) {
    try { return DriveApp.getFolderById(cachedId); } catch (e) {}
  }

  let rootFolder = null;
  try {
    const cfg = getSystemConfig();
    const outCfg = cfg['帳票出力フォルダ'] || cfg['PDF出力先'] || cfg['出力フォルダ'];
    if (outCfg && outCfg.id) rootFolder = DriveApp.getFolderById(outCfg.id);
  } catch (e) {}

  if (!rootFolder) {
    try {
      const ssFile = DriveApp.getFileById(getHomeSpreadsheet().getId());
      const parents = ssFile.getParents();
      rootFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
    } catch (e) {
      rootFolder = DriveApp.getRootFolder();
    }
  }
  const f1 = getSubFolderOrCreate_(rootFolder, '帳票出力');
  const f2 = getSubFolderOrCreate_(f1, '年収計算');
  const target = getSubFolderOrCreate_(f2, `${fy}年度`);
  try { cache.put(cacheKey, target.getId(), 1800); } catch (e) {}
  return target;
}

function getSubFolderOrCreate_(parent, name) {
  if (parent.getName() === name) return parent;
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}