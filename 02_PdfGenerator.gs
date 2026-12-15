/**
 * ============================================================================
 * 02_PdfGenerator.gs : PDF帳票出力・ドライブ保存・途中再開キュー・ステータス刻印
 * 対象システム       : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則           : 1ファイル190行以内（300行上限厳守・HTML描画は02Bへ分離）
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
      ok: true, savedToDrive: false, fileId: '', fileName: fileName,
      url: '', folderId: '', folderUrl: '',
      base64Pdf: Utilities.base64Encode(pdfBlob.getBytes()), updatedAt: nowStr
    };
  }

  const folder = getOrCreateYearPdfFolder_(fy);
  const folderUrl = folder.getUrl();
  const savedFile = saveOrOverwritePdfFile_(folder, fileName, pdfBlob);
  const fileUrl = savedFile.getUrl();
  const fileId = savedFile.getId();

  const statusColIdx = headers.indexOf('ステータス') + 1;
  const pdfColIdx = headers.indexOf('年収計算PDF') + 1;
  const updColIdx = headers.indexOf('最終更新日時') + 1;
  if (statusColIdx > 0 && !isMidChange) {
    sh.getRange(Number(rowIndex), statusColIdx).setValue(`${fy}年度年収計算・PDF保存済`);
  }
  if (pdfColIdx > 0) sh.getRange(Number(rowIndex), pdfColIdx).setValue(fileUrl);
  if (updColIdx > 0) sh.getRange(Number(rowIndex), updColIdx).setValue(nowStr);

  return {
    ok: true, savedToDrive: true, fileId: fileId, fileName: fileName,
    url: fileUrl, folderId: folder.getId(), folderUrl: folderUrl, updatedAt: nowStr
  };
}

/**
 * タイムアウト防止＆途中再開保険用：対象年度のPDF出力キューを取得
 * onlyMissing=true の場合、すでに「年収計算PDF」列にURLがある医師を自動スキップ
 */
function getPdfBatchQueue(fiscalYear, onlyMissing) {
  const fy = Number(fiscalYear) || new Date().getFullYear();
  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(`${fy}年度`);
  if (!sh || sh.getLastRow() < 2) {
    return { ok: true, fiscalYear: fy, folderUrl: '', totalCount: 0, doneCount: 0, queue: [] };
  }
  const folder = getOrCreateYearPdfFolder_(fy);
  const rows = loadYearContracts(fy);
  let doneCount = 0;
  const queue = [];

  rows.forEach(function(r) {
    const pdfUrl = String(r['年収計算PDF'] || '').trim();
    const hasPdf = /^https?:\/\//.test(pdfUrl);
    if (hasPdf) doneCount++;
    if (!onlyMissing || !hasPdf) {
      queue.push({
        rowIndex: r.rowIndex,
        medNo: String(r['医籍番号'] || ''),
        name: String(r['医師名'] || ''),
        mainClinic: String(r['主務拠点'] || ''),
        pdfUrl: pdfUrl
      });
    }
  });

  return {
    ok: true,
    fiscalYear: fy,
    folderId: folder.getId(),
    folderUrl: folder.getUrl(),
    totalCount: rows.length,
    doneCount: doneCount,
    queue: queue
  };
}

/** スプシ上メニューからの実行用（4分40秒経過時点で安全中断し、次回未完了分から再開） */
function exportAllYearPdfs(fiscalYear, optOnlyMissing) {
  const startMs = Date.now();
  const fy = Number(fiscalYear) || new Date().getFullYear();
  const onlyMiss = optOnlyMissing !== false;
  const info = getPdfBatchQueue(fy, onlyMiss);
  if (!info.totalCount) throw new Error(`${fy}年度シートに対象データがありません。`);

  let count = 0, interrupted = false;
  for (let i = 0; i < info.queue.length; i++) {
    if (Date.now() - startMs > 280000) { interrupted = true; break; }
    exportPdfBySheetRow(fy, info.queue[i].rowIndex, { saveToDrive: true });
    count++;
  }
  return {
    ok: true, fiscalYear: fy, exportedCount: count,
    remainingCount: info.queue.length - count, interrupted: interrupted,
    folderId: info.folderId, folderUrl: info.folderUrl
  };
}

function exportAll2027Pdfs() { return exportAllYearPdfs(2027, true); }
function exportAll2026Pdfs() { return exportAllYearPdfs(2026, true); }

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
  return getSubFolderOrCreate_(f2, `${fy}年度`);
}

function getSubFolderOrCreate_(parent, name) {
  if (parent.getName() === name) return parent;
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}