const SHEET_NAME = "Lidlar";

function doPost(e) {
  let params = {};
  if (e && e.parameter && Object.keys(e.parameter).length > 0) {
    params = e.parameter;
  } else if (e && e.postData && e.postData.contents) {
    try {
      params = JSON.parse(e.postData.contents);
    } catch (_) {}
  }

  const cache = CacheService.getScriptCache();
  const leadId = (params.lead_id || "").trim();
  if (leadId && cache.get("lid_" + leadId)) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, deduped: true }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(28000);

  try {
    if (leadId && cache.get("lid_" + leadId)) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, deduped: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
    }

    if (!cache.get("eg_headers_v1") && sheet.getLastRow() === 0) {
      const headers = [
        "T/r",
        "Ism",
        "Telefon raqami",
        "Sana va vaqt",
        "Loyiha"
      ];
      sheet.appendRow(headers);
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground("#143D32");
      headerRange.setFontColor("#FFFFFF");
      headerRange.setFontWeight("bold");
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 55);
      sheet.setColumnWidth(2, 185);
      sheet.setColumnWidth(3, 175);
      sheet.setColumnWidth(4, 165);
      sheet.setColumnWidth(5, 165);
      cache.put("eg_headers_v1", "1", 21600);
    }

    const tashkentTime = Utilities.formatDate(new Date(), "Asia/Tashkent", "dd.MM.yyyy HH:mm:ss");
    const name = (params.name || "").trim();
    const phone = (params.phone || params.raw_phone || "").trim();

    sheet.appendRow([
      "=ROW()-1",
      name,
      "'" + phone,
      tashkentTime,
      params.project || "Eco Garden Denov"
    ]);

    if (leadId) {
      cache.put("lid_" + leadId, "1", 21600);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(error) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService
    .createTextOutput("Eco Garden Denov webhook OK")
    .setMimeType(ContentService.MimeType.TEXT);
}
