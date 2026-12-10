function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);
    const data = payload.data || {};
    const logs = data.logs || {};
    const syncedAt = payload.syncedAt || new Date().toISOString();

    const ss = SpreadsheetApp.getActiveSpreadsheet();

// 残薬記録シート
const stockSheet = ss.getSheetByName("stock_logs") || ss.insertSheet("stock_logs");
stockSheet.clearContents();
stockSheet.appendRow(["date", "diff", "stock_after", "note"]);

const stockLogs = Array.isArray(data.stockLogs) ? data.stockLogs : [];
if (stockLogs.length > 0) {
  const sRows = stockLogs.map(item => [
    item.date || "",
    item.diff ?? "",
    item.stockAfter ?? "",
    item.note || ""
  ]);
  stockSheet.getRange(2, 1, sRows.length, 4).setValues(sRows);
}
    // 1. 日別ログシートの更新
    let logSheet = ss.getSheetByName("logs");
    if (!logSheet) {
      logSheet = ss.insertSheet("logs");
    }
    logSheet.clearContents();
    logSheet.appendRow(["date", "status", "bleed"]);

    const sortedDates = Object.keys(logs).sort();
    if (sortedDates.length > 0) {
      const rows = sortedDates.map((d) => {
        const item = logs[d] || {};
        return [d, item.status || "", Boolean(item.bleed)];
      });
      logSheet.getRange(2, 1, rows.length, 3).setValues(rows);
    }

    // 2. バックアップ用JSONシートに追記
    let backupSheet = ss.getSheetByName("backup_json");
    if (!backupSheet) {
      backupSheet = ss.insertSheet("backup_json");
      backupSheet.appendRow(["synced_at", "stock", "next_visit_date", "json"]);
    }
    backupSheet.appendRow([
      syncedAt,
      data.stock ?? "",
      data.nextVisitDate || "",
      JSON.stringify(data)
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, count: sortedDates.length }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  
}

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const backupSheet = ss.getSheetByName("backup_json");
    if (!backupSheet) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, error: "backup_json not found" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const lastRow = backupSheet.getLastRow();
    if (lastRow < 2) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, error: "no backup rows" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // D列（4列目）にJSON文字列が入っている前提
    const jsonStr = backupSheet.getRange(lastRow, 4).getValue();
    return ContentService
      .createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
