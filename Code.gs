/**
 * 《轉轉成長照護小幫手》Google Apps Script 完整雙向同步後端 (支援 新增 / 修改 / 刪除)
 *
 * 部署方式：
 * 1. 開啟 Google Sheets 對應的 Apps Script 專案，貼上並覆蓋原有程式碼，按儲存。
 * 2. 點擊右上角「部署」→「管理部署作業」→ 點擊鉛筆編輯 → 版本選擇「新版本」→ 點擊「部署」。
 *    (或點「新增部署作業」→ 類型選「網頁應用程式」→ 執行身分「我」→ 誰可以存取「所有人」)
 *    注意：使用「管理部署作業 → 編輯 → 新版本」可沿用原本的 /exec 網址，無需更改前端！
 */

const SHEET_SCHEMAS = {
  "喝奶與擠奶": ["紀錄ID", "時間", "類型", "奶類", "容量(ml)", "備註", "記錄人"],
  "大小便與體溫": ["紀錄ID", "時間", "類型", "小便量", "大便顏色", "大便性狀", "腋溫(°C)", "備註", "記錄人"],
  "睡眠與狀態": ["紀錄ID", "開始時間", "結束時間", "時長(分鐘)", "類型", "備註", "記錄人"]
};

const TIME_COLUMNS = { "時間": true, "開始時間": true, "結束時間": true };
const TZ = "Asia/Taipei";

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet(ss, sheetName) {
  const headers = SHEET_SCHEMAS[sheetName];
  if (!headers) {
    throw new Error("未知的工作表名稱：" + sheetName);
  }
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  }
  return { sheet: sheet, headers: headers };
}

function formatCellValue(header, val) {
  if (val === null || val === undefined) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, TZ, "yyyy-MM-dd HH:mm");
  }
  return val;
}

function prepareCellForWrite(header, val) {
  if (val === null || val === undefined) return "";
  if (TIME_COLUMNS[header] && typeof val === "string" && val.trim() !== "") {
    // 加上單引號前綴以純文字寫入，避免 Google Sheets 自動轉換時區
    return "'" + val.trim();
  }
  return val;
}

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = {};

    Object.keys(SHEET_SCHEMAS).forEach(function(sheetName) {
      const info = getOrCreateSheet(ss, sheetName);
      const sheet = info.sheet;
      const values = sheet.getDataRange().getValues();
      if (values.length <= 1) {
        data[sheetName] = [];
        return;
      }
      const sheetHeaders = values[0];
      const rows = [];
      for (let i = values.length - 1; i >= 1; i--) {
        const row = values[i];
        const idVal = String(row[0] || "").trim();
        if (!idVal || idVal === "紀錄ID") continue;
        const obj = {};
        for (let j = 0; j < sheetHeaders.length; j++) {
          const h = String(sheetHeaders[j]);
          obj[h] = formatCellValue(h, row[j]);
        }
        rows.push(obj);
      }
      data[sheetName] = rows;
    });

    return jsonOutput({ status: "success", data: data });
  } catch (err) {
    return jsonOutput({ status: "error", message: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const bodyText = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const payload = JSON.parse(bodyText);
    const sheetName = payload.sheet;
    const action = payload.action || "create";
    const record = payload.record || {};
    const targetId = String(payload.id || record["紀錄ID"] || "").trim();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const info = getOrCreateSheet(ss, sheetName);
    const sheet = info.sheet;
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);

    if (action === "create") {
      const rowValues = headers.map(function(h) {
        return prepareCellForWrite(h, record[h]);
      });
      sheet.appendRow(rowValues);
      return jsonOutput({ status: "success", action: "create", id: targetId });
    }

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return jsonOutput({ status: "error", message: "找不到對應紀錄ID：" + targetId });
    }

    const idColumn = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

    if (action === "update") {
      let updated = false;
      for (let i = idColumn.length - 1; i >= 0; i--) {
        if (String(idColumn[i][0]).trim() === targetId) {
          const rowIndex = i + 2;
          const rowValues = headers.map(function(h) {
            return prepareCellForWrite(h, record[h]);
          });
          sheet.getRange(rowIndex, 1, 1, headers.length).setValues([rowValues]);
          updated = true;
          break;
        }
      }
      if (!updated) {
        return jsonOutput({ status: "error", message: "找不到欲修改的紀錄ID：" + targetId });
      }
      return jsonOutput({ status: "success", action: "update", id: targetId });
    }

    if (action === "delete") {
      let deletedCount = 0;
      // 由下往上刪除，避免列號位移
      for (let i = idColumn.length - 1; i >= 0; i--) {
        if (String(idColumn[i][0]).trim() === targetId) {
          sheet.deleteRow(i + 2);
          deletedCount++;
        }
      }
      if (deletedCount === 0) {
        return jsonOutput({ status: "error", message: "找不到欲刪除的紀錄ID：" + targetId });
      }
      return jsonOutput({ status: "success", action: "delete", id: targetId, deletedCount: deletedCount });
    }

    return jsonOutput({ status: "error", message: "不支援的操作：" + action });
  } catch (err) {
    return jsonOutput({ status: "error", message: String(err) });
  } finally {
    lock.releaseLock();
  }
}
