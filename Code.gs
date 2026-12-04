/**
 * 《轉轉成長照護小幫手》Google Apps Script 完整雙向同步後端 (支援 新增 / 批次匯入 / 修改 / 刪除)
 *
 * 部署方式：
 * 1. 開啟 Google Sheets 對應的 Apps Script 專案，貼上並覆蓋原有程式碼，按儲存。
 * 2. 點擊右上角「部署」→「管理部署作業」→ 點擊鉛筆編輯 → 版本選擇「新版本」→ 點擊「部署」。
 *    (使用「管理部署作業 → 編輯 → 新版本」可沿用原本的 /exec 網址，無需更改前端！)
 */

const SHEET_SCHEMAS = {
  "喝奶與擠奶": ["紀錄ID", "時間", "類型", "奶類", "容量(ml)", "備註", "記錄人"],
  "大小便與體溫": ["紀錄ID", "時間", "類型", "小便量", "大便顏色", "大便性狀", "腋溫(°C)", "備註", "記錄人"],
  "睡眠與狀態": ["紀錄ID", "開始時間", "結束時間", "時長(分鐘)", "類型", "備註", "記錄人"],
  "歷史每日總表": [
    "紀錄ID", "日期", "星期", "體重(g)", "最高體溫(°C)", "最低體溫(°C)", "量體溫次數",
    "擠奶量(ml)", "擠奶次數", "喝奶量(ml)", "喝奶次數", "親餵次數", "親餵總分鐘",
    "小便次數", "大便次數", "資料來源", "備註"
  ]
};

const TIME_COLUMNS = { "時間": "yyyy-MM-dd HH:mm", "開始時間": "yyyy-MM-dd HH:mm", "結束時間": "yyyy-MM-dd HH:mm", "日期": "yyyy-MM-dd" };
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
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight("bold")
      .setBackground("#E0F2FE");
    sheet.setFrozenRows(1);
  }
  return { sheet: sheet, headers: headers };
}

function formatCellValue(header, val) {
  if (val === null || val === undefined) return "";
  if (val instanceof Date) {
    const fmt = TIME_COLUMNS[header] || "yyyy-MM-dd HH:mm";
    return Utilities.formatDate(val, TZ, fmt);
  }
  return val;
}

function prepareCellForWrite(header, val) {
  if (val === null || val === undefined) return "";
  if (TIME_COLUMNS[header] && typeof val === "string" && val.trim() !== "") {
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
    lock.waitLock(15000);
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

    if (action === "batchCreate") {
      const records = Array.isArray(payload.records) ? payload.records : [];
      if (records.length === 0) {
        return jsonOutput({ status: "success", action: "batchCreate", inserted: 0, skipped: 0 });
      }
      const existingIds = {};
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        const idVals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < idVals.length; i++) {
          const idStr = String(idVals[i][0] || "").trim();
          if (idStr) existingIds[idStr] = true;
        }
      }
      const rowsToInsert = [];
      let skipped = 0;
      for (let i = 0; i < records.length; i++) {
        const rec = records[i] || {};
        const recId = String(rec["紀錄ID"] || "").trim();
        if (recId && existingIds[recId]) {
          skipped++;
          continue;
        }
        if (recId) existingIds[recId] = true;
        rowsToInsert.push(headers.map(function(h) {
          return prepareCellForWrite(h, rec[h]);
        }));
      }
      if (rowsToInsert.length > 0) {
        sheet.getRange(sheet.getLastRow() + 1, 1, rowsToInsert.length, headers.length).setValues(rowsToInsert);
      }
      return jsonOutput({ status: "success", action: "batchCreate", inserted: rowsToInsert.length, skipped: skipped });
    }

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
