/**
 * 《Janine 產後照護小幫手》Google Apps Script 雙向同步後端 (支援 新增 / 修改 / 刪除)
 *
 * 部署步驟：
 * 1. 新建一份 Google 試算表（例如命名為《Janine 產後照護紀錄》）。
 * 2. 點選上方選單「擴充功能」→「Apps Script」，將本檔案完整內容貼入並覆蓋原程式碼，按 Ctrl+S 儲存。
 * 3. 點選右上角「部署」→「新增部署作業」：
 *    - 類型：網頁應用程式
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 4. 點擊「部署」並授權，將產生的 https://script.google.com/macros/s/.../exec 網址複製貼給我，
 *    我會幫您直接寫入前端並推送到 GitHub Pages！
 *
 * 後續若需更新此腳本：請點「部署」→「管理部署作業」→ 鉛筆編輯 → 版本選「新版本」→「部署」，即可沿用相同網址。
 */

const SHEET_SCHEMAS = {
  "身材與體態": [
    "紀錄ID",
    "時間",
    "體重(kg)",
    "體脂率(%)",
    "腰圍(cm)",
    "臀圍(cm)",
    "備註"
  ],
  "恢復與作息": [
    "紀錄ID",
    "時間",
    "紀錄類型",
    "睡眠時數(hr)",
    "睡眠品質",
    "腰背骨盆痠痛(1-5)",
    "情緒疲勞(1-5)",
    "產後運動",
    "補品紀錄",
    "飲水量(ml)",
    "備註"
  ]
};

const TIME_COLUMNS = { "時間": true };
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
      .setBackground("#F8E3E7");
    sheet.setFrozenRows(1);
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
    // 以純文字寫入避免 Google Sheets 自動轉換 UTC 時區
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
