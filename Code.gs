// 完整抓所有原始資料

function extractSLOEmails() {
  const label = GmailApp.getUserLabelByName("1_EC service/SLO alerts");
			   
  if (!label) throw new Error("❌ 找不到 Gmail 標籤");
   

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("原始資料");
			   
  if (!sheet) throw new Error("❌ 找不到工作表");
   

  sheet.clearContents();
  sheet.appendRow(["服務名稱", "收件日期", "messageId"]);

  const batchSize = 100;
  let start = 0;
  let threads;

  do {
    threads = label.getThreads(start, batchSize);
																		 

    for (const thread of threads) {
      const messages = thread.getMessages();
      for (const message of messages) {
        const subject = message.getSubject();
        const date = message.getDate();
        const match = subject.match(/^slo fail(?:ed)?:\s*(.+)$/i);
        if (match) {
          const service = match[1].trim();
          const formattedDate = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
          const messageId = message.getId();
          sheet.appendRow([service, formattedDate, messageId]);
        }
      }
    }

    start += threads.length;
  } while (threads.length === batchSize);

  // ✅ 依日期遞減排序
  const lastRow = sheet.getLastRow();
  if (lastRow > 2) {
    sheet.getRange(2, 1, lastRow - 1, 3).sort({ column: 2, ascending: false });
  }

  Logger.log("✅ 完成所有信件擷取");
}


// 只新增最近 7 天資料

function appendNewSLOEmails() {
  const label = GmailApp.getUserLabelByName("1_EC service/SLO alerts");
			   
  if (!label) throw new Error("❌ 找不到 Gmail 標籤");
   

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("原始資料");
			   
  if (!sheet) throw new Error("❌ 找不到工作表");
   

  const existingData = sheet.getDataRange().getValues();
  const existingMessageIds = new Set(
    existingData.slice(1).map(row => row[2]) // 取第三欄 messageId
  );

  const now = new Date();
  const sevenDaysAgo = new Date(now);
  sevenDaysAgo.setDate(now.getDate() - 7);

  const batchSize = 100;
  let start = 0;
  let threads;

  do {
    threads = label.getThreads(start, batchSize);
    for (const thread of threads) {
      const messages = thread.getMessages();
      for (const message of messages) {
        const date = message.getDate();
        if (date < sevenDaysAgo) continue;

        const subject = message.getSubject();
        const match = subject.match(/^slo fail(?:ed)?:\s*(.+)$/i);
        if (match) {
          const service = match[1].trim();
          const formattedDate = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
          const messageId = message.getId();

          if (!existingMessageIds.has(messageId)) {
            sheet.appendRow([service, formattedDate, messageId]);
            existingMessageIds.add(messageId);
          }
        }
      }
    }
    start += threads.length;
  } while (threads.length === batchSize);

  // ✅ 依日期遞減排序
  const lastRow = sheet.getLastRow();
  if (lastRow > 2) {
										
    sheet.getRange(2, 1, lastRow - 1, 3).sort({ column: 2, ascending: false });
  }

  Logger.log("✅ 新增信件擷取完成（近 7 天內）");
}

// 整理週記錄

function calculateWeeklyStats() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("原始資料");
  const statSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("統計結果");
  statSheet.clearContents();
  statSheet.appendRow(["年份", "週數", "週期", "服務名稱", "出現次數"]);

  const data = sheet.getDataRange().getValues();
  const counts = {};
  const weekRanges = {};

  for (let i = 1; i < data.length; i++) {
    const [service, dateStr] = data[i];
    if (!service || !dateStr) continue;

    const date = new Date(dateStr);
    const year = date.getFullYear();
    const week = getWeekNumber(date);
    const rangeKey = `${year}-${week}`;

    const keyObj = { year, week, service };
    const rawKey = JSON.stringify(keyObj);
    counts[rawKey] = (counts[rawKey] || 0) + 1;

    if (!weekRanges[rangeKey]) {
      weekRanges[rangeKey] = getWeekDateRange(date);
    }
  }

  for (const rawKey in counts) {
    const { year, week, service } = JSON.parse(rawKey);
    const rangeText = weekRanges[`${year}-${week}`];
    statSheet.appendRow([year, `第${week}週`, rangeText, service, counts[rawKey]]);
  }

  // ✅ 排序：依週期範圍（第 3 欄）由新到舊
  const lastRow = statSheet.getLastRow();
  if (lastRow > 2) {
    statSheet.getRange(2, 1, lastRow - 1, 5)
             .sort({ column: 3, ascending: false });
  }

  Logger.log("✅ 統計與排序完成");
}


function getWeekNumber(d) {
  d = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil(((d - yearStart) / 86400000 + 1) / 7);
  return weekNo;
}

function getWeekDateRange(date) {
  const day = date.getDay() || 7; // 1 = Monday, 7 = Sunday
  const monday = new Date(date);
  monday.setDate(date.getDate() - day + 1);
  const sunday = new Date(monday);
  sunday.setDate(monday.getDate() + 6);
  return `${formatDate(monday)} ~ ${formatDate(sunday)}`;
}

function formatDate(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

// 看 label 格式

function listGmailLabels() {
  const labels = GmailApp.getUserLabels();
  for (const label of labels) {
    Logger.log(label.getName());
  }
}

// Debug 沒收到信

function debugAndAppendNewSLOEmails() {
  const label = GmailApp.getUserLabelByName("1_EC service/SLO alerts");
  if (!label) {
    Logger.log("❌ 找不到標籤：1_EC service/SLO alerts");
    return;
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("原始資料");
  if (!sheet) {
    Logger.log("❌ 找不到工作表：原始資料");
    return;
  }

  const existingData = sheet.getDataRange().getValues();
  const existingKeys = new Set(
    existingData.slice(1).map(row => `${row[0]}_${row[1]}`)
  );

  const now = new Date();
  const sevenDaysAgo = new Date(now);
  sevenDaysAgo.setDate(now.getDate() - 7);

  const batchSize = 100;
  let start = 0;
  let threads;

  Logger.log("📌 開始擷取近 7 天信件");
  do {
    threads = label.getThreads(start, batchSize);

    for (const thread of threads) {
      const messages = thread.getMessages();
      for (const message of messages) {
        const date = message.getDate();
        if (date < sevenDaysAgo) {
          Logger.log(`📭 略過信件（太舊）：${message.getSubject()} (${formatDate(date)})`);
          continue;
        }

        const subject = message.getSubject();
        Logger.log(`📩 處理主旨：${subject}`);

        const match = subject.match(/^slo fail(?:ed)?:\s*(.+)$/i);
        if (!match) {
          Logger.log("⚠️ 無法擷取服務名稱（不符合格式）");
          continue;
        }

        const service = match[1].trim();
        const formattedDate = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
        const key = `${service}_${formattedDate}`;

        if (existingKeys.has(key)) {
          Logger.log(`🔁 已存在：${key}，略過寫入`);
        } else {
          sheet.appendRow([service, formattedDate]);
          existingKeys.add(key);
          Logger.log(`✅ 新增成功：${key}`);
        }
      }
    }
    start += threads.length;
  } while (threads.length === batchSize);

  Logger.log("🎉 完成新增與除錯");
}

function formatDate(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

