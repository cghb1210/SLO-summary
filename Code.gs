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



// ELK 日報匯入與週統計。執行 updateELKSLOReports 即可更新兩張 ELK 工作表。

function updateELKSLOReports() {
  const labelName = '1_EC service/SLO alerts (ELK)';
  const label = GmailApp.getUserLabelByName(labelName);
  if (!label) throw new Error('找不到 Gmail 標籤：' + labelName);

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('請從目標 Google 試算表開啟 Apps Script。');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const rawHeaders = [
      '報表日期', 'SLO', '達成率', '達標請求數', '總請求數', 'messageId', '郵件時間（UTC）'
    ];
    const weeklyHeaders = ['年份', '週數', '週期', 'SLO', '未達標天數'];
    const rawSheet = spreadsheet.getSheetByName('原始資料_ELK');
    const weeklySheet = spreadsheet.getSheetByName('統計結果_ELK');
    checkELKHeaders_(rawSheet, rawHeaders);
    checkELKHeaders_(weeklySheet, weeklyHeaders);

    const reports = readSavedELKReports_(rawSheet, rawHeaders.length);
    const batchSize = 100;
    let start = 0;
    let threads;
    let updated = 0;
    let invalid = 0;
    do {
      threads = label.getThreads(start, batchSize);
      const messageGroups = threads.length ? GmailApp.getMessagesForThreads(threads) : [];
      for (const messages of messageGroups) {
        for (const message of messages) {
          const subject = message.getSubject().trim();
          const match = /^\[Backend SLO\]\s*日報\s+(\d{4}-\d{2}-\d{2})$/.exec(subject);
          if (!match) continue;

          const reportDate = match[1];
          const id = message.getId();
          const sentAt = message.getDate().toISOString();
          const saved = reports.get(reportDate);
          if (saved && (saved.sentAt > sentAt ||
              (saved.sentAt === sentAt && saved.id >= id))) continue;

          const html = message.getBody();
          try {
            const items = parseELKReport_(html, reportDate);
            if (items.length === 0) continue;
            reports.set(reportDate, { id, sentAt, items });
            updated++;
          } catch (error) {
            invalid++;
            Logger.log('ELK 日報解析失敗 %s（%s）：%s', reportDate, id, error.message);
          }
        }
      }
      start += threads.length;
    } while (threads.length === batchSize);

    const rawRows = [];
    const weeklyCounts = new Map();
    const dates = Array.from(reports.keys()).sort().reverse();
    for (const date of dates) {
      const report = reports.get(date);
      const week = getELKWeek_(date);
      for (const [slo, rate, passed, total] of report.items) {
        rawRows.push([date, slo, rate, passed, total, report.id, report.sentAt]);
        const key = JSON.stringify([week.start, slo]);
        const row = weeklyCounts.get(key);
        if (row) {
          row[4]++;
        } else {
          weeklyCounts.set(key, [week.year, '第' + week.number + '週',
            week.start + ' ~ ' + week.end, slo, 1]);
        }
      }
    }

    const weeklyRows = Array.from(weeklyCounts.values()).sort((a, b) =>
      b[2].localeCompare(a[2]) || b[4] - a[4] || a[3].localeCompare(b[3]));
    const rawOutput = rawSheet || spreadsheet.insertSheet('原始資料_ELK');
    const weeklyOutput = weeklySheet || spreadsheet.insertSheet('統計結果_ELK');
    writeELKRows_(rawOutput, rawHeaders, rawRows,
      ['@', '@', '0.####%', '0', '0', '@', '@']);
    writeELKRows_(weeklyOutput, weeklyHeaders, weeklyRows,
      ['0', '@', '@', '@', '0']);
    SpreadsheetApp.flush();

    Logger.log('ELK 更新完成：採用 %s 封日報、解析失敗 %s 封、原始資料 %s 筆、週統計 %s 筆。',
      updated, invalid, rawRows.length, weeklyRows.length);
  } finally {
    lock.releaseLock();
  }
}

function checkELKHeaders_(sheet, expected) {
  if (!sheet || sheet.getLastRow() === 0) return;
  const actual = sheet.getRange(1, 1, 1, expected.length).getValues()[0];
  if (!expected.every((header, index) => header === actual[index])) {
    throw new Error(sheet.getName() + ' 的表頭與 ELK 格式不符，請先確認工作表內容。');
  }
}

function readSavedELKReports_(sheet, columnCount) {
  const reports = new Map();
  const lastRow = sheet ? sheet.getLastRow() : 0;
  if (lastRow < 2) return reports;

  const rows = sheet.getRange(2, 1, lastRow - 1, columnCount).getValues();
  for (const row of rows) {
    if (row.every(value => value === '')) continue;
    const [date, slo, rate, passed, total, id, sentAt] = row;
    if (!isELKDate_(date) || typeof slo !== 'string' || !slo ||
        !isELKMetrics_(rate, passed, total) || typeof id !== 'string' || !id ||
        typeof sentAt !== 'string' || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/.test(sentAt)) {
      throw new Error('原始資料_ELK 有無法辨識的列，請先確認資料格式。');
    }
    let report = reports.get(date);
    if (!report) {
      report = { id, sentAt, items: [], slos: new Set() };
      reports.set(date, report);
    }
    if (report.id !== id || report.sentAt !== sentAt || report.slos.has(slo)) {
      throw new Error('原始資料_ELK 的 ' + date + ' 含有不同版本或重複 SLO。');
    }
    report.items.push([slo, rate, passed, total]);
    report.slos.add(slo);
  }
  return reports;
}

function parseELKReport_(html, subjectDate) {
  if (!isELKDate_(subjectDate)) throw new Error('主旨的報表日期無效。');

  const body = html.replace(/<!--[\s\S]*?-->|<(script|style|blockquote)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, '');
  const tablePattern = /<table\b[^>]*>((?:(?!<table\b)[\s\S])*?)<\/table\s*>/gi;
  const headers = ['SLO', '達成率', '達標請求數', '總請求數'];
  for (const table of body.matchAll(tablePattern)) {
    const rows = Array.from(table[1].matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr\s*>/gi), tr =>
      Array.from(tr[1].matchAll(/<(th|td)\b[^>]*>([\s\S]*?)<\/\1\s*>/gi), cell =>
        elkHtmlText_(cell[2])));
    if (!rows.length || rows[0].length !== headers.length ||
        !headers.every((header, index) => header === rows[0][index])) continue;

    const heading = elkHtmlText_(body.slice(0, table.index));
    const date = /報表日期\s*[:：]\s*(\d{4}-\d{2}-\d{2})/.exec(heading);
    const count = /未達標\s*SLO\s*數\s*[:：]\s*(\d[\d,]*)/i.exec(heading);
    if (!date || date[1] !== subjectDate) throw new Error('內文報表日期與主旨不符。');
    if (!count || parseELKInteger_(count[1]) !== rows.length - 1) {
      throw new Error('表格筆數與內文的未達標 SLO 數不符。');
    }

    const slos = new Set();
    return rows.slice(1).map(row => {
      const [slo, percent, passedText, totalText] = row;
      const rate = /^\d+(?:\.\d+)?\s*%$/.test(percent) ? Number(percent.replace('%', '')) / 100 : NaN;
      const passed = parseELKInteger_(passedText);
      const total = parseELKInteger_(totalText);
      if (row.length !== 4 || !slo || slos.has(slo) || !isELKMetrics_(rate, passed, total)) {
        throw new Error('SLO 資料列不完整、無效或重複。');
      }
      slos.add(slo);
      return [slo, rate, passed, total];
    });
  }
  throw new Error('找不到符合欄位的 SLO 日報表格。');
}

function elkHtmlText_(html) {
  const entities = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };
  return html.replace(/<[^>]*>/g, '')
    .replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos|nbsp);/gi, (original, entity) => {
      const key = entity.toLowerCase();
      if (key[0] !== '#') return entities[key];
      const hex = key[1] === 'x';
      const point = parseInt(key.slice(hex ? 2 : 1), hex ? 16 : 10);
      return point <= 0x10ffff ? String.fromCodePoint(point) : original;
    })
    .replace(/\s+/g, ' ').trim();
}

function parseELKInteger_(text) {
  return /^(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(text) ? Number(text.replace(/,/g, '')) : NaN;
}

function isELKMetrics_(rate, passed, total) {
  return Number.isFinite(rate) && rate >= 0 && rate <= 1 &&
    Number.isSafeInteger(passed) && Number.isSafeInteger(total) &&
    passed >= 0 && total >= passed;
}

function isELKDate_(date) {
  if (typeof date !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(date)) return false;
  const parsed = new Date(date + 'T00:00:00Z');
  return Number.isFinite(parsed.getTime()) && parsed.toISOString().slice(0, 10) === date;
}

function getELKWeek_(date) {
  const dayMs = 86400000;
  const day = new Date(date + 'T00:00:00Z');
  const monday = new Date(day.getTime() - ((day.getUTCDay() + 6) % 7) * dayMs);
  const thursday = new Date(monday.getTime() + 3 * dayMs);
  const sunday = new Date(monday.getTime() + 6 * dayMs);
  const year = thursday.getUTCFullYear();
  const january1 = new Date(String(year).padStart(4, '0') + '-01-01T00:00:00Z');
  const number = 1 + Math.floor((thursday.getTime() - january1.getTime()) / (7 * dayMs));
  return { year, number, start: monday.toISOString().slice(0, 10), end: sunday.toISOString().slice(0, 10) };
}

function writeELKRows_(sheet, headers, rows, formats) {
  const lastRow = sheet.getLastRow();
  const requiredRows = rows.length + 1;
  const maxRows = sheet.getMaxRows();
  if (requiredRows > maxRows) sheet.insertRowsAfter(maxRows, requiredRows - maxRows);

  const maxColumns = sheet.getMaxColumns();
  if (headers.length > maxColumns) {
    sheet.insertColumnsAfter(maxColumns, headers.length - maxColumns);
  }

  if (rows.length) {
    sheet.getRange(2, 1, rows.length, headers.length).setNumberFormats(rows.map(() => formats));
  }
  // Google Sheets 將以等號開頭的字串視為公式，確保郵件文字按原樣存入。
  const safeRows = rows.map(row => row.map(value =>
    typeof value === 'string' && /^[=']/.test(value) ? "'" + value : value));
  const output = [headers].concat(safeRows);
  while (output.length < lastRow) output.push(Array(headers.length).fill(''));
  sheet.getRange(1, 1, output.length, headers.length).setValues(output);
}

