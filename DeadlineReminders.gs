const DEADLINE_REMINDER_TIME_ZONE = "Asia/Bangkok";
const DEADLINE_REMINDER_HOUR = 9;

function installDeadlineReminder() {
  deadlineReminderLineConfig_();
  getSpreadsheet_();
  const handler = "sendDeadlineReminders";
  const installed = ScriptApp.getProjectTriggers().some(trigger =>
    trigger.getHandlerFunction() === handler &&
    trigger.getEventType() === ScriptApp.EventType.CLOCK
  );
  if (installed) return;

  ScriptApp.newTrigger(handler)
    .timeBased()
    .atHour(DEADLINE_REMINDER_HOUR)
    .everyDays(1)
    .inTimezone(DEADLINE_REMINDER_TIME_ZONE)
    .create();
}

function sendDeadlineReminders() {
  const spreadsheet = getSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(SHEET_TASKS);
  if (!sheet || sheet.getLastRow() < 2) return;

  const today = Utilities.formatDate(new Date(), DEADLINE_REMINDER_TIME_ZONE, "yyyy-MM-dd");
  const sheetTimeZone = spreadsheet.getSpreadsheetTimeZone();
  const rows = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  const headers = rows.shift();
  const columns = Object.fromEntries(TASK_HEADERS.map(header => [header, headers.indexOf(header)]));
  if (Object.values(columns).some(column => column < 0)) {
    throw new Error("ตรวจสอบหัวคอลัมน์ในแท็บ Tasks");
  }

  const reminders = rows.flatMap(row => {
    if (!row[columns.id] || !row[columns.title] || row[columns.status] === "completed") return [];
    const value = row[columns.deadline];
    const deadline = value instanceof Date
      ? Utilities.formatDate(value, sheetTimeZone, "yyyy-MM-dd")
      : String(value || "").trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(deadline)) return [];
    const dueTime = Date.parse(deadline + "T00:00:00Z");
    if (!Number.isFinite(dueTime) || new Date(dueTime).toISOString().slice(0, 10) !== deadline) return [];
    const days = (dueTime - Date.parse(today + "T00:00:00Z")) / 86400000;
    if (days < 0 || days >= 7) return [];
    return [{ days, title: row[columns.title], assignee: row[columns.assignee] }];
  }).sort((a, b) => a.days - b.days);
  if (!reminders.length) return;

  const assigneeSheet = spreadsheet.getSheetByName(SHEET_ASSIGNEES);
  const assigneeNames = new Map((assigneeSheet ? readRows_(assigneeSheet, ASSIGNEE_HEADERS) : [])
    .map(row => [row.name, row.displayName || row.name]));
  const { token, to } = deadlineReminderLineConfig_();
  const heading = "🔔 งานที่ใกล้ครบกำหนด";
  const messages = [];
  let message = heading;
  reminders.forEach(({ days, title, assignee }) => {
    const due = days === 0 ? "ครบกำหนดวันนี้" : "เหลือ " + days + " วัน";
    const task = Array.from(String(title).replace(/\s+/g, " ")).slice(0, 180).join("");
    const owner = Array.from(String(assigneeNames.get(assignee) || assignee || "ยังไม่ระบุผู้รับผิดชอบ")).slice(0, 60).join("");
    const line = "\n• " + task + " (" + owner + ") · " + due;
    if (message.length + line.length > 4000) {
      messages.push({ type: "text", text: message });
      message = heading;
    }
    message += line;
  });
  messages.push({ type: "text", text: message });

  for (let index = 0; index < messages.length; index += 5) {
    const response = UrlFetchApp.fetch("https://api.line.me/v2/bot/message/push", {
      method: "post",
      contentType: "application/json",
      headers: { Authorization: "Bearer " + token },
      payload: JSON.stringify({ to, messages: messages.slice(index, index + 5) }),
      muteHttpExceptions: true
    });
    const status = response.getResponseCode();
    if (status < 200 || status >= 300) {
      throw new Error("ส่งแจ้งเตือน LINE ไม่สำเร็จ (HTTP " + status + ")");
    }
  }
}

function deadlineReminderLineConfig_() {
  const properties = PropertiesService.getScriptProperties();
  const token = (properties.getProperty("LINE_CHANNEL_ACCESS_TOKEN") || "").trim();
  const to = (properties.getProperty("LINE_TO") || "").trim();
  if (!token || !to) {
    throw new Error("ตั้งค่า LINE_CHANNEL_ACCESS_TOKEN และ LINE_TO ใน Script properties");
  }
  return { token, to };
}
