const SHEET_TASKS = "Tasks";
const SHEET_ASSIGNEES = "Assignees";
const TASK_HEADERS = ["id", "title", "description", "status", "deadline", "priority", "assignee", "createdAt", "updatedAt"];
const ASSIGNEE_HEADERS = ["name", "icon", "displayName", "theme"];
const DEFAULT_ASSIGNEES = ["ICE", "ING"];
const DEFAULT_ASSIGNEE_ICONS = { ICE: "cat", ING: "dog" };
const ASSIGNEE_ICONS = ["cat", "dog", "pair"];
const ASSIGNEE_THEMES = ["pink", "lavender", "mint", "blue", "peach"];

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || "list";
  try {
    if (action !== "list") throw new Error("Unsupported action");
    const data = listData_();
    return output_({ ok: true, ...data }, e && e.parameter && e.parameter.callback);
  } catch (error) {
    return output_({ ok: false, error: error.message || String(error) }, e && e.parameter && e.parameter.callback);
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = e && e.postData && e.postData.contents;
    if (!body) throw new Error("Missing request body");
    const request = JSON.parse(body);
    lock.waitLock(10000);
    const result = handleRequest_(request);
    return json_({ ok: true, result: result });
  } catch (error) {
    return json_({ ok: false, error: error.message || String(error) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function handleRequest_(request) {
  if (!request || typeof request.action !== "string") throw new Error("Missing action");
  if (request.action === "upsertTask") return upsertTask_(request.task);
  if (request.action === "deleteTask") return deleteTask_(request.id);
  if (request.action === "addAssignee" || request.action === "editAssignee") {
    authorizeAdmin_(request.adminPin);
    return saveAssignee_(request);
  }
  throw new Error("Unsupported action");
}

function listData_() {
  const ss = getSpreadsheet_();
  const taskSheet = getOrCreateSheet_(ss, SHEET_TASKS, TASK_HEADERS);
  const assigneeSheet = getOrCreateSheet_(ss, SHEET_ASSIGNEES, ASSIGNEE_HEADERS);
  ensureDefaultAssignees_(assigneeSheet);
  const tasks = readRows_(taskSheet, TASK_HEADERS).filter(row => row.id).map(row => ({
    id: row.id,
    title: row.title,
    description: row.description,
    status: row.status || "pending",
    deadline: row.deadline,
    priority: row.priority || "medium",
    assignee: row.assignee,
    createdAt: row.createdAt,
    updatedAt: row.updatedAt
  }));
  const assigneeRows = readRows_(assigneeSheet, ASSIGNEE_HEADERS);
  const assignees = [];
  const assigneeProfiles = Object.create(null);
  assigneeRows.forEach(row => {
    const key = row.name.trim();
    if (!key || assigneeProfiles[key]) return;
    assignees.push(key);
    const icon = ASSIGNEE_ICONS.includes(row.icon) ? row.icon : DEFAULT_ASSIGNEE_ICONS[key] || "cat";
    assigneeProfiles[key] = {
      name: row.displayName.trim() || key,
      icon: icon,
      theme: ASSIGNEE_THEMES.includes(row.theme) ? row.theme : defaultAssigneeTheme_(key, icon)
    };
  });
  const assigneeIcons = Object.fromEntries(assignees.map(key => [key, assigneeProfiles[key].icon]));
  return { tasks: tasks, assignees: assignees, assigneeIcons: assigneeIcons, assigneeProfiles: assigneeProfiles };
}

function upsertTask_(task) {
  if (!task || !task.id || !String(task.title || "").trim()) throw new Error("Task id and title are required");
  const sheet = getOrCreateSheet_(getSpreadsheet_(), SHEET_TASKS, TASK_HEADERS);
  const data = sheet.getDataRange().getValues();
  const idColumn = TASK_HEADERS.indexOf("id");
  let targetRow = -1;
  for (let row = 1; row < data.length; row++) {
    if (String(data[row][idColumn]) === String(task.id)) {
      targetRow = row + 1;
      break;
    }
  }
  const rowValues = TASK_HEADERS.map(header => {
    const value = task[header];
    return value === undefined || value === null ? "" : value;
  });
  if (targetRow < 0) sheet.appendRow(rowValues);
  else sheet.getRange(targetRow, 1, 1, TASK_HEADERS.length).setValues([rowValues]);
  return { id: String(task.id) };
}

function deleteTask_(id) {
  if (!id) throw new Error("Task id is required");
  const sheet = getOrCreateSheet_(getSpreadsheet_(), SHEET_TASKS, TASK_HEADERS);
  const values = sheet.getDataRange().getValues();
  const idColumn = TASK_HEADERS.indexOf("id");
  for (let row = values.length - 1; row >= 1; row--) {
    if (String(values[row][idColumn]) === String(id)) {
      sheet.deleteRow(row + 1);
      return { id: String(id) };
    }
  }
  return { id: String(id), deleted: false };
}

function defaultAssigneeTheme_(key, icon) {
  if (key === "ICE") return "pink";
  if (key === "ING") return "lavender";
  return icon === "dog" ? "lavender" : "pink";
}

function saveAssignee_(request) {
  const name = String(request.name || "").trim();
  const editing = request.action === "editAssignee";
  const key = editing ? String(request.key || "") : name;
  const icon = String(request.icon || "cat");
  const theme = String(request.theme || defaultAssigneeTheme_(key, icon));
  if (!name || name.length > 60 || name[0] === "=" || name === "all") throw new Error("Invalid assignee name");
  if (!ASSIGNEE_ICONS.includes(icon) || !ASSIGNEE_THEMES.includes(theme)) throw new Error("Invalid assignee appearance");
  const sheet = getOrCreateSheet_(getSpreadsheet_(), SHEET_ASSIGNEES, ASSIGNEE_HEADERS);
  ensureDefaultAssignees_(sheet);
  const rows = readRows_(sheet, ASSIGNEE_HEADERS);
  const index = rows.findIndex(row => row.name.trim() === key);
  if (rows.some((row, i) => i !== index && (row.name.trim() === name || row.displayName.trim() === name))) {
    throw new Error("Assignee name already exists");
  }
  if (editing) {
    // Keep the original name column as the reference stored in existing tasks.
    if (index < 0) throw new Error("Assignee does not exist");
    sheet.getRange(index + 2, 2, 1, 3).setValues([[icon, name, theme]]);
  } else if (index < 0) {
    sheet.appendRow([key, icon, name, theme]);
  }
  return { key: key, name: name, icon: icon, theme: theme };
}

function authorizeAdmin_(providedPin) {
  const expectedPin = PropertiesService.getScriptProperties().getProperty("ADMIN_PIN");
  if (!expectedPin) throw new Error("Admin access is not configured");
  const candidate = String(providedPin || "");
  let mismatch = expectedPin.length ^ candidate.length;
  const length = Math.max(expectedPin.length, candidate.length);
  for (let index = 0; index < length; index++) {
    mismatch |= (expectedPin.charCodeAt(index) || 0) ^ (candidate.charCodeAt(index) || 0);
  }
  if (mismatch !== 0) throw new Error("Invalid admin credentials");
}

function ensureDefaultAssignees_(sheet) {
  const existing = readRows_(sheet, ASSIGNEE_HEADERS).map(row => row.name.trim());
  DEFAULT_ASSIGNEES.forEach(name => {
    if (existing.indexOf(name) === -1) {
      sheet.appendRow([name, DEFAULT_ASSIGNEE_ICONS[name]]);
      existing.push(name);
    }
  });
}

function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) throw new Error("Set the SPREADSHEET_ID script property or bind this script to a spreadsheet");
  return active;
}

function getOrCreateSheet_(spreadsheet, name, headers) {
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) sheet = spreadsheet.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    const existingWidth = Math.max(1, sheet.getLastColumn());
    const existing = sheet.getRange(1, 1, 1, existingWidth).getValues()[0].map(String);
    const currentHeaders = existing.slice(0, headers.length);
    while (currentHeaders.length && !currentHeaders[currentHeaders.length - 1]) currentHeaders.pop();
    if (name === SHEET_ASSIGNEES && currentHeaders.length > 0 && currentHeaders.length < headers.length &&
        currentHeaders.every((header, index) => header === headers[index])) {
      sheet.getRange(1, currentHeaders.length + 1, 1, headers.length - currentHeaders.length)
        .setValues([headers.slice(currentHeaders.length)]);
      return sheet;
    }
    if (headers.some((header, index) => existing[index] !== header)) {
      throw new Error("Unexpected headers in sheet " + name + ". Expected: " + headers.join(", "));
    }
  }
  return sheet;
}

function readRows_(sheet, headers) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
  return values.map(row => headers.reduce((item, header, index) => {
    item[header] = row[index] || "";
    return item;
  }, {}));
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

function output_(value, callback) {
  if (callback) {
    if (!/^[A-Za-z_$][0-9A-Za-z_$]{0,100}$/.test(callback)) throw new Error("Invalid JSONP callback");
    return ContentService.createTextOutput(callback + "(" + JSON.stringify(value) + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json_(value);
}
