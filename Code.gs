const TASK_HEADERS = [
  'id', 'assignedToId', 'assignedToName', 'assignedById', 'assignedByName',
  'department', 'priority', 'title', 'comment', 'deadline', 'refPhoto',
  'proofPhoto', 'completionComment', 'status', 'reminderNotified',
  'overdueNotified', 'createdAt', 'completedAt'
];
const NOTIFICATION_HEADERS = [
  'id', 'taskId', 'targetIds', 'title', 'body', 'readBy', 'createdAt'
];
const EMPLOYEE_HEADERS = ['empId', 'name', 'nameEn', 'position', 'role', 'department'];
const DEPARTMENT_HEADERS = ['id', 'name'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('التعاون | نظام تنسيق المهام');
}

function setupTaskTracker() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('شغّل الإعداد من Apps Script المرتبط بملف Google Sheets.');
  const ownerEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const allowedDomain = ownerEmail.split('@').pop().toLowerCase();
  if (!ownerEmail.includes('@') || !allowedDomain) throw new Error('تعذر تحديد نطاق حساب Google.');
  PropertiesService.getScriptProperties().setProperty('TASK_TRACKER_SPREADSHEET_ID', spreadsheet.getId());
  PropertiesService.getScriptProperties().setProperty('TASK_TRACKER_ALLOWED_DOMAIN', allowedDomain);
  getOrCreateSheet_(spreadsheet, 'Tasks', TASK_HEADERS);
  getOrCreateSheet_(spreadsheet, 'Notifications', NOTIFICATION_HEADERS);
  getOrCreateSheet_(spreadsheet, 'Employees', EMPLOYEE_HEADERS);
  getOrCreateSheet_(spreadsheet, 'Departments', DEPARTMENT_HEADERS);
  return spreadsheet.getUrl();
}

function getAppData(initialEmployees, initialDepartments) {
  requireOrganizationUser_();
  const spreadsheet = getTaskSpreadsheet_();
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  let employeeSheet;
  let departmentSheet;
  try {
    employeeSheet = getOrCreateSheet_(spreadsheet, 'Employees', EMPLOYEE_HEADERS);
    departmentSheet = getOrCreateSheet_(spreadsheet, 'Departments', DEPARTMENT_HEADERS);
    if (employeeSheet.getLastRow() === 1 && Array.isArray(initialEmployees) && initialEmployees.length) {
      appendRecords_(employeeSheet, EMPLOYEE_HEADERS, initialEmployees);
    }
    if (departmentSheet.getLastRow() === 1 && Array.isArray(initialDepartments) && initialDepartments.length) {
      appendRecords_(departmentSheet, DEPARTMENT_HEADERS, initialDepartments);
    }
  } finally {
    lock.releaseLock();
  }
  return {
    tasks: readRecords_(getOrCreateSheet_(spreadsheet, 'Tasks', TASK_HEADERS), TASK_HEADERS)
      .map(normalizeTask_),
    notifications: readRecords_(getOrCreateSheet_(spreadsheet, 'Notifications', NOTIFICATION_HEADERS), NOTIFICATION_HEADERS)
      .map(normalizeNotification_),
    employees: readRecords_(employeeSheet, EMPLOYEE_HEADERS),
    departments: readRecords_(departmentSheet, DEPARTMENT_HEADERS)
  };
}

function saveEmployee(employee) {
  requireOrganizationUser_();
  const sheet = getOrCreateSheet_(getTaskSpreadsheet_(), 'Employees', EMPLOYEE_HEADERS);
  upsertRecord_(sheet, EMPLOYEE_HEADERS, 'empId', employee.empId, employee);
  return employee;
}

function deleteEmployee(empId) {
  requireOrganizationUser_();
  deleteByField_(getOrCreateSheet_(getTaskSpreadsheet_(), 'Employees', EMPLOYEE_HEADERS), 'empId', empId);
  return true;
}

function saveDepartment(department) {
  requireOrganizationUser_();
  const sheet = getOrCreateSheet_(getTaskSpreadsheet_(), 'Departments', DEPARTMENT_HEADERS);
  upsertRecord_(sheet, DEPARTMENT_HEADERS, 'id', department.id, department);
  return department;
}

function deleteDepartment(departmentId) {
  requireOrganizationUser_();
  deleteByField_(getOrCreateSheet_(getTaskSpreadsheet_(), 'Departments', DEPARTMENT_HEADERS), 'id', departmentId);
  return true;
}

function assignTaskToEmployees(payload, assignees, creator) {
  requireOrganizationUser_();
  if (!Array.isArray(assignees) || assignees.length === 0) {
    throw new Error('يجب اختيار موظف واحد على الأقل.');
  }
  if (assignees.length > 250) throw new Error('الحد الأقصى للإسناد هو 250 موظفاً.');
  if (!creator || !['gm', 'manager', 'Branch Manager', 'deputy', 'supervisor'].includes(creator.role)) {
    throw new Error('ليس لديك صلاحية إسناد المهام.');
  }

  const title = String(payload?.title || '').trim();
  const deadline = new Date(payload?.deadline);
  if (!title || Number.isNaN(deadline.getTime())) throw new Error('عنوان المهمة أو موعدها غير صحيح.');

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = getTaskSpreadsheet_();
    const taskSheet = getOrCreateSheet_(spreadsheet, 'Tasks', TASK_HEADERS);
    const notificationSheet = getOrCreateSheet_(spreadsheet, 'Notifications', NOTIFICATION_HEADERS);
    const createdAt = new Date().toISOString();
    const tasks = [];
    const notifications = [];

    assignees.forEach((employee) => {
      const task = {
        id: Utilities.getUuid(),
        assignedToId: String(employee.empId || '').trim(),
        assignedToName: String(employee.name || ''),
        assignedById: String(creator.empId || '').trim(),
        assignedByName: String(creator.name || ''),
        department: String(employee.department || ''),
        priority: String(payload.priority || 'normal'),
        title,
        comment: String(payload.description || '').trim(),
        deadline: deadline.toISOString(),
        refPhoto: String(payload.refPhoto || ''),
        proofPhoto: '',
        completionComment: '',
        status: 'active',
        reminderNotified: false,
        overdueNotified: false,
        createdAt,
        completedAt: ''
      };
      if (!task.assignedToId) throw new Error('يوجد موظف محدد بلا رقم وظيفي.');
      tasks.push(task);
      notifications.push({
        id: Utilities.getUuid(),
        taskId: task.id,
        targetIds: [task.assignedToId],
        title: String(payload.notificationTitle || 'مهمة جديدة!'),
        body: `${task.assignedToName}: ${task.title}${task.comment ? ` — ${task.comment}` : ''}`,
        readBy: [],
        createdAt
      });
    });

    appendRecords_(taskSheet, TASK_HEADERS, tasks);
    appendRecords_(notificationSheet, NOTIFICATION_HEADERS, notifications);
    return { tasks, notifications };
  } finally {
    lock.releaseLock();
  }
}

function saveTaskReminder(taskId, notification) {
  requireOrganizationUser_();
  updateTask_(taskId, { reminderNotified: true });
  appendNotification_(notification);
  return true;
}

function saveTaskOverdue(taskId, notification) {
  requireOrganizationUser_();
  updateTask_(taskId, { overdueNotified: true });
  appendNotification_(notification);
  return true;
}

function completeTask(taskId, proofPhoto, completionComment, completedAt, notification) {
  requireOrganizationUser_();
  updateTask_(taskId, {
    proofPhoto: String(proofPhoto || ''),
    completionComment: String(completionComment || ''),
    status: 'completed',
    completedAt: String(completedAt || new Date().toISOString())
  });
  if (notification) appendNotification_(notification);
  return true;
}

function deleteTask(taskId) {
  requireOrganizationUser_();
  const sheet = getOrCreateSheet_(getTaskSpreadsheet_(), 'Tasks', TASK_HEADERS);
  deleteRecord_(sheet, taskId);
  return true;
}

function updateNotificationRead(notificationId, readBy) {
  requireOrganizationUser_();
  const sheet = getOrCreateSheet_(getTaskSpreadsheet_(), 'Notifications', NOTIFICATION_HEADERS);
  updateRecord_(sheet, notificationId, { readBy: JSON.stringify(readBy || []) });
  return true;
}

function storeTaskImage(dataUrl) {
  requireOrganizationUser_();
  const match = /^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/.exec(String(dataUrl || ''));
  if (!match) throw new Error('صيغة الصورة غير مدعومة.');
  const bytes = Utilities.base64Decode(match[2]);
  const blob = Utilities.newBlob(bytes, match[1], `task-${Utilities.getUuid()}`);
  const file = DriveApp.createFile(blob);
  file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
  return `https://drive.google.com/uc?export=view&id=${file.getId()}`;
}

function requireOrganizationUser_() {
  const activeEmail = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const allowedDomain = PropertiesService.getScriptProperties()
    .getProperty('TASK_TRACKER_ALLOWED_DOMAIN');
  if (!activeEmail || !allowedDomain || activeEmail.split('@').pop() !== allowedDomain) {
    throw new Error('سجّل الدخول بحساب Google الخاص بالمؤسسة.');
  }
  return activeEmail;
}

function getTaskSpreadsheet_() {
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty('TASK_TRACKER_SPREADSHEET_ID');
  const spreadsheet = spreadsheetId
    ? SpreadsheetApp.openById(spreadsheetId)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('اربط Apps Script بملف Google Sheets أولاً.');
  return spreadsheet;
}

function getOrCreateSheet_(spreadsheet, name, headers) {
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) sheet = spreadsheet.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    const currentHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    if (headers.some((header, index) => currentHeaders[index] !== header)) {
      throw new Error(`عناوين الأعمدة غير صحيحة في ورقة ${name}.`);
    }
  }
  return sheet;
}

function readRecords_(sheet, headers) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter((row) => row[0]).map((row) => {
    const record = {};
    headers.forEach((header, index) => {
      let value = row[index];
      if (value instanceof Date) value = value.toISOString();
      record[header] = value;
    });
    return record;
  });
}

function normalizeTask_(task) {
  return {
    ...task,
    reminderNotified: task.reminderNotified === true || task.reminderNotified === 'TRUE',
    overdueNotified: task.overdueNotified === true || task.overdueNotified === 'TRUE'
  };
}

function normalizeNotification_(notification) {
  return {
    ...notification,
    targetIds: parseArray_(notification.targetIds),
    readBy: parseArray_(notification.readBy)
  };
}

function parseArray_(value) {
  if (Array.isArray(value)) return value;
  if (!value) return [];
  const parsed = JSON.parse(String(value));
  if (!Array.isArray(parsed)) throw new Error('بيانات الإشعارات غير صحيحة.');
  return parsed;
}

function appendRecords_(sheet, headers, records) {
  if (!records.length) return;
  const rows = records.map((record) => headers.map((header) => {
    const value = record[header];
    return Array.isArray(value) ? JSON.stringify(value) : value;
  }));
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
}

function appendNotification_(notification) {
  const sheet = getOrCreateSheet_(getTaskSpreadsheet_(), 'Notifications', NOTIFICATION_HEADERS);
  appendRecords_(sheet, NOTIFICATION_HEADERS, [{
    ...notification,
    id: notification.id || Utilities.getUuid()
  }]);
}

function updateTask_(taskId, updates) {
  const sheet = getOrCreateSheet_(getTaskSpreadsheet_(), 'Tasks', TASK_HEADERS);
  updateRecord_(sheet, taskId, updates);
}

function updateRecord_(sheet, id, updates) {
  const values = sheet.getDataRange().getValues();
  const headers = values[0] || [];
  const idColumn = headers.indexOf('id');
  if (idColumn < 0) throw new Error('عمود المعرّف غير موجود.');
  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[idColumn]) === String(id));
  if (rowIndex < 1) throw new Error('لم يتم العثور على السجل المطلوب.');

  Object.keys(updates).forEach((key) => {
    const column = headers.indexOf(key);
    if (column < 0) throw new Error(`الحقل غير معروف: ${key}`);
    const value = updates[key];
    sheet.getRange(rowIndex + 1, column + 1).setValue(Array.isArray(value) ? JSON.stringify(value) : value);
  });
}

function deleteRecord_(sheet, id) {
  const values = sheet.getDataRange().getValues();
  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[0]) === String(id));
  if (rowIndex < 1) throw new Error('لم يتم العثور على المهمة المطلوبة.');
  sheet.deleteRow(rowIndex + 1);
}

function upsertRecord_(sheet, headers, key, value, record) {
  const values = sheet.getDataRange().getValues();
  const keyColumn = headers.indexOf(key);
  if (keyColumn < 0) throw new Error(`عمود المعرّف غير موجود: ${key}`);
  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[keyColumn]) === String(value));
  const row = headers.map((header) => record[header] ?? '');
  if (rowIndex < 1) {
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length).setValues([row]);
  } else {
    sheet.getRange(rowIndex + 1, 1, 1, headers.length).setValues([row]);
  }
}

function deleteByField_(sheet, key, value) {
  const values = sheet.getDataRange().getValues();
  const headers = values[0] || [];
  const keyColumn = headers.indexOf(key);
  if (keyColumn < 0) throw new Error(`عمود المعرّف غير موجود: ${key}`);
  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[keyColumn]) === String(value));
  if (rowIndex < 1) throw new Error('لم يتم العثور على السجل المطلوب.');
  sheet.deleteRow(rowIndex + 1);
}
