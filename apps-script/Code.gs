/**
 * Web app for the LEVEL assistant cabinet.
 * Sheet id and Firebase web config come only from Script Properties.
 * Do not paste secrets into this file.
 */
var TZ = 'Europe/Moscow';
var SHEET_TASKS = 'Задания';
var SHEET_LISTS = 'Справочники';
var SHEET_USERS = 'Пользователи';
var HEADERS = [
  'ID задания',
  'Дата и время создания',
  'Кто создал',
  'Ответственный представитель',
  'Юрист по договору',
  'Номер договора',
  'Тип места',
  'Суд или орган',
  'Адрес',
  'Метро',
  'Судья',
  'Зал',
  'Номер дела',
  'Где дело',
  'Категория задания',
  'Суть задания',
  'Срок начала',
  'Срок окончания',
  'Дата и время записи',
  'Приоритет',
  'Статус',
  'Исполнитель (помощник)',
  'Распределено на дату',
  'Распределение утвердил (кто, когда)',
  'Результат исполнения',
  'Дата результата',
  'Предложение смены статуса',
  'Доверенность (проверка)',
  'Комментарий',
  'Изменено (когда, кем)'
];
var LISTS = {
  'Тип места': ['Суд', 'Орган государственной власти', 'Другое'],
  'Где дело': ['Канцелярия', 'У судьи', 'Архив'],
  'Категория задания': ['Подать документ', 'Получить документ', 'Узнать информацию', 'Ознакомиться с материалом', 'Подписать / заверить', 'Другое'],
  'Приоритет': ['Низкий', 'Средний', 'Высокий'],
  'Статус': ['Новое', 'Распределено', 'В работе', 'Выполнено', 'Не выполнено', 'Отменено'],
  'Доверенность': ['ОК', 'Без права передоверия', 'Истекла', 'Не найдена']
};
var ROLE_KEYS = {
  'администратор': 'admin',
  'admin': 'admin',
  'представитель': 'rep',
  'представитель / помощник': 'rep',
  'rep': 'rep',
  'помощник': 'courier',
  'курьер': 'courier',
  'courier': 'courier'
};

function setup() {
  var book = openRegistry();
  var tasks = ensureSheet(book, SHEET_TASKS);
  if (String(tasks.getRange(1, 1).getValue() || '') !== HEADERS[0]) {
    tasks.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    tasks.setFrozenRows(1);
  }
  var lists = ensureSheet(book, SHEET_LISTS);
  var names = Object.keys(LISTS);
  names.forEach(function (name, index) {
    var column = index + 1;
    var values = LISTS[name];
    lists.getRange(1, column).setValue(name);
    lists.getRange(2, column, values.length, 1).setValues(values.map(function (value) { return [value]; }));
  });
  var users = ensureSheet(book, SHEET_USERS);
  if (!String(users.getRange(1, 1).getValue() || '')) {
    users.getRange(1, 1, 1, 4).setValues([['Email', 'Фамилия', 'Роль', 'Активен']]);
    users.setFrozenRows(1);
  }
  applyValidations(tasks, lists);
}

function doGet() {
  return respond({ ok: true, data: { service: 'level-registry' } });
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var method = String(body.method || '');
    var args = Array.isArray(body.args) ? body.args : [];
    if (method === 'config') return respond({ ok: true, data: configData() });
    var user = requireUser(body.token);
    var data;
    if (method === 'whoami') data = whoami(user);
    else if (method === 'listTasks') data = listTasks(user, args);
    else if (method === 'createTask') data = createTask(user, args[0] || {});
    else if (method === 'updateTask') data = updateTask(user, args[0] || {});
    else if (method === 'saveTask') data = saveTask(user, args[0] || {});
    else throw new Error('Неизвестный метод.');
    return respond({ ok: true, data: data });
  } catch (error) {
    return respond({ ok: false, error: String(error && error.message || error || 'Запрос не выполнен.') });
  }
}

function configData() {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('FIREBASE_API_KEY') || '';
  var projectId = props.getProperty('FIREBASE_PROJECT_ID') || '';
  var authDomain = props.getProperty('FIREBASE_AUTH_DOMAIN') || (projectId ? projectId + '.firebaseapp.com' : '');
  if (!/^AIza[A-Za-z0-9_-]{35}$/.test(apiKey) || !projectId || authDomain !== projectId + '.firebaseapp.com') {
    throw new Error('В свойствах скрипта не заданы FIREBASE_API_KEY и FIREBASE_PROJECT_ID.');
  }
  return { kind: 'google-work', apiKey: apiKey, authDomain: authDomain, projectId: projectId };
}

function requireUser(token) {
  var email = verifyGoogleToken(token);
  var people = readUsers();
  var person = people.filter(function (item) { return item.email === email && item.active; })[0];
  if (!person) throw new Error('Нет доступа. Этот аккаунт не в списке пользователей.');
  return person;
}

function whoami(user) {
  return { registry: true, email: user.email, role: user.role, surname: user.surname };
}

function listTasks(user, args) {
  var scope = String(args[0] || '');
  var sheet = taskSheet();
  var tasks = readTasks(sheet).filter(function (task) { return taskVisible(user, task, scope); });
  var people = readUsers().filter(function (item) { return item.active; });
  return {
    registry: true,
    email: user.email,
    role: user.role,
    surname: user.surname,
    reps: people.filter(function (item) { return item.role === 'rep'; }).map(function (item) { return item.surname; }),
    helpers: people.filter(function (item) { return item.role === 'courier'; }).map(function (item) { return item.surname; }),
    tasks: tasks
  };
}

function createTask(user, payload) {
  payload = payload || {};
  var placeType = oneOf(payload.placeType, LISTS['Тип места'], 'Тип места');
  var place = requiredText(payload.place, 'Суд или орган');
  var categories = categoryList(payload.categories || payload.category);
  var details = requiredText(payload.details, 'Суть');
  var due = requiredText(payload.due, 'Срок окончания');
  var priority = oneOf(payload.priority, LISTS['Приоритет'], 'Приоритет');
  var where = payload.where ? oneOf(payload.where, LISTS['Где дело'], 'Где дело') : '';
  var sheet = taskSheet();
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var id = nextId(sheet);
    var now = stamp();
    var representative = user.role === 'rep' ? user.surname : text(payload.rep || user.surname);
    var row = blankRow();
    row[0] = id;
    row[1] = now;
    row[2] = user.email;
    row[3] = representative;
    row[4] = text(payload.lawyer);
    row[5] = text(payload.contract);
    row[6] = placeType;
    row[7] = place;
    row[8] = text(payload.address);
    row[9] = text(payload.metro);
    row[10] = text(payload.judge);
    row[11] = text(payload.hall);
    row[12] = text(payload.caseNo);
    row[13] = where;
    row[14] = categories.join(', ');
    row[15] = details;
    row[16] = text(payload.start);
    row[17] = due;
    row[18] = payload.booked ? text(payload.appointmentAt) : '';
    row[19] = priority;
    row[20] = 'Новое';
    row[29] = now + ', ' + actor(user);
    sheet.appendRow(row);
    return { registry: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function updateTask(user, patch) {
  patch = patch || {};
  var id = requiredText(patch.id, 'ID задания');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return updateTaskLocked(user, patch, id);
  } finally {
    lock.releaseLock();
  }
}

function updateTaskLocked(user, patch, id) {
  var sheet = taskSheet();
  var found = findRow(sheet, id);
  if (!found) throw new Error('Задание не найдено.');
  if (!taskVisible(user, found.task, 'all')) throw new Error('Нет доступа к этому заданию.');
  var admin = user.role === 'admin';
  if ((patch.assignee != null || patch.assignedDate != null || patch.approve) && !admin) {
    throw new Error('Назначать исполнителя может только администратор.');
  }
  var values = found.values.slice();
  if (patch.status != null) values[20] = oneOf(patch.status, LISTS['Статус'], 'Статус');
  if (admin && patch.assignee != null) values[21] = text(patch.assignee);
  if (admin && patch.assignedDate != null) values[22] = text(patch.assignedDate);
  if (patch.approve) {
    values[23] = actor(user) + ', ' + stamp();
    if (!values[20] || values[20] === 'Новое') values[20] = 'Распределено';
  }
  if (patch.result != null) {
    values[24] = text(patch.result);
    values[25] = stamp().slice(0, 10);
  }
  if (patch.comment != null) values[28] = text(patch.comment);
  if (patch.authority != null) values[27] = patch.authority ? oneOf(patch.authority, LISTS['Доверенность'], 'Доверенность') : '';
  values[29] = stamp() + ', ' + actor(user);
  sheet.getRange(found.row, 1, 1, HEADERS.length).setValues([values]);
  return { registry: true, id: id };
}

function saveTask(user, payload) {
  if (payload && payload.id) return updateTask(user, payload);
  return createTask(user, payload || {});
}

function taskVisible(user, task, scope) {
  if (user.role === 'admin') return scopeFilter(task, scope || 'all', user);
  if (user.role === 'courier') return task.assignee === user.surname;
  var chosen = scope || 'mine';
  if (chosen === 'mine' || chosen === 'self') return task.rep === user.surname;
  return scopeFilter(task, chosen, user);
}

function scopeFilter(task, scope, user) {
  if (!scope || scope === 'all') return true;
  if (scope === 'mine' || scope === 'self') return task.rep === user.surname || task.assignee === user.surname;
  return task.rep === scope || task.assignee === scope;
}

function verifyGoogleToken(token) {
  if (!token) throw new Error('Войдите через Google.');
  var response = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) throw new Error('Сессия Google не подтверждена.');
  var payload = JSON.parse(response.getContentText());
  var projectId = PropertiesService.getScriptProperties().getProperty('FIREBASE_PROJECT_ID') || '';
  if (projectId && payload.aud !== projectId) throw new Error('Сессия Google не подтверждена.');
  if (String(payload.email_verified) !== 'true') throw new Error('Почта Google не подтверждена.');
  if (Number(payload.exp || 0) * 1000 < Date.now()) throw new Error('Сессия Google истекла.');
  var email = String(payload.email || '').trim().toLowerCase();
  if (!email) throw new Error('Сессия Google не подтверждена.');
  return email;
}

function readUsers() {
  var sheet = openRegistry().getSheetByName(SHEET_USERS);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues().map(function (row) {
    var roleName = String(row[2] || '').trim().toLowerCase();
    return {
      email: String(row[0] || '').trim().toLowerCase(),
      surname: String(row[1] || '').trim(),
      role: ROLE_KEYS[roleName] || '',
      active: activeValue(row[3])
    };
  }).filter(function (item) { return item.email && item.role; });
}

function readTasks(sheet) {
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).getValues().map(function (values, index) {
    return { row: index + 2, values: values, task: taskFromRow(values) };
  }).filter(function (item) { return item.task.id; }).map(function (item) { return item.task; });
}

function findRow(sheet, id) {
  if (sheet.getLastRow() < 2) return null;
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '') === id) return { row: i + 2, values: rows[i], task: taskFromRow(rows[i]) };
  }
  return null;
}

function taskFromRow(values) {
  return {
    id: text(values[0]),
    createdText: cellStamp(values[1]),
    created: cellMillis(values[1]),
    creator: text(values[2]),
    rep: text(values[3]),
    lawyer: text(values[4]),
    contract: text(values[5]),
    placeType: text(values[6]),
    place: text(values[7]),
    address: text(values[8]),
    metro: text(values[9]),
    judge: text(values[10]),
    hall: text(values[11]),
    caseNo: text(values[12]),
    where: text(values[13]),
    category: text(values[14]),
    details: text(values[15]),
    start: cellDay(values[16]),
    due: cellDay(values[17]),
    appointmentAt: cellStamp(values[18]),
    priority: text(values[19]),
    status: text(values[20]),
    assignee: text(values[21]),
    assignedDate: cellDay(values[22]),
    approvedBy: text(values[23]),
    result: text(values[24]),
    resultDate: cellDay(values[25]),
    statusProposal: text(values[26]),
    authority: text(values[27]),
    comment: text(values[28]),
    modified: text(values[29])
  };
}

function nextId(sheet) {
  var max = 0;
  if (sheet.getLastRow() >= 2) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().forEach(function (row) {
      var match = String(row[0] || '').match(/^З-(\d+)$/);
      if (match) max = Math.max(max, Number(match[1]));
    });
  }
  return 'З-' + String(max + 1).padStart(6, '0');
}

function applyValidations(tasks, lists) {
  var map = { 7: 1, 14: 2, 20: 4, 21: 5, 28: 6 };
  Object.keys(map).forEach(function (column) {
    var source = map[column];
    var name = lists.getRange(1, source).getValue();
    var count = (LISTS[name] || []).length;
    if (!count) return;
    var rule = SpreadsheetApp.newDataValidation().requireValueInRange(lists.getRange(2, source, count, 1), true).setAllowInvalid(false).build();
    tasks.getRange(2, Number(column), Math.max(tasks.getMaxRows() - 1, 1), 1).setDataValidation(rule);
  });
}

function openRegistry() {
  var id = PropertiesService.getScriptProperties().getProperty('REGISTRY_SHEET_ID');
  if (!id) throw new Error('Не задано свойство скрипта REGISTRY_SHEET_ID.');
  return SpreadsheetApp.openById(id);
}

function taskSheet() {
  var sheet = openRegistry().getSheetByName(SHEET_TASKS);
  if (!sheet) throw new Error('На таблице нет листа «Задания». Запустите setup().');
  return sheet;
}

function ensureSheet(book, name) {
  return book.getSheetByName(name) || book.insertSheet(name);
}

function respond(body) {
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}

function blankRow() {
  return HEADERS.map(function () { return ''; });
}

function stamp() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
}

function actor(user) {
  return user.surname || user.email;
}

function text(value) {
  var clean = String(value == null ? '' : value).trim();
  return /^[=+\-@]/.test(clean) ? "'" + clean : clean;
}

function requiredText(value, label) {
  var clean = text(value);
  if (!clean) throw new Error('Заполните поле «' + label + '».');
  return clean;
}

function oneOf(value, allowed, label) {
  var clean = requiredText(value, label);
  if (allowed.indexOf(clean) === -1) throw new Error('Недопустимое значение «' + label + '».');
  return clean;
}

function categoryList(value) {
  var source = Array.isArray(value) ? value.join(',') : String(value || '');
  var items = source.split(',').map(function (item) { return item.trim(); }).filter(Boolean);
  if (!items.length) throw new Error('Заполните поле «Категория».');
  var allowed = LISTS['Категория задания'];
  items.forEach(function (item) {
    if (allowed.indexOf(item) === -1) throw new Error('Недопустимая категория «' + item + '».');
  });
  return items.filter(function (item, index) { return items.indexOf(item) === index; });
}

function activeValue(value) {
  var token = String(value || '').trim().toLowerCase();
  return token === 'да' || token === 'true' || token === '1' || token === 'yes' || token === 'активен';
}

function cellStamp(value) {
  if (value instanceof Date) return Utilities.formatDate(value, TZ, 'yyyy-MM-dd HH:mm');
  return String(value || '').trim();
}

function cellDay(value) {
  if (value instanceof Date) return Utilities.formatDate(value, TZ, 'yyyy-MM-dd');
  var textValue = String(value || '').trim();
  var match = textValue.match(/^(\d{4}-\d{2}-\d{2})/);
  return match ? match[1] : textValue;
}

function cellMillis(value) {
  if (value instanceof Date) return value.getTime();
  var textValue = cellStamp(value);
  var match = textValue.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/);
  if (!match) return 0;
  return Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]), (Number(match[4]) || 0) - 3, Number(match[5]) || 0);
}
