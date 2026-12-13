/**
 * Web app for the LEVEL assistant cabinet.
 * Sheet id and Firebase web config come only from Script Properties.
 * Do not paste secrets into this file.
 */
var USER_HEADERS = ['Email', 'Фамилия', 'Роль', 'Активен'];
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
  'Изменено (когда, кем)',
  'Доверитель','Клиент','Истцы / заявители','Ответчики','Иные участники','Ссылка на карточку','Доверенность: вид','Доверенность: передоверие','Доверенность: сверка','Ключ карточки дела'
];
var LISTS = {
  'Тип места': ['Суд', 'МВД / ГИБДД', 'МФЦ', 'ФССП', 'Иной орган', 'Орган государственной власти', 'Другое'],
  'Где дело': ['Канцелярия', 'У судьи', 'Архив', 'Неизвестно'],
  'Категория задания': ['Подать документ', 'Получить документ', 'Узнать информацию', 'Ознакомиться с материалом', 'Подписать / заверить', 'Другое'],
  'Приоритет': ['Низкий', 'Средний', 'Высокий'],
  'Статус': ['Новое', 'Распределено', 'В работе', 'Приостановлено', 'Выполнено', 'Не выполнено', 'Отменено'],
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

// Run only in the editor. Existing rows and existing roles are never overwritten.
function setup() {
  var props = PropertiesService.getScriptProperties();
  var owner = normalizeEmail_(props.getProperty('COURIER_OWNER'));
  if (!owner || normalizeEmail_(Session.getEffectiveUser().getEmail()) !== owner) throw new Error('Выполните настройку от имени владельца.');
  var book = openRegistry();
  var tasks = ensureSheet(book, SHEET_TASKS);
  var lists = ensureSheet(book, SHEET_LISTS);
  var users = ensureSheet(book, SHEET_USERS);
  extendHeaders_(tasks, HEADERS, 30);
  ensureHeaders_(lists, Object.keys(LISTS).map(function(name) {return name === 'Доверенность' ? 'Доверенность (проверка)' : name;}));
  extendHeaders_(users, USER_HEADERS.concat(['Имя в реестре договоров']), 4);
  if (users.getLastRow() === 1) users.appendRow([owner, 'Куторжевский', 'Администратор', 'да']);
  var accounts = readUsers();
  if (!accounts.some(function(u) {return u.email === owner && u.active && u.role === 'admin';})) throw new Error('Проверьте доступ владельца.');
  // Retain existing reference values and add only missing supported entries.
  Object.keys(LISTS).forEach(function(name, index) {
    var col = index + 1;
    var n = Math.max(1, lists.getLastRow() - 1);
    var values = lists.getRange(2,col,n,1).getDisplayValues().map(function(row) {return row[0];});
    var offset = values.reduce(function(last,v,i) {return v ? i+1 : last;},0);
    var missing = LISTS[name].filter(function(v) {return values.indexOf(v) < 0;});
    if (missing.length) lists.getRange(2+offset,col,missing.length,1).setValues(missing.map(function(v){return [v];}));
  });
  applyValidations(tasks);
}
function extendHeaders_(sheet, expected, base) {
  if (!sheet.getLastRow()) return ensureHeaders_(sheet,expected);
  checkHeaders_(sheet,expected.slice(0,base));
  if (sheet.getLastColumn() === base) {
    if (sheet.getMaxColumns()<expected.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), expected.length-sheet.getMaxColumns());
    sheet.getRange(1,base+1,1,expected.length-base).setValues([expected.slice(base)]);
  } else checkHeaders_(sheet,expected);
}
function ensureHeaders_(sheet, expected) {
  if (sheet.getLastRow() === 0) {
    if (sheet.getMaxColumns()<expected.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), expected.length-sheet.getMaxColumns());
    sheet.getRange(1,1,1,expected.length).setValues([expected]);
    sheet.setFrozenRows(1);
  } else checkHeaders_(sheet,expected);
}
function checkHeaders_(sheet, expected) {
  if (!sheet || sheet.getLastColumn() < expected.length ||
      sheet.getRange(1,1,1,expected.length).getDisplayValues()[0].some(function(v,i){return v.trim() !== expected[i];})) {
    throw new Error('Заголовки реестра не совпадают. Обратитесь к администратору.');
  }
}
function doGet() {
  return respond({ ok: true, data: { service: 'level-registry' } });
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) || '{}';
    if (raw.length > 30000) throw new Error('Запрос слишком большой.');
    var body = JSON.parse(raw);
    var method = String(body.method || '');
    var args = Array.isArray(body.args) ? body.args : [];
    if (method === 'config') return respond({ ok: true, data: configData() });
    var user = requireUser(body.token);
    var data;
    if (method === 'whoami') data = whoami(user);
    else if (method === 'lookupContract') data = lookupRegistryContract_(user,args[0]);
    else if (method === 'searchAgencies') data = searchRegistryAgencies_(user,args[0],args[1]);
    else if (method === 'listCourts') data = listCourts_(user);
    else if (method === 'listExecutors') data = listExecutors_(user);
    else if (method === 'listRoutes') data = listRoutes_(user);
    else if (method === 'saveRoute') data = saveRoute_(user, args[0] || {});
    else if (method === 'listTasks') data = listTasks(user, args);
    else if (method === 'createTask') data = createTask(user, args[0] || {});
    else if (method === 'updateTask') data = updateTask(user, args[0] || {});
    else if (method === 'saveTask') data = saveTask(user, args[0] || {});
    else throw new Error('Неизвестный метод.');
    return respond({ ok: true, data: data });
  } catch (error) {
    return respond({ ok: false, error: error && /^(Запрос|Нет доступа|Недоступно|Войдите|Вход|Проверьте|Некоррект|Неизвестный|Задание|Заполните|Недопустим|Укажите|Реестр|Назначать|Только|Срок|Сначала|Для суда|Сессия|Заголовки|Поле)/.test(error.message || '') ? error.message : 'Операция недоступна. Обратитесь к администратору.' });
  }
}

function configData() {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('FIREBASE_WEB_KEY') || props.getProperty('FIREBASE_API_KEY') || '';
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
  var person = people.find(function (item) { return item.email === email && item.active; });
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
  if (user.role === 'admin') tasks = enrichTasks_(tasks);
  var people = user.role === 'admin' ? readUsers().filter(function (item) { return item.active; }) : [];
  return {
    registry: true,
    email: user.email,
    role: user.role,
    surname: user.surname,
    reps: user.role === 'admin' ? people.filter(function (item) { return item.role === 'rep'; }).map(function (item) { return item.surname; }) : [],
    helpers: user.role === 'admin' ? people.filter(function (item) { return item.role === 'courier'; }).map(function (item) { return {email:item.email,surname:item.surname}; }) : [],
    tasks: tasks
  };
}

function createTask(user, payload) {
  if (user.role !== 'admin' && user.role !== 'rep') throw new Error('Недоступно: ваша роль не может создавать задания.');
  payload = payload || {};
  var placeType = oneOf(payload.placeType, LISTS['Тип места'], 'Тип места');
  var court = placeType === 'Суд', caseItem = {}, authority = {}, office = {}, lookupResult;
  if (court) {
    lookupResult = lookupRegistryContract_(user,payload.contract);
    caseItem = lookupResult.cases.find(function(c){return c.key === payload.caseKey;});
    if (lookupResult.found === false) throw new Error('Договор не найден или недоступен.');
    if (lookupResult.cases.length) {
      if (!caseItem || !caseItem.agency) throw new Error('Для суда выберите карточку дела по номеру договора.');
    } else {
      var manualCourt=requiredText(payload.place,'Суд или орган');
      caseItem = {agency:manualCourt,address:matchAddress_(addressRows_(sourceBook_()),'court',manualCourt).address,lawyer:lookupResult.lawyer,principal:lookupResult.principals,client:lookupResult.client,key:''};
    }
    authority = lookupResult.authority || {};
  } else {
    var type = placeCode_(placeType);
    if (type) office = matchAddress_(addressRows_(sourceBook_()), type, payload.place, payload.agencyId);
    if (payload.agencyId && !office.name) throw new Error('Укажите орган из справочника.');
  }
  var categories = categoryList(payload.categories || payload.category);
  var details = requiredText(payload.details, 'Суть');
  if (details.length > 6001) throw new Error('Суть задания должна быть не длиннее 6000 символов.');
  var due = isoDay_(payload.due, 'Срок окончания');
  var start = payload.start ? isoDay_(payload.start, 'Срок начала') : '';
  if (start && start > due) throw new Error('Срок начала не может быть позже окончания.');
  if (payload.booked && !/^\d{4}-\d{2}-\d{2}T(?:[01]\d|2[0-3]):[0-5]\d$/.test(String(payload.appointmentAt || ''))) throw new Error('Укажите дату и время записи.');
  var priority = oneOf(payload.priority, LISTS['Приоритет'], 'Приоритет');
  var where = court ? oneOf(payload.where, LISTS['Где дело'], 'Где дело') : '';
  var sheet = taskSheet();
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var id = nextId(sheet);
    var now = stamp();
    var representative = hasOwn_(payload, 'representative') && text(payload.representative) ? limited_(payload.representative, 200, 'Представитель') : user.surname;
    var courtName = hasOwn_(payload, 'place') ? limited_(payload.place, 350, 'Суд или орган') : text(caseItem.agency);
    var place = requiredText(court ? courtName : office.name || payload.place, 'Суд или орган');
    var row = blankRow();
    row[0] = id;
    row[1] = now;
    row[2] = user.email;
    row[3] = representative;
    row[4] = picked_(payload, 'lawyer', caseItem.lawyer, 200, 'Юрист');
    row[5] = court ? text(lookupResult.contract) : text(payload.contract);
    row[6] = placeType;
    row[7] = place;
    row[8] = court ? picked_(payload, 'address', caseItem.address, 350, 'Адрес') : text(office.address);
    row[10] = picked_(payload, 'judge', caseItem.judge, 200, 'Судья');
    row[11] = picked_(payload, 'hall', caseItem.room, 80, 'Зал');
    row[12] = picked_(payload, 'caseNo', caseItem.caseRef, 160, 'Номер дела');
    row[13] = where;
    row[14] = categories.join(', ');
    row[15] = details;
    row[16] = start;
    row[17] = due;
    row[18] = payload.booked ? text(payload.appointmentAt) : '';
    row[19] = priority;
    row[20] = 'Новое';
    row[29] = now + ', ' + actor(user);
    [picked_(payload,'principal',caseItem.principal,350,'Доверитель'),picked_(payload,'client',caseItem.client,350,'Клиент'),picked_(payload,'claimants',caseItem.claimants,1000,'Истцы'),picked_(payload,'respondents',caseItem.respondents,1000,'Ответчики'),caseItem.others,caseItem.caseUrl,authority.authorityScope,authority.authoritySubstitution,authority.authorityCheck,caseItem.key].forEach(function(v,i){row[30+i]=text(v);});
    sheet.appendRow(row);
    SpreadsheetApp.flush();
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
  if (!found || !taskVisible(user, found.task, 'all')) throw new Error('Задание не найдено или недоступно.');
  var admin = user.role === 'admin';
  if ((patch.assignee != null || patch.assignedDate != null || patch.approve) && !admin) {
    throw new Error('Назначать исполнителя может только администратор.');
  }
  if (user.role === 'courier' && (Object.keys(patch).some(function(k){return ['id','result','status'].indexOf(k)<0;}) ||
      (patch.status != null && patch.status !== 'Выполнено'))) throw new Error('Недоступно: исполнитель может внести результат или отметить выполнение.');
  if (user.role === 'rep' && (Object.keys(patch).some(function(k){return ['id','status','comment','details','categories','start','due','priority','where'].indexOf(k)<0;}) ||
      (patch.status != null && ['Выполнено','Отменено','Приостановлено'].indexOf(patch.status)<0))) throw new Error('Недоступно: представитель может закрыть только своё задание.');
  var values = found.values.slice();
  if (patch.status != null) values[20] = oneOf(patch.status, LISTS['Статус'], 'Статус');
  var contentEdit=['details','categories','start','due','priority','where'].some(function(k){return patch[k]!=null;});
  if (contentEdit && ['Выполнено','Отменено'].indexOf(found.task.status)>=0) throw new Error('Задание уже закрыто.');
  if (patch.details != null) {
    values[15] = requiredText(patch.details,'Суть задания');
    if(values[15].length>6001) throw new Error('Недопустимый размер описания.');
  }
  if (patch.categories != null) values[14] = categoryList(patch.categories).join(', ');
  if (patch.start != null) values[16] = patch.start ? isoDay_(patch.start,'Срок начала') : '';
  if (patch.due != null) values[17] = isoDay_(patch.due,'Срок окончания');
  if (contentEdit && cellDay(values[16]) && cellDay(values[16])>cellDay(values[17])) throw new Error('Срок начала не может быть позже окончания.');
  if (patch.priority != null) values[19] = oneOf(patch.priority,LISTS['Приоритет'],'Приоритет');
  if (patch.where != null && found.task.placeType === 'Суд') values[13] = oneOf(patch.where,LISTS['Где дело'],'Где дело');
  if (admin && patch.assignee != null) {
    var assignee = normalizeEmail_(patch.assignee);
    if (assignee && !readUsers().some(function(u){return u.role === 'courier' && u.active && u.email === assignee;})) throw new Error('Укажите активного исполнителя.');
    values[21] = assignee;
  }
  if (admin && patch.assignedDate != null) values[22] = patch.assignedDate ? isoDay_(patch.assignedDate,'Дата распределения') : '';
  if (patch.approve && (!values[21] || !values[22])) throw new Error('Укажите исполнителя и дату распределения.');
  if (patch.approve && ['Выполнено','Отменено'].indexOf(values[20]) >= 0) throw new Error('Задание уже закрыто.');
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
  var first = contentEdit ? 14 : 21;
  sheet.getRange(found.row, first, 1, 31-first).setValues([values.slice(first-1,30).map(function(v){return typeof v === 'string' && v.charAt(0) === '=' ? "'"+v : v;})]);
  SpreadsheetApp.flush();
  return { registry: true, id: id };
}

function saveTask(user, payload) {
  if (payload && payload.id) return updateTask(user, payload);
  return createTask(user, payload || {});
}

function taskVisible(user, task, scope) {
  if (user.role === 'admin') return scopeFilter(task, scope || 'all', user);
  if (user.role === 'courier') return normalizeEmail_(task.assignee) === user.email && task.status !== 'Отменено';
  return normalizeEmail_(task.creator) === user.email;
}

function scopeFilter(task, scope, user) {
  if (!scope || scope === 'all') return true;
  if (scope === 'mine' || scope === 'self') return normalizeEmail_(task.creator) === user.email || normalizeEmail_(task.assignee) === user.email;
  return task.rep === scope || task.assignee === scope;
}

function normalizeEmail_(v) { return String(v || '').trim().toLowerCase(); }
function verifyGoogleToken(token) {
  var denied = 'Сессия Google не подтверждена. Войдите заново.';
  var props = PropertiesService.getScriptProperties();
  var project = props.getProperty('FIREBASE_PROJECT_ID');
  var key = props.getProperty('FIREBASE_WEB_KEY') || props.getProperty('FIREBASE_API_KEY');
  if (!project || !key || typeof token !== 'string' || token.length > 7000 ||
      !/^[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+$/.test(token)) throw new Error(denied);
  try {
    var segment = token.split('.')[1];
    var claims = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(segment.padEnd(Math.ceil(segment.length/4)*4,'='))).getDataAsString('UTF-8'));
    var now = Math.floor(Date.now()/1000);
    if (claims.aud !== project || claims.iss !== 'https://securetoken.google.com/'+project ||
        !Number.isInteger(claims.exp) || claims.exp <= now || !Number.isInteger(claims.iat) || claims.iat > now+90 ||
        !claims.sub || !claims.firebase || claims.firebase.sign_in_provider !== 'google.com') throw new Error(denied);
    var response = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:lookup?key='+encodeURIComponent(key), {
      method:'post', contentType:'application/json', payload:JSON.stringify({idToken:token}), muteHttpExceptions:true, followRedirects:false
    });
    if (response.getResponseCode() !== 200) throw new Error(denied);
    var users = JSON.parse(response.getContentText()).users;
    if (!Array.isArray(users) || users.length !== 1) throw new Error(denied);
    var account = users[0], email = normalizeEmail_(account.email);
    if (account.localId !== claims.sub || account.disabled === true || account.emailVerified !== true ||
        !email || email !== normalizeEmail_(claims.email) ||
        !Array.isArray(account.providerUserInfo) || !account.providerUserInfo.some(function(p){return p.providerId === 'google.com';}) ||
        (Number(account.validSince)>0 && (!Number.isInteger(claims.auth_time) || claims.auth_time<Number(account.validSince)))) throw new Error(denied);
    return email;
  } catch (_) { throw new Error(denied); }
}
function readUsers() {
  var sheet = openRegistry().getSheetByName(SHEET_USERS);
  if (!sheet || sheet.getLastRow() < 2) return [];
  checkHeaders_(sheet,USER_HEADERS);
  var entries = sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.min(5,sheet.getLastColumn())).getValues().map(function (row) {
    var roleName = String(row[2] || '').trim().toLowerCase();
    return {
      email: String(row[0] || '').trim().toLowerCase(),
      surname: String(row[1] || '').trim(),
      role: ROLE_KEYS[roleName] || '',
      active: activeValue(row[3]),
      registryName: String(row[4] || '').trim()
    };
  });
  return entries.filter(function(u) { return u.email && u.surname && u.role && entries.filter(function(v){return v.email === u.email;}).length === 1; });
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
    modified: text(values[29]),
    principal: text(values[30]), client: text(values[31]), claimants: text(values[32]), respondents: text(values[33]), others: text(values[34]),
    caseUrl: text(values[35]), authorityScope: text(values[36]), authoritySubstitution: text(values[37]), authorityCheck: text(values[38]), caseKey: text(values[39])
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

function applyValidations(tasks) {
  var map = {7:'Тип места',14:'Где дело',20:'Приоритет',21:'Статус',28:'Доверенность'};
  Object.keys(map).forEach(function(column) {
    var rule = SpreadsheetApp.newDataValidation().requireValueInList(LISTS[map[column]], true).setAllowInvalid(false).build();
    tasks.getRange(2, Number(column), Math.max(tasks.getMaxRows()-1,1),1).setDataValidation(rule);
  });
}
function isoDay_(raw,label) {
  var value=String(raw || '').trim();
  var date=new Date(value+'T00:00:00Z');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value) || isNaN(date.getTime()) || date.toISOString().slice(0,10)!==value) throw new Error('Укажите действительную дату: '+label+'.');
  return value;
}
function openRegistry() {
  var id = PropertiesService.getScriptProperties().getProperty('REGISTRY_SHEET_ID');
  if (!id) throw new Error('Не задано свойство скрипта REGISTRY_SHEET_ID.');
  return SpreadsheetApp.openById(id);
}

function taskSheet() {
  var sheet = openRegistry().getSheetByName(SHEET_TASKS);
  checkHeaders_(sheet,HEADERS);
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

function hasOwn_(obj, key) { return Object.prototype.hasOwnProperty.call(obj || {}, key); }
function limited_(value, max, label) {
  var clean = text(value);
  if (clean.length > max) throw new Error('Поле «' + label + '» длиннее ' + max + ' символов.');
  return clean;
}
function picked_(payload, key, fallback, max, label) {
  return hasOwn_(payload, key) ? limited_(payload[key], max, label) : text(fallback);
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

// Reads previously configured private reference sources; never copies source IDs into the frontend.
const TYPES_ = ['court','police','mfc','fssp','other'];
function placeCode_(place) {return ({'МВД / ГИБДД':'police','МФЦ':'mfc','ФССП':'fssp','Иной орган':'other','Другое':'other','Орган государственной власти':'other'})[place] || '';}
function fail_(msg) {throw new Error(msg);}
function validDate_(value) {try {return isoDay_(value,'Дата')===value;} catch (_) {return false;}}
function getSheet_(book,name,headers) {var sheet=book.getSheetByName(name);checkHeaders_(sheet,headers);return sheet;}
function sourceBook_() {
  var props=PropertiesService.getScriptProperties();
  var id=props.getProperty('COURIER_SHEET_ID');
  if (!id) throw new Error('Реестр справочников не настроен.');
  return SpreadsheetApp.openById(id);
}
function lookupRegistryContract_(user,raw) {
  if (!['admin','rep'].includes(user.role)) throw new Error('Недоступно: реестр договоров.');
  return lookup_(contractsBook_(),contractNumber_(raw),user);
}
function contractsBook_() {
  var props=PropertiesService.getScriptProperties();
  var id=props.getProperty('CONTRACTS_SHEET_ID');
  if (!id) {
    try {
      var conf=readConfig_(sourceBook_());
      id=conf['CONTRACTS_SHEET_ID'] || conf['Реестр договоров: ID'];
    } catch (_) { id=''; }
  }
  if (!id) fail_('Реестр договоров не настроен.');
  return SpreadsheetApp.openById(id);
}
function listCourts_(user) {
  if (user.role !== 'admin' && user.role !== 'rep') throw new Error('Недоступно: справочник судов.');
  return addressRows_(sourceBook_()).filter(function(row) {
    return row.type === 'court' && !/миров/i.test(row.name || '');
  }).map(function(row) {
    return {name: row.name, address: row.address || '', metro: row.metro || ''};
  });
}
function searchRegistryAgencies_(user,place,query) {
  if (!['admin','rep'].includes(user.role)) throw new Error('Недоступно: справочник органов.');
  var type=placeCode_(place);
  if (!type || typeof query !== 'string' || query.length > 350) throw new Error('Укажите название органа.');
  var key=addressKey_(query);
  if (key.length<2) return [];
  var words=key.split(' ');
  return addressRows_(sourceBook_()).filter(function(r){return r.type===type && words.every(function(k){return addressKey_([r.name,r.locality].concat(r.aliases).join(' ')).includes(k);});}).slice(0,20).map(function(r){return {id:r.id,name:r.name,address:r.address,locality:r.locality};});
}
function contractNumber_(v) {
  if (typeof v !== 'string') fail_('Укажите номер договора.');
  const result = v.replace(/^\s*№\s*/,'').normalize('NFKC').toUpperCase().replace(/\s+/g,'');
  if (!result || !/^[0-9A-ZА-ЯЁ][0-9A-ZА-ЯЁ/._-]{0,59}$/.test(result)) fail_('Введите полный номер договора из реестра.');
  return result;
}
function compact_(v) { return String(v || '').replace(/^\s*№\s*/,'').normalize('NFKC').toUpperCase().replace(/\s+/g,''); }
function contractKey_(v) {
  var compact=compact_(v);
  var digits=compact.match(/^(\d+)(?:\/П)?$/);
  return digits ? digits[1] : compact;
}

function readConfig_(db) {
  const sh = getSheet_(db,'Источники',['Параметр','Значение']);
  const conf = {};
  if (sh.getLastRow()>1) sh.getRange(2,1,sh.getLastRow()-1,2).getDisplayValues().forEach(x=>{conf[x[0]]=x[1];});
  return conf;
}
function lookup_(book, contract, user) {
  var found=lookupFromTables_(sheetTable_(namedSheet_(book,'Договоры')),sheetTable_(namedSheet_(book,'Дела')),sheetTable_(namedSheet_(book,'Доверенности')),contract,user);
  if (!found.found) return found;
  var addresses=[];
  try { addresses=addressRows_(sourceBook_()); } catch (_) { addresses=[]; }
  found.cases.forEach(function(item){ item.address=matchAddress_(addresses,'court',item.agency).address || ''; });
  return found;
}
function namedSheet_(book, name) {
  var sheet=book.getSheetByName(name);
  if (!sheet) fail_('Проверьте заголовки реестра договоров.');
  return sheet;
}
function sheetTable_(sheet) {
  var width=sheet.getLastColumn();
  if (!width || sheet.getLastRow()<1) fail_('Проверьте заголовки реестра договоров.');
  var head=sheet.getRange(1,1,1,width).getDisplayValues()[0].map(function(x){return String(x||'').trim();});
  var map={};
  head.forEach(function(name,index){ if (name && map[name]==null) map[name]=index; });
  var data=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,width).getDisplayValues():[];
  return {map:map, rows:data};
}
function col_(row, map, name) { var index=map[name]; return index==null ? '' : String(row[index]||'').trim(); }
function headerNamed_(map, exact, prefix) {
  if (map[exact]!=null) return exact;
  var names=Object.keys(map);
  for (var i=0;i<names.length;i++) if (names[i].indexOf(prefix)===0) return names[i];
  return '';
}
function requireCols_(map, names) {
  if (names.some(function(name){return map[name]==null;})) fail_('Проверьте заголовки реестра договоров.');
}
function represents_(cell, surname) {
  var wanted=addressKey_(surname);
  if (!wanted) return false;
  return String(cell||'').split(/[,;/|\n]+/).some(function(part){return addressKey_(part)===wanted;});
}
function dayKey_(value) {
  var source=String(value||'').trim();
  var iso=source.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return iso[1]+'-'+iso[2]+'-'+iso[3];
  var ru=source.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  if (!ru) return '';
  return ru[3]+'-'+('0'+ru[2]).slice(-2)+'-'+('0'+ru[1]).slice(-2);
}
function moscowToday_() {
  return typeof Utilities!=='undefined' && Utilities.formatDate ? Utilities.formatDate(new Date(),'Europe/Moscow','yyyy-MM-dd') : '2026-12-13';
}
function caseKey_(identity) {
  if (typeof Utilities!=='undefined' && Utilities.computeDigest) {
    return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,identity,Utilities.Charset.UTF_8)
      .map(function(x){return ('0'+((x+256)%256).toString(16)).slice(-2);}).join('');
  }
  return identity;
}
function lookupFromTables_(contracts, cases, authorities, contract, user, today) {
  requireCols_(contracts.map, ['ID договора','Номер договора','Клиент','Доверители','Юрист','Представитель']);
  requireCols_(cases.map, ['ID дела','ID договора','Номер договора','Номер дела','Суд']);
  requireCols_(authorities.map, ['ID доверенности','ID договора','Номер договора','Вид','Доверитель','Кому выдана','Право передоверия','Срок действия до']);
  var key=contractKey_(contract);
  var empty={found:false, contract:key, cases:[], authority:autoAuthority_([])};
  if (user.role!=='admin' && !user.registryName) fail_('Нет доступа к договорам: администратор должен связать аккаунт с реестром.');
  var matched=contracts.rows.filter(function(row){return contractKey_(col_(row,contracts.map,'Номер договора'))===key;});
  if (matched.length!==1) {
    if (matched.length>1 && user.role==='admin') fail_('В реестре несколько договоров с одним номером. Нужна сверка.');
    return empty;
  }
  if (user.role!=='admin' && !represents_(col_(matched[0],contracts.map,'Представитель'), user.registryName)) return empty;
  var agreement=matched[0];
  var contractId=col_(agreement,contracts.map,'ID договора');
  var number=col_(agreement,contracts.map,'Номер договора');
  var record={
    found:true,
    contract:number,
    client:col_(agreement,contracts.map,'Клиент'),
    principals:col_(agreement,contracts.map,'Доверители'),
    lawyer:col_(agreement,contracts.map,'Юрист'),
    representative:col_(agreement,contracts.map,'Представитель')
  };
  var items=new Map();
  cases.rows.forEach(function(row){
    var linkedId=col_(row,cases.map,'ID договора');
    if (linkedId ? linkedId!==contractId : contractKey_(col_(row,cases.map,'Номер договора'))!==key) return;
    if (!col_(row,cases.map,'ID дела') && !col_(row,cases.map,'Номер дела') && !col_(row,cases.map,'Суд')) return;
    var item={
      lawyer:record.lawyer, client:record.client, principal:record.principals,
      caseRef:col_(row,cases.map,'Номер дела'), agency:col_(row,cases.map,'Суд'),
      judge:col_(row,cases.map,'Судья'), room:col_(row,cases.map,'Зал'),
      claimants:col_(row,cases.map,'Истцы / заявители'), respondents:col_(row,cases.map,'Ответчики'),
      others:col_(row,cases.map,'Иные участники'), caseStatus:col_(row,cases.map,'Статус дела'),
      hearingDate:col_(row,cases.map,'Ближайшее заседание'), hearingTime:col_(row,cases.map,'Время заседания'),
      uid:col_(row,cases.map,'УИД'), instance:col_(row,cases.map,'Инстанция'),
      roomAsOf:col_(row,cases.map,'Дата заседания для зала'), caseUrl:col_(row,cases.map,'Ссылка на карточку суда')
    };
    if (item.caseUrl && !/^https:\/\/[^\s]+$/i.test(item.caseUrl)) item.caseUrl='';
    var identity=[item.caseRef,item.uid,item.agency,item.instance,item.principal,item.client].join('\n');
    var itemKey=caseKey_(identity);
    var stored=Object.assign({},item,{key:itemKey});
    if (items.has(itemKey) && JSON.stringify(items.get(itemKey))!==JSON.stringify(stored)) fail_('В реестре несколько несовпадающих записей об одном деле. Нужна сверка.');
    items.set(itemKey, stored);
  });
  record.cases=Array.from(items.values());
  record.authority=readAuthorities_(authorities, contractId, number, today||moscowToday_());
  return record;
}
function readAuthorities_(table, contractId, number, today) {
  var expiredHeader=headerNamed_(table.map,'Истекла на 13.12.2026','Истекла');
  var rows=[];
  table.rows.forEach(function(row){
    var id=col_(row,table.map,'ID доверенности');
    if (!id) return;
    var linkedId=col_(row,table.map,'ID договора');
    if (linkedId ? linkedId!==contractId : contractKey_(col_(row,table.map,'Номер договора'))!==contractKey_(number)) return;
    if (rows.some(function(item){return item.authorityId===id;})) fail_('Дубли доверенности в реестре. Нужна сверка.');
    var expiry=dayKey_(col_(row,table.map,'Срок действия до'));
    if (expiry && !validDate_(expiry)) expiry='';
    var expiredFlag=String(col_(row,table.map,expiredHeader)||'').trim().toLowerCase();
    var expired=/^(да|истекла|true|1)$/.test(expiredFlag) || Boolean(expiry && expiry<today);
    var right=String(col_(row,table.map,'Право передоверия')||'').trim();
    var noSubstitution=/^(нет|без права)/i.test(right);
    var holder=col_(row,table.map,'Кому выдана');
    var issues=[];
    if (expired) issues.push('истекла');
    else if (!expiry) issues.push('срок не установлен');
    if (!right) issues.push('право передоверия не подтверждено');
    if (noSubstitution) issues.push('без права передоверия');
    if (holder) issues.push('кому выдана: '+holder);
    rows.push({
      authorityId:id, authorityIssuer:col_(row,table.map,'Доверитель'), authorityHolder:holder,
      authorityRef:col_(row,table.map,'Реестровый номер'), authorityExpiry:expiry, expired:expired, noSubstitution:noSubstitution,
      authorityScope:col_(row,table.map,'Вид'), authoritySubstitution:right,
      authorityCheck:issues.length?issues.join('; '):'Доверенность в сроке. Кому выдана: '+(holder||'не указано')+'.'
    });
  });
  return autoAuthority_(rows, today);
}

const ADDRESS_HEADERS_=['ID','Тип','Название','Адрес','Населённый пункт','Псевдонимы'];
function addressKey_(v) {
  return String(v||'').normalize('NFKC').toLowerCase().replace(/ё/g,'е')
    .replace(/[^a-zа-я0-9]+/g,' ').trim();
}
function addressRows_(db) {
  if(!db.getSheetByName('Адреса')) return [];
  const sh=getSheet_(db,'Адреса',ADDRESS_HEADERS_);
  const width=Math.max(sh.getLastColumn(), ADDRESS_HEADERS_.length);
  const head=sh.getRange(1,1,1,width).getDisplayValues()[0].map(function(x){return String(x||'').trim();});
  const metroAt=head.findIndex(function(h){return /^метро$/i.test(h) || /станци[яи].*метро/i.test(h);});
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,width).getDisplayValues():[];
  return rows.filter(r=>r[0]&&TYPES_.includes(r[1])&&r[2]).map(r=>({
    id:r[0], type:r[1], name:r[2], address:r[3]||'', locality:r[4]||'', aliases:(r[5]||'').split('|'),
    metro: metroAt>=0 ? String(r[metroAt]||'').trim() : ''
  }));
}
function matchAddress_(rows,type,name,id) {
  const key=addressKey_(name);
  if(!id&&!key) return {address:''};
  const found=rows.filter(r=>r.type===type&&(id?r.id===id:[r.name,r.name+' '+r.locality].concat(r.aliases).some(x=>addressKey_(x)===key)));
  if(id && found.length!==1) fail_('Орган больше не найден в справочнике. Выберите его заново.');
  if(found.length===1) return found[0];
  const distinct=new Set(found.map(r=>addressKey_(r.address)));
  if(found.length>1&&distinct.size===1&&found[0].address) return found[0];
  return {address:''};
}
function autoAuthority_(rows, today) {
  today=today||moscowToday_();
  var valid=rows.filter(function(r){return r.authorityExpiry && r.authorityExpiry>=today && !r.expired && !r.noSubstitution;});
  var unique=new Map(valid.map(function(r){return [r.authorityId,r];}));
  if(unique.size===1) {
    var chosen=Object.assign({},unique.values().next().value);
    delete chosen.expired; delete chosen.noSubstitution;
    return chosen;
  }
  if(rows.length===1) {
    var only=Object.assign({},rows[0]);
    delete only.expired; delete only.noSubstitution;
    return only;
  }
  return {authorityCheck:unique.size>1?'В реестре несколько действующих доверенностей. Секретарь уточнит подходящую.':
    rows.length?'Не найден однозначный действующий оригинал. Задание можно сохранить; доверенность уточнит секретарь.':
    'По договору нет связанной доверенности. Задание можно сохранить; доверенность добавит секретарь.'};
}
var ROUTE_HEADERS_ = ['Дата', 'ID задания', 'Порядковый номер', 'Исполнитель', 'ID маршрута', 'Создал', 'Создано'];
var EXECUTOR_HEADERS_ = ['Порядок', 'ФИО', 'Группа', 'Активен'];
function routeRole_(user) {
  if (user.role !== 'admin') throw new Error('Недоступно: маршруты формирует администратор.');
}
function routesBook_() {
  var id = PropertiesService.getScriptProperties().getProperty('ROUTES_SHEET_ID');
  if (!id) throw new Error('Реестр маршрутов не подключён.');
  return SpreadsheetApp.openById(id);
}
function partySurnames_(value) {
  var seen = {};
  return String(value || '').split(/[,;\n]+/).map(function(part) {
    return String(part || '').trim().split(/\s+/)[0] || '';
  }).filter(function(name) {
    if (!name || seen[name]) return false;
    seen[name] = true;
    return true;
  }).slice(0, 4);
}
function applyContractParties_(task, row, map) {
  if (!task.rep) task.rep = col_(row, map, 'Представитель');
  if (!task.lawyer) task.lawyer = col_(row, map, 'Юрист');
  return task;
}
function enrichTasks_(tasks) {
  var pending = tasks.filter(function(task) { return task.contract && (!task.rep || !task.lawyer); });
  if (!pending.length) return tasks;
  var table;
  try { table = sheetTable_(namedSheet_(contractsBook_(), 'Договоры')); }
  catch (error) { return tasks; }
  if (table.map['Номер договора'] == null) return tasks;
  var byKey = {};
  table.rows.forEach(function(row) {
    var key = contractKey_(col_(row, table.map, 'Номер договора'));
    if (key && !byKey[key]) byKey[key] = row;
  });
  pending.forEach(function(task) {
    var row = byKey[contractKey_(task.contract)];
    if (row) applyContractParties_(task, row, table.map);
  });
  return tasks;
}
function executorsFromValues_(rows) {
  return rows.map(function(row) {
    return {
      order: Number(String(row[0] || '').replace(',', '.')) || 0,
      name: String(row[1] || '').trim(),
      group: String(row[2] || '').trim(),
      active: activeValue(row[3])
    };
  }).filter(function(item) { return item.name && item.active; }).sort(function(a, b) {
    return a.order - b.order || a.name.localeCompare(b.name, 'ru');
  });
}
function readExecutors_() {
  var sheet = getSheet_(routesBook_(), 'Исполнители', EXECUTOR_HEADERS_);
  if (sheet.getLastRow() < 2) return [];
  return executorsFromValues_(sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getDisplayValues());
}
function listExecutors_(user) {
  routeRole_(user);
  return readExecutors_().map(function(item) { return { name: item.name, group: item.group }; });
}
function routeDay_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime()) && typeof Utilities !== 'undefined') {
    return Utilities.formatDate(value, TZ, 'yyyy-MM-dd');
  }
  var textValue = String(value || '').trim();
  var iso = textValue.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return iso[0];
  var ru = textValue.match(/^(\d{2})\.(\d{2})\.(\d{4})/);
  return ru ? ru[3] + '-' + ru[2] + '-' + ru[1] : textValue;
}
function readRouteRows_() {
  var sheet = getSheet_(routesBook_(), 'Маршруты', ROUTE_HEADERS_);
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues().filter(function(row) { return row[1] && row[4]; });
}
function listRoutes_(user) {
  routeRole_(user);
  var grouped = {};
  readRouteRows_().forEach(function(row) {
    var id = String(row[4]);
    if (!grouped[id]) grouped[id] = { id: id, date: routeDay_(row[0]), executor: String(row[3] || ''), items: [] };
    grouped[id].items.push({ order: Number(row[2]) || 0, taskId: String(row[1]) });
  });
  return Object.keys(grouped).map(function(id) {
    var route = grouped[id];
    route.items.sort(function(a, b) { return a.order - b.order; });
    return { id: route.id, date: route.date, executor: route.executor, taskIds: route.items.map(function(item) { return item.taskId; }) };
  });
}
function nextRouteId_(rows) {
  var max = 0;
  rows.forEach(function(row) {
    var match = String(row[4] || '').match(/^М-(\d+)$/);
    if (match) max = Math.max(max, Number(match[1]));
  });
  return 'М-' + String(max + 1).padStart(6, '0');
}
function routeStatus_(current) {
  return ['Выполнено', 'Отменено', 'Приостановлено'].indexOf(current) >= 0 ? current : 'Распределено';
}
function planRouteWrite_(existing, spec) {
  var routeId = spec.routeId || nextRouteId_(existing);
  var byTask = new Map(), previous = [];
  existing.forEach(function(row, index) {
    if (String(row[4]) !== routeId) return;
    var id = String(row[1] || '');
    if (!id || byTask.has(id)) throw new Error('В маршруте есть неполная или повторная строка. Проверьте реестр.');
    byTask.set(id, {row: index + 2, values: row});
    previous.push(id);
  });
  if (spec.routeId && !previous.length) throw new Error('Маршрут не найден. Откройте список заново.');
  if (previous.some(function(id) { return spec.taskIds.indexOf(id) < 0; })) {
    throw new Error('В маршрут уже добавили другие задания. Откройте его заново.');
  }
  var first = previous.length ? byTask.get(previous[0]).values : null;
  var plan = {routeId: routeId, existing: [], append: [], priorIds: previous};
  spec.taskIds.forEach(function(id, index) {
    var entry = byTask.get(id), source = entry ? entry.values : first;
    var values = [spec.date, id, index + 1, spec.executor, routeId, source ? source[5] : spec.actor, source ? source[6] : spec.when];
    if (!entry) plan.append.push(values);
    else if (routeDay_(entry.values[0]) !== spec.date || Number(entry.values[2]) !== index + 1 || String(entry.values[3]) !== spec.executor) {
      plan.existing.push({row: entry.row, values: values});
    }
  });
  return plan;
}
function writeRoutePlan_(sheet, plan, lastRow) {
  if (plan.append.length) {
    var max = sheet.getMaxRows();
    var missing = lastRow + plan.append.length - max;
    if (missing > 0) sheet.insertRowsAfter(max, missing);
    sheet.getRange(lastRow + 1, 1, plan.append.length, 7).setValues(plan.append);
  }
  plan.existing.sort(function(a,b) { return a.row - b.row; });
  var batch = [];
  function writeBatch() {
    if (!batch.length) return;
    sheet.getRange(batch[0].row, 1, batch.length, 7).setValues(batch.map(function(item) { return item.values; }));
  }
  plan.existing.forEach(function(item) {
    if (batch.length && item.row !== batch[batch.length - 1].row + 1) { writeBatch(); batch = []; }
    batch.push(item);
  });
  writeBatch();
}
function saveRoute_(user, payload) {
  routeRole_(user);
  var date = isoDay_(payload.date, 'Дата');
  var executor = text(payload.executor);
  if (!readExecutors_().some(function(item) { return item.name === executor; })) throw new Error('Укажите исполнителя из списка.');
  var taskIds = [];
  (Array.isArray(payload.taskIds) ? payload.taskIds : []).forEach(function(id) {
    var clean = text(id);
    if (clean && taskIds.indexOf(clean) < 0) taskIds.push(clean);
  });
  if (!taskIds.length || taskIds.length > 80) throw new Error('Заполните маршрут: выберите задания.');
  var routeId = text(payload.routeId || '');
  if (routeId && !/^М-\d{6,}$/.test(routeId)) throw new Error('Некорректный маршрут.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_(routesBook_(), 'Маршруты', ROUTE_HEADERS_);
    var lastRow = sheet.getLastRow();
    var existing = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 7).getValues() : [];
    // A repeat of the same create request (network retry) updates the same route.
    if (!routeId) {
      var candidates = new Map();
      existing.forEach(function(row) {
        var key = String(row[4] || '');
        if (!key) return;
        if (!candidates.has(key)) candidates.set(key, []);
        candidates.get(key).push(row);
      });
      candidates.forEach(function(rows, key) {
        if (routeId || rows.length !== taskIds.length) return;
        if (rows.slice().sort(function(a,b) { return Number(a[2])-Number(b[2]); }).every(function(row,i) {
          return routeDay_(row[0]) === date && String(row[3]) === executor && String(row[1]) === taskIds[i];
        })) routeId = key;
      });
    }
    var now = stamp(), who = actor(user);
    var plan = planRouteWrite_(existing, {routeId: routeId, date: date, executor: executor, taskIds: taskIds, actor: who, when: now});
    var taskSheetRef = taskSheet();
    var updates = [];
    // Validate every member and both books before modifying any row.
    taskIds.forEach(function(id) {
      var found = findRow(taskSheetRef, id);
      if (!found || !taskVisible(user, found.task, 'all')) throw new Error('Задание не найдено или недоступно: ' + id);
      var status = routeStatus_(found.task.status);
      if (status !== 'Распределено') {
        if (plan.priorIds.indexOf(id) < 0) throw new Error('Задание закрыто или приостановлено: ' + id);
        return;
      }
      if (status === found.task.status && found.task.assignedDate === date) return;
      updates.push(found.row);
    });
    writeRoutePlan_(sheet, plan, lastRow);
    SpreadsheetApp.flush();
    try {
      updates.forEach(function(row) {
        taskSheetRef.getRange(row, 23).setValue(date);
        taskSheetRef.getRange(row, 30).setValue(now + ', ' + who);
        taskSheetRef.getRange(row, 21).setValue('Распределено');
      });
      SpreadsheetApp.flush();
    } catch (error) {
      throw new Error('Маршрут ' + plan.routeId + ' записан, но не все задания обновились. Откройте маршрут и повторите сохранение.');
    }
    return { id: plan.routeId, date: date, executor: executor };
  } finally {
    lock.releaseLock();
  }
}
