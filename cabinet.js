'use strict';
/* Post-login cabinet shell.
   Role keys that exist in this page: admin, rep, courier.
   Dashboard, task cards and day assignment use invented example rows only.
   Approving a day does not call the server. */
(function () {
  const EXAMPLE = 'Пример данных — не реальные задания.';
  const REPS = ['Иванов', 'Петрова', 'Смирнов', 'Орлова', 'Кузнецов'];
  const SELF = { admin: '', rep: 'Иванов', courier: 'Кузнецов' };
  const MENU = [
    { view: 'summary', label: 'Сводка', roles: ['admin'] },
    { view: 'mine', label: 'Мои задания', roles: ['admin', 'rep', 'courier'] },
    { view: 'registry', label: 'Все задания', roles: ['admin', 'rep'] },
    { view: 'registry', label: 'Реестр заданий', roles: ['admin', 'rep'] },
    { view: 'create', label: 'Создать задание', roles: ['admin', 'rep'] },
    { view: 'distribute', label: 'Распределение на день', roles: ['admin'] },
    { view: 'refs', label: 'Справочники', roles: ['admin'] },
    { view: 'users', label: 'Пользователи', roles: ['admin'] }
  ];
  const GEO = { court: 'Суд', gov: 'Госорган', other: 'Иное' };
  const URGENCY = [
    ['all', 'Любая срочность'],
    ['urgent', 'Срочно'],
    ['today', 'Сегодня'],
    ['week', 'На неделе'],
    ['none', 'Без срока']
  ];
  const CATEGORIES = ['Подать документ', 'Получить документ', 'Узнать информацию', 'Ознакомиться с материалом', 'Подписать / заверить', 'Другое'];
  const STATUSES = ['Новое', 'В работе', 'Исполнено'];

  const byId = id => document.getElementById(id);
  let cabinetRole = 'courier';
  let exampleMode = true;
  let activeLabel = '';
  let rows = null;
  let wired = false;

  function node(tag, text, className) {
    const el = document.createElement(tag);
    if (text != null) el.textContent = text;
    if (className) el.className = className;
    return el;
  }
  function atNoon(offset) {
    const d = new Date();
    d.setHours(12, 0, 0, 0);
    d.setDate(d.getDate() + offset);
    return d;
  }
  function iso(d) {
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return d.getFullYear() + '-' + m + '-' + day;
  }
  function ru(value) {
    if (!value) return 'Без срока';
    const [y, m, d] = value.split('-');
    return d + '.' + m + '.' + y;
  }
  function hoursAgo(h) { return Date.now() - h * 3600000; }
  function knownRole(role) {
    return role === 'admin' || role === 'rep' || role === 'courier' ? role : 'courier';
  }
  function seed() {
    const today = iso(atNoon(0));
    const tomorrow = iso(atNoon(1));
    const plus2 = iso(atNoon(2));
    const plus3 = iso(atNoon(3));
    return [
      { id: 'e1', category: 'Подать документ', geo: 'court', city: 'Примерск', district: 'Центральный', place: 'Примерный районный суд', address: 'ул. Образцовая, д. 1, зал 2', caseNo: 'ПРИМЕР-ДЕЛО-01', contract: 'ДОГ-ПРИМЕР-01', due: today, rush: true, rep: 'Иванов', assignee: 'Иванов', status: 'В работе', created: hoursAgo(30) },
      { id: 'e2', category: 'Получить документ', geo: 'gov', city: 'Примерск', district: 'Северный', place: 'Примерная инспекция', address: 'пр-т Демонстрационный, д. 8', caseNo: 'ПРИМЕР-ДЕЛО-02', contract: 'ДОГ-ПРИМЕР-02', due: today, rush: false, rep: 'Петрова', assignee: '', status: 'Новое', created: hoursAgo(3) },
      { id: 'e3', category: 'Узнать информацию', geo: 'court', city: 'Примерск', district: 'Центральный', place: 'Примерный городской суд', address: 'ул. Учебная, д. 4, зал 1', caseNo: 'ПРИМЕР-ДЕЛО-03', contract: 'ДОГ-ПРИМЕР-03', due: tomorrow, rush: false, rep: 'Петрова', assignee: 'Петрова', status: 'В работе', created: hoursAgo(26) },
      { id: 'e4', category: 'Подписать / заверить', geo: 'other', city: 'Образцов', district: 'Южный', place: 'Примерный МФЦ', address: 'ул. Типовая, д. 3', caseNo: 'ПРИМЕР-ДЕЛО-04', contract: 'ДОГ-ПРИМЕР-04', due: tomorrow, rush: true, rep: 'Орлова', assignee: 'Орлова', status: 'В работе', created: hoursAgo(5) },
      { id: 'e5', category: 'Ознакомиться с материалом', geo: 'court', city: 'Примерск', district: 'Центральный', place: 'Примерный районный суд', address: 'ул. Образцовая, д. 1, зал 4', caseNo: 'ПРИМЕР-ДЕЛО-05', contract: 'ДОГ-ПРИМЕР-05', due: plus3, rush: false, rep: 'Иванов', assignee: 'Иванов', status: 'В работе', created: hoursAgo(48) },
      { id: 'e6', category: 'Другое', geo: 'gov', city: 'Примерск', district: 'Северный', place: 'Примерная инспекция', address: 'пр-т Демонстрационный, д. 8', caseNo: 'ПРИМЕР-ДЕЛО-06', contract: 'ДОГ-ПРИМЕР-06', due: '', rush: false, rep: 'Смирнов', assignee: 'Смирнов', status: 'Новое', created: hoursAgo(2) },
      { id: 'e7', category: 'Получить документ', geo: 'court', city: 'Образцов', district: 'Южный', place: 'Примерный городской суд', address: 'ул. Учебная, д. 4, зал 3', caseNo: 'ПРИМЕР-ДЕЛО-07', contract: 'ДОГ-ПРИМЕР-07', due: today, rush: true, rep: 'Кузнецов', assignee: 'Кузнецов', status: 'В работе', created: hoursAgo(10) },
      { id: 'e8', category: 'Подать документ', geo: 'gov', city: 'Примерск', district: 'Северный', place: 'Примерная инспекция', address: 'пр-т Демонстрационный, д. 8', caseNo: 'ПРИМЕР-ДЕЛО-08', contract: 'ДОГ-ПРИМЕР-08', due: tomorrow, rush: false, rep: 'Петрова', assignee: '', status: 'Новое', created: hoursAgo(40) },
      { id: 'e9', category: 'Узнать информацию', geo: 'other', city: 'Образцов', district: 'Южный', place: 'Примерный МФЦ', address: 'ул. Типовая, д. 3, окно 2', caseNo: 'ПРИМЕР-ДЕЛО-09', contract: 'ДОГ-ПРИМЕР-09', due: plus2, rush: false, rep: 'Смирнов', assignee: 'Смирнов', status: 'Исполнено', created: hoursAgo(20) }
    ];
  }
  function data() {
    if (!rows) rows = seed();
    return rows;
  }
  function matchesUrgency(task, key) {
    if (key === 'all') return true;
    if (key === 'urgent') return !!task.rush;
    if (key === 'none') return !task.due;
    const today = iso(atNoon(0));
    if (key === 'today') return task.due === today;
    if (key === 'week') return !!task.due && task.due >= today && task.due <= iso(atNoon(6));
    return true;
  }
  function urgencyText(task) {
    if (task.rush) return 'Срочно';
    if (!task.due) return 'Без срока';
    if (task.due === iso(atNoon(0))) return 'Сегодня';
    if (task.due <= iso(atNoon(6))) return 'На неделе';
    return 'По сроку';
  }
  function fill(root, tasks, mode) {
    root.replaceChildren();
    if (!tasks.length) {
      root.append(node('p', 'В примере нет таких заданий.', 'lead'));
      return;
    }
    for (const task of tasks) root.append(card(task, mode));
  }
  function card(task, mode) {
    const box = node('div', null, 'task-row');
    const pills = node('div', null, 'pills');
    pills.append(node('span', task.category, 'pill'));
    pills.append(node('span', task.status, 'pill quiet'));
    box.append(pills);
    box.append(node('p', GEO[task.geo] + ' · ' + task.place, 'task-line'));
    box.append(node('p', task.address, 'task-line'));
    box.append(node('p', 'Дело: ' + task.caseNo, 'task-line'));
    box.append(node('p', 'Договор: ' + task.contract, 'task-line'));
    box.append(node('p', 'Срок: ' + ru(task.due) + ' · ' + urgencyText(task), 'task-line'));
    box.append(node('p', 'Исполнитель: ' + (task.assignee || 'Не назначен'), 'task-line'));
    if (mode === 'assign') {
      const label = node('label', 'Назначить');
      const select = node('select');
      select.dataset.id = task.id;
      for (const name of ['', ...REPS]) {
        const opt = node('option', name || 'Не назначен');
        opt.value = name;
        if (name === task.assignee) opt.selected = true;
        select.append(opt);
      }
      label.append(select);
      box.append(label);
    }
    return box;
  }
  function scopeControl(id, includeAll, initial) {
    const wrap = node('label', 'Чьи задания');
    const select = node('select');
    select.id = id;
    const options = [];
    if (cabinetRole !== 'admin') options.push(['self', 'Мои задания']);
    for (const name of REPS) {
      if (cabinetRole !== 'admin' && name === SELF[cabinetRole]) continue;
      options.push([name, name]);
    }
    if (includeAll) options.push(['all', 'Все']);
    for (const [value, text] of options) {
      const opt = node('option', text);
      opt.value = value;
      select.append(opt);
    }
    select.value = initial;
    select.addEventListener('change', refresh);
    wrap.append(select);
    return wrap;
  }
  function matchesScope(task, value) {
    if (value === 'all') return true;
    if (value === 'self') return task.rep === SELF[cabinetRole] || task.assignee === SELF[cabinetRole];
    return task.rep === value || task.assignee === value;
  }
  function selectFilter(label, id, pairs) {
    const wrap = node('label', label);
    const select = node('select');
    select.id = id;
    for (const [value, text] of pairs) {
      const opt = node('option', text);
      opt.value = value;
      select.append(opt);
    }
    select.addEventListener('change', refresh);
    wrap.append(select);
    return wrap;
  }
  function buildFilters() {
    const root = byId('adminFilters');
    if (root.childElementCount) return;
    const cities = ['all', 'Примерск', 'Образцов', 'Центральный', 'Северный', 'Южный'];
    root.append(
      selectFilter('Срочность', 'filterUrgency', URGENCY),
      selectFilter('Место', 'filterGeo', [['all', 'Все места'], ['court', 'Суд'], ['gov', 'Госорган'], ['other', 'Иное']]),
      selectFilter('Город или район', 'filterCity', cities.map(v => [v, v === 'all' ? 'Все' : v])),
      selectFilter('Категория', 'filterCategory', [['all', 'Все категории'], ...CATEGORIES.map(v => [v, v])]),
      selectFilter('Статус', 'filterStatus', [['all', 'Все статусы'], ...STATUSES.map(v => [v, v])]),
      selectFilter('Представитель', 'filterRep', [['all', 'Все'], ...REPS.map(v => [v, v])])
    );
  }
  function filtered() {
    return data().filter(task => {
      const urgency = byId('filterUrgency').value;
      const geo = byId('filterGeo').value;
      const city = byId('filterCity').value;
      const category = byId('filterCategory').value;
      const status = byId('filterStatus').value;
      const rep = byId('filterRep').value;
      if (!matchesUrgency(task, urgency)) return false;
      if (geo !== 'all' && task.geo !== geo) return false;
      if (city !== 'all' && task.city !== city && task.district !== city) return false;
      if (category !== 'all' && task.category !== category) return false;
      if (status !== 'all' && task.status !== status) return false;
      if (rep !== 'all' && task.rep !== rep && task.assignee !== rep) return false;
      return true;
    });
  }
  function renderSummary() {
    const today = iso(atNoon(0));
    const tomorrow = iso(atNoon(1));
    const since = Date.now() - 24 * 3600000;
    const todayRows = data().filter(t => t.due === today);
    const tomorrowRows = data().filter(t => t.due === tomorrow);
    const fresh = data().filter(t => t.created >= since);
    byId('countToday').textContent = String(todayRows.length);
    byId('countTomorrow').textContent = String(tomorrowRows.length);
    byId('countNew').textContent = String(fresh.length);
    fill(byId('listToday'), todayRows);
    fill(byId('listTomorrow'), tomorrowRows);
    fill(byId('listNew'), fresh);
  }
  function renderMine() {
    const wrap = byId('mineScopeWrap');
    wrap.hidden = cabinetRole === 'courier';
    if (!wrap.childElementCount && cabinetRole !== 'courier') {
      wrap.append(scopeControl('mineScope', true, cabinetRole === 'admin' ? 'all' : 'self'));
    }
    let list = data();
    if (cabinetRole === 'courier') list = list.filter(t => matchesScope(t, 'self'));
    else if (byId('mineScope')) list = list.filter(t => matchesScope(t, byId('mineScope').value));
    fill(byId('mineList'), list);
  }
  function renderRegistry() {
    const admin = cabinetRole === 'admin';
    byId('filterBlock').hidden = !admin;
    const wrap = byId('registryScopeWrap');
    wrap.hidden = admin || cabinetRole === 'courier';
    if (!admin && cabinetRole !== 'courier' && !wrap.childElementCount) wrap.append(scopeControl('registryScope', true, 'all'));
    let list = data();
    if (admin) list = filtered();
    else if (cabinetRole === 'courier') list = list.filter(t => matchesScope(t, 'self'));
    else if (byId('registryScope')) list = list.filter(t => matchesScope(t, byId('registryScope').value));
    fill(byId('registryList'), list);
    byId('liveJournal').hidden = exampleMode;
    byId('taskArea').hidden = exampleMode;
  }
  function dayTasks() {
    const day = byId('distributeDate').value || iso(atNoon(0));
    return data().filter(t => t.due === day);
  }
  function renderDistribution() {
    if (!byId('distributeDate').value) byId('distributeDate').value = iso(atNoon(0));
    const open = dayTasks().filter(t => !t.assignee);
    const assigned = dayTasks().filter(t => t.assignee);
    byId('countOpen').textContent = String(open.length);
    byId('countAssigned').textContent = String(assigned.length);
    fill(byId('listOpen'), open, 'assign');
    fill(byId('listAssigned'), assigned, 'assign');
  }
  function refresh() {
    renderSummary();
    renderMine();
    renderRegistry();
    renderDistribution();
  }
  function showView(view, label) {
    for (const item of MENU) byId('view-' + item.view).hidden = true;
    byId('view-' + view).hidden = false;
    activeLabel = label || activeLabel;
    for (const button of byId('sidenav').querySelectorAll('.nav-btn')) {
      const on = button.dataset.label === activeLabel;
      button.classList.toggle('is-active', on);
      if (on) button.setAttribute('aria-current', 'page');
      else button.removeAttribute('aria-current');
    }
    if (view === 'create') openCreate();
    if (window.matchMedia('(max-width: 800px)').matches) {
      byId('shell').classList.remove('nav-open');
      byId('menuToggle').setAttribute('aria-expanded', 'false');
    }
  }
  function openCreate() {
    const editor = byId('editor');
    editor.hidden = false;
    if (exampleMode) {
      byId('new').hidden = false;
      byId('taskForm').hidden = false;
      byId('heading').textContent = 'Новое задание';
      return;
    }
    if (!byId('new').hidden) byId('new').click();
  }
  function buildNav() {
    const nav = byId('sidenav');
    nav.replaceChildren();
    for (const item of MENU) {
      if (!item.roles.includes(cabinetRole)) continue;
      const button = node('button', item.label, 'nav-btn');
      button.type = 'button';
      button.dataset.view = item.view;
      button.dataset.label = item.label;
      button.addEventListener('click', () => showView(item.view, item.label));
      nav.append(button);
    }
  }
  function placeExisting() {
    const create = byId('view-create');
    const live = byId('liveJournal');
    const editor = byId('editor');
    const taskArea = byId('taskArea');
    const tasks = byId('tasks');
    const banner = byId('banner');
    if (editor.parentElement !== create) create.append(editor);
    if (taskArea.parentElement !== live) live.append(taskArea, tasks);
    const main = byId('shell').querySelector('.shell-main');
    if (banner.parentElement !== main) main.prepend(banner);
  }
  function restoreExisting() {
    const main = document.querySelector('body > main');
    const signIn = byId('signIn');
    const banner = byId('banner');
    if (banner.parentElement !== main) main.insertBefore(banner, signIn);
    main.append(byId('editor'), byId('taskArea'), byId('tasks'));
  }
  function wire() {
    if (wired) return;
    wired = true;
    buildFilters();
    byId('menuToggle').addEventListener('click', () => {
      const open = byId('shell').classList.toggle('nav-open');
      byId('menuToggle').setAttribute('aria-expanded', String(open));
    });
    byId('openJournal').addEventListener('click', () => showView('registry', 'Реестр заданий'));
    byId('distributeDate').addEventListener('change', () => {
      byId('distributeNote').textContent = '';
      renderDistribution();
    });
    byId('approveDay').addEventListener('click', () => {
      for (const select of byId('view-distribute').querySelectorAll('select[data-id]')) {
        const task = data().find(item => item.id === select.dataset.id);
        if (task) task.assignee = select.value;
      }
      byId('distributeNote').textContent = 'Утверждено только в этом окне браузера. На сервер ничего не отправлено.';
      refresh();
    });
  }
  function defaultView(role) {
    if (role === 'admin') return ['summary', 'Сводка'];
    return ['mine', 'Мои задания'];
  }
  window.enterCabinet = function (role, example) {
    cabinetRole = knownRole(role);
    exampleMode = example !== false;
    wire();
    placeExisting();
    byId('signIn').hidden = true;
    byId('shell').hidden = false;
    byId('exitAccount').hidden = exampleMode;
    document.body.classList.add('cabinet-open');
    if (exampleMode) {
      const who = { admin: 'Администратор', rep: 'Представитель', courier: 'Помощник' }[cabinetRole];
      byId('who').textContent = 'Пример · ' + who + ' · не сервер';
    }
    const previous = activeLabel;
    buildNav();
    byId('mineScopeWrap').replaceChildren();
    byId('registryScopeWrap').replaceChildren();
    refresh();
    const keep = MENU.find(item => item.label === previous && item.roles.includes(cabinetRole));
    if (keep) showView(keep.view, keep.label);
    else {
      const [view, label] = defaultView(cabinetRole);
      showView(view, label);
    }
  };
  window.leaveCabinet = function () {
    document.body.classList.remove('cabinet-open');
    byId('shell').hidden = true;
    byId('shell').classList.remove('nav-open');
    byId('menuToggle').setAttribute('aria-expanded', 'false');
    activeLabel = '';
    restoreExisting();
  };
})();
