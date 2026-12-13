'use strict';
/* Cabinet after Google sign-in. Lists come from listTasks.
   There is no sample data: an unreachable registry stays empty. */
(function () {
  const UNAVAILABLE = 'Реестр недоступен. Задания не показаны: веб-приложение реестра ещё не развёрнуто или не отвечает.';
  const MENU = [
    { view: 'summary', label: 'Сводка', roles: ['admin'] },
    { view: 'mine', label: 'Мои задания', roles: ['admin', 'rep', 'courier'] },
    { view: 'registry', label: 'Реестр заданий', roles: ['admin', 'rep'] },
    { view: 'create', label: 'Создать задание', roles: ['admin', 'rep'] },
    { view: 'distribute', label: 'Распределение на день', roles: ['admin'] },
    { view: 'refs', label: 'Справочники', roles: ['admin'] },
    { view: 'users', label: 'Пользователи', roles: ['admin'] }
  ];
  const PLACE_TYPES = ['Суд', 'МВД / ГИБДД', 'МФЦ', 'ФССП', 'Иной орган'];
  const WHERE = ['Канцелярия', 'У судьи', 'Архив', 'Неизвестно'];
  const CATEGORIES = ['Подать документ', 'Получить документ', 'Узнать информацию', 'Ознакомиться с материалом', 'Подписать / заверить', 'Другое'];
  const PRIORITIES = ['Низкий', 'Средний', 'Высокий'];
  const STATUSES = ['Новое', 'Распределено', 'В работе', 'Приостановлено', 'Выполнено', 'Не выполнено', 'Отменено'];
  const ORGAN_TYPES = ['МВД / ГИБДД', 'МФЦ', 'ФССП', 'Орган государственной власти'];

  const byId = id => document.getElementById(id);
  let cabinetRole = 'courier';
  let activeLabel = '';
  let rows = [];
  let courts = [];
  let stations = [];
  let helpers = [];
  let repNames = [];
  let selfSurname = '', selfEmail = '', lookupData = null, agencies = [], lookupSerial = 0, officeSerial = 0;
  let loadError = '';
  let loaded = false;
  let wired = false;
  let refreshToken = 0;

  function node(tag, text, className) {
    const el = document.createElement(tag);
    if (text != null) el.textContent = text;
    if (className) el.className = className;
    return el;
  }
  function moscowDay(offset) {
    const parts = new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/Moscow', year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(new Date());
    const y = Number(parts.find(part => part.type === 'year').value);
    const m = Number(parts.find(part => part.type === 'month').value);
    const d = Number(parts.find(part => part.type === 'day').value);
    return new Date(Date.UTC(y, m - 1, d + offset)).toISOString().slice(0, 10);
  }
  function ru(value) {
    if (!value) return 'Без срока';
    const match = String(value).match(/^(\d{4})-(\d{2})-(\d{2})/);
    return match ? match[3] + '.' + match[2] + '.' + match[1] : String(value);
  }
  function knownRole(role) {
    return role === 'admin' || role === 'rep' || role === 'courier' ? role : 'courier';
  }
  function unique(values) {
    return values.filter((value, index) => value && values.indexOf(value) === index);
  }
  function overdue(task) {
    return !!task.due && task.due < moscowDay(0);
  }
  function matchesUrgency(task, key) {
    if (key === 'all') return true;
    if (!task.due) return false;
    const today = moscowDay(0);
    if (key === 'today') return task.due <= today;
    if (key === '3') return task.due > today && task.due <= moscowDay(3);
    if (key === 'week') return task.due > today && task.due <= moscowDay(7);
    if (key === 'month') return task.due > today && task.due <= moscowDay(30);
    return true;
  }
  function taskMetro(task) {
    if (task.metro) return task.metro;
    const hit = courts.find(court => court.metro && court.name === task.place);
    return hit ? hit.metro : '';
  }
  function fill(root, tasks, mode) {
    root.replaceChildren();
    if (!tasks.length) {
      if (!loadError) root.append(node('p', 'Заданий нет.', 'lead'));
      return;
    }
    for (const task of tasks) root.append(card(task, mode));
  }
  let selected = new Set();
  let routeDraft = null;
  let routeReturn = 'registry';
  function partyNames(value) {
    const seen = new Set();
    return String(value || '').split(/[,;\n]+/).map(part => part.trim().split(/\s+/)[0] || '').filter(name => {
      if (!name || seen.has(name)) return false;
      seen.add(name);
      return true;
    }).slice(0, 4);
  }
  function statusChip(status) {
    const kind = status === 'Выполнено' ? ' is-done' : status === 'Отменено' ? ' is-cancel' : status === 'Приостановлено' ? ' is-pause' : '';
    return node('span', status || 'Без статуса', 'card-status' + kind);
  }
  function card(task, mode) {
    const pick = mode === 'pick' && (cabinetRole === 'admin' || cabinetRole === 'rep');
    const box = node('article', null, 'task-card' + (pick ? ' is-selectable' : ''));
    if (pick) {
      const label = node('label', '', 'card-check');
      const input = node('input');
      input.type = 'checkbox';
      input.checked = selected.has(task.id);
      input.setAttribute('aria-label', 'Выбрать задание');
      input.addEventListener('change', () => {
        if (input.checked) selected.add(task.id);
        else selected.delete(task.id);
        syncRouteBar();
      });
      label.append(input);
      box.append(label);
    }
    const main = node('div', null, 'card-main');
    const chips = node('div', null, 'pills');
    if (task.category) chips.append(node('span', task.category, 'pill'));
    chips.append(statusChip(task.status));
    const seen = new Set();
    const quiet = text => {
      const label = String(text || '').trim();
      if (!label || seen.has(label)) return;
      seen.add(label);
      chips.append(node('span', label, 'pill quiet'));
    };
    if (task.where) quiet(task.where);
    if (task.contract) quiet('дог. ' + task.contract);
    partyNames(task.rep).forEach(quiet);
    partyNames(task.lawyer).forEach(name => quiet(name));
    main.append(chips);
    const top = node('p', null, 'card-top');
    const lead = node('span', null, 'card-lead');
    if (task.principal) lead.append(node('span', task.principal, 'card-name'));
    if (task.principal && task.place) lead.append(node('span', '', 'card-dot'));
    if (task.place) lead.append(node('span', task.place, 'card-place'));
    top.append(lead);
    const fine = [task.address && ('(' + task.address + ')'), taskMetro(task), task.judge, task.hall && ('зал ' + task.hall)].filter(Boolean).join(' · ');
    if (fine) top.append(node('span', fine, 'card-fine'));
    main.append(top);
    const matter = [task.caseNo, task.details].filter(Boolean).join(' · ');
    if (matter) main.append(node('p', matter, 'card-matter'));
    const due = node('p', null, 'card-due');
    if (overdue(task)) due.append(node('span', 'Просрочено', 'late'));
    due.append(node('span', 'Срок: ' + ru(task.due)));
    const priority = node('span');
    priority.append(document.createTextNode('Приоритет: '));
    if (task.priority === 'Высокий') {
      const mark = node('span', '!', 'prio-mark');
      mark.setAttribute('aria-hidden', 'true');
      priority.append(mark, document.createTextNode('Высокий'));
    } else priority.append(document.createTextNode((task.priority || 'не указан').toLowerCase()));
    due.append(priority);
    main.append(due);
    if (!['Выполнено', 'Отменено'].includes(task.status)) main.append(cardActions(task));
    box.append(main);
    return box;
  }
  function cardActions(task) {
    const row = node('div', null, 'card-actions');
    const canManage = cabinetRole === 'admin' || cabinetRole === 'rep';
    const act = (label, className, run) => {
      const button = node('button', label, className);
      button.type = 'button';
      button.addEventListener('click', async () => {
        button.disabled = true;
        try {
          if (await run() === false) return;
          loaded = false;
          await refresh();
        }
        catch (error) { row.append(node('p', error.message || 'Не удалось сохранить.', 'lead')); }
        finally { button.disabled = false; }
      });
      row.append(button);
      return button;
    };
    if (canManage) {
      const edit = node('button', 'Изменить', 'act-edit');
      edit.type = 'button';
      edit.addEventListener('click', () => openEdit(row.parentElement, task));
      row.append(edit);
    }
    act('Исполнено', 'act-done', async () => { await window.cabinetRpc('updateTask', {id: task.id, status: 'Выполнено'}); });
    if (canManage) {
      act('Приостановить', 'act-pause', async () => { await window.cabinetRpc('updateTask', {id: task.id, status: 'Приостановлено'}); });
      act('Отменить', 'act-cancel', async () => {
        if (!window.confirm('Отменить задание?')) return false;
        await window.cabinetRpc('updateTask', {id: task.id, status: 'Отменено'});
      });
    }
    return row;
  }
  function openEdit(box, task) {
    const old = box.querySelector('.card-edit');
    if (old) { old.remove(); return; }
    const form = node('div', null, 'card-edit');
    const details = node('textarea'); details.value = task.details || ''; details.maxLength = 6000;
    const detailsLabel = node('label', 'Суть задания'); detailsLabel.append(details);
    const due = node('input'); due.type = 'date'; due.value = task.due || '';
    const dueLabel = node('label', 'Срок окончания'); dueLabel.append(due);
    const priority = node('select');
    options(priority, PRIORITIES.map(value => [value, value]));
    priority.value = task.priority || 'Средний';
    const priorityLabel = node('label', 'Приоритет'); priorityLabel.append(priority);
    const save = node('button', 'Сохранить', 'act-edit'); save.type = 'button';
    save.addEventListener('click', async () => {
      save.disabled = true;
      try {
        await window.cabinetRpc('updateTask', {id: task.id, details: details.value, due: due.value, priority: priority.value});
        loaded = false; await refresh();
      } catch (error) { form.append(node('p', error.message || 'Не удалось сохранить.', 'lead')); }
      finally { save.disabled = false; }
    });
    form.append(detailsLabel, dueLabel, priorityLabel, save);
    box.append(form);
  }
  function options(select, pairs) {
    const current = select.value;
    select.replaceChildren();
    for (const [value, text] of pairs) {
      const opt = node('option', text);
      opt.value = value;
      select.append(opt);
    }
    if ([...select.options].some(opt => opt.value === current)) select.value = current;
  }
  function scopeControl(id, initial) {
    const wrap = node('label', 'Чьи задания');
    const select = node('select');
    select.id = id;
    const names = unique([selfSurname, ...repNames, ...rows.map(task => task.rep)]).filter(name => name && name !== selfSurname);
    const pairs = [['self', 'Мои задания'], ...names.map(name => [name, name]), ['all', 'Все']];
    options(select, pairs);
    select.value = initial;
    select.addEventListener('change', () => { refresh(); });
    wrap.append(select);
    return wrap;
  }
  function matchesScope(task, value) {
    if (value === 'all') return true;
    if (value === 'self') return task.creator === selfEmail || task.assignee === selfEmail;
    return task.rep === value || task.assignee === value;
  }
  function buildFilters() {
    mountPanel(byId('registryFilters'));
    mountPanel(byId('distributeFilters'));
  }
  function mountPanel(root) {
    if (!root || root.dataset.ready) return;
    root.dataset.ready = '1';
    root.append(
      miniSelect(root, 'urgency', 'Срочность', [['all', 'Любая срочность'], ['today', 'Сегодня'], ['3', '1–3 дня'], ['week', 'Неделя'], ['month', 'Месяц']]),
      miniSelect(root, 'place', 'Тип места', [['all', 'Все типы'], ['court', 'Суд'], ['organ', 'Орган государственной власти'], ['other', 'Другое']]),
      combo(root, 'court', 'Суд', () => unique([...courts.map(item => item.name), ...rows.filter(task => task.placeType === 'Суд').map(task => task.place)])),
      miniSelect(root, 'where', 'Где дело', [['all', 'Любое место'], ...WHERE.map(value => [value, value])]),
      combo(root, 'metro', 'Метро', () => stations.map(item => item.name), true),
      miniSelect(root, 'priority', 'Приоритет', [['all', 'Любой'], ...PRIORITIES.map(value => [value, value])])
    );
    const reset = node('button', 'Сбросить', 'filter-reset');
    reset.type = 'button';
    reset.addEventListener('click', () => {
      root.querySelectorAll('select').forEach(select => { select.value = 'all'; });
      root.querySelectorAll('.combo input').forEach(input => { input.value = ''; input.dataset.value = ''; });
      root.querySelectorAll('.combo-list').forEach(list => { list.hidden = true; });
      root.querySelector('[data-key="court"]').hidden = true;
      root.querySelector('[data-field="where"]').hidden = true;
      renderLists();
    });
    root.append(reset);
    root.querySelector('[data-field="where"]').hidden = true;
    root.querySelector('[data-key="place"]').addEventListener('change', () => {
      const court = root.querySelector('[data-key="place"]').value === 'court';
      root.querySelector('[data-key="court"]').hidden = !court;
      root.querySelector('[data-field="where"]').hidden = !court;
      renderLists();
    });
  }
  function miniSelect(root, key, label, pairs) {
    const wrap = node('label', label);
    wrap.dataset.field = key;
    const select = node('select');
    select.dataset.key = key;
    options(select, pairs);
    select.addEventListener('change', () => renderLists());
    wrap.append(select);
    return wrap;
  }
  function combo(root, key, placeholder, source, colored) {
    const wrap = node('div', null, 'combo');
    wrap.dataset.key = key;
    if (key === 'court') wrap.hidden = true;
    const input = node('input');
    input.type = 'text';
    input.placeholder = placeholder;
    input.autocomplete = 'off';
    const list = node('div', null, 'combo-list');
    list.hidden = true;
    const paint = () => {
      const query = input.value.trim().toLowerCase();
      list.replaceChildren();
      source().filter(name => !query || name.toLowerCase().includes(query)).slice(0, 12).forEach(name => {
        const button = node('button', '', 'combo-item');
        button.type = 'button';
        if (colored) {
          const station = stations.find(item => item.name === name);
          (station?.lines || []).slice(0, 3).forEach(line => {
            const dot = node('i', '', 'line-dot');
            dot.style.background = '#' + line.color;
            button.append(dot);
          });
        }
        button.append(node('span', name));
        button.addEventListener('click', () => {
          input.value = name;
          input.dataset.value = name;
          list.hidden = true;
          renderLists();
        });
        list.append(button);
      });
      list.hidden = !list.childElementCount;
    };
    input.addEventListener('input', () => { input.dataset.value = ''; paint(); renderLists(); });
    input.addEventListener('focus', paint);
    input.addEventListener('blur', () => setTimeout(() => { list.hidden = true; }, 150));
    wrap.append(input, list);
    return wrap;
  }
  function panelValue(root, key) {
    const select = root.querySelector(`select[data-key="${key}"]`);
    if (select) return select.value;
    const input = root.querySelector(`[data-key="${key}"] input`);
    return input ? (input.dataset.value || '') : '';
  }
  function applyFilters(list, root) {
    if (!root || !root.dataset.ready) return list;
    const urgency = panelValue(root, 'urgency');
    const place = panelValue(root, 'place');
    const court = panelValue(root, 'court');
    const where = panelValue(root, 'where');
    const metro = panelValue(root, 'metro');
    const priority = panelValue(root, 'priority');
    return list.filter(task => {
      if (!matchesUrgency(task, urgency)) return false;
      if (place === 'court' && task.placeType !== 'Суд') return false;
      if (place === 'organ' && !ORGAN_TYPES.includes(task.placeType)) return false;
      if (place === 'other' && task.placeType !== 'Другое' && task.placeType !== 'Иной орган') return false;
      if (place === 'court' && court && task.place !== court) return false;
      if (place === 'court' && where !== 'all' && task.where !== where) return false;
      if (metro && taskMetro(task) !== metro) return false;
      if (priority !== 'all' && task.priority !== priority) return false;
      return true;
    });
  }
  function notes() {
    for (const id of ['summaryNote', 'mineNote', 'registryNote']) {
      byId(id).hidden = !loadError;
      byId(id).textContent = loadError;
    }
  }
  function renderSummary() {
    const today = moscowDay(0);
    const tomorrow = moscowDay(1);
    const since = Date.now() - 24 * 60 * 60 * 1000;
    const todayRows = rows.filter(task => task.due === today);
    const tomorrowRows = rows.filter(task => task.due === tomorrow);
    const fresh = rows.filter(task => task.created >= since);
    byId('countToday').textContent = String(todayRows.length);
    byId('countTomorrow').textContent = String(tomorrowRows.length);
    byId('countNew').textContent = String(fresh.length);
    fill(byId('listToday'), todayRows);
    fill(byId('listTomorrow'), tomorrowRows);
    fill(byId('listNew'), fresh);
  }
  function renderMine() {
    const wrap = byId('mineScopeWrap');
    wrap.hidden = cabinetRole !== 'admin';
    if (!wrap.childElementCount && cabinetRole === 'admin') wrap.append(scopeControl('mineScope', cabinetRole === 'admin' ? 'all' : 'self'));
    let list = rows;
    if (cabinetRole === 'courier') list = list.filter(task => matchesScope(task, 'self'));
    else if (byId('mineScope')) list = list.filter(task => matchesScope(task, byId('mineScope').value));
    fill(byId('mineList'), list);
  }
  function renderRegistry() {
    const list = applyFilters(rows, byId('registryFilters'));
    fill(byId('registryList'), list, 'pick');
    byId('registryCount').textContent = 'Найдено: ' + list.length;
    byId('liveJournal').hidden = true;
  }
  function renderDistribution() {
    const list = applyFilters(rows.filter(task => !['Выполнено', 'Отменено'].includes(task.status)), byId('distributeFilters'));
    fill(byId('distributeList'), list, 'pick');
    byId('distributeCount').textContent = 'Найдено: ' + list.length;
    if (loadError) {
      byId('distributeNote').hidden = false;
      byId('distributeNote').textContent = loadError;
    }
  }
  function renderLists() {
    renderSummary();
    renderMine();
    renderRegistry();
    renderDistribution();
    syncRouteBar();
  }
  function syncRouteBar() {
    const bar = byId('routeBar');
    if (!bar) return;
    const count = selected.size;
    const onRoute = byId('view-route') && !byId('view-route').hidden;
    bar.hidden = count < 1 || onRoute || (cabinetRole !== 'admin' && cabinetRole !== 'rep');
    byId('routeAppend').textContent = 'Добавить в маршрут (' + count + ')';
    document.body.classList.toggle('route-picking', !bar.hidden);
  }
  function selectedTasks() {
    return [...selected].map(id => rows.find(task => task.id === id)).filter(Boolean);
  }
  function taskLine(task) {
    return [task.principal, task.place, task.caseNo].filter(Boolean).join(' · ') || task.id;
  }
  async function openNewRoute() {
    const tasks = selectedTasks();
    if (!tasks.length) return;
    routeReturn = byId('view-distribute') && !byId('view-distribute').hidden ? 'distribute' : 'registry';
    routeDraft = { id: '', date: moscowDay(0), executor: '', items: tasks.map(task => ({ id: task.id, title: taskLine(task) })) };
    await showRoute();
  }
  async function openAddRoute() {
    routeReturn = byId('view-distribute') && !byId('view-distribute').hidden ? 'distribute' : 'registry';
    const note = byId('routePickNote');
    const list = byId('routePickList');
    byId('routePick').hidden = false;
    note.textContent = 'Загружаю маршруты…';
    list.replaceChildren();
    try {
      const routes = await window.cabinetRpc('listRoutes');
      const items = Array.isArray(routes) ? routes : [];
      note.textContent = items.length ? 'Выберите маршрут. Новые задания встанут в конец.' : 'Маршрутов пока нет.';
      items.forEach(route => {
        const button = node('button', ru(route.date) + ' · ' + route.executor + ' · ' + (route.taskIds || []).length, 'route-pick-item');
        button.type = 'button';
        button.addEventListener('click', () => chooseRoute(route));
        list.append(button);
      });
    } catch (error) {
      note.textContent = error.message || 'Маршруты недоступны.';
    }
  }
  function chooseRoute(route) {
    byId('routePick').hidden = true;
    const have = new Set(route.taskIds || []);
    const items = (route.taskIds || []).map(id => {
      const task = rows.find(item => item.id === id);
      return { id, title: task ? taskLine(task) : id };
    });
    selectedTasks().forEach(task => {
      if (have.has(task.id)) return;
      have.add(task.id);
      items.push({ id: task.id, title: taskLine(task) });
    });
    routeDraft = { id: route.id, date: route.date, executor: route.executor, items };
    showRoute();
  }
  async function showRoute() {
    byId('routeNote').hidden = true;
    byId('routeHeading').textContent = routeDraft.id ? 'Маршрут ' + routeDraft.id : 'Новый маршрут';
    byId('routeSave').textContent = routeDraft.id ? 'Сохранить маршрут' : 'Сформировать маршрут';
    byId('routeDate').value = routeDraft.date || moscowDay(0);
    await fillExecutors(routeDraft.executor);
    paintRoute();
    showView('route', activeLabel);
    syncRouteBar();
  }
  async function fillExecutors(current) {
    const select = byId('routeExecutor');
    select.replaceChildren();
    const empty = node('option', 'Выберите исполнителя');
    empty.value = '';
    select.append(empty);
    let people = [];
    try { people = await window.cabinetRpc('listExecutors'); }
    catch (error) {
      byId('routeNote').hidden = false;
      byId('routeNote').textContent = error.message || 'Список исполнителей недоступен.';
    }
    const groups = ['Первая в списке', 'Помощник', 'Представитель'];
    const titles = { 'Первая в списке': 'Первая в списке', 'Помощник': 'Помощники', 'Представитель': 'Представители' };
    groups.forEach(group => {
      const members = (people || []).filter(person => person.group === group);
      if (!members.length) return;
      const block = document.createElement('optgroup');
      block.label = titles[group];
      members.forEach(person => {
        const option = node('option', person.name);
        option.value = person.name;
        block.append(option);
      });
      select.append(block);
    });
    if ([...select.options].some(option => option.value === current)) select.value = current;
  }
  function paintRoute() {
    const list = byId('routeList');
    list.replaceChildren();
    routeDraft.items.forEach((item, index) => {
      const row = node('li', null, 'route-item');
      row.dataset.id = item.id;
      row.append(node('span', String(index + 1), 'route-no'));
      const handle = node('button', '⋮⋮', 'route-handle');
      handle.type = 'button';
      handle.setAttribute('aria-label', 'Перетащить');
      const title = node('span', item.title, 'route-title');
      const up = node('button', '↑', 'route-step');
      const down = node('button', '↓', 'route-step');
      up.type = 'button';
      down.type = 'button';
      up.setAttribute('aria-label', 'Выше');
      down.setAttribute('aria-label', 'Ниже');
      up.disabled = index === 0;
      down.disabled = index === routeDraft.items.length - 1;
      up.addEventListener('click', () => moveRoute(index, -1));
      down.addEventListener('click', () => moveRoute(index, 1));
      row.append(handle, title, up, down);
      list.append(row);
    });
    bindRouteDrag(list);
  }
  function moveRoute(index, delta) {
    const next = index + delta;
    if (next < 0 || next >= routeDraft.items.length) return;
    const [item] = routeDraft.items.splice(index, 1);
    routeDraft.items.splice(next, 0, item);
    paintRoute();
  }
  function bindRouteDrag(list) {
    let drag = null;
    list.onpointerdown = event => {
      const handle = event.target.closest('.route-handle');
      if (!handle) return;
      const item = handle.closest('.route-item');
      drag = item;
      item.classList.add('is-dragging');
      item.setPointerCapture(event.pointerId);
    };
    list.onpointermove = event => {
      if (!drag) return;
      const rows = [...list.querySelectorAll('.route-item')];
      const target = rows.find(row => {
        const box = row.getBoundingClientRect();
        return row !== drag && event.clientY < box.top + box.height / 2;
      });
      if (target) list.insertBefore(drag, target);
      else list.append(drag);
      [...list.querySelectorAll('.route-no')].forEach((badge, index) => { badge.textContent = String(index + 1); });
    };
    list.onpointerup = list.onpointercancel = () => {
      if (!drag) return;
      drag.classList.remove('is-dragging');
      drag = null;
      const order = [...list.querySelectorAll('.route-item')].map(row => row.dataset.id);
      routeDraft.items.sort((a, b) => order.indexOf(a.id) - order.indexOf(b.id));
      paintRoute();
    };
  }
  async function saveRoute() {
    const note = byId('routeNote');
    const button = byId('routeSave');
    button.disabled = true;
    note.hidden = false;
    note.textContent = 'Записываю маршрут…';
    try {
      const saved = await window.cabinetRpc('saveRoute', {
        routeId: routeDraft.id,
        date: byId('routeDate').value,
        executor: byId('routeExecutor').value,
        taskIds: routeDraft.items.map(item => item.id)
      });
      note.textContent = 'Маршрут ' + (saved.id || '') + ' записан.';
      selected.clear();
      loaded = false;
      await refresh();
      showView(routeReturn, routeReturn === 'distribute' ? 'Распределение на день' : 'Реестр заданий');
    } catch (error) {
      note.textContent = error.message || 'Не удалось записать маршрут.';
    } finally {
      button.disabled = false;
    }
  }
  async function loadRefs() {
    if (!stations.length) {
      try { stations = (await (await fetch('/data/moscow-stations.json')).json()).stations || []; }
      catch { stations = []; }
    }
    if (!courts.length && (cabinetRole === 'admin' || cabinetRole === 'rep') && typeof window.cabinetRpc === 'function') {
      try {
        const list = await window.cabinetRpc('listCourts');
        if (Array.isArray(list)) courts = list;
      } catch { courts = courts; }
    }
  }
  async function loadRows(force) {
    if (!force && loaded) return;
    if (typeof window.cabinetRpc !== 'function') {
      rows = [];
      loadError = UNAVAILABLE;
      loaded = false;
      return;
    }
    try {
      const data = await window.cabinetRpc('listTasks', cabinetRole === 'admin' ? 'all' : 'mine');
      if (!data || data.registry !== true) {
        rows = [];
        helpers = [];
        repNames = [];
        loadError = 'Новый реестр ещё не развёрнут. Задания не показаны.';
        loaded = false;
        return;
      }
      rows = data.tasks || [];
      helpers = data.helpers || [];
      repNames = data.reps || [];
      selfSurname = data.surname || '';
      selfEmail = data.email || '';
      loadError = '';
      loaded = true;
    } catch (error) {
      rows = [];
      loadError = 'Реестр недоступен. ' + (error && error.message ? error.message : 'Сервер не ответил.');
      loaded = false;
    }
  }
  async function refresh() {
    const token = ++refreshToken;
    await loadRows(false);
    if (token !== refreshToken) return;
    await loadRefs();
    if (token !== refreshToken) return;
    notes();
    renderLists();
  }
  function showView(view, label) {
    for (const item of MENU) byId('view-' + item.view).hidden = true;
    if (byId('view-route')) byId('view-route').hidden = true;
    byId('view-' + view).hidden = false;
    activeLabel = label || activeLabel;
    for (const button of byId('sidenav').querySelectorAll('.nav-btn')) {
      const on = button.dataset.label === activeLabel;
      button.classList.toggle('is-active', on);
      if (on) button.setAttribute('aria-current', 'page');
      else button.removeAttribute('aria-current');
    }
    if (view === 'create') byId('regPlaceType').focus();
    if (window.matchMedia('(max-width: 800px)').matches) {
      byId('shell').classList.remove('nav-open');
      byId('menuToggle').setAttribute('aria-expanded', 'false');
    }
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
  function optionList(select, values, placeholder) {
    select.replaceChildren();
    if (placeholder) {
      const empty = node('option', placeholder);
      empty.value = '';
      select.append(empty);
    }
    for (const value of values) {
      const opt = node('option', value);
      opt.value = value;
      select.append(opt);
    }
  }
  function syncPlace() {
    const court = byId('regPlaceType').value === 'Суд';
    const picked = Boolean(byId('regPlaceType').value);
    byId('regCourtFields').hidden = !court;
    byId('regOfficeFields').hidden = !picked || court;
    for(const id of ['regContract','regWhere','regCaseChoice']) byId(id).required = court;
    byId('regPlace').required = picked && !court;
  }
  function setEdit(id, value) { byId(id).value = value || ''; }
  function authorityWarning(auth) {
    if (!auth) return '';
    const check = String(auth.authorityCheck || '');
    const sub = String(auth.authoritySubstitution || '');
    if (/нет связанн|не найден однозначн/i.test(check)) return check;
    const parts = [];
    if (/истекл/i.test(check)) parts.push('Доверенность истекла.');
    if (/без права/i.test(check) || /^нет/i.test(sub)) parts.push('Без права передоверия.');
    if (auth.authorityHolder && parts.length) parts.push('Кому выдана: ' + auth.authorityHolder);
    return parts.join(' ');
  }
  function showSelectedCase() {
    const chosen = lookupData?.cases.find(item => item.key === byId('regCaseChoice').value);
    const block = byId('regCaseEdit');
    const banner = byId('regAuthority');
    if (!chosen) {
      block.hidden = true;
      byId('regEditCourt').required = false;
      banner.hidden = true;
      banner.textContent = '';
      return;
    }
    block.hidden = false;
    byId('regEditCourt').required = true;
    byId('regCaseSummary').textContent = '';
    setEdit('regEditPrincipal', chosen.principal);
    setEdit('regEditCourt', chosen.agency);
    setEdit('regEditAddress', chosen.address);
    setEdit('regEditCaseNo', chosen.caseRef);
    setEdit('regEditJudge', chosen.judge);
    setEdit('regEditHall', chosen.room);
    setEdit('regEditClaimants', chosen.claimants);
    setEdit('regEditRespondents', chosen.respondents);
    const lawyer = chosen.lawyer || lookupData.lawyer || '';
    const representative = chosen.representative || lookupData.representative || '';
    setEdit('regEditLawyer', lawyer);
    setEdit('regEditRepresentative', representative);
    byId('regEditLawyerWrap').hidden = !lawyer;
    byId('regEditRepWrap').hidden = !representative;
    const warning = authorityWarning(lookupData.authority);
    banner.hidden = !warning;
    banner.textContent = warning;
  }
  async function findContract() {
    const tag=++lookupSerial, field=byId('regContract'), button=byId('regFindContract');
    lookupData=null;options(byId('regCaseChoice'),[['','Выберите дело']]);
    byId('regCaseEdit').hidden=true;byId('regAuthority').hidden=true;byId('regAuthority').textContent='';
    byId('regCaseSummary').textContent='Ищу договор…';button.disabled=true;
    try {
      const data=await window.cabinetRpc('lookupContract',field.value.trim());
      if(tag!==lookupSerial)return;
      lookupData=data;field.value=data.contract;
      options(byId('regCaseChoice'),[['','Выберите дело'],...data.cases.map(c=>[c.key,[c.caseRef || 'Без номера',c.agency,c.principal].filter(Boolean).join(' · ')])]);
      const found=data.found===true || (data.found==null && data.cases.length>0);
      if(data.cases.length===1)byId('regCaseChoice').value=data.cases[0].key;
      showSelectedCase();
      if(!found)byId('regCaseSummary').textContent='Карточка договора не найдена или недоступна.';
      else if(!data.cases.length){
        byId('regCaseEdit').hidden=false;
        setEdit('regEditPrincipal', data.principals);
        setEdit('regEditCourt', '');
        setEdit('regEditAddress', '');
        setEdit('regEditCaseNo', '');
        setEdit('regEditJudge', '');
        setEdit('regEditHall', '');
        setEdit('regEditClaimants', '');
        setEdit('regEditRespondents', '');
        setEdit('regEditLawyer', data.lawyer);
        setEdit('regEditRepresentative', data.representative);
        byId('regEditLawyerWrap').hidden=!data.lawyer;
        byId('regEditRepWrap').hidden=!data.representative;
        byId('regEditCourt').required=true;
        const warning=authorityWarning(data.authority);
        byId('regAuthority').hidden=!warning;
        byId('regAuthority').textContent=warning;
        byId('regCaseSummary').textContent='Дел по договору нет. Укажите суд вручную.';
      }
    } catch (e) {if(tag===lookupSerial)byId('regCaseSummary').textContent=e.message;}
    finally {button.disabled=false;}
  }
  async function findAgency() {
    const tag=++officeSerial, button=byId('regFindAgency');
    byId('regAgencyStatus').textContent='Ищу адрес…';button.disabled=true;
    try {
      const matches=await window.cabinetRpc('searchAgencies',byId('regPlaceType').value,byId('regPlace').value);
      if(tag!==officeSerial)return;
      agencies=matches;options(byId('regAgency'),[['','Выберите орган'],...matches.map(r=>[r.id,[r.name,r.address].filter(Boolean).join(' · ')])]);
      byId('regAgencyWrap').hidden=!matches.length;
      if(matches.length===1)byId('regAgency').value=matches[0].id;
      byId('regAgencyStatus').textContent=matches.length?'Выберите нужный орган.':'Адрес не подтверждён справочником.';
    } catch(e){if(tag===officeSerial)byId('regAgencyStatus').textContent=e.message;}
    finally {button.disabled=false;}
  }
  function initForm() {
    if (byId('regPlaceType').childElementCount) return;
    optionList(byId('regPlaceType'), PLACE_TYPES, 'Выберите тип места');
    optionList(byId('regWhere'), WHERE, 'Не выбрано');
    optionList(byId('regPriority'), PRIORITIES, 'Выберите приоритет');
    options(byId('regCaseChoice'),[['','Сначала найдите договор']]);
    byId('regPlaceType').addEventListener('change',()=>{syncPlace();++officeSerial;agencies=[];byId('regAgencyWrap').hidden=true;options(byId('regAgency'),[]);byId('regAgencyStatus').textContent='';});
    byId('regContract').addEventListener('input',()=>{++lookupSerial;lookupData=null;options(byId('regCaseChoice'),[['','Сначала найдите договор']]);byId('regCaseEdit').hidden=true;byId('regEditCourt').required=false;byId('regAuthority').hidden=true;showSelectedCase();});
    byId('regCaseChoice').addEventListener('change',showSelectedCase);
    byId('regFindContract').addEventListener('click',findContract);
    byId('regPlace').addEventListener('input',()=>{++officeSerial;agencies=[];options(byId('regAgency'),[]);byId('regAgencyWrap').hidden=true;byId('regAgencyStatus').textContent='';});
    byId('regFindAgency').addEventListener('click',findAgency);
    syncPlace();
    const box = byId('regCategories');
    for (const name of CATEGORIES) {
      const label = node('label');
      const input = document.createElement('input');
      input.type = 'checkbox';
      input.value = name;
      label.append(input, document.createTextNode(name));
      box.append(label);
    }
    byId('regBooked').addEventListener('change', () => {
      byId('regWhenWrap').hidden = !byId('regBooked').checked;
      byId('regWhen').required = byId('regBooked').checked;
    });
    byId('registryForm').addEventListener('submit', submitTask);
  }
  async function submitTask(event) {
    event.preventDefault();
    const categories = [...byId('regCategories').querySelectorAll('input:checked')].map(input => input.value);
    const note = byId('createNote');
    if (!categories.length) {
      note.textContent = 'Выберите хотя бы одну категорию.';
      return;
    }
    const payload = {
      placeType: byId('regPlaceType').value,
      contract: byId('regContract').value,
      place: byId('regCaseEdit').hidden ? byId('regPlace').value : byId('regEditCourt').value,
      caseKey: byId('regCaseChoice').value,
      agencyId: agencies.some(x=>x.id===byId('regAgency').value) ? byId('regAgency').value : '',
      where: byId('regWhere').value,
      categories: categories,
      details: byId('regDetails').value,
      start: byId('regStart').value,
      due: byId('regDue').value,
      booked: byId('regBooked').checked,
      appointmentAt: byId('regWhen').value,
      priority: byId('regPriority').value
    };
    if (!byId('regCaseEdit').hidden) Object.assign(payload, {
      place: byId('regEditCourt').value,
      principal: byId('regEditPrincipal').value,
      address: byId('regEditAddress').value,
      caseNo: byId('regEditCaseNo').value,
      judge: byId('regEditJudge').value,
      hall: byId('regEditHall').value,
      claimants: byId('regEditClaimants').value,
      respondents: byId('regEditRespondents').value,
      lawyer: byId('regEditLawyer').value,
      representative: byId('regEditRepresentative').value
    });
    byId('regSave').disabled = true;
    note.textContent = 'Сохраняю задание…';
    try {
      const saved = await window.cabinetRpc('createTask', payload);
      if (!saved || saved.registry !== true) throw new Error('Новый реестр ещё не развёрнут.');
      byId('registryForm').reset();
      byId('regWhenWrap').hidden = true;
      byId('regWhen').required = false;
      lookupData=null;agencies=[];options(byId('regCaseChoice'),[['','Сначала найдите договор']]);byId('regCaseEdit').hidden=true;byId('regEditCourt').required=false;byId('regAuthority').hidden=true;showSelectedCase();
      byId('regAgencyWrap').hidden=true;options(byId('regAgency'),[]);byId('regAgencyStatus').textContent='';syncPlace();
      note.textContent = 'Задание ' + saved.id + ' записано в реестр.';
      loaded = false;
      await refresh();
    } catch (error) {
      note.textContent = error && error.message ? error.message : 'Не удалось сохранить задание.';
    } finally {
      byId('regSave').disabled = false;
    }
  }
  function placeBanner() {
    const main = byId('shell').querySelector('.shell-main');
    const banner = byId('banner');
    if (banner.parentElement !== main) main.prepend(banner);
  }
  function restoreBanner() {
    const main = document.querySelector('body > main');
    const banner = byId('banner');
    if (banner.parentElement !== main) main.insertBefore(banner, byId('signIn'));
  }
  async function approveDay() {
    if (!byId('distributeDate') || !byId('approveDay')) return;
    const note = byId('distributeNote');
    const day = byId('distributeDate').value || moscowDay(0);
    const selects = [...byId('view-distribute').querySelectorAll('select[data-id]')].filter(s=>s.value && s.value!==s.dataset.previous);
    if (!selects.length) {
      note.textContent = 'Выберите исполнителя хотя бы для одного задания.';
      return;
    }
    byId('approveDay').disabled = true;
    note.textContent = 'Записываю распределение…';
    try {
      for (const select of selects) {
        const saved = await window.cabinetRpc('updateTask', {
          id: select.dataset.id,
          assignee: select.value,
          assignedDate: day,
          approve: true
        });
        if (!saved || saved.registry !== true) throw new Error('Новый реестр ещё не развёрнут.');
      }
      note.textContent = 'Распределение записано в реестр.';
      loaded = false;
      await refresh();
    } catch (error) {
      note.textContent = error && error.message ? error.message : 'Не удалось утвердить распределение.';
    } finally {
      byId('approveDay').disabled = false;
    }
  }
  function wire() {
    if (wired) return;
    wired = true;
    buildFilters();
    initForm();
    byId('menuToggle').addEventListener('click', () => {
      const open = byId('shell').classList.toggle('nav-open');
      byId('menuToggle').setAttribute('aria-expanded', String(open));
    });
    byId('openJournal').addEventListener('click', () => showView('registry', 'Реестр заданий'));
    if (byId('approveDay')) byId('approveDay').addEventListener('click', () => { approveDay(); });
    byId('routeCreate').addEventListener('click', () => { openNewRoute(); });
    byId('routeAppend').addEventListener('click', () => { openAddRoute(); });
    byId('routePickClose').addEventListener('click', () => { byId('routePick').hidden = true; });
    byId('routeBack').addEventListener('click', () => {
      showView(routeReturn, routeReturn === 'distribute' ? 'Распределение на день' : 'Реестр заданий');
      syncRouteBar();
    });
    byId('routeSave').addEventListener('click', () => { saveRoute(); });
  }
  function defaultView(role) {
    if (role === 'admin') return ['summary', 'Сводка'];
    return ['mine', 'Мои задания'];
  }
  window.enterCabinet = function (role) {
    cabinetRole = knownRole(role);
    loaded = false;
    wire();
    placeBanner();
    byId('editor').hidden = true;
    byId('signIn').hidden = true;
    byId('shell').hidden = false;
    byId('exitAccount').hidden = false;
    document.body.classList.add('cabinet-open');
    const previous = activeLabel;
    buildNav();
    if (byId('mineScopeWrap')) byId('mineScopeWrap').replaceChildren();
    if (byId('registryScopeWrap')) byId('registryScopeWrap').replaceChildren();
    const keep = MENU.find(item => item.label === previous && item.roles.includes(cabinetRole));
    if (keep) showView(keep.view, keep.label);
    else {
      const [view, label] = defaultView(cabinetRole);
      showView(view, label);
    }
    refresh();
  };
  window.leaveCabinet = function () {
    document.body.classList.remove('cabinet-open');
    byId('shell').hidden = true;
    byId('shell').classList.remove('nav-open');
    byId('menuToggle').setAttribute('aria-expanded', 'false');
    activeLabel = '';
    loaded = false;
    rows = [];
    selected.clear();
    document.body.classList.remove('route-picking');
    if (byId('routeBar')) byId('routeBar').hidden = true;
    restoreBanner();
  };
})();
