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
  const STATUSES = ['Новое', 'Распределено', 'В работе', 'Выполнено', 'Не выполнено', 'Отменено'];
  const URGENCY = [
    ['all', 'Любая срочность'],
    ['urgent', 'Срочно'],
    ['today', 'Сегодня'],
    ['week', 'На неделе'],
    ['none', 'Без срока']
  ];

  const byId = id => document.getElementById(id);
  let cabinetRole = 'courier';
  let activeLabel = '';
  let rows = [];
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
  function matchesUrgency(task, key) {
    if (key === 'all') return true;
    if (key === 'urgent') return task.priority === 'Высокий';
    if (key === 'none') return !task.due;
    const today = moscowDay(0);
    if (key === 'today') return task.due === today;
    if (key === 'week') return !!task.due && task.due >= today && task.due <= moscowDay(6);
    return true;
  }
  function fill(root, tasks, mode) {
    root.replaceChildren();
    if (!tasks.length) {
      if (!loadError) root.append(node('p', 'Заданий нет.', 'lead'));
      return;
    }
    for (const task of tasks) root.append(card(task, mode));
  }
  function card(task, mode) {
    const box = node('div', null, 'task-row');
    const pills = node('div', null, 'pills');
    pills.append(node('span', task.category || 'Без категории', 'pill'));
    pills.append(node('span', task.status || 'Без статуса', 'pill quiet'));
    box.append(pills);
    box.append(node('p', [task.placeType, task.place].filter(Boolean).join(' · '), 'task-line'));
    const where = [task.address, task.metro, task.hall && ('зал ' + task.hall), task.judge && ('судья ' + task.judge)].filter(Boolean).join(' · ');
    if (where) box.append(node('p', where, 'task-line'));
    if (task.where) box.append(node('p', 'Где дело: ' + task.where, 'task-line'));
    box.append(node('p', 'Дело: ' + (task.caseNo || '—'), 'task-line'));
    box.append(node('p', 'Договор: ' + (task.contract || '—'), 'task-line'));
    box.append(node('p', 'Срок: ' + ru(task.due) + (task.priority ? ' · ' + task.priority : ''), 'task-line'));
    box.append(node('p', 'Исполнитель: ' + (helpers.find(h=>h.email===task.assignee)?.surname || (task.assignee && 'Назначен') || 'Не назначен'), 'task-line'));
    if(task.details) box.append(node('p', task.details, 'task-line'));
    if(task.principal) box.append(node('p', 'Доверитель: '+task.principal, 'task-line'));
    if(task.authorityScope || task.authoritySubstitution || task.authorityCheck) box.append(node('p', [task.authorityScope, task.authoritySubstitution && 'Передоверие: '+task.authoritySubstitution, task.authorityCheck].filter(Boolean).join(' · '), 'task-line'));
    if(task.result) box.append(node('p', 'Результат: '+task.result, 'task-line'));
    if(mode !== 'assign' && !['Выполнено','Отменено'].includes(task.status)) {
      const editable = cabinetRole === 'admin' || cabinetRole === 'courier';
      let resultInput;
      if(editable) {
        const label = node('label','Результат исполнения');
        resultInput = node('textarea');
        resultInput.value = task.result || ''; resultInput.maxLength = 2000;
        label.append(resultInput);box.append(label);
      }
      const up = (label, patch) => {
        const button = node('button',label);
        button.type = 'button';
        button.addEventListener('click',async ()=>{
          button.disabled=true;
          try {
            await window.cabinetRpc('updateTask', {id:task.id,...patch()});
            loaded=false;await refresh();
          } catch(e) { box.append(node('p',e.message || 'Не удалось сохранить.', 'lead')); }
          finally {button.disabled=false;}
        });
        box.append(button);
      };
      if(editable) up('Записать результат',()=>({result:resultInput.value}));
      if(cabinetRole!=='courier') {
        const edit = node('details');
        edit.append(node('summary','Изменить задание'));
        const details = node('textarea'); details.value = task.details || ''; details.maxLength=6000;
        const dl = node('label','Суть задания'); dl.append(details);
        const due = node('input'); due.type='date'; due.value=task.due || '';
        const du = node('label','Крайний срок'); du.append(due);
        edit.append(dl,du);
        const save = node('button','Сохранить изменения'); save.type='button';
        save.addEventListener('click',async ()=>{
          save.disabled=true;
          try {await window.cabinetRpc('updateTask',{id:task.id,details:details.value,due:due.value});loaded=false;await refresh();}
          catch(e){edit.append(node('p',e.message||'Не удалось сохранить.', 'lead'));}
          finally{save.disabled=false;}
        });
        edit.append(save);box.append(edit);
      }
      up('Отметить выполненным',()=>({status:'Выполнено',...(editable && resultInput.value ? {result:resultInput.value} : {})}));
      if(cabinetRole!=='courier') up('Отметить неактуальным',()=>({status:'Отменено'}));
    }
    if (mode === 'assign') {
      const label = node('label', 'Назначить');
      const select = node('select');
      select.dataset.id = task.id;
      select.dataset.previous = task.assignee || '';
      for (const person of [{email:'', surname:'Не назначен'}, ...helpers]) {
        const opt = node('option', person.surname);
        opt.value = person.email;
        if (person.email === task.assignee) opt.selected = true;
        select.append(opt);
      }
      label.append(select);
      box.append(label);
    }
    return box;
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
  function selectFilter(label, id, pairs) {
    const wrap = node('label', label);
    const select = node('select');
    select.id = id;
    options(select, pairs);
    select.addEventListener('change', () => { refresh(); });
    wrap.append(select);
    return wrap;
  }
  function buildFilters() {
    const root = byId('adminFilters');
    if (root.childElementCount) return;
    root.append(
      selectFilter('Срочность', 'filterUrgency', URGENCY),
      selectFilter('Тип места', 'filterGeo', [['all', 'Все места'], ...PLACE_TYPES.map(value => [value, value])]),
      selectFilter('Метро', 'filterMetro', [['all', 'Все']]),
      selectFilter('Категория', 'filterCategory', [['all', 'Все категории'], ...CATEGORIES.map(value => [value, value])]),
      selectFilter('Статус', 'filterStatus', [['all', 'Все статусы'], ...STATUSES.map(value => [value, value])]),
      selectFilter('Представитель', 'filterRep', [['all', 'Все']])
    );
  }
  function refreshFilterChoices() {
    options(byId('filterMetro'), [['all', 'Все'], ...unique(rows.map(task => task.metro)).map(value => [value, value])]);
    options(byId('filterRep'), [['all', 'Все'], ...unique([...repNames, ...rows.map(task => task.rep)]).map(value => [value, value])]);
  }
  function filtered() {
    return rows.filter(task => {
      const category = byId('filterCategory').value;
      if (!matchesUrgency(task, byId('filterUrgency').value)) return false;
      if (byId('filterGeo').value !== 'all' && task.placeType !== byId('filterGeo').value) return false;
      if (byId('filterMetro').value !== 'all' && task.metro !== byId('filterMetro').value) return false;
      if (category !== 'all' && !String(task.category || '').split(',').map(item => item.trim()).includes(category)) return false;
      if (byId('filterStatus').value !== 'all' && task.status !== byId('filterStatus').value) return false;
      if (byId('filterRep').value !== 'all' && task.rep !== byId('filterRep').value) return false;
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
    const admin = cabinetRole === 'admin';
    byId('filterBlock').hidden = !admin;
    const wrap = byId('registryScopeWrap');
    wrap.hidden = true;
    let list = rows;
    if (admin) list = filtered();
    else if (cabinetRole === 'courier') list = list.filter(task => matchesScope(task, 'self'));
    else if (byId('registryScope')) list = list.filter(task => matchesScope(task, byId('registryScope').value));
    fill(byId('registryList'), list);
    byId('liveJournal').hidden = true;
  }
  function dayTasks() {
    const day = byId('distributeDate').value || moscowDay(0);
    return rows.filter(task => !['Выполнено','Отменено'].includes(task.status) && (task.assignedDate === day || (!task.assignedDate && task.due === day)));
  }
  function renderDistribution() {
    if (!byId('distributeDate').value) byId('distributeDate').value = moscowDay(0);
    const open = dayTasks().filter(task => !task.assignee);
    const assigned = dayTasks().filter(task => task.assignee);
    byId('countOpen').textContent = String(open.length);
    byId('countAssigned').textContent = String(assigned.length);
    fill(byId('listOpen'), open, 'assign');
    fill(byId('listAssigned'), assigned, 'assign');
    if (loadError) byId('distributeNote').textContent = loadError;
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
    notes();
    refreshFilterChoices();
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
    byId('distributeDate').addEventListener('change', () => { renderDistribution(); });
    byId('approveDay').addEventListener('click', () => { approveDay(); });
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
    byId('mineScopeWrap').replaceChildren();
    byId('registryScopeWrap').replaceChildren();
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
    restoreBanner();
  };
})();
