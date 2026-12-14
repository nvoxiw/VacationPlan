const person = Number(document.querySelector('main').dataset.person);
const notice = document.querySelector('#notice');
const dialog = document.querySelector('#decision-dialog');
const decisionForm = document.querySelector('#decision-form');
const decisionError = document.querySelector('#decision-error');
const confirmAction = document.querySelector('#confirm-action');
let action;

for (const select of document.querySelectorAll('[data-autosubmit]')) {
  select.addEventListener('change', () => select.form.requestSubmit());
}

function message(text, error = false) {
  notice.textContent = text;
  notice.classList.toggle('error', error);
  notice.hidden = false;
}

const savedNotice = sessionStorage.getItem('vacation-plan-notice');
if (savedNotice) {
  sessionStorage.removeItem('vacation-plan-notice');
  message(savedNotice);
}

async function post(path, data) {
  let response;
  try {
    response = await fetch(path, {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(data)});
  } catch {
    throw new Error('Нет связи с приложением. Проверь, открыто ли окно VacationPlan.');
  }
  if (!response.ok) {
    const result = await response.json().catch(() => ({}));
    const errors = {full_name: 'Проверь имя сотрудника.', email: 'Укажи адрес в формате name@example.com.',
      annual_limit: 'Введи целое число от 1 до 366.'};
    const detail = typeof result.detail === 'string' ? result.detail : errors[result.detail?.[0]?.loc?.at(-1)];
    throw new Error(detail || 'Не удалось сохранить. Проверь введённые данные.');
  }
}

function refresh(text, params) {
  sessionStorage.setItem('vacation-plan-notice', text);
  if (!params) {
    location.reload();
    return;
  }
  const url = new URL(location.href);
  for (const [key, value] of Object.entries(params)) {
    if (value === null) url.searchParams.delete(key);
    else url.searchParams.set(key, value);
  }
  url.hash = '';
  if (url.href === location.href) location.reload();
  else location.assign(url);
}

function parseDate(value) {
  const typed = value.trim();
  const local = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(typed);
  const iso = local ? `${local[3]}-${local[2].padStart(2, '0')}-${local[1].padStart(2, '0')}` : typed;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso) || iso.startsWith('0000')) return null;
  const time = Date.parse(`${iso}T00:00:00Z`);
  return Number.isFinite(time) && new Date(time).toISOString().startsWith(iso) ? {iso, time} : null;
}

const vacationForm = document.querySelector('#vacation-form');
if (vacationForm) {
  const start = document.querySelector('#start-date');
  const end = document.querySelector('#end-date');
  const preview = document.querySelector('#days-preview');
  const errorBox = document.querySelector('#vacation-error');
  const button = vacationForm.querySelector('[type=submit]');
  function updateDates() {
    const first = parseDate(start.value);
    const last = parseDate(end.value);
    const count = first && last ? (last.time - first.time) / 86400000 + 1 : 0;
    preview.textContent = count > 0 ? `Календарных дней: ${count}` : 'Введи обе даты, чтобы посчитать дни.';
  }
  for (const input of [start, end]) {
    input.addEventListener('input', () => {
      start.removeAttribute('aria-invalid');
      end.removeAttribute('aria-invalid');
      errorBox.hidden = true;
      updateDates();
    });
  }
  updateDates();
  function dateError(input, text) {
    errorBox.textContent = text;
    errorBox.hidden = false;
    input.setAttribute('aria-invalid', 'true');
    input.focus();
  }
  vacationForm.addEventListener('submit', async event => {
    event.preventDefault();
    if (button.disabled) return;
    const first = parseDate(start.value);
    const last = parseDate(end.value);
    if (!first) return dateError(start, 'Введи дату начала в формате ДД.ММ.ГГГГ. Проверь день, месяц и год.');
    if (!last) return dateError(end, 'Введи дату окончания в формате ДД.ММ.ГГГГ. Проверь день, месяц и год.');
    if (first.iso < vacationForm.dataset.today) return dateError(start, 'Дата начала не может быть раньше сегодняшнего дня.');
    if (last.iso < first.iso) return dateError(end, 'Последний день не может быть раньше начала отпуска.');
    errorBox.hidden = true;
    button.disabled = true;
    try {
      const comment = document.querySelector('#request-comment').value;
      await post('/api/vacations', {employee_id: person, start_date: first.iso, end_date: last.iso, comment});
    } catch (error) {
      message(error.message, true);
      errorBox.textContent = error.message;
      errorBox.hidden = false;
      button.disabled = false;
      return;
    }
    refresh('Заявка подана. Дни зарезервированы.', {year: first.iso.slice(0, 4), status: null, period: null, search: null, item: null});
  });
}

const employeeDialog = document.querySelector('#employee-dialog');
if (employeeDialog) {
  const employeeForm = document.querySelector('#employee-form');
  const errorBox = document.querySelector('#employee-error');
  const save = employeeForm.querySelector('[type=submit]');
  const back = document.querySelector('#close-employee-dialog');
  document.querySelector('#open-employee-dialog').addEventListener('click', () => {
    employeeForm.reset();
    errorBox.hidden = true;
    employeeDialog.showModal();
  });
  back.addEventListener('click', () => employeeDialog.close());
  employeeDialog.addEventListener('cancel', event => { if (save.disabled) event.preventDefault(); });
  employeeForm.addEventListener('submit', async event => {
    event.preventDefault();
    if (save.disabled) return;
    const data = Object.fromEntries(new FormData(employeeForm));
    save.disabled = back.disabled = true;
    errorBox.hidden = true;
    try {
      await post('/api/employees', {...data, annual_limit: Number(data.annual_limit), manager_id: person});
    } catch (error) {
      errorBox.textContent = error.message;
      errorBox.hidden = false;
      save.disabled = back.disabled = false;
      return;
    }
    refresh('Сотрудник добавлен в команду.', {search: null});
  });
}

const prompts = {
  approve: ['Согласовать', 'Резерв дней сохранится. Если даты совпадают с отпуском коллеги, проверь график команды.', 'Заявка согласована.'],
  reject: ['Отклонить', 'Дни вернутся в остаток сотрудника. Он увидит комментарий в истории заявки.', 'Заявка отклонена. Дни возвращены.'],
  cancel: ['Отменить', 'Заявка останется в истории, а дни вернутся в остаток.', 'Заявка отменена. Дни возвращены.'],
};
for (const button of document.querySelectorAll('[data-action]')) {
  button.addEventListener('click', () => {
    action = button.dataset;
    const [title, text] = prompts[action.action];
    document.querySelector('#decision-title').textContent = `${title} заявку #${action.id}?`;
    document.querySelector('#decision-text').textContent = text;
    document.querySelector('#decision-note').hidden = action.action === 'cancel';
    document.querySelector('#decision-comment').value = '';
    decisionError.hidden = true;
    confirmAction.textContent = title;
    dialog.showModal();
  });
}
document.querySelector('#close-dialog').addEventListener('click', () => dialog.close());
dialog.addEventListener('cancel', event => { if (confirmAction.disabled) event.preventDefault(); });
decisionForm.addEventListener('submit', async event => {
  event.preventDefault();
  if (confirmAction.disabled) return;
  confirmAction.disabled = true;
  document.querySelector('#close-dialog').disabled = true;
  const {id, action: operation} = action;
  try {
    await post(`/api/vacations/${id}/${operation}` + (operation === 'cancel' ? `?employee_id=${person}` : ''),
      operation === 'cancel' ? undefined : {manager_id: person, comment: document.querySelector('#decision-comment').value});
    refresh(prompts[operation][2]);
  } catch (error) {
    decisionError.textContent = error.message;
    decisionError.hidden = false;
  } finally {
    confirmAction.disabled = false;
    document.querySelector('#close-dialog').disabled = false;
  }
});
