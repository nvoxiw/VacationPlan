from calendar import monthrange
from contextlib import asynccontextmanager
from datetime import date
import os
import re
import socket
import threading
import time
from urllib.request import urlopen
import webbrowser

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel, Field, field_validator

from database import ASSETS, PEOPLE, REQUESTS, balance, conflicts, db, initialize, totals


@asynccontextmanager
async def lifespan(_):
    initialize()
    yield


app = FastAPI(title='VacationPlan', lifespan=lifespan)
app.mount('/static', StaticFiles(directory=ASSETS / 'static'), name='static')
templates = Jinja2Templates(directory=ASSETS / 'templates')
templates.env.filters['day'] = lambda value: date.fromisoformat(value[:10]).strftime('%d.%m.%Y')
MONTHS = 'Янв Фев Мар Апр Май Июн Июл Авг Сен Окт Ноя Дек'.split()
STATUSES = {'pending': 'На согласовании', 'approved': 'Согласована', 'rejected': 'Отклонена',
            'cancelled': 'Отменена', 'completed': 'Завершена'}
PERIODS = {'future': 'Предстоящий', 'current': 'Текущий', 'past': 'Прошлый'}


def profile(conn, person_id):
    person = conn.execute(PEOPLE + ' WHERE e.id=? AND e.is_active=1', (person_id,)).fetchone()
    if not person:
        raise HTTPException(404, 'Профиль не найден.')
    return person


def manager_profile(conn, manager_id):
    manager = profile(conn, manager_id)
    if manager['role'] not in ('manager', 'admin'):
        raise HTTPException(403, 'Это действие доступно только руководителю.')
    return manager


def team(conn, manager_id):
    manager_profile(conn, manager_id)
    return conn.execute(PEOPLE + ' WHERE e.manager_id=? AND e.is_active=1 ORDER BY e.full_name, e.id', (manager_id,)).fetchall()


def display(item, today):
    period = 'past' if item['end_date'] < today else 'future' if item['start_date'] > today else 'current'
    return {**dict(item), 'phase': period,
            'label': 'completed' if item['status'] == 'approved' and period == 'past' else item['status'],
            'can_cancel': item['status'] == 'pending' or (item['status'] == 'approved' and item['start_date'] > today)}


def report(conn, people, year, today):
    rows = []
    months = [0] * 12
    for person in people:
        stats = balance(conn, person, year, today)
        rows.append({'name': person['full_name'], **stats})
        if stats['used']:
            for i in range(1, 13):
                start = date(year, i, 1)
                end = date(year, i, monthrange(year, i)[1])
                months[i-1] += totals(conn, person['id'], person['annual_limit'], start, end, today)['used']
    return rows, months


@app.get('/', response_class=HTMLResponse)
def index(request: Request, mode: str = 'employee', person: int | None = None, view: str = '',
          status: str = '', period: str = '', search: str = '', year: int | None = None,
          item: int | None = None):
    today = date.today()
    year = year if year and 1 <= year <= 9999 else today.year
    mode = 'manager' if mode == 'manager' else 'employee'
    management = mode == 'manager'
    if view not in ('requests', 'calendar', 'stats', 'team') or (view in ('calendar', 'team') and not management):
        view = 'requests'
    status = status if status in STATUSES else ''
    period = period if period in PERIODS else ''
    if view == 'calendar' and status in ('rejected', 'cancelled'):
        status = ''
    search = search.strip()[:100]
    needle = search.casefold()
    with db() as conn:
        profiles = conn.execute(PEOPLE + " WHERE e.is_active=1 AND (?=0 OR e.role IN ('manager','admin')) ORDER BY e.id", (management,)).fetchall()
        if not profiles:
            raise HTTPException(404, 'Нет активных профилей для этого режима.')
        selected = next((p for p in profiles if p['id'] == person), None)
        if selected is None:
            selected = next((p for p in profiles if p['id'] == (1 if management else 2)), profiles[0])
        people = team(conn, selected['id']) if management else [selected]
        members = [member for member in people
                   if needle in member['full_name'].casefold() or needle in member['email'].casefold()] if view == 'team' else []
        base = ' WHERE e.manager_id=? AND e.is_active=1' if management else ' WHERE r.employee_id=?'
        results = conn.execute(REQUESTS + base + ' ORDER BY r.submitted_at DESC, r.id DESC', (selected['id'],)).fetchall()
        cards = [display(r, today.isoformat()) for r in results]
        rows = []
        if view in ('requests', 'calendar'):
            for card in cards:
                if view == 'calendar' and card['status'] not in ('pending', 'approved'):
                    continue
                if (status and status != card['label']) or (period and period != card['phase']):
                    continue
                matches = needle.lstrip('#') == str(card['id']) if needle.lstrip('#').isdigit() else (
                    not needle or (management and needle in card['full_name'].casefold()))
                if not matches:
                    continue
                if management:
                    card['overlaps'] = conflicts(conn, card)
                rows.append(card)
        if view == 'calendar':
            rows.sort(key=lambda row: (row['start_date'], row['id']))
        detail = next((row for row in cards if row['id'] == item), None)
        history = conn.execute('''SELECT a.*, e.full_name FROM vacation_audit a
                                 LEFT JOIN employees e ON e.id=a.changed_by
                                 WHERE a.request_id=? ORDER BY a.id''', (item,)).fetchall() if detail else []
        personal = balance(conn, selected, year, today)
        stats, months = report(conn, people, year, today) if view == 'stats' else ([], [])
        years = {today.year, min(today.year + 1, 9999), year}
        for row in results:
            years.update(range(int(row['start_date'][:4]), int(row['end_date'][:4]) + 1))
    return templates.TemplateResponse(request=request, name='index.html', context=dict(
        management=management, mode=mode, view=view, selected=selected, profiles=profiles, people=people,
        today=today.isoformat(), year=year, years=sorted(years), personal=personal, rows=rows, members=members,
        pending_count=sum(row['status'] == 'pending' for row in cards),
        upcoming=sum(row['label'] == 'approved' for row in cards),
        stats=stats, chart=list(zip(MONTHS, months)), chart_max=max(months + [1]),
        status=status, status_names=STATUSES, period=period, periods=PERIODS, search=search,
        detail=detail, history=history))


class EmployeeCreate(BaseModel):
    manager_id: int
    full_name: str = Field(max_length=120)
    email: str = Field(max_length=254)
    annual_limit: int = Field(default=28, ge=1, le=366, strict=True)

    @field_validator('full_name')
    @classmethod
    def clean_name(cls, value):
        name = ' '.join(value.split())
        if not name or not any(char.isalpha() for char in name) or not name.isprintable():
            raise ValueError('Введи имя сотрудника.')
        return name

    @field_validator('email')
    @classmethod
    def clean_email(cls, value):
        email = value.strip().lower()
        local, _, domain = email.partition('@')
        if (not value.strip().isascii() or not re.fullmatch(r"[a-z0-9.!#$%&'*+/=?^_`{|}~-]{1,64}", local)
                or local.startswith('.') or local.endswith('.') or '..' in local
                or not re.fullmatch(r'(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+'
                                    r'[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?', domain)):
            raise ValueError('Укажи адрес в формате name@example.com.')
        return email


@app.post('/api/employees', status_code=201)
def add_employee(payload: EmployeeCreate):
    with db(write=True) as conn:
        manager = manager_profile(conn, payload.manager_id)
        if conn.execute('SELECT 1 FROM employees WHERE email=? COLLATE NOCASE', (payload.email,)).fetchone():
            raise HTTPException(409, 'Сотрудник с такой почтой уже есть.')
        employee_id = conn.execute('''INSERT INTO employees(full_name,email,role,department_id,manager_id,annual_limit)
            VALUES (?,?,'employee',?,?,?)''', (payload.full_name, payload.email, manager['department_id'],
                                              manager['id'], payload.annual_limit)).lastrowid
    return {'id': employee_id, 'role': 'employee', 'manager_id': manager['id'], 'full_name': payload.full_name,
            'email': payload.email, 'department_id': manager['department_id'], 'annual_limit': payload.annual_limit}


class VacationCreate(BaseModel):
    employee_id: int
    start_date: date
    end_date: date
    comment: str = Field(default='', max_length=500)


class Decision(BaseModel):
    manager_id: int
    comment: str = Field(default='', max_length=500)


@app.post('/api/vacations', status_code=201)
def create_vacation(payload: VacationCreate):
    today = date.today()
    start, end = payload.start_date, payload.end_date
    if start < today or end < start:
        raise HTTPException(400, 'Укажи период начиная с сегодняшнего дня. Конец не может быть раньше начала.')
    days = (end - start).days + 1
    with db(write=True) as conn:
        employee = profile(conn, payload.employee_id)
        reviewer = conn.execute("SELECT 1 FROM employees WHERE id=? AND is_active=1 AND role IN ('manager','admin')",
                                (employee['manager_id'],)).fetchone()
        if not reviewer:
            raise HTTPException(409, 'Для профиля не назначен действующий руководитель.')
        duplicate = conn.execute('''SELECT 1 FROM vacation_requests WHERE employee_id=?
            AND status IN ('pending','approved') AND start_date<=? AND end_date>=? LIMIT 1''',
            (employee['id'], end.isoformat(), start.isoformat())).fetchone()
        if duplicate:
            raise HTTPException(409, 'В эти даты у тебя уже есть активная заявка.')
        for year in range(start.year, end.year + 1):
            requested = (min(end, date(year, 12, 31)) - max(start, date(year, 1, 1))).days + 1
            available = balance(conn, employee, year, today)['available']
            if requested > available:
                raise HTTPException(400, f'На {year} год доступно {max(0, available)} дн., запрошено {requested}.')
        request_id = conn.execute('''INSERT INTO vacation_requests(employee_id, start_date, end_date, comment)
            VALUES (?,?,?,?)''', (employee['id'], start.isoformat(), end.isoformat(), payload.comment.strip())).lastrowid
        audit(conn, request_id, None, 'pending', employee['id'], 'Заявка подана')
    return {'id': request_id, 'days': days, 'status': 'pending'}


def audit(conn, request_id, previous, status, actor, note):
    conn.execute('''INSERT INTO vacation_audit(request_id,old_status,new_status,changed_by,note)
                    VALUES (?,?,?,?,?)''', (request_id, previous, status, actor, note))


def decide(request_id, payload, status):
    today = date.today().isoformat()
    with db(write=True) as conn:
        manager_profile(conn, payload.manager_id)
        item = conn.execute(REQUESTS + ' WHERE r.id=? AND e.manager_id=? AND e.is_active=1',
                            (request_id, payload.manager_id)).fetchone()
        if not item:
            raise HTTPException(404, 'Заявка не найдена в твоей команде.')
        if item['status'] != 'pending':
            raise HTTPException(409, 'Заявка уже обработана.')
        if status == 'approved' and item['end_date'] < today:
            raise HTTPException(409, 'Период закончился. Эту заявку можно отклонить.')
        conn.execute('''UPDATE vacation_requests SET status=?, decided_at=CURRENT_TIMESTAMP, decided_by=?
                        WHERE id=?''', (status, payload.manager_id, request_id))
        audit(conn, request_id, 'pending', status, payload.manager_id, payload.comment.strip() or STATUSES[status])
    return {'id': request_id, 'status': status}


@app.post('/api/vacations/{request_id}/approve')
def approve(request_id: int, payload: Decision):
    return decide(request_id, payload, 'approved')


@app.post('/api/vacations/{request_id}/reject')
def reject(request_id: int, payload: Decision):
    return decide(request_id, payload, 'rejected')


@app.post('/api/vacations/{request_id}/cancel')
def cancel(request_id: int, employee_id: int):
    with db(write=True) as conn:
        profile(conn, employee_id)
        item = conn.execute(REQUESTS + ' WHERE r.id=? AND r.employee_id=?', (request_id, employee_id)).fetchone()
        if not item:
            raise HTTPException(404, 'Заявка не найдена в твоём профиле.')
        if not display(item, date.today().isoformat())['can_cancel']:
            raise HTTPException(409, 'Отменить можно заявку на согласовании или согласованный отпуск до его начала.')
        conn.execute("UPDATE vacation_requests SET status='cancelled' WHERE id=?", (request_id,))
        audit(conn, request_id, item['status'], 'cancelled', employee_id, 'Заявка отменена сотрудником')
    return {'id': request_id, 'status': 'cancelled'}


@app.get('/api/reports/usage')
def usage_report(person: int = 2, mode: str = 'employee', year: int | None = None):
    today = date.today()
    year = today.year if year is None else year
    if not 1 <= year <= 9999:
        raise HTTPException(400, 'Укажи год от 1 до 9999.')
    with db() as conn:
        people = team(conn, person) if mode == 'manager' else [profile(conn, person)]
        rows, months = report(conn, people, year, today)
    return {'year': year, 'people': rows, 'used_by_month': months}


def launch():
    import uvicorn

    with socket.socket() as listener:
        listener.bind(('127.0.0.1', 0))
        url = f'http://127.0.0.1:{listener.getsockname()[1]}'
        print(f'VacationPlan: {url}', flush=True)
        print('Close this window to stop VacationPlan.', flush=True)

        def open_when_ready():
            for _ in range(80):
                try:
                    with urlopen(url + '/openapi.json', timeout=1):
                        break
                except OSError:
                    time.sleep(.15)
            else:
                return
            webbrowser.open(url)

        if os.getenv('VACATIONPLAN_NO_BROWSER') != '1':
            threading.Thread(target=open_when_ready, daemon=True).start()
        uvicorn.Server(uvicorn.Config(app, log_level='warning')).run(sockets=[listener])


if __name__ == '__main__':
    launch()
