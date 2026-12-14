"""Exercise the interface on a private database, then capture Word/GitHub figures."""
import argparse
from contextlib import closing, contextmanager
from datetime import date, timedelta
from html import escape
import os
from pathlib import Path
import shutil
import sqlite3
import subprocess
import sys
import tempfile
from time import sleep
from urllib.parse import urlencode
from urllib.request import urlopen

from playwright.sync_api import expect, sync_playwright

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'docs' / 'screenshots'
STYLE = '''<style>body{margin:0;background:#f1f5f1;color:#193830;font:19px 'Segoe UI',sans-serif} .shot{background:white;border:1px solid #d4e2d9;border-radius:16px;overflow:hidden} header{background:#124a38;color:white;padding:22px 25px} h1{margin:5px 0;font-size:32px} small{color:#d2e8db} pre{margin:0;background:#eaf2eb;padding:13px 16px;color:#164633;font-size:18px;white-space:pre-wrap} table{width:100%;border-collapse:collapse;font-size:18px} th,td{padding:11px 15px;border-bottom:1px solid #e0ebe4;text-align:left}th{background:#f5f8f5;color:#35574a;font-size:16px} .empty{color:#537065} svg{display:block;width:100%;height:auto} </style>'''


def html(page, title, label, content, name, out):
    page.set_content('<meta charset="utf-8">' + STYLE + f'<div class="shot"><header><small>{escape(label)}</small><h1>{escape(title)}</h1></header>{content}</div>')
    page.locator('.shot').screenshot(path=out / f'{name}.png', animations='disabled')


def figures(page, source, out):
    queries = {
        'departments': 'SELECT id, name FROM departments ORDER BY id',
        'employees': 'SELECT id, full_name, role, department_id, manager_id, annual_limit FROM employees ORDER BY id',
        'vacation_requests': 'SELECT id, employee_id, start_date, end_date, days, status, decided_by\nFROM vacation_requests ORDER BY id DESC LIMIT 8',
        'vacation_audit': 'SELECT id, request_id, old_status, new_status, changed_by, note\nFROM vacation_audit ORDER BY id DESC LIMIT 8',
    }
    with closing(sqlite3.connect(source)) as conn:
        for name, sql in queries.items():
            result = conn.execute(sql)
            cols = [col[0] for col in result.description]
            lines = ['<tr>' + ''.join(f'<th>{escape(col)}</th>' for col in cols) + '</tr>']
            for row in result.fetchall():
                lines.append('<tr>' + ''.join(f'<td>{escape(str(value)) if value is not None else "<span class=empty>NULL</span>"}</td>' for value in row) + '</tr>')
            html(page, name, 'РЕЗУЛЬТАТ ЗАПРОСА · SQLITE · VACATIONPLAN', f'<pre>{escape(sql)};</pre><table>{"".join(lines)}</table>', name, out)

    def node(x, y, title, *fields):
        return (f'<rect x="{x}" y="{y}" width="270" height="143" rx="11" fill="#f1f6ee" stroke="#87af99"/>'
                f'<text x="{x+14}" y="{y+29}" font-weight="700">{title}</text>' +
                ''.join(f'<text x="{x+14}" y="{y+56+i*23}" font-size="19">{field}</text>' for i, field in enumerate(fields)))

    erd = '''<svg viewBox="0 0 1050 470" xmlns="http://www.w3.org/2000/svg" font-family="Segoe UI" font-size="23" fill="#173c30">
      <path d="M302 139H389 M659 139H746 M524 211V347H746 M881 211V303 M389 170H348V285H625V211 M1016 157H1030V375H1016" fill="none" stroke="#497b67" stroke-width="2"/>
      <g font-size="17"><text x="305" y="131">1</text><text x="371" y="131">N</text><text x="665" y="131">1</text><text x="729" y="131">N</text><text x="857" y="238">1</text><text x="859" y="293">N</text><text x="530" y="238">1</text><text x="724" y="338">N</text><text x="372" y="164">0..1</text><text x="604" y="241">N</text><text x="360" y="310">manager_id</text><text x="540" y="338">changed_by</text><text x="914" y="252">request_id</text><text x="953" y="296">decided_by</text>
      </g>''' + node(32, 68, 'departments', 'PK id', 'UQ name') + node(389, 68, 'employees', 'PK id · UQ email', 'FK department_id', 'FK manager_id') + node(746, 68, 'vacation_requests', 'PK id', 'FK employee_id', 'FK decided_by') + node(746, 303, 'vacation_audit', 'PK id', 'FK request_id', 'FK changed_by') + '</svg>'
    # Connect both employee references to the request box; the audit links stay separate.
    erd = erd.replace(' M1016 157H1030V375H1016', ' M659 180H746').replace('<text x="953" y="296">decided_by</text>', '<text x="665" y="172">0..1 / N</text>')
    html(page, 'Связи таблиц VacationPlan', 'ИНФОЛОГИЧЕСКАЯ МОДЕЛЬ', erd, 'erd', out)

    dfd = '''<svg viewBox="0 0 1050 380" xmlns="http://www.w3.org/2000/svg" font-family="Segoe UI" font-size="20" fill="#173c30">
    <defs><marker id="arrow" markerWidth="9" markerHeight="9" refX="7" refY="4" orient="auto"><path d="M0 0 L8 4 L0 8Z" fill="#497b67"/></marker></defs>
    <g fill="#f1f6ee" stroke="#87af99"><rect x="22" y="50" width="174" height="62" rx="10"/><rect x="22" y="248" width="174" height="62" rx="10"/><rect x="389" y="118" width="277" height="125" rx="12"/><rect x="855" y="148" width="172" height="72" rx="10"/></g>
    <g fill="none" stroke="#497b67" stroke-width="2" marker-end="url(#arrow)"><path d="M196 70H317V140H389"/><path d="M389 166H286V101H196"/><path d="M196 264H318V193H389"/><path d="M389 222H346V294H196"/><path d="M666 166H855"/><path d="M855 207H666"/></g>
    <text x="59" y="87">Сотрудник</text><text x="33" y="285">Руководитель</text><text x="440" y="155" font-weight="700">1. VacationPlan</text><text x="436" y="182">Проверки и заявки</text><text x="436" y="214">График и отчёты</text><text x="887" y="190">D1 · SQLite</text>
    <g font-size="16"><text x="205" y="60">Даты заявки</text><text x="203" y="125">Остаток, статус</text><text x="211" y="253">Решение</text><text x="205" y="321">Очередь, пересечения</text><text x="682" y="154">Чтение и запись</text><text x="687" y="231">Строки, итоги</text></g></svg>'''
    html(page, 'Потоки данных', 'ФУНКЦИОНАЛЬНАЯ МОДЕЛЬ · DFD', dfd, 'dfd', out)


def history_fixture(db, today):
    with closing(sqlite3.connect(db)) as conn, conn:
        for offset, days, owner in [(22, 3, 2), (47, 7, 2), (79, 5, 3)]:
            end = today - timedelta(days=offset)
            start = end - timedelta(days=days - 1)
            id_ = conn.execute('''INSERT INTO vacation_requests(employee_id,start_date,end_date,status,submitted_at,decided_at,decided_by)
                VALUES (?,?,?,'approved',?,?,1)''', (owner,str(start),str(end),str(start-timedelta(days=7)),str(start-timedelta(days=5)))).lastrowid
            conn.executemany('INSERT INTO vacation_audit(request_id,old_status,new_status,changed_by,changed_at,note) VALUES (?,?,?,?,?,?)',
                            [(id_,None,'pending',owner,str(start-timedelta(days=7)),'Заявка подана'),
                             (id_,'pending','approved',1,str(start-timedelta(days=5)),'Даты согласованы')])


def posted_to(response, path):
    return response.request.method == 'POST' and response.url.endswith(path)


def exercise(page, url, db, out):
    today = date.today()
    start = today + timedelta(days=3)
    end = start + timedelta(days=4)
    history_fixture(db, today)
    start_date = page.locator('#start-date')
    end_date = page.locator('#end-date')
    submit = page.get_by_role('button', name='Подать заявку')
    notice = page.locator('#notice')
    for date_input in (start_date, end_date):
        assert date_input.evaluate('(input) => input.type') == 'text'

    def submit_form(begins, ends, message):
        page.locator('#request-comment').fill(message)
        with page.expect_response(lambda response: posted_to(response, '/api/vacations')) as submitted:
            submit.click()
        response = submitted.value
        assert response.status == 201, response.text()
        payload = response.request.post_data_json
        assert (payload['start_date'], payload['end_date']) == (begins.isoformat(), ends.isoformat()), payload
        expect(notice).to_contain_text('Заявка подана')

    def fill_form(message, begins=start, ends=end):
        start_date.fill(begins.isoformat())
        end_date.fill(ends.isoformat())
        submit_form(begins, ends, message)

    localized_start = start.strftime('%d.%m.%Y')
    start_date.fill(localized_start[:-4])
    start_date.press('End')
    for i, digit in enumerate(localized_start[-4:], start=len(localized_start) - 3):
        start_date.press(digit)
        expect(start_date).to_have_value(localized_start[:i])
    invalid_end = f'31.02.{end.year}'
    end_date.fill(invalid_end)
    submit.click()
    error = page.locator('#vacation-form').get_by_role('alert')
    expect(error).to_be_visible()
    expect(start_date).to_have_value(localized_start)
    expect(end_date).to_have_value(invalid_end)
    expect(notice).not_to_be_visible()
    reversed_end = (start - timedelta(days=1)).strftime('%d.%m.%Y')
    end_date.fill(reversed_end)
    submit.click()
    expect(error).to_contain_text('Последний день не может быть раньше начала')
    expect(start_date).to_have_value(localized_start)
    expect(end_date).to_have_value(reversed_end)
    localized_end = end.strftime('%d.%m.%Y')
    end_date.fill(localized_end[:-4])
    end_date.press('End')
    for i, digit in enumerate(localized_end[-4:], start=len(localized_end) - 3):
        end_date.press(digit)
        expect(end_date).to_have_value(localized_end[:i])
        expect(start_date).to_have_value(localized_start)
    expect(page.locator('#days-preview')).to_have_text('Календарных дней: 5')
    submit_form(start, end, 'Семейная поездка')
    start_date.fill(start.isoformat())
    end_date.fill(end.isoformat())
    expect(page.locator('#days-preview')).to_have_text('Календарных дней: 5')
    with page.expect_response(lambda response: posted_to(response, '/api/vacations')) as submitted:
        submit.click()
    response = submitted.value
    assert response.status == 409, response.text()
    expect(error).to_contain_text(response.json()['detail'])
    expect(start_date).to_have_value(start.isoformat())
    expect(end_date).to_have_value(end.isoformat())
    page.locator('#person').select_option('3')
    page.wait_for_url('**person=3**')
    fill_form('Поездка за город', start + timedelta(days=2), end + timedelta(days=2))
    page.screenshot(path=out / 'employee.png', full_page=True, animations='disabled')
    page.get_by_role('link', name='Руководитель', exact=True).click()
    expect(page.get_by_role('heading', name='Отпуска команды')).to_be_visible()
    page.locator('.metrics').get_by_text('Сотрудники команды', exact=True).click()
    expect(page.locator('.metrics').get_by_text('Анна Смирнова', exact=True)).to_be_visible()
    expect(page.locator('.metrics').get_by_text('Елена Кузнецова', exact=True)).to_have_count(0)
    expect(page.locator('.metrics').get_by_text('Прямые подчинённые', exact=True)).to_have_count(0)
    page.get_by_text('1 совп.', exact=True).first.click()
    page.screenshot(path=out / 'manager.png', full_page=True, animations='disabled')
    anna = page.get_by_role('row').filter(has=page.get_by_text('Анна Смирнова', exact=True)).filter(has_text='На согласовании')
    anna.get_by_role('button', name='Согласовать').click()
    page.locator('#decision-comment').fill('Согласовано по графику')
    page.locator('#confirm-action').click()
    expect(page.locator('#notice')).to_contain_text('Заявка согласована')
    oleg = page.get_by_role('row').filter(has=page.get_by_text('Олег Соколов', exact=True)).filter(has_text='На согласовании')
    oleg.get_by_role('button', name='Отклонить').click()
    page.locator('#decision-comment').fill('Совпадает с отпуском коллеги')
    page.locator('#confirm-action').click()
    expect(page.locator('#notice')).to_contain_text('Заявка отклонена')
    page.get_by_role('link', name='График команды').click()
    expect(page.get_by_role('heading', name='График отпусков')).to_be_visible()
    page.get_by_role('link', name='Статистика').click()
    expect(page.get_by_role('heading', name='Использованные дни')).to_be_visible()
    page.screenshot(path=out / 'stats.png', full_page=True, animations='disabled')
    name = exercise_team(page, out)
    page.get_by_role('link', name='Сотрудник', exact=True).click()
    expect(page.get_by_role('link', name='Команда', exact=True)).to_have_count(0)
    employee_id, = page.locator('#person').select_option(label=name)
    page.wait_for_url(f'**person={employee_id}**')
    new_start = start + timedelta(days=14)
    fill_form('Проверка отмены', new_start, new_start)
    page.get_by_role('button', name='Отменить').click()
    page.locator('#confirm-action').click()
    expect(notice).to_contain_text('Заявка отменена')
    page.goto(url + '/?' + urlencode({'mode': 'manager', 'person': 4, 'view': 'calendar'}))
    expect(page.get_by_text('У команды пока нет заявок')).to_be_visible()
    page.get_by_role('link', name='Команда', exact=True).click()
    team = page.get_by_role('table')
    expect(team.get_by_text('Елена Кузнецова', exact=True)).to_be_visible()
    expect(team.get_by_text(name, exact=True)).to_have_count(0)
    return name, employee_id


def exercise_team(page, out):
    page.get_by_role('link', name='Команда', exact=True).click()
    page.wait_for_url('**view=team**')
    team = page.get_by_role('table')
    expect(team.get_by_text('Анна Смирнова', exact=True)).to_be_visible()
    page.get_by_role('button', name='Добавить сотрудника').click()
    dialog = page.get_by_role('dialog')
    expect(dialog).to_be_visible()
    name_field = dialog.locator('#employee-name')
    email_field = dialog.locator('#employee-email')
    limit_field = dialog.locator('#employee-limit')
    save = dialog.get_by_role('button', name='Сохранить сотрудника')
    expect(limit_field).to_have_value('28')
    name = 'Вера Лебедева'
    duplicate_email = 'ANNA.SMIRNOVA@company.local'
    name_field.fill(name)
    email_field.fill(duplicate_email)
    limit_field.fill('32')
    with page.expect_response(lambda response: posted_to(response, '/api/employees')) as submitted:
        save.click()
    response = submitted.value
    assert response.status == 409, response.text()
    expect(dialog.get_by_role('alert')).to_contain_text(response.json()['detail'])
    expect(name_field).to_have_value(name)
    expect(email_field).to_have_value(duplicate_email)
    expect(limit_field).to_have_value('32')
    page.keyboard.press('Escape')
    expect(dialog).not_to_be_visible()
    expect(team.get_by_text(name, exact=True)).to_have_count(0)

    page.get_by_role('button', name='Добавить сотрудника').click()
    expect(dialog).to_be_visible()
    email = 'vera.lebedeva@example.com'
    name_field.fill(name)
    email_field.fill(email)
    limit_field.fill('32')
    page.screenshot(path=out / 'team.png', full_page=True, animations='disabled')
    with page.expect_response(lambda response: posted_to(response, '/api/employees')) as submitted:
        save.click()
    response = submitted.value
    assert response.ok, response.text()
    payload = response.request.post_data_json
    assert (payload['manager_id'], payload['full_name'], payload['email'], payload['annual_limit']) == (1, name, email, 32), payload
    expect(page.locator('#notice')).to_have_text('Сотрудник добавлен в команду.')
    expect(dialog).not_to_be_visible()
    employee = team.get_by_role('row').filter(has_text=name)
    expect(employee.get_by_role('cell', name=email, exact=True)).to_be_visible()
    expect(employee.get_by_role('cell', name='32 дн.', exact=True)).to_be_visible()
    page.get_by_role('textbox', name='Поиск').fill(email.upper())
    page.get_by_role('button', name='Найти').click()
    expect(employee).to_be_visible()
    expect(team.get_by_text('Анна Смирнова', exact=True)).to_have_count(0)
    page.get_by_role('link', name='Статистика').click()
    expect(page.get_by_role('row').filter(has_text=name)).to_be_visible()
    return name


@contextmanager
def server(cmd, folder, env):
    with subprocess.Popen(cmd, cwd=folder, env=env, stdout=subprocess.PIPE, text=True) as process:
        try:
            line = process.stdout.readline().strip()
            if not line.startswith('VacationPlan: http://127.0.0.1:'):
                raise RuntimeError(f'Server did not start: {line!r}')
            url = line.split()[-1]
            for _ in range(100):
                try:
                    with urlopen(url + '/openapi.json', timeout=1):
                        break
                except OSError:
                    if process.poll() is not None:
                        raise RuntimeError(f'Server exited during startup: {process.returncode}')
                    sleep(.12)
            else:
                raise RuntimeError(f'Server did not become ready at {url}')
            yield url
        finally:
            if process.poll() is None:
                if os.name == 'nt':
                    subprocess.run(['taskkill', '/PID', str(process.pid), '/T', '/F'], capture_output=True)
                else:
                    process.terminate()


def verify_restart(page, url, name, employee_id):
    page.goto(url + '/?mode=manager&person=1&view=team')
    expect(page.get_by_role('table').get_by_text(name, exact=True)).to_be_visible()
    expect(page.locator('#notice')).not_to_be_visible()
    page.get_by_role('link', name='Сотрудник', exact=True).click()
    expect(page.locator('#person').locator(f'option[value="{employee_id}"]')).to_have_text(name)
    page.locator('#person').select_option(str(employee_id))
    page.wait_for_url(f'**person={employee_id}**')
    expect(page.get_by_role('table').get_by_text('Отменена', exact=True)).to_be_visible()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--exe', type=Path)
    parser.add_argument('--out', type=Path, default=OUT, help='Screenshot output directory')
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='VacationPlan-снимки-', ignore_cleanup_errors=os.name == 'nt') as tmp:
        folder = Path(tmp)
        db = folder / 'vacation_plan.db'
        env = {**os.environ, 'VACATIONPLAN_NO_BROWSER': '1', 'VACATIONPLAN_DB': str(db)}
        if args.exe:
            cmd = [str(shutil.copy2(args.exe, folder))]
        else:
            cmd = [sys.executable, '-B', str(ROOT / 'app.py')]
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(channel='msedge')
            viewport = {'width': 1250, 'height': 830}
            with server(cmd, folder, env) as url:
                page = browser.new_page(viewport=viewport, device_scale_factor=1, reduced_motion='reduce')
                page.goto(url)
                expect(page.get_by_role('heading', name='Мои отпуска')).to_be_visible()
                name, employee_id = exercise(page, url, db, args.out)
                page.close()
            with server(cmd, folder, env) as url:
                page = browser.new_page(viewport=viewport)
                verify_restart(page, url, name, employee_id)
                page.close()
            figures(browser.new_page(viewport={'width': 1030, 'height': 700}), db, args.out)
            browser.close()
        print('Browser workflows passed, including restart. Captured ten figures.')


if __name__ == '__main__':
    main()
