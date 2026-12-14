from contextlib import closing, contextmanager
from datetime import date
from pathlib import Path
import os
import sqlite3
import sys

ASSETS = Path(__file__).resolve().parent
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else ASSETS
DB_PATH = Path(os.getenv('VACATIONPLAN_DB', APP_DIR / 'vacation_plan.db'))


@contextmanager
def db(write=False):
    conn = sqlite3.connect(DB_PATH, timeout=10)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute('PRAGMA foreign_keys = ON')
        conn.execute('BEGIN IMMEDIATE' if write else 'BEGIN')
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def initialize():
    with db(write=True) as conn:
        # Split only these DDL statements; the whole initialization stays in one transaction.
        for statement in (ASSETS / 'sqlite_schema.sql').read_text(encoding='utf-8').split(';'):
            if statement.strip():
                conn.execute(statement)
        legacy_balance = any(col['name'] == 'vacation_balance' for col in conn.execute('PRAGMA table_info(employees)'))
        legacy_days = any(col['name'] == 'days' and not col['hidden']
                          for col in conn.execute('PRAGMA table_xinfo(vacation_requests)'))
        if legacy_balance or legacy_days:
            backup_path = DB_PATH.with_suffix('.pre-update.db')
            if not backup_path.exists():
                with closing(sqlite3.connect(DB_PATH)) as source, closing(sqlite3.connect(backup_path)) as backup:
                    source.backup(backup)
        if legacy_balance:
            conn.execute('ALTER TABLE employees DROP COLUMN vacation_balance')
        if legacy_days:
            conn.execute('ALTER TABLE vacation_requests DROP COLUMN days')
            conn.execute('''ALTER TABLE vacation_requests ADD COLUMN days INTEGER GENERATED ALWAYS AS
                (CAST(julianday(end_date) - julianday(start_date) AS INTEGER) + 1) VIRTUAL NOT NULL CHECK (days > 0)''')
        if not conn.execute('SELECT 1 FROM employees LIMIT 1').fetchone():
            conn.executemany('INSERT INTO departments(id, name) VALUES (?, ?) ON CONFLICT(id) DO NOTHING',
                             [(1, 'Разработка'), (2, 'Продажи'), (3, 'HR')])
            conn.executemany('''INSERT INTO employees(id, full_name, email, role, department_id, manager_id)
                                VALUES (?, ?, ?, ?, ?, ?)''', [
                (6, 'Наталья Орлова', 'natalia.orlova@company.local', 'admin', 3, None),
                (1, 'Иван Петров', 'ivan.petrov@company.local', 'manager', 1, 6),
                (4, 'Мария Волкова', 'maria.volkova@company.local', 'manager', 2, 6),
                (2, 'Анна Смирнова', 'anna.smirnova@company.local', 'employee', 1, 1),
                (3, 'Олег Соколов', 'oleg.sokolov@company.local', 'employee', 1, 1),
                (5, 'Елена Кузнецова', 'elena.kuznetsova@company.local', 'employee', 2, 4),
            ])
        conn.execute('UPDATE employees SET manager_id = 6 WHERE manager_id IS NULL AND id IN (1,4) AND EXISTS (SELECT 1 FROM employees WHERE id=6 AND role=\'admin\')')
        conn.execute('PRAGMA user_version = 2')


PEOPLE = '''SELECT e.*, d.name AS department FROM employees e JOIN departments d ON d.id=e.department_id'''
REQUESTS = '''SELECT r.*, e.full_name, e.manager_id, d.name AS department
              FROM vacation_requests r JOIN employees e ON e.id=r.employee_id
              JOIN departments d ON d.id=e.department_id'''


def totals(conn, employee_id, limit, start, end, today):
    row = conn.execute('''
        WITH portions AS (
            SELECT status, end_date,
                   CAST(julianday(min(end_date, :end)) - julianday(max(start_date, :start)) AS INTEGER) + 1 AS days
            FROM vacation_requests
            WHERE employee_id = :employee AND status IN ('pending','approved')
              AND start_date <= :end AND end_date >= :start
        )
        SELECT COALESCE(SUM(days) FILTER (WHERE status='pending'), 0) AS pending,
               COALESCE(SUM(days) FILTER (WHERE status='approved' AND end_date>=:today), 0) AS planned,
               COALESCE(SUM(days) FILTER (WHERE status='approved' AND end_date<:today), 0) AS used
        FROM portions
    ''', {'employee': employee_id, 'start': start.isoformat(), 'end': end.isoformat(),
          'today': today.isoformat()}).fetchone()
    result = dict(row)
    return {'limit': limit, 'available': limit - sum(result.values()), **result}


def balance(conn, person, year, today):
    return totals(conn, person['id'], person['annual_limit'], date(year, 1, 1), date(year, 12, 31), today)


def conflicts(conn, item):
    if item['status'] not in ('pending', 'approved') or item['manager_id'] is None:
        return []
    return conn.execute(REQUESTS + '''
        WHERE e.manager_id=? AND e.is_active=1 AND r.employee_id<>? AND r.status IN ('pending','approved')
          AND r.start_date<=? AND r.end_date>=?
        ORDER BY r.start_date, r.id
    ''', (item['manager_id'], item['employee_id'], item['end_date'], item['start_date'])).fetchall()
