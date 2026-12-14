from contextlib import closing
import sqlite3
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import date, timedelta
from pathlib import Path
from unittest.mock import patch

from fastapi.testclient import TestClient

import database
from app import app


class VacationTests(unittest.TestCase):
    def setUp(self):
        tmp = self.enterContext(tempfile.TemporaryDirectory())
        self.path = Path(tmp) / 'test.db'
        self.enterContext(patch.object(database, 'DB_PATH', self.path))
        self.client = self.enterContext(TestClient(app))
        self.today = date.today()
        self.start = date(self.today.year + 1, 1, 10)
        self.year = self.start.year

    def submit(self, employee=2, offset=0, days=5):
        return self.client.post('/api/vacations', json={
            'employee_id': employee,
            'start_date': str(self.start + timedelta(days=offset)),
            'end_date': str(self.start + timedelta(days=offset + days - 1)),
            'comment': 'Комментарий сотрудника'})

    def usage(self, person=2):
        return self.client.get(f'/api/reports/usage?person={person}&year={self.year}').json()['people'][0]

    def add_employee(self, **fields):
        return self.client.post('/api/employees', json={
            'manager_id': 1, 'full_name': 'Вера Лебедева', 'email': 'vera.lebedeva@example.com', **fields})

    def test_new_employee_is_in_team_and_can_request_vacation(self):
        response = self.add_employee(annual_limit=3)
        self.assertIn(response.status_code, (200, 201), response.text)
        employee = response.json()
        employee_id = employee['id']
        self.assertEqual((employee['role'], employee['manager_id']), ('employee', 1))
        with database.db() as conn:
            row = conn.execute('''SELECT e.full_name, e.email, e.role, e.manager_id, e.annual_limit,
                                         e.department_id, m.department_id AS manager_department
                                  FROM employees e JOIN employees m ON m.id=e.manager_id WHERE e.id=?''',
                               (employee_id,)).fetchone()
            self.assertIsNotNone(row)
            self.assertEqual(tuple(row)[:5], ('Вера Лебедева', 'vera.lebedeva@example.com', 'employee', 1, 3))
            self.assertEqual(row['department_id'], row['manager_department'])
        self.assertEqual(self.usage(employee_id)['available'], 3)
        self.assertEqual(self.submit(employee_id, days=4).status_code, 400)
        request = self.submit(employee_id, days=3)
        self.assertEqual(request.status_code, 201, request.text)
        for manager in (1, 4):
            page = self.client.get(f'/?mode=manager&person={manager}&view=team')
            self.assertEqual(page.status_code, 200)
            self.assertEqual('Вера Лебедева' in page.text, manager == 1)
        approve = f"/api/vacations/{request.json()['id']}/approve"
        self.assertEqual(self.client.post(approve, json={'manager_id': 4}).status_code, 404)
        self.assertEqual(self.client.post(approve, json={'manager_id': 1}).status_code, 200)
        self.assertEqual((self.usage(employee_id)['planned'], self.usage(employee_id)['available']), (3, 0))

    def test_admin_can_add_employee_with_default_limit_and_bounds_are_inclusive(self):
        for i, fields, limit in [(1, {}, 28), (2, {'annual_limit': 1}, 1), (3, {'annual_limit': 366}, 366)]:
            with self.subTest(limit=limit):
                response = self.add_employee(manager_id=6, email=f'new-hire-{i}@example.com', **fields)
                self.assertIn(response.status_code, (200, 201), response.text)
                employee = response.json()
                self.assertEqual((employee['role'], employee['manager_id']), ('employee', 6))
                self.assertEqual(self.usage(employee['id'])['limit'], limit)
                with database.db() as conn:
                    same_department = conn.execute('''SELECT e.department_id=m.department_id FROM employees e
                        JOIN employees m ON m.id=e.manager_id WHERE e.id=?''', (employee['id'],)).fetchone()[0]
                self.assertEqual(same_department, 1)

    def test_add_employee_rejects_non_managers_and_invalid_fields(self):
        self.assertEqual(self.add_employee(manager_id=2).status_code, 403)
        self.assertIn(self.add_employee(manager_id=99999).status_code, (400, 404, 422))
        for fields in [{'full_name': ''}, {'full_name': '   '}, {'email': 'not-an-email'},
                       {'annual_limit': 0}, {'annual_limit': 367}, {'annual_limit': 2.5}, {'manager_id': 'wrong'}]:
            with self.subTest(fields=fields):
                response = self.add_employee(**fields)
                self.assertIn(response.status_code, (400, 422), response.text)
        self.assertIn(self.client.post('/api/employees', json={'manager_id': 1}).status_code, (400, 422))
        with database.db() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM employees').fetchone()[0], 6)

    def test_add_employee_rejects_case_insensitive_duplicate_across_teams(self):
        response = self.add_employee()
        self.assertIn(response.status_code, (200, 201), response.text)
        self.assertEqual(self.add_employee(manager_id=4, full_name='Другая запись',
                                           email='VERA.LEBEDEVA@EXAMPLE.COM').status_code, 409)
        with database.db(write=True) as conn:
            conn.execute("UPDATE employees SET email='ANNA.Smirnova@company.local' WHERE id=2")
        self.assertEqual(self.add_employee(email='anna.smirnova@company.local').status_code, 409)
        with database.db() as conn:
            rows = conn.execute('SELECT full_name, manager_id FROM employees WHERE lower(email)=?',
                                ('vera.lebedeva@example.com',)).fetchall()
        self.assertEqual([tuple(row) for row in rows], [('Вера Лебедева', 1)])

    def test_reserve_approve_cancel_and_history(self):
        request = self.submit()
        self.assertEqual(request.status_code, 201)
        id_ = request.json()['id']
        self.assertEqual((self.usage()['pending'], self.usage()['available']), (5, 23))
        self.assertEqual(self.client.post(f'/api/vacations/{id_}/approve', json={'manager_id': 4}).status_code, 404)
        self.assertEqual(self.client.post(f'/api/vacations/{id_}/approve', json={'manager_id': 3}).status_code, 403)
        decision = self.client.post(f'/api/vacations/{id_}/approve', json={'manager_id': 1, 'comment': 'Даты подходят'})
        self.assertEqual(decision.status_code, 200)
        self.assertEqual((self.usage()['planned'], self.usage()['available']), (5, 23))
        self.assertEqual(self.client.post(f'/api/vacations/{id_}/approve', json={'manager_id': 1}).status_code, 409)
        self.assertEqual(self.client.post(f'/api/vacations/{id_}/cancel?employee_id=3').status_code, 404)
        self.assertEqual(self.client.post(f'/api/vacations/{id_}/cancel?employee_id=2').status_code, 200)
        self.assertEqual(self.client.post(f'/api/vacations/{id_}/cancel?employee_id=2').status_code, 409)
        self.assertEqual(self.usage()['available'], 28)
        page = self.client.get(f'/?person=2&item={id_}').text
        self.assertIn('Комментарий сотрудника', page)
        self.assertIn('Даты подходят', page)
        self.assertIn('Заявка отменена сотрудником', page)
        self.assertNotIn('Даты подходят', self.client.get(f'/?person=3&item={id_}').text)
        self.assertEqual(self.submit().status_code, 201)

    def test_overlap_team_filter_and_rejection(self):
        self.assertEqual(self.submit().status_code, 201)
        self.assertEqual(self.submit(offset=4).status_code, 409)
        self.assertEqual(self.submit(offset=5, days=1).status_code, 201)
        id_ = self.submit(3).json()['id']
        self.assertIn('1 совп.', self.client.get('/?mode=manager&person=1&view=calendar').text)
        self.assertNotIn('Олег Соколов:', self.client.get('/?mode=manager&person=4').text)
        self.assertEqual(self.client.post(f'/api/vacations/{id_}/reject', json={'manager_id': 1}).status_code, 200)
        self.assertEqual(self.usage(3)['available'], 28)
        self.assertNotIn('1 совп.', self.client.get('/?mode=manager&person=1&status=pending').text)

    def test_invalid_period_and_generated_days(self):
        response = self.client.post('/api/vacations', json={'employee_id': 2,
            'start_date': str(self.start), 'end_date': str(self.start - timedelta(days=1))})
        self.assertEqual(response.status_code, 400)
        with self.assertRaises(sqlite3.OperationalError), database.db(write=True) as conn:
            conn.execute('INSERT INTO vacation_requests(employee_id,start_date,end_date,days) VALUES (2,?,?,9)',
                         (str(self.start), str(self.start)))
        with database.db() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM vacation_requests').fetchone()[0], 0)

    def test_calendar_year_quota(self):
        request = {'employee_id': 2, 'start_date': f'{self.year}-12-30', 'end_date': f'{self.year + 1}-01-03'}
        self.assertEqual(self.submit(days=27).status_code, 201)
        self.assertEqual(self.client.post('/api/vacations', json=request).status_code, 400)
        request['start_date'] = f'{self.year}-12-31'
        self.assertEqual(self.client.post('/api/vacations', json=request).json()['days'], 4)
        self.assertEqual(self.usage()['available'], 0)
        upcoming = self.client.get(f'/api/reports/usage?year={self.year + 1}').json()['people'][0]
        self.assertEqual(upcoming['available'], 25)

    def test_closed_period_is_used_and_cannot_be_cancelled(self):
        with database.db(write=True) as conn:
            conn.execute("INSERT INTO vacation_requests(id,employee_id,start_date,end_date,status) VALUES (50,2,?,?,'approved')",
                         (str(self.today - timedelta(days=8)), str(self.today - timedelta(days=6))))
        before = self.today - timedelta(days=6)
        report = self.client.get(f'/api/reports/usage?year={before.year}').json()
        self.assertEqual(report['people'][0]['used'], sum(report['used_by_month']))
        self.assertGreater(report['people'][0]['used'], 0)
        self.assertIn('Завершена', self.client.get('/?person=2&status=completed&period=past').text)
        self.assertEqual(self.client.post('/api/vacations/50/cancel?employee_id=2').status_code, 409)

    def test_simultaneous_requests_do_not_overbook(self):
        with ThreadPoolExecutor(max_workers=2) as pool:
            results = list(pool.map(lambda offset: self.submit(offset=offset, days=16).status_code, (0, 17)))
        self.assertEqual(sorted(results), [201, 400])
        self.assertEqual(self.usage()['available'], 12)

    def test_migration_preserves_requests_and_creates_backup(self):
        with closing(sqlite3.connect(self.path)) as conn:
            conn.execute('ALTER TABLE employees ADD COLUMN vacation_balance INTEGER NOT NULL DEFAULT 28')
            conn.execute('ALTER TABLE vacation_requests DROP COLUMN days')
            conn.execute('ALTER TABLE vacation_requests ADD COLUMN days INTEGER NOT NULL DEFAULT 1 CHECK (days > 0)')
        self.assertEqual(self.submit().status_code, 201)
        database.initialize()
        self.assertEqual(self.usage()['pending'], 5)
        with database.db() as conn:
            self.assertEqual(conn.execute('SELECT days FROM vacation_requests').fetchone()[0], 5)
        backup = self.path.with_suffix('.pre-update.db')
        self.assertTrue(backup.is_file())
        with closing(sqlite3.connect(backup)) as conn:
            self.assertEqual(conn.execute('SELECT count(*) FROM vacation_requests').fetchone()[0], 1)
            self.assertIn('vacation_balance', [c[1] for c in conn.execute('PRAGMA table_info(employees)')])


if __name__ == '__main__':
    unittest.main()
