-- VacationPlan: PostgreSQL schema, constraints, triggers, reports.
CREATE EXTENSION IF NOT EXISTS btree_gist;

DROP VIEW IF EXISTS v_team_calendar CASCADE;
DROP VIEW IF EXISTS v_vacation_balances CASCADE;
DROP TABLE IF EXISTS vacation_audit, vacation_requests, employees, departments CASCADE;

CREATE TABLE departments (
    id BIGSERIAL PRIMARY KEY,
    name VARCHAR(120) NOT NULL UNIQUE
);

CREATE TABLE employees (
    id BIGSERIAL PRIMARY KEY,
    full_name VARCHAR(160) NOT NULL,
    email VARCHAR(255) NOT NULL UNIQUE,
    role VARCHAR(20) NOT NULL CHECK (role IN ('employee', 'manager', 'admin')),
    department_id BIGINT NOT NULL REFERENCES departments(id),
    manager_id BIGINT REFERENCES employees(id),
    annual_limit INTEGER NOT NULL DEFAULT 28 CHECK (annual_limit > 0),
    vacation_balance INTEGER NOT NULL DEFAULT 28 CHECK (vacation_balance >= 0),
    is_active BOOLEAN NOT NULL DEFAULT TRUE,
    CHECK (manager_id IS NULL OR manager_id <> id)
);

CREATE TABLE vacation_requests (
    id BIGSERIAL PRIMARY KEY,
    employee_id BIGINT NOT NULL REFERENCES employees(id),
    start_date DATE NOT NULL,
    end_date DATE NOT NULL,
    days INTEGER GENERATED ALWAYS AS ((end_date - start_date) + 1) STORED,
    status VARCHAR(20) NOT NULL DEFAULT 'pending' CHECK (status IN ('pending', 'approved', 'rejected', 'cancelled')),
    submitted_at TIMESTAMPTZ NOT NULL DEFAULT now(),
    decided_at TIMESTAMPTZ,
    decided_by BIGINT REFERENCES employees(id),
    comment TEXT,
    period DATERANGE GENERATED ALWAYS AS (daterange(start_date, end_date + 1, '[)')) STORED,
    CHECK (end_date >= start_date),
    CHECK (days > 0),
    CHECK ((status IN ('pending', 'approved') AND decided_at IS NULL AND decided_by IS NULL)
        OR (status IN ('rejected', 'cancelled') OR decided_at IS NOT NULL))
);

CREATE TABLE vacation_audit (
    id BIGSERIAL PRIMARY KEY,
    request_id BIGINT NOT NULL REFERENCES vacation_requests(id),
    old_status VARCHAR(20),
    new_status VARCHAR(20) NOT NULL,
    changed_by BIGINT REFERENCES employees(id),
    changed_at TIMESTAMPTZ NOT NULL DEFAULT now(),
    note TEXT
);

CREATE INDEX idx_employees_department ON employees(department_id);
CREATE INDEX idx_requests_employee_dates ON vacation_requests(employee_id, start_date, end_date);
CREATE INDEX idx_requests_status_dates ON vacation_requests(status, start_date, end_date);
CREATE INDEX idx_requests_period_gist ON vacation_requests USING gist(period);
CREATE UNIQUE INDEX uq_employee_active_period
    ON vacation_requests USING gist (employee_id WITH =, period WITH &&)
    WHERE status IN ('pending', 'approved');

CREATE OR REPLACE FUNCTION check_vacation_balance() RETURNS trigger LANGUAGE plpgsql AS $$
DECLARE
    available INTEGER;
BEGIN
    IF NEW.status IN ('pending', 'approved') AND (TG_OP = 'INSERT' OR OLD.status NOT IN ('pending', 'approved')) THEN
        SELECT vacation_balance INTO available FROM employees WHERE id = NEW.employee_id FOR UPDATE;
        IF available < NEW.days THEN
            RAISE EXCEPTION 'Недостаточно дней отпуска: доступно %, запрошено %', available, NEW.days USING ERRCODE = 'check_violation';
        END IF;
        UPDATE employees SET vacation_balance = vacation_balance - NEW.days WHERE id = NEW.employee_id;
    ELSIF OLD.status IN ('pending', 'approved') AND NEW.status IN ('rejected', 'cancelled') THEN
        UPDATE employees SET vacation_balance = vacation_balance + OLD.days WHERE id = OLD.employee_id;
    ELSIF OLD.status = 'pending' AND NEW.status = 'approved' THEN
        NULL; -- pending already reserved the days
    END IF;
    RETURN NEW;
END;
$$;

CREATE OR REPLACE FUNCTION audit_vacation_status() RETURNS trigger LANGUAGE plpgsql AS $$
BEGIN
    IF TG_OP = 'INSERT' THEN
        INSERT INTO vacation_audit(request_id, new_status, note) VALUES (NEW.id, NEW.status, 'Создание заявки');
    ELSIF OLD.status IS DISTINCT FROM NEW.status THEN
        INSERT INTO vacation_audit(request_id, old_status, new_status, changed_by, note)
        VALUES (NEW.id, OLD.status, NEW.status, NEW.decided_by, 'Изменение статуса');
    END IF;
    RETURN NEW;
END;
$$;

CREATE TRIGGER trg_balance BEFORE INSERT OR UPDATE OF status ON vacation_requests
FOR EACH ROW EXECUTE FUNCTION check_vacation_balance();
CREATE TRIGGER trg_audit AFTER INSERT OR UPDATE OF status ON vacation_requests
FOR EACH ROW EXECUTE FUNCTION audit_vacation_status();

CREATE VIEW v_vacation_balances AS
SELECT e.id, e.full_name, e.email, d.name AS department, e.annual_limit, e.vacation_balance,
       e.annual_limit - e.vacation_balance AS reserved_or_used_days
FROM employees e JOIN departments d ON d.id = e.department_id WHERE e.is_active;

CREATE VIEW v_team_calendar AS
SELECT r.id, r.employee_id, e.full_name, e.department_id, d.name AS department,
       r.start_date, r.end_date, r.days, r.status,
       COUNT(other.id) FILTER (WHERE other.id IS NOT NULL) AS overlapping_requests
FROM vacation_requests r
JOIN employees e ON e.id = r.employee_id
JOIN departments d ON d.id = e.department_id
LEFT JOIN vacation_requests other ON other.id <> r.id
  AND other.status IN ('pending', 'approved')
  AND other.period && r.period
  AND other.employee_id <> r.employee_id
  AND (SELECT department_id FROM employees WHERE id = other.employee_id) = e.department_id
WHERE r.status IN ('pending', 'approved')
GROUP BY r.id, e.full_name, e.department_id, d.name;

-- Seed data
INSERT INTO departments(name) VALUES ('Разработка'), ('Продажи'), ('HR');
INSERT INTO employees(full_name, email, role, department_id, annual_limit, vacation_balance)
VALUES ('Иван Петров', 'ivan.petrov@company.local', 'manager', 1, 28, 28),
       ('Анна Смирнова', 'anna.smirnova@company.local', 'employee', 1, 28, 28),
       ('Олег Соколов', 'oleg.sokolov@company.local', 'employee', 1, 28, 28),
       ('Мария Волкова', 'maria.volkova@company.local', 'manager', 2, 28, 28),
       ('Елена Кузнецова', 'elena.kuznetsova@company.local', 'employee', 2, 28, 28),
       ('Наталья Орлова', 'natalia.orlova@company.local', 'admin', 3, 28, 28);
UPDATE employees SET manager_id = 1 WHERE email IN ('anna.smirnova@company.local', 'oleg.sokolov@company.local');
UPDATE employees SET manager_id = 4 WHERE email = 'elena.kuznetsova@company.local';
