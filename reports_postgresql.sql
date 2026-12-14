-- 7 output documents / report queries required by the methodology.
-- 1. Employee balance (selection + calculation)
SELECT * FROM v_vacation_balances WHERE id = :employee_id;

-- 2. Current, future and past vacations (dynamic search)
SELECT r.*, e.full_name FROM vacation_requests r JOIN employees e ON e.id = r.employee_id
WHERE r.employee_id = :employee_id AND r.status IN ('pending', 'approved')
ORDER BY r.start_date;

-- 3. Manager's team requests (selection + sorting)
SELECT r.id, e.full_name, r.start_date, r.end_date, r.days, r.status, r.submitted_at
FROM vacation_requests r JOIN employees e ON e.id = r.employee_id
WHERE e.manager_id = :manager_id ORDER BY r.submitted_at DESC;

-- 4. Team overlap control (search + calculation)
SELECT * FROM v_team_calendar WHERE department_id = :department_id AND overlapping_requests > 0
ORDER BY start_date;

-- 5. Usage by department and year (grouping + aggregate functions)
SELECT d.name, COUNT(r.id) AS requests,
       COALESCE(SUM(r.days) FILTER (WHERE r.status = 'approved'), 0) AS approved_days
FROM departments d LEFT JOIN employees e ON e.department_id = d.id
LEFT JOIN vacation_requests r ON r.employee_id = e.id
 AND EXTRACT(YEAR FROM r.start_date) = :year
GROUP BY d.id, d.name ORDER BY approved_days DESC;

-- 6. Monthly usage chart data
SELECT date_trunc('month', start_date)::date AS month,
       SUM(days) FILTER (WHERE status = 'approved') AS used_days
FROM vacation_requests WHERE EXTRACT(YEAR FROM start_date) = :year
GROUP BY 1 ORDER BY 1;

-- 7. Audit/history of a request
SELECT a.changed_at, a.old_status, a.new_status, e.full_name, a.note
FROM vacation_audit a LEFT JOIN employees e ON e.id = a.changed_by
WHERE a.request_id = :request_id ORDER BY a.changed_at;
