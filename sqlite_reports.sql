-- SQLite. Bind named parameters for the report being run (ISO dates YYYY-MM-DD).

-- 1. Personal annual balance: :employee, :year_start, :year_end, :today.
WITH portions AS (
    SELECT status, end_date,
           CAST(julianday(min(end_date, :year_end)) - julianday(max(start_date, :year_start)) AS INTEGER) + 1 AS days
    FROM vacation_requests
    WHERE employee_id=:employee AND status IN ('pending','approved')
      AND start_date<=:year_end AND end_date>=:year_start
)
SELECT e.annual_limit,
       e.annual_limit - COALESCE(SUM(p.days),0) AS available,
       COALESCE(SUM(p.days) FILTER (WHERE p.status='pending'),0) AS reserved,
       COALESCE(SUM(p.days) FILTER (WHERE p.status='approved' AND p.end_date<:today),0) AS used
FROM employees e LEFT JOIN portions p ON 1=1 WHERE e.id=:employee GROUP BY e.id;

-- 2. Personal list by date of submission: :employee, :today.
SELECT id,start_date,end_date,days,submitted_at,status,
       CASE WHEN end_date<:today THEN 'past' WHEN start_date>:today THEN 'future' ELSE 'current' END AS period
FROM vacation_requests WHERE employee_id=:employee ORDER BY submitted_at DESC,id DESC;

-- 3. Incoming requests of the manager's direct reports: :manager.
SELECT r.id,e.full_name,r.start_date,r.end_date,r.days,r.submitted_at
FROM vacation_requests r JOIN employees e ON e.id=r.employee_id
WHERE e.manager_id=:manager AND e.is_active=1 AND r.status='pending' ORDER BY r.submitted_at DESC,r.id DESC;

-- 4. Team schedule and intersections: :manager.
SELECT r.id,e.full_name,r.start_date,r.end_date,
       (SELECT COUNT(*) FROM vacation_requests v JOIN employees c ON c.id=v.employee_id
        WHERE c.manager_id=e.manager_id AND c.is_active=1 AND c.id<>e.id
          AND v.status IN ('pending','approved') AND v.start_date<=r.end_date AND v.end_date>=r.start_date) AS overlaps
FROM vacation_requests r JOIN employees e ON e.id=r.employee_id
WHERE e.manager_id=:manager AND e.is_active=1 AND r.status IN ('pending','approved') ORDER BY r.start_date,r.id;

-- 5. Decision timeline: :request (the app checks access before running this query).
SELECT a.changed_at,a.old_status,a.new_status,e.full_name,a.note
FROM vacation_audit a LEFT JOIN employees e ON e.id=a.changed_by WHERE a.request_id=:request ORDER BY a.id;

-- 6. Used days per team member over a year: :manager, :year_start, :year_end, :today.
SELECT e.id,e.full_name,COALESCE(SUM(CAST(julianday(min(r.end_date,:year_end))
                                    - julianday(max(r.start_date,:year_start)) AS INTEGER)+1),0) AS used_days
FROM employees e LEFT JOIN vacation_requests r ON r.employee_id=e.id AND r.status='approved'
  AND r.end_date<:today AND r.start_date<=:year_end AND r.end_date>=:year_start
WHERE e.manager_id=:manager AND e.is_active=1 GROUP BY e.id ORDER BY e.full_name;

-- 7. Used days for one month of the chart: :manager, :month_start, :month_end, :today.
SELECT COALESCE(SUM(CAST(julianday(min(r.end_date,:month_end))
                         - julianday(max(r.start_date,:month_start)) AS INTEGER)+1),0) AS used_days
FROM vacation_requests r JOIN employees e ON e.id=r.employee_id
WHERE e.manager_id=:manager AND e.is_active=1 AND r.status='approved' AND r.end_date<:today
  AND r.start_date<=:month_end AND r.end_date>=:month_start;

-- Technical checks (static queries).
PRAGMA foreign_key_check;
SELECT name, tbl_name FROM sqlite_schema WHERE type='index' ORDER BY tbl_name,name;

-- DELETE is not a user operation. To remove one test record from a disposable database,
-- delete both the audit and request in a transaction without touching other employees.
-- BEGIN IMMEDIATE;
-- DELETE FROM vacation_audit WHERE request_id=:test_request;
-- DELETE FROM vacation_requests WHERE id=:test_request;
-- ROLLBACK;
