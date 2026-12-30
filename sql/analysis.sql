-- SQLite. Import original CSV as raw first. Preserve whitespace.
DROP VIEW IF EXISTS audit;
DROP VIEW IF EXISTS staged;
DROP TABLE IF EXISTS departments;
CREATE TABLE departments (name TEXT PRIMARY KEY);
INSERT INTO departments VALUES ('IT'),('Sales'),('Operations'),('Finance'),('HR');

CREATE VIEW staged AS
WITH normalized AS (
 SELECT *, trim(EmployeeID) AS id,
 CASE WHEN trim(Department)='Ops' THEN 'Operations' ELSE trim(Department) END AS clean_dep
 FROM raw
)
SELECT *, count(*) OVER (PARTITION BY id) AS copies FROM normalized;

CREATE VIEW audit AS
WITH checks AS (
 SELECT s.*, a.name IS NULL AS bad_dep, b.name IS NULL AS still_bad,
 (coalesce(id,'')='' OR copies>1 OR coalesce(trim(Email),'')=''
 OR coalesce(trim(Phone),'')='' OR coalesce(trim(DateOfBirth),'')='') AS other
 FROM staged s
 LEFT JOIN departments a ON s.Department=a.name
 LEFT JOIN departments b ON s.clean_dep=b.name
)
SELECT *, (bad_dep OR other) AS before_error, (still_bad OR other) AS after_error FROM checks;

SELECT count(*) AS source_rows, count(nullif(id,''))-count(DISTINCT nullif(id,'')) AS extra,
 sum(before_error) AS affected_before, sum(after_error) AS review,
 sum(1-after_error) AS accepted,
 sum(after_error=0 AND EmploymentStatus='Active') AS active
 FROM audit;

SELECT clean_dep, count(*) AS active_people FROM audit
 WHERE after_error=0 AND EmploymentStatus='Active'
 GROUP BY clean_dep ORDER BY active_people DESC;

SELECT id, count(*) AS occurrences FROM staged WHERE copies>1 GROUP BY id;
