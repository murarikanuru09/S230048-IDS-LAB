# Company Database Analysis with NumPy and Pandas  (script version of the notebook)

# # Company Database Analysis with NumPy and Pandas
# **Student:** Kanuru Murari · **ID:** S230048 · **Dataset:** `Company_Database_10_Tuples_40_Queries.xlsx`
#
# ## What this notebook does
# The workbook is the classic **Company database** (5 tables, 10 employees) with **40 SQL queries**. I use it as given, because it is consistent and reliable (I prove this in Part 1). In this notebook I:
#
# 1. **Load and inspect** all five tables.
# 2. **Clean and validate** the data (text, data types, duplicates, missing values, outliers, foreign keys).
# 3. **Re-run all 40 SQL queries using pandas and NumPy** instead of SQL.
# 4. **Check my results** against the expected answers already stored in the `Outputs` sheet.
# 5. Do some **extra analysis** (statistics, derived columns, charts) and **export** everything to Excel.
#
# Every code cell has an **explanation under it** in plain words.
#
# > **How to run:** put this notebook in the same folder as the `.xlsx` file and use *Run All*. Needs `pandas`, `numpy`, `matplotlib`, `openpyxl`.

# ## Part 0. Setup and loading the data

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

try:
    from IPython.display import display
except ImportError:          # when run as a plain .py script
    display = print

pd.set_option('display.width', 200)
pd.set_option('display.max_columns', 30)

DATA_FILE = 'Company_Database_10_Tuples_40_Queries.xlsx'

# dtype=str: read EVERYTHING as text first, so that we can show the cleaning steps ourselves
sheets = pd.read_excel(DATA_FILE, sheet_name=None, dtype=str)
print('Sheets found:', list(sheets))

# **Explanation.** `read_excel(sheet_name=None)` loads every sheet into a dictionary of DataFrames. I use `dtype=str` so that pandas does not guess the types for me. That way the cleaning (converting text to numbers and dates) is done on purpose, step by step, and nothing is hidden. The workbook has 5 data tables (`EMPLOYEE`, `DEPARTMENT`, `PROJECT`, `DEPENDENT`, `WORKSON`) plus the `40_Queries` and `Outputs` sheets.

# ## Part 1. Data inspection and cleaning

tables = {n: sheets[n] for n in ['EMPLOYEE', 'DEPARTMENT', 'PROJECT', 'DEPENDENT', 'WORKSON']}

for name, df in tables.items():
    missing = df.isna().sum()
    print(f'{name:<11} {df.shape[0]:>2} rows x {df.shape[1]:>2} cols | '
          f'missing: {missing[missing > 0].to_dict()} | duplicate rows: {df.duplicated().sum()}')

display(tables['EMPLOYEE'])
tables['EMPLOYEE'].info()

# **Explanation.** First look at the raw data: the number of rows and columns, missing values and duplicate rows for each table. Only `sssn` (the supervisor) has missing values, and that is **expected**: managers have no supervisor, so `NULL` is meaningful here and must not be filled in. `info()` shows that every column is still text (`object`), which is why the next step converts types.

def clean_employee(df):
    """Reusable cleaning pipeline for the EMPLOYEE table."""
    df = df.copy()
    # 1. trim spaces from every text column (NaN stays NaN)
    for c in df.select_dtypes(include='object').columns:
        df[c] = df[c].str.strip()
    # 2. standard text format
    df['Fname'], df['Lname'] = df.Fname.str.title(), df.Lname.str.title()
    df['Gender'] = df.Gender.str.upper()
    df['ssn'], df['sssn'] = df.ssn.str.upper(), df.sssn.str.upper()
    df['address'], df['designation'] = df.address.str.title(), df.designation.str.title()
    # 3. correct data types (bad values become NaN / NaT instead of crashing)
    df['Age'] = pd.to_numeric(df.Age, errors='coerce')
    df['salary'] = pd.to_numeric(df.salary, errors='coerce')
    df['Dnum'] = pd.to_numeric(df.Dnum, errors='coerce').astype(int)
    df['starting_date'] = pd.to_datetime(df.starting_date, errors='coerce')
    df['phoneno'] = df.phoneno.str.replace(r'\D', '', regex=True)       # keep digits only
    # 4. remove duplicates (whole rows, then repeated ssn)
    df = df.drop_duplicates().drop_duplicates(subset='ssn', keep='first')
    # 5. fill missing numbers: salary -> median of the department, Age -> overall median
    df['salary'] = df.groupby('Dnum').salary.transform(lambda s: s.fillna(s.median()))
    df['Age'] = df.Age.fillna(df.Age.median()).round().astype(int)
    return df.reset_index(drop=True)

def clean_simple(df, int_cols=(), upper_cols=(), lower_cols=(), title_cols=()):
    """Cleaning for the smaller tables."""
    df = df.copy()
    for c in df.select_dtypes(include='object').columns:
        df[c] = df[c].str.strip()
    for c in upper_cols: df[c] = df[c].str.upper()
    for c in lower_cols: df[c] = df[c].str.lower()
    for c in title_cols: df[c] = df[c].str.title()
    for c in int_cols:   df[c] = pd.to_numeric(df[c], errors='coerce').astype(int)
    return df.drop_duplicates().reset_index(drop=True)

employee   = clean_employee(tables['EMPLOYEE'])
department = clean_simple(tables['DEPARTMENT'], int_cols=['Dnum'], lower_cols=['Dname'], upper_cols=['manager_ssn'])
project    = clean_simple(tables['PROJECT'], int_cols=['Pid', 'Dnum'], title_cols=['Plocation'])
dependent  = clean_simple(tables['DEPENDENT'], int_cols=['dep_id'], upper_cols=['essn'], title_cols=['Dep_name'])
workson    = clean_simple(tables['WORKSON'], int_cols=['wPid', 'hours'], upper_cols=['wssn'])

print(employee.dtypes, '\n')
display(employee.head(3))

# **Explanation.** I wrote the cleaning as a **function**, so the same steps can be reused on any new data. It does five things: (1) trims spaces, (2) fixes text case (names in Title Case, gender and IDs in UPPER case), (3) converts types: numbers to numbers, `starting_date` to a real `datetime64`, phone numbers kept as text digits (we never calculate with a phone number), (4) drops duplicate rows and repeated `ssn` values, and (5) fills missing numbers using the median (department median for salary). Department names are left in lower case because the original database stores them that way. `errors='coerce'` turns bad values into `NaN` instead of stopping the program.

# Proof that the cleaning function works: make a deliberately DIRTY copy and clean it
dirty = tables['EMPLOYEE'].copy()
dirty.loc[2, 'Fname'] = '  priya '          # extra spaces + wrong case
dirty.loc[2, 'Lname'] = 'REDDY'
dirty.loc[2, 'Gender'] = 'f'
dirty.loc[5, 'salary'] = None                # missing salary
dirty.loc[6, 'Age'] = 'thirty'               # text instead of number
dirty = pd.concat([dirty, dirty.iloc[[0]]], ignore_index=True)   # exact duplicate row

print('DIRTY rows:', len(dirty))
display(dirty.loc[[2, 5, 6, 10], ['Fname', 'Lname', 'Gender', 'Age', 'salary']])

fixed = clean_employee(dirty)
print('CLEANED rows:', len(fixed))
display(fixed.loc[[2, 5, 6], ['Fname', 'Lname', 'Gender', 'Age', 'salary']])

# **Explanation.** The real data is already tidy, so to *show* that the cleaning works I created a dirty copy with typical problems: extra spaces, wrong letter case, a missing salary, text inside a number column and a duplicate row. After `clean_employee()`: the name and gender are fixed, the duplicate row is gone (11 → 10 rows), the missing salary is filled with the median of that department, and `'thirty'` became a missing number that was filled with the median age.

REF_DATE = pd.Timestamp('2026-11-29')      # fixed date so results are reproducible

checks = {}
# --- value checks (NumPy boolean arrays) ---
age, sal = employee.Age.to_numpy(), employee.salary.to_numpy()
checks['duplicate ssn']                  = int(employee.ssn.duplicated().sum())
checks['missing Age / salary / date']    = int(employee[['Age', 'salary', 'starting_date']].isna().sum().sum())
checks['Age outside 18-65']              = int(np.sum((age < 18) | (age > 65)))
checks['salary <= 0']                    = int(np.sum(sal <= 0))
checks['phone not exactly 10 digits']    = int((~employee.phoneno.str.fullmatch(r'\d{10}')).sum())
checks['Gender not M/F']                 = int((~employee.Gender.isin(['M', 'F'])).sum())
checks['starting_date in the future']    = int((employee.starting_date > REF_DATE).sum())
age_at_joining = age - (REF_DATE - employee.starting_date).dt.days.to_numpy() / 365.25
checks['joined before age 18']           = int(np.sum(age_at_joining < 18))
# --- referential integrity (foreign keys) ---
checks['employee.Dnum not in department']   = int((~employee.Dnum.isin(department.Dnum)).sum())
checks['employee.sssn not an employee']     = int((employee.sssn.notna() & ~employee.sssn.isin(employee.ssn)).sum())
checks['department.manager_ssn not found']  = int((~department.manager_ssn.isin(employee.ssn)).sum())
checks['project.Dnum not in department']    = int((~project.Dnum.isin(department.Dnum)).sum())
checks['dependent.essn not an employee']    = int((~dependent.essn.isin(employee.ssn)).sum())
checks['workson.wssn not an employee']      = int((~workson.wssn.isin(employee.ssn)).sum())
checks['workson.wPid not in project']       = int((~workson.wPid.isin(project.Pid)).sum())

report = pd.Series(checks, name='problems found').to_frame()
display(report)
print('TOTAL problems:', report['problems found'].sum())

# **Explanation.** This is the **validation report**. Each line counts rows that break a rule: duplicate IDs, missing values, impossible ages or salaries, bad phone numbers, dates in the future, and *foreign-key* checks (every `Dnum`, supervisor, manager, dependent and project reference must point to a row that really exists). I used NumPy boolean arrays (`np.sum((age < 18) | (age > 65))`) for the numeric rules. **Every check returns 0**, which proves the Company data is reliable, so I did not need to replace it with another dataset.

# Outlier check on salary: IQR rule using NumPy percentiles + z-scores
q1, q3 = np.percentile(employee.salary, [25, 75])
iqr = q3 - q1
low, high = q1 - 1.5 * iqr, q3 + 1.5 * iqr
z = (employee.salary - employee.salary.mean()) / employee.salary.std(ddof=0)

print(f'Q1={q1:,.0f}  Q3={q3:,.0f}  IQR={iqr:,.0f}  -> normal range {low:,.0f} to {high:,.0f}')
print('IQR outliers:', int(((employee.salary < low) | (employee.salary > high)).sum()))
print('Largest |z-score|:', round(float(z.abs().max()), 2), '(values above 3 would be suspicious)')

# **Explanation.** An *outlier* is a value far away from the rest. I used two standard tests: the **IQR rule** (anything below Q1 − 1.5×IQR or above Q3 + 1.5×IQR) and the **z-score** (how many standard deviations from the mean). Neither finds an outlier, so all salaries are plausible. Note: this table already contains the +15% raise for the research department, which I explain next.

# The EMPLOYEE sheet is the state AFTER Query 10 (research salaries +15%).
# The Outputs sheet shows the ORIGINAL salaries for queries 1-9, so I rebuild the starting state first.
employee_start = employee.copy()
m101 = employee_start.Dnum.eq(101)
employee_start.loc[m101, 'salary'] = np.rint(employee_start.loc[m101, 'salary'] / 1.15)

display(pd.DataFrame({'Fname': employee.Fname, 'salary in sheet (after Q10)': employee.salary,
                      'salary before Q10': employee_start.salary})[m101])

# **Explanation.** Query 10 is an `UPDATE` that raises salaries in department 101 by 15%. The `EMPLOYEE` sheet already holds the *updated* salaries (John 109,250), while the `Outputs` sheet shows the *old* ones (John 95,000) for queries 1 to 9. To run the queries **in the same order as SQL**, I first reverse the raise (divide by 1.15) to get the original table. Running Query 10 later will bring the salaries back, which is a good test of the update logic.

# ## Part 2. The 40 SQL queries in pandas and NumPy
# **Translation guide (SQL → pandas):**
# `WHERE` → boolean mask / `.query()` · `JOIN` → `.merge()` · `GROUP BY` → `.groupby()` · `COUNT/SUM/AVG` → `.size()/.sum()/.mean()` · `DISTINCT` → `.drop_duplicates()` · `ORDER BY` → `.sort_values()` · `LIKE` → `.str.contains()` · `IN` / `EXISTS` → `.isin()` · `IS NULL` → `.isna()` · `UPDATE` → `.loc[mask, col] = value`

employee = employee_start.copy()            # the 'live' table that Q10 and Q35 will modify
results = {}                                # every query result is stored here for checking and export

def run(n, df):
    """Store a query result (dates as text, clean index) and return it."""
    out = df.copy()
    for c in out.select_dtypes(include='datetime').columns:
        out[c] = out[c].dt.strftime('%Y-%m-%d')
    results[n] = out.reset_index(drop=True)
    return results[n]

print('Starting employee table has', len(employee), 'rows')

# **Explanation.** `employee` is now the "live" database table, exactly as at the start of the SQL session. `results` is a dictionary where I save the answer of each query. The helper `run()` formats dates as text and resets the row numbers, so every result can be compared with the `Outputs` sheet and exported later.

# ### Query 1. Employee details: first name John and last name Abraham.

# SQL: SELECT * FROM employee WHERE Fname='John' AND Lname='Abraham';
display(run(1, employee[(employee.Fname == 'John') & (employee.Lname == 'Abraham')]))

# **Explanation.** A *boolean mask*: each condition gives True/False per row. `&` is SQL `AND`, and each condition needs its own brackets.

# ### Query 2. Employees in the research department.

# SQL: SELECT E.*, D.Dname FROM employee E JOIN department D ON E.Dnum=D.Dnum WHERE D.Dname='research';
display(run(2, employee.merge(department[['Dnum', 'Dname']], on='Dnum').query("Dname == 'research'")))

# **Explanation.** `merge()` is SQL `JOIN`: it matches rows with the same `Dnum`. `.query()` then keeps only the research rows.

# ### Query 3. Every Hyderabad project with its department and manager.

# SQL: SELECT P.Pid,P.Pname,D.Dname,E.Fname,E.Lname,P.Plocation FROM employee E JOIN department D ON D.manager_ssn=E.ssn JOIN project P ON P.Dnum=D.Dnum WHERE P.Plocation='Hyderabad';
q = (department.merge(employee[['ssn', 'Fname', 'Lname']], left_on='manager_ssn', right_on='ssn')
      .merge(project, on='Dnum'))
q = q[q.Plocation == 'Hyderabad'][['Pid', 'Pname', 'Dname', 'Fname', 'Lname', 'Plocation']]
display(run(3, q.sort_values('Pid')))

# **Explanation.** A **three-table join**: department → its manager (an employee, matched with `manager_ssn = ssn`) → its projects (matched with `Dnum`). Then I filter on location.

# ### Query 4. Each employee's immediate supervisor.

# SQL: SELECT A.Fname AS supervisor_Fname, A.Lname AS supervisor_Lname, B.Fname AS emp_Fname, B.Lname AS emp_Lname FROM employee A JOIN employee B ON A.ssn=B.sssn;
sup = employee[['ssn', 'Fname', 'Lname']].rename(columns={'Fname': 'supervisor_Fname', 'Lname': 'supervisor_Lname'})
emp = employee[['sssn', 'Fname', 'Lname']].rename(columns={'Fname': 'emp_Fname', 'Lname': 'emp_Lname'})
display(run(4, sup.merge(emp, left_on='ssn', right_on='sssn')[['supervisor_Fname', 'supervisor_Lname', 'emp_Fname', 'emp_Lname']]))

# **Explanation.** A **self-join**: the same table is used twice, once as the supervisor and once as the employee. Managers have no supervisor, so they do not appear as employees in an inner join.

# ### Query 5. Distinct salaries.

# SQL: SELECT DISTINCT salary FROM employee;
display(run(5, employee[['salary']].drop_duplicates()))

# **Explanation.** `drop_duplicates()` is `DISTINCT`. All 10 employees have different salaries at this point.

# ### Query 6. Employee details with distinct salary.

# SQL: SELECT * FROM employee GROUP BY salary;
display(run(6, employee.drop_duplicates(subset='salary').sort_values('salary')))

# **Explanation.** `GROUP BY salary` without any aggregate keeps one row for each salary value. That is `drop_duplicates(subset='salary')`. MySQL also sorts by the group column, so I sort by salary.

# ### Query 7. Projects involving an employee whose last name is Abraham.

# SQL: SELECT w.wPid,p.Pname,e.Fname,e.Lname,e.ssn FROM employee e JOIN workson w ON w.wssn=e.ssn JOIN project p ON w.wPid=p.Pid WHERE e.Lname='Abraham';
q = (employee.merge(workson, left_on='ssn', right_on='wssn')
             .merge(project, left_on='wPid', right_on='Pid'))
display(run(7, q[q.Lname == 'Abraham'][['wPid', 'Pname', 'Fname', 'Lname', 'ssn']]))

# **Explanation.** Join employee → workson (who works on what) → project (project names), then filter by last name.

# ### Query 8. Last name contains 'krishna' and first name starts with 'd'.

# SQL: SELECT * FROM employee WHERE Lname LIKE '%krishna%' AND Fname LIKE 'd%';
display(run(8, employee[employee.Lname.str.contains('krishna', case=False) & employee.Fname.str.lower().str.startswith('d')]))

# **Explanation.** `str.contains()` is `LIKE '%...%'` and `str.startswith()` is `LIKE '...%'`. SQL `LIKE` ignores upper/lower case, so I ignore case too. Only David Krishna matches (Daniel Abraham fails the last-name test).

# ### Query 9. Dnum 102 employees with salary between 80000 and 100000.

# SQL: SELECT Fname,Lname,salary FROM employee WHERE Dnum=102 AND salary BETWEEN 80000 AND 100000;
display(run(9, employee.loc[(employee.Dnum == 102) & employee.salary.between(80000, 100000), ['Fname', 'Lname', 'salary']]))

# **Explanation.** `between()` includes both ends, the same as SQL `BETWEEN`. `.loc[rows, columns]` selects the rows and columns in one step.

# ### Query 10. Increase the salaries of research employees by 15%

# SQL: UPDATE employee SET salary = salary + (salary * 0.15) WHERE Dnum = 101;
mask = employee.Dnum.eq(101)
affected = int(mask.sum())
employee.loc[mask, 'salary'] = (employee.loc[mask, 'salary'] * 1.15).round(2)

display(run(10, pd.DataFrame({'Affected rows': [affected], 'Action': ['Research department salaries increased by 15%.']})))
display(employee.loc[mask, ['Fname', 'Lname', 'Dnum', 'salary']])

# **Explanation.** An `UPDATE` becomes an assignment with a boolean mask: `.loc[mask, 'salary'] = new_value`. `mask.sum()` counts the changed rows, like SQL's *affected rows* (3: John, Sneha and Suresh). The salaries are back to the values stored in the sheet (109,250 / 51,750 / 126,500). **From this point on, all queries use the updated table**, exactly like in the SQL session.

# ### Query 11. Name, address and department of all employees, ordered by department.

# SQL: SELECT Fname,Lname,address,Dname FROM employee JOIN department ON employee.Dnum=department.Dnum ORDER BY Dname;
display(run(11, employee.merge(department, on='Dnum')[['Fname', 'Lname', 'address', 'Dname']].sort_values('Dname', kind='stable')))

# **Explanation.** Join to get the department name, then `sort_values('Dname')`. A *stable* sort keeps the original order of employees inside each department.

# ### Query 12. *(not in the source PDF)*

results[12] = None
print('Query 12 is not present in the PDF (the numbering skips it), so there is nothing to run.')

# **Explanation.** The `40_Queries` sheet itself says that numbers 12 and 34 are missing from the original PDF, so there are really **38 queries** to run.

# ### Query 13. Employees having dependents.

# SQL: SELECT E.* FROM employee E JOIN dependent d ON d.essn=E.ssn GROUP BY E.ssn;
display(run(13, employee[employee.ssn.isin(dependent.essn)]))

# **Explanation.** `isin()` checks if each employee's `ssn` appears in the dependents' `essn` column. This avoids duplicates, like `GROUP BY E.ssn` in the SQL.

# ### Query 14. Dependent and employee name for employees who are managers.

# SQL: SELECT Fname,Lname,ssn,Dep_name FROM employee e JOIN dependent d ON d.essn=e.ssn JOIN department dep ON dep.manager_ssn=e.ssn;
q = (employee.merge(dependent, left_on='ssn', right_on='essn')
             .merge(department, left_on='ssn', right_on='manager_ssn'))
display(run(14, q[['Fname', 'Lname', 'ssn', 'Dep_name']]))

# **Explanation.** Joining with `department` on `manager_ssn` keeps only managers. There is one row per dependent, so David Krishna appears twice (Anu and Kiran).

# ### Query 15. Employees working on projects 111, 114 or 116.

# SQL: SELECT E.*, w.wPid FROM employee E JOIN workson w ON w.wssn=E.ssn WHERE w.wPid IN (111,114,116);
q = employee.merge(workson, left_on='ssn', right_on='wssn').query('wPid in [111, 114, 116]')
display(run(15, q[employee.columns.tolist() + ['wPid']]))

# **Explanation.** `in [...]` inside `.query()` is SQL `IN (...)`. The result has one row for each (employee, project) pair.

# ### Query 16. Managers having at least one dependent.

# SQL: SELECT E.* FROM employee E JOIN department D ON D.manager_ssn=E.ssn JOIN dependent dep ON dep.essn=E.ssn GROUP BY E.ssn HAVING COUNT(dep.essn)>=1;
dep_count = dependent.groupby('essn').size()
is_manager = employee.ssn.isin(department.manager_ssn)
has_dep = employee.ssn.map(dep_count).fillna(0) >= 1
display(run(16, employee[is_manager & has_dep]))

# **Explanation.** `groupby('essn').size()` counts dependents for each employee (this is `COUNT` with `HAVING`). I map that count onto employees, then combine two masks: *is a manager* AND *has at least one dependent*.

# ### Query 17. Employees having dependents using EXISTS.

# SQL: SELECT E.* FROM employee E WHERE EXISTS (SELECT 1 FROM dependent d WHERE d.essn=E.ssn);
display(run(17, employee[employee.ssn.isin(dependent.essn)]))

# **Explanation.** SQL's `EXISTS` subquery is the same idea as `isin()` in pandas, so the answer is identical to Query 13.

# ### Query 18. Department name and employee count.

# SQL: SELECT D.Dname, COUNT(E.ssn) AS no_of_employees FROM employee E JOIN department D ON E.Dnum=D.Dnum GROUP BY D.Dname;
display(run(18, employee.merge(department, on='Dnum').groupby('Dname').size().reset_index(name='no_of_employees')))

# **Explanation.** `groupby('Dname').size()` is `COUNT(*) ... GROUP BY Dname`. `reset_index(name=...)` turns the result back into a normal table with a named column.

# ### Query 19. Each employee with the number of dependents.

# SQL: SELECT E.Fname,E.Lname,E.ssn,COUNT(d.dep_id) AS no_of_dependents FROM employee E LEFT JOIN dependent d ON d.essn=E.ssn GROUP BY E.ssn;
cnt = dependent.groupby('essn').size().rename('no_of_dependents')
display(run(19, employee[['Fname', 'Lname', 'ssn']].merge(cnt, left_on='ssn', right_index=True, how='left').fillna({'no_of_dependents': 0}).astype({'no_of_dependents': int})))

# **Explanation.** A **LEFT JOIN** (`how='left'`) keeps employees even if they have no dependents. Those get `NaN`, so I fill them with 0 and convert back to integers.

# ### Query 20. Employees earning more than the maximum salary of department 103.

# SQL: SELECT * FROM employee WHERE salary > (SELECT MAX(salary) FROM employee WHERE Dnum=103);
max_103 = employee.loc[employee.Dnum == 103, 'salary'].max()
display(run(20, employee[employee.salary > max_103]))

# **Explanation.** A *subquery* becomes two steps: first compute the single value (max salary of dept 103 = 60000), then compare the whole salary column with it.

# ### Query 21. Employees whose supervisor is NULL.

# SQL: SELECT * FROM employee WHERE sssn IS NULL;
display(run(21, employee[employee.sssn.isna()]))

# **Explanation.** `isna()` is `IS NULL`. Never write `== None` or `== np.nan`; they do not work for missing values.

# ### Query 22. Computer science employees whose last name contains 'in'.

# SQL: SELECT E.* FROM employee E JOIN department D ON D.Dnum=E.Dnum WHERE D.Dname='computer science' AND E.Lname LIKE '%in%';
q = employee.merge(department[['Dnum', 'Dname']], on='Dnum')
display(run(22, q[(q.Dname == 'computer science') & q.Lname.str.contains('in', case=False)][employee.columns]))

# **Explanation.** Join for the department name, filter on it and on the text pattern, then keep only the original employee columns. Only Divya Martin matches.

# ### Query 23. Managers who have dependents (multiple EXISTS).

# SQL: SELECT Fname,Lname,ssn FROM employee E WHERE EXISTS(SELECT 1 FROM department D WHERE D.manager_ssn=E.ssn) AND EXISTS(SELECT 1 FROM dependent d WHERE d.essn=E.ssn);
display(run(23, employee[employee.ssn.isin(department.manager_ssn) & employee.ssn.isin(dependent.essn)][['Fname', 'Lname', 'ssn']]))

# **Explanation.** Two `EXISTS` conditions become two `isin()` masks joined with `&`.

# ### Query 24. Each employee's total hours on projects.

# SQL: SELECT E.Fname,E.Lname,E.ssn,SUM(W.hours) AS no_of_hours_spent FROM employee E JOIN workson W ON E.ssn=W.wssn GROUP BY W.wssn;
hours = workson.groupby('wssn', as_index=False).hours.sum().rename(columns={'wssn': 'ssn', 'hours': 'no_of_hours_spent'})
display(run(24, employee[['Fname', 'Lname', 'ssn']].merge(hours, on='ssn')))

# **Explanation.** Sum the hours per employee first, then join the names. Suresh and Lakshmi do not appear because they have no row in `WORKSON` (an inner join drops them).

# ### Query 25. Number of supervisors.

# SQL: SELECT COUNT(DISTINCT sssn) AS no_of_supervisors FROM employee WHERE sssn IS NOT NULL;
display(run(25, pd.DataFrame({'no_of_supervisors': [employee.sssn.dropna().nunique()]})))

# **Explanation.** `dropna()` removes the NULLs and `nunique()` counts distinct values: `COUNT(DISTINCT ...)`. The 4 supervisors are the 4 department managers.

# ### Query 26. Total male and female employees.

# SQL: SELECT Gender, COUNT(ssn) FROM employee GROUP BY Gender;
display(run(26, employee.groupby('Gender').ssn.count().reset_index(name='COUNT(ssn)')))

# **Explanation.** Group by gender and count employees in each group.

# ### Query 27. Employees earning more than the company average.

# SQL: SELECT * FROM employee WHERE salary > (SELECT AVG(salary) FROM employee);
display(run(27, employee[employee.salary > employee.salary.mean()]))

# **Explanation.** Compare each salary with the column's own mean. The average is 68,250 after the raise.

# ### Query 28. Employees who do not have supervisors.

# SQL: SELECT * FROM employee WHERE sssn IS NULL;
display(run(28, employee[employee.sssn.isna()]))

# **Explanation.** The same logic as Query 21: the four managers have no supervisor.

# ### Query 29. First name in uppercase and last name in lowercase.

# SQL: SELECT UPPER(Fname) AS Fname_upper, LOWER(Lname) AS Lname_lower FROM employee;
display(run(29, pd.DataFrame({'Fname_upper': employee.Fname.str.upper(), 'Lname_lower': employee.Lname.str.lower()})))

# **Explanation.** The `.str` accessor applies a string function to a whole column at once (no loop needed).

# ### Query 30. First 3 characters of the first name.

# SQL: SELECT Fname,Lname,SUBSTRING(Fname,1,3) AS first_3_characters FROM employee;
display(run(30, employee[['Fname', 'Lname']].assign(first_3_characters=employee.Fname.str[:3])))

# **Explanation.** `str[:3]` slices the first three characters. `assign()` adds a new column to a copy of the table.

# ### Query 31. Position of the character 'o' in the first name 'John'.

# SQL: SELECT Lname, instr(Fname,'o') AS position_of_o FROM employee WHERE Fname='John';
john = employee[employee.Fname == 'John']
display(run(31, pd.DataFrame({'Lname': john.Lname, 'position_of_o': john.Fname.str.find('o') + 1})))

# **Explanation.** SQL counts positions from 1 and returns 0 if not found. Python's `find()` counts from 0 and returns -1, so I add 1 to match. In 'John' the letter 'o' is at position 2.

# ### Query 32. Employee details and first-name length where last name is longer than 5 characters.

# SQL: SELECT *, LENGTH(Fname) AS fname_length FROM employee WHERE LENGTH(Lname) > 5;
display(run(32, employee[employee.Lname.str.len() > 5].assign(fname_length=lambda d: d.Fname.str.len())))

# **Explanation.** `str.len()` is `LENGTH`. The `lambda` lets `assign()` use the already filtered table.

# ### Query 33. First name and last name combined into one column.

# SQL: SELECT CONCAT(Fname,'.',Lname) AS first_last_name FROM employee;
display(run(33, pd.DataFrame({'first_last_name': employee.Fname + '.' + employee.Lname})))

# **Explanation.** With string columns, `+` joins the texts of each row, like `CONCAT`.

# ### Query 34. *(not in the source PDF)*

results[34] = None
print('Query 34 is not present in the PDF (the numbering skips it), so there is nothing to run.')

# **Explanation.** Same as Query 12: the numbering skips 34 in the original PDF.

# ### Query 35. Add 25 days to the starting date of the CSE manager whose last name contains 'da'

# SQL: UPDATE department, employee SET starting_date = DATE_ADD(starting_date, INTERVAL 25 DAY)
#      WHERE Dname='computer science' AND manager_ssn=ssn AND Lname LIKE '%da%';
mgr = employee.merge(department, left_on='ssn', right_on='manager_ssn')
hit = mgr.loc[(mgr.Dname == 'computer science') & mgr.Lname.str.contains('da', case=False), 'ssn']
mask35 = employee.ssn.isin(hit)
employee.loc[mask35, 'starting_date'] = employee.loc[mask35, 'starting_date'] + pd.Timedelta(days=25)

display(run(35, pd.DataFrame({'Affected rows': [int(mask35.sum())],
                              'Action': ['No employee matched the condition.']})))

# **Explanation.** The CSE manager is David Krishna, and `'krishna'` does **not** contain `'da'`, so **0 rows** are updated. This matches the expected output. The source notes that the PDF's SQL checks the *last* name. I think the author meant the *first* name (**Da**vid). The next cell shows what would happen then, without changing the table.

# WHAT-IF (not applied): if the condition used Fname instead of Lname
what_if = mgr[(mgr.Dname == 'computer science') & mgr.Fname.str.contains('da', case=False)][['Fname', 'Lname', 'starting_date']].copy()
what_if['new_starting_date'] = what_if.starting_date + pd.Timedelta(days=25)
display(what_if)

# **Explanation.** In pandas, adding days to a date column is simple with `pd.Timedelta(days=25)` (SQL's `DATE_ADD ... INTERVAL 25 DAY`). With the first-name condition, David Krishna's start date would move from 2020-02-15 to 2020-03-11. This is only a demonstration, and the real table was not changed.

# ### Query 36. Salary sum, max, min and average for each department.

# SQL: SELECT D.Dname, MAX(E.salary), MIN(E.salary), AVG(E.salary), SUM(E.salary) FROM employee E JOIN department D ON E.Dnum=D.Dnum GROUP BY D.Dname;
q36 = (employee.merge(department, on='Dnum').groupby('Dname').salary
         .agg(max_salary='max', min_salary='min', avg_salary='mean', sum_salary='sum').reset_index())
display(run(36, q36))

# **Explanation.** `agg()` with named aggregations gives all four statistics in one `GROUP BY`. Research has the highest total, and the 15% raise widened its lead.

# ### Query 37. Department name and number of projects controlled.

# SQL: SELECT D.Dname, COUNT(P.Pid) AS controlling_project FROM department D JOIN project P ON D.Dnum=P.Dnum GROUP BY D.Dname;
display(run(37, department.merge(project, on='Dnum').groupby('Dname').size().reset_index(name='controlling_project')))

# **Explanation.** Join departments to their projects and count the projects per department.

# ### Query 38. Employee name and number of dependents.

# SQL: SELECT E.Fname,E.Lname,COUNT(d.essn) AS no_of_dependents FROM employee E LEFT JOIN dependent d ON d.essn=E.ssn GROUP BY E.ssn;
cnt = dependent.groupby('essn').size().rename('no_of_dependents')
display(run(38, employee[['Fname', 'Lname', 'ssn']].merge(cnt, left_on='ssn', right_index=True, how='left').fillna({'no_of_dependents': 0}).astype({'no_of_dependents': int}).drop(columns='ssn')))

# **Explanation.** The same left-join logic as Query 19, without the `ssn` column. Arun Patel and Kiran Singh have 0 dependents.

# ### Query 39. Managers of departments having more than 3 employees

# SQL: SELECT E.* FROM employee E WHERE E.ssn IN (SELECT D.manager_ssn FROM employee X JOIN department D
#      ON X.Dnum=D.Dnum GROUP BY D.Dname, D.manager_ssn HAVING COUNT(X.ssn) > 3);
dept_size = employee.groupby('Dnum').size()
big_depts = dept_size[dept_size > 3].index
managers = department.loc[department.Dnum.isin(big_depts), 'manager_ssn']

print('Employees per department:', dept_size.to_dict())
display(run(39, employee[employee.ssn.isin(managers)]))

# **Explanation.** A nested SQL query (`HAVING COUNT(...) > 3` inside `IN`) becomes three clear steps: count employees per department, keep the departments with more than 3, then find their managers. The **empty result is correct**: the biggest departments have only 3 employees.

# ### Query 40. Employee name, address and SSN in descending SSN order.

# SQL: SELECT Fname,Lname,address,ssn FROM employee ORDER BY ssn DESC;
display(run(40, employee[['Fname', 'Lname', 'address', 'ssn']].sort_values('ssn', ascending=False)))

# **Explanation.** `sort_values(ascending=False)` is `ORDER BY ... DESC`.

# ## Part 3. Checking my answers against the `Outputs` sheet
# The workbook already contains the expected answer for every query. I read those tables from the `Outputs` sheet and compare them with my pandas results (ignoring row order, except that column names must match exactly).

raw = pd.read_excel(DATA_FILE, sheet_name='Outputs', header=None)

expected, i = {}, 0
while i < len(raw):
    cell = raw.iloc[i, 0]
    if isinstance(cell, str) and cell.startswith('QUERY '):
        n = int(cell.split(':')[0].split()[1])
        header = raw.iloc[i + 1].dropna().tolist()
        j, rows = i + 2, []
        while j < len(raw) and not raw.iloc[j].isna().all():
            rows.append(raw.iloc[j, :len(header)].tolist()); j += 1
        expected[n] = pd.DataFrame(rows, columns=header)
        i = j
    else:
        i += 1

def norm_cell(x):
    if x is None or x is pd.NA or (isinstance(x, float) and np.isnan(x)): return ''
    try:    return round(float(x), 4)          # 85000 and 85000.0 and '85000' compare equal
    except (TypeError, ValueError): return str(x).strip()

def norm_rows(df):
    return sorted(str(tuple(norm_cell(v) for v in r)) for r in df.itertuples(index=False))

rows = []
for n in range(1, 41):
    if n in (12, 34):
        rows.append((n, '-', '-', 'N/A (not in PDF)')); continue
    got, exp = results[n], expected[n]
    if n in (10, 35):                           # UPDATE queries: compare the affected-row count
        ok = float(got['Affected rows'][0]) == float(exp['Affected rows'][0])
        rows.append((n, 'yes', 'yes' if ok else 'no', 'PASS' if ok else 'FAIL')); continue
    cols_ok = list(got.columns) == list(exp.columns)
    rows_ok = norm_rows(got) == norm_rows(exp)
    rows.append((n, 'yes' if cols_ok else 'no', 'yes' if rows_ok else 'no', 'PASS' if cols_ok and rows_ok else 'FAIL'))

verification = pd.DataFrame(rows, columns=['Query', 'Columns match', 'Rows match', 'Status'])
display(verification.T)
passed = int((verification.Status == 'PASS').sum())
print(f'{passed} of 38 queries match the expected output exactly.')

# **Explanation.** This is the **proof** that the pandas code is correct. For each query I compare (1) the column names and (2) all rows. Numbers are rounded and converted so that `85000`, `85000.0` and `'85000'` count as equal, and missing values are treated as empty. For the two `UPDATE` queries (10 and 35) I compare the number of affected rows. Queries 12 and 34 do not exist in the PDF. A result of **38 / 38 PASS** means that every pandas answer equals the SQL answer.

# ## Part 4. Extra analysis with NumPy and pandas
# Beyond the 40 queries, here is what a data analyst would do with the same data: summary statistics, derived columns and charts.

sal = employee.salary.to_numpy()
print('--- Salary statistics (NumPy) ---')
print(f'mean   = {sal.mean():,.2f}')
print(f'median = {np.median(sal):,.2f}')
print(f'std    = {sal.std(ddof=1):,.2f}')
print(f'min / max = {sal.min():,.0f} / {sal.max():,.0f}')
print('25th, 50th, 75th percentile =', np.percentile(sal, [25, 50, 75]))
print(f'correlation(Age, salary) = {np.corrcoef(employee.Age, sal)[0, 1]:.3f}')

# **Explanation.** NumPy works on whole arrays at once. `mean`, `median`, `std` and `percentile` summarise the salary distribution (`ddof=1` gives the *sample* standard deviation). `np.corrcoef` gives the correlation between age and salary, a number between −1 and +1. A positive value means older employees tend to earn more.

emp_f = employee.merge(department[['Dnum', 'Dname']], on='Dnum').copy()

emp_f['full_name']    = emp_f.Fname + ' ' + emp_f.Lname
emp_f['tenure_years'] = np.round((REF_DATE - emp_f.starting_date).dt.days / 365.25, 1)
emp_f['salary_z']     = np.round((emp_f.salary - emp_f.salary.mean()) / emp_f.salary.std(ddof=0), 2)
emp_f['salary_band']  = np.select([emp_f.salary < 50000, emp_f.salary < 80000], ['Low', 'Mid'], default='High')
emp_f['vs_dept_avg']  = np.where(emp_f.salary > emp_f.groupby('Dname').salary.transform('mean'), 'above', 'at/below')

display(emp_f[['full_name', 'Dname', 'designation', 'salary', 'tenure_years', 'salary_z', 'salary_band', 'vs_dept_avg']]
        .sort_values('salary', ascending=False))

# **Explanation.** *Feature engineering* means creating useful new columns from the existing ones: `tenure_years` (years in the company until 2026-11-29), `salary_z` (how many standard deviations the salary is from the mean), `salary_band` (Low < 50,000 ≤ Mid < 80,000 ≤ High, using `np.select` for several conditions) and `vs_dept_avg` (using `np.where` to compare each salary with the average of the *own* department, calculated with `groupby().transform()`).

dept_summary = (emp_f.groupby('Dname')
                .agg(headcount=('ssn', 'count'), avg_salary=('salary', 'mean'),
                     total_salary=('salary', 'sum'), avg_tenure_years=('tenure_years', 'mean'))
                .round(1))
display(dept_summary)

print('\nHeadcount by designation and gender:')
display(pd.crosstab(employee.designation, employee.Gender, margins=True))

print('\nTotal hours per project:')
display(workson.merge(project, left_on='wPid', right_on='Pid').groupby('Pname').hours.sum().sort_values(ascending=False))

print('\nEmployees not assigned to any project:')
display(employee[~employee.ssn.isin(workson.wssn)][['Fname', 'Lname', 'designation']])

# **Explanation.** Four useful business views: (1) a **department summary** (headcount, average and total salary, average tenure), (2) a **cross-tabulation** of designation by gender (`pd.crosstab`), (3) **total hours per project**, and (4) an *anti-join* using `~isin()` to find employees with no project (Suresh Abraham and Lakshmi Nair).

fig, ax = plt.subplots(1, 2, figsize=(11, 4))

dept_summary.avg_salary.sort_values().plot.barh(ax=ax[0], color='#8B2D2D')
ax[0].set_title('Average salary by department'); ax[0].set_xlabel('Salary')

ax[1].scatter(emp_f.tenure_years, emp_f.salary, color='#8B2D2D')
for _, r in emp_f.iterrows():
    ax[1].annotate(r.Fname, (r.tenure_years, r.salary), textcoords='offset points', xytext=(4, 4), fontsize=8)
ax[1].set_title('Salary vs years in company'); ax[1].set_xlabel('Tenure (years)'); ax[1].set_ylabel('Salary')

plt.tight_layout(); plt.show()

# **Explanation.** Two charts with matplotlib. The left bar chart compares the average salary of each department (research is highest). The right scatter plot shows salary against years in the company, where each dot is an employee. With only 10 rows, these charts are for illustration. They are not statistical proof.

# ## Part 5. Export everything to Excel

titles = pd.read_excel(DATA_FILE, sheet_name='40_Queries').set_index('Query No').Question.to_dict()
OUT = 'Company_DB_pandas_results.xlsx'

with pd.ExcelWriter(OUT, engine='openpyxl') as xw:
    for name, df in {'EMPLOYEE': employee, 'DEPARTMENT': department, 'PROJECT': project,
                     'DEPENDENT': dependent, 'WORKSON': workson}.items():
        out = df.copy()
        for c in out.select_dtypes(include='datetime').columns:
            out[c] = out[c].dt.strftime('%Y-%m-%d')
        out.to_excel(xw, sheet_name=name + '_clean', index=False)
    emp_f.to_excel(xw, sheet_name='Employee_features', index=False)
    verification.to_excel(xw, sheet_name='Verification', index=False)
    r = 0
    for n in range(1, 41):
        df = results.get(n)
        if df is None:
            df = pd.DataFrame({'Output': ['Not present in the PDF.']})
        df.to_excel(xw, sheet_name='Query_Results', startrow=r + 1, index=False)
        xw.sheets['Query_Results'].cell(row=r + 1, column=1, value=f'QUERY {n}: {titles[n]}')
        r += len(df) + 4

# light formatting
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
wb = load_workbook(OUT)
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name='Arial', size=10, bold=c.font.bold)
    if ws.title != 'Query_Results':
        for c in ws[1]:
            c.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor='8B2D2D')
    for col in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 45)
wb.save(OUT)
print('Saved', OUT, '-> sheets:', wb.sheetnames)

# **Explanation.** All results go into one Excel workbook: the five **cleaned tables**, the **extra features** table, the **verification** table, and a `Query_Results` sheet with all 40 answers stacked one below the other with their titles (the same layout as your `Outputs` sheet). The last part only formats the headers and column widths with `openpyxl`.

# ## Conclusion
# - **Data quality:** all checks passed (no duplicates, no missing values except the meaningful empty supervisor, all foreign keys valid, no outliers), so the Company data was reliable and I did not need to create another dataset.
# - **Queries:** all **38 real queries** (the PDF skips 12 and 34) were translated from SQL to pandas and NumPy, and they match the expected `Outputs` sheet.
# - **Key idea:** almost every SQL clause has a direct pandas partner: `JOIN → merge`, `GROUP BY → groupby`, `WHERE → boolean mask`, `LIKE → str.contains`, `EXISTS/IN → isin`, `UPDATE → .loc[mask] = value`.
# - **Interesting findings:** research is the best-paid department after the 15% raise, the four managers are the only supervisors, and two employees (Suresh Abraham and Lakshmi Nair) are not assigned to any project.
