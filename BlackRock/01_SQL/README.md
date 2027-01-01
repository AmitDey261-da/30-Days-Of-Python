# 01 SQL

Most tested BlackRock analytics skill. Study `questions_answers.md`, then run/think through `practice_queries.sql` (SQL Server style, adaptable). Transfer from CAT work: exposure tables = holdings tables; state-wise loss summary = sector-wise exposure summary.

## Forgot a function name? (e.g. COALESCE)

SQL Server has no table listing all built-in functions — `sys.objects` / `sys.system_objects` do not contain COALESCE, ISNULL, ROW_NUMBER etc.

Run [`built_in_functions_cheatsheet.sql`](built_in_functions_cheatsheet.sql) once in SSMS on your practice server (`localhost\SQLEXPRESS`). It creates your own reference table `dbo.Function_CheatSheet` with 68 interview-relevant built-in functions (NULL handling, aggregate, window, string, date, math, logical, conversion, system, JSON), each with simple meaning, syntax example and interview use, plus search examples and runnable demos.

Then find any forgotten function by meaning or starting letters:

```sql
SELECT * FROM dbo.Function_CheatSheet WHERE Meaning LIKE '%NULL%';
SELECT * FROM dbo.Function_CheatSheet WHERE FunctionName LIKE 'COA%';
SELECT * FROM dbo.Function_CheatSheet WHERE Category = 'Window';
```
