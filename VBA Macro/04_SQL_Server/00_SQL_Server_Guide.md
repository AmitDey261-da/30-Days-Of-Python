# SQL Server with VBA (ADODB) — Start to End

Connect Excel to SQL Server: pull exposure data, run queries, insert/update,
call stored procedures, bulk import CSV. This uses your real SQL Server skill.

## 1. Setup

- VBA Editor > Tools > References > tick
  **Microsoft ActiveX Data Objects 6.1 Library** (early binding, IntelliSense).
  Code here uses late binding (`CreateObject("ADODB.Connection")`) so it also
  runs without the reference.
- You need: server name, database name, permission. Ask your DBA.
  Placeholders in code: `YOUR_SERVER`, `YOUR_DATABASE` — replace in your copy.
- Prefer **Windows Authentication** (`Integrated Security=SSPI`), no password
  in code. Never hard-code real passwords in shared files.

## 2. Connection string

Windows auth:
```
Provider=SQLOLEDB;Data Source=YOUR_SERVER;Initial Catalog=YOUR_DATABASE;Integrated Security=SSPI;
```
SQL auth:
```
Provider=SQLOLEDB;Data Source=YOUR_SERVER;Initial Catalog=YOUR_DATABASE;User ID=YOUR_USER;Password=YOUR_PASSWORD;
```
Modern provider: `Provider=MSOLEDBSQL;...` if installed.

## 3. Core objects

| Object | Job |
|---|---|
| `ADODB.Connection` | Open/close database connection, Execute, transactions |
| `ADODB.Recordset` | Result rows: MoveNext, EOF, Fields("TIV").Value, CopyFromRecordset |
| `ADODB.Command` | Parameterised query / stored procedure (safe from SQL injection) |

## 4. Golden rules

- **Always parameters** for user input. Never join user text into SQL string
  (SQL injection). Use `?` placeholders + `CreateParameter`.
- Open late, close early. Close Recordset and Connection in cleanup.
- `CopyFromRecordset` writes whole result to sheet in one line — fast.
- Transactions: `BeginTrans` … `CommitTrans` / `RollbackTrans` on error.
- Test SELECT first, then INSERT/UPDATE/DELETE with WHERE always.

## 5. Flow

Connect → Command/Recordset → loop or CopyFromRecordset → close.
Full runnable code: `modSQLServer.bas` (SELECT to sheet, parameter query,
stored procedure, INSERT/UPDATE/DELETE, transaction, create table,
bulk CSV import, error handling).

## 6. Troubleshooting

- "Provider cannot be found": use SQLOLEDB or install MSOLEDBSQL driver.
- "Login failed": wrong server/database/permission. Test in SSMS first.
- Timeout: `conn.CommandTimeout = 120`.
- Firewall/VPN: office network may be required.
