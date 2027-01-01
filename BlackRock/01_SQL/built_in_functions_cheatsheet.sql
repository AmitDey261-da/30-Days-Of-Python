/* ============================================================================
   BlackRock SQL Interview - Built-in Functions Cheat Sheet (T-SQL)
   For: SQL Server Express practice, server localhost\SQLEXPRESS, SSMS

   WHY THIS FILE EXISTS
   SQL Server has NO table or view that lists all built-in functions.
   sys.objects and sys.system_objects list user/system OBJECTS (tables,
   stored procedures, user functions) - they do NOT list built-in scalar
   functions like COALESCE, ISNULL or ROW_NUMBER. That is why searching
   sys.system_objects for '%COA%' returned only sp_ivindexhasnullcols.

   So this script creates YOUR OWN reference table:
       dbo.Function_CheatSheet
   Run the whole script once in SSMS (F5 / Execute). After that, whenever
   you forget a function name, search this table by meaning, category or
   starting letters - see the SEARCH EXAMPLES near the end.

   Example: forgot COALESCE? Run:
       SELECT * FROM dbo.Function_CheatSheet WHERE Meaning LIKE '%NULL%';
       SELECT * FROM dbo.Function_CheatSheet WHERE FunctionName LIKE 'COA%';

   Safe for practice: it drops and recreates only dbo.Function_CheatSheet
   in whichever database you are connected to. Use a practice database,
   never a work/production database.
   ============================================================================ */

-- Optional but recommended: create and use your own practice database.
-- Uncomment the next 3 lines the first time you run this.
-- CREATE DATABASE BlackRockPractice;
-- GO
-- USE BlackRockPractice;
-- GO

DROP TABLE IF EXISTS dbo.Function_CheatSheet;
GO

CREATE TABLE dbo.Function_CheatSheet
(
    FunctionName  NVARCHAR(50)  NOT NULL,
    Category      NVARCHAR(50)  NOT NULL,
    Meaning       NVARCHAR(300) NOT NULL,  -- simple words
    SyntaxExample NVARCHAR(400) NOT NULL,  -- copy-paste style example
    InterviewUse  NVARCHAR(300) NOT NULL   -- where you will use it
);
GO

INSERT INTO dbo.Function_CheatSheet
    (FunctionName, Category, Meaning, SyntaxExample, InterviewUse)
VALUES
-- ============================ NULL HANDLING ============================
('COALESCE', 'NULL Handling',
 'First non-NULL value from the list. If NULL, take next value.',
 'SELECT COALESCE(Premium, 0) AS Premium_Clean FROM Portfolio;',
 'Clean missing premium/exposure/holdings values before reporting.'),
('ISNULL', 'NULL Handling',
 'If value is NULL, replace it with the second value. Only 2 inputs.',
 'SELECT ISNULL(MarketValue, 0) AS MarketValue_Clean FROM Holdings;',
 'Same as COALESCE for 2 values; COALESCE is more flexible.'),
('NULLIF', 'NULL Handling',
 'Return NULL if both values are equal, otherwise first value.',
 'SELECT 100 / NULLIF(TotalExposure, 0) AS Ratio FROM Portfolio;',
 'Avoid divide-by-zero error in ratio/percentage calculations.'),

-- ============================ AGGREGATE ============================
('COUNT', 'Aggregate',
 'Count rows. COUNT(*) counts all rows, COUNT(col) skips NULLs.',
 'SELECT COUNT(*) AS TotalRows, COUNT(Premium) AS PremiumRows FROM Portfolio;',
 'Row-count reconciliation between source and target.'),
('COUNT_BIG', 'Aggregate',
 'Like COUNT but returns BIGINT for very large tables.',
 'SELECT COUNT_BIG(*) AS TotalRows FROM Holdings;',
 'Large holdings/exposure tables.'),
('SUM', 'Aggregate',
 'Add all values in a column. NULLs are ignored.',
 'SELECT SUM(MarketValue) AS TotalValue FROM Holdings;',
 'Total exposure, total market value, total loss.'),
('AVG', 'Aggregate',
 'Average value. NULLs are ignored, integer average truncates.',
 'SELECT AVG(CAST(Premium AS DECIMAL(18,2))) AS AvgPremium FROM Portfolio;',
 'Average premium/return; CAST first to avoid integer truncation.'),
('MIN', 'Aggregate',
 'Smallest value in a column.',
 'SELECT MIN(TradeDate) AS EarliestTrade FROM Holdings;',
 'Earliest date, minimum exposure check.'),
('MAX', 'Aggregate',
 'Largest value in a column.',
 'SELECT MAX(MarketValue) AS BiggestHolding FROM Holdings;',
 'Largest holding, latest date, outlier check.'),
('STRING_AGG', 'Aggregate',
 'Join many row values into one text list with a separator.',
 'SELECT Sector, STRING_AGG(SecurityName, '', '') AS Securities FROM Holdings GROUP BY Sector;',
 'List securities/accounts per sector or portfolio in one cell.'),

-- ============================ CONDITIONAL AGGREGATE ============================
('SUM + CASE WHEN', 'Conditional Aggregate',
 'Sum only rows matching a condition, inside one query.',
 'SELECT SUM(CASE WHEN Sector = ''Equity'' THEN MarketValue ELSE 0 END) AS EquityValue FROM Holdings;',
 'Pivot-style summary: equity vs bond value in one row. Very common interview ask.'),
('COUNT + CASE WHEN', 'Conditional Aggregate',
 'Count only rows matching a condition.',
 'SELECT COUNT(CASE WHEN MarketValue IS NULL THEN 1 END) AS MissingValues FROM Holdings;',
 'Data-quality counts: missing, negative, zero records in one query.'),

-- ============================ WINDOW ============================
('ROW_NUMBER', 'Window',
 'Give 1,2,3... row numbers inside each group, in given order.',
 'SELECT *, ROW_NUMBER() OVER (PARTITION BY PortfolioId ORDER BY MarketValue DESC) AS rn FROM Holdings;',
 'Top holding per portfolio, remove duplicates keeping rn = 1.'),
('RANK', 'Window',
 'Rank with gaps after ties: 1,2,2,4.',
 'SELECT SecurityName, RANK() OVER (ORDER BY MarketValue DESC) AS rnk FROM Holdings;',
 'Ranking holdings/funds where ties share rank.'),
('DENSE_RANK', 'Window',
 'Rank without gaps after ties: 1,2,2,3.',
 'SELECT SecurityName, DENSE_RANK() OVER (ORDER BY MarketValue DESC) AS rnk FROM Holdings;',
 'Nth highest value questions, e.g. 2nd highest market value.'),
('NTILE', 'Window',
 'Split rows into N equal buckets, e.g. quartiles.',
 'SELECT *, NTILE(4) OVER (ORDER BY MarketValue) AS Quartile FROM Holdings;',
 'Quartile/decile analysis of holdings or losses.'),
('LAG', 'Window',
 'Previous row value in the ordered set.',
 'SELECT TradeDate, MarketValue, LAG(MarketValue) OVER (ORDER BY TradeDate) AS PrevValue FROM Holdings;',
 'Day-over-day change in value/exposure.'),
('LEAD', 'Window',
 'Next row value in the ordered set.',
 'SELECT TradeDate, MarketValue, LEAD(MarketValue) OVER (ORDER BY TradeDate) AS NextValue FROM Holdings;',
 'Compare today value with next reporting date.'),
('SUM OVER', 'Window',
 'Running total or group total without collapsing rows.',
 'SELECT TradeDate, MarketValue, SUM(MarketValue) OVER (ORDER BY TradeDate) AS RunningTotal FROM Holdings;',
 'Cumulative exposure/loss; percentage of total per row.'),
('AVG OVER', 'Window',
 'Group average shown on every row.',
 'SELECT *, AVG(MarketValue) OVER (PARTITION BY Sector) AS SectorAvg FROM Holdings;',
 'Compare each holding with its sector average.'),
('FIRST_VALUE', 'Window',
 'First value in the ordered window.',
 'SELECT *, FIRST_VALUE(MarketValue) OVER (PARTITION BY PortfolioId ORDER BY TradeDate) AS FirstValue FROM Holdings;',
 'Start-of-period value for performance comparison.'),

-- ============================ STRING ============================
('LEN', 'String',
 'Number of characters, trailing spaces not counted.',
 'SELECT LEN(SecurityName) AS NameLength FROM Holdings;',
 'Data-quality length checks on codes/names.'),
('UPPER', 'String',
 'Convert text to UPPERCASE.',
 'SELECT UPPER(Sector) AS SectorUpper FROM Holdings;',
 'Standardise text before joining/comparing.'),
('LOWER', 'String',
 'Convert text to lowercase.',
 'SELECT LOWER(Email) AS EmailLower FROM Accounts;',
 'Standardise emails/codes for matching.'),
('TRIM', 'String',
 'Remove spaces from both ends of text.',
 'SELECT TRIM(SecurityName) AS CleanName FROM Holdings;',
 'Clean imported exposure/holdings names.'),
('LTRIM / RTRIM', 'String',
 'Remove spaces from left end only / right end only.',
 'SELECT LTRIM(RTRIM(Sector)) AS CleanSector FROM Holdings;',
 'Older SQL Server versions without TRIM.'),
('SUBSTRING', 'String',
 'Take part of text: start position and length.',
 'SELECT SUBSTRING(AccountCode, 1, 4) AS Prefix FROM Accounts;',
 'Extract code parts, e.g. first 4 characters of account id.'),
('LEFT', 'String',
 'First N characters of text.',
 'SELECT LEFT(SecurityName, 3) AS ShortName FROM Holdings;',
 'Short codes/prefix extraction.'),
('RIGHT', 'String',
 'Last N characters of text.',
 'SELECT RIGHT(AccountCode, 4) AS Last4 FROM Accounts;',
 'Last digits of account/security code.'),
('REPLACE', 'String',
 'Replace all occurrences of one text with another.',
 'SELECT REPLACE(SecurityName, ''  '', '' '') AS CleanName FROM Holdings;',
 'Fix double spaces, commas, special characters in imports.'),
('CONCAT', 'String',
 'Join values into one text. NULL is treated as empty.',
 'SELECT CONCAT(PortfolioId, ''-'', Sector) AS Label FROM Holdings;',
 'Build labels/keys for reporting.'),
('CONCAT_WS', 'String',
 'Join values with a separator, skipping NULLs.',
 'SELECT CONCAT_WS('' | '', Sector, SecurityName, Currency) AS Label FROM Holdings;',
 'Readable report labels without extra separators.'),
('CHARINDEX', 'String',
 'Position where one text is found inside another. 0 if not found.',
 'SELECT CHARINDEX(''@'', Email) AS AtPosition FROM Accounts;',
 'Split email/code, check if character exists.'),
('PATINDEX', 'String',
 'Position of a pattern (% wildcards) inside text.',
 'SELECT PATINDEX(''%[0-9]%'', AccountCode) AS FirstDigit FROM Accounts;',
 'Find first digit/pattern in messy codes.'),
('FORMAT', 'String',
 'Format number/date as text with a pattern. Slower, use in reports only.',
 'SELECT FORMAT(MarketValue, ''N2'') AS ValueText FROM Holdings;',
 'Final report display, not for calculations.'),

-- ============================ DATE ============================
('GETDATE', 'Date',
 'Current date and time of the server.',
 'SELECT GETDATE() AS NowDateTime;',
 'Load timestamp, as-of date in reports.'),
('SYSDATETIME', 'Date',
 'Current date/time with higher precision than GETDATE.',
 'SELECT SYSDATETIME() AS NowPrecise;',
 'Precise audit timestamps.'),
('DATEADD', 'Date',
 'Add days/months/years to a date.',
 'SELECT DATEADD(DAY, 7, TradeDate) AS SettlementDate FROM Holdings;',
 'Settlement date, reporting lag, maturity calculations.'),
('DATEDIFF', 'Date',
 'Difference between two dates in days/months/years.',
 'SELECT DATEDIFF(DAY, TradeDate, GETDATE()) AS AgeDays FROM Holdings;',
 'Age of holding, days to maturity, stale data check.'),
('DATEPART', 'Date',
 'Extract part of date as number: year, month, day, quarter.',
 'SELECT DATEPART(YEAR, TradeDate) AS Yr, DATEPART(MONTH, TradeDate) AS Mth FROM Holdings;',
 'Monthly/quarterly grouping of trades and losses.'),
('DATENAME', 'Date',
 'Extract part of date as text name, e.g. January, Monday.',
 'SELECT DATENAME(MONTH, TradeDate) AS MonthName FROM Holdings;',
 'Readable month/day labels in reports.'),
('EOMONTH', 'Date',
 'Last day of the month for a given date.',
 'SELECT EOMONTH(TradeDate) AS MonthEnd FROM Holdings;',
 'Month-end reporting/as-of dates. Very common in finance.'),
('YEAR / MONTH / DAY', 'Date',
 'Shortcuts to extract year, month, day numbers from a date.',
 'SELECT YEAR(TradeDate) AS Yr, MONTH(TradeDate) AS Mth, DAY(TradeDate) AS Dy FROM Holdings;',
 'Quick date grouping in WHERE/GROUP BY.'),
('CAST date only', 'Date',
 'Remove time part from datetime, keep only date.',
 'SELECT CAST(TradeDate AS DATE) AS TradeDay FROM Holdings;',
 'Daily grouping without time differences.'),

-- ============================ MATH ============================
('ROUND', 'Math',
 'Round number to given decimal places.',
 'SELECT ROUND(MarketValue, 2) AS RoundedValue FROM Holdings;',
 'Money values to 2 decimals in reports.'),
('ABS', 'Math',
 'Absolute value: remove minus sign.',
 'SELECT ABS(ChangeAmount) AS ChangeSize FROM Holdings;',
 'Size of break/difference ignoring direction, reconciliation.'),
('CEILING', 'Math',
 'Round UP to next whole number.',
 'SELECT CEILING(10.1) AS Result; -- 11',
 'Buckets, page counts, conservative estimates.'),
('FLOOR', 'Math',
 'Round DOWN to previous whole number.',
 'SELECT FLOOR(10.9) AS Result; -- 10',
 'Age/bucket calculations.'),
('POWER', 'Math',
 'Raise number to a power, e.g. square.',
 'SELECT POWER(ReturnPct, 2) AS SquaredReturn FROM Holdings;',
 'Variance/volatility style calculations.'),
('SQRT', 'Math',
 'Square root of a number.',
 'SELECT SQRT(VarianceValue) AS StdDevValue FROM RiskSummary;',
 'Standard deviation from variance, risk calculations.'),

-- ============================ LOGICAL ============================
('CASE WHEN', 'Logical',
 'If-then-else logic inside a query. Most important interview syntax.',
 'SELECT CASE WHEN MarketValue > 1000000 THEN ''Large'' WHEN MarketValue > 100000 THEN ''Medium'' ELSE ''Small'' END AS SizeBucket FROM Holdings;',
 'Buckets, flags, conditional sums, data-quality status.'),
('IIF', 'Logical',
 'Short if-else: IIF(condition, value_if_true, value_if_false).',
 'SELECT IIF(MarketValue IS NULL, ''Missing'', ''OK'') AS Status FROM Holdings;',
 'Quick flags in reports.'),
('CHOOSE', 'Logical',
 'Pick value by index number: 1st, 2nd, 3rd...',
 'SELECT CHOOSE(MONTH(TradeDate), ''Jan'',''Feb'',''Mar'',''Apr'',''May'',''Jun'',''Jul'',''Aug'',''Sep'',''Oct'',''Nov'',''Dec'') AS MonthShort FROM Holdings;',
 'Month/quarter labels from numbers.'),

-- ============================ CONVERSION ============================
('CAST', 'Conversion',
 'Convert value to another data type.',
 'SELECT CAST(MarketValue AS DECIMAL(18,2)) AS ValueDecimal FROM Holdings;',
 'Fix types before calculation/join.'),
('CONVERT', 'Conversion',
 'Like CAST, plus style codes for date formatting.',
 'SELECT CONVERT(VARCHAR(10), TradeDate, 120) AS DateText FROM Holdings; -- yyyy-mm-dd',
 'Date display formats in reports.'),
('TRY_CAST', 'Conversion',
 'CAST that returns NULL instead of error if conversion fails.',
 'SELECT TRY_CAST(ImportedValue AS DECIMAL(18,2)) AS CleanValue FROM Staging;',
 'Clean messy imported data safely. Data-quality favourite.'),
('TRY_CONVERT', 'Conversion',
 'CONVERT that returns NULL instead of error if it fails.',
 'SELECT TRY_CONVERT(DATE, ImportedDateText, 120) AS CleanDate FROM Staging;',
 'Safe date cleaning from Excel/CSV imports.'),
('PARSE', 'Conversion',
 'Convert text to number/date using culture format.',
 'SELECT PARSE(''12/31/2026'' AS DATE USING ''en-US'') AS ParsedDate;',
 'US-format dates/numbers from files.'),
('TRY_PARSE', 'Conversion',
 'PARSE that returns NULL instead of error if it fails.',
 'SELECT TRY_PARSE(ImportedDateText AS DATE USING ''en-US'') AS CleanDate FROM Staging;',
 'Safe parsing of mixed-format imports.'),

-- ============================ SYSTEM ============================
('@@SERVERNAME', 'System',
 'Name of the SQL Server instance you are connected to.',
 'SELECT @@SERVERNAME AS ServerName; -- e.g. AMITDEY\SQLEXPRESS',
 'Confirm you are on the right server before running anything.'),
('@@VERSION', 'System',
 'SQL Server version details.',
 'SELECT @@VERSION AS VersionInfo;',
 'Check version/features available.'),
('@@ROWCOUNT', 'System',
 'Number of rows affected by the previous statement.',
 'UPDATE Holdings SET Status = ''Checked'' WHERE MarketValue IS NULL; SELECT @@ROWCOUNT AS RowsUpdated;',
 'Verify update/delete affected expected rows.'),
('@@IDENTITY', 'System',
 'Last identity value inserted in this session, any scope.',
 'SELECT @@IDENTITY AS LastId;',
 'Know it, but prefer SCOPE_IDENTITY - interview trap.'),
('SCOPE_IDENTITY', 'System',
 'Last identity value inserted in this session AND same scope.',
 'SELECT SCOPE_IDENTITY() AS LastId;',
 'Safer than @@IDENTITY after INSERT.'),
('NEWID', 'System',
 'Generate a new unique GUID value.',
 'SELECT NEWID() AS UniqueId;',
 'Unique keys, batch ids, test data.'),

-- ============================ JSON ============================
('ISJSON', 'JSON',
 'Check if text is valid JSON. Returns 1 yes, 0 no.',
 'SELECT ISJSON(''{"sector":"Equity"}'') AS IsValidJson;',
 'Validate JSON columns from APIs/files.'),
('JSON_VALUE', 'JSON',
 'Extract a single scalar value from JSON text.',
 'SELECT JSON_VALUE(''{"sector":"Equity"}'', ''$.sector'') AS Sector;',
 'Read fields from JSON data.'),
('JSON_QUERY', 'JSON',
 'Extract an object/array part from JSON text.',
 'SELECT JSON_QUERY(''{"holdings":[1,2,3]}'', ''$.holdings'') AS HoldingsJson;',
 'Read nested JSON structures.');
GO

/* ============================================================================
   SEARCH EXAMPLES - how to find a forgotten function name
   ============================================================================ */

-- 1) Forgot the name, remember the meaning (NULL example = COALESCE):
SELECT FunctionName, Category, Meaning, SyntaxExample
FROM dbo.Function_CheatSheet
WHERE Meaning LIKE '%NULL%'
ORDER BY Category, FunctionName;

-- 2) Remember only starting letters:
SELECT FunctionName, Meaning, SyntaxExample
FROM dbo.Function_CheatSheet
WHERE FunctionName LIKE 'COA%';

-- 3) See one full category, e.g. Window functions:
SELECT FunctionName, Meaning, SyntaxExample, InterviewUse
FROM dbo.Function_CheatSheet
WHERE Category = 'Window'
ORDER BY FunctionName;

-- 4) Search by interview use, e.g. reconciliation:
SELECT FunctionName, Category, Meaning
FROM dbo.Function_CheatSheet
WHERE InterviewUse LIKE '%reconciliation%'
   OR Meaning LIKE '%reconciliation%';

-- 5) Count functions per category + total:
SELECT Category, COUNT(*) AS FunctionCount
FROM dbo.Function_CheatSheet
GROUP BY Category
ORDER BY Category;

SELECT COUNT(*) AS TotalFunctionsInCheatSheet
FROM dbo.Function_CheatSheet;
GO

/* ============================================================================
   RUNNABLE DEMOS - small examples, no table needed, run and see output
   ============================================================================ */

-- NULL handling
SELECT COALESCE(NULL, NULL, 0, 100) AS CoalesceResult;        -- 0
SELECT ISNULL(NULL, 0) AS IsnullResult;                       -- 0
SELECT 100 / NULLIF(0, 0) AS SafeDivide;                      -- NULL, no error
SELECT NULLIF(5, 5) AS NullifEqual, NULLIF(5, 6) AS NullifNotEqual;

-- String
SELECT LEN('BlackRock') AS NameLength,
       UPPER('equity') AS UpperText,
       TRIM('  holdings  ') AS TrimmedText,
       CONCAT('Portfolio', '-', 'Equity') AS Label,
       CHARINDEX('@', 'amit@example.com') AS AtPosition;

-- Date
SELECT GETDATE() AS NowDateTime,
       DATEADD(DAY, 7, CAST('2026-12-31' AS DATE)) AS Plus7Days,
       DATEDIFF(DAY, CAST('2026-12-01' AS DATE), CAST('2026-12-31' AS DATE)) AS DaysBetween,
       EOMONTH(CAST('2026-02-10' AS DATE)) AS FebMonthEnd,
       DATENAME(MONTH, CAST('2026-12-31' AS DATE)) AS MonthName;

-- Math + logical + conversion
SELECT ROUND(1234.567, 2) AS Rounded,
       ABS(-500) AS AbsoluteValue,
       CEILING(10.1) AS CeilingValue,
       FLOOR(10.9) AS FloorValue,
       IIF(100 > 50, 'Large', 'Small') AS SizeFlag,
       TRY_CAST('abc' AS INT) AS TryCastFailsToNull,
       TRY_CAST('123' AS INT) AS TryCastOk;

-- Aggregate + conditional aggregate on sample VALUES (no table needed)
SELECT COUNT(*) AS TotalRows,
       SUM(MarketValue) AS TotalValue,
       AVG(CAST(MarketValue AS DECIMAL(18,2))) AS AvgValue,
       SUM(CASE WHEN Sector = 'Equity' THEN MarketValue ELSE 0 END) AS EquityValue,
       COUNT(CASE WHEN MarketValue IS NULL THEN 1 END) AS MissingValues
FROM (VALUES
    ('Equity', 500000),
    ('Bond',   300000),
    ('Equity', NULL),
    ('Bond',   200000)
) AS SampleHoldings(Sector, MarketValue);

-- Window: ROW_NUMBER / RANK / running total per portfolio
SELECT PortfolioId, SecurityName, MarketValue,
       ROW_NUMBER() OVER (PARTITION BY PortfolioId ORDER BY MarketValue DESC) AS rn,
       RANK()       OVER (PARTITION BY PortfolioId ORDER BY MarketValue DESC) AS rnk,
       SUM(MarketValue) OVER (PARTITION BY PortfolioId) AS PortfolioTotal
FROM (VALUES
    (1, 'Stock A', 500000),
    (1, 'Stock B', 300000),
    (1, 'Stock C', 300000),
    (2, 'Bond X',  200000),
    (2, 'Bond Y',  100000)
) AS SampleHoldings(PortfolioId, SecurityName, MarketValue)
ORDER BY PortfolioId, rn;

-- Top holding per portfolio (classic interview pattern, rn = 1)
SELECT PortfolioId, SecurityName, MarketValue
FROM (
    SELECT PortfolioId, SecurityName, MarketValue,
           ROW_NUMBER() OVER (PARTITION BY PortfolioId ORDER BY MarketValue DESC) AS rn
    FROM (VALUES
        (1, 'Stock A', 500000),
        (1, 'Stock B', 300000),
        (2, 'Bond X',  200000),
        (2, 'Bond Y',  100000)
    ) AS SampleHoldings(PortfolioId, SecurityName, MarketValue)
) AS Ranked
WHERE rn = 1;

-- System + JSON
SELECT @@SERVERNAME AS ServerName;
SELECT ISJSON('{"sector":"Equity"}') AS IsValidJson,
       JSON_VALUE('{"sector":"Equity"}', '$.sector') AS SectorFromJson;
GO

/* ============================================================================
   HOW TO ADD YOUR OWN FUNCTION LATER
   INSERT INTO dbo.Function_CheatSheet VALUES
   ('FUNCTION_NAME', 'Category', 'Simple meaning', 'SELECT example;', 'Use');
   ============================================================================ */
