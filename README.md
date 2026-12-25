<div align="center">

# XSAEngine

![XSAEngine](docs/project-arch/img-design/xsa-advanced256.svg)

## Excel SQL Artisanal Engine — In-Memory Relational SQL & Multi-DB DBMS in 100% Pure VBA

[![Language: English](https://img.shields.io/badge/Language-English-blue)](README.md)
[![Idioma: Español](https://img.shields.io/badge/Idioma-Espa%C3%B1ol-blue)](README.es.md)
[![VBA 7.1+](https://img.shields.io/badge/VBA-7.1%2B-green)](#)
[![Dependencies: Zero](https://img.shields.io/badge/Dependencies-Zero-brightgreen)](#)
[![Architecture: 32/64-Bit](https://img.shields.io/badge/Architecture-32%2F64--Bit-blue)](#)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow)](LICENSE.md)

**A zero-dependency, high-speed relational SQL engine and full-featured Database Management System engineered natively in VBA for Excel workbooks and `.xlam` Add-ins.**

[Architecture](#architecture) • [Installation](#installation) • [Quick Start: Free Mode](#quick-start-free-mode) • [Quick Start: DBMS Mode](#quick-start-dbms-mode) • [SQL & Native Directives](#sql-capabilities--native-directives) • [Native Cryptography](#native-sql-cryptography-chrtran--encdec)

</div>

---

## Overview

**XSAEngine** (*Excel SQL Artisanal Engine*) brings genuine relational database engineering directly into Microsoft Excel without relying on ADO, DAO, `Scripting.Dictionary`, ACE/Jet drivers, or external DLLs. By operating 100% in native VBA 7.1 memory arrays (`Value2` / `FormulaR1C1`), it runs identically across **32-bit and 64-bit Excel** on both **Windows and macOS**.

### Dual Operating Modes

1. **Free Mode (Ad-Hoc SQL on Excel Tables):** Query, join, aggregate, update, and delete rows across standard `Excel.ListObject` tables in any open workbook (`[Workbook.xlsx]Sheet!Table`) with zero prior setup.
2. **DBMS Mode (Multi-Database Engine):** Spin up isolated relational databases hosted inside your workbook or `.xlam` Add-in—complete with auto-incrementing primary keys, foreign key cascades (`ON DELETE` / `ON UPDATE`), Copy-on-Write ACID transactions, Role-Based Access Control (RBAC), and SQL-level encryption.

---

## Architecture

XSAEngine is built under the **Frost Atomic** engineering standard using strictly **four modular source files** with explicit memory cleanup (`Erase`, `Set = Nothing`) and silent error propagation (`SilenceMode`):

![XSAEngine Execution Pipeline & Modular Architecture](docs/project-web/assets/diagrams/xsa-architecture.svg)

| File | Component Type | Architectural Role |
| :--- | :--- | :--- |
| **`dis/classes/XSAEngine.cls`** | Class Module | **Core Engine & Public Facade (`XSA*`).** Houses the SQL Lexer/Parser, RAM Execution Engine, DBMS Catalog Manager, Copy-on-Write Transaction Engine (`XSA_TX_V2`), RBAC Session Manager, Native Cryptography (`CHRTRAN` / `ENCDEC`), and Regional Sanitization SDK. |
| **`dis/classes/XSARecordset.cls`** | Class Module | **Autonomous Result Container.** Provides an ADODB-style cursor (`MoveFirst`, `MoveNext`, `MovePrevious`, `MoveLast`, `MoveTo`, `BOF`, `EOF`, `GetFieldValue`), query telemetry, and stateless worksheet dumping delegation. |
| **`dis/modules/mod_xsa_dump.bas`** | Standard Module (`Private`) | **Publisher Engine & SkyGuard Safety Suite.** Handles single and batch dumping (`XSADumpBatchToRange`, `DumpToRange`) with collision avoidance and 3-tier preventive auditing (Workbook, Worksheet, and Range safety). |
| **`dis/modules/mod_xsa_rst.bas`** | Standard Module (`Public`) | **Lightweight UDT Data Contract.** Defines the public `TXSARecordset` structure for ultra-fast stack/array execution (`xsaAsStructure`) without object instantiation overhead. |

---

## Repository Structure

```text
XSAEngine/
├── README.md                        # English documentation (Default)
├── README.es.md                     # Spanish documentation
├── LICENSE                          # MIT License
├── CONTRIBUTING                     # Rules for contributing work
├── CODE_OF_CONDUCT                  # Contibutors code of conduct
├── dev/                             # Production source files (4 Vanilla VBA modules)
│   ├── xsaengine.xlsm               # XSAEngine xlsm project (include examples)
│   └── arch-structure/
│       └── xsaengine/
│           ├── classes/             # XSAEngine (.cls & .txt) files
│           ├── modules/             # XSAEngine (.mod & .txt) files
│           └── examples/            # XSAEngine examples *.mod files
├── dis/                             # XSAEngine Classes & standard modules for use in applications
│   ├── classes/
│   │   ├── XSAEngine.cls
│   │   └── XSARecordset.cls
│   └── modules/
│       ├── mod_xsa_rst.bas
│       └── mod_xsa_dump.bas
└── docs/                            # Visual documentation assets (arch diagrams, web and project's books)
    ├── project-arch/                # Technical architectural project design
    ├── project-book/                # Technical book & users manual
    └── project-web/                 # Technical web portal (GitHub Pages)
```

---

## Installation

1. Open your Excel workbook (`.xlsm`) or Add-in project (`.xlam`) and press **`Alt + F11`** to launch the VBA Editor (VBE).
2. Import the **4 files** located in `dis/` (`File` → `Import File...`):
   * `XSAEngine.cls`
   * `XSARecordset.cls`
   * `mod_xsa_dump.bas`
   * `mod_xsa_rst.bas`
3. **Add-in Encapsulation Note:** Both `.cls` files ship with `Attribute VB_Exposed = False` so they remain safely encapsulated inside your `.xlam` Add-in. If you intend to expose `XSAEngine` directly to external workbooks via VBA References, set `Exposed = True` in the VBE Properties window (`F4`).

---

## Quick Start: Free Mode

Query existing `Excel.ListObject` tables immediately using multi-table joins, Common Table Expressions (`WITH`), window functions (`ROW_NUMBER()`), and dump formatted results back to a worksheet:

```vb
Public Sub DemoFreeModeAnalytics()
     Dim oEngine As XSAEngine
     Dim oRst As XSARecordset
     Dim strSql As String

     Set oEngine = New XSAEngine
     Let oEngine.SilenceMode = True

     ' Multi-CTE query with UNION ALL, aggregation, window ranking & XOR encryption
     Let strSql = _
          "WITH ConsolidatedSales AS (" & _
          "    SELECT 'North' AS Region, client_id, product_id, total_sale FROM sales_north " & _
          "    UNION ALL " & _
          "    SELECT 'South' AS Region, client_id, product_id, total_sale FROM sales_south" & _
          "), ClientSummary AS (" & _
          "    SELECT client_id, COUNT(DISTINCT product_id) AS ProductMix, SUM(total_sale) AS Revenue " & _
          "    FROM ConsolidatedSales " & _
          "    GROUP BY client_id HAVING SUM(total_sale) >= 300" & _
          ") " & _
          "SELECT u.full_name AS Client, ENCDEC('ENC', u.email) AS ProtectedEmail, " & _
          "       cs.ProductMix, cs.Revenue, " & _
          "       ROW_NUMBER() OVER (ORDER BY cs.Revenue DESC) AS VIPRank " & _
          "FROM ClientSummary cs " & _
          "INNER JOIN users u ON cs.client_id = u.id " & _
          "ORDER BY VIPRank ASC"

     If oEngine.XSAGet(strSql) Then
          Set oRst = oEngine.GetRecordsetItem(1&)

          ' Iterate via ADODB-like cursor
          Do While Not oRst.EOF
               Debug.Print oRst.GetFieldValue("VIPRank"), oRst.GetFieldValue("Client"), oRst.GetFieldValue("Revenue")
               Call oRst.MoveNext
          Loop

          ' Dump result as a styled Excel ListObject with SkyGuard collision protection
          Call oRst.DumpToRange(Sheet1.Range("A1"), , xsaAsListObject, , xsaTblStyleLight1, , , xsaSilentOverwrite)
     Else
          Debug.Print "SQL Error: " & oEngine.ResponseMsg
     End If

     Set oRst = Nothing
     Set oEngine = Nothing
End Sub
```

> **High-Throughput Tip:** Pass `xsaAsStructure` to `oEngine.XSAGet(strSql, xsaAsStructure)` and retrieve results via `oEngine.GetRecordsetsStructure` to receive pure `TXSARecordset` UDT arrays with zero class instantiation overhead.

---

## Quick Start: DBMS Mode

Create a full relational database managed by XSAEngine's hidden master catalog (`sht_xsa_dbms` in `xlSheetVeryHidden`), complete with primary/foreign keys, polymorphic encryption (`CHRTRAN`), Copy-on-Write transactions, and RBAC security:

![XSAEngine Master DBMS Catalog Schema](docs/project-web/assets/diagrams/xsa-dbms-schema.svg)

```vb
Public Sub DemoDBMSLifecycle()
     Dim oDb As XSAEngine
     Dim oRst As XSARecordset

     Set oDb = New XSAEngine
     Let oDb.SilenceMode = True

     ' 1. Auto-bootstrap Master Catalog & Create Database
     Call oDb.XSADBCreate("CREATE DATABASE sales_db SHEET('sht_sales') VISIBLE")

     ' 2. DDL Schema with PK, Auto-Increment (AI), Constraints & Inline Foreign Key Cascades
     Call oDb.XSATableCreate( _
          "CREATE TABLE customers (id LONG PK AI, name STRING NOT NULL, status STRING DEFAULT 'ACTIVE'); " & _
          "CREATE TABLE orders (order_id LONG PK AI, cust_id LONG NOT NULL FK(customers.id ON UPDATE CASCADE ON DELETE RESTRICT), total DOUBLE NOT NULL)")

     ' 3. Insert with Auto-Seeded IDs & Polymorphic Dynamic Encryption (CHRTRAN)
     Call oDb.XSASet( _
          "INSERT INTO customers (name) VALUES (CHRTRAN('ENC', 'Acme Corp')); " & _
          "INSERT INTO orders (cust_id, total) VALUES (1, 1250.50)")

     ' 4. Copy-on-Write ACID Transaction with O(1) Rollback
     If oDb.XSATransaction(xsaTransBegin) Then
          Call oDb.XSAUpd("UPDATE orders SET total = 9999.99 WHERE order_id = 1")
          ' Simulate failure -> Rollback restores original sheet values & AI counters
          Call oDb.XSATransaction(xsaTransRollback)
     End If

     ' 5. Query with JOIN & On-the-Fly Decryption
     If oDb.XSAGet("SELECT o.order_id, CHRTRAN('DEC', c.name) AS client_name, o.total FROM orders o INNER JOIN customers c ON o.cust_id = c.id") Then
          Set oRst = oDb.GetRecordsetItem(1&)
          Debug.Print oRst.GetFieldValue("client_name"), oRst.GetFieldValue("total") ' -> Acme Corp | 1250.5
     End If

     ' 6. Role-Based Access Control (RBAC)
     Call oDb.XSASesRegisterUser("auditor_ro", "Pass123", "READ_ONLY", "sales_db")
     If oDb.XSASesOpenSession("auditor_ro", "Pass123") Then
          Call oDb.XSADBUse("sales_db")
          Debug.Print "Can READ_ONLY user delete? -> " & oDb.XSADel("DELETE FROM orders") ' -> False
          Call oDb.XSASesCloseSession
     End If

     Set oRst = Nothing
     Set oDb = Nothing
End Sub
```

---

## SQL Capabilities & Native Directives

### Supported SQL Grammar

| Category | Supported Clauses, Operators & Functions |
| :--- | :--- |
| **DQL (`XSAGet`)** | `SELECT`, `DISTINCT`, `TOP N`, `LIMIT N`, `FROM` (tables, derived subqueries, `WITH` CTEs), `INNER / LEFT / RIGHT / FULL OUTER / CROSS JOIN` (Hash Equi-Join O(N+M) & Theta Join), `WHERE`, `GROUP BY`, `HAVING`, `ORDER BY` (iterative QuickSort), `UNION`, `UNION ALL` |
| **Window & Aggregates** | `ROW_NUMBER() OVER (PARTITION BY ... ORDER BY ...)`, `SUM`, `COUNT`, `COUNT(DISTINCT ...)`, `AVG`, `MIN`, `MAX` |
| **Scalar & Pattern** | `CASE WHEN ... THEN ... ELSE ... END`, `COALESCE`, `NULLIF`, `CONCAT`, `UPPER`, `LOWER`, `TRIM`, `LEN`, `SUBSTRING`, `ROUND`, `YEAR`, `BETWEEN`, `IN`, `NOT IN`, `IS [NOT] NULL`, `LIKE` (SQL wildcards `%`, `_`, `[A-M]`, `[!0-1]` **and** RegEx patterns `^[A-Z]+$`) |
| **DML (`XSASet`, `XSAUpd`, `XSADel`)** | `INSERT INTO ... VALUES` (single & multi-row), `INSERT INTO ... SELECT`, `UPDATE ... SET`, comma-separated bulk predicates (`WHERE id=1,id=5,id=8`), wildcard bulk mutations (`UPDATE BULK tbl SET * WHERE *`), `DELETE FROM` with table aliases |
| **DDL & Introspection** | `CREATE DATABASE [VISIBLE \| HIDDEN \| VERYHIDDEN]`,`DROP DATABASE`,`CREATE TABLE`(`LONG`,`DOUBLE`,`STRING`,`DATE`,`BOOL`,`PK`,`AI`,`NOT NULL`,`DEFAULT`,`FK(... ON DELETE/UPDATE CASCADE \| SET NULL \| RESTRICT)`),`ALTER TABLE`,`DROP TABLE [IF EXISTS] [CASCADE]`,`TRUNCATE TABLE [RESTART IDENTITY]`,`SHOW DATABASES`,`SHOW TABLES`,`SHOW RELATIONS`,`SHOW SESSIONS`,`DESCRIBE` |

### Native XSA Pre-Lexer Directives

* **`BULK`:** Matrix-driven high-speed batch ingestion (`INSERT BULK INTO tbl VALUES (*)`, `Array(Range.Value2)`).
* **`NO_MATRIX`:** Executes queries without allocating return matrices in RAM.
* **`AI_FIELD(col)` & `AI_PRESERVE(TRUE|FALSE)`:** Overrides or preserves auto-increment column behavior during manual/bulk inserts.
* **`OVERWRITE_FORMULAS_CELL(TRUE|FALSE)`:** Formula shield protecting existing `FormulaR1C1` expressions inside calculated columns during updates.
* **`OWN_APP_TABLE`:** Explicit safety authorization required when querying or mutating tables hosted inside the Add-in's own workbook.
* **`VERSION()`:** Returns engine build and architecture metadata.

---

## Native SQL Cryptography (`CHRTRAN` & `ENCDEC`)

XSAEngine embeds **two native cryptographic engines** directly callable inside `INSERT`, `UPDATE`, `SELECT`, and `WHERE` statements:

| Feature | `CHRTRAN` (Polymorphic Cipher Engine) | `ENCDEC` (Deterministic XOR Stream) |
| :--- | :--- | :--- |
| **SQL Syntax** | `CHRTRAN('ENC' | 'DEC', val, [key], [type], [pos], [len])` \| `ENCDEC('ENC' \| 'DEC', val, [key])` \|
| **Operating Modes** | **`DYNAMIC`** (default): Self-contained encrypted payload with auto-generated random key, **Codec A** 9-char encrypted header, and **Codec B** 3-char printable ASCII blocks (`LEFT`, `RIGHT`, or `RANDOM` key embedding). **`STATIC`**: Cyclic byte-shift cipher using a fixed key. | **Deterministic Hex Stream**: XOR stream cipher outputting uppercase hexadecimal strings using `CipherKey` or a custom inline key. |
| **Best Use Case** | Maximum confidentiality for sensitive PII, credentials, and multi-tenant records where identical plaintexts must produce distinct ciphertexts. | Deterministic tokenization where exact-match lookups in `WHERE` clauses (`WHERE ENCDEC('DEC', col) = 'Valeria'`) are required. |

---

## SkyGuard Safety Suite & Regional Sanitization SDK

### SkyGuard 3-Tier Audit (`mod_xsa_dump.bas`)

Before writing a single cell to Excel, SkyGuard inspects the target workbook, worksheet, and destination range:

* Blocks accidental overwrites on protected sheets, merged cells, dynamic array **Spill** ranges, and legacy CSE formulas.
* Automatically detects active `AutoFilter` states and `ListObject.ShowTotals` rows, suspending them cleanly prior to batch injection and restoring them intact afterward.

### Regional Sanitization SDK (`XSAEngine.cls`)

Eliminates locale headaches (`,` vs `.` decimal separators, regional date formats, and Excel cell errors like `#N/A` or `#DIV/0!`) when building dynamic SQL strings:

```vb
' Safe regardless of whether cell B5 displays "3.200,50", "3200.50", or is empty:
strSql = "SELECT * FROM sales WHERE amount >= " & oEngine.XSAToDouble(Range("B5").Value) & _
         " AND customer = " & oEngine.XSAToString("Linda O'Connor")
```

Available helpers: `XSAToDouble`, `XSAToString`, `XSAToDate`, `XSAToBoolean`, and `XSAToValue`.

---

## Execution Gallery

| Master DBMS Catalog (`sht_xsa_dbms`) | Physical Tables & `CHRTRAN` Cipher (`sht_sales`) |
| :---: | :---: |
| Master DBMS Catalog |
| *Normalized 5-table system catalog (`dbs`, `reg`, `rel`, `ses`, `usr`) hosted in `xlSheetVeryHidden`.* | *Auto-generated `customers` & `orders` tables showing `CHRTRAN` polymorphic ciphertext.* |

| Multi-CTE Executive Report + `ENCDEC` | Multi-Table Relational Schema (Free Mode) |
| :---: | :---: |
| Executive Report |
| *Styled `ListObject` dumped via SkyGuard from chained CTEs, `UNION ALL`, `ROW_NUMBER()`, and `ENCDEC`.* | *Five standard `ListObject` tables queried simultaneously without DBMS registration.* |

---

## Running the Integration Test Suite

Import the standard modules from `dev/arch-structure/xsaengine/examples/` into a test workbook alongside the 4 core files in `dis/`, open the **Immediate Window (`Ctrl + G`)**, and run:

* `RunAllXSAIntegrationTests` & `RunAllXSAIntegrationTests_Part2` — Validates DBMS auto-bootstrap, DDL, `FK` cascades, `CHRTRAN`, Copy-on-Write Rollback, and RBAC sessions.
* `RunAllEnterpriseInsertTests` — Executes 15 progressive `INSERT` scenarios (bulk matrices, scalar functions, `CASE WHEN`, `CTE -> INSERT`).
* `TestSuiteSelect` — Runs 49 analytical queries (`JOIN`, `GROUP BY`, `HAVING`, `ROW_NUMBER()`, `UNION`, `WITH`, RegEx `LIKE`).
* `RunAllEnterpriseUpdateTests` & `RunAllEnterpriseDeleteTests` — Validates comma-separated bulk predicates, `NULL` resilience, and `ENCDEC` filters.

---

## Colaborative work

* [**Colaborating terms**](CONTRIBUTING.md).
* [**Code of conduct**](CODE_OF_CONDUCT.md).

---

## Materiales

* **Book:** [XSAEngine + Manual API](docs/project-book/xsaengine-v100-book-en.pdf)
* **Webpage:** [XSAEngine Webpage](https://roccouu.github.io/xsaengine/docs/project-web/index.html)

---

## Author & License

* **By:** [Roberto Carlos Romay Medina (*Roccou*)](<https://www.linkedin.com/in/roberto-carlos-romay-medina/>)
* [**E-mail:** <rocky.romay@gmail.com>](mailto:rocky.romay@gmail.com)
* **License:** Distributed under [MIT License](LICENSE.md).
* **Potosí, Bolivia**
