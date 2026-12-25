/* ==========================================================================
   XSAEngine v1.0.0 — Bilingual Dictionary (English / Spanish)
   ========================================================================== */
(function (w) {
  'use strict';

  w.XSA_I18N = {
    en: {
      nav: {
        modes: 'Dual Modes',
        arch: 'Architecture',
        sql: 'SQL & Directives',
        crypto: 'Cryptography',
        api: 'API Explorer',
        book: 'Manual v1.0.0',
        downloadBtn: 'Download Manual',
        themeDark: 'Dark',
        themeLight: 'Light'
      },
      hero: {
        pill: '100% Pure VBA 7.1 • Zero External COM • Windows & macOS (32/64-Bit)',
        title: 'In-Memory Relational SQL & Multi-DB DBMS for Excel',
        subtitle: 'Engineered natively in Vanilla VBA without ADO, DAO, Scripting.Dictionary, or ACE/Jet drivers. Query Excel ListObjects ad-hoc or deploy full relational databases with foreign key cascades, Copy-on-Write transactions, and SQL encryption.',
        ctaBook: 'Download Documentation Book v1.0.0',
        ctaCode: 'Explore Operating Modes',
        metrics: [
          { value: '0 COM', label: 'External Dependencies' },
          { value: '4 Files', label: 'Frost Atomic Modules' },
          { value: '2 Engines', label: 'CHRTRAN & ENCDEC Crypto' },
          { value: 'ACID CoW', label: 'O(1) LIFO Rollbacks' }
        ]
      },
      modes: {
        kicker: 'Dual Operating Modes',
        title: 'One Engine, Two Execution Paradigms',
        desc: 'Switch seamlessly between zero-setup queries on standard Excel tables and a full multi-database relational engine hosted inside your workbook or .xlam Add-in.',
        tabFree: 'Free Mode (Ad-Hoc ListObjects)',
        tabDbms: 'DBMS Mode (DDL, FK, TX & RBAC)',
        copyBtn: 'Copy VBA',
        copiedBtn: 'Copied!',
        freeMeta: 'DemoFreeModeAnalytics.bas — Multi-CTE + UNION ALL + Window + SkyGuard Dump',
        freeCaption: 'Operates directly on standard Excel.ListObject tables across any open workbook ([Workbook.xlsx]Sheet!Table) with zero catalog setup.',
        freeCode: [
          "Public Sub DemoFreeModeAnalytics()",
          "     Dim oEngine As XSAEngine",
          "     Dim oRst As XSARecordset",
          "     Dim strSql As String",
          "",
          "     Set oEngine = New XSAEngine",
          "     Let oEngine.SilenceMode = True",
          "",
          "     Let strSql = _",
          "          \"WITH ConsolidatedSales AS (\" & _",
          "          \"    SELECT 'North' AS Region, client_id, product_id, total_sale FROM sales_north \" & _",
          "          \"    UNION ALL \" & _",
          "          \"    SELECT 'South' AS Region, client_id, product_id, total_sale FROM sales_south\" & _",
          "          \"), ClientSummary AS (\" & _",
          "          \"    SELECT client_id, COUNT(DISTINCT product_id) AS ProductMix, SUM(total_sale) AS Revenue \" & _",
          "          \"    FROM ConsolidatedSales GROUP BY client_id HAVING SUM(total_sale) >= 300\" & _",
          "          \") \" & _",
          "          \"SELECT u.full_name AS Client, ENCDEC('ENC', u.email) AS ProtectedEmail, \" & _",
          "          \"       cs.ProductMix, cs.Revenue, ROW_NUMBER() OVER (ORDER BY cs.Revenue DESC) AS VIPRank \" & _",
          "          \"FROM ClientSummary cs INNER JOIN users u ON cs.client_id = u.id ORDER BY VIPRank ASC\"",
          "",
          "     If oEngine.XSAGet(strSql) Then",
          "          Set oRst = oEngine.GetRecordsetItem(1&)",
          "          Call oRst.DumpToRange(Sheet1.Range(\"A1\"), , xsaAsListObject, , xsaTblStyleLight1, , , xsaSilentOverwrite)",
          "     End If",
          "",
          "     Set oRst = Nothing",
          "     Set oEngine = Nothing",
          "End Sub"
        ].join("\n"),
        dbmsMeta: 'DemoDBMSLifecycle.bas — Auto-Bootstrap + FK Cascades + CHRTRAN + Rollback + RBAC',
        dbmsCaption: 'Manages isolated databases inside a hidden system catalog (sht_xsa_dbms in xlSheetVeryHidden) with referential integrity, Copy-on-Write snapshots, and role locks.',
        dbmsCode: [
          "Public Sub DemoDBMSLifecycle()",
          "     Dim oDb As XSAEngine",
          "     Dim oRst As XSARecordset",
          "",
          "     Set oDb = New XSAEngine",
          "     Let oDb.SilenceMode = True",
          "",
          "     ' 1. Auto-bootstrap Master Catalog & Create Database",
          "     Call oDb.XSADBCreate(\"CREATE DATABASE sales_db SHEET('sht_sales') VISIBLE\")",
          "",
          "     ' 2. DDL Schema with PK, Auto-Increment (AI) & Inline Foreign Key Cascades",
          "     Call oDb.XSATableCreate( _",
          "          \"CREATE TABLE customers (id LONG PK AI, name STRING NOT NULL, status STRING DEFAULT 'ACTIVE'); \" & _",
          "          \"CREATE TABLE orders (order_id LONG PK AI, cust_id LONG NOT NULL FK(customers.id ON UPDATE CASCADE ON DELETE RESTRICT), total DOUBLE NOT NULL)\")",
          "",
          "     ' 3. Insert with Polymorphic Dynamic Encryption (CHRTRAN)",
          "     Call oDb.XSASet( _",
          "          \"INSERT INTO customers (name) VALUES (CHRTRAN('ENC', 'Acme Corp')); \" & _",
          "          \"INSERT INTO orders (cust_id, total) VALUES (1, 1250.50)\")",
          "",
          "     ' 4. Copy-on-Write ACID Transaction with O(1) Rollback",
          "     If oDb.XSATransaction(xsaTransBegin) Then",
          "          Call oDb.XSAUpd(\"UPDATE orders SET total = 9999.99 WHERE order_id = 1\")",
          "          Call oDb.XSATransaction(xsaTransRollback)",
          "     End If",
          "",
          "     ' 5. Role-Based Access Control (RBAC)",
          "     Call oDb.XSASesRegisterUser(\"auditor_ro\", \"Pass123\", \"READ_ONLY\", \"sales_db\")",
          "     If oDb.XSASesOpenSession(\"auditor_ro\", \"Pass123\") Then",
          "          Call oDb.XSADBUse(\"sales_db\")",
          "          Debug.Print oDb.XSADel(\"DELETE FROM orders\") ' -> False (Blocked by READ_ONLY)",
          "          Call oDb.XSASesCloseSession",
          "     End If",
          "",
          "     Set oRst = Nothing",
          "     Set oDb = Nothing",
          "End Sub"
        ].join("\n")
      },
      arch: {
        kicker: 'Frost Atomic Architecture',
        title: 'Four Modular Vanilla VBA Files',
        desc: 'Designed with strict separation of concerns, deterministic memory cleanup (Erase / Set = Nothing), flat booPass cascades, and 3-tier SkyGuard worksheet protection.',
        cards: [
          {
            file: 'XSAEngine.cls',
            badge: 'Class Module',
            title: 'Core Engine & Public Facade (XSA*)',
            desc: 'Houses the Pre-Lexer, SQL Tokenizer, RAM Execution Engine, DBMS Catalog Manager, Copy-on-Write Transaction Engine (XSA_TX_V2), RBAC Manager, CHRTRAN/ENCDEC Crypto, and Regional SDK.'
          },
          {
            file: 'XSARecordset.cls',
            badge: 'Class Module',
            title: 'Autonomous Result Container',
            desc: 'Implements an ADODB-like cursor (MoveFirst, MoveNext, MovePrevious, MoveLast, MoveTo, BOF, EOF, GetFieldValue), query telemetry, and stateless worksheet dumping delegation.'
          },
          {
            file: 'mod_xsa_dump.bas',
            badge: 'Private Module',
            title: 'Publisher Engine & SkyGuard Suite',
            desc: 'Executes single and batch worksheet dumps with collision avoidance and 3-tier preventive auditing (Workbook, Sheet, Range), suspending and restoring AutoFilters and Totals.'
          },
          {
            file: 'mod_xsa_rst.bas',
            badge: 'Public Module',
            title: 'Lightweight UDT Data Contract',
            desc: 'Defines the public TXSARecordset User-Defined Type for ultra-fast stack/array execution (xsaAsStructure) without class instantiation overhead.'
          }
        ],
        diag1Label: 'Figure 1: XSAEngine Execution Pipeline & Modular Architecture',
        diag2Label: 'Figure 2: Master DBMS Catalog Schema (sht_xsa_dbms — xlSheetVeryHidden)'
      },
      sql: {
        kicker: 'SQL Grammar & Native Directives',
        title: 'Complete Relational & Analytical Power',
        desc: 'From Hash Equi-Joins O(N+M) and recursive CTEs to comma-separated bulk predicates and formula-shielding pre-lexer directives.',
        categories: [
          {
            title: 'DQL & Query Engine (XSAGet)',
            tokens: ['SELECT', 'DISTINCT', 'TOP N', 'LIMIT N', 'WITH (CTEs)', 'INNER JOIN', 'LEFT JOIN', 'RIGHT JOIN', 'FULL OUTER JOIN', 'CROSS JOIN', 'WHERE', 'GROUP BY', 'HAVING', 'ORDER BY', 'UNION', 'UNION ALL']
          },
          {
            title: 'Window, Aggregates & Scalar',
            tokens: ['ROW_NUMBER() OVER', 'PARTITION BY', 'SUM', 'COUNT', 'COUNT(DISTINCT)', 'AVG', 'MIN', 'MAX', 'CASE WHEN', 'COALESCE', 'NULLIF', 'CONCAT', 'UPPER / LOWER', 'TRIM / LEN', 'SUBSTRING', 'ROUND / YEAR', 'LIKE (SQL + RegEx)']
          },
          {
            title: 'DML, DDL & XSA Directives',
            tokens: ['INSERT INTO VALUES', 'INSERT INTO SELECT', 'INSERT BULK', 'UPDATE SET', 'WHERE id=1,id=5', 'DELETE FROM', 'CREATE DATABASE', 'CREATE TABLE (PK AI)', 'FK CASCADE/RESTRICT', 'ALTER / DROP / TRUNCATE', 'SHOW TABLES/RELATIONS', 'BULK', 'NO_MATRIX', 'AI_FIELD()', 'OVERWRITE_FORMULAS_CELL', 'OWN_APP_TABLE']
          }
        ]
      },
      crypto: {
        kicker: 'Native SQL Cryptography',
        title: 'Two Built-In Encryption Engines Callable Inside SQL',
        desc: 'Protect PII, credentials, and multi-tenant data directly within INSERT, UPDATE, SELECT, and WHERE clauses with zero external libraries.',
        chrtranBadge: 'Polymorphic Cipher Engine',
        chrtranTitle: 'CHRTRAN (Dynamic & Static Modes)',
        chrtranSyntax: "CHRTRAN('ENC'|'DEC', val, [key], [type], [pos], [len])",
        chrtranDesc: 'Default DYNAMIC mode produces self-contained payloads with auto-generated random keys, a 9-char Codec A encrypted header, and 3-char printable ASCII Codec B blocks (key embedded at LEFT, RIGHT, or RANDOM). Identical plaintexts yield distinct ciphertexts.',
        encdecBadge: 'Deterministic Hex Stream',
        encdecTitle: 'ENCDEC (XOR Cipher Stream)',
        encdecSyntax: "ENCDEC('ENC'|'DEC', val, [key])",
        encdecDesc: 'Deterministic XOR stream cipher outputting uppercase hexadecimal strings using CipherKey or a custom inline key. Ideal for deterministic tokenization when exact-match lookups in WHERE clauses are required.'
      },
      api: {
        kicker: 'Public Interface Reference',
        title: 'Live API Explorer',
        desc: 'Filter methods, properties, and SDK helpers across XSAEngine, XSARecordset, and SkyGuard.',
        placeholder: 'Search method or keyword (e.g., XSAGet, CHRTRAN, Trans, Dump, XSAToDouble)...',
        emptyMsg: 'No API members matched your filter.',
        items: [
          { sig: 'XSAGet(strSql, [ReturnMode]) As Boolean', desc: 'Executes single or semicolon-batched SELECT, WITH CTE, UNION, or SHOW/DESCRIBE statements.' },
          { sig: 'XSASet(strSql, [BulkMatrices]) As Boolean', desc: 'Executes INSERT INTO ... VALUES, INSERT INTO ... SELECT, or matrix-driven INSERT BULK batches.' },
          { sig: 'XSAUpd(strSql, [BulkMatrices]) As Boolean', desc: 'Executes standard UPDATE, comma-separated bulk predicates (WHERE id=1,id=5), or wildcard UPDATE BULK.' },
          { sig: 'XSADel(strSql) As Boolean', desc: 'Executes DELETE FROM statements with alias support, comma predicates, and FK cascade checks.' },
          { sig: 'XSADBCreate(strSql) / XSADBUse(strDB) / XSADBDrop(...)', desc: 'Creates, activates, and drops isolated databases inside the hidden sht_xsa_dbms catalog.' },
          { sig: 'XSATableCreate(strSql) / XSATableAlter / XSATableDrop', desc: 'Executes DDL statements with LONG, DOUBLE, STRING, DATE, BOOL, PK, AI, NOT NULL, DEFAULT, and FK rules.' },
          { sig: 'XSATransaction(Action As enumXSATransactionAction) As Boolean', desc: 'Controls Copy-on-Write ACID transactions (xsaTransBegin, xsaTransRegister, xsaTransCommit, xsaTransRollback).' },
          { sig: 'XSASesRegisterUser / XSASesOpenSession / XSASesCloseSession', desc: 'Manages RBAC users (SYSADMIN, DB_OWNER, READ_WRITE, READ_ONLY) and TTL-guarded sessions.' },
          { sig: 'XSADumpBatchToRange(TargetRange, ...)', desc: 'Dumps all queued Recordsets to Excel ranges or styled ListObjects via SkyGuard 3-tier safety.' },
          { sig: 'oRst.DumpToRange(TargetRange, ...)', desc: 'Dumps an individual XSARecordset instance with collision control (Ask, SilentOverwrite, Abort).' },
          { sig: 'GetRecordset() / GetRecordsetItem(idx) / GetRecordsetsStructure()', desc: 'Retrieves result cursors as XSARecordset objects or zero-overhead TXSARecordset UDT arrays.' },
          { sig: 'XSAToDouble / XSAToString / XSAToDate / XSAToBoolean / XSAToValue', desc: 'Regional Sanitization SDK normalizing locale decimals, quotes, ISO dates, and Excel cell errors.' }
        ]
      },
      book: {
        kicker: 'Official Engineering Reference',
        title: 'XSAEngine v1.0.0 — Complete Documentation Book',
        desc: 'Dive deep into the Frost Atomic standard, BNF SQL grammar, Copy-on-Write transaction internals, CHRTRAN Codec A/B specification, SkyGuard safety rules, and complete API reference.',
        cta: 'Download Documentation Book (v1.0.0)'
      },
      footer: {
        copy: '© 2026 Roberto Carlos Romay Medina (Roccou) — Potosí, Bolivia. MIT License.',
        powered: 'UI Powered by Rocfor.js v1.0.0',
        githubRepo: 'XSAEngine GitHub',
        rocforRepo: 'Rocfor.js GitHub',
        readmeEn: 'README (EN)',
        readmeEs: 'README (ES)'
      }
    },
    es: {
      nav: {
        modes: 'Doble Modo',
        arch: 'Arquitectura',
        sql: 'SQL y Directivas',
        crypto: 'Criptografía',
        api: 'Explorador API',
        book: 'Manual v1.0.0',
        downloadBtn: 'Descargar Manual',
        themeDark: 'Oscuro',
        themeLight: 'Claro'
      },
      hero: {
        pill: '100% VBA 7.1 Puro • Cero COM Externos • Windows y macOS (32/64-Bit)',
        title: 'Motor SQL Relacional en Memoria y DBMS Multi-BD para Excel',
        subtitle: 'Diseñado nativamente en VBA Vanilla sin ADO, DAO, Scripting.Dictionary ni controladores ACE/Jet. Consulta tablas ListObject al instante o despliega bases de datos relacionales completas con claves foráneas en cascada, transacciones Copy-on-Write y cifrado SQL.',
        ctaBook: 'Descargar Libro Documental v1.0.0',
        ctaCode: 'Explorar Modos de Operación',
        metrics: [
          { value: '0 COM', label: 'Dependencias Externas' },
          { value: '4 Archivos', label: 'Módulos Frost Atomic' },
          { value: '2 Motores', label: 'Cifrado CHRTRAN y ENCDEC' },
          { value: 'ACID CoW', label: 'Rollbacks LIFO en O(1)' }
        ]
      },
      modes: {
        kicker: 'Doble Modo de Operación',
        title: 'Un Motor, Dos Paradigmas de Ejecución',
        desc: 'Alterna sin fricción entre consultas inmediatas sobre tablas estándar de Excel y un motor relacional multi-base de datos completo alojado dentro de tu libro o complemento .xlam.',
        tabFree: 'Modo Libre (ListObjects Ad-Hoc)',
        tabDbms: 'Modo DBMS (DDL, FK, TX y RBAC)',
        copyBtn: 'Copiar VBA',
        copiedBtn: '¡Copiado!',
        freeMeta: 'DemoFreeModeAnalytics.bas — Multi-CTE + UNION ALL + Ventana + Volcado SkyGuard',
        freeCaption: 'Opera directamente sobre tablas estándar Excel.ListObject en cualquier libro abierto ([Libro.xlsx]Hoja!Tabla) sin configuración previa de catálogo.',
        freeCode: [
          "Public Sub DemoFreeModeAnalytics()",
          "     Dim oEngine As XSAEngine",
          "     Dim oRst As XSARecordset",
          "     Dim strSql As String",
          "",
          "     Set oEngine = New XSAEngine",
          "     Let oEngine.SilenceMode = True",
          "",
          "     Let strSql = _",
          "          \"WITH ConsolidatedSales AS (\" & _",
          "          \"    SELECT 'Norte' AS Region, client_id, product_id, total_sale FROM sales_north \" & _",
          "          \"    UNION ALL \" & _",
          "          \"    SELECT 'Sur' AS Region, client_id, product_id, total_sale FROM sales_south\" & _",
          "          \"), ClientSummary AS (\" & _",
          "          \"    SELECT client_id, COUNT(DISTINCT product_id) AS ProductMix, SUM(total_sale) AS Revenue \" & _",
          "          \"    FROM ConsolidatedSales GROUP BY client_id HAVING SUM(total_sale) >= 300\" & _",
          "          \") \" & _",
          "          \"SELECT u.full_name AS Client, ENCDEC('ENC', u.email) AS ProtectedEmail, \" & _",
          "          \"       cs.ProductMix, cs.Revenue, ROW_NUMBER() OVER (ORDER BY cs.Revenue DESC) AS VIPRank \" & _",
          "          \"FROM ClientSummary cs INNER JOIN users u ON cs.client_id = u.id ORDER BY VIPRank ASC\"",
          "",
          "     If oEngine.XSAGet(strSql) Then",
          "          Set oRst = oEngine.GetRecordsetItem(1&)",
          "          Call oRst.DumpToRange(Sheet1.Range(\"A1\"), , xsaAsListObject, , xsaTblStyleLight1, , , xsaSilentOverwrite)",
          "     End If",
          "",
          "     Set oRst = Nothing",
          "     Set oEngine = Nothing",
          "End Sub"
        ].join("\n"),
        dbmsMeta: 'DemoDBMSLifecycle.bas — Auto-Bootstrap + Cascadas FK + CHRTRAN + Rollback + RBAC',
        dbmsCaption: 'Administra bases de datos aisladas dentro de un catálogo oculto del sistema (sht_xsa_dbms en xlSheetVeryHidden) con integridad referencial, snapshots Copy-on-Write y bloqueo por roles.',
        dbmsCode: [
          "Public Sub DemoDBMSLifecycle()",
          "     Dim oDb As XSAEngine",
          "     Dim oRst As XSARecordset",
          "",
          "     Set oDb = New XSAEngine",
          "     Let oDb.SilenceMode = True",
          "",
          "     ' 1. Inicialización automática del Catálogo Maestro y creación de BD",
          "     Call oDb.XSADBCreate(\"CREATE DATABASE sales_db SHEET('sht_sales') VISIBLE\")",
          "",
          "     ' 2. Esquema DDL con PK, Autoincremental (AI) y Claves Foráneas en Cascada",
          "     Call oDb.XSATableCreate( _",
          "          \"CREATE TABLE customers (id LONG PK AI, name STRING NOT NULL, status STRING DEFAULT 'ACTIVE'); \" & _",
          "          \"CREATE TABLE orders (order_id LONG PK AI, cust_id LONG NOT NULL FK(customers.id ON UPDATE CASCADE ON DELETE RESTRICT), total DOUBLE NOT NULL)\")",
          "",
          "     ' 3. Inserción con Cifrado Polimórfico Dinámico (CHRTRAN)",
          "     Call oDb.XSASet( _",
          "          \"INSERT INTO customers (name) VALUES (CHRTRAN('ENC', 'Acme Corp')); \" & _",
          "          \"INSERT INTO orders (cust_id, total) VALUES (1, 1250.50)\")",
          "",
          "     ' 4. Transacción ACID Copy-on-Write con Rollback en O(1)",
          "     If oDb.XSATransaction(xsaTransBegin) Then",
          "          Call oDb.XSAUpd(\"UPDATE orders SET total = 9999.99 WHERE order_id = 1\")",
          "          Call oDb.XSATransaction(xsaTransRollback)",
          "     End If",
          "",
          "     ' 5. Control de Acceso Basado en Roles (RBAC)",
          "     Call oDb.XSASesRegisterUser(\"auditor_ro\", \"Pass123\", \"READ_ONLY\", \"sales_db\")",
          "     If oDb.XSASesOpenSession(\"auditor_ro\", \"Pass123\") Then",
          "          Call oDb.XSADBUse(\"sales_db\")",
          "          Debug.Print oDb.XSADel(\"DELETE FROM orders\") ' -> False (Bloqueado por READ_ONLY)",
          "          Call oDb.XSASesCloseSession",
          "     End If",
          "",
          "     Set oRst = Nothing",
          "     Set oDb = Nothing",
          "End Sub"
        ].join("\n")
      },
      arch: {
        kicker: 'Arquitectura Frost Atomic',
        title: 'Cuatro Archivos Modulares en VBA Vanilla',
        desc: 'Diseñado con estricta separación de responsabilidades, limpieza determinista de memoria (Erase / Set = Nothing), flujo plano booPass y protección de hojas SkyGuard en 3 niveles.',
        cards: [
          {
            file: 'XSAEngine.cls',
            badge: 'Módulo de Clase',
            title: 'Núcleo del Motor y Fachada Pública (XSA*)',
            desc: 'Contiene el Pre-Lexer, Tokenizador SQL, Motor de Ejecución en RAM, Gestor de Catálogo DBMS, Motor Transaccional Copy-on-Write (XSA_TX_V2), Gestor RBAC, Criptografía CHRTRAN/ENCDEC y SDK Regional.'
          },
          {
            file: 'XSARecordset.cls',
            badge: 'Módulo de Clase',
            title: 'Contenedor Autónomo de Resultados',
            desc: 'Implementa un cursor estilo ADODB (MoveFirst, MoveNext, MovePrevious, MoveLast, MoveTo, BOF, EOF, GetFieldValue), telemetría de consulta y delegación sin estado para volcado.'
          },
          {
            file: 'mod_xsa_dump.bas',
            badge: 'Módulo Privado',
            title: 'Equipo Publicista y Suite SkyGuard',
            desc: 'Ejecuta volcados individuales y por lotes con evasión de colisiones y auditoría preventiva en 3 niveles (Libro, Hoja, Rango), suspendiendo y restaurando AutoFilters y Totales.'
          },
          {
            file: 'mod_xsa_rst.bas',
            badge: 'Módulo Público',
            title: 'Contrato de Datos Ligero (UDT)',
            desc: 'Define la estructura pública TXSARecordset para ejecución ultrarrápida orientada a pilas/arreglos (xsaAsStructure) sin sobrecarga de instanciación de objetos.'
          }
        ],
        diag1Label: 'Figura 1: Pipeline de Ejecución y Arquitectura Modular de XSAEngine',
        diag2Label: 'Figura 2: Esquema del Catálogo Maestro DBMS (sht_xsa_dbms — xlSheetVeryHidden)'
      },
      sql: {
        kicker: 'Gramática SQL y Directivas Nativas',
        title: 'Potencia Relacional y Analítica Completa',
        desc: 'Desde Hash Equi-Joins O(N+M) y CTEs recursivos hasta predicados masivos separados por coma y directivas pre-lexer que blindan fórmulas.',
        categories: [
          {
            title: 'DQL y Motor de Consultas (XSAGet)',
            tokens: ['SELECT', 'DISTINCT', 'TOP N', 'LIMIT N', 'WITH (CTEs)', 'INNER JOIN', 'LEFT JOIN', 'RIGHT JOIN', 'FULL OUTER JOIN', 'CROSS JOIN', 'WHERE', 'GROUP BY', 'HAVING', 'ORDER BY', 'UNION', 'UNION ALL']
          },
          {
            title: 'Ventana, Agregación y Escalares',
            tokens: ['ROW_NUMBER() OVER', 'PARTITION BY', 'SUM', 'COUNT', 'COUNT(DISTINCT)', 'AVG', 'MIN', 'MAX', 'CASE WHEN', 'COALESCE', 'NULLIF', 'CONCAT', 'UPPER / LOWER', 'TRIM / LEN', 'SUBSTRING', 'ROUND / YEAR', 'LIKE (SQL + RegEx)']
          },
          {
            title: 'DML, DDL y Directivas XSA',
            tokens: ['INSERT INTO VALUES', 'INSERT INTO SELECT', 'INSERT BULK', 'UPDATE SET', 'WHERE id=1,id=5', 'DELETE FROM', 'CREATE DATABASE', 'CREATE TABLE (PK AI)', 'FK CASCADE/RESTRICT', 'ALTER / DROP / TRUNCATE', 'SHOW TABLES/RELATIONS', 'BULK', 'NO_MATRIX', 'AI_FIELD()', 'OVERWRITE_FORMULAS_CELL', 'OWN_APP_TABLE']
          }
        ]
      },
      crypto: {
        kicker: 'Criptografía Nativa en SQL',
        title: 'Dos Motores de Cifrado Invocables Dentro de SQL',
        desc: 'Protege información sensible (PII), credenciales y datos multi-tenant directamente dentro de cláusulas INSERT, UPDATE, SELECT y WHERE sin librerías externas.',
        chrtranBadge: 'Motor Criptográfico Polimórfico',
        chrtranTitle: 'CHRTRAN (Modos Dinámico y Estático)',
        chrtranSyntax: "CHRTRAN('ENC'|'DEC', val, [key], [type], [pos], [len])",
        chrtranDesc: 'El modo DYNAMIC por defecto genera paquetes autocontenidos con claves aleatorias, cabecera cifrada con Codec A de 9 caracteres y bloques ASCII imprimibles Codec B de 3 caracteres (clave embebida en LEFT, RIGHT o RANDOM). Textos planos idénticos producen textos cifrados distintos.',
        encdecBadge: 'Flujo Hexadecimal Determinista',
        encdecTitle: 'ENCDEC (Flujo Cifrado XOR)',
        encdecSyntax: "ENCDEC('ENC'|'DEC', val, [key])",
        encdecDesc: 'Cifrado de flujo XOR determinista que genera cadenas hexadecimales en mayúsculas usando CipherKey o una clave personalizada en línea. Ideal para tokenización determinista cuando se requieren búsquedas por igualdad exacta en WHERE.'
      },
      api: {
        kicker: 'Referencia de Interfaz Pública',
        title: 'Explorador Interactivo de API',
        desc: 'Filtra métodos, propiedades y funciones auxiliares del SDK en XSAEngine, XSARecordset y SkyGuard.',
        placeholder: 'Buscar método o palabra clave (ej. XSAGet, CHRTRAN, Trans, Dump, XSAToDouble)...',
        emptyMsg: 'Ningún miembro de la API coincide con tu búsqueda.',
        items: [
          { sig: 'XSAGet(strSql, [ReturnMode]) As Boolean', desc: 'Ejecuta sentencias SELECT, WITH CTE, UNION o SHOW/DESCRIBE individuales o en lote separado por punto y coma.' },
          { sig: 'XSASet(strSql, [BulkMatrices]) As Boolean', desc: 'Ejecuta INSERT INTO ... VALUES, INSERT INTO ... SELECT o cargas matriciales masivas INSERT BULK.' },
          { sig: 'XSAUpd(strSql, [BulkMatrices]) As Boolean', desc: 'Ejecuta UPDATE estándar, predicados masivos por coma (WHERE id=1,id=5) o mutaciones comodín UPDATE BULK.' },
          { sig: 'XSADel(strSql) As Boolean', desc: 'Ejecuta sentencias DELETE FROM con soporte de alias, predicados por coma y validación de cascadas FK.' },
          { sig: 'XSADBCreate(strSql) / XSADBUse(strDB) / XSADBDrop(...)', desc: 'Crea, activa y elimina bases de datos aisladas dentro del catálogo oculto sht_xsa_dbms.' },
          { sig: 'XSATableCreate(strSql) / XSATableAlter / XSATableDrop', desc: 'Ejecuta sentencias DDL con tipos LONG, DOUBLE, STRING, DATE, BOOL, PK, AI, NOT NULL, DEFAULT y reglas FK.' },
          { sig: 'XSATransaction(Action As enumXSATransactionAction) As Boolean', desc: 'Controla transacciones ACID Copy-on-Write (xsaTransBegin, xsaTransRegister, xsaTransCommit, xsaTransRollback).' },
          { sig: 'XSASesRegisterUser / XSASesOpenSession / XSASesCloseSession', desc: 'Administra usuarios RBAC (SYSADMIN, DB_OWNER, READ_WRITE, READ_ONLY) y sesiones protegidas por TTL.' },
          { sig: 'XSADumpBatchToRange(TargetRange, ...)', desc: 'Vuelca todos los Recordsets en cola hacia rangos de Excel o ListObjects estilizados mediante SkyGuard.' },
          { sig: 'oRst.DumpToRange(TargetRange, ...)', desc: 'Vuelca una instancia individual de XSARecordset con control de colisiones (Ask, SilentOverwrite, Abort).' },
          { sig: 'GetRecordset() / GetRecordsetItem(idx) / GetRecordsetsStructure()', desc: 'Recupera cursores de resultados como objetos XSARecordset o arreglos UDT TXSARecordset de cero sobrecarga.' },
          { sig: 'XSAToDouble / XSAToString / XSAToDate / XSAToBoolean / XSAToValue', desc: 'SDK de Sanitización Regional que normaliza decimales locales, comillas, fechas ISO y errores de celda Excel.' }
        ]
      },
      book: {
        kicker: 'Referencia Oficial de Ingeniería',
        title: 'XSAEngine v1.0.0 — Libro Documental Completo',
        desc: 'Profundiza en el estándar Frost Atomic, gramática SQL BNF, arquitectura interna de transacciones Copy-on-Write, especificación de CHRTRAN Codec A/B, reglas de seguridad SkyGuard y referencia completa de API.',
        cta: 'Descargar Libro Documental (v1.0.0)'
      },
      footer: {
        copy: '© 2026 Roberto Carlos Romay Medina (Roccou) — Potosí, Bolivia. Licencia MIT.',
        powered: 'Interfaz impulsada por Rocfor.js v1.0.0',
        githubRepo: 'GitHub XSAEngine',
        rocforRepo: 'GitHub Rocfor.js',
        readmeEn: 'README (EN)',
        readmeEs: 'README (ES)'
      }
    }
  };
})(window);