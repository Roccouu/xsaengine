Attribute VB_Name = "TestSuiteDBMSCRUD"
Option Explicit

' ==============================================================================
' TEST SUITE: FULL EXAMPLE APPLICATIONS
' Optimization block in engine, and recordsets
' ==============================================================================

' ==============================================================================
' MODULE: mod_xsa_test_suite
' Purpose: Automated Integration Test Suite for XSA SQL Engine v2.5+
'          Validates DBMS Multi-DB, DDL/FK, Sessions/RBAC, ChrTran/ENCDEC,
'          Copy-on-Write Transactions, and Batch Dumper.
' ==============================================================================

Public Sub RunAllXSAIntegrationTests()

     Dim oDb As XSAEngine
     Dim oRst As XSARecordset
     Dim lngPassed As Long
     Dim lngFailed As Long

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True

     ' TEST 1: Implicit Master DBMS Auto-Bootstrap & Create DB
     If oDb.XSADBCreate("CREATE DATABASE sales_db SHEET('sht_sales') VISIBLE") And (oDb.ActiveDB = "sales_db") Then
          Let lngPassed = lngPassed + 1&
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] Test 1 CreateDB: " & oDb.ResponseMsg
     End If

     ' TEST 2: DDL CREATE TABLE with PK, AI, NOT NULL, DEFAULT & Inline FK
     If oDb.XSATableCreate( _
          "CREATE TABLE customers (id LONG PK AI, name STRING NOT NULL, status STRING DEFAULT 'ACTIVE'); " & _
          "CREATE TABLE orders (order_id LONG PK AI, cust_id LONG NOT NULL FK(customers.id ON UPDATE CASCADE ON DELETE RESTRICT), total DOUBLE NOT NULL)") Then
          Let lngPassed = lngPassed + 1&
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] Test 2 CreateTable: " & oDb.ResponseMsg
     End If

     ' TEST 3: INSERT with AI auto-seed & SQL-Only CHRTRAN Dynamic Encryption
     If oDb.XSASet( _
          "INSERT INTO customers (name) VALUES (CHRTRAN('ENC', 'Acme Corp')); " & _
          "INSERT INTO orders (cust_id, total) VALUES (1, 1250.50)") Then
          Let lngPassed = lngPassed + 1&
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] Test 3 Insert + CHRTRAN: " & oDb.ResponseMsg
     End If

     ' TEST 4: SELECT with JOIN + CHRTRAN Decrypt + Introspection SHOW TABLES
     If oDb.XSAGet( _
          "SELECT o.order_id, CHRTRAN('DEC', c.name) AS client_name, o.total " & _
          "FROM orders o INNER JOIN customers c ON o.cust_id = c.id; " & _
          "SHOW TABLES") Then
          Set oRst = oDb.GetRecordset(1&)
          If (oRst.LngRecordCount = 1&) And (VBA.CStr(oRst.GetFieldValue("client_name")) = "Acme Corp") Then
               Let lngPassed = lngPassed + 1&
          Else
               Let lngFailed = lngFailed + 1&
               Debug.Print "[FAIL] Test 4 Decrypted value mismatch."
          End If
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] Test 4 Select/Join/Show: " & oDb.ResponseMsg
     End If

     Debug.Print "=== PART 1 SUMMARY | PASSED: " & lngPassed & " | FAILED: " & lngFailed & " ==="
     Set oRst = Nothing
     Set oDb = Nothing

End Sub

' ------------------------------------------------------------------------------
' PART 2/2: Referential Integrity, Copy-on-Write TX, RBAC Sessions & Cleanup
' ------------------------------------------------------------------------------
Public Sub RunAllXSAIntegrationTests_Part2()

     Dim oDb As XSAEngine
     Dim oRst As XSARecordset
     Dim lngPassed As Long
     Dim lngFailed As Long

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Call oDb.XSADBUse("sales_db")

     ' TEST 5: Referential Integrity Guard (ON DELETE RESTRICT must block parent delete)
     If Not oDb.XSADel("DELETE FROM customers WHERE id = 1") Then
          Let lngPassed = lngPassed + 1&
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] Test 5 Expected ON DELETE RESTRICT block."
     End If

     ' TEST 6: Referential Integrity Propagation (ON UPDATE CASCADE must update child FK)
     If oDb.XSAUpd("UPDATE customers SET id = 10 WHERE id = 1") Then
          Call oDb.XSAGet("SELECT cust_id FROM orders WHERE order_id = 1")
          Set oRst = oDb.GetRecordset(1&)
          If VBA.CLng(oRst.GetFieldValue("cust_id")) = 10& Then
               Let lngPassed = lngPassed + 1&
          Else
               Let lngFailed = lngFailed + 1&
               Debug.Print "[FAIL] Test 6 Child FK did not cascade update to 10."
          End If
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] Test 6 Parent UPDATE CASCADE failed: " & oDb.ResponseMsg
     End If

     ' TEST 7: Copy-on-Write Transaction Rollback (O(1) state restoration)
     If oDb.XSATransaction(xsaTransBegin) Then
          Call oDb.XSACRUDReset(xsaResetGET)
          Call oDb.XSAUpd("UPDATE orders SET total = 9999.99 WHERE order_id = 1")
          Call oDb.XSATransaction(xsaTransRollback)
          Call oDb.XSAGet("SELECT total FROM orders WHERE order_id = 1")
          Set oRst = oDb.GetRecordset(1&)
          If VBA.CDbl(oRst.GetFieldValue("total")) = 1250.5 Then
               Let lngPassed = lngPassed + 1&
          Else
               Let lngFailed = lngFailed + 1&
               Debug.Print "[FAIL] Test 7 Transaction Rollback did not restore 1250.50."
          End If
          Debug.Print "[ACUM] Test 7: " & oDb.GetRecordsetsCount
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] Test 7 Begin Transaction failed: " & oDb.ResponseMsg
     End If

     ' TEST 8: RBAC User Registration & READ_ONLY Enforcement + Clean Teardown
     If oDb.XSASesRegisterUser("auditor_ro", "Pass123", "READ_ONLY", "sales_db") Then
          If oDb.XSASesOpenSession("auditor_ro", "Pass123") Then
               Call oDb.XSADBUse("sales_db")
               If Not oDb.XSADel("DELETE FROM orders") Then
                    Let lngPassed = lngPassed + 1&
               Else
                    Let lngFailed = lngFailed + 1&
                    Debug.Print "[FAIL] Test 8 READ_ONLY user was allowed to DELETE."
               End If
               Call oDb.XSASesCloseSession
          End If
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] Test 8 RegisterUser failed: " & oDb.ResponseMsg
     End If

     ' Teardown test database & master catalog cleanly
     Call oDb.XSADBDrop("sales_db", False, True)
     Call oDb.XSADBDrop(VBA.vbNullString, True, True)

     Debug.Print "=== PART 2 SUMMARY | PASSED: " & lngPassed & " | FAILED: " & lngFailed & " ==="
     Set oRst = Nothing
     Set oDb = Nothing

End Sub


Sub Run3()
'     Dim oDb As New XSAEngine: oDb.SilenceMode = True
'     Debug.Print oDb.XSACreateDB("CREATE DATABASE sales_db SHEET('sht_sales') VISIBLE")
'     Debug.Print oDb.XSACreateTable("CREATE TABLE customers (id LONG PK AI, name STRING NOT NULL, status STRING DEFAULT 'ACTIVE')")
'     Debug.Print "Err: " & oDb.ResponseMsg & " | Resp: " & oDb.ResponseMsg

'     Dim oDb As New XSAEngine: oDb.SilenceMode = False
'     Call oDb.XSADropDB("sales_db", False, True)
'     Debug.Print "PRUEBITA 2"
'     Debug.Print oDb.XSACreateDB("CREATE DATABASE sales_db SHEET('sht_sales') VISIBLE")
'     Debug.Print oDb.XSACreateTable("CREATE TABLE customers (id LONG PK AI, name STRING NOT NULL, status STRING DEFAULT 'ACTIVE')")

'     Dim oDb As New XSAEngine: oDb.SilenceMode = False
'     Call oDb.XSADropDB("sales_db", False, True)
'     Dim oDb As New XSAEngine: oDb.SilenceMode = False
'     Call oDb.XSAUseDB("sales_db")
'     Debug.Print "PRUEBITA 2A"
'     Debug.Print oDb.XSASet("INSERT INTO customers (name) VALUES (CHRTRAN('ENC', 'Acme Corp'))")

     Dim oDb As New XSAEngine: oDb.SilentMode = True
     Call oDb.XSADBUse("sales_db")
     If oDb.XSAGet("SELECT id, name, CHRTRAN('DEC', name) AS dec_name FROM customers") Then
          Debug.Print "RAW: [" & oDb.GetRecordset.GetFieldValue("name") & "]"
          Debug.Print "DEC: [" & oDb.GetRecordset.GetFieldValue("dec_name") & "]"
     End If

End Sub


' ----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Master test runner executing 15 progressive INSERT scenarios
'                   on tbl_girls and reporting results to the Immediate Window (Ctrl+G).
'Arguments:         None
' Returns:          None (Sub)
' ----------------------------------------------------------
' Date         Developer      Action
' ----------------------------------------------------------
' 20/11/26     Roccou         Created
' 20/11/26     Gemini         Created under Frost Atomic / Strict VBA / Silent Mode
' ----------------------------------------------------------
Public Sub RunAllEnterpriseInsertTests()

     Const sFn As String = "RunAllEnterpriseInsertTests"
     Dim wbkTest As Excel.Workbook
     Dim wksTest As Excel.Worksheet
     Dim lstGirls As Excel.ListObject
     Dim oIns As XSAEngine
     'Dim oGet As XSAGet
     Dim lngPassed As Long
     Dim lngFailed As Long
     Dim strSql As String

     'PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     'VARIABLES ASIGNATION ZONE --------------------------------
     Let lngPassed = 0&
     Let lngFailed = 0&

     'Set wbkTest = ThisWorkbook
     'Set wksTest = ins_test__fnc_prepare_sandbox_sheet(wbkTest, "XSA_DELETE_SANDBOX")
     'Set lstGirls = ins_test__fnc_seed_girls_table(wksTest)

     Set oIns = New XSAEngine
     'Set oIns.TargetWorkbook = wbkTest
     'Let oIns.CipherKey = "VBA_SQL_KEY_2026"

     Debug.Print "========================================================================="
     Debug.Print " XSA-VBA-SQL ENGINE v7.0 - SUITE DE PRUEBAS INSERT (15 ESCENARIOS)"
     Debug.Print " Tabla Objetivo: tbl_girls(id, name, earns, status, departament)"
     Debug.Print "========================================================================="

     'Sin importar si la celda B5 en Excel muestra "3.200,50" o "3200.50", o está vacía:
     'StrSql = "SELECT * FROM Ventas WHERE Monto >= " & XSAToDouble(Range("B5").Value)
     'Resultado garantizado: "SELECT * FROM Ventas WHERE Monto >= 3200.5"

     ' -------------------------------------------------------------------------
     ' TEST 01 [BASICO]: Insercion posicional completa sin lista de columnas
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls VALUES (1, 'Valeria Mendoza', 3200.50, 1, 2); " & _
                  "INSERT INTO tbl_girls VALUES (1, " & oIns.XSAToString("Linda O'connor") & ", " & oIns.XSAToDouble(Range("I11").Value) & ", 1, 2) AI_FIELD(1)"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 1&, "T01 - Insercion posicional implicita (1 fila)", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 01.1 [BASICO]: Insercion BULK posicional completa sin lista de columnas (con matriz indicada), ai_field en literal
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT BULK INTO tbl_girls VALUES (*) AI_FIELD(1); " & _
                  "INSERT INTO tbl_girls VALUES (1, " & oIns.XSAToString("Linda O'connor") & ", " & oIns.XSAToDouble(Range("I11").Value) & ", 1, 2) AI_FIELD(id)"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 1&, "T01 - Insercion posicional implicita (1 fila)", lngPassed, lngFailed, Array(Hoja2.Range("A2:E7").Value2))
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 02 [BASICO]: Insercion con lista explicita de columnas en orden natural
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status, departament) " & _
                  "VALUES (2, 'Camila Rojas', 2850.00, 'ACTIVE', 'Cochabamba');"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 1&, "T02 - Insercion con columnas explicitas ordenadas", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 03 [BASICO]: Insercion con columnas desordenadas e identificadores entre corchetes []
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO [tbl_girls] ([departament], [name], [id], [status], [earns]) " & _
                  "VALUES ('Santa Cruz', 'Sofia Vargas', 3, 'PROBATION', 1950.75);"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 1&, "T03 - Columnas reordenadas con delimitadores []", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 04 [INTERMEDIO]: Insercion parcial (columnas omitidas quedan vacias) y manejo de NULL
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status) " & _
                  "VALUES (4, 'Lucia Fernandez', NULL, 'PENDING');"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 1&, "T04 - Insercion parcial con literal NULL", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 05 [INTERMEDIO]: Insercion masiva multi-fila (Batch VALUES de 4 registros)
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status, departament) VALUES " & _
                  "(5, 'Andrea Quispe', 4100.00, 'ACTIVE', 'Potosi'), " & _
                  "(6, 'Mariana Torrez', 3650.25, 'ACTIVE', 'Tarija'), " & _
                  "(7, 'Daniela Arce', 2400.00, 'INACTIVE', 'Oruro'), " & _
                  "(8, 'Gabriela Mamani', 4890.80, 'VIP', 'La Paz');"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 4&, "T05 - Insercion Batch multi-fila (4 tuplas)", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 06 [INTERMEDIO]: Escapado de comillas simples ('') y comentarios SQL (-- y /* */)
     ' -------------------------------------------------------------------------
     Let strSql = "/* Comentario de bloque */ INSERT INTO tbl_girls (id, name, earns, status, departament) " & _
                  "VALUES (9, 'Natalia O''Connor', 3100.00, 'ACTIVE', 'Chuquisaca'); -- Comentario de linea"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 1&, "T06 - Comillas simples escapadas y comentarios SQL", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 07 [AVANZADO]: Expresiones aritmeticas y funciones escalares de texto/redondeo
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status, departament) " & _
                  "VALUES (5 + 5, CONCAT(UPPER('paola'), ' ', TRIM('  Salazar  ')), ROUND(2750.456 * 1.15, 2), LOWER('ACTIVE'), UPPER('beni'));"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 1&, "T07 - Aritmetica + CONCAT/UPPER/TRIM/ROUND/LOWER", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 08 [AVANZADO]: Bloques condicionales CASE WHEN ... THEN ... ELSE ... END en VALUES
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status, departament) VALUES " & _
                  "(11, 'Fernanda Siles', 5200.00, CASE WHEN 5200.00 >= 5000 THEN 'PLATINUM' ELSE 'STANDARD' END, 'Santa Cruz'), " & _
                  "(12, 'Jimena Paz', 1800.00, CASE WHEN 1800.00 >= 5000 THEN 'PLATINUM' ELSE 'STANDARD' END, 'Pando');"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 2&, "T08 - Evaluacion CASE WHEN condicional dentro de VALUES", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 09 [AVANZADO]: Cifrado hexadecimal al vuelo ENCDEC('ENC', ...) en columna PII
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status, departament) " & _
                  "VALUES (13, ENCDEC('ENC', 'Claudia Morales'), 3950.00, 'ENCRYPTED', 'Potosi');"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 1&, "T09 - Cifrado stream XOR ENCDEC('ENC', ...) en VALUES", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 10 [EXPERTO]: INSERT INTO ... SELECT con transformacion, filtro WHERE y LIKE RegEx
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status, departament) " & _
                  "SELECT id + 100, CONCAT(name, ' (Bono)'), ROUND(earns * 1.10, 2), 'PROMOTED', departament " & _
                  "FROM tbl_girls WHERE status = 'ACTIVE' AND name LIKE '^[A-M]%';"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 3&, "T10 - INSERT INTO ... SELECT con WHERE + LIKE RegEx", lngPassed, lngFailed)
'Exit Sub
     ' -------------------------------------------------------------------------
     ' TEST 11 [ULTRA-COMPLEJO]: CTE (WITH) + Agregacion GROUP BY + HAVING -> INSERT INTO SELECT
     ' -------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status, departament) " & _
                  "WITH DeptStats AS ( " & _
                  "    SELECT departament, COUNT(*) AS cnt, ROUND(AVG(earns), 2) AS avg_earn " & _
                  "    FROM tbl_girls " & _
                  "    WHERE departament IS NOT NULL AND earns IS NOT NULL " & _
                  "    GROUP BY departament " & _
                  "    HAVING COUNT(*) >= 2 " & _
                  ") " & _
                  "SELECT 500 + ROW_NUMBER() OVER (ORDER BY avg_earn DESC), " & _
                  "       CONCAT('RESUMEN_', UPPER(departament), ' (', cnt, ')'), " & _
                  "       avg_earn, 'KPI_SUMMARY', departament " & _
                  "FROM DeptStats;"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 5&, "T11 - CTE (WITH) + GROUP BY + HAVING + ROW_NUMBER() -> INSERT", lngPassed, lngFailed)
'Exit Sub
     '-------------------------------------------------------------------------
     'TEST 12 [ULTRA-COMPLEJO]: Self-Join + Descifrado ENCDEC('DEC') + UNION ALL -> INSERT
     '-------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns, status, departament) " & _
                  "SELECT 901, CONCAT('DEC:', ENCDEC('DEC', g.name)), g.earns, 'AUDIT_OK', g.departament " & _
                  "FROM tbl_girls g WHERE g.id = 14 " & _
                  "UNION ALL " & _
                  "SELECT 902, CONCAT('TOP:', a.name), a.earns, 'AUDIT_VIP', b.departament " & _
                  "FROM tbl_girls a INNER JOIN tbl_girls b ON a.id = b.id " & _
                  "WHERE a.status = 'VIP';"
     Call ins_test__prc_assert_exec(oIns, strSql, True, 2&, "T12 - Descifrado ENCDEC('DEC') + INNER JOIN + UNION ALL", lngPassed, lngFailed)
'Exit Sub
     '-------------------------------------------------------------------------
     'TEST 13 [DEFENSA NEGATIVA]: Error de conteo columnas vs valores (Modo Silencioso)
     '-------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, name, earns) VALUES (999, 'Error Fila');"
     Call ins_test__prc_assert_exec(oIns, strSql, False, 0&, "T13 - [Negativo] Desajuste conteo columnas vs valores", lngPassed, lngFailed)
'Exit Sub
     '-------------------------------------------------------------------------
     'TEST 14 [DEFENSA NEGATIVA]: Columna inexistente en tbl_girls (Modo Silencioso)
     '-------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_girls (id, columna_fantasma) VALUES (999, 'X');"
     Call ins_test__prc_assert_exec(oIns, strSql, False, 0&, "T14 - [Negativo] Columna inexistente en ListObject", lngPassed, lngFailed)
'Exit Sub
     '-------------------------------------------------------------------------
     'TEST 15 [DEFENSA NEGATIVA]: Tabla destino inexistente (Modo Silencioso)
     '-------------------------------------------------------------------------
     Let strSql = "INSERT INTO tbl_inexistente VALUES (1, 'Test', 100, 'OK', 'La Paz');"
     Call ins_test__prc_assert_exec(oIns, strSql, False, 0&, "T15 - [Negativo] ListObject destino inexistente", lngPassed, lngFailed)
'Exit Sub
     '-------------------------------------------------------------------------
     'VERIFICACION FINAL MEDIANTE clsXSAGet
     '-------------------------------------------------------------------------
     Debug.Print "-------------------------------------------------------------------------"
     If oIns.XSAGet("SELECT COUNT(*) AS total_filas, ROUND(SUM(earns), 2) AS masa_salarial FROM tbl_girls") Then
          Debug.Print " Estado Final tbl_girls -> Filas Totales: " & VBA.CStr(oIns.GetRecordset.DataMatrix(2, 1)) & _
                      " | Suma Earns: " & VBA.CStr(oIns.GetRecordset.DataMatrix(2, 2))
     End If
     Debug.Print " RESUMEN SUITE INSERT: " & VBA.CStr(lngPassed) & " EXITOSOS | " & VBA.CStr(lngFailed) & " FALLIDOS"
     Debug.Print "========================================================================="

EH:  ' CLEANUP ZONE ---------------------------------------------
     Set oIns = Nothing
     'Set oGet = Nothing
     Set lstGirls = Nothing
     Set wksTest = Nothing
     Set wbkTest = Nothing

     If VBA.Err.Number <> 0& Then
          Debug.Print sFn & " -> Unexpected VBA Error: " & VBA.Err.Description
          Call VBA.Err.Clear
     End If

End Sub

' ----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Executes a single INSERT assertion silently and logs pass/fail status
' Arguments:        oIns: Active clsXSAInsert instance
'                   strSql: SQL INSERT statement to execute
'                   booExpectedOk: Expected boolean return value
'                   lngExpectedRows: Expected AffectedRows count
'                   strLabel: Test case descriptive label
'                   lngPassed: ByRef passed counter
'                   lngFailed: ByRef failed counter
' Returns:          None (Sub)
' ----------------------------------------------------------
' Date         Developer      Action
' ----------------------------------------------------------
' 20/11/26     Roccou         Created
' 20/11/26     Gemini         Created under Frost Atomic / Strict VBA / Silent Mode
' ----------------------------------------------------------
Private Sub ins_test__prc_assert_exec(ByRef oIns As XSAEngine, _
                                      ByVal strSql As String, _
                                      ByVal booExpectedOk As Boolean, _
                                      ByVal lngExpectedRows As Long, _
                                      ByVal strLabel As String, _
                                      ByRef lngPassed As Long, _
                                      ByRef lngFailed As Long, _
                                      Optional arr As Variant = Empty)

     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim booActualOk As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     Let booActualOk = oIns.XSASet(strSql, arr)

     If booActualOk = booExpectedOk And oIns.AffectedRowsSet = lngExpectedRows Then
          Let lngPassed = lngPassed + 1&
          Debug.Print "[PASS] " & strLabel & " -> " & oIns.ResponseMsg & VBA.vbNewLine
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] " & strLabel & " | Esperado: (" & VBA.CStr(booExpectedOk) & ", " & VBA.CStr(lngExpectedRows) & _
                      ") | Obtenido: (" & VBA.CStr(booActualOk) & ", " & VBA.CStr(oIns.AffectedRowsSet) & ") -> " & oIns.ResponseMsg & VBA.vbNewLine
     End If
     Debug.Print "[QUERY]: " & strSql

End Sub





Private Sub TestSuiteSelect()

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "TestPrcSuite01_BasicAndVersion"
     Dim XSAE As XSAEngine
     Dim vecMat As Variant
     Dim strSql As String, StrTestTag  As String
     Dim booOk As Boolean
     Dim lngPassed As Long, lngFailed As Long
     Dim lngRows As Long

     Const lngIndex As Long = 49
     Dim vecQueries(1 To lngIndex) As String
     Dim i As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set XSAE = New XSAEngine

     Let vecQueries(1) = "SELECT * FROM tbl_girls" ' OWN_APP_TABLE"
     Let vecQueries(2) = "SELECT name, earns FROM tbl_girls WHERE status = 0"
     Let vecQueries(3) = "SELECT id, name, earns FROM tbl_girls WHERE id = 20 OR id = 5"
     Let vecQueries(4) = "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns >=1500"
     Let vecQueries(5) = "SELECT id, name, earns, status FROM tbl_girls WHERE id = 0 OR status = 0"

     Let vecQueries(1) = "SELECT * FROM tbl_girls"
     Let vecQueries(2) = "SELECT name, earns FROM tbl_girls WHERE status = 0"
     Let vecQueries(3) = "SELECT id, name, earns FROM tbl_girls WHERE id = 20 OR id = 5"
     Let vecQueries(4) = "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns >=1500"
     Let vecQueries(5) = "SELECT id, name, earns, status FROM [tbl_girls] WHERE id = 0 OR status = 0"

     Let vecQueries(6) = "SELECT VERSION() AS MotorVersion"
     Let vecQueries(7) = "SELECT 100 + 250 AS SumaLiteral, 'OK' AS Estado"
     Let vecQueries(8) = "SELECT id, nombre_categoria FROM categorias"
     Let vecQueries(9) = "SELECT p.sku, p.nombre, p.precio, p.precio * 1.13 AS PrecioConIVA FROM productos p"
     Let vecQueries(10) = "SELECT VERSION() AS VersionMotor, c.* FROM categorias c"

     Let vecQueries(11) = "SELECT id, nombre, precio FROM productos WHERE activo = 1"
     Let vecQueries(12) = "SELECT id, nombre, precio FROM productos WHERE precio BETWEEN 100 AND 900 AND categoria_id IN (1, 2)"
     Let vecQueries(13) = "SELECT sku, nombre FROM productos WHERE sku LIKE 'PRD-###'"
     Let vecQueries(14) = "SELECT sku, nombre FROM [productos] WHERE sku LIKE '^[A-Z]+-[0-9]+$' AND nombre NOT LIKE '%Cable%'"
     Let vecQueries(15) = "SELECT id, email FROM usuarios WHERE email LIKE '^[a-z0-9._]+@[a-z]+\.[a-z]+$' AND nivel_acceso LIKE '[!0-1]'"

     Let vecQueries(16) = "SELECT UPPER(nombre) AS NombreMayus, LEN(sku) AS LargoSku FROM productos"
     Let vecQueries(17) = "SELECT id, COALESCE(telefono, 'SIN_TELEFONO') AS Contacto, YEAR(fecha_alta) AS AnioAlta FROM usuarios"
     Let vecQueries(18) = "SELECT nombre, precio, CASE WHEN precio >= 800 THEN 'ALTA' WHEN precio >= 200 THEN 'MEDIA' ELSE 'ECONOMICA' END AS Segmento FROM productos"
     Let vecQueries(19) = "SELECT id, nombre, ENCDEC('ENC', email) AS EmailCifrado FROM usuarios"
     Let vecQueries(20) = "SELECT id, nombre, ENCDEC('DEC', ENCDEC('ENC', nombre, 'LLAVE_CUSTOM'), 'LLAVE_CUSTOM') AS NombreVerificado, CASE WHEN NULLIF(activo, 0) IS NULL THEN 'INACTIVO' ELSE CONCAT('ACTIVO-', SUBSTRING(sku, 1, 3)) END AS EstadoSku FROM productos"

     Let vecQueries(21) = "SELECT p.nombre AS Producto, c.nombre_categoria AS Categoria FROM productos p INNER JOIN categorias c ON p.categoria_id = c.id"
     Let vecQueries(22) = "SELECT c.nombre_categoria AS Categoria, p.nombre AS Producto FROM categorias c LEFT JOIN productos p ON c.id = p.categoria_id"
     Let vecQueries(23) = "SELECT u.nombre AS Cliente, v.total_venta FROM ventas_norte v RIGHT JOIN usuarios u ON v.cliente_id = u.id"
     Let vecQueries(24) = "SELECT u.nombre AS Cliente, v.id AS VentaId, v.total_venta FROM usuarios u FULL OUTER JOIN ventas_norte v ON u.id = v.cliente_id"
     Let vecQueries(25) = "SELECT v.id AS VentaId, u.nombre AS Cliente, p.nombre AS Producto, c.nombre_categoria AS Categoria, v.total_venta FROM ventas_norte v INNER JOIN usuarios u ON v.cliente_id = u.id INNER JOIN productos p ON v.producto_id = p.id LEFT JOIN categorias c ON p.categoria_id = c.id WHERE v.total_venta > 150"

     Let vecQueries(26) = "SELECT COUNT(*) AS TotalProductos, ROUND(AVG(precio), 2) AS PrecioPromedio, MIN(precio) AS Minimo, MAX(precio) AS Maximo FROM productos"
     Let vecQueries(27) = "SELECT categoria_id, COUNT(*) AS Cantidad, SUM(precio) AS SumaPrecios FROM productos GROUP BY categoria_id"
     Let vecQueries(28) = "SELECT cliente_id, COUNT(DISTINCT producto_id) AS ProductosDistintos, SUM(total_venta) AS MontoTotal FROM ventas_norte GROUP BY cliente_id"
     Let vecQueries(29) = "SELECT categoria_id, COUNT(*) AS Items, AVG(precio) AS Promedio FROM [productos] GROUP BY categoria_id HAVING COUNT(*) >= 2 AND AVG(precio) > 100"
     Let vecQueries(30) = "SELECT c.nombre_categoria AS Categoria, COUNT(DISTINCT p.id) AS CatalogoActivo, ROUND(AVG(p.precio), 2) AS TicketMedio, CASE WHEN AVG(p.precio) > 500 THEN 'Premium' ELSE 'Estandar' END AS Gama FROM categorias c INNER JOIN productos p ON c.id = p.categoria_id WHERE p.activo = 1 GROUP BY c.nombre_categoria HAVING COUNT(DISTINCT p.id) >= 2"

     Let vecQueries(31) = "SELECT nombre, precio, ROW_NUMBER() OVER (ORDER BY precio DESC) AS RankingGlobal FROM productos"
     Let vecQueries(32) = "SELECT categoria_id, nombre, precio, ROW_NUMBER() OVER (PARTITION BY categoria_id ORDER BY precio DESC) AS RankCategoria FROM productos"
     Let vecQueries(33) = "SELECT vendedor_id, total_venta, ROW_NUMBER() OVER (PARTITION BY vendedor_id ORDER BY total_venta DESC, id ASC) AS MejorVenta FROM ventas_norte"
     Let vecQueries(34) = "SELECT c.nombre_categoria AS Categoria, p.nombre AS Producto, p.precio, ROW_NUMBER() OVER (PARTITION BY c.nombre_categoria ORDER BY p.precio DESC) AS Posicion FROM productos p INNER JOIN categorias c ON p.categoria_id = c.id WHERE p.activo = 1"
     Let vecQueries(35) = "SELECT * FROM (SELECT c.nombre_categoria AS Categoria, p.nombre AS Producto, p.precio, ROW_NUMBER() OVER (PARTITION BY c.nombre_categoria ORDER BY p.precio DESC) AS TopCat FROM productos p INNER JOIN [categorias] c ON p.categoria_id = c.id) sub WHERE sub.TopCat = 1"

     Let vecQueries(36) = "SELECT DISTINCT categoria_id FROM productos"
     Let vecQueries(37) = "SELECT TOP 3 nombre, precio FROM productos ORDER BY precio DESC"
     Let vecQueries(38) = "SELECT nombre, categoria_id, precio FROM productos ORDER BY categoria_id ASC, precio DESC LIMIT 4"
     Let vecQueries(39) = "SELECT DISTINCT vendedor_id, cliente_id FROM ventas_norte ORDER BY 1 ASC, 2 DESC"
     Let vecQueries(40) = "SELECT nombre, precio, ROUND(precio * 0.85, 2) AS Oferta FROM productos WHERE activo = 1 ORDER BY (precio * 0.85) DESC LIMIT 3"

     Let vecQueries(41) = "SELECT cliente_id FROM ventas_norte UNION SELECT cliente_id FROM ventas_sur"
     Let vecQueries(42) = "SELECT 'Norte' AS Sucursal, id, total_venta FROM ventas_norte UNION ALL SELECT 'Sur' AS Sucursal, id, total_venta FROM ventas_sur"
     Let vecQueries(43) = "SELECT 'Norte' AS Sucursal, vendedor_id, SUM(total_venta) AS Ventas FROM ventas_norte GROUP BY vendedor_id UNION ALL SELECT 'Sur' AS Sucursal, vendedor_id, SUM(total_venta) AS Ventas FROM ventas_sur GROUP BY vendedor_id ORDER BY Ventas DESC"
     Let vecQueries(44) = "SELECT nombre AS Entidad, 'Cliente' AS Tipo FROM usuarios UNION SELECT nombre_categoria AS Entidad, 'Categoria' AS Tipo FROM categorias ORDER BY Entidad ASC LIMIT 6"
     Let vecQueries(45) = "SELECT 'Norte' AS Region, u.nombre AS Cliente, SUM(v.total_venta) AS Total FROM ventas_norte v INNER JOIN usuarios u ON v.cliente_id = u.id GROUP BY u.nombre UNION ALL SELECT 'Sur' AS Region, u.nombre AS Cliente, SUM(v.total_venta) AS Total FROM [ventas_sur] v INNER JOIN usuarios u ON v.cliente_id = u.id GROUP BY u.nombre ORDER BY Total DESC LIMIT 5"

     Let vecQueries(46) = "WITH ProductosActivos AS (SELECT id, nombre, categoria_id, precio FROM productos WHERE activo = 1) SELECT pa.nombre, pa.precio FROM ProductosActivos pa ORDER BY pa.precio DESC"
     Let vecQueries(47) = "WITH ClientesCifrados AS (SELECT id, nombre, ENCDEC('ENC', email) AS email_seguro FROM usuarios) SELECT cc.id, cc.nombre, cc.email_seguro, ENCDEC('DEC', cc.email_seguro) AS email_claro FROM ClientesCifrados cc"
     Let vecQueries(48) = "WITH VentasConsolidadas AS (SELECT 'Norte' AS Region, cliente_id, producto_id, total_venta FROM ventas_norte UNION ALL SELECT 'Sur' AS Region, cliente_id, producto_id, total_venta FROM ventas_sur), ResumenClientes AS (SELECT vc.cliente_id, COUNT(DISTINCT vc.producto_id) AS MixProductos, SUM(vc.total_venta) AS Facturacion FROM VentasConsolidadas vc GROUP BY vc.cliente_id HAVING SUM(vc.total_venta) >= 300) SELECT u.nombre AS Cliente, ENCDEC('ENC', u.email) AS EmailProtegido, rc.MixProductos, rc.Facturacion, ROW_NUMBER() OVER (ORDER BY rc.Facturacion DESC) AS RankingVIP FROM ResumenClientes rc INNER JOIN usuarios u ON rc.cliente_id = u.id ORDER BY RankingVIP ASC"

     Let vecQueries(49) = "SELECT x.campo_inexistente FROM tabla_fantasma x WHERE x.id = 1"

     For i = 1 To lngIndex
          If XSAE Is Nothing Then Set XSAE = New XSAEngine
          Let StrTestTag = "01.BASIC-" & VBA.CStr(i)
          Let strSql = VBA.CStr(vecQueries(i))
          Let booOk = XSAE.XSAGet(strSql)
          If booOk = True Then
               Let lngPassed = lngPassed + 1&
               If booOk Then
                    Let vecMat = XSAE.GetRecordset.LngNumRowsQuery
                    Let lngRows = XSAE.GetRecordset.LngNumRowsQuery ' UBound(VecMat, 1) - 1&
                    If i = 1 Then
                         Let booOk = XSAE.XSADumpBatchToRange(Hoja1.Range("AR1"), , , , xsaAsListObject, , xsaTblStyleLight1, , , xsaAskForOverwrite)
                         Let booOk = XSAE.GetRecordset.DumpToRange(Hoja1.Range("AV1"), , xsaAsListObject, , xsaTblStyleDefault, xsaNoHeaders, , xsaSilentOverwrite)
                    End If
                    Debug.Print "[PASS] " & StrTestTag & " -> Filas devueltas: " & VBA.CStr(lngRows) & VBA.vbTab & XSAE.ResponseMsg
               Else
                    Debug.Print "[PASS] " & StrTestTag & " -> Fallo esperado interceptado silenciosamente."
               End If
          Else
               Let lngFailed = lngFailed + 1&
               Debug.Print "[FAIL] " & StrTestTag & " -> Esperado=" & VBA.CStr(True) & " | Obtenido=" & VBA.CStr(booOk) & " | Msg=" & XSAE.ResponseMsg
          End If
'          Debug.Print "[QUERY]: " & StrSql
          If Not XSAE Is Nothing Then Set XSAE = Nothing
     Next i


EH:  ' CLEANUP ZONE ---------------------------------------------
     Let vecMat = Empty
     Erase vecQueries

     ' PROGRAM FOOTER ZONE --------------------------------------
     'Call error_raise(sFn, VBA.Err.Description)

End Sub



' Update
' =======================================================================================
'MODULE:        TestSuiteUpdate
' PURPOSE:      Enterprise Validation Suite (15 Progressive Scenarios) for clsXSAUpdate.
'               Tests standard SET, Bulk comma-separated WHERE predicates (id=1,id=5,id=8),
'               Null/Empty cell resilience, CASE WHEN, ENCDEC, LIKE RegEx, and silent errors.
' =======================================================================================

Public Sub RunAllEnterpriseUpdateTests()

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "RunAllEnterpriseUpdateTests"
     Dim oUpd As XSAEngine
     Dim strSql As String
     Dim lngPassed As Long
     Dim lngFailed As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let lngPassed = 0&
     Let lngFailed = 0&
     Set oUpd = New XSAEngine

     Debug.Print "========================================================================="
     Debug.Print " XSA-VBA-SQL ENGINE v7.0 - SUITE DE PRUEBAS UPDATE (15 ESCENARIOS)"
     Debug.Print " Tabla Objetivo: tbl_girls(id, name, earns, status, departament)"
     Debug.Print "========================================================================="

     ' T01: Actualizacion simple por clave primaria
     Let strSql = "UPDATE tbl_girls SET earns = 5500 WHERE id = 1;"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 1&, "T01 - Actualizacion simple por ID = 1", lngPassed, lngFailed)
'GoTo EH
     ' T02: Actualizacion multi-columna con expresion aritmetica sobre la misma fila
     Let strSql = "UPDATE tbl_girls SET earns = ROUND(earns * 1.10, 2), status = 'SENIOR' WHERE id = 2;"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 1&, "T02 - Multi-columna + aritmetica ROUND(earns * 1.10)", lngPassed, lngFailed)
'GoTo EH
     ' T03: Aporte Tecnologico BULK sin espacios (WHERE id=1,id=5,id=8)
     Let strSql = "UPDATE tbl_girls SET earns = 1300 WHERE id=1,id=5,id=8;"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 3&, "T03 - [BULK] Predicados por coma sin espacios (id=1,id=5,id=8)", lngPassed, lngFailed)
'GoTo EH
     ' T04: Aporte Tecnologico BULK mixto con espacios y distintas columnas
     Let strSql = "UPDATE tbl_girls SET status = 'VIP_BULK' WHERE id = 3, departament = 'FINANCE', id = 999;"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 3&, "T04 - [BULK] Multi-columna con espacios e ID inexistente", lngPassed, lngFailed)
'GoTo EH
     ' T05: Equivalencia semantica BULK vs OR explicito
     Let strSql = "UPDATE tbl_girls SET status = 'OR_SYNC' WHERE id = 1 OR id = 5 OR id = 8;"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 3&, "T05 - Equivalencia semantica OR explicito (3 filas)", lngPassed, lngFailed)
'GoTo EH
     ' T06: Seguridad ante celdas NULL / vacias (IS NULL y comparacion directa sin error)
     Let strSql = "UPDATE tbl_girls SET departament = 'UNASSIGNED', earns = 2100 WHERE departament IS NULL OR earns IS NULL;"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 2&, "T06 - Blindaje celdas NULL / vacias (IS NULL)", lngPassed, lngFailed)
'GoTo EH
     ' T07: Alias de tabla + delimitadores [] + comentarios SQL
     Let strSql = "/* Bono IT */ UPDATE [tbl_girls] AS g SET g.[earns] = g.[earns] + 500 WHERE g.[departament] = 'IT' -- solo IT"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 2&, "T07 - Alias de tabla (g.col) + corchetes [] + comentarios", lngPassed, lngFailed)
'GoTo EH
     ' T08: Evaluacion condicional CASE WHEN ... END dentro de SET
     Let strSql = "UPDATE tbl_girls SET status = CASE WHEN earns >= 5000 THEN 'PLATINUM' WHEN earns >= 2000 THEN 'GOLD' ELSE 'STANDARD' END WHERE id IN (1, 2, 4, 6);"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 4&, "T08 - Bloque CASE WHEN ... END dentro de SET", lngPassed, lngFailed)
'GoTo EH
     ' T09: Cifrado XOR stream ENCDEC('ENC', ...) en SET con filtro LIKE RegEx
     Let strSql = "UPDATE tbl_girls SET name = ENCDEC('ENC', name) WHERE name LIKE '^[A-D]%'"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 4&, "T09 - Cifrado ENCDEC('ENC') + WHERE LIKE RegEx '^[A-D]%'", lngPassed, lngFailed)
'GoTo EH
     ' T10: Descifrado XOR stream ENCDEC('DEC', ...) restaurando nombres originales
     Let strSql = "UPDATE tbl_girls SET name = ENCDEC('DEC', name) WHERE id IN (1, 2, 3);"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 3&, "T10 - Descifrado ENCDEC('DEC') restaurando PII", lngPassed, lngFailed)
'GoTo EH
     ' T11: WHERE sin coincidencias (0 filas afectadas, ejecucion limpia True)
     Let strSql = "UPDATE tbl_girls SET earns = 99999 WHERE id = -500, departament = 'MARS';"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 0&, "T11 - [BULK] Sin coincidencias (0 filas afectadas, True)", lngPassed, lngFailed)
'GoTo EH
     ' T12: Actualizacion masiva sin clausula WHERE (todas las 8 filas)
     Let strSql = "UPDATE tbl_girls SET status = 'AUDITED_2026';"
     Call upd_test__prc_assert_exec(oUpd, strSql, True, 8&, "T12 - Actualizacion masiva sin WHERE (8 filas)", lngPassed, lngFailed)
'GoTo EH
     ' T13: [Negativo] Sintaxis invalida sin clausula SET
     Let strSql = "UPDATE tbl_girls WHERE id = 1;"
     Call upd_test__prc_assert_exec(oUpd, strSql, False, 0&, "T13 - [Negativo] Sentencia sin clausula SET", lngPassed, lngFailed)
'GoTo EH
     ' T14: [Negativo] Columna destino inexistente en SET
     Let strSql = "UPDATE tbl_girls SET salario_falso = 3000 WHERE id = 1;"
     Call upd_test__prc_assert_exec(oUpd, strSql, False, 0&, "T14 - [Negativo] Columna inexistente en SET", lngPassed, lngFailed)
'GoTo EH
     ' T15: [Negativo] ListObject destino inexistente
     Let strSql = "UPDATE tbl_no_existe SET earns = 1000 WHERE id = 1;"
     Call upd_test__prc_assert_exec(oUpd, strSql, False, 0&, "T15 - [Negativo] ListObject destino inexistente", lngPassed, lngFailed)
'GoTo EH
     Dim lstGirls As Excel.ListObject
     Set lstGirls = ThisWorkbook.Worksheets("XSA_DELETE_SANDBOX").ListObjects("tbl_girls")
     Debug.Print "-------------------------------------------------------------------------"
     Debug.Print " Estado Final tbl_girls -> Filas Totales: " & VBA.CStr(lstGirls.DataBodyRange.Rows.Count) & _
                 " | Suma Earns: " & VBA.CStr(Application.WorksheetFunction.Sum(lstGirls.ListColumns("earns").DataBodyRange))
     Debug.Print " RESUMEN SUITE UPDATE: " & VBA.CStr(lngPassed) & " EXITOSOS | " & VBA.CStr(lngFailed) & " FALLIDOS"
     Debug.Print "========================================================================="

EH:
     Set oUpd = Nothing
     Set lstGirls = Nothing
     If VBA.Err.Number <> 0& Then
          Debug.Print "[CRITICAL UNHANDLED] " & sFn & ": " & VBA.Err.Description
          Call VBA.Err.Clear
     End If
End Sub

Private Sub upd_test__prc_assert_exec(ByVal oUpd As XSAEngine, _
                                      ByVal strSql As String, _
                                      ByVal booExpectedOk As Boolean, _
                                      ByVal lngExpectedRows As Long, _
                                      ByVal strLabel As String, _
                                      ByRef lngPassed As Long, _
                                      ByRef lngFailed As Long)
     Dim booActualOk As Boolean
     Let booActualOk = oUpd.XSAUpd(strSql)

     If booActualOk = booExpectedOk And oUpd.AffectedRowsUpd = lngExpectedRows Then
          Let lngPassed = lngPassed + 1&
          Debug.Print "[PASS] " & strLabel & " -> " & oUpd.ResponseMsg
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] " & strLabel & " | Esperado: (" & VBA.CStr(booExpectedOk) & ", " & VBA.CStr(lngExpectedRows) & _
                      ") | Obtenido: (" & VBA.CStr(booActualOk) & ", " & VBA.CStr(oUpd.AffectedRowsUpd) & ") -> " & oUpd.ResponseMsg
     End If
     Debug.Print "[QUERY] " & strSql
End Sub











' DELETE
' =======================================================================================
' MODULE:       TestSuiteDelete
' PURPOSE:      Enterprise Validation Suite (15 Progressive Scenarios) for clsXSADelete.
'               Tests standard WHERE, Bulk comma-separated WHERE (id=1,id=5,id=8),
'               Null/Empty cell resilience, LIKE RegEx, ENCDEC, truncate, and silent errors.
' =======================================================================================

Public Sub RunAllEnterpriseDeleteTests()

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "RunAllEnterpriseDeleteTests"
     Dim oDel As XSAEngine
     Dim lstGirls As Excel.ListObject
     Dim strSql As String
     Dim lngPassed As Long
     Dim lngFailed As Long
     Dim lngRemaining As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let lngPassed = 0&
     Let lngFailed = 0&
     Set lstGirls = del_test__fnc_setup_sandbox()
     Set oDel = New XSAEngine
     

     Debug.Print "========================================================================="
     Debug.Print " XSA-VBA-SQL ENGINE v7.0 - SUITE DE PRUEBAS DELETE (15 ESCENARIOS)"
     Debug.Print " Tabla Objetivo: tbl_girls(id, name, earns, status, departament)"
     Debug.Print "========================================================================="

     ' T01: Borrado simple por ID unico (12 -> 11 filas)
     Let strSql = "DELETE FROM tbl_girls WHERE id = 12;"
     Call del_test__prc_assert_exec(oDel, strSql, True, 1&, "T01 - Borrado simple por clave primaria (ID = 12)", lngPassed, lngFailed)
'GOTO EH
     ' T02: Borrado BULK sin espacios (WHERE id=1,id=5,id=8 -> 11 -> 8 filas)
     Let strSql = "DELETE FROM tbl_girls WHERE id=1,id=5,id=8;"
     Call del_test__prc_assert_exec(oDel, strSql, True, 3&, "T02 - [BULK] Borrado por coma sin espacios (id=1,id=5,id=8)", lngPassed, lngFailed)
'GOTO EH
     ' T03: Borrado BULK mixto con espacios e ID inexistente (8 -> 6 filas: IDs 2 y 9)
     Let strSql = "DELETE FROM tbl_girls WHERE id = 2, id = 9, id = 999;"
     Call del_test__prc_assert_exec(oDel, strSql, True, 2&, "T03 - [BULK] Multi-ID con espacios e ID inexistente", lngPassed, lngFailed)
'GOTO EH
     ' T04: Blindaje ante celdas NULL / vacias (ID 6 tiene earns NULL, ID 7 tiene departament NULL -> 6 -> 4 filas)
     Let strSql = "DELETE FROM tbl_girls WHERE earns IS NULL OR departament IS NULL;"
     Call del_test__prc_assert_exec(oDel, strSql, True, 2&, "T04 - Blindaje celdas NULL / vacias (IS NULL)", lngPassed, lngFailed)
'GOTO EH
     ' T05: Alias de tabla + delimitadores [] + comentarios SQL (ID 3 es SALES -> 4 -> 3 filas)
     Let strSql = "/* Depurar Ventas */ DELETE FROM [tbl_girls] AS g WHERE g.[departament] = 'SALES' -- baja"
     Call del_test__prc_assert_exec(oDel, strSql, True, 1&, "T05 - Alias de tabla (g.col) + corchetes [] + comentarios", lngPassed, lngFailed)
'GOTO EH
     ' T06: Filtro LIKE estilo RegEx (ID 4 es Diana -> '^[D]%' -> 3 -> 2 filas)
     Let strSql = "DELETE FROM tbl_girls WHERE name LIKE '^[D]%';"
     Call del_test__prc_assert_exec(oDel, strSql, True, 1&, "T06 - Filtro WHERE con LIKE RegEx '^[D]%'", lngPassed, lngFailed)
'GOTO EH
     ' T07: Filtro con descifrado al vuelo ENCDEC('DEC', name) = 'Valeria' (ID 10 -> 2 -> 1 fila)
     Let strSql = "DELETE FROM tbl_girls WHERE ENCDEC('DEC', name) = 'Valeria';"
     Call del_test__prc_assert_exec(oDel, strSql, True, 1&, "T07 - Predicado criptografico ENCDEC('DEC', name) = 'Valeria'", lngPassed, lngFailed)
'GOTO EH
     ' T08: Sin coincidencias (0 filas borradas, ejecucion limpia True -> queda 1 fila: ID 11)
     Let strSql = "DELETE FROM tbl_girls WHERE id = -1, status = 'GHOST';"
     Call del_test__prc_assert_exec(oDel, strSql, True, 0&, "T08 - [BULK] Sin coincidencias (0 filas borradas, True)", lngPassed, lngFailed)
'GOTO EH
     ' T09: Vaciado completo sin WHERE (borra la ultima fila restante -> 1 -> 0 filas)
     Let strSql = "DELETE FROM tbl_girls;"
     Call del_test__prc_assert_exec(oDel, strSql, True, 1&, "T09 - Truncate sin WHERE (vaciado total a 0 filas)", lngPassed, lngFailed)
'GOTO EH
     ' T10: Borrado sobre tabla ya vacia (0 filas afectadas, True sin error)
     Let strSql = "DELETE FROM tbl_girls WHERE id = 1;"
     Call del_test__prc_assert_exec(oDel, strSql, True, 0&, "T10 - Ejecucion sobre ListObject vacio (0 filas, True)", lngPassed, lngFailed)
'GOTO EH
     ' T11: Repoblar con INSERT y probar BETWEEN + NOT IN compuesto (4 filas -> borra 2: IDs 20 y 30)
     Dim oIns As New XSAEngine
     Call oIns.XSASet("INSERT INTO tbl_girls VALUES (10,'A',1000,'OK','IT'),(20,'B',2500,'OK','HR'),(30,'C',3000,'OLD','OPS'),(40,'D',5000,'VIP','FINANCE');")
     Let strSql = "DELETE FROM tbl_girls WHERE earns BETWEEN 2000 AND 3500 AND status NOT IN ('VIP');"
     Call del_test__prc_assert_exec(oDel, strSql, True, 2&, "T11 - Predicado compuesto BETWEEN + NOT IN (2 filas)", lngPassed, lngFailed)
'GOTO EH
     ' T12: Limpieza final total dejando DataBodyRange en Nothing (2 -> 0 filas)
     Let strSql = "DELETE FROM tbl_girls;"
     Call del_test__prc_assert_exec(oDel, strSql, True, 2&, "T12 - Vaciado final dejando DataBodyRange Is Nothing", lngPassed, lngFailed)
'GOTO EH
     ' T13: [Negativo] Sintaxis invalida sin palabra clave FROM
     Let strSql = "DELETE tbl_girls WHERE id = 1;"
     Call del_test__prc_assert_exec(oDel, strSql, False, 0&, "T13 - [Negativo] Sentencia sin clausula FROM", lngPassed, lngFailed)
'GOTO EH
     ' T14: [Negativo] WHERE vacio tras palabra clave
     Let strSql = "DELETE FROM tbl_girls WHERE ;"
     Call del_test__prc_assert_exec(oDel, strSql, False, 0&, "T14 - [Negativo] Clausula WHERE vacia", lngPassed, lngFailed)
'GOTO EH
     ' T15: [Negativo] ListObject destino inexistente
     Let strSql = "DELETE FROM tbl_fantasma WHERE id = 1;"
     Call del_test__prc_assert_exec(oDel, strSql, False, 0&, "T15 - [Negativo] ListObject destino inexistente", lngPassed, lngFailed)

     If lstGirls.DataBodyRange Is Nothing Then Let lngRemaining = 0& Else Let lngRemaining = lstGirls.DataBodyRange.Rows.Count
     Debug.Print "-------------------------------------------------------------------------"
     Debug.Print " Estado Final tbl_girls -> Filas Restantes: " & VBA.CStr(lngRemaining) & " (DataBodyRange Is Nothing: " & VBA.CStr(lstGirls.DataBodyRange Is Nothing) & ")"
     Debug.Print " RESUMEN SUITE DELETE: " & VBA.CStr(lngPassed) & " EXITOSOS | " & VBA.CStr(lngFailed) & " FALLIDOS"
     Debug.Print "========================================================================="

EH:
     Set oDel = Nothing
     Set oIns = Nothing
     Set lstGirls = Nothing
     If VBA.Err.Number <> 0& Then
          Debug.Print "[CRITICAL UNHANDLED] " & sFn & ": " & VBA.Err.Description
          Call VBA.Err.Clear
     End If
End Sub

Private Sub del_test__prc_assert_exec(ByVal oDel As XSAEngine, _
                                      ByVal strSql As String, _
                                      ByVal booExpectedOk As Boolean, _
                                      ByVal lngExpectedRows As Long, _
                                      ByVal strLabel As String, _
                                      ByRef lngPassed As Long, _
                                      ByRef lngFailed As Long)
     Dim booActualOk As Boolean
     Let booActualOk = oDel.XSADel(strSql)

     If booActualOk = booExpectedOk And oDel.AffectedRowsDel = lngExpectedRows Then
          Let lngPassed = lngPassed + 1&
          Debug.Print "[PASS] " & strLabel & " -> " & oDel.ResponseMsg
     Else
          Let lngFailed = lngFailed + 1&
          Debug.Print "[FAIL] " & strLabel & " | Esperado: (" & VBA.CStr(booExpectedOk) & ", " & VBA.CStr(lngExpectedRows) & _
                      ") | Obtenido: (" & VBA.CStr(booActualOk) & ", " & VBA.CStr(oDel.AffectedRowsDel) & ") -> " & oDel.ResponseMsg
     End If
     Debug.Print "[QUERY] " & strSql & VBA.vbNewLine
End Sub

Private Function del_test__fnc_setup_sandbox() As Excel.ListObject
     Const strSheetName As String = "XSA_DELETE_SANDBOX"
     Dim wksIter As Excel.Worksheet
     Dim lstIter As Excel.ListObject
     Dim wks As Excel.Worksheet
     Dim lst As Excel.ListObject
     Dim rngTbl As Excel.Range
     Dim oIns As XSAEngine
     Dim i As Long

     ' Eliminar cualquier tbl_girls previa en otras hojas para evitar colision de nombres
     For Each wksIter In ThisWorkbook.Worksheets
          For i = wksIter.ListObjects.Count To 1 Step -1
               Set lstIter = wksIter.ListObjects(i)
               If VBA.StrComp(lstIter.Name, "tbl_girls", VBA.vbTextCompare) = 0 Then
                    Call lstIter.Delete
               End If
          Next i
     Next wksIter

     On Error Resume Next
     Set wks = ThisWorkbook.Worksheets(strSheetName)
     Call VBA.Err.Clear
     On Error GoTo 0

     If wks Is Nothing Then
          Set wks = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
          Let wks.Name = strSheetName
     Else
          Call wks.Cells.Clear
     End If

     Let wks.Range("A1:E1").Value2 = VBA.Array("id", "name", "earns", "status", "departament")
     Set rngTbl = wks.Range("A1:E2")
     Set lst = wks.ListObjects.Add(Excel.xlSrcRange, rngTbl, , Excel.xlYes)
     Let lst.Name = "tbl_girls"
     Call lst.DataBodyRange.Delete(Excel.xlShiftUp)

     Set oIns = New XSAEngine
     Call oIns.XSASet("INSERT INTO tbl_girls VALUES " & _
                         "(1, 'Ana', 4500, 'ACTIVE', 'IT'), " & _
                         "(2, 'Brenda', 3800, 'ACTIVE', 'IT'), " & _
                         "(3, 'Carla', 4100, 'ACTIVE', 'SALES'), " & _
                         "(4, 'Diana', 5200, 'ACTIVE', 'FINANCE'), " & _
                         "(5, 'Elena', 2900, 'PENDING', 'HR'), " & _
                         "(6, 'Fabiana', NULL, 'NEW', 'OPS'), " & _
                         "(7, 'Gabriela', 3100, 'NEW', NULL), " & _
                         "(8, 'Helena', 3400, 'ACTIVE', 'FINANCE'), " & _
                         "(9, 'Irene', 4000, 'ACTIVE', 'IT'), " & _
                         "(10, ENCDEC('ENC', 'Valeria'), 4800, 'VIP', 'FINANCE'), " & _
                         "(11, 'Ximena', 3600, 'ACTIVE', 'HR'), " & _
                         "(12, 'Zoe', 2800, 'TEMP', 'OPS');")

     Set del_test__fnc_setup_sandbox = lst
End Function














' BULK & normal requests
Sub evaluation_engine()

     Dim m As XSAEngine
     Dim r As XSARecordset
     Dim ra() As XSARecordset
     Dim brs() As TXSARecordset
     Dim arr0 As Variant
     Dim strMsg As String
     Dim boo As Boolean
     
     Dim transMsg As String
     Dim initialEarns As Variant
     Dim currentEarns As Variant

     Set m = New XSAEngine
     
     ' test set normal
     If m.XSASet("INSERT INTO tbl_girls (id, name, earns) VALUES (11, 'Sophia', 1500)", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
     If m.XSASet("INSERT INTO tbl_users (nickname, role) VALUES ('roccou', 'System Architect')", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
     If m.XSASet("INSERT INTO tbl_girls (status, earns) VALUES (1, 800)", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
     ' test set bulk
     Let arr0 = Hoja1.Range("Y16:AC20").Value2
     Let boo = m.XSASet("INSERT BULK INTO tbl_users (*) VALUES (*)", Array(arr0))
     Let arr0 = Hoja1.Range("Y1:AC11").Value2
     Let boo = m.XSASet("INSERT BULK INTO tbl_girls (*) VALUES (*)", Array(arr0))
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     Let boo = m.XSASet( _
          "INSERT INTO tbl_departaments (id, departament) VALUES (5, 'Testing'); " & _
          "INSERT INTO tbl_departaments (id, departament) VALUES (6, 'Engine Core')")
     If boo Then Call VBA.MsgBox(m.ResponseMsg & VBA.vbNewLine & m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     'GoTo Success
     ' SET Passed successfully the test!
     
     ' test get normal
     ' ---> Object
     Let boo = m.XSAGet("SELECT * FROM tbl_girls WHERE id = 1")
     If boo Then Set r = m.GetRecordset
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     Set r = Nothing
     Let boo = m.XSAGet("SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000")
     If boo Then Set r = m.GetRecordset
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     Set r = Nothing
     Let boo = m.XSAGet("SELECT * FROM tbl_girls WHERE *")
     If boo Then Set r = m.GetRecordset
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     Set r = Nothing
     Let boo = m.XSAGet("SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0")
     If boo Then Set r = m.GetRecordset
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     Set r = Nothing
     Let boo = m.XSAGet("SELECT nickname, status FROM tbl_users WHERE age >= 25")
     If boo Then Set r = m.GetRecordset
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     Set r = Nothing
     
     ' ---> Structure
     Let boo = m.XSAGet("SELECT * FROM tbl_girls WHERE id = 1", xsaAsStructure)
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     Let boo = m.XSAGet("SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000", xsaAsStructure)
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     Let boo = m.XSAGet("SELECT * FROM tbl_girls WHERE *", xsaAsStructure)
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     Let boo = m.XSAGet("SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0", xsaAsStructure)
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     Let boo = m.XSAGet("SELECT nickname, status FROM tbl_users WHERE age >= 25", xsaAsStructure)
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     ' test get bulk
     ' ---> Object collection
     Let boo = m.XSAGet( _
          "SELECT * FROM tbl_girls WHERE id = 1; " & _
          "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
          "SELECT * FROM tbl_girls WHERE *; " & _
          "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
          "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
     )
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     If boo Then Let ra = m.GetRecordsetsAsArray
     Set r = Nothing
     
     ' ---> Array of Objects
     Let boo = m.XSAGet( _
          "SELECT * FROM tbl_girls WHERE id = 1; " & _
          "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
          "SELECT * FROM tbl_girls WHERE *; " & _
          "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
          "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
     )
     If boo Then Let ra = m.GetRecordsetsAsArray
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     ' ---> Array of structures
     Let boo = m.XSAGet( _
          "SELECT * FROM tbl_girls WHERE id = 1; " & _
          "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
          "SELECT * FROM tbl_girls WHERE *; " & _
          "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
          "SELECT nickname, status FROM tbl_users WHERE age >= 25", xsaAsStructure _
     )
     If boo Then Let brs = m.GetTRecordsets
     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     ' Select passed successfully!
     'GoTo Success
     
     ' test upd normal
     'WHERE id = 0, id = 6;"
     If m.XSAUpd("UPDATE tbl_girls SET status = 0 WHERE id = 0") Then Call VBA.MsgBox("OK!")
     If m.XSAUpd("UPDATE tbl_girls SET earns = 500 WHERE id = 3") Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     If m.XSAUpd("UPDATE tbl_girls SET earns = 1300 WHERE id = 1, id = 5, id = 8") Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     If m.XSAUpd("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *") Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     If m.XSAUpd("UPDATE BULK tbl_girls SET earns = 1200 WHERE *") Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine") ' Wrong query, needs BulkMatrix
     If m.XSAUpd("UPDATE BULK tbl_girls SET * WHERE id = 0") Then
          Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     Else
          Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     End If
     If m.XSAUpd("UPDATE BULK tbl_girls SET * WHERE *", strMsg) Then
          Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     Else
          Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     End If
     
     ' test upd bulk
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *", Array(Hoja1.Range("Y1:AC11").Value2))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2)))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET earns, status WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2)))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET earns WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2)))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET earns WHERE *", Array(Array(Hoja1.Range("AA1:AB11").Value2)))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AC1").Value2)))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AD1").Value2)))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AB1").Value2)))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AB15").Value2))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AB5").Value2))
     Let boo = m.XSAUpd("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AC11").Value2))
     Let boo = m.XSAUpd( _
          "UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *;" & _
          "UPDATE tbl_girls SET earns = 100, status = 1 WHERE id = 3;" & _
          "UPDATE BULK tbl_girls SET * WHERE *", _
          Array(Empty, Empty, Hoja1.Range("Y1:AC11").Value2) _
     )
     If boo Then
          Call VBA.MsgBox(m.ResponseMsg)
     Else
          Call VBA.MsgBox(m.ResponseMsg)
     End If

     ' Update passed successfully!
     'GoTo Success
     
     ' test del normal
     Let boo = m.XSADel("DELETE FROM tbl_girls WHERE id = 7")
     Let boo = m.XSADel("DELETE FROM tbl_users WHERE status = 0 AND role = 'Guest'")
     Let boo = m.XSADel("DELETE BULK tbl_girls WHERE id = 2, id = 4, id = 9") ' Wrong sintax
     Let boo = m.XSADel("DELETE tbl_girls WHERE id = 2, id = 4, id = 9") ' Wrong sintax
     Let boo = m.XSADel("DELETE FROM tbl_girls WHERE id = 2, id = 4, id = 9") ' Wrong sintax
     Let boo = m.XSADel("DELETE BULK FROM tbl_girls WHERE id = 2, id = 4, id = 9") ' Good sintax
     Let boo = m.XSADel("DELETE BULK FROM tbl_girls WHERE *")
     Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
     ' test del bulk
     Let boo = m.XSADel("DELETE FROM tbl_users WHERE id = 26; DELETE FROM tbl_departaments WHERE id = 5")
     If boo Then
          Call VBA.MsgBox(m.ResponseMsg)
     Else
          Call VBA.MsgBox(m.ResponseMsg)
     End If
     
     ' Delete passed successfully!

     
     ' --- TEST SUITE: TRANSACTION INTEGRITY (ACID) ---
     ' 1. Capturar estado inicial
     initialEarns = Hoja1.Range("B2").Value2 ' Asumiendo que id=1 est? en la fila base
     
     ' 2. Test Rollback Scenario
     If m.XSATransaction(xsaTransBegin) Then
         ' Modificamos intencionalmente el dato
         Call m.XSAUpd("UPDATE tbl_girls SET earns = 7777 WHERE id = 1")
         
         ' Simulamos un fallo y ordenamos ROLLBACK
         If m.XSATransaction(xsaTransRollback) Then
             currentEarns = Hoja1.Range("B2").Value2
             If currentEarns = initialEarns Then
                 Call VBA.MsgBox("¡ROLLBACK exitoso! Los datos se restauraron al estado original de forma impecable.", vbInformation, "XLS-SQL-Engine Test")
             Else
                 Call VBA.MsgBox("Error de Rollback: Los datos no coincidieron con el snapshot.", vbCritical, "XLS-SQL-Engine Test")
             End If
         End If
     End If
     
     ' 3. Test Commit Scenario
     If m.XSATransaction(xsaTransBegin) Then
         Call m.XSAUpd("UPDATE tbl_girls SET earns = 5555 WHERE id = 1")
         
         ' Consolidamos cambios con COMMIT
         If m.XSATransaction(xsaTransCommit) Then
             currentEarns = Hoja1.Range("B2").Value2
             If currentEarns = 5555 Then
                 Call VBA.MsgBox("¡COMMIT exitoso! Los cambios se consolidaron permanentemente.", vbInformation, "XLS-SQL-Engine Test")
             End If
         End If
     End If

Success:
     Set m = Nothing
     Set r = Nothing
     Erase ra
     Let initialEarns = Empty
     Let currentEarns = Empty

End Sub
