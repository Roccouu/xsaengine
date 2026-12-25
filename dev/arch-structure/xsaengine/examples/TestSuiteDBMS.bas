Attribute VB_Name = "TestSuiteDBMS"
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
