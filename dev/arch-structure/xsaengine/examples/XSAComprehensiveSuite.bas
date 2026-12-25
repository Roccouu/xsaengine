Attribute VB_Name = "XSAComprehensiveSuite"
Option Explicit

Public Sub RunXSAComprehensiveBattery()
     Const sFn As String = "RunXSAComprehensiveBattery"
     Dim wsOut As Excel.Worksheet
     Dim oDb As XSAEngine
     Dim oRst As XSARecordset
     Dim strSql As String
     Dim booOk As Boolean
     Dim lngRow As Long
     Dim lngPassed As Long
     Dim lngFailed As Long
     Dim lngRows As Long

     On Error GoTo EH

     Set wsOut = Nothing
     On Error Resume Next
     Set wsOut = ThisWorkbook.Worksheets("QA_Battery")
     On Error GoTo EH
     If wsOut Is Nothing Then
          Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
          Let wsOut.Name = "QA_Battery"
     End If

     Call wsOut.Cells.Clear
     Let wsOut.Range("A1:J1").Value2 = VBA.Array("Family", "Case", "Mode", "Query", "Expected", "Obtained", "Status", "Affected", "Correct Queries", "Detail")
     Let lngRow = 2&

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let strSql = "SELECT id, name, earns FROM tbl_girls WHERE id = 1"
     Let booOk = oDb.XSAGet(strSql)
     Let lngRows = qa_fnc_row_count(oDb)
     Call qa_prc_record(wsOut, lngRow, "GET", "Free simple WHERE id", "FREE", strSql, True, booOk, 0&, lngRows, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Let strSql = "SELECT id, name FROM tbl_girls WHERE name LIKE '%b%'"
     Let booOk = oDb.XSAGet(strSql)
     Let lngRows = qa_fnc_row_count(oDb)
     Call qa_prc_record(wsOut, lngRow, "GET", "LIKE percent", "FREE", strSql, True, booOk, 0&, lngRows, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Let strSql = "SELECT id, name FROM tbl_girls WHERE name LIKE '*b*'"
     Let booOk = oDb.XSAGet(strSql)
     Let lngRows = qa_fnc_row_count(oDb)
     Call qa_prc_record(wsOut, lngRow, "GET", "Star regex fixed", "FREE", strSql, True, booOk, 0&, lngRows, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count((booOk And lngRows = 3&), True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Let strSql = "SELECT id, name FROM tbl_girls WHERE status = 'ACTIVE' AND name LIKE '^[A-M]%'"
     Let booOk = oDb.XSAGet(strSql)
     Let lngRows = qa_fnc_row_count(oDb)
     Call qa_prc_record(wsOut, lngRow, "GET", "Regex class and anchor", "FREE", strSql, True, booOk, 0&, lngRows, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Let strSql = "WITH ActiveGirls AS (SELECT id, name, earns FROM tbl_girls WHERE status = 'ACTIVE') SELECT id, name, earns FROM ActiveGirls WHERE earns >= 3000"
     Let booOk = oDb.XSAGet(strSql)
     Let lngRows = qa_fnc_row_count(oDb)
     Call qa_prc_record(wsOut, lngRow, "GET", "CTE SELECT", "FREE", strSql, True, booOk, 0&, lngRows, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSATransaction(xsaTransBegin, "tbl_girls")
     If booOk Then
          Let booOk = oDb.XSASet("INSERT INTO tbl_girls (id, name, earns, status, departament) VALUES (99001, 'QA Rollback Set', 3333, 'QA', 1)")
          If booOk Then Let booOk = oDb.XSATransaction(xsaTransRollback)
     End If
     Call qa_prc_record(wsOut, lngRow, "TX", "SET rollback", "FREE", "INSERT 99001 + ROLLBACK", True, booOk, oDb.AffectedRowsSet, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSATransaction(xsaTransBegin, "tbl_girls")
     If booOk Then
          Let booOk = oDb.XSAUpd("UPDATE tbl_girls SET earns = 999999 WHERE id = 1")
          If booOk Then Let booOk = oDb.XSATransaction(xsaTransRollback)
     End If
     Call qa_prc_record(wsOut, lngRow, "TX", "UPD rollback", "FREE", "UPDATE id=1 + ROLLBACK", True, booOk, oDb.AffectedRowsUpd, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSATransaction(xsaTransBegin, "tbl_girls")
     If booOk Then
          Let booOk = oDb.XSADel("DELETE FROM tbl_girls WHERE id = 12")
          If booOk Then Let booOk = oDb.XSATransaction(xsaTransRollback)
     End If
     Call qa_prc_record(wsOut, lngRow, "TX", "DEL rollback", "FREE", "DELETE id=12 + ROLLBACK", True, booOk, oDb.AffectedRowsDel, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSATransaction(xsaTransBegin, "tbl_girls")
     If booOk Then
          Let booOk = oDb.XSAUpd("UPDATE tbl_girls SET status = 'QA_COMMIT' WHERE id = 1")
          If booOk Then Let booOk = oDb.XSATransaction(xsaTransCommit)
     End If
     Call qa_prc_record(wsOut, lngRow, "TX", "UPD commit", "FREE", "UPDATE id=1 + COMMIT", True, booOk, oDb.AffectedRowsUpd, 1&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSAUpd("UPDATE tbl_girls SET status = 'ACTIVE' WHERE id = 1")
     Call qa_prc_record(wsOut, lngRow, "SETUP", "Restore id=1 status", "FREE", "UPDATE id=1", True, booOk, oDb.AffectedRowsUpd, 1&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Let lngRow = lngRow + 1&

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSASet("INSERT INTO tbl_girls (id, name, earns) VALUES (99002, 'Bad Count')")
     Call qa_prc_record(wsOut, lngRow, "SET", "Negative column count", "FREE", "INSERT mismatch", False, booOk, oDb.AffectedRowsSet, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(Not booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSADBCreate("CREATE DATABASE qa_battery_db SHEET('qa_battery_db') VISIBLE")
     Call qa_prc_record(wsOut, lngRow, "DBMS", "CREATE DATABASE", "DBMS", "CREATE DATABASE qa_battery_db", True, booOk, 0&, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     If booOk Then
          Let booOk = oDb.XSATableCreate("CREATE TABLE qa_girls (id LONG PK AI, name STRING NOT NULL, earns DOUBLE, status STRING)")
          Call qa_prc_record(wsOut, lngRow, "DBMS", "CREATE TABLE", "DBMS", "CREATE TABLE qa_girls", True, booOk, 0&, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
          Call qa_prc_count(booOk, True, lngPassed, lngFailed)
          Let lngRow = lngRow + 1&
     End If

     If booOk Then
          Let booOk = oDb.XSASet("INSERT INTO qa_girls (name, earns, status) VALUES ('DBMS Ana', 3200, 'ACTIVE')")
          Call qa_prc_record(wsOut, lngRow, "DBMS", "INSERT", "DBMS", "INSERT qa_girls", True, booOk, oDb.AffectedRowsSet, 1&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
          Call qa_prc_count(booOk, True, lngPassed, lngFailed)
          Let lngRow = lngRow + 1&
     End If

     If booOk Then
          Let booOk = oDb.XSAGet("SELECT id, name, earns, status FROM qa_girls WHERE status = 'ACTIVE'")
          Let lngRows = qa_fnc_row_count(oDb)
          Call qa_prc_record(wsOut, lngRow, "DBMS", "SELECT", "DBMS", "SELECT qa_girls", True, booOk, 0&, lngRows, oDb.QueriesCountCorrect, oDb.ResponseMsg)
          Call qa_prc_count(booOk, True, lngPassed, lngFailed)
          Let lngRow = lngRow + 1&
     End If

     If booOk Then
          Let booOk = oDb.XSAUpd("UPDATE qa_girls SET earns = 3500 WHERE name = 'DBMS Ana'")
          Call qa_prc_record(wsOut, lngRow, "DBMS", "UPDATE", "DBMS", "UPDATE qa_girls", True, booOk, oDb.AffectedRowsUpd, 1&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
          Call qa_prc_count(booOk, True, lngPassed, lngFailed)
          Let lngRow = lngRow + 1&
     End If

     If booOk Then
          Let booOk = oDb.XSADel("DELETE FROM qa_girls WHERE name = 'DBMS Ana'")
          Call qa_prc_record(wsOut, lngRow, "DBMS", "DELETE", "DBMS", "DELETE qa_girls", True, booOk, oDb.AffectedRowsDel, 1&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
          Call qa_prc_count(booOk, True, lngPassed, lngFailed)
          Let lngRow = lngRow + 1&
     End If

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSASesRegisterUser("qa_reader", "Pass123", "READ_ONLY", "qa_battery_db")
     Call qa_prc_record(wsOut, lngRow, "SESSION", "Register READ_ONLY", "SESSION", "XSASesRegisterUser", True, booOk, 0&, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     If booOk Then
          Let booOk = oDb.XSASesOpenSession("qa_reader", "Pass123")
          Call qa_prc_record(wsOut, lngRow, "SESSION", "Open session", "SESSION", "XSASesOpenSession", True, booOk, 0&, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
          Call qa_prc_count(booOk, True, lngPassed, lngFailed)
          Let lngRow = lngRow + 1&
          If booOk Then
               Let booOk = oDb.XSADel("DELETE FROM qa_girls")
               Call qa_prc_record(wsOut, lngRow, "SESSION", "READ_ONLY delete denied", "SESSION", "DELETE qa_girls", False, booOk, oDb.AffectedRowsDel, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
               Call qa_prc_count(Not booOk, True, lngPassed, lngFailed)
               Let lngRow = lngRow + 1&
               Call oDb.XSASesCloseSession
          End If
     End If

     Set oDb = New XSAEngine
     Let oDb.SilentMode = True
     Let booOk = oDb.XSADBDrop("qa_battery_db", False, True)
     Call qa_prc_record(wsOut, lngRow, "DBMS", "DROP DATABASE", "DBMS", "XSADBDrop", True, booOk, 0&, 0&, oDb.QueriesCountCorrect, oDb.ResponseMsg)
     Call qa_prc_count(booOk, True, lngPassed, lngFailed)
     Let lngRow = lngRow + 1&

     Call wsOut.Columns("A:J").AutoFit
     Let wsOut.Range("A" & VBA.CStr(lngRow)).Value2 = "TOTAL"
     Let wsOut.Range("G" & VBA.CStr(lngRow)).Value2 = VBA.CStr(lngPassed) & " passed / " & VBA.CStr(lngFailed) & " failed"
     Call VBA.MsgBox("XSA comprehensive battery complete: " & VBA.CStr(lngPassed) & " passed / " & VBA.CStr(lngFailed) & " failed", vbInformation, sFn)

EH:
     If VBA.Err.Number <> 0& Then
          Call qa_prc_record(wsOut, lngRow, "RUNNER", "Unexpected VBA error", "ALL", sFn, False, False, 0&, 0&, 0&, VBA.Err.Description)
          Call VBA.Err.Clear
     End If
     Set oRst = Nothing
     Set oDb = Nothing
     Set wsOut = Nothing

End Sub

Private Function qa_fnc_row_count(ByRef oDb As XSAEngine) As Long
     Dim oRst As XSARecordset
     Let qa_fnc_row_count = 0&
     If oDb.QueriesCountCorrect > 0& Then
          Set oRst = oDb.GetRecordset(1&)
          If Not oRst Is Nothing Then Let qa_fnc_row_count = oRst.LngNumRowsQuery
     End If
     Set oRst = Nothing
End Function

Private Sub qa_prc_count(ByVal booObtained As Boolean, ByVal booExpected As Boolean, ByRef lngPassed As Long, ByRef lngFailed As Long)
     If booObtained = booExpected Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
End Sub

Private Sub qa_prc_record(ByRef wsOut As Excel.Worksheet, ByVal lngRow As Long, ByVal strFamily As String, ByVal strCase As String, ByVal strMode As String, ByVal StrQuery As String, ByVal booExpected As Boolean, ByVal booObtained As Boolean, ByVal lngAffected As Long, ByVal lngObtainedCount As Long, ByVal lngCorrectQueries As Long, ByVal strDetail As String)
     Let wsOut.Cells(lngRow, 1&).Value2 = strFamily
     Let wsOut.Cells(lngRow, 2&).Value2 = strCase
     Let wsOut.Cells(lngRow, 3&).Value2 = strMode
     Let wsOut.Cells(lngRow, 4&).Value2 = StrQuery
     Let wsOut.Cells(lngRow, 5&).Value2 = booExpected
     Let wsOut.Cells(lngRow, 6&).Value2 = booObtained
     Let wsOut.Cells(lngRow, 7&).Value2 = VBA.IIf(booExpected = booObtained, "MATCH", "MISMATCH")
     Let wsOut.Cells(lngRow, 8&).Value2 = lngAffected
     Let wsOut.Cells(lngRow, 9&).Value2 = lngCorrectQueries
     Let wsOut.Cells(lngRow, 10&).Value2 = strDetail & " | Obtained rows=" & VBA.CStr(lngObtainedCount)
End Sub
