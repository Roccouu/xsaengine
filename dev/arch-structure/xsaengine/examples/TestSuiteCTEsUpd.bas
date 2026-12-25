Attribute VB_Name = "TestSuiteCTEsUpd"
Option Explicit

' ------------------------------------------------------------------------------
' PROCEDURE INFORMATION ZONE
' Comments:     Local QA integration test suite for XSAUpd with Common Table
'               Expressions (CTEs - Modalidad A subqueries & Modalidad B
'               UPDATE ... FROM / JOIN) against tbl_girls and tbl_departaments.
' Arguments:    None
' Returns:      None (Sub)
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 22/12/2026    Roccou & Gemini     Created QA suite for UPD + CTEs (Modalidad A + B)
' ------------------------------------------------------------------------------
Public Sub TestSuiteUpdCETs()

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "TestSuiteUpdCETs"
     Dim oUpd As XSAEngine
     Dim strSql As String
     Dim strReport As String
     Dim booOk As Boolean
     Dim lngPassed As Long
     Dim lngFailed As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Set oUpd = New XSAEngine
     Let oUpd.SilentMode = True
     Let lngPassed = 0&
     Let lngFailed = 0&
     Let strReport = "=== XSAUpd CTEs QA SUITE (MODALIDAD A + B) ===" & VBA.vbNewLine

     ' CTE-01 [Modalidad A]: WHERE id IN (SELECT ... FROM cte)
     Let strSql = "WITH HighEarners AS ( " & _
                  "    SELECT id FROM tbl_girls WHERE earns >= 4500 AND id IS NOT NULL " & _
                  ") " & _
                  "UPDATE tbl_girls SET status = 'TOP_TIER' " & _
                  "WHERE id IN (SELECT id FROM HighEarners);"
     Let booOk = oUpd.XSAUpd(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "CTE-01 [A - IN CTE]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oUpd.AffectedRowsUpd) & " | Msg=" & oUpd.ResponseMsg & VBA.vbNewLine

     ' CTE-02 [Modalidad A]: SET col = (SELECT AVG(...) FROM cte) escalar 1x1
     Let strSql = "WITH ValidSalaries AS ( " & _
                  "    SELECT earns FROM tbl_girls WHERE earns IS NOT NULL AND earns > 0 " & _
                  ") " & _
                  "UPDATE tbl_girls " & _
                  "SET earns = (SELECT ROUND(AVG(earns), 2) FROM ValidSalaries), status = 'NORMALIZED' " & _
                  "WHERE earns IS NULL;"
     Let booOk = oUpd.XSAUpd(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "CTE-02 [A - Scalar SET]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oUpd.AffectedRowsUpd) & " | Msg=" & oUpd.ResponseMsg & VBA.vbNewLine

     ' CTE-03 [Modalidad B]: UPDATE tbl AS g SET ... FROM cte AS d WHERE ... (Estilo PostgreSQL + GROUP BY)
     Let strSql = "WITH DeptAvg AS ( " & _
                  "    SELECT departament, ROUND(AVG(earns), 2) AS avg_dept " & _
                  "    FROM tbl_girls " & _
                  "    WHERE departament IS NOT NULL AND earns IS NOT NULL " & _
                  "    GROUP BY departament " & _
                  ") " & _
                  "UPDATE tbl_girls AS g " & _
                  "SET g.earns = d.avg_dept, g.status = 'DEPT_SYNC' " & _
                  "FROM DeptAvg AS d " & _
                  "WHERE g.departament = d.departament;"
     Let booOk = oUpd.XSAUpd(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "CTE-03 [B - FROM CTE]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oUpd.AffectedRowsUpd) & " | Msg=" & oUpd.ResponseMsg & VBA.vbNewLine

     ' CTE-04 [Modalidad B]: UPDATE tbl SET ... FROM tbl g INNER JOIN cte c ON ... (Estilo T-SQL)
     Let strSql = "WITH DeptCatalog AS ( " & _
                  "    SELECT id, departament FROM tbl_departaments " & _
                  ") " & _
                  "UPDATE tbl_girls " & _
                  "SET status = 'DEPT_VERIFIED' " & _
                  "FROM tbl_girls g INNER JOIN DeptCatalog c ON g.departament = c.id;"
     Let booOk = oUpd.XSAUpd(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "CTE-04 [B - INNER JOIN CTE]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oUpd.AffectedRowsUpd) & " | Msg=" & oUpd.ResponseMsg & VBA.vbNewLine

     ' CTE-05 [A + B Combinada]: CTEs encadenados + ROW_NUMBER() + CASE WHEN + ENCDEC('ENC')
     Let strSql = "WITH RankedGirls AS ( " & _
                  "    SELECT id, name, earns, ROW_NUMBER() OVER (ORDER BY earns DESC) AS rn " & _
                  "    FROM tbl_girls " & _
                  "    WHERE id IS NOT NULL AND earns IS NOT NULL " & _
                  "), TopTwo AS ( " & _
                  "    SELECT id, rn FROM RankedGirls WHERE rn <= 2 " & _
                  ") " & _
                  "UPDATE tbl_girls AS g " & _
                  "SET g.name = ENCDEC('ENC', g.name), " & _
                  "    g.status = CASE WHEN t.rn = 1 THEN 'GOLD_1' ELSE 'SILVER_2' END " & _
                  "FROM TopTwo AS t " & _
                  "WHERE g.id = t.id;"
     Let booOk = oUpd.XSAUpd(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "CTE-05 [Chained CTE + Window + ENCDEC]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oUpd.AffectedRowsUpd) & " | Msg=" & oUpd.ResponseMsg & VBA.vbNewLine

     Let strReport = strReport & VBA.vbNewLine & "TOTAL: " & VBA.CStr(lngPassed) & " Passed / " & VBA.CStr(lngFailed) & " Failed"
     Call VBA.MsgBox(strReport, vbInformation, "XSAEngine - TestSuiteUpdCETs")

EH:  ' PROGRAM FOOTER ZONE -----------------------------------------
     If VBA.Err.Number <> 0& Then
          Call VBA.MsgBox(sFn & " Critical Error: " & VBA.Err.Description, vbCritical, "XSAEngine")
     End If
     Set oUpd = Nothing
     Let strSql = VBA.vbNullString
     Let strReport = VBA.vbNullString

End Sub


