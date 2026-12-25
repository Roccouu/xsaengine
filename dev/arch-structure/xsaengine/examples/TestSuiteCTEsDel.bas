Attribute VB_Name = "TestSuiteCTEsDel"
Option Explicit

' ------------------------------------------------------------------------------
' PROCEDURE INFORMATION ZONE
' Comments:     Local QA integration test suite for XSADel with Common Table
'               Expressions (CTEs - Modalidad A subqueries, Modalidad B
'               DELETE ... JOIN, chained CTEs with Window functions) and
'               wildcard DELETE BULK ... WHERE * against tbl_girls and
'               tbl_departaments.
' Arguments:    None
' Returns:      None (Sub)
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 22/12/2026    Roccou & Gemini     Created QA suite for DEL + CTEs (Modalidad A + B)
' ------------------------------------------------------------------------------
Public Sub TestSuiteCTEsDel()

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "TestSuiteCTEsDel"
     Dim oDel As XSAEngine
     Dim strSql As String
     Dim strReport As String
     Dim booOk As Boolean
     Dim lngPassed As Long
     Dim lngFailed As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Set oDel = New XSAEngine
     Let oDel.SilentMode = True
     Let lngPassed = 0&
     Let lngFailed = 0&
     Let strReport = "=== XSADel CTEs QA SUITE (MODALIDAD A + B) ===" & VBA.vbNewLine

     ' DEL-CTE-01 [Modalidad A]: WHERE id IN (SELECT ... FROM cte)
     Let strSql = "WITH LowEarners AS ( " & _
                  "    SELECT id FROM tbl_girls WHERE earns < 1000 AND id IS NOT NULL " & _
                  ") " & _
                  "DELETE FROM tbl_girls " & _
                  "WHERE id IN (SELECT id FROM LowEarners);"
     Let booOk = oDel.XSADel(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "DEL-CTE-01 [A - IN CTE]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oDel.AffectedRowsDel) & " | Msg=" & oDel.ResponseMsg & VBA.vbNewLine

     ' DEL-CTE-02 [Modalidad A]: WHERE earns = (SELECT MIN(...) FROM cte) escalar 1x1
     Let strSql = "WITH ActivePool AS ( " & _
                  "    SELECT earns FROM tbl_girls WHERE earns IS NOT NULL AND earns > 0 " & _
                  ") " & _
                  "DELETE FROM tbl_girls " & _
                  "WHERE earns = (SELECT MIN(earns) FROM ActivePool);"
     Let booOk = oDel.XSADel(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "DEL-CTE-02 [A - Scalar WHERE]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oDel.AffectedRowsDel) & " | Msg=" & oDel.ResponseMsg & VBA.vbNewLine

     ' DEL-CTE-03 [Modalidad B]: DELETE FROM tbl AS g INNER JOIN cte AS c ON ...
     Let strSql = "WITH TargetDepts AS ( " & _
                  "    SELECT id FROM tbl_departaments WHERE id >= 2 " & _
                  ") " & _
                  "DELETE FROM tbl_girls AS g " & _
                  "INNER JOIN TargetDepts AS c ON g.departament = c.id;"
     Let booOk = oDel.XSADel(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "DEL-CTE-03 [B - INNER JOIN CTE]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oDel.AffectedRowsDel) & " | Msg=" & oDel.ResponseMsg & VBA.vbNewLine

     ' DEL-CTE-04 [A + B Combinada]: CTEs encadenados + ROW_NUMBER() + DELETE ... JOIN
     Let strSql = "WITH Ranked AS ( " & _
                  "    SELECT id, ROW_NUMBER() OVER (ORDER BY earns ASC) AS rn " & _
                  "    FROM tbl_girls " & _
                  "    WHERE id IS NOT NULL AND earns IS NOT NULL " & _
                  "), BottomTwo AS ( " & _
                  "    SELECT id FROM Ranked WHERE rn <= 2 " & _
                  ") " & _
                  "DELETE FROM tbl_girls AS g " & _
                  "INNER JOIN BottomTwo AS b ON g.id = b.id;"
     Let booOk = oDel.XSADel(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "DEL-CTE-04 [Chained CTE + Window + JOIN]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oDel.AffectedRowsDel) & " | Msg=" & oDel.ResponseMsg & VBA.vbNewLine

     ' DEL-CTE-05 [Wildcard WHERE *]: DELETE BULK FROM tbl WHERE *
     Let strSql = "DELETE BULK FROM tbl_girls WHERE *;"
     Let booOk = oDel.XSADel(strSql)
     If booOk Then Let lngPassed = lngPassed + 1& Else Let lngFailed = lngFailed + 1&
     Let strReport = strReport & "DEL-CTE-05 [BULK WHERE *]: " & IIf(booOk, "PASS", "FAIL") & _
                     " | Rows=" & VBA.CStr(oDel.AffectedRowsDel) & " | Msg=" & oDel.ResponseMsg & VBA.vbNewLine

     Let strReport = strReport & VBA.vbNewLine & "TOTAL: " & VBA.CStr(lngPassed) & " Passed / " & VBA.CStr(lngFailed) & " Failed"
     Call VBA.MsgBox(strReport, vbInformation, "XSAEngine - TestSuiteCTEsDel")

EH:  ' PROGRAM FOOTER ZONE -----------------------------------------
     If VBA.Err.Number <> 0& Then
          Call VBA.MsgBox(sFn & " Critical Error: " & VBA.Err.Description, vbCritical, "XSAEngine")
     End If
     Set oDel = Nothing
     Let strSql = VBA.vbNullString
     Let strReport = VBA.vbNullString

End Sub


