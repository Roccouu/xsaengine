Attribute VB_Name = "QAExtendedJoinSuite"
Option Explicit

Public Sub RunExtendedJoinBattery()
     Dim wsOut As Excel.Worksheet
     Dim db As XSAEngine
     Dim rst As XSARecordset
     Dim vecQueries As Variant
     Dim lngRows As Variant
     Dim i As Long
     Dim lngExpected As Long
     Dim strSql As String
     Dim booOk As Boolean

     Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
     Let wsOut.Name = "QA_Extended_Joins"
     Let wsOut.Range("A1:G1").Value2 = VBA.Array("Case", "Query", "Success", "Rows", "Expected Rows", "Status", "Detail")

     Let vecQueries = VBA.Array( _
          "SELECT g.name, g.earns, d.departament AS area FROM tbl_girls AS g LEFT JOIN tbl_departaments AS d ON g.departament = d.id", _
          "SELECT g.name, d.departament AS area FROM tbl_girls AS g INNER JOIN tbl_departaments AS d ON g.departament = d.id", _
          "SELECT d.departament AS area, COUNT(*) AS girls_count FROM tbl_girls AS g LEFT JOIN tbl_departaments AS d ON g.departament = d.id GROUP BY d.departament", _
          "SELECT d.departament AS area, COUNT(*) AS girls_count, SUM(g.earns) AS total_earns FROM tbl_girls AS g LEFT JOIN tbl_departaments AS d ON g.departament = d.id GROUP BY d.departament HAVING COUNT(*) >= 2", _
          "WITH GirlDepartments AS (SELECT g.name, g.earns, d.departament AS area FROM tbl_girls AS g LEFT JOIN tbl_departaments AS d ON g.departament = d.id) SELECT area, COUNT(*) AS girls_count, AVG(earns) AS avg_earns FROM GirlDepartments GROUP BY area HAVING COUNT(*) >= 2")

     Set db = New XSAEngine
     Let db.SilentMode = True

     For i = LBound(vecQueries) To UBound(vecQueries)
          Let strSql = VBA.CStr(vecQueries(i))
          Let booOk = db.XSAGet(strSql)
          Let lngRows = 0&
          If booOk And db.QueriesCountCorrect > 0& Then
               Set rst = db.GetRecordset
               'Call rst.DumpToRange(ActiveSheet.Range("I1"))
               If Not rst Is Nothing Then Let lngRows = rst.LngNumRowsQuery
          End If

          Select Case i
               Case 0, 1: Let lngExpected = 12&
               Case 2: Let lngExpected = 7&
               Case 3: Let lngExpected = 3&
               Case 4: Let lngExpected = 3&
          End Select

          Let wsOut.Cells(i + 2&, 1&).Value2 = "Case " & VBA.CStr(i + 1&)
          Let wsOut.Cells(i + 2&, 2&).Value2 = strSql
          Let wsOut.Cells(i + 2&, 3&).Value2 = booOk
          Let wsOut.Cells(i + 2&, 4&).Value2 = lngRows
          Let wsOut.Cells(i + 2&, 5&).Value2 = lngExpected
          Let wsOut.Cells(i + 2&, 6&).Value2 = VBA.IIf(booOk And lngRows = lngExpected, "MATCH", "MISMATCH")
          Let wsOut.Cells(i + 2&, 7&).Value2 = db.ResponseMsg
          Set rst = Nothing
     Next i

     Call wsOut.Columns("A:G").AutoFit
     Set db = Nothing
End Sub
