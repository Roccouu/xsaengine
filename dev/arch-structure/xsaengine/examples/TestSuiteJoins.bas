Attribute VB_Name = "TestSuiteJoins"
Option Explicit

Sub TestJoinSqlSuperpower()
     Dim db As XSAEngine
     Set db = New XSAEngine
     Dim rst As XSARecordset
     Dim booScss As Boolean, booHasRows As Boolean
     
     ' --------------------------------------------------------------------------
     ' EJEMPLO: INNER JOIN entre la tabla de ventas y la tabla de representantes
     ' Combina ambas matrices en memoria basándose en la condición ON.
     ' --------------------------------------------------------------------------
     'Set rst = db.XLGet("SELECT name, value, surname FROM sales INNER JOIN sales-rep ON sales.sales-rep = sales-rep.employee-number")
     'Set rst = db.XLGet("SELECT name, earns, departament FROM tbl_girls INNER JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id")
     'Call db.XSAGet("SELECT name, earns, departament AS area FROM tbl_girls LEFT JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id")
     'Call db.XSAGet("SELECT name, earns, tbl_departaments.departament AS area FROM tbl_girls LEFT JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id")
     Call db.XSAGet("SELECT g.name, g.earns, d.departament AS area FROM tbl_girls AS g LEFT JOIN tbl_departaments AS d ON g.departament = d.id")
     
     Let booScss = db.Success
     Let booHasRows = Not db.HasError()
     If booScss And booHasRows Then
          Set rst = db.GetRecordset
          Call MsgBox("¡JOIN ejecutado con éxito! Filas combinadas obtenidas: " & rst.LngNumRowsQuery, vbInformation, "Relational JOIN")
          
          ' Volcar el resultado unificado a la hoja activa en la celda A40
          Call rst.DumpToRange(ActiveSheet.Range("A60"))
     Else
          Call VBA.MsgBox("Aviso en JOIN: " & rst.ErrorMessage, vbExclamation, "Atención")
     End If
     
     Set db = Nothing
     Set rst = Nothing
     
End Sub
