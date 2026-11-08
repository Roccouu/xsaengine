Attribute VB_Name = "mod_exm_joins"
Option Explicit

Sub TestJoinSqlSuperpower()
    Dim db As clsXlSqlAEngine
    Set db = New clsXlSqlAEngine
    Dim rst As clsXlRecordset
    Dim booScss As Boolean, booHasRows As Boolean
    
    ' --------------------------------------------------------------------------
    ' EJEMPLO: INNER JOIN entre la tabla de ventas y la tabla de representantes
    ' Combina ambas matrices en memoria basándose en la condición ON.
    ' --------------------------------------------------------------------------
    'Set rst = db.XLGet("SELECT name, value, surname FROM sales INNER JOIN sales-rep ON sales.sales-rep = sales-rep.employee-number")
    'Set rst = db.XLGet("SELECT name, earns, departament FROM tbl_girls INNER JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id")
    Set rst = db.XLGet("SELECT name, earns, departament AS area FROM tbl_girls LEFT JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id")
    
    Let booScss = rst.booSuccess
    Let booHasRows = rst.HasRows()
    If booScss And booHasRows Then
        MsgBox "¡JOIN ejecutado con éxito! Filas combinadas obtenidas: " & rst.LngNumRowsQuery, vbInformation, "Relational JOIN"
        
        ' Volcar el resultado unificado a la hoja activa en la celda A40
        rst.DumpToRange ActiveSheet.Range("A40")
    Else
        MsgBox "Aviso en JOIN: " & rst.StrMsgError, vbExclamation, "Atención"
    End If
End Sub
