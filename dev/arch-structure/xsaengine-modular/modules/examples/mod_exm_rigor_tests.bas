Attribute VB_Name = "mod_exm_rigor_tests"
Option Explicit

Sub TestRigorSqlSuperpower()
    Dim db As clsXlSqlAEngine
    Set db = New clsXlSqlAEngine
    Dim rst As clsXlRecordset
    Dim booScss As Boolean, booHasRows As Boolean
    
     Dim strQuery1 As String, strQuery2 As String, strQuery3 As String, strQuery4 As String
     
     Let strQuery1 = "SELECT COUNT(*), SUM(earns), AVG(earns), MAX(earns), MIN(earns) FROM tbl_girls ORDER BY earns DESC LIMIT 3"
     'Let strQuery2 = "SELECT tbl_girls.name AS EmpleadoEstrella, tbl_girls.earns AS SalarioNeto, tbl_departaments.departament AS AreaTrabajo FROM tbl_girls INNER JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id ORDER BY SalarioNeto DESC"
     Let strQuery2 = "SELECT tbl_girls.name AS EmpleadoEstrella, tbl_girls.earns AS SalarioNeto, tbl_departaments.departament AS AreaTrabajo FROM tbl_girls INNER JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id ORDER BY SalarioNeto ASC"
     Let strQuery3 = "SELECT tbl_girls.name AS Colaborador, tbl_departaments.departament AS Seccion FROM tbl_girls LEFT JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id ORDER BY Colaborador ASC"
     Let strQuery4 = "SELECT tbl_departaments.departament AS Area, tbl_girls.name AS Empleado FROM tbl_girls RIGHT JOIN tbl_departaments ON tbl_girls.departament = tbl_departaments.id ORDER BY Area DESC"
    
    ' --------------------------------------------------------------------------
    ' EJEMPLO 1: INNER JOIN entre la tabla de ventas y la tabla de representantes
    ' Combina ambas matrices en memoria basándose en la condición ON.
    ' --------------------------------------------------------------------------
    Set rst = db.XLGet(strQuery1)
    
    Let booScss = rst.booSuccess
    Let booHasRows = rst.HasRows()
    If booScss And booHasRows Then
        Call VBA.MsgBox("¡Ejemplo 1: ejecutado con éxito! Filas combinadas obtenidas: " & rst.LngNumRowsQuery _
        & VBA.vbNewLine & strQuery1, vbInformation, "Relational JOIN")
        ' Volcar el resultado unificado a la hoja activa en la celda A40
        Call rst.DumpToRange(ActiveSheet.Range("A15"))
    Else
        Call VBA.MsgBox("Aviso en JOIN: " & rst.StrMsgError, vbExclamation, "Atención")
    End If
'Exit Sub

    ' --------------------------------------------------------------------------
    ' EJEMPLO 2: INNER JOIN entre la tabla de ventas y la tabla de representantes
    ' Combina ambas matrices en memoria basándose en la condición ON.
    ' --------------------------------------------------------------------------
    Set rst = db.XLGet(strQuery2)
    
    Let booScss = rst.booSuccess
    Let booHasRows = rst.HasRows()
    If booScss And booHasRows Then
        Call VBA.MsgBox("¡JOIN ejecutado con éxito! Filas combinadas obtenidas: " & rst.LngNumRowsQuery _
        & VBA.vbNewLine & strQuery2, vbInformation, "Relational JOIN")
        ' Volcar el resultado unificado a la hoja activa en la celda A40
        Call rst.DumpToRange(ActiveSheet.Range("A25"))
    Else
        Call VBA.MsgBox("Aviso en JOIN: " & rst.StrMsgError, vbExclamation, "Atención")
    End If
'Exit Sub

    ' --------------------------------------------------------------------------
    ' EJEMPLO 3: INNER JOIN entre la tabla de ventas y la tabla de representantes
    ' Combina ambas matrices en memoria basándose en la condición ON.
    ' --------------------------------------------------------------------------
    Set rst = db.XLGet(strQuery3)
    
    Let booScss = rst.booSuccess
    Let booHasRows = rst.HasRows()
    If booScss And booHasRows Then
        Call VBA.MsgBox("¡JOIN ejecutado con éxito! Filas combinadas obtenidas: " & rst.LngNumRowsQuery _
        & VBA.vbNewLine & strQuery3, vbInformation, "Relational JOIN")
        ' Volcar el resultado unificado a la hoja activa en la celda A40
        Call rst.DumpToRange(ActiveSheet.Range("A35"))
    Else
        Call VBA.MsgBox("Aviso en JOIN: " & rst.StrMsgError, vbExclamation, "Atención")
    End If


    ' --------------------------------------------------------------------------
    ' EJEMPLO 4: INNER JOIN entre la tabla de ventas y la tabla de representantes
    ' Combina ambas matrices en memoria basándose en la condición ON.
    ' --------------------------------------------------------------------------
    Set rst = db.XLGet(strQuery4)
    
    Let booScss = rst.booSuccess
    Let booHasRows = rst.HasRows()
    If booScss And booHasRows Then
        Call VBA.MsgBox("¡JOIN ejecutado con éxito! Filas combinadas obtenidas: " & rst.LngNumRowsQuery _
        & VBA.vbNewLine & strQuery4, vbInformation, "Relational JOIN")
        ' Volcar el resultado unificado a la hoja activa en la celda A40
        Call rst.DumpToRange(ActiveSheet.Range("A45"))
    Else
        Call VBA.MsgBox("Aviso en JOIN: " & rst.StrMsgError, vbExclamation, "Atención")
    End If

End Sub

