Attribute VB_Name = "mod_exm_limit_and_orders"
Option Explicit

Private Sub limit_and_orders_by()

     Dim db As clsXlSqlAEngine
     Set db = New clsXlSqlAEngine
     Dim rst As clsXlRecordset
     
     ' 1. Prueba de ORDER BY y LIMIT (Obtener los 3 empleados con mayor ingreso)
     Set rst = db.XLGet("SELECT id, name, earns FROM tbl_girls ORDER BY earns DESC LIMIT 3")
     'Set rst = db.XLGet("SELECT id, name, earns FROM tbl_girls WHERE earns >= 1000 ORDER BY earns ASC LIMIT 3")
     
     If rst.booSuccess And rst.HasRows() Then
         MsgBox "Top 3 salarios más altos obtenidos con éxito.", vbInformation, "Fase 1 - LIMIT & ORDER BY"
         Call rst.DumpToRange(ActiveSheet.Range("A20"))
     End If
'Exit Sub
     ' 2. Prueba con Offset y Limit (Paginación: salta 2 registros y trae los siguientes 2)
     Set rst = db.XLGet("SELECT id, name, earns FROM tbl_girls ORDER BY id DESC LIMIT 2, 4")
     'Set rst = db.XLGet("SELECT id, name, earns FROM tbl_girls ORDER BY id ASC LIMIT 3, 2")
     
     If rst.booSuccess And rst.HasRows() Then
         MsgBox "Paginación aplicada (Offset 2, Limit 2).", vbInformation, "Fase 1 - Paginación"
         Call rst.DumpToRange(ActiveSheet.Range("A40"))
     End If

End Sub
