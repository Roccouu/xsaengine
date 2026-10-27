Attribute VB_Name = "mod_exm_version_utilities"
Option Explicit

Sub TestSuperpoderesFase2()
    Dim db As clsXlSqlAEngine
    Set db = New clsXlSqlAEngine
    Dim rst As clsXlRecordset
    
    ' 1. Obtener Versión del Motor
    Set rst = db.XLGet("SELECT VERSION()")
    If rst.booSuccess Then
        MsgBox "Versión del motor: " & rst.GetValue(2, 1), vbInformation, "VERSION()"
    End If
    
    ' 2. Conteo total de registros
    Set rst = db.XLGet("SELECT COUNT(*) FROM tbl_girls")
    If rst.booSuccess Then
        MsgBox "Total de registros en tbl_girls: " & rst.GetValue(2, 1), vbInformation, "COUNT(*)"
    End If
    
    ' 3. Suma y Promedio de ingresos (SUM / AVG)
    Set rst = db.XLGet("SELECT SUM(earns) FROM tbl_girls")
    If rst.booSuccess Then
        MsgBox "Suma total de ingresos: " & rst.GetValue(2, 1), vbInformation, "SUM(earns)"
    End If
End Sub
