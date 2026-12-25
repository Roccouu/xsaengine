Attribute VB_Name = "TestSuiteVersion"
Option Explicit

Sub TestSuperpoderesFase2()
    Dim db As XSAEngine
    Set db = New XSAEngine
    Dim rst As XSARecordset

    ' 1. Obtener Versión del Motor
    Call db.XSAGet("SELECT VERSION() AS Versión")
    If db.Success Then
        Set rst = db.GetRecordset
        MsgBox "Versión del motor: " & rst.GetValue(2, 1), vbInformation, "VERSION()"
    End If

    ' 2. Conteo total de registros
    Call db.XSAGet("SELECT COUNT(*) AS registros FROM tbl_girls")
    If db.Success Then
        Set rst = db.GetRecordset
        MsgBox "Total de registros en tbl_girls: " & rst.GetValue(2, 1), vbInformation, "COUNT(*)"
    End If

    ' 3. Suma y Promedio de ingresos (SUM / AVG)
    Call db.XSAGet("SELECT SUM(earns) AS total_sueldos FROM tbl_girls")
    If db.Success Then
        Set rst = db.GetRecordset
        MsgBox "Suma total de ingresos: " & rst.GetValue(2, 1), vbInformation, "SUM(earns)"
    End If
End Sub
