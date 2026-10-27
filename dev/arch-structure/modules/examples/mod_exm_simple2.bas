Attribute VB_Name = "mod_exm_simple2"
Option Explicit
Sub EjemplosMotorSqlDefinitivo()
     Dim db As clsXlSqlAEngine
     Set db = New clsXlSqlAEngine
     
     Dim rst As clsXlRecordset
     Dim bulkRes As clsXlBulkResult
     Dim arrRst() As clsXlRecordset
     Dim i As Long
     
     Dim strQuery1 As String, strQuery2 As String, strQuery3 As String, strQuery4 As String, strQuery5 As String
     
     Let strQuery1 = "SELECT id, name, earns FROM tbl_girls WHERE name LIKE '*b*'"
     Let strQuery2 = "SELECT id, name, status, earns FROM tbl_girls WHERE status = 1 AND earns >= 1000"
     Let strQuery3 = "SELECT * FROM tbl_girls WHERE +1-id = 1"
     Let strQuery4 = "SELECT name FROM tbl_girls WHERE status = 1; SELECT name FROM tbl_girls WHERE earns >= 700"
     Let strQuery5 = "SELECT * FROM tbl_girls WHERE id = 1; SELECT * FROM tbl_girls WHERE id = 2"
    
    ' --------------------------------------------------------------------------
    ' CASO 1: Consulta SELECT simple con operador LIKE y comodín (%)
    ' --------------------------------------------------------------------------
    'Set rst = db.MGet("SELECT id, name, earns FROM tbl_girls WHERE name LIKE 'A%'")
    Set rst = db.XLGet(strQuery1)

    If rst.booSuccess And rst.HasRows() Then
        'MsgBox "Caso 1 - Encontrados: " & rst.lngNumRowsQuery & " registros que empiezan con 'A'.", vbInformation, "Caso 1"
        MsgBox "Caso 1 - Encontrados: " & rst.LngNumRowsQuery & " registros que contienen 'b'.", vbInformation, "Caso 1"
        ' Volcar a la hoja activa en la celda A10
        Call rst.DumpToRange(ActiveSheet.Range("A10"))
    Else
        MsgBox "Caso 1 - Aviso: " & rst.StrMsgError, vbExclamation, "Caso 1"
    End If
'    Exit Sub
    
    ' --------------------------------------------------------------------------
    ' CASO 2: Consulta compleja con operadores lógicos AND / OR y Operador IN
    ' --------------------------------------------------------------------------
    'Set rst = db.MGet("SELECT id, name, status, earns FROM tbl_girls WHERE status = 'ACTIVO' AND earns >= 1000")
    Set rst = db.XLGet(strQuery2)

    If rst.booSuccess And rst.HasRows() Then
        MsgBox "Caso 2 - Registros activos con ingresos >= 1000 y status activo: " & rst.LngNumRowsQuery, vbInformation, "Caso 2"
        ' Obtener un valor específico usando el método seguro de la clase (Fila 1, Columna 2)
        Dim strPrimerNombre As String
        Let strPrimerNombre = rst.GetValue(1, 2)
        Debug.Print "Caso 2 - Primer nombre del resultado: " & strPrimerNombre
        Call rst.DumpToRange(ActiveSheet.Range("A20"))
    End If
'    Exit Sub

    ' --------------------------------------------------------------------------
    ' CASO 3: Uso del Hint de Autoincremento (+0-id) y Siguiente ID sugerido
    ' --------------------------------------------------------------------------
    Set rst = db.XLGet(strQuery3)

    If rst.booSuccess Then
        MsgBox "Caso 3 - El ID máximo actual es: " & rst.LngMaxId & vbCrLf & _
               "El siguiente ID sugerido para un INSERT es: " & rst.LngNextId, vbInformation, "Caso 3"
        Call rst.DumpToRange(ActiveSheet.Range("A30"))
    End If
'    Exit Sub

    ' --------------------------------------------------------------------------
    ' CASO 4: Consultas Múltiples (BULK) usando el Objeto Contenedor (MGetBulk)
    ' Permite recorrer los resultados con un bucle For Each nativo elegante.
    ' --------------------------------------------------------------------------
    'Set bulkRes = db.MGetBulk("SELECT name FROM tbl_girls WHERE status = 'ACTIVO'; SELECT name FROM tbl_boys WHERE status = 'ACTIVO'")
    Set bulkRes = db.XLGetBulk(strQuery4)

    If bulkRes.booSuccess Then
        Dim rstItem As clsXlRecordset
        Dim lngConsultaIndex As Long
        lngConsultaIndex = 1

        For Each rstItem In bulkRes.colRsts
            If rstItem.HasRows() Then
                MsgBox "Caso 4 - Consulta #" & lngConsultaIndex & " arrojó " & rstItem.LngNumRowsQuery & " filas.", vbInformation, "Bulk Contenedor"
                Call rstItem.DumpToRange(ActiveSheet.Range("A" & 35 + (rstItem.LngNumRowsQuery * lngConsultaIndex)))
            End If
            lngConsultaIndex = lngConsultaIndex + 1
        Next rstItem
    End If
'    Exit Sub

    ' --------------------------------------------------------------------------
    ' CASO 5: Consultas Múltiples (BULK) usando el Arreglo Tradicional (MGetBulkArray)
    ' Ideal si prefieres trabajar con índices numéricos directos de arreglos de objetos.
    ' --------------------------------------------------------------------------
    'Let arrRst = db.MGetBulkArray("SELECT * FROM tbl_girls WHERE id = 1; SELECT * FROM tbl_girls WHERE id = 2")
    Let arrRst = db.XLGetBulkArray(strQuery5)
    
    If Not IsEmpty(arrRst) Then
        For i = LBound(arrRst) To UBound(arrRst)
            If arrRst(i).booSuccess And arrRst(i).HasRows() Then
                Debug.Print "Caso 5 - Arreglo Bulk - Elemento " & i & " - Registros: " & arrRst(i).LngNumRowsQuery
                Call arrRst(i).DumpToRange(ActiveSheet.Range("A" & 55 + (i * (arrRst(i).LngNumRowsQuery + 2))))
            End If
        Next i
    End If
    
    MsgBox "¡Todas las pruebas del motor artesanal definitivo concluyeron con éxito!", vbInformation, "Cúspide Alcanzada"
End Sub

