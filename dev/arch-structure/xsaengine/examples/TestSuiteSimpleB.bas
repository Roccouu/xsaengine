Attribute VB_Name = "TestSuiteSimpleB"
Option Explicit
Sub EjemplosMotorSqlDefinitivo()
     Dim db As XSAEngine
     Set db = New XSAEngine

     Dim rst As XSARecordset
     Dim arrRst() As XSARecordset
     Dim i As Long

     Dim strQuery1 As String, strQuery2 As String, strQuery3 As String, strQuery4 As String, strQuery5 As String

     Let strQuery1 = "SELECT id, name, earns FROM tbl_girls WHERE name LIKE '*b*'"
'     Let strQuery1 = "SELECT id, name, earns FROM tbl_girls WHERE name LIKE '%g%'"
     Let strQuery2 = "SELECT id, name, status, earns FROM tbl_girls WHERE status = 1 AND earns >= 1000"
     Let strQuery3 = "SELECT * FROM tbl_girls WHERE AI_FIELD(id)"
     Let strQuery4 = "SELECT name FROM tbl_girls WHERE status = 1; SELECT name FROM tbl_girls WHERE earns >= 700"
     Let strQuery5 = "SELECT * FROM tbl_girls WHERE id = 1; SELECT * FROM tbl_girls WHERE id = 2"

    ' --------------------------------------------------------------------------
    ' CASO 1: Consulta SELECT simple con operador LIKE y comodín (%)
    ' --------------------------------------------------------------------------
    'Set rst = db.MGet("SELECT id, name, earns FROM tbl_girls WHERE name LIKE 'A%'")
    Call db.XSAGet(strQuery1)

    If db.Success And db.QueriesCountCorrect > 0 Then
        Set rst = db.GetRecordset
    
        'MsgBox "Caso 1 - Encontrados: " & rst.lngNumRowsQuery & " registros que empiezan con 'A'.", vbInformation, "Caso 1"
        Call VBA.MsgBox("Caso 1 - Encontrados: " & rst.LngNumRowsQuery & " registros que contienen 'b'.", vbInformation, "Caso 1")
        ' Volcar a la hoja activa en la celda A10
        Call rst.DumpToRange(ActiveSheet.Range("A15"))
    Else
        Call MsgBox("Caso 1 - Aviso: " & rst.ErrorMessage, vbExclamation, "Caso 1")
    End If
'    Exit Sub

    ' --------------------------------------------------------------------------
    ' CASO 2: Consulta compleja con operadores lógicos AND / OR y Operador IN
    ' --------------------------------------------------------------------------
    'Set rst = db.MGet("SELECT id, name, status, earns FROM tbl_girls WHERE status = 'ACTIVO' AND earns >= 1000")
    Call db.XSAGet(strQuery2)

    If db.Success And db.QueriesCountCorrect > 0 Then
        Set rst = db.GetRecordset
        Call VBA.MsgBox("Caso 2 - Registros activos con ingresos >= 1000 y status activo: " & rst.LngNumRowsQuery, vbInformation, "Caso 2")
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
    Call db.XSAGet(strQuery3)

    If db.Success And db.QueriesCountCorrect > 0 Then
        Set rst = db.GetRecordset
        Call VBA.MsgBox("Caso 3 - El ID máximo actual es: " & rst.lngMaxId & vbCrLf & _
               "El siguiente ID sugerido para un INSERT es: " & rst.LngNextId, vbInformation, "Caso 3")
        Call rst.DumpToRange(ActiveSheet.Range("A28"))
    End If
'    Exit Sub

    ' --------------------------------------------------------------------------
    ' CASO 4: Consultas Múltiples (BULK) usando el Objeto Contenedor (MGetBulk)
    ' Permite recorrer los resultados con un bucle For Each nativo elegante.
    ' --------------------------------------------------------------------------
    'Set bulkRes = db.MGetBulk("SELECT name FROM tbl_girls WHERE status = 'ACTIVO'; SELECT name FROM tbl_boys WHERE status = 'ACTIVO'")
    Call db.XSAGet(strQuery4)

    If db.Success Then
        Dim RstItem As XSARecordset
        Dim lngConsultaIndex As Long
        Let lngConsultaIndex = 1

        For Each RstItem In db.GetRecordsets
            If RstItem.HasRows() Then
                MsgBox "Caso 4 - Consulta #" & lngConsultaIndex & " arrojó " & RstItem.LngNumRowsQuery & " filas.", vbInformation, "Bulk Contenedor"
                Call RstItem.DumpToRange(ActiveSheet.Range("A" & 30 + (RstItem.LngNumRowsQuery * lngConsultaIndex)))
            End If
            lngConsultaIndex = lngConsultaIndex + 1
        Next RstItem
    End If
'    Exit Sub

    ' --------------------------------------------------------------------------
    ' CASO 5: Consultas Múltiples (BULK) usando el Arreglo Tradicional (MGetBulkArray)
    ' Ideal si prefieres trabajar con índices numéricos directos de arreglos de objetos.
    ' --------------------------------------------------------------------------
    'Let arrRst = db.MGetBulkArray("SELECT * FROM tbl_girls WHERE id = 1; SELECT * FROM tbl_girls WHERE id = 2")
    Call db.XSAGet(strQuery5)

    If db.Success And db.QueriesCountCorrect > 0 Then
        Let arrRst = db.GetRecordsetsAsArray
        For i = LBound(arrRst) To UBound(arrRst)
            If arrRst(i).Success And arrRst(i).HasRows() Then
                Debug.Print "Caso 5 - Arreglo Bulk - Elemento " & i & " - Registros: " & arrRst(i).LngNumRowsQuery
                Call arrRst(i).DumpToRange(ActiveSheet.Range("A" & 60 + (i * (arrRst(i).LngNumRowsQuery + 2))))
            End If
        Next i
    End If

    MsgBox "¡Todas las pruebas del motor artesanal definitivo concluyeron con éxito!", vbInformation, "Cúspide Alcanzada"
End Sub

