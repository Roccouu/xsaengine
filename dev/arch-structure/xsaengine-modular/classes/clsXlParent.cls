VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlParent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlParent
' DESCRIPTION: Parent class, for bulk operations
' ==============================================================================

Private pTargetRng As Range
Private pListObj As ListObject
Private sFN As String

' ------------------------------------------------------------------------------
' INICIALIZADORES / PROPIEDADES
' ------------------------------------------------------------------------------
Public Property Set TargetRange(ByVal rhs As Range)
    Set pTargetRng = rhs
    Set pListObj = Nothing
End Property

Public Property Get TargetRange() As Range
    Set TargetRange = pTargetRng
End Property

Public Property Set targetListObject(ByVal rhs As ListObject)
    Set pListObj = rhs
    If Not pListObj Is Nothing Then
        Set pTargetRng = pListObj.DataBodyRange
    End If
End Property

Public Property Get targetListObject() As ListObject
    Set targetListObject = pListObj
End Property

' ==============================================================================
' 1. OPERACIONES SET (INSERT MASIVO POR LOTES EN MEMORIA)
' ==============================================================================
Public Function SetBulk(ByRef vntDataArray As Variant) As Boolean
    ' Inserción masiva directamente desde un Array 1D o 2D
    Dim lngRowsToAdd As Long, lngColsToAdd As Long
    Dim lngStartRow As Long, lngTotalRowsExist As Long
    Dim vntData2D As Variant
    Dim rDestination As Range
    
    Let sFN = "MDL::SetBulk"
    On Error GoTo EH
    
    Let SetBulk = False
    If IsEmpty(vntDataArray) Then Exit Function
    
    ' Garantizar matriz 2D en base 0
    Let vntData2D = NormalizarArrayA2DBaseZero(vntDataArray)
    
    Let lngRowsToAdd = UBound(vntData2D, 1) + 1
    Let lngColsToAdd = UBound(vntData2D, 2) + 1
    
    Call AlternarOptimizacionesExcel(False)
    
    ' Caso A: Trabajar sobre ListObject
    If Not pListObj Is Nothing Then
        If pListObj.DataBodyRange Is Nothing Then
            Set rDestination = pListObj.HeaderRowRange.offset(1, 0).Resize(lngRowsToAdd, lngColsToAdd)
        Else
            Let lngTotalRowsExist = pListObj.DataBodyRange.Rows.Count
            Set rDestination = pListObj.DataBodyRange.Cells(lngTotalRowsExist + 1, 1).Resize(lngRowsToAdd, lngColsToAdd)
        End If
        
        ' Asignación en bloque (Memory To Sheet)
        Let rDestination.Value = vntData2D
        Set pTargetRng = pListObj.DataBodyRange
        
    ' Caso B: Trabajar sobre Rango Libre
    ElseIf Not pTargetRng Is Nothing Then
        Let lngTotalRowsExist = pTargetRng.Rows.Count
        Set rDestination = pTargetRng.Cells(lngTotalRowsExist + 1, 1).Resize(lngRowsToAdd, lngColsToAdd)
        Let rDestination.Value = vntData2D
        Set pTargetRng = pTargetRng.Resize(lngTotalRowsExist + lngRowsToAdd, pTargetRng.Columns.Count)
    End If
    
    Call AlternarOptimizacionesExcel(True)
    Let SetBulk = True
    Exit Function

EH:
    Call AlternarOptimizacionesExcel(True)
    If Not VBA.Err.Number = 0 Then Call Me.ErrorHandler_EHRaise(sFN)
End Function

' ==============================================================================
' 2. OPERACIONES GET (EXTRACCIÓN DE DATOS)
' ==============================================================================

' ------------------------------------------------------------------------------
' 2.A: GET COMO ARRAYS (1D SI ES 1 COL/FILA, 2D SI SON VARIAS, BASE ZERO)
' ------------------------------------------------------------------------------
Public Function GetAsArray( _
    Optional ByVal lngStartRow As Long = 0, _
    Optional ByVal lngEndRow As Long = -1, _
    Optional ByVal LngStartCol As Long = 0, _
    Optional ByVal lngEndCol As Long = -1) As Variant
    
    Dim vntFullTable As Variant
    Dim vntSubArray As Variant
    Dim lngR As Long, lngC As Long
    Dim lngMaxR As Long, lngMaxC As Long
    Dim lngOutR As Long, lngOutC As Long
    
    Let sFN = "MDL::GetAsArray"
    On Error GoTo EH
    
    If pTargetRng Is Nothing Then
        Let GetAsArray = Empty
        Exit Function
    End If
    
    ' Carga rápida a RAM
    Let vntFullTable = pTargetRng.Value
    If Not IsArray(vntFullTable) Then
        ' Si es una sola celda
        ReDim vntFullTable(1 To 1, 1 To 1)
        Let vntFullTable(1, 1) = pTargetRng.Value
    End If
    
    Let lngMaxR = UBound(vntFullTable, 1) - 1
    Let lngMaxC = UBound(vntFullTable, 2) - 1
    
    ' Ajuste de parámetros por defecto
    If lngEndRow = -1 Or lngEndRow > lngMaxR Then Let lngEndRow = lngMaxR
    If lngEndCol = -1 Or lngEndCol > lngMaxC Then Let lngEndCol = lngMaxC
    
    ' Caso 1: Una sola fila y una sola columna -> Array 1D de 1 elemento
    If lngStartRow = lngEndRow And LngStartCol = lngEndCol Then
        ReDim vntSubArray(0 To 0)
        Let vntSubArray(0) = vntFullTable(lngStartRow + 1, LngStartCol + 1)
        
    ' Caso 2: Una sola Fila -> Array 1D
    ElseIf lngStartRow = lngEndRow Then
        ReDim vntSubArray(0 To (lngEndCol - LngStartCol))
        For lngC = LngStartCol To lngEndCol
            Let vntSubArray(lngC - LngStartCol) = vntFullTable(lngStartRow + 1, lngC + 1)
        Next lngC
        
    ' Caso 3: Una sola Columna -> Array 1D
    ElseIf LngStartCol = lngEndCol Then
        ReDim vntSubArray(0 To (lngEndRow - lngStartRow))
        For lngR = lngStartRow To lngEndRow
            Let vntSubArray(lngR - lngStartRow) = vntFullTable(lngR + 1, LngStartCol + 1)
        Next lngR
        
    ' Caso 4: Matriz Multidimensional -> Array 2D
    Else
        ReDim vntSubArray(0 To (lngEndRow - lngStartRow), 0 To (lngEndCol - LngStartCol))
        For lngR = lngStartRow To lngEndRow
            For lngC = LngStartCol To lngEndCol
                Let vntSubArray(lngR - lngStartRow, lngC - LngStartCol) = vntFullTable(lngR + 1, lngC + 1)
            Next lngC
        Next lngR
    End If
    
    Let GetAsArray = vntSubArray
    Exit Function

EH:
    If Not VBA.Err.Number = 0 Then Call Me.ErrorHandler_EHRaise(sFN)
End Function

' ------------------------------------------------------------------------------
' 2.B & 2.C: GET COMO RANGE O LISTOBJECT
' ------------------------------------------------------------------------------
Public Function GetAsRange() As Range
    Set GetAsRange = pTargetRng
End Function

Public Function GetAsListObject() As ListObject
    Set GetAsListObject = pListObj
End Function

' ==============================================================================
' 3. OPERACIONES UPDATE (ACTUALIZACIÓN POR FILAS, COLUMNAS O TABLA ENTERA)
' ==============================================================================
Public Function UpdateBulk( _
    ByRef vntNewDataArray As Variant, _
    Optional ByVal lngStartRow As Long = 0, _
    Optional ByVal LngStartCol As Long = 0) As Boolean
    
    Dim vntData2D As Variant
    Dim lngRows As Long, lngCols As Long
    Dim rTargetSector As Range
    
    Let sFN = "MDL::UpdateBulk"
    On Error GoTo EH
    
    Let UpdateBulk = False
    If pTargetRng Is Nothing Or IsEmpty(vntNewDataArray) Then Exit Function
    
    Let vntData2D = NormalizarArrayA2DBaseZero(vntNewDataArray)
    Let lngRows = UBound(vntData2D, 1) + 1
    Let lngCols = UBound(vntData2D, 2) + 1
    
    Call AlternarOptimizacionesExcel(False)
    
    ' Definir el bloque exacto de destino dentro del TargetRange
    Set rTargetSector = pTargetRng.Cells(lngStartRow + 1, LngStartCol + 1).Resize(lngRows, lngCols)
    
    ' Volcado directo de la matriz actualizada en la RAM
    Let rTargetSector.Value = vntData2D
    
    Call AlternarOptimizacionesExcel(True)
    Let UpdateBulk = True
    Exit Function

EH:
    Call AlternarOptimizacionesExcel(True)
    If Not VBA.Err.Number = 0 Then Call Me.ErrorHandler_EHRaise(sFN)
End Function

' ==============================================================================
' 4. OPERACIONES DELETE (MÉTODO MASIVO ULTRA-RÁPIDO EN MEMORIA)
' ==============================================================================

' ------------------------------------------------------------------------------
' 4.A: ELIMINACIÓN COMPLETA DE LA TABLA (MÁXIMA VELOCIDAD)
' ------------------------------------------------------------------------------
Public Function DeleteAll() As Boolean
    Let sFN = "MDL::DeleteAll"
    On Error GoTo EH
    
    Let DeleteAll = False
    Call AlternarOptimizacionesExcel(False)
    
    If Not pListObj Is Nothing Then
        If Not pListObj.DataBodyRange Is Nothing Then
            pListObj.DataBodyRange.ClearContents
            pListObj.DataBodyRange.Delete xlShiftUp
        End If
    ElseIf Not pTargetRng Is Nothing Then
        pTargetRng.ClearContents
    End If
    
    Call AlternarOptimizacionesExcel(True)
    Let DeleteAll = True
    Exit Function

EH:
    Call AlternarOptimizacionesExcel(True)
    If Not VBA.Err.Number = 0 Then Call Me.ErrorHandler_EHRaise(sFN)
End Function

' ------------------------------------------------------------------------------
' 4.B: ELIMINACIÓN CONDICIONAL (WHERE EN MEMORIA - BULK FILTER & DUMP)
' ------------------------------------------------------------------------------
Public Function DeleteWhere(ByVal lngColIndex As Long, ByVal vntValueToMatch As Variant) As Boolean
    ' Elimina filas que coincidan con la condición procesando TODO en la memoria RAM
    Dim vntSource As Variant
    Dim vntFiltered() As Variant
    Dim lngR As Long, lngC As Long
    Dim lngTotalR As Long, lngTotalC As Long
    Dim lngKeepCount As Long
    Dim boolMatch As Boolean
    
    Let sFN = "MDL::DeleteWhere"
    On Error GoTo EH
    
    Let DeleteWhere = False
    If pTargetRng Is Nothing Then Exit Function
    
    Let vntSource = pTargetRng.Value
    If Not IsArray(vntSource) Then Exit Function
    
    Let lngTotalR = UBound(vntSource, 1)
    Let lngTotalC = UBound(vntSource, 2)
    
    ReDim vntFiltered(1 To lngTotalR, 1 To lngTotalC)
    Let lngKeepCount = 0
    
    ' Iteración ultrarrápida en memoria RAM
    For lngR = 1 To lngTotalR
        Let boolMatch = (VBA.CStr(vntSource(lngR, lngColIndex + 1)) = VBA.CStr(vntValueToMatch))
        
        If Not boolMatch Then
            Let lngKeepCount = lngKeepCount + 1
            For lngC = 1 To lngTotalC
                Let vntFiltered(lngKeepCount, lngC) = vntSource(lngR, lngC)
            Next lngC
        End If
    Next lngR
    
    Call AlternarOptimizacionesExcel(False)
    
    ' Limpiar contenido original
    pTargetRng.ClearContents
    
    ' Re-escribir solo las filas conservadas si quedaron datos
    If lngKeepCount > 0 Then
        pTargetRng.Cells(1, 1).Resize(lngKeepCount, lngTotalC).Value = vntFiltered
        ' Ajustar el tamaño del pTargetRng al nuevo número de filas
        Set pTargetRng = pTargetRng.Resize(lngKeepCount, lngTotalC)
    End If
    
    Call AlternarOptimizacionesExcel(True)
    Let DeleteWhere = True
    Exit Function

EH:
    Call AlternarOptimizacionesExcel(True)
    If Not VBA.Err.Number = 0 Then Call Me.ErrorHandler_EHRaise(sFN)
End Function

' ==============================================================================
' MÉTODOS AUXILIARES PRIVADOS (OPTIMIZACIÓN Y MANIPULACIÓN DE MEMORIA)
' ==============================================================================
Private Function NormalizarArrayA2DBaseZero(ByRef vntInput As Variant) As Variant
    ' Convierte cualquier arreglo (1D o 2D, Base 1 o Base 0) a una Matriz 2D Base 0
    Dim vntResult As Variant
    Dim lngR As Long, lngC As Long
    Dim lngLB1 As Long, lngUB1 As Long
    Dim lngLB2 As Long, lngUB2 As Long
    
    On Error GoTo Is1D
    lngLB2 = LBound(vntInput, 2)
    lngUB2 = UBound(vntInput, 2)
    lngLB1 = LBound(vntInput, 1)
    lngUB1 = UBound(vntInput, 1)
    
    ' Es 2D
    ReDim vntResult(0 To (lngUB1 - lngLB1), 0 To (lngUB2 - lngLB2))
    For lngR = lngLB1 To lngUB1
        For lngC = lngLB2 To lngUB2
            Let vntResult(lngR - lngLB1, lngC - lngLB2) = vntInput(lngR, lngC)
        Next lngC
    Next lngR
    Let NormalizarArrayA2DBaseZero = vntResult
    Exit Function

Is1D:
    ' Es 1D -> Convertir a 2D de 1 Fila (0, N)
    lngLB1 = LBound(vntInput, 1)
    lngUB1 = UBound(vntInput, 1)
    ReDim vntResult(0 To 0, 0 To (lngUB1 - lngLB1))
    For lngC = lngLB1 To lngUB1
        Let vntResult(0, lngC - lngLB1) = vntInput(lngC)
    Next lngC
    Let NormalizarArrayA2DBaseZero = vntResult
End Function

Private Sub AlternarOptimizacionesExcel(ByVal boolActivar As Boolean)
    With Application
        .ScreenUpdating = boolActivar
        .EnableEvents = boolActivar
        .Calculation = IIf(boolActivar, xlCalculationAutomatic, xlCalculationManual)
    End With
End Sub

Public Sub ErrorHandler_EHRaise(ByVal strFunctionName As String)
    ' Integración con tu manejador de errores
    MsgBox "Error en " & strFunctionName & ": " & Err.Description, vbCritical
End Sub



