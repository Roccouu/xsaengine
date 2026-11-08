VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlRecordset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlRecordset (Versión Avanzada y Robusta)
' ==============================================================================

Private pVecArray As Variant
Private pRngRange As Range
Private pLobListObject As Excel.ListObject
Private pStrTableNameLO As String
Private pStrTableName As String
Private pLngNumRows As Long
Private pLngNumColumns As Long
Private pLngNumRowsQuery As Long
Private pLngNumColsQuery As Long
Private pLngMaxId As Long
Private pLngNextId As Long
Private pBooSuccess As Boolean
Private pStrMsgError As String
Private pStrQuery As String

' Variables de control de navegación interna estilo cursor
Private pLngCurrentRow As Long

'* F1
Private pStrQueryType As String ' "SELECT", "COUNT", "SUM", "AVG", "MAX", "MIN", "VERSION"

' ==============================================================================
' CONSTRUCTOR/DESTRUCTOR
' ==============================================================================

Private Sub Class_Initialize()
    Let pBooSuccess = False
    Let pStrMsgError = "No inicializado."
    Let pLngMaxId = -1
    Let pLngNextId = 0
    Let pLngCurrentRow = 0
    Let pVecArray = Array()
End Sub

' ==============================================================================
' PROPIEDADES PRINCIPALES (GET / LET / SET)
' ==============================================================================

Public Property Let VecArray(ByRef rhs As Variant)
    Let pVecArray = rhs
    Let pLngCurrentRow = IIf(IsArray(rhs) And Not IsEmpty(rhs), 1, 0)
End Property

Public Property Get VecArray() As Variant
    If IsObject(pVecArray) Then Set VecArray = pVecArray Else VecArray = pVecArray
End Property

Public Property Set rngRange(ByRef rhs As Range): Set pRngRange = rhs: End Property
Public Property Get rngRange() As Range: Set rngRange = pRngRange: End Property

Public Property Set LobListObject(ByRef rhs As Excel.ListObject): Set pLobListObject = rhs: End Property
Public Property Get LobListObject() As Excel.ListObject: Set LobListObject = pLobListObject: End Property

Public Property Let StrTableNameLO(ByVal rhs As String): Let pStrTableNameLO = rhs: End Property
Public Property Get StrTableNameLO() As String: StrTableNameLO = pStrTableNameLO: End Property

Public Property Let StrTableName(ByVal rhs As String): Let pStrTableName = rhs: End Property
Public Property Get StrTableName() As String: StrTableName = pStrTableName: End Property

Public Property Let LngNumRows(ByVal rhs As Long): Let pLngNumRows = rhs: End Property
Public Property Get LngNumRows() As Long: LngNumRows = pLngNumRows: End Property

Public Property Let LngNumColumns(ByVal rhs As Long): Let pLngNumColumns = rhs: End Property
Public Property Get LngNumColumns() As Long: LngNumColumns = pLngNumColumns: End Property

Public Property Let LngNumRowsQuery(ByVal rhs As Long): Let pLngNumRowsQuery = rhs: End Property
Public Property Get LngNumRowsQuery() As Long: LngNumRowsQuery = pLngNumRowsQuery: End Property

Public Property Let LngNumColsQuery(ByVal rhs As Long): Let pLngNumColsQuery = rhs: End Property
Public Property Get LngNumColsQuery() As Long: LngNumColsQuery = pLngNumColsQuery: End Property

Public Property Let LngMaxId(ByVal rhs As Long): Let pLngMaxId = rhs: End Property
Public Property Get LngMaxId() As Long: LngMaxId = pLngMaxId: End Property

Public Property Let LngNextId(ByVal rhs As Long): Let pLngNextId = rhs: End Property
Public Property Get LngNextId() As Long: LngNextId = pLngNextId: End Property

Public Property Let BooSuccess(ByVal rhs As Boolean): Let pBooSuccess = rhs: End Property
Public Property Get BooSuccess() As Boolean: BooSuccess = pBooSuccess: End Property

Public Property Let StrMsgError(ByVal rhs As String): Let pStrMsgError = rhs: End Property
Public Property Get StrMsgError() As String: StrMsgError = pStrMsgError: End Property

Public Property Let StrQuery(ByVal rhs As String): Let pStrQuery = rhs: End Property
Public Property Get StrQuery() As String: StrQuery = pStrQuery: End Property

' Propiedades de Estado Computado (Read-Only)
Public Property Get BooIsEmpty() As Boolean
    If VBA.IsEmpty(pVecArray) Then
        Let BooIsEmpty = True
    Else
        On Error Resume Next
        Let BooIsEmpty = (UBound(pVecArray) < 0)
        On Error GoTo 0
    End If
End Property

Public Property Get LngRecordCount() As Long
    If Me.BooIsEmpty Then
        Let LngRecordCount = 0
    Else
        On Error Resume Next
        Let LngRecordCount = (UBound(pVecArray, 1) - LBound(pVecArray, 1)) + 1
        On Error GoTo 0
    End If
End Property

'* F1
Public Property Let StrQueryType(ByVal rhs As String)
     Let pStrQueryType = rhs
End Property

Public Property Get StrQueryType() As String
     Let StrQueryType = pStrQueryType
End Property

' ==============================================================================
' MÉTODOS ROBUSTOS DEL OBJETO RECORDSET
' ==============================================================================

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Checks if recordset contains data and is successful
' Returns:      Boolean: True if records exist
' --------------------------------------------------------------------------
Public Function HasRows() As Boolean
    Let HasRows = (pBooSuccess And Not Me.BooIsEmpty() And pLngNumRowsQuery > 0)
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Gets value from specific row and column indices in the query array
' Arguments:    lngRow: Row index (1-based)
'               lngCol: Column index (1-based)
' Returns:      Variant: Cell value
' --------------------------------------------------------------------------
Public Function GetValue(ByVal lngRow As Long, ByVal lngCol As Long) As Variant
    
    On Error GoTo EH
    If Me.BooIsEmpty Then Exit Function
    If lngRow >= LBound(pVecArray, 1) And lngRow <= UBound(pVecArray, 1) Then
        If lngCol >= LBound(pVecArray, 2) And lngCol <= UBound(pVecArray, 2) Then
            Let GetValue = pVecArray(lngRow, lngCol)
            Exit Function
        End If
    End If
EH:
    Let GetValue = Empty

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Dumps recordset array directly to a target range on a sheet
' Arguments:    rTarget: Destination Range object
'               booIncludeHeaders: Flag to write headers
' Returns:      Boolean: Success status
' --------------------------------------------------------------------------
Public Function DumpToRange(ByRef rTarget As Range, Optional ByVal booIncludeHeaders As Boolean = True) As Boolean
    
    On Error GoTo EH
    If Me.BooIsEmpty Or rTarget Is Nothing Then
        Let DumpToRange = False
        Exit Function
    End If
    
    Dim lngR As Long, lngC As Long
    Let lngR = UBound(pVecArray, 1) - LBound(pVecArray, 1) + 1
    Let lngC = UBound(pVecArray, 2) - LBound(pVecArray, 2) + 1
    
    Set rTarget = rTarget.Cells(1, 1).Resize(lngR, lngC)
    Let rTarget.Value2 = pVecArray
    Let DumpToRange = True
    Exit Function
EH:
    Let DumpToRange = False

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Clears and resets recordset state
' Returns:      Boolean: True on completion
' --------------------------------------------------------------------------
Public Function ClearRecordset() As Boolean
    
     On Error GoTo EH
     Let pVecArray = Array()
     Set pRngRange = Nothing
     Set pLobListObject = Nothing
     Let pStrTableNameLO = ""
     Let pStrTableName = ""
     Let pLngNumRows = 0
     Let pLngNumColumns = 0
     Let pLngNumRowsQuery = 0
     Let pLngNumColsQuery = 0
     Let pLngMaxId = -1
     Let pLngNextId = 0
     Let pBooSuccess = False
     Let pStrMsgError = "Cleaned Recordset."
     Let pStrQuery = ""
     Let pLngCurrentRow = 0
     
     Let ClearRecordset = True
     Exit Function
EH:
     Let ClearRecordset = False
    
End Function
