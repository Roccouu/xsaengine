VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlBulkResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlBulkResult
' DESCRIPTION: Objeto contenedor inteligente para gestionar múltiples resultados
'              de consultas SQL masivas (Bulk) ejecutadas en clsXlSqlAEngine.
' ==============================================================================

Private pColRecordsets As Collection
Private pBooSuccess As Boolean
Private pStrMsgError As String
Private sFN As String

' --------------------------------------------------------------------------
' PROCEDURE INFORMATION ZONE -----------------------------------------------
' Comments:     Class Initialize constructor
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Created
' --------------------------------------------------------------------------
Private Sub Class_Initialize()
    Let sFN = "clsXlBulkResult::Initialize"
    Set pColRecordsets = New Collection
    Let pBooSuccess = True
    Let pStrMsgError = "Sin errores."
End Sub

' ==============================================================================
' PROPIEDADES GET / LET
' ==============================================================================

Public Property Get colRsts() As Collection
    Set colRsts = pColRecordsets
End Property

Public Property Get booSuccess() As Boolean
    Let booSuccess = pBooSuccess
End Property

Public Property Let booSuccess(ByVal rhs As Boolean)
    Let pBooSuccess = rhs
End Property

Public Property Get StrMsgError() As String
    Let StrMsgError = pStrMsgError
End Property

Public Property Let StrMsgError(ByVal rhs As String)
    Let pStrMsgError = rhs
End Property

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Gets a specific clsXlRecordset by index (1-based)
' Arguments:    vntIndex: Long index or string key
' Returns:      clsXlRecordset: Recordset object found
' --------------------------------------------------------------------------
Public Property Get Item(ByVal vntIndex As Variant) As clsXlRecordset
    Let sFN = "clsXlBulkResult::Item"
    On Error GoTo EH
    Set Item = pColRecordsets(vntIndex)
    Exit Property
EH:
    Set Item = Nothing
End Property

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Returns total recordsets count in container
' Returns:      Long: Number of recordsets
' --------------------------------------------------------------------------
Public Property Get Count() As Long
    Let Count = pColRecordsets.Count
End Property

' Soporte para bucles For Each nativos en VBA
Public Property Get NewEnum() As IUnknown
    Set NewEnum = pColRecordsets.[_NewEnum]
End Property

' ==============================================================================
' MÉTODOS PÚBLICOS DE GESTIÓN
' ==============================================================================

' --------------------------------------------------------------------------
' PROCEDURE INFORMATION ZONE -----------------------------------------------
' Comments:     Adds a new recordset object into the collection wrapper
' Arguments:    objRst: clsXlRecordset instance to add
' --------------------------------------------------------------------------
Public Sub AddRecordset(ByRef objRst As clsXlRecordset)
    
    Let sFN = "clsXlBulkResult::AddRecordset"
    On Error GoTo EH
    Call pColRecordsets.Add(objRst)
    Exit Sub
EH:
    ' Silencioso o controlado según requerimiento

End Sub
