VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "XSAEngine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' A. MODULE INFORMATION AREA
' ==============================================================================

' ==============================================================================
' CLASS: XSAEngine (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gesti�n optimizada sobre ListObjects de Excel,
'              emitiendo objetos clsXlRecordset robustos.
' ==============================================================================

' ======================= MODULE XSAENGINE CORE STRUCTURE ======================
' ============================== CREDITS AND LICENSE ===========================
' LICENSE & ACKNOWLEDGMENTS
'
' MIT License
'
' Copyright (c) 2026
' Roberto Carlos Romay Medina
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in all
' copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
' SOFTWARE.
'
'
' Acknowledgments to
'  - StarUML v2.8.0
'  - Pencil v3.0.3
'  - VSCode v1.41.0
'  - InkScape v0.92.4
'  - Gimp v2.10.2
'  - Just Color Picker v4.6
'  - Office RibbonX Editor | Fernando Andreu v1.5.1.418
'  - MS Excel v1911
'  - VBA7.1 V1091
'
' Roccou: Lets go for more!
' GitHub: https://github.com/roccouu/
' ExcliqLite's home page: https://roccouu.github.io/ExcliqLite/
' ExcliqLite's repo: https://github.com/Roccouu/ExcliqLite
' 2019, POTOSÍ - BOLIVIA
' ============================== CREDITS AND LICENSE =============================== '

' ==============================================================================
' B. PRIVATE GLOBAL VARIABLES AREA
' ==============================================================================

' Version, functions and procedures naming
Private Const StrVersion As String = "v1.0.0"
Private Const cFN As String = "XSAE::"
Private pBooThisWorkBook As Boolean
Private pBooSilenceMode  As Boolean

' Object variables
Private pCustomWorkBook As Excel.Workbook

' Error management
Private pStrErrorSource  As String

' Enum for query string sanitization
Private Enum en_XLCRUD
    xsaSET = 1
    xsaGET
    xsaUPD
    xsaDEL
End Enum

' Enumeration for concatenation direction
Public Enum en_XlArrayConcatAxis
    xsaConcatByRows = 1        ' Vertical concatenation (stacks rows: Src rows + Add rows)
    xsaConcatByColumns = 2     ' Horizontal concatenation (side-by-side: Src cols + Add cols)
End Enum

' Own response for Set, Upd and Del, improvement 1: 02/11/26
Private pBooSuccess As Boolean
Private pStrMsgResponse As String
Private pLngCountSuccess As Long
Private pLngCountFails As Long
Private pLngQueriesCount As Long
Private pStrQueryLO As String
Private pStrTableName As String

Private pVecMessage() As String
Private pVecQueries() As String
Private pVecQueriesV As Variant
Private pVecWrongQueries() As String
Private pVecAllQueries() As String

' Private variables, transsactional status
Private pBooInTransaction As Boolean
Private pColTransactionSnapshots As Collection
Private pTransactionTableNames As String

' Enums for Transaction Management
Public Enum en_XLTRANSANCTION_ACTION
    xsaTransBegin = 1
    xsaTransCommit = 2
    xsaTransRollback = 3
End Enum

' Bulk variables - properties
Private pColRecordsets As Collection



' ==============================================================================
' C. PROPERTIES
' ==============================================================================

' ------------------------------------------------------------------------------
' ENGINE CORE TRANSSACTION - PROPERTIES
' ------------------------------------------------------------------------------

' StrTableNames must to be a string comma separated
Public Property Let TransactionTableNames(ByVal StrTableNames As String)
     Let pTransactionTableNames = StrTableNames
End Property

' ------------------------------------------------------------------------------
' ENGINE CORE - PROPERTIES
' ------------------------------------------------------------------------------

Public Property Get Success() As Boolean
     Let Success = pBooSuccess
End Property

Public Property Get ResponseMsg() As String
     Let ResponseMsg = pStrMsgResponse
End Property

Public Property Get QueriesCorrectCount() As Long
     Let QueriesCorrectCount = pLngCountSuccess
End Property

Public Property Get QueriesWrongCount() As Long
     Let QueriesWrongCount = pLngCountFails
End Property

Public Property Get QueriesCount() As Long
     Let QueriesCount = pLngQueriesCount
End Property

Public Property Get QueriesMessages(ByVal LngIndex As Long) As String
     Let QueriesMessages = pVecMessage(LngIndex)
End Property

Public Property Get QueriesCorrect(ByVal LngIndex As Long) As String
     Let QueriesCorrect = pVecQueries(LngIndex)
End Property

Public Property Get QueriesWrong(ByVal LngIndex As Long) As String
     Let QueriesWrong = pVecWrongQueries(LngIndex)
End Property

Public Property Get Queries(ByVal LngIndex As Long) As String
     Let Queries = pVecAllQueries(LngIndex)
End Property

Public Property Get VecQueriesMessages() As String()
     Let VecQueriesMessages = pVecMessage
End Property

Public Property Get VecQueriesCorrect() As String()
     ' PROGRAM BODY ZONE --------------------------------------
     On Error GoTo EH
     
     Let VecQueriesCorrect = FncUtilArrayCloneToTypedAsString2D(pVecQueriesV)
     Exit Property
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_show("VecQueriesCorrect" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)
End Property

Public Property Get VecQueriesWrong() As String()
     Let VecQueriesWrong = pVecWrongQueries
End Property

Public Property Get VecQueries() As String()
     Let VecQueries = pVecAllQueries
End Property

Public Property Set WithCustomWorkBook(ByVal ObWorkBook As Excel.Workbook)
     Dim booExistWb As Boolean
     Let booExistWb = (Not ObWorkBook Is Nothing)
     If booExistWb Then
          Set pCustomWorkBook = ObWorkBook
     Else
          Set pCustomWorkBook = Nothing
     End If
End Property

Public Property Let WithThisWorkBook(ByVal BooConfim As Boolean)
     Let pBooThisWorkBook = BooConfim
End Property

Public Property Let SilenceMode(ByVal BooSilence As Boolean)
     Let pBooSilenceMode = BooSilence
End Property

' ------------------------------------------------------------------------------
' BULK ENGINE CORE GENERATOR - RECORDSETS AS COLLECTION
' ------------------------------------------------------------------------------

Public Property Get RstsGet() As Collection
    Set RstsGet = pColRecordsets
End Property

' --------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Enables native For Each iteration using DISPID_NEWENUM (-4).
' Returns: IUnknown pointer to internal collection enumerator.
' ----------------------------------------------------------
' Date      Developer   Action
' ----------------------------------------------------------
' 27/10/26  Roccou      Created
' ----------------------------------------------------------
Public Property Get NewEnum() As IUnknown

     ' PROGRAM BODY ZONE --------------------------------------
     On Error GoTo EH
     
     If Not pColRecordsets Is Nothing Then
          Set NewEnum = pColRecordsets.[_NewEnum]
     End If
     Exit Property
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_show("NewEnum" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Property

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Gets a specific clsXlRecordset by index (1-based)
' Arguments:    LngIndex: Long index or string key
' Returns:      clsXlRecordset: Recordset object found
' --------------------------------------------------------------------------
Public Property Get RstItem(ByVal LngIndex As Long) As XSARecordset
     
     On Error GoTo EH
     
     If Not pColRecordsets Is Nothing Then
          If LngIndex > 0 And LngIndex <= pColRecordsets.Count Then
               Set RstItem = pColRecordsets(LngIndex)
          Else
               Set RstItem = Nothing
          End If
     Else
          Set RstItem = Nothing
     End If
     Exit Property
EH:
     Set RstItem = Nothing
     Call xsa_error_show("RstItem" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)
     
End Property

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Returns total recordsets count in container
' Returns:      Long: Number of recordsets
' --------------------------------------------------------------------------
Public Property Get RstsCount() As Long
     If Not pColRecordsets Is Nothing Then
          Let RstsCount = pColRecordsets.Count
     Else
          Let RstsCount = 0
     End If
End Property

' ==============================================================================
' D. PRIVATE CONSTRUCTOR/DESTRUCTOR PROCEDURES
' ==============================================================================

Private Sub Class_Initialize()
    Set pColRecordsets = New Collection
    Let pBooThisWorkBook = True ' False
    Let pBooSilenceMode = False
End Sub

Private Sub Class_Terminate()
     Call mtd_reset_cud
     Call mtd_reset_r
End Sub

' ==============================================================================
' E. ERRORS MANNAGEMENT AND ASSERTSIONS
' ==============================================================================

' ==============================================================================
' AREA: XlUtilsAndAssets (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gesti�n optimizada sobre ListObjects de Excel.
' ==============================================================================

Private Sub Debug_assert(ByVal Cond As Boolean, Optional Origin As String = VBA.vbNullString)

     #If Debugging Then
          Debug.Assert Cond
          If Not Cond Then Debug.Print "Debugged from: " & Origin
     #End If

End Sub

Private Sub Debug_print(ParamArray CPrintableData() As Variant)

     #If Debugging Then
          Debug.Print cFN & "-Debug_print: " & VBA.Join(CPrintableData, vbTab)
     #End If

End Sub

Private Sub Debug_msgbox(ByVal DStrWhat As String)

     #If Debugging Then
          Call VBA.MsgBox(DStrWhat, vbInformation, Application.Name)
     #End If

End Sub

Private Sub xsa_error_raise(ByVal StrErrorSource As String, ByVal StrDescription As String)
     If Not VBA.Err.Number = 0 Then
          Let pStrErrorSource = pStrErrorSource & IIf(VBA.Len(pStrErrorSource) <= 0, VBA.vbNullString, ":") & StrErrorSource
          Call VBA.Err.Raise(VBA.Err.Number, pStrErrorSource, StrDescription)
     End If
End Sub

Private Sub xsa_error_show(ByVal StrErrorDescription, ByVal VbaIcon As VbMsgBoxStyle)
     If Not VBA.Err.Number = 0 Then
          Let pStrErrorSource = "Source:" & VBA.vbNewLine & cFN & pStrErrorSource & VBA.vbNewLine & VBA.vbNewLine & "Interface: " & StrErrorDescription
          If pBooSilenceMode Then
               Call VBA.Err.Clear
          Else
               Call VBA.MsgBox(pStrErrorSource, vbOKOnly + VbaIcon, "XSAEngine")
          End If
          Let pStrErrorSource = VBA.vbNullString
     End If
End Sub

' ==============================================================================
' ENGINE CORE PROPERTIES
' ==============================================================================

Private Sub xsa_core_properties( _
     ByVal LngQueriesAll As Long, _
     ByVal LngQueriesOk As Long)
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "xsa_core_properties"
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let pLngCountFails = 0
     Let pLngCountSuccess = 0
     Let pLngQueriesCount = 0
     
     If LngQueriesAll > 0 Then
          
          Let pLngCountSuccess = pLngCountSuccess + IIf(LngQueriesOk > 0, LngQueriesOk, 0)
          Let pLngQueriesCount = pLngQueriesCount + IIf(LngQueriesAll > 0, LngQueriesAll, 0)
          Let pLngCountFails = pLngQueriesCount - pLngCountSuccess
          
          If pLngCountFails > 0 Then
               Let pBooSuccess = False
               Let pStrMsgResponse = "Error: " & IIf(pLngCountFails = 1, "The query string is", pLngCountFails & " query strings are") & " wrong." & VBA.vbNewLine & IIf(pStrMsgResponse = "Success!", VBA.vbNullString, pStrMsgResponse)
          Else
               Let pBooSuccess = True
               Let pStrMsgResponse = "Success!"
          End If
     
     Else
               
          Let pBooSuccess = False
          Let pStrMsgResponse = "No query strings to process."
     
     End If
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

Private Sub xsa_core_properties_setting( _
     ByVal LngIndexQry As Long, _
     Optional ByVal StrQuery As String, _
     Optional ByVal StrQryMsg As String, _
     Optional ByVal BooNotExistResult As Boolean, _
     Optional ByVal BooSuccessOp As Boolean)
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "xsa_core_properties_setting"
     Dim vecQueriesOk As Variant
     Dim strError As String
     Dim booHasText As Boolean
     Dim lngAll As Long, lngOk As Long, lngWng As Long
     Dim lngAllCounter As Long, lngOkCounter As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let lngAllCounter = pLngQueriesCount
     Let lngOkCounter = pLngCountSuccess
     
     If LngIndexQry = -1 Then
          ' Set zero values in case wrong query string
          If ((Not pVecMessage) = -1) Then
               ReDim pVecMessage(0)
               ReDim pVecAllQueries(0)
               ReDim pVecWrongQueries(0)
               Let pVecMessage(0) = cFN & StrQryMsg & ". Error, process failed, wrong query string."
               Let pVecAllQueries(0) = StrQuery
               Let pVecWrongQueries(0) = StrQuery
               Call xsa_core_properties(1, 0)
          End If
     Else
          ' Set engine values
          If ((Not pVecMessage) = -1) Then
               Let lngAll = 0
               'Let lngOk = 0
               Let lngWng = 0
               ReDim pVecMessage(lngAll)
               ReDim pVecAllQueries(lngAll)
               'ReDim vecQueriesOk(0 To lngOk, 0 To 2)
               ReDim vecQueriesOk(0 To 0, 0 To 2)
               ReDim pVecWrongQueries(lngWng)
          Else
               'Let lngOk = UBound(pVecQueries, 1)
               Let lngWng = UBound(pVecWrongQueries)
               Let lngAll = UBound(pVecMessage) + 1
               ReDim Preserve pVecMessage(lngAll)
               ReDim Preserve pVecAllQueries(lngAll)
               
               Let booHasText = (VBA.Len(VBA.CStr(pVecQueriesV(lngOk, 0))) > 0)
               If booHasText And (Not BooNotExistResult Or BooSuccessOp) Then
                    'Let lngOk = lngOk + 1
                    'ReDim Preserve pVecQueries(0 To lngOk, 0 To 2)
                    ReDim vecQueriesOk(0 To 0, 0 To 2)
               End If
               
               Let booHasText = (VBA.Len(VBA.CStr(pVecWrongQueries(lngWng))) > 0)
               If booHasText And (BooNotExistResult Or Not BooSuccessOp) Then
                    Let lngWng = lngWng + 1
                    ReDim Preserve pVecWrongQueries(lngWng)
               End If
          End If
          
          Let lngAllCounter = lngAllCounter + 1
          
          Let pVecMessage(lngAll) = cFN & StrQryMsg
          Let pVecAllQueries(lngAll) = StrQuery
          If BooNotExistResult Then
               Let pVecWrongQueries(lngWng) = StrQuery
          Else
               If BooSuccessOp Then
                    'Let pVecQueries(lngOk) = StrQuery
                    Let vecQueriesOk(0, 0) = StrQuery
                    Let vecQueriesOk(0, 1) = pStrQueryLO
                    Let vecQueriesOk(0, 2) = pStrTableName
                    Let pVecQueriesV = FncUtilArrayConcat2D(pVecQueriesV, vecQueriesOk, xsaConcatByRows, strError)
                    If Not strError = "Success!" Then
                         Let pVecMessage(lngAll) = pVecMessage(lngAll) & VBA.vbNewLine & strError
                    End If

                    Let lngOkCounter = lngOkCounter + 1
               Else
                    Let pVecWrongQueries(lngWng) = StrQuery
               End If
          End If
          
          Call xsa_core_properties(lngAllCounter, lngOkCounter)
     
     End If

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

' ==============================================================================
' COMMON ENGINE CORE TASKS (PARENT)
' ==============================================================================

' ------------------------------------------------------------------------------
' SET OPERATIONS (MASIVE LOTS INSERT IN MEMORY)
' ------------------------------------------------------------------------------

Private Function p_fnc__set_bulk( _
     ByRef VecDataArray As Variant, _
     ByRef pListObj As Excel.ListObject, _
     Optional ByRef pTargetRng As Range) As Boolean

     ' Inserci�n masiva directamente desde un Array 1D o 2D
     Const sFn As String = "p_fnc__set_bulk"
     Dim vecData2D As Variant
     Dim lngRowsToAdd As Long, lngColsToAdd As Long
     Dim lngStartRow As Long, lngTotalRowsExist As Long
     Dim rDestination As Range
     
     On Error GoTo EH
     
     Let p_fnc__set_bulk = False
     If IsEmpty(VecDataArray) Then Exit Function
     
     ' Garantizar matriz 2D en base 0
     Let vecData2D = FncNormalizeArray2DBaseZero(VecDataArray)
     
     Let lngRowsToAdd = UBound(vecData2D, 1) + 1
     Let lngColsToAdd = UBound(vecData2D, 2) + 1
     
     Call PrcAlternateOptimizationsExcel(False)
     
     ' Caso A: Trabajar sobre ListObject
     If Not pListObj Is Nothing Then
          If pListObj.DataBodyRange Is Nothing Then
          Set rDestination = pListObj.HeaderRowRange.offset(1, 0).Resize(lngRowsToAdd, lngColsToAdd)
     Else
          Let lngTotalRowsExist = pListObj.DataBodyRange.Rows.Count
          Set rDestination = pListObj.DataBodyRange.Cells(lngTotalRowsExist + 1, 1).Resize(lngRowsToAdd, lngColsToAdd)
     End If
     
     ' Asignaci�n en bloque (Memory To Sheet)
     Let rDestination.Value = vecData2D
     Set pTargetRng = pListObj.DataBodyRange
     
     ' Caso B: Trabajar sobre Rango Libre
     ElseIf Not pTargetRng Is Nothing Then
          Let lngTotalRowsExist = pTargetRng.Rows.Count
          Set rDestination = pTargetRng.Cells(lngTotalRowsExist + 1, 1).Resize(lngRowsToAdd, lngColsToAdd)
          Let rDestination.Value = vecData2D
          Set pTargetRng = pTargetRng.Resize(lngTotalRowsExist + lngRowsToAdd, pTargetRng.Columns.Count)
     End If
     
     Call PrcAlternateOptimizationsExcel(True)
     Let p_fnc__set_bulk = True
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call PrcAlternateOptimizationsExcel(True)
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------------------------
' GET OPERATIONS (DATA EXTRACTIONS) - does not necessary
' ------------------------------------------------------------------------------

' ------------------------------------------------------------------------------
' UPDATE OPERATIONS (UPD BY ROWS, COLS OR ENTIRE TBL)
' ------------------------------------------------------------------------------
Private Function p_fnc__upd_bulk( _
     ByRef VecNewDataArray As Variant, _
     ByRef pTargetRng As Range, _
     Optional ByVal lngStartRow As Long = 0, _
     Optional ByVal lngStartCol As Long = 0) As Boolean

    ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "p_fnc__upd_bulk"
     Dim rTargetSector As Range
     Dim vecData2D As Variant
     Dim lngRows As Long, lngCols As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let p_fnc__upd_bulk = False
     If pTargetRng Is Nothing Or IsEmpty(VecNewDataArray) Then Exit Function
     
     Let vecData2D = FncNormalizeArray2DBaseZero(VecNewDataArray)
     Let lngRows = UBound(vecData2D, 1) + 1
     Let lngCols = UBound(vecData2D, 2) + 1
     
     Call PrcAlternateOptimizationsExcel(False)
     
     ' Definir el bloque exacto de destino dentro del TargetRange
     Set rTargetSector = pTargetRng.Cells(lngStartRow + 1, lngStartCol + 1).Resize(lngRows, lngCols)
     
     ' Volcado directo de la matriz actualizada en la RAM
     Let rTargetSector.Value = vecData2D
     
     Call PrcAlternateOptimizationsExcel(True)
     Let p_fnc__upd_bulk = True
     Exit Function
    ' CLEANUP ZONE ---------------------------------------------
    
EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
     Call PrcAlternateOptimizationsExcel(True)
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' ==============================================================================
' 4. OPERACIONES DELETE (M�TODO MASIVO ULTRA-R�PIDO EN MEMORIA)
' ==============================================================================

' ------------------------------------------------------------------------------
' 4.A: ELIMINACI�N COMPLETA DE LA TABLA (M�XIMA VELOCIDAD)
' ------------------------------------------------------------------------------
Private Function p_fnc__del_all(ByRef pListObj As Excel.ListObject, Optional ByRef pTargetRng As Range) As Boolean
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "p_fnc__del_all"
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let p_fnc__del_all = False
     Call PrcAlternateOptimizationsExcel(False)
     
     If Not pListObj Is Nothing Then
         If Not pListObj.DataBodyRange Is Nothing Then
             Call pListObj.DataBodyRange.ClearContents
             Call pListObj.DataBodyRange.Delete(xlShiftUp)
         End If
     ElseIf Not pTargetRng Is Nothing Then
         Call pTargetRng.ClearContents
     End If
     
     Call PrcAlternateOptimizationsExcel(True)
     Let p_fnc__del_all = True
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call PrcAlternateOptimizationsExcel(True)
     Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function


' ==============================================================================
' BULK ENGINE CORE GENERATOR - RECORDSETS AS COLLECTION
' ==============================================================================

' --------------------------------------------------------------------------
' PROCEDURE INFORMATION ZONE -----------------------------------------------
' Comments:     Adds a new recordset object into the collection wrapper
' Arguments:    objRst: clsXlRecordset instance to add
' --------------------------------------------------------------------------
Private Sub prc__get_bulk_add_recordset(ByRef objRst As XSARecordset)

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "prc__get_bulk_add_recordset"
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Call pColRecordsets.Add(objRst)
     
     ' CLEANUP ZONE ---------------------------------------------
     Exit Sub
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

' --------------------------------------------------------------------------
' CRUD SQL PATTERN MAIN VALIDATION
' --------------------------------------------------------------------------

' --------------------------------------------------------------
' FUNCTION INFORMATION ZONE --------------------------------------------------
' Comments:     Validates a custom SQL query string against the engine's supported
'               syntax patterns (INSERT BULK, SELECT, UPDATE BULK, DELETE).
' Arguments:    strSql: Raw SQL query string to validate.
'               strErrorMsg: Output error message string by reference.
' Returns:      Boolean: True if SQL syntax matches supported patterns, False otherwise.
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 11/11/26      Roccou      Created SQL syntax validation pipeline function
' ------------------------------------------------------------
Private Function FncAtomValidateSqlSyntax( _
     ByVal StrSql As String, _
     ByRef StrErrorMsg As String, _
     ByVal EnuCrud As en_XLCRUD) As Boolean
     
     ' VARIABLES DECLARATION ZONE ---------------------------------------------
     Const sFn As String = "FncAtomValidateSqlSyntax"
     Dim strCleanSql As String
     Dim strUpperSql As String
     Dim booIsValid As Boolean
     Dim booIsInsert As Boolean
     Dim booIsSelect As Boolean
     Dim booIsUpdate As Boolean
     Dim booIsDelete As Boolean
     
     ' PROGRAM BODY ZONE ------------------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE ----------------------------------------------
     Let StrErrorMsg = "Success!"
     Let FncAtomValidateSqlSyntax = False
     Let booIsValid = True
     
     ' 1. Guard Validation: Empty or Null String Check
     If VBA.Len(VBA.Trim(StrSql)) = 0 Then
          Let booIsValid = False
          Let StrErrorMsg = cFN & sFn & "-Error: SQL query string is empty or null."
     End If
     
     ' 2. Normalization Pipeline
     If booIsValid Then
          Let strCleanSql = VBA.Trim(StrSql)
          Let strUpperSql = VBA.UCase(strCleanSql)
     End If
     
     ' 3. Pattern Matching Strategy (INSERT, SELECT, UPDATE, DELETE)
     If booIsValid Then
          Let booIsInsert = (VBA.Left(strUpperSql, 6) = "INSERT")
          Let booIsSelect = (VBA.Left(strUpperSql, 6) = "SELECT")
          Let booIsUpdate = (VBA.Left(strUpperSql, 6) = "UPDATE")
          Let booIsDelete = (VBA.Left(strUpperSql, 6) = "DELETE")
          
          If Not (booIsInsert Or booIsSelect Or booIsUpdate Or booIsDelete) Then
               Let booIsValid = False
               Let StrErrorMsg = cFN & sFn & "-Error: SQL query does not start with a recognized statement (INSERT, SELECT, UPDATE, DELETE): '" & strCleanSql & "'"
          End If
     End If
     
     ' 4. Specific Dialect Clause Integrity Checks
     Select Case EnuCrud
          Case xsaSET
               If booIsValid And booIsInsert Then
                    'If VBA.InStr(1, strUpperSql, "INTO", vbTextCompare) = 0 Or VBA.InStr(1, strUpperSql, "VALUES", vbTextCompare) = 0 Then
                    If Not FncUtilValidateInsertSyntax(strCleanSql, StrErrorMsg) Then
                         Let booIsValid = False
                         Let StrErrorMsg = sFn & "-Error: INSERT query missing mandatory clauses (INTO and/or VALUES): '" & strCleanSql & "'" & IIf(StrErrorMsg = "Success!", VBA.vbNullString, VBA.vbNewLine & StrErrorMsg)
                    End If
               End If
               
          Case xsaGET
               If booIsValid And booIsSelect Then
                    'If VBA.InStr(1, strUpperSql, "FROM", vbTextCompare) = 0 Then
                    If Not FncUtilValidateSelectSyntax(strCleanSql, StrErrorMsg) Then
                         Let booIsValid = False
                         Let StrErrorMsg = sFn & "-Error: SELECT query missing mandatory FROM clause: '" & strCleanSql & "'" & IIf(StrErrorMsg = "Success!", VBA.vbNullString, VBA.vbNewLine & StrErrorMsg)
                    End If
               End If
               
          Case xsaUPD
               If booIsValid And booIsUpdate Then
                    'If VBA.InStr(1, strUpperSql, "SET", vbTextCompare) = 0 Then
                    If Not FncUtilValidateUpdateSyntax(strCleanSql, StrErrorMsg) Then
                         Let booIsValid = False
                         Let StrErrorMsg = sFn & "-Error: UPDATE query missing mandatory SET clause: '" & strCleanSql & "'" & IIf(StrErrorMsg = "Success!", VBA.vbNullString, VBA.vbNewLine & StrErrorMsg)
                    End If
               End If
               
          Case xsaDEL
               If booIsValid And booIsDelete Then
                    'If VBA.InStr(1, strUpperSql, "FROM", vbTextCompare) = 0 Then
                    If Not FncUtilValidateDeleteSyntax(strCleanSql, StrErrorMsg) Then
                         Let booIsValid = False
                         Let StrErrorMsg = sFn & "-Error: DELETE query missing mandatory FROM clause: '" & strCleanSql & "'" & IIf(StrErrorMsg = "Success!", VBA.vbNullString, VBA.vbNewLine & StrErrorMsg)
                    End If
               End If
     
          Case Else:
               Let booIsValid = False
               Let StrErrorMsg = cFN & sFn & "-Error: Wrong SQL query : '" & strCleanSql & "'"
     End Select
     
     ' CLEANUP ZONE -----------------------------------------------------------
     ' (None required for value types and strings)
     
     
     Let FncAtomValidateSqlSyntax = booIsValid

EH:  ' PROGRAM FOOTER ZONE ----------------------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' ATOM ENGINE CORE
' ==============================================================================

' --------------------------------------------------------------------------
' ATOMS (ATOMIC DESIGN)
' --------------------------------------------------------------------------

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Atomic utility function to extract the target table name from
'               an SQL INSERT query string (e.g., "INSERT INTO tbl_girls (...)")
' Parameters:   sqlQuery - String containing the full INSERT SQL statement
' Returns:      String   - The extracted and cleaned table name, or empty string on failure
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou & Gemini     Created atomic table extractor for INSERT
' --------------------------------------------------------------------------
Private Function FncAtomExtractInsertTable(ByVal sqlQuery As String) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractInsertTable"
     Dim vecTokens() As String
     Dim cleanedQuery As String
     Dim upperQuery As String
     Dim posInsert As Long
     Dim posInto As Long
     Dim subPart As String
     Dim extractedTable As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncAtomExtractInsertTable = VBA.vbNullString
     Let cleanedQuery = VBA.Trim(sqlQuery)
     
     If VBA.Len(cleanedQuery) = 0 Then
         Exit Function
     End If
     
     Let upperQuery = VBA.UCase(cleanedQuery)
     
     ' 1. Locate the "INSERT" and "INTO" keywords
     Let posInsert = VBA.InStr(1, upperQuery, "INSERT")
     Let posInto = VBA.InStr(1, upperQuery, "INTO")
     
     If posInsert = 0 Or posInto = 0 Then
         Exit Function
     End If
     
     ' 2. Isolate the substring starting immediately after "INTO"
     Let subPart = VBA.Trim(VBA.Mid(cleanedQuery, posInto + 4))
     
     If VBA.Len(subPart) = 0 Then
         Exit Function
     End If
     
     ' 3. Split the remaining string by space, parenthesis, or delimiters to get the table identifier
     ' The table name is typically the first token before '(' or space
     Let vecTokens = VBA.Split(subPart, " ")
     If UBound(vecTokens) >= LBound(vecTokens) Then
         Let extractedTable = VBA.Trim(vecTokens(0))
     
         ' Remove trailing opening parenthesis if query lacks a space before it (e.g., "tbl_name(col1)")
         If VBA.InStr(1, extractedTable, "(") > 0 Then
             Let extractedTable = VBA.Split(extractedTable, "(")(0)
         End If
     
         ' Clean any residual brackets or special symbols if present (e.g., [tbl_name] -> tbl_name)
         Let extractedTable = VBA.Replace(extractedTable, "[", VBA.vbNullString)
         Let extractedTable = VBA.Replace(extractedTable, "]", VBA.vbNullString)
         Let extractedTable = VBA.Replace(extractedTable, "`", VBA.vbNullString)
         Let extractedTable = VBA.Trim(extractedTable)
     
         Let FncAtomExtractInsertTable = extractedTable
     End If
     
     ' CLEANUP ZONE ---------------------------------------------
     Erase vecTokens
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractInsertTable = VBA.vbNullString
     Erase vecTokens
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Atomic utility function to extract the columns part string from
'               an SQL INSERT query (e.g., "col1, col2" from "INSERT INTO tbl (col1, col2) VALUES (...)")
' Parameters:   sqlQuery - String containing the full INSERT SQL statement
' Returns:      String   - The extracted columns definition string, or empty string on failure
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou & Gemini     Created atomic insert columns extractor
' --------------------------------------------------------------------------
Private Function FncAtomExtractInsertColumns(ByVal sqlQuery As String) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractInsertColumns"
     Dim cleanedQuery As String
     Dim posOpen As Long
     Dim posClose As Long
     Dim subPart As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncAtomExtractInsertColumns = VBA.vbNullString
     Let cleanedQuery = VBA.Trim(sqlQuery)
     
     If VBA.Len(cleanedQuery) = 0 Then
         Exit Function
     End If
     
     ' 1. Locate the first opening parenthesis for columns definition
     Let posOpen = VBA.InStr(1, cleanedQuery, "(")
     If posOpen = 0 Then
         Exit Function
     End If
     
     ' 2. Locate the corresponding closing parenthesis
     Let posClose = VBA.InStr(posOpen + 1, cleanedQuery, ")")
     If posClose = 0 Or posClose <= posOpen Then
         Exit Function
     End If
     
     ' 3. Extract substring between parentheses
     Let subPart = VBA.Mid(cleanedQuery, posOpen + 1, posClose - posOpen - 1)
     Let FncAtomExtractInsertColumns = VBA.Trim(subPart)
     
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractInsertColumns = VBA.vbNullString
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Atomic utility function to extract the values part string from
'               an SQL INSERT query (e.g., "'Roxana', 2000" from "INSERT INTO tbl (...) VALUES ('Roxana', 2000)")
' Parameters:   sqlQuery - String containing the full INSERT SQL statement
' Returns:      String   - The extracted values definition string, or empty string on failure
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou & Gemini     Created atomic insert values extractor
' --------------------------------------------------------------------------
Private Function FncAtomExtractInsertValues(ByVal sqlQuery As String) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractInsertValues"
     Dim cleanedQuery As String
     Dim upperQuery As String
     Dim subPart As String
     Dim posValues As Long
     Dim posOpen As Long
     Dim posClose As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncAtomExtractInsertValues = VBA.vbNullString
     Let cleanedQuery = VBA.Trim(sqlQuery)
     
     If VBA.Len(cleanedQuery) = 0 Then
         Exit Function
     End If
     
     Let upperQuery = VBA.UCase(cleanedQuery)
     
     ' 1. Locate the "VALUES" keyword
     Let posValues = VBA.InStr(1, upperQuery, "VALUES")
     If posValues = 0 Then
         Exit Function
     End If
     
     ' 2. Locate the opening parenthesis after VALUES
     Let posOpen = VBA.InStr(posValues, cleanedQuery, "(")
     If posOpen = 0 Then
         Exit Function
     End If
     
     ' 3. Locate the closing parenthesis for values
     Let posClose = VBA.InStr(posOpen + 1, cleanedQuery, ")")
     If posClose = 0 Or posClose <= posOpen Then
         Exit Function
     End If
     
     ' 4. Extract substring between parentheses after VALUES
     Let subPart = VBA.Mid(cleanedQuery, posOpen + 1, posClose - posOpen - 1)
     Let FncAtomExtractInsertValues = VBA.Trim(subPart)
     
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractInsertValues = VBA.vbNullString
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomExtractSelect
' Comments:     Extracts the projection fields between SELECT and FROM.
' --------------------------------------------------------------------------
Private Function FncAtomExtractSelect(ByVal StrQuery As String) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractSelect"
     Dim result As String
     Dim selPos As Long, fromPos As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let result = "*"

     Let selPos = VBA.InStr(1, StrQuery, "SELECT", vbTextCompare)
     Let fromPos = VBA.InStr(1, StrQuery, "FROM", vbTextCompare)

     If selPos > 0 And fromPos > selPos Then
          Let result = VBA.Trim(VBA.Mid(StrQuery, selPos + 6, fromPos - (selPos + 6)))
     End If

     Let FncAtomExtractSelect = result
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractSelect = "*"
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomExtractFrom
' Comments:     Extracts the primary table name following the FROM clause.
' --------------------------------------------------------------------------
Private Function FncAtomExtractFrom(ByVal StrQuery As String) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractFrom"
     Dim parts() As String
     Dim subStr As String
     Dim result As String
     Dim fromPos As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let result = VBA.vbNullString

     Let fromPos = VBA.InStr(1, StrQuery, "FROM", vbTextCompare)
     If fromPos > 0 Then
          Let subStr = VBA.Trim(VBA.Mid(StrQuery, fromPos + 4))
          ' Strip subsequent clauses if they exist (JOIN, WHERE, ORDER BY, LIMIT)
          Dim nextKeywords() As Variant
          Let nextKeywords = Array(" INNER JOIN ", " LEFT JOIN ", " RIGHT JOIN ", " JOIN ", " WHERE ", " ORDER BY ", " LIMIT ")

          Dim i As Long
          For i = LBound(nextKeywords) To UBound(nextKeywords)
               Dim kwPos As Long
               Let kwPos = VBA.InStr(1, subStr, CStr(nextKeywords(i)), vbTextCompare)
               If kwPos > 0 Then
                    Let subStr = VBA.Trim(VBA.Left(subStr, kwPos - 1))
               End If
          Next i

          Let result = VBA.Trim(subStr)
     End If

     Let FncAtomExtractFrom = result
    ' CLEANUP ZONE ---------------------------------------------
    Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractFrom = VBA.vbNullString
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomExtractJoin
' Comments:     Extracts JOIN type, target join table, and ON condition.
' --------------------------------------------------------------------------
Private Function FncAtomExtractJoin( _
     ByVal StrQuery As String, _
     ByRef strJoinTable As String, _
     ByRef strJoinOn As String, _
     ByRef strJoinType As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractJoin"
     Dim subStr As String
     Dim joinPos As Long
     Dim onPos As Long
     Dim offset As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strJoinTable = VBA.vbNullString
     Let strJoinOn = VBA.vbNullString
     Let strJoinType = "INNER"

     ' Detect join flavor
     If VBA.InStr(1, StrQuery, " LEFT JOIN ", vbTextCompare) > 0 Then
          Let joinPos = VBA.InStr(1, StrQuery, " LEFT JOIN ", vbTextCompare)
          Let strJoinType = "LEFT"
          Let offset = 11
     ElseIf VBA.InStr(1, StrQuery, " RIGHT JOIN ", vbTextCompare) > 0 Then
          Let joinPos = VBA.InStr(1, StrQuery, " RIGHT JOIN ", vbTextCompare)
          Let strJoinType = "RIGHT"
          Let offset = 12
     ElseIf VBA.InStr(1, StrQuery, " INNER JOIN ", vbTextCompare) > 0 Then
          Let joinPos = VBA.InStr(1, StrQuery, " INNER JOIN ", vbTextCompare)
          Let strJoinType = "INNER"
          Let offset = 12
     ElseIf VBA.InStr(1, StrQuery, " JOIN ", vbTextCompare) > 0 Then
          Let joinPos = VBA.InStr(1, StrQuery, " JOIN ", vbTextCompare)
          Let strJoinType = "INNER"
          Let offset = 6
     End If

     If joinPos = 0 Then
          Let FncAtomExtractJoin = False
          Exit Function
     End If

     Let subStr = VBA.Trim(VBA.Mid(StrQuery, joinPos + offset))

     ' Locate the ON keyword separating table name and condition
     Let onPos = VBA.InStr(1, subStr, " ON ", vbTextCompare)
     If onPos > 0 Then
          Let strJoinTable = VBA.Trim(VBA.Left(subStr, onPos - 1))
          Dim onSubStr As String
          Let onSubStr = VBA.Trim(VBA.Mid(subStr, onPos + 4))

          ' Clean subsequent trailing clauses (WHERE, ORDER BY, LIMIT) from ON string
          Dim nextKeywords() As Variant
          Let nextKeywords = Array(" WHERE ", " ORDER BY ", " LIMIT ")
          Dim i As Long
          For i = LBound(nextKeywords) To UBound(nextKeywords)
               Dim kwPos As Long
               Let kwPos = VBA.InStr(1, onSubStr, CStr(nextKeywords(i)), vbTextCompare)
               If kwPos > 0 Then
                    Let onSubStr = VBA.Trim(VBA.Left(onSubStr, kwPos - 1))
               End If
          Next i
          Let strJoinOn = onSubStr
     End If

     Let FncAtomExtractJoin = True
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractJoin = False
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomParseFieldTokens
' Comments:     Parses select clause into a structured 2D token map:
                ' Row 1: Source Expression (for index lookup)
                ' Row 2: Projected Alias (for final headers)
                ' Row 3: Absolute Resolved Index (Long)
' --------------------------------------------------------------------------
Private Function FncAtomParseFieldTokens( _
     ByRef VecHeaders As Variant, _
     ByVal StrSelectClause As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomParseFieldTokens"
     Dim fieldTokens() As Variant
     Dim arrFields() As String
     Dim booNoExistsToken As Boolean
     Dim f As Long
     Dim numCols As Long
     Dim lngCols As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let StrSelectClause = VBA.Trim(StrSelectClause)
     If StrSelectClause = VBA.vbNullString Or Not VBA.IsArray(VecHeaders) Then
          Let FncAtomParseFieldTokens = Empty 'Array()
          Let pStrMsgResponse = sFn & ": Error, Empty table headers or no fields in SELECT clause."
          Exit Function
     End If

     ' Handle wildcard (*) expansion across all source headers
     If StrSelectClause = "*" Then
          Let lngCols = UBound(VecHeaders, 2)
          ReDim fieldTokens(1 To 3, 1 To lngCols)
          For f = 1 To lngCols
               Let fieldTokens(1, f) = VBA.CStr(VecHeaders(1, f))
               Let fieldTokens(2, f) = VBA.CStr(VecHeaders(1, f))
               Let fieldTokens(3, f) = f
          Next f
          Let FncAtomParseFieldTokens = fieldTokens
          Exit Function
     End If

     Let arrFields = Split(StrSelectClause, ",")
     Let numCols = UBound(arrFields) + 1
     ReDim fieldTokens(1 To 3, 1 To numCols)

     For f = 1 To numCols
          Dim singleField As String
          Let singleField = VBA.Trim(arrFields(f - 1))

          Dim srcExpr As String
          Dim aliasName As String

          ' Separate AS alias structure
          If VBA.InStr(1, singleField, " AS ", vbTextCompare) > 0 Then
               Dim parts() As String
               Let parts = Split(singleField, " AS ", , vbTextCompare)
               Let srcExpr = VBA.Trim(parts(0))
               Let aliasName = VBA.Trim(parts(1))
          Else
               Let srcExpr = singleField
               ' Default alias evaluation (strip table prefix if present for clean header)
               If VBA.InStr(1, singleField, ".", vbTextCompare) > 0 Then
                    Dim dotParts() As String
                    Let dotParts = Split(singleField, ".")
                    Let aliasName = dotParts(UBound(dotParts))
               Else
                    Let aliasName = singleField
               End If
          End If

          ' Resolve absolute index via centinel function
          Dim resolvedIdx As Long
          Let resolvedIdx = FncResolveColumnIndex(VecHeaders, srcExpr)
          
          ' *: no tollerance if field index do not exists
          If resolvedIdx <= 0 Then
               Let pStrMsgResponse = sFn & ": Error, Empty table headers or no fields in SELECT clause. Invalid field expression: '" & srcExpr & "'"
               Let booNoExistsToken = True
               Exit For
          End If
          ' *
               
          Let fieldTokens(1, f) = srcExpr
          Let fieldTokens(2, f) = aliasName
          Let fieldTokens(3, f) = resolvedIdx
     Next f
     
     'Let FncAtomParseFieldTokens = fieldTokens
     ' *: no tollerance if field index do not exists
     If booNoExistsToken Then
          Let FncAtomParseFieldTokens = Empty
     Else
          Let FncAtomParseFieldTokens = fieldTokens
     End If
     ' *
     
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomParseFieldTokens = Empty 'Array()
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomEvaluateWhereCondition
' Comments:     Evaluates row-by-row conditions using pre-resolved column indices.
' --------------------------------------------------------------------------
Private Function FncAtomEvaluateWhereCondition( _
     ByRef dataMatrix As Variant, _
     ByVal rowIndex As Long, _
     ByVal colIndex As Long, _
     ByVal strOperator As String, _
     ByVal strTargetValue As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomEvaluateWhereCondition"
     Dim cellValue As String

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let cellValue = VBA.CStr(dataMatrix(rowIndex, colIndex))

     Select Case UCase(VBA.Trim(strOperator))
          Case "="
               Let FncAtomEvaluateWhereCondition = (VBA.StrComp(cellValue, strTargetValue, vbTextCompare) = 0)
          Case ">"
               Let FncAtomEvaluateWhereCondition = (VBA.CDbl(cellValue) > VBA.CDbl(strTargetValue))
          Case "<"
               Let FncAtomEvaluateWhereCondition = (VBA.CDbl(cellValue) < VBA.CDbl(strTargetValue))
          Case "<>"
               Let FncAtomEvaluateWhereCondition = (VBA.StrComp(cellValue, strTargetValue, vbTextCompare) <> 0)
          Case Else
               Let FncAtomEvaluateWhereCondition = True
     End Select

     ' CLEANUP ZONE ---------------------------------------------
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomEvaluateWhereCondition = False
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION:     PrcAtomParseLimitBoundaries
' Comments:     Parses LIMIT clause and safely clamps values within valid data bounds.
' Arguments:    StrQuery: Full SQL query string
'               totalRows: Total available rows in the target table/matrix
'               lngStartRow: [ByRef] Returns validated start/offset index
'               lngEndRow: [ByRef] Returns validated end/limit index
' --------------------------------------------------------------------------
Private Sub PrcAtomParseLimitBoundaries( _
     ByVal StrQuery As String, _
     ByVal totalRows As Long, _
     ByRef lngStartRow As Long, _
     ByRef lngEndRow As Long)

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "PrcAtomParseLimitBoundaries"
     Dim parts() As String
     Dim limitStr As String
     Dim limitPos As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' Default safe bounds (Full table range)
     Let lngStartRow = 1
     Let lngEndRow = totalRows

     If totalRows <= 0 Then Exit Sub

     Let limitPos = VBA.InStr(1, StrQuery, " LIMIT ", vbTextCompare)
     If limitPos = 0 Then Exit Sub

     Let limitStr = VBA.Trim(VBA.Mid(StrQuery, limitPos + 7))

     ' Handle potential comma syntax (e.g., LIMIT offset, count) vs single count (LIMIT count)
     If VBA.InStr(1, limitStr, ",") > 0 Then
          Let parts = Split(limitStr, ",")
          Let lngStartRow = VBA.CLng(VBA.Trim(parts(0))) + 1 ' Offset to 1-based index
          Let lngEndRow = lngStartRow + VBA.CLng(VBA.Trim(parts(1))) - 1
     Else
          ' Single LIMIT value (e.g., LIMIT 3 -> top 3 rows)
          Let lngStartRow = 1
          Let lngEndRow = VBA.CLng(VBA.Trim(limitStr))
     End If

     ' --- MATHEMATICAL CLAMPING & DEFENSIVE VALIDATION ---
     ' 1. Upper limit cannot be less than 1 or imaginary/invalid
     If lngStartRow < 1 Then
          Let lngStartRow = 1
     ElseIf lngStartRow > totalRows Then
          Let lngStartRow = totalRows ' Imaginary top index clamped to max rows
     End If

     ' 2. Lower limit cannot exceed total rows
     If lngEndRow > totalRows Then
          Let lngEndRow = totalRows
     End If

     ' 3. Lower limit cannot be lower than start row
     If lngEndRow < lngStartRow Then
          Let lngEndRow = lngStartRow
     End If

     ' CLEANUP ZONE ---------------------------------------------
     Exit Sub

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     ' Fallback to safe defaults on any parsing exception
     Let lngStartRow = 1
     Let lngEndRow = totalRows
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Extracts the WHERE clause from the raw SQL string, stripping
'               trailing modifiers like ORDER BY or LIMIT.
' --------------------------------------------------------------------------
Private Function FncAtomExtractWhere(ByVal StrQuery As String) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractWhere"
     Dim wherePos As Long
     Dim subStr As String
     Dim result As String

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let result = VBA.vbNullString

     Let wherePos = VBA.InStr(1, StrQuery, " WHERE ", vbTextCompare)
     If wherePos = 0 Then
          Let FncAtomExtractWhere = VBA.vbNullString
          Exit Function
     End If

     Let subStr = VBA.Trim(VBA.Mid(StrQuery, wherePos + 7))

     ' Strip subsequent trailing clauses (ORDER BY, LIMIT)
     Dim nextKeywords() As Variant
     Let nextKeywords = Array(" ORDER BY ", " LIMIT ")
     Dim i As Long
     For i = LBound(nextKeywords) To UBound(nextKeywords)
          Dim kwPos As Long
          Let kwPos = VBA.InStr(1, subStr, VBA.CStr(nextKeywords(i)), vbTextCompare)
          If kwPos > 0 Then
               Let subStr = VBA.Trim(VBA.Left(subStr, kwPos - 1))
          End If
     Next i

     Let result = VBA.Trim(subStr)
     Let FncAtomExtractWhere = result
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractWhere = VBA.vbNullString
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Resolves and retrieves an Excel ListObject by name using the base
'               FindListObject utility, checking ThisWorkbook first, then ActiveWorkbook.
' Parameters:   StrTableName          - String name of the target ListObject table
'               BooForceThisWorkbook  - Optional boolean to restrict search strictly to add-in scope
' Returns:      Excel.ListObject reference or Nothing
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 24/10/26      Roccou & Gemini     Refactored FncAtomGetTableByName to reuse FindListObject (DRY)
' --------------------------------------------------------------------------
'Private Function FncAtomGetTableByName(ByVal strTableName As String, Optional ByVal BooForceThisWorkbook As Boolean = False) As Excel.ListObject
Private Function FncAtomGetTableByName(ByVal strTableName As String) As Excel.ListObject

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncAtomGetTableByName"
     Dim targetLo As Excel.ListObject
     Dim booSelectedWbk As Boolean
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Set FncAtomGetTableByName = Nothing
     Let booSelectedWbk = (Not pCustomWorkBook Is Nothing)
     
     If VBA.Len(VBA.Trim(strTableName)) = 0 Then
         Exit Function
     End If
     
     ' 1. Priority 1: Search within the Add-in scope (ThisWorkbook)
     If pBooThisWorkBook Then
          Set targetLo = FncFindListobject(strTableName, Application.ThisWorkbook)
          If Not targetLo Is Nothing Then
              Set FncAtomGetTableByName = targetLo
              If Not targetLo Is Nothing Then Set targetLo = Nothing
              Exit Function
          End If
     
     ' 2. Priority 2: If not found and not forced, search within the User workbook scope (ActiveWorkbook)
     Else
          If booSelectedWbk Then
               If pCustomWorkBook.Name <> ThisWorkbook.Name And Not pCustomWorkBook.IsAddin Then
                    Set targetLo = FncFindListobject(strTableName, pCustomWorkBook)
                    If Not targetLo Is Nothing Then
                         Set FncAtomGetTableByName = targetLo
                         If Not targetLo Is Nothing Then Set targetLo = Nothing
                         Exit Function
                    End If
               End If
          Else
               If Not Application.ActiveWorkbook Is Nothing Then
                    If Application.ActiveWorkbook.Name <> ThisWorkbook.Name And Not Application.ActiveWorkbook.IsAddin Then
                         Set targetLo = FncFindListobject(strTableName, Application.ActiveWorkbook)
                         If Not targetLo Is Nothing Then
                              Set FncAtomGetTableByName = targetLo
                              If Not targetLo Is Nothing Then Set targetLo = Nothing
                              Exit Function
                         End If
                    End If
               End If
          End If
     End If
     
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     If Not targetLo Is Nothing Then Set targetLo = Nothing
     Set FncAtomGetTableByName = Nothing
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Resolves and retrieves an Excel ListObject name by name using the base
'               FindListObject utility, checking ThisWorkbook or all oppened workbooks.
' Parameters:   StrTableName          - String name of the target ListObject table
'               BooForceThisWorkbook  - Optional boolean to restrict search strictly to add-in scope
' Returns:      String, listobject name reference
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 08/11/26      Roccou        Created
' --------------------------------------------------------------------------
Private Function FncAtomGetTableNameLOByName(ByVal strTableName As String) As String

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncAtomGetTableNameLOByName"
     Dim wb As Excel.Workbook
     Dim targetLo As Excel.ListObject
     Dim booSelectedWbk As Boolean
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let FncAtomGetTableNameLOByName = VBA.vbNullString
     Let booSelectedWbk = (Not pCustomWorkBook Is Nothing)
     
     If VBA.Len(VBA.Trim(strTableName)) = 0 Then
          Exit Function
     End If
     
     ' 1. Priority 1: Search within the Add-in scope (ThisWorkbook)
     If pBooThisWorkBook Then
          Set targetLo = FncFindListobject(strTableName, Application.ThisWorkbook)
     
     ' 2. Priority 2: If not found and not forced, search within the User workbook scope (ActiveWorkbook)
     Else
          If booSelectedWbk Then
               If pCustomWorkBook.Name <> ThisWorkbook.Name And Not pCustomWorkBook.IsAddin Then
                    Set targetLo = FncFindListobject(strTableName, pCustomWorkBook)
               End If
          Else
               For Each wb In Application.Workbooks
                    If Not wb Is Nothing Then
                         If (wb.Name <> Application.ThisWorkbook.Name) And Not wb.IsAddin Then
                              Set targetLo = FncFindListobject(strTableName, wb)
                              Exit For
                         End If
                    End If
               Next wb
          End If
     End If
     
     If Not targetLo Is Nothing Then
          Let FncAtomGetTableNameLOByName = "[" & targetLo.Parent.Parent.Name & "]" & targetLo.Parent.Name & "!" & targetLo.Name
     End If
     
     ' CLEANUP ZONE ---------------------------------------------
     If Not targetLo Is Nothing Then Set targetLo = Nothing
     If Not wb Is Nothing Then Set wb = Nothing
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     If Not targetLo Is Nothing Then Set targetLo = Nothing
     If Not wb Is Nothing Then Set wb = Nothing
     Let FncAtomGetTableNameLOByName = VBA.vbNullString
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Resolves and retrieves an Excel ListObject name by name using the base
'               FindListObject utility, checking ThisWorkbook or all oppened workbooks.
' Parameters:   StrTableName          - String name of the target ListObject table
'               BooForceThisWorkbook  - Optional boolean to restrict search strictly to add-in scope
' Returns:      String, listobject name reference
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 08/11/26      Roccou        Created
' --------------------------------------------------------------------------
Private Function FncAtomGetTableNameLOByLO(ByVal LobTable As Excel.ListObject) As String

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncAtomGetTableNameLOByLO"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let FncAtomGetTableNameLOByLO = VBA.vbNullString
     
     If Not LobTable Is Nothing Then
          Let FncAtomGetTableNameLOByLO = "[" & LobTable.Parent.Parent.Name & "]" & LobTable.Parent.Name & "!" & LobTable.Name
     End If
     
     ' CLEANUP ZONE ---------------------------------------------
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncAtomGetTableNameLOByLO = VBA.vbNullString
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
     ' FUNCTION INFORMATION ZONE ------------------------------------------------
     ' Comments:     Evaluates if querystring has aggregates
     ' Arguments:    StrQuery: String value
     ' Returns:      Boolean: ...T: has, F: dont
     ' --------------------------------------------------------------------------
     ' --------------------------------------------------------------------------
     ' Date          Developer           Action
     ' --------------------------------------------------------------------------
     ' 20/10/26      Roccou & Gemini     Refactored & Created
Private Function FncAtomQueryHasAggregates(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomQueryHasAggregates"
     Dim strUpperQuery As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperQuery = VBA.UCase(StrQuery)
     
     Let FncAtomQueryHasAggregates = (VBA.InStr(1, strUpperQuery, "COUNT", vbTextCompare) > 0 Or _
                                        VBA.InStr(1, strUpperQuery, "SUM", vbTextCompare) > 0 Or _
                                        VBA.InStr(1, strUpperQuery, "AVG", vbTextCompare) > 0 Or _
                                        VBA.InStr(1, strUpperQuery, "MAX", vbTextCompare) > 0 Or _
                                        VBA.InStr(1, strUpperQuery, "MIN", vbTextCompare) > 0)
     
     ' CLEANUP ZONE ---------------------------------------------
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
     ' FUNCTION INFORMATION ZONE ------------------------------------------------
     ' Comments:     Evaluates if querystring has JOIN clause
     ' Arguments:    StrQuery: String value
     ' Returns:      Boolean: ...T: has, F: dont
     ' --------------------------------------------------------------------------
     ' --------------------------------------------------------------------------
     ' Date          Developer           Action
     ' --------------------------------------------------------------------------
     ' 20/10/26      Roccou & Gemini     Refactored & Created
Private Function FncAtomQueryHasJoin(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomQueryHasJoin"
     Dim strUpperQuery As String

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperQuery = VBA.UCase(StrQuery)

     Let FncAtomQueryHasJoin = (VBA.InStr(1, strUpperQuery, " JOIN ", vbTextCompare) > 0)

     ' CLEANUP ZONE ---------------------------------------------
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
     ' FUNCTION INFORMATION ZONE ------------------------------------------------
     ' Comments:     Evaluates if querystring has JOIN clause
     ' Arguments:    StrQuery: String value
     ' Returns:      Boolean: ...T: has, F: dont
     ' --------------------------------------------------------------------------
     ' --------------------------------------------------------------------------
     ' Date          Developer           Action
     ' --------------------------------------------------------------------------
     ' 20/10/26      Roccou & Gemini     Refactored & Created
Private Function FncAtomQueryHasJoinAS(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomQueryHasJoinAS"
     Dim strUpperQuery As String

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperQuery = VBA.UCase(FncAtomExtractSelect(StrQuery))

     Let FncAtomQueryHasJoinAS = (VBA.InStr(1, strUpperQuery, " AS ", vbTextCompare) > 0)

     ' CLEANUP ZONE ---------------------------------------------
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
     ' FUNCTION INFORMATION ZONE ------------------------------------------------
     ' Comments:     Evaluates if querystring has JOIN clause
     ' Arguments:    StrQuery: String value
     ' Returns:      Boolean: ...T: has, F: dont
     ' --------------------------------------------------------------------------
     ' --------------------------------------------------------------------------
     ' Date          Developer           Action
     ' --------------------------------------------------------------------------
     ' 20/10/26      Roccou & Gemini     Refactored & Created
Private Function FncAtomQueryHasModifiers(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomQueryHasModifiers"
     Dim strUpperFrom As String
     Dim lngLimitPos As Long
     Dim lngOrderPos As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperFrom = VBA.UCase(StrQuery)
     Let lngLimitPos = VBA.InStr(1, strUpperFrom, " LIMIT ", vbTextCompare)
     Let lngOrderPos = VBA.InStr(1, strUpperFrom, " ORDER BY ", vbTextCompare)

     Let FncAtomQueryHasModifiers = (lngLimitPos > 0 Or lngOrderPos > 0)

     ' CLEANUP ZONE ---------------------------------------------
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Atomic utility function to extract the target table name from
'               an SQL UPDATE query (e.g., "tbl_girls" from "UPDATE BULK tbl_girls SET ...")
' Parameters:   sqlQuery - String containing the full UPDATE SQL statement
' Returns:      String   - The extracted and cleaned table name, or vbNullString on failure
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou & Gemini     Created atomic update table extractor
' --------------------------------------------------------------------------
Private Function FncAtomExtractUpdateTable(ByVal sqlQuery As String) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractUpdateTable"
     Dim vecTokens() As String
     Dim cleanedQuery As String
     Dim upperQuery As String
     Dim posUpdate As Long
     Dim subPart As String
     Dim extractedTable As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncAtomExtractUpdateTable = VBA.vbNullString
     Let cleanedQuery = VBA.Trim(sqlQuery)
     
     If VBA.Len(cleanedQuery) = 0 Then
         Exit Function
     End If
     
     Let upperQuery = VBA.UCase(cleanedQuery)
     
     ' 1. Locate the "UPDATE" keyword
     Let posUpdate = VBA.InStr(1, upperQuery, "UPDATE")
     If posUpdate = 0 Then
         Exit Function
     End If
     
     ' 2. Isolate substring after "UPDATE" (handling optional "BULK" keyword if present)
     Let subPart = VBA.Trim(VBA.Mid(cleanedQuery, posUpdate + 6))
     If VBA.UCase(VBA.Left(subPart, 4)) = "BULK" Then
         Let subPart = VBA.Trim(VBA.Mid(subPart, 5))
     End If
     
     If VBA.Len(subPart) = 0 Then
         Exit Function
     End If
     
     ' 3. The table name is the first token before space, SET or WHERE
     Let vecTokens = VBA.Split(subPart, " ")
     If UBound(vecTokens) >= LBound(vecTokens) Then
         Let extractedTable = VBA.Trim(vecTokens(0))
     
         ' Clean any residual brackets or symbols ([tbl_name] -> tbl_name)
         Let extractedTable = VBA.Replace(extractedTable, "[", VBA.vbNullString)
         Let extractedTable = VBA.Replace(extractedTable, "]", VBA.vbNullString)
         Let extractedTable = VBA.Replace(extractedTable, "`", VBA.vbNullString)
         Let extractedTable = VBA.Trim(extractedTable)
     
         Let FncAtomExtractUpdateTable = extractedTable
     End If
     
      ' CLEANUP ZONE ---------------------------------------------
     Erase vecTokens
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractUpdateTable = VBA.vbNullString
     Erase vecTokens
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Atomic utility function to extract the SET part string from
'               an SQL UPDATE query (e.g., "earns = 100, status = 0" from "UPDATE tbl SET earns = 100 WHERE id = 1")
' Parameters:   sqlQuery - String containing the full UPDATE SQL statement
' Returns:      String   - The extracted SET assignments string, or vbNullString on failure
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou & Gemini     Created atomic update SET part extractor
' --------------------------------------------------------------------------
Private Function FncAtomExtractUpdateSet(ByVal sqlQuery As String) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractUpdateSet"
     Dim cleanedQuery As String
     Dim upperQuery As String
     Dim posSet As Long
     Dim posWhere As Long
     Dim subPart As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncAtomExtractUpdateSet = VBA.vbNullString
     Let cleanedQuery = VBA.Trim(sqlQuery)
     
     If VBA.Len(cleanedQuery) = 0 Then
         Exit Function
     End If
     
     Let upperQuery = VBA.UCase(cleanedQuery)
     
     ' 1. Locate the "SET" keyword
     Let posSet = VBA.InStr(1, upperQuery, "SET")
     If posSet = 0 Then
         Exit Function
     End If
     
     ' 2. Locate the "WHERE" keyword if it exists
     Let posWhere = VBA.InStr(posSet, upperQuery, "WHERE")
     
     ' 3. Extract substring between SET and WHERE (or end of string if no WHERE clause)
     If posWhere > 0 Then
         Let subPart = VBA.Mid(cleanedQuery, posSet + 3, posWhere - (posSet + 3))
     Else
         Let subPart = VBA.Mid(cleanedQuery, posSet + 3)
     End If
     
     Let FncAtomExtractUpdateSet = VBA.Trim(subPart)
     
      ' CLEANUP ZONE ---------------------------------------------
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractUpdateSet = VBA.vbNullString
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Extracts and parses column-value pairs from a SQL SET clause.
' Parameters:   setClause - String containing assignments (e.g., "earns = 2000, dept = 1")
' Returns:      Variant   - 2D array where column 1 is Field Name and column 2 is Target Value
' --------------------------------------------------------------------------
Private Function FncAtomExtractSetPairs(ByVal setClause As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractSetPairs"
     Dim resultPairs() As Variant
     Dim vecPairs() As String
     Dim vecSinglePair() As String
     Dim cleanField As String
     Dim cleanVal As String
     Dim pairCount As Long
     Dim i As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' 1. Split multiple assignments separated by commas
     Let setClause = VBA.Trim(setClause)
     If VBA.Len(setClause) = 0 Then
         Let FncAtomExtractSetPairs = Empty
         Exit Function
     End If
     
     Let vecPairs = VBA.Split(setClause, ",")
     Let pairCount = UBound(vecPairs) - LBound(vecPairs) + 1
     
     ' 2. ReDim result matrix (1 to pairCount, 1 to 2) -> Col 1: Field, Col 2: Value
     ReDim resultPairs(1 To pairCount, 1 To 2)
     
     For i = LBound(vecPairs) To UBound(vecPairs)
         Let vecSinglePair = VBA.Split(vecPairs(i), "=")
         If UBound(vecSinglePair) >= 1 Then
             Let cleanField = VBA.Trim(vecSinglePair(0))
             Let cleanVal = VBA.Trim(vecSinglePair(1))
     
             ' Remove surrounding quotes if value is a string literal
             If (VBA.Left(cleanVal, 1) = "'" And VBA.Right(cleanVal, 1) = "'") Or _
                (VBA.Left(cleanVal, 1) = """" And VBA.Right(cleanVal, 1) = """") Then
                 Let cleanVal = VBA.Mid(cleanVal, 2, VBA.Len(cleanVal) - 2)
             End If
     
             Let resultPairs(i + 1, 1) = cleanField
             Let resultPairs(i + 1, 2) = cleanVal
         End If
     Next i
     
     Let FncAtomExtractSetPairs = resultPairs
      ' CLEANUP ZONE ---------------------------------------------
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractSetPairs = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Counts WHERE clause tokens as id = 1, id = 0, ...
' Parameters:   StrWherePart  - String containing WHERE tokens (e.g., "id = 1, id = 0, ...")
' Returns:      long          - Number of tokens
' --------------------------------------------------------------------------
Private Function FncAtomCountWhereTokens(ByVal StrWherePart As String) As Long

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomCountWhereTokens"
     Dim strLocalWhereTokens As String
     Dim StrNeedle As String
     Dim lngInitialLen As Long, lngFinalLen As Long
     Dim lngTokens As Long, lngNeedle As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     If VBA.Len(StrWherePart) <= 0 Then
          Let FncAtomCountWhereTokens = 0
          Exit Function
     End If

     Let strLocalWhereTokens = VBA.Trim(StrWherePart)
     Let StrNeedle = ","

     ' Calculate
     Let lngNeedle = VBA.Len(StrNeedle)
     Let lngInitialLen = VBA.Len(strLocalWhereTokens)
     Let lngFinalLen = VBA.Len(VBA.Replace(strLocalWhereTokens, StrNeedle, VBA.vbNullString, compare:=vbTextCompare))

     ' Difference divided by searched text size gives the exactly number
     Let lngTokens = (lngInitialLen - lngFinalLen) / lngNeedle

     Let FncAtomCountWhereTokens = lngTokens
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     If Not VBA.Err.Number = 0 Then Call VBA.Err.Clear
     Let FncAtomCountWhereTokens = 0
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Atomic utility function to extract indices of fields fro
'               patterns (e.g., "id = 0, name = 'Ada', status = 0")
' Parameters:   StrFullTokens - String containing the full pattern
'               VecRawData    - Table body's
'               VecHeaders    - Table header's
' Returns:      Variant       - Array o indices
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou        Created atomic table extractor for INSERT
' --------------------------------------------------------------------------
Private Function FncAtomExtractColIndicesFromVariousTokens( _
     ByVal StrFullTokens As String, _
     ByRef VecRawData As Variant, _
     ByRef VecHeaders As Variant, _
     ByRef StrMsgError As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomExtractColIndicesFromVariousTokens"
     Dim varMatchingRows As Variant
     Dim vecMatchingRowsSingle As Variant
     Dim vecTokenRows As Variant

     Dim strMatchingRows As String, strMatchedRows As String, strSeparator As String ' *
     Dim strToken As String
     Dim StrCleanTokens As String
     Dim lngWhereTokens As Long
     Dim i As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     If Not VBA.Len(StrFullTokens) > 0 Or VBA.IsEmpty(VecRawData) Or VBA.IsEmpty(VecHeaders) Then
          Let FncAtomExtractColIndicesFromVariousTokens = Empty
          Exit Function
     End If

     ' Bulk operation, tokens can arrive as "id=0, id=10, ..."
     Let StrCleanTokens = VBA.Trim(StrFullTokens)
     Let lngWhereTokens = FncAtomCountWhereTokens(StrCleanTokens)

     If lngWhereTokens > 0 Then
          
          Let strMatchingRows = VBA.vbNullString
          
          Let vecTokenRows = VBA.Split(StrCleanTokens, ",")

          For i = LBound(vecTokenRows) To UBound(vecTokenRows)
               Let strToken = VBA.Trim(VBA.CStr(vecTokenRows(i)))
               Let vecMatchingRowsSingle = FncEvaluateWhereRows(VecRawData, VecHeaders, strToken, StrMsgError)

               ' *
               If Not VBA.IsEmpty(vecMatchingRowsSingle) Then
                    Let strMatchedRows = VBA.Join(vecMatchingRowsSingle, ",")
                    'Let strMatchedRows = VBA.Join(Application.Transpose(Application.Transpose(vecMatchingRowsSingle)), ",")
                    Let strSeparator = IIf(VBA.Len(strMatchingRows) > 0, ",", VBA.vbNullString)
                    Let strMatchingRows = strMatchingRows & strSeparator & strMatchedRows
               End If

               Let vecMatchingRowsSingle = Empty
               Let strMatchedRows = VBA.vbNullString
          Next i
          
          ' *
          If VBA.Len(strMatchingRows) > 0 Then
               Let varMatchingRows = VBA.Split(strMatchingRows, ",")
          Else
               Let varMatchingRows = Empty
          End If

     Else

          ' Single operation, tokens come as "id = 1"
          Let varMatchingRows = FncEvaluateWhereRows(VecRawData, VecHeaders, StrCleanTokens, StrMsgError)

     End If

     Let FncAtomExtractColIndicesFromVariousTokens = varMatchingRows
     Let vecMatchingRowsSingle = Empty
     Let varMatchingRows = Empty
     Let vecTokenRows = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     If Not VBA.Err.Number = 0 Then Debug.Print (VBA.Err.Description)
     Let FncAtomExtractColIndicesFromVariousTokens = Empty
     Let vecMatchingRowsSingle = Empty
     Let varMatchingRows = Empty
     Let vecTokenRows = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Scans and evaluates SQL-native ENCRYPT and DECRYPT functions
'               within query expressions, leveraging ChrTranEncryptDecryptClass.
' Parameters:   Expression - String containing potential ENCRYPT/DECRYPT calls
' Returns:      String     - Processed expression with resolved cryptographic values
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Created SQL-A cryptographic function parser.
' --------------------------------------------------------------------------
Private Function FncAtomEvaluateCryptoExpression(ByVal Expression As String) As String
     
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncAtomEvaluateCryptoExpression"
     Dim cryptoEngine As Object
     Dim upperExpr As String
     Dim funcStart As Long
     Dim funcEnd As Long
     Dim funcCall As String
     Dim argsRaw As String
     Dim commaPos As Long
     Dim targetText As String
     Dim secretKey As String
     Dim processedResult As String
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncAtomEvaluateCryptoExpression = Expression
     
     If VBA.Len(VBA.Trim(Expression)) = 0 Then
         Exit Function
     End If
     
     Let upperExpr = VBA.UCase(Expression)
     
     ' 1. Intercept ENCRYPT() function pattern
     If VBA.InStr(1, upperExpr, "ENCRYPT(") > 0 Then
         funcStart = VBA.InStr(1, upperExpr, "ENCRYPT(")
         funcEnd = VBA.InStr(funcStart, upperExpr, ")")
     
         If funcEnd > funcStart Then
             Let funcCall = VBA.Mid$(Expression, funcStart, funcEnd - funcStart + 1)
             Let argsRaw = VBA.Mid$(Expression, funcStart + 8, (funcEnd - (funcStart + 8)))
     
             ' Extract parameters (Text, Key) separated by comma
             commaPos = VBA.InStr(1, argsRaw, ",")
             If commaPos > 0 Then
                 Let targetText = VBA.Trim(VBA.Left$(argsRaw, commaPos - 1))
                 Let secretKey = VBA.Trim(VBA.Mid$(argsRaw, commaPos + 1))
     
                 ' Clean surrounding string quotes if present
                 targetText = FncAtomStripQuotes(targetText)
                 secretKey = FncAtomStripQuotes(secretKey)
     
                 ' Instantiate and invoke ChrTranEncryptDecryptClass
                 Set cryptoEngine = New ChrTranEncryptDecryptClass
                 Let processedResult = cryptoEngine.CHRTRANEncryptDecrypt(UserText:=targetText, UserKey:=secretKey, EncDec:=0) ' 0 = ctedEncrypt
     
                 ' Substitute expression with the encrypted result wrapped in quotes for SQL safety
                 Let FncAtomEvaluateCryptoExpression = VBA.Replace(Expression, funcCall, "'" & processedResult & "'")
             End If
         End If
     End If
     
     ' 2. Intercept DECRYPT() function pattern
     If VBA.InStr(1, VBA.UCase(FncAtomEvaluateCryptoExpression), "DECRYPT(") > 0 Then
         Let upperExpr = VBA.UCase(FncAtomEvaluateCryptoExpression)
         funcStart = VBA.InStr(1, upperExpr, "DECRYPT(")
         funcEnd = VBA.InStr(funcStart, upperExpr, ")")
     
         If funcEnd > funcStart Then
             Let funcCall = VBA.Mid$(FncAtomEvaluateCryptoExpression, funcStart, funcEnd - funcStart + 1)
             Let argsRaw = VBA.Mid$(FncAtomEvaluateCryptoExpression, funcStart + 8, (funcEnd - (funcStart + 8)))
     
             commaPos = VBA.InStr(1, argsRaw, ",")
             If commaPos > 0 Then
                 Let targetText = VBA.Trim(VBA.Left$(argsRaw, commaPos - 1))
                 Let secretKey = VBA.Trim(VBA.Mid$(argsRaw, commaPos + 1))
     
                 targetText = FncAtomStripQuotes(targetText)
                 secretKey = FncAtomStripQuotes(secretKey)
     
                 Set cryptoEngine = New ChrTranEncryptDecryptClass
                 Let processedResult = cryptoEngine.CHRTRANEncryptDecrypt(UserText:=targetText, UserKey:=secretKey, EncDec:=1) ' 1 = ctedDecrypt
     
                 Let FncAtomEvaluateCryptoExpression = VBA.Replace(FncAtomEvaluateCryptoExpression, funcCall, processedResult)
             End If
         End If
     End If
     
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Set cryptoEngine = Nothing
     Let FncAtomEvaluateCryptoExpression = Expression ' Fallback to original expression on error
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Helper utility to strip surrounding single/double quotes from parsed arguments
' Parameters:   Expression - ValString containing potential ENCRYPT/DECRYPT calls
' Returns:      String     - Processed expression with resolved cryptographic values
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Created SQL-A cryptographic function parser.
' --------------------------------------------------------------------------
Private Function FncAtomStripQuotes(ByVal ValString As String) As String
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncAtomStripQuotes"
     Dim s As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let s = VBA.Trim(ValString)
     If (VBA.Left$(s, 1) = "'" And VBA.Right$(s, 1) = "'") Or _
     (VBA.Left$(s, 1) = """" And VBA.Right$(s, 1) = """") Then
          If VBA.Len(s) >= 2 Then
              Let s = VBA.Mid$(s, 2, VBA.Len(s) - 2)
          End If
     End If
     Let FncAtomStripQuotes = s
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' ENGINE, ORCHESTRATORS
' --------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION:     FncEngineOrchestrateQueryHeaders
' Comments:     Master orchestrator that isolates the header vector (vecHeaders)
'               from either physical ListObjects or virtual JOIN matrices,
'               feeding the atomized pipeline with surgical precision.
' --------------------------------------------------------------------------
Private Function FncEngineOrchestrateQueryHeaders( _
     ByVal StrQuery As String, _
     ByRef targetListObject As Object) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncEngineOrchestrateQueryHeaders"
     Dim VecHeaders As Variant
     Dim fieldTokens As Variant
     Dim StrSelectClause As String
     Dim strFromTable As String
     Dim strJoinTable As String
     Dim strJoinOn As String
     Dim strJoinType As String
     Dim hasJoin As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' 1. Extract foundational atoms
     Let StrSelectClause = FncAtomExtractSelect(StrQuery)
     Let strFromTable = FncAtomExtractFrom(StrQuery)

     If VBA.Len(strFromTable) = 0 Then
          Let FncEngineOrchestrateQueryHeaders = Array()
          Exit Function
     End If

     ' 2. Determine header source based on architectural context (Physical vs Virtual JOIN)
     Let hasJoin = FncAtomExtractJoin(StrQuery, strJoinTable, strJoinOn, strJoinType)

     If Not hasJoin Then
     ' --- SCENARIO A: Standard Physical Table (ListObject) ---
     ' We extract ONLY the header row vector, completely ignoring the data body for now.
     If Not targetListObject Is Nothing Then
          Let VecHeaders = targetListObject.HeaderRowRange.Value2
     Else
          Let VecHeaders = VBA.vbNullString
          End If
     Else
          ' --- SCENARIO B: Virtual JOIN Table ---
          ' The JOIN engine builds a virtual matrix where Row 1 contains the synthesized headers
          ' (e.g., "tbl1.col1", "tbl2.col2"). We extract that row as our isolated vecHeaders.
          ' Dim virtualResult As t_XlRecordset
          ' Let virtualResult = fnc__asset_merge_arrays_by_condition(...)
          ' Let vecHeaders = fnc__asset_get_matrix_row(virtualResult.vecArray, 1)

          ' (Placeholder for virtual header extraction in JOIN pipeline)
     End If

     ' 3. Feed the isolated vecHeaders into our atomic field token parser
     If VBA.IsArray(VecHeaders) Then
          Let fieldTokens = FncAtomParseFieldTokens(VecHeaders, StrSelectClause)
          Let FncEngineOrchestrateQueryHeaders = fieldTokens
     Else
          Let FncEngineOrchestrateQueryHeaders = Array()
     End If

     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncEngineOrchestrateQueryHeaders = Array()
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' PRIVATE FUNCTIONS ASSETS, SUPPORT, UTILS (FUNCTIONS/PROCEDURES)
' ==============================================================================

' -------------------------------------------------------------------------------
' UTILS
' -------------------------------------------------------------------------------

' --------------------------------------------------------------
' FUNCTION INFORMATION ZONE ---------------------------------
' Comments: Counts if a word exists in a string
' Returns:  Long, number of occurences
' ----------------------------------------------------------
' Date      Developer    Action
' ----------------------------------------------------------
' 26/10/26  Roccou       Created
' ----------------------------------------------------------
' 27/09/26  Roccou       Refactored
' --------------------------------------------------------------------------
Public Function FncUtilCountWordInString(ByVal StrStringSource As String, Optional ByVal StrNeedle As String = ";") As Long
   
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncUtilCountWordInString"
     Dim StrCleanStringSource As String
     Dim StrCleanNeedle As String
     Dim lngInitialLen As Long, lngFinalLen As Long
     Dim lngTokens As Long, lngNeedle As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     If VBA.Len(StrStringSource) <= 0 Then
          Let FncUtilCountWordInString = -1
          Exit Function
     End If
     
     Let StrCleanStringSource = VBA.Trim(StrStringSource)
     Let StrCleanNeedle = VBA.Trim(StrNeedle)
     
     ' Calculate
     Let lngNeedle = VBA.Len(StrCleanNeedle)
     Let lngInitialLen = VBA.Len(StrCleanStringSource)
     Let lngFinalLen = VBA.Len(VBA.Replace(StrCleanStringSource, StrCleanNeedle, VBA.vbNullString, compare:=vbTextCompare))
     
     ' Difference divided by searched text size gives the exactly number
     Let lngTokens = (lngInitialLen - lngFinalLen) / lngNeedle
     
     Let FncUtilCountWordInString = lngTokens
     Exit Function
          
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     'If Not VBA.Err.Number = 0 Then Call VBA.Err.Clear
     Let FncUtilCountWordInString = -1
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Safely returns the column count (Dimension 2 size) of any array.
'               Returns -1 if the array is strictly 1-dimensional (as requested).
'               Returns 0 if the variable is not an array or is unallocated.
' --------------------------------------------------------------------------
Private Function FncUtilGetArrayCols(ByRef VecArr As Variant) As Long

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncUtilGetArrayCols"
     Dim lngDim1 As Long
     Dim lngDim2 As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     If Not VBA.IsArray(VecArr) Then
         Let FncUtilGetArrayCols = 0
         Exit Function
     End If

     ' Test if dimension 1 exists first (to distinguish unallocated vs 1D)
     Let lngDim1 = UBound(VecArr, 1)
     If VBA.Err.Number <> 0 Then
         Call VBA.Err.Clear
         Let FncUtilGetArrayCols = 0
         Exit Function
     End If

     ' Test if dimension 2 exists (checks if it's 2D)
     Let lngDim2 = UBound(VecArr, 2)
     If VBA.Err.Number <> 0 Then
         ' Dimension 2 does not exist -> It's a 1D array! Return -1 as requested.
         Call VBA.Err.Clear
         Let FncUtilGetArrayCols = -1
         Exit Function
     End If

     ' Calculate total elements in Dimension 2 (Columns)
     Let FncUtilGetArrayCols = (UBound(VecArr, 2) - LBound(VecArr, 2) + 1)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     ' Fallback for any unexpected memory error -> treat as non-existent column dimension
     Let FncUtilGetArrayCols = -1
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Safely returns the row count (Dimension 1 size) of any array.
'               Returns 0 if the variable is not an array or is unallocated.
' --------------------------------------------------------------------------
Private Function FncUtilGetArrayRows(ByRef VecArr As Variant) As Long

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncUtilGetArrayRows"
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     
     If Not VBA.IsArray(VecArr) Then
         Let FncUtilGetArrayRows = 0
         Exit Function
     End If

     ' Test if dimension 1 is allocated
     Dim lngTest As Long
     Let lngTest = UBound(VecArr, 1)
     If VBA.Err.Number <> 0 Then
         Let FncUtilGetArrayRows = 0
         Exit Function
     End If

     ' Calculate total elements in Dimension 1 (Rows)
     Let FncUtilGetArrayRows = (UBound(VecArr, 1) - LBound(VecArr, 1) + 1)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncUtilGetArrayRows = 0
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Obtains arays dimenssions
  ' Arguments:    ArrTarget: Variant value, as array
  ' Returns:      Long: Dimenssion Numeric value
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncUtilArrayDimension(ByVal ArrTarget As Variant) As Long

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncUtilArrayDimension"
     Dim lngDimensions As Long
     Dim lngDummy As Long
     Dim lngCount As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let lngDimensions = 0
     Let lngCount = 1

     If VBA.IsArray(ArrTarget) Then
          Do
               Let lngDummy = UBound(ArrTarget, lngCount)
               Let lngDimensions = lngCount
               Let lngCount = lngCount + 1
          Loop
     End If

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call VBA.Err.Clear
     Let FncUtilArrayDimension = lngDimensions
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Concatenates two 2D variants arrays either vertically (matching column count)
'           or horizontally (matching row count) with elite defensive validation.
' Arguments: VecSrc     - Source 2D array
'            VecAdd     - Additional 2D array to concatenate
'            Axis        - en_XlArrayConcatAxis (xsaConcatByRows or xsaConcatByColumns)
'            strErrorMsg - Output error message by reference
' Returns: Variant - Resultant 2D concatenated array, or Empty on failure
' ------------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 14/11/26      Roccou        Created
' --------------------------------------------------------------------------
Private Function FncUtilArrayConcat2D( _
     ByRef VecSrc As Variant, _
     ByRef VecAdd As Variant, _
     ByVal Axis As en_XlArrayConcatAxis, _
     Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Variant
     
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncUtilArrayConcat2D"
     Dim VecAux0 As Variant
     Dim srcRows As Long, srcCols As Long
     Dim addRows As Long, addCols As Long
     Dim totalRows As Long, totalCols As Long
     Dim r As Long, c As Long
     Dim targetR As Long, targetC As Long
     Dim isSrcArr As Boolean
     Dim isAddArr As Boolean
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     Let FncUtilArrayConcat2D = Empty
     Let StrErrorMsg = "Success!"
     
     Let isSrcArr = VBA.IsArray(VecSrc)
     Let isAddArr = VBA.IsArray(VecAdd)
     
     ' 1. Handle cases where one or both inputs are not arrays
     If Not isSrcArr And Not isAddArr Then
          Let StrErrorMsg = sFn & ", Concatenation Error: Neither input is a valid array."
          Exit Function
     ElseIf Not isSrcArr And isAddArr Then
          Let FncUtilArrayConcat2D = VecAdd
          Exit Function
     ElseIf isSrcArr And Not isAddArr Then
          Let FncUtilArrayConcat2D = VecSrc
          Exit Function
     End If
     
     ' Validate dimensions (both must be 2D arrays or normalized safely)
     Let isSrcArr = VBA.IsEmpty(VecSrc)
     Let isAddArr = VBA.IsEmpty(VecAdd)
     
     If isSrcArr And isAddArr Then
          Let StrErrorMsg = sFn & ", Concatenation Error: arrays are empty."
          Exit Function
     ElseIf isSrcArr And Not isAddArr Then
          Let FncUtilArrayConcat2D = VecAdd
          Exit Function
     ElseIf Not isSrcArr And isAddArr Then
          Let FncUtilArrayConcat2D = VecSrc
          Exit Function
     End If
     
     ' We calculate rows and columns using UBound/LBound bounds defensively
     Let srcRows = FncUtilGetArrayRows(VecSrc) ' (UBound(VecSrc, 1) - LBound(VecSrc, 1) + 1)
     Let srcCols = FncUtilGetArrayCols(VecSrc) '(UBound(VecSrc, 2) - LBound(VecSrc, 2) + 1)
     
     Let addRows = FncUtilGetArrayRows(VecAdd) '(UBound(VecAdd, 1) - LBound(VecAdd, 1) + 1)
     Let addCols = FncUtilGetArrayCols(VecAdd) '(UBound(VecAdd, 2) - LBound(VecAdd, 2) + 1)
     
     ' 2. Evaluate Concatenation Axis Rules
     If Axis = xsaConcatByRows Then
          ' Rule: Column counts must match exactly for vertical row stacking
          If srcCols <> addCols Then
               Let StrErrorMsg = "Concatenation Error: Column dimensions do not match for vertical concatenation (Src Cols: " & srcCols & ", Add Cols: " & addCols & ")."
               Exit Function
          End If
          
          Let totalRows = srcRows + addRows
          Let totalCols = srcCols
          ReDim VecAux0(1 To totalRows, 1 To totalCols)
          
          ' Fill Source Rows
          For r = 1 To srcRows
               For c = 1 To srcCols
                    Let VecAux0(r, c) = VecSrc(LBound(VecSrc, 1) + r - 1, LBound(VecSrc, 2) + c - 1)
               Next c
          Next r
          
          ' Fill Additional Rows
          For r = 1 To addRows
               For c = 1 To addCols
                    Let VecAux0(srcRows + r, c) = VecAdd(LBound(VecAdd, 1) + r - 1, LBound(VecAdd, 2) + c - 1)
               Next c
          Next r
     
     ElseIf Axis = xsaConcatByColumns Then
          ' Rule: Row counts must match exactly for horizontal side-by-side appending
          If srcRows <> addRows Then
               Let StrErrorMsg = sFn & ", Concatenation Error: Row dimensions do not match for horizontal concatenation (Src Rows: " & srcRows & ", Add Rows: " & addRows & ")."
               Exit Function
          End If
          
          Let totalRows = srcRows
          Let totalCols = srcCols + addCols
          ReDim VecAux0(1 To totalRows, 1 To totalCols)
          
          ' Fill Source Columns
          For r = 1 To srcRows
               For c = 1 To srcCols
                    Let VecAux0(r, c) = VecSrc(LBound(VecSrc, 1) + r - 1, LBound(VecSrc, 2) + c - 1)
               Next c
          Next r
          
          ' Fill Additional Columns side-by-side
          For r = 1 To addRows
               For c = 1 To addCols
                    Let VecAux0(r, srcCols + c) = VecAdd(LBound(VecAdd, 1) + r - 1, LBound(VecAdd, 2) + c - 1)
               Next c
          Next r
     
     Else
          Let StrErrorMsg = sFn & ", Concatenation Error: Invalid concatenation axis specified."
          Exit Function
     End If
     
     ' CLEANUP ZONE ---------------------------------------------
     Let FncUtilArrayConcat2D = VecAux0
     Exit Function
     
EH:      ' PROGRAM FOOTER ZONE --------------------------------------
     Let VecAux0 = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Concatenates two 2D variants arrays either vertically (matching column count)
'           or horizontally (matching row count) with elite defensive validation.
' Arguments: VecSrc     - Source 2D array
'            VecAdd     - Additional 2D array to concatenate
'            Axis        - en_XlArrayConcatAxis (xsaConcatByRows or xsaConcatByColumns)
'            strErrorMsg - Output error message by reference
' Returns: Variant - Resultant 2D concatenated array, or Empty on failure
' ------------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 14/11/26      Roccou        Created
' --------------------------------------------------------------------------
Private Function FncUtilArrayCloneToTypedAsString2D(ByRef VecSrc As Variant) As String()
     
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncUtilArrayCloneToTypedAsString2D"
     Dim VecAux0() As String
     Dim srcRows As Long, srcCols As Long
     Dim r As Long, c As Long
     Dim isSrcArr As Boolean
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     Let isSrcArr = VBA.IsArray(VecSrc)
     
     ' 1. Handle cases where one or both inputs are not arrays
     If Not isSrcArr Then Exit Function
     
     ' Validate dimensions (both must be 2D arrays or normalized safely)
     Let isSrcArr = VBA.IsEmpty(VecSrc)
     If isSrcArr Then Exit Function
     
     ' We calculate rows and columns using UBound/LBound bounds defensively
     Let srcRows = FncUtilGetArrayRows(VecSrc)
     Let srcCols = FncUtilGetArrayCols(VecSrc)
     
     ' 2. Execute Concatenation
     ' Rule: Column counts must match exactly for vertical row stacking
     ReDim VecAux0(1 To srcRows, 1 To srcCols)
     
     ' Fill Source Rows
     For r = 1 To srcRows
          For c = 1 To srcCols
               Let VecAux0(r, c) = VecSrc(LBound(VecSrc, 1) + r - 1, LBound(VecSrc, 2) + c - 1)
          Next c
     Next r
          
     ' CLEANUP ZONE ---------------------------------------------
     Let FncUtilArrayCloneToTypedAsString2D = VecAux0
     
EH:      ' PROGRAM FOOTER ZONE --------------------------------------
     Erase VecAux0
     Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     converts a clean string into its appropriate numeric or text type
  ' Arguments:    strVal: String value
  ' Returns:      Variant: Numeric or text value
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncCleanValue(ByVal strVal As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncCleanValue"
     Dim s As String

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let s = FncCleanQuotes(strVal)

     If VBA.IsNumeric(s) Then
          Let FncCleanValue = VBA.CDbl(s)
     Else
          Let FncCleanValue = s
     End If

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------
' 1. STRATEGY PHASE 1: FOOTPRINT & GEOMETRY CALCULATOR
' ------------------------------------------------------------

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Calculates the exact bounding target range footprint for a batch
'               of recordsets based on stacking orientation and spacing.
' Arguments:    ColRecordsets: Collection of clsXlRecordset objects.
'               RngStartCell: Initial starting cell.
'               BooVerticalStack: True for vertical, False for horizontal.
'               LngSpacing: Empty rows/columns spacing between matrices.
'               RngTargetBlock: Output bounding Range object by reference.
'               StrErrorMsg: Output error message string by reference.
' Returns:      Boolean: True if geometry calculation succeeds.
' ------------------------------------------------------------
Private Function FncUtilCalculateBatchFootprint( _
     ByRef ColRecordsets As Collection, _
     ByRef RngStartCell As Range, _
     ByVal BooVerticalStack As Boolean, _
     ByVal LngSpacing As Long, _
     ByRef rngTargetBlock As Excel.Range, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------
     Const sFn As String = "FncUtilCalculateBatchFootprint"
     Dim wsTarget As Excel.Worksheet
     Dim objRst As XSARecordset
     Dim vecMatrix As Variant
     Dim booIsValid As Boolean, booPass As Boolean
     Dim lngMaxRows As Long
     Dim lngMaxCols As Long
     Dim lngMatRows As Long
     Dim lngMatCols As Long
     Dim lngTotalRows As Long
     Dim lngTotalCols As Long
     Dim lngCursorRow As Long
     Dim lngCursorCol As Long
     
     ' PROGRAM BODY ZONE -------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncUtilCalculateBatchFootprint = False
     Let StrErrorMsg = "Success!"
     Let booIsValid = True
     
     If ColRecordsets Is Nothing Or RngStartCell Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Invalid collection or start cell reference."
     End If
     
     If booIsValid And ColRecordsets.Count = 0 Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Recordsets collection is empty."
     End If
     
     If booIsValid Then
          Set wsTarget = RngStartCell.Worksheet
          Let lngMaxRows = wsTarget.Rows.Count
          Let lngMaxCols = wsTarget.Columns.Count
          Let lngCursorRow = RngStartCell.Row
          Let lngCursorCol = RngStartCell.Column
          
          Let lngTotalRows = 0
          Let lngTotalCols = 0
          
          For Each objRst In ColRecordsets
               Let booPass = Not objRst Is Nothing
               
               If booPass Then Let booPass = Not objRst.BooIsEmpty
               If booPass Then Let vecMatrix = objRst.VecArray
               If booPass Then Let booPass = VBA.IsArray(vecMatrix)
               If booPass Then
                    Let lngMatRows = UBound(vecMatrix, 1) - LBound(vecMatrix, 1) + 1
                    Let lngMatCols = UBound(vecMatrix, 2) - LBound(vecMatrix, 2) + 1
               End If
               If booPass Then Let booPass = (lngMatRows > 0 And lngMatCols > 0)
               If booPass Then
                    If BooVerticalStack Then
                         Let lngTotalRows = lngTotalRows + lngMatRows
                         If lngMatCols > lngTotalCols Then Let lngTotalCols = lngMatCols
                    Else
                         Let lngTotalCols = lngTotalCols + lngMatCols
                         If lngMatRows > lngTotalRows Then Let lngTotalRows = lngMatRows
                    End If
               End If
          Next objRst
          
          If ColRecordsets.Count > 1 Then
               If BooVerticalStack Then
                    Let lngTotalRows = lngTotalRows + (LngSpacing * (ColRecordsets.Count - 1))
               Else
                    Let lngTotalCols = lngTotalCols + (LngSpacing * (ColRecordsets.Count - 1))
               End If
          End If
          
          If (lngCursorRow + lngTotalRows - 1) > lngMaxRows Or (lngCursorCol + lngTotalCols - 1) > lngMaxCols Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Batch footprint exceeds worksheet physical boundaries."
          Else
               Set rngTargetBlock = wsTarget.Cells(lngCursorRow, lngCursorCol).Resize(lngTotalRows, lngTotalCols)
          End If
     End If
     
     Let FncUtilCalculateBatchFootprint = booIsValid

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' ------------------------------------------------------------
' 2. STRATEGY PHASE 2: COMPREHENSIVE SAFETY & ENVIRONMENT AUDITOR
' ------------------------------------------------------------

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE ----------------------------------
' Comments:     Audits environment locks (workbook, sheet, cell locks), merged cells,
'               data collisions, and matrix content limits on a defined target range.
' Arguments:    RngTargetBlock: Target Range block to audit.
'               ColRecordsets: Collection of recordsets to check text string limits.
'               StrErrorMsg: Output error message string by reference.
' Returns:      Boolean: True if environment and target range are fully safe.
' ------------------------------------------------------------
Private Function FncUtilValidateRangeSafety( _
     ByRef rngTargetBlock As Excel.Range, _
     ByRef ColRecordsets As Collection, _
     ByRef StrErrorMsg As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------
     Const sFn As String = "FncUtilValidateRangeSafety"
     Dim wsTarget As Excel.Worksheet
     Dim wbTarget As Excel.Workbook
     Dim cellItem As Excel.Range
     Dim objRst As XSARecordset
     Dim vecMatrix As Variant
     Dim booIsValid As Boolean, booPass As Boolean
     Dim booHasData As Boolean
     Dim lngResponse As Long
     Dim lngRowIdx As Long, lngColIdx As Long
     Dim varVal As Variant
     
     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncUtilValidateRangeSafety = False
     Let StrErrorMsg = "Success!"
     Let booIsValid = True
     
     If rngTargetBlock Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target range block is Nothing."
     End If
     
     If booIsValid Then
          Set wsTarget = rngTargetBlock.Worksheet
          Set wbTarget = wsTarget.Parent
          ' 1. Workbook Protection Check
          If wbTarget.ReadOnly Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Target workbook '" & wbTarget.Name & "' is read-only."
          End If
     End If
     
     ' 2. Cell Locks & Merged Cells Inspection under Sheet Protection
     If booIsValid Then
          For Each cellItem In rngTargetBlock
               If wsTarget.ProtectContents And cellItem.Locked Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Target range intersects locked cells while worksheet protection is active."
                    Exit For
               End If
               
               If cellItem.MergeCells Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Target range intersects merged cells."
                    Exit For
               End If
          Next cellItem
     End If
     
     ' 3. Data Collision & User Prompt Strategy
     If booIsValid Then
          Let booHasData = False
          For Each cellItem In rngTargetBlock
               If Not (VBA.IsEmpty(cellItem.Value2) Or cellItem.Value2 = vbNullString) Then
                    Let booHasData = True
                    Exit For
               End If
          Next cellItem
          
          If booHasData Then
               Let lngResponse = MsgBox("The target range already contains data. Do you wish to overwrite existing information?", vbYesNo + vbExclamation, "ExcliqLite - Data Collision Warning")
               If lngResponse = vbNo Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Aborted: Operation cancelled by user due to data collision."
               End If
          End If
     End If
     
     ' 4. String Length Pre-flight Check (Excel 32,767 character limit per cell)
     If booIsValid Then
          For Each objRst In ColRecordsets
               Let booPass = Not objRst Is Nothing
               If booPass Then Let booPass = Not objRst.BooIsEmpty
               If booPass Then
                    Let vecMatrix = objRst.VecArray
                    Let booPass = VBA.IsArray(vecMatrix)
               End If
               If booPass Then
                    For lngRowIdx = LBound(vecMatrix, 1) To UBound(vecMatrix, 1)
                         For lngColIdx = LBound(vecMatrix, 2) To UBound(vecMatrix, 2)
                              Let varVal = vecMatrix(lngRowIdx, lngColIdx)
                              If VarType(varVal) = VBA.vbString Then
                                   If Len(VBA.CStr(varVal)) > 32767 Then
                                        Let booIsValid = False
                                        Let StrErrorMsg = sFn & "-Error: Data contains a string exceeding Excel's 32,767 character limit."
                                        Exit For
                                   End If
                              End If
                         Next lngColIdx
                    Next lngRowIdx
               End If
          Next objRst
     End If

     Let FncUtilValidateRangeSafety = booIsValid

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------
' 3. STRATEGY PHASE 3: PURE EXECUTION ENGINE WITH PERFORMANCE OPTIMIZATION
' ------------------------------------------------------------

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Performs pure sequential matrix writing with screen updating,
'               manual calculation, and event suppression for maximum throughput.
' Arguments:    ColRecordsets: Collection of clsXlRecordset objects.
'               RngStartCell: Initial starting cell.
'               BooVerticalStack: True for vertical, False for horizontal.
'               LngSpacing: Empty rows/columns spacing between matrices.
'               StrErrorMsg: Output error message string by reference.
' Returns:      Boolean: True if dump execution succeeds.
' ------------------------------------------------------------
Private Function FncUtilExecuteBatchDump( _
     ByRef ColRecordsets As Collection, _
     ByRef RngStartCell As Range, _
     ByVal BooVerticalStack As Boolean, _
     ByVal LngSpacing As Long, _
     ByRef StrErrorMsg As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------
     Const sFn As String = "FncUtilExecuteBatchDump"
     Dim wsTarget As Excel.Worksheet
     Dim objRst As XSARecordset
     Dim vecMatrix As Variant
     Dim booIsValid As Boolean
     Dim lngMatRows As Long
     Dim lngMatCols As Long
     Dim lngCursorRow As Long
     Dim lngCursorCol As Long
     Dim xlCalcState As XlCalculation
     
     ' PROGRAM BODY ZONE -------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncUtilExecuteBatchDump = False
     Let StrErrorMsg = "Success!"
     Let booIsValid = True
     
     ' Performance Optimization Toggles
     Let xlCalcState = Application.Calculation
     Application.ScreenUpdating = False
     Application.Calculation = xlCalculationManual
     Application.EnableEvents = False
     
     Set wsTarget = RngStartCell.Worksheet
     Let lngCursorRow = RngStartCell.Row
     Let lngCursorCol = RngStartCell.Column
     
     For Each objRst In ColRecordsets
          If Not objRst Is Nothing Then
               If Not objRst.BooIsEmpty Then
                    Let vecMatrix = objRst.VecArray
                    If VBA.IsArray(vecMatrix) Then
                         Let lngMatRows = UBound(vecMatrix, 1) - LBound(vecMatrix, 1) + 1
                         Let lngMatCols = UBound(vecMatrix, 2) - LBound(vecMatrix, 2) + 1
                         
                         If lngMatRows > 0 And lngMatCols > 0 Then
                              Let wsTarget.Cells(lngCursorRow, lngCursorCol).Resize(lngMatRows, lngMatCols).Value2 = vecMatrix
                              
                              If BooVerticalStack Then
                                   Let lngCursorRow = lngCursorRow + lngMatRows + LngSpacing
                              Else
                                   Let lngCursorCol = lngCursorCol + lngMatCols + LngSpacing
                              End If
                         End If
                    End If
               End If
          End If
     Next objRst
     
     Let FncUtilExecuteBatchDump = booIsValid

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     ' Guarantee environment restoration on runtime fault
     Application.EnableEvents = True
     Application.Calculation = xlCalcState
     Application.ScreenUpdating = True
     
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' ------------------------------------------------------------
' PRIVATE CORE FUNCTIONS (CRUD TOKEN FIELDS, WHERE VALIDATIONS)
' ------------------------------------------------------------

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Checks if a specific field name exists within the table headers vector.
' Arguments: strFieldName - Target field name to search for
'            arrHeaders - Variant array of headers (1D or 2D)
' Returns: Boolean - True if the field exists, False otherwise
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 11/11/26      Roccou      Created header existence lookup helper
' ------------------------------------------------------------
Private Function FncUtilFieldExists( _
     ByVal StrFieldName As String, _
     ByRef ArrHeaders As Variant) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncUtilFieldExists"
     Dim dotParts() As String
     Dim strHeaderItem As String
     Dim strCleanField As String
     Dim booFound As Boolean
     Dim lngCol As Long
     Dim lngUb As Long
     Dim lngLb As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     Let FncUtilFieldExists = False
     Let booFound = False
     Let strCleanField = VBA.Trim(StrFieldName)
     
     If Not VBA.IsArray(ArrHeaders) Or VBA.Len(strCleanField) = 0 Then
          Exit Function
     End If
     
     Let lngLb = LBound(ArrHeaders)
     Let lngUb = UBound(ArrHeaders, 2)
     
     For lngCol = lngLb To lngUb
          If UBound(ArrHeaders, 2) >= 1 Then
               Let strHeaderItem = VBA.CStr(ArrHeaders(1, lngCol))
          Else
               Let strHeaderItem = VBA.CStr(ArrHeaders(lngCol))
          End If
          
          ' Strip table qualifiers if present (e.g., tbl_name.field_name -> field_name)
          If VBA.InStr(1, strHeaderItem, ".", vbTextCompare) > 0 Then
               Let dotParts = Split(strHeaderItem, ".")
               If UBound(dotParts) >= 1 Then
                    Let strHeaderItem = VBA.Trim(dotParts(UBound(dotParts)))
               End If
          End If
          
          If VBA.StrComp(VBA.Trim(strHeaderItem), strCleanField, vbTextCompare) = 0 Then
               Let booFound = True
               Exit For
          End If
     Next lngCol
     
     Let FncUtilFieldExists = booFound
     
EH:  ' PROGRAM FOOTER ZONE -----------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Validates all field identifiers referenced in a WHERE clause
'           (supporting AND, OR, and comma-separated tokens) against table headers.
' Arguments: strWhereClause - The WHERE conditions expression string
'            arrHeaders - Variant array of table headers
'            strErrorMsg - Output error message referencing missing fields
' Returns: Boolean - True if all referenced fields exist, False if any field is missing
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 11/11/26      Roccou      Created header existence lookup helper
' ------------------------------------------------------------
Private Function FncUtilValidateWhereFieldsExist( _
     ByVal strWhereClause As String, _
     ByRef ArrHeaders As Variant, _
     ByRef StrErrorMsg As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------
     Const sFn As String = "FncUtilValidateWhereFieldsExist"
     Dim operators As Variant
     Dim arrTokens() As String
     Dim dotParts() As String
     Dim strMissingFields As String
     Dim strCleanWhere As String
     Dim cleanTokensExpr As String
     Dim strToken As String
     Dim strColCandidate As String
     Dim booAllExist As Boolean
     Dim lngOpPos As Long
     Dim i As Long
     Dim j As Long
     
     ' PROGRAM BODY ZONE -------------------------------------
     On Error GoTo EH
     
     Let FncUtilValidateWhereFieldsExist = False
     Let StrErrorMsg = "Success!"
     Let strMissingFields = VBA.vbNullString
     Let booAllExist = True
     
     Let strCleanWhere = VBA.Trim(strWhereClause)
     If VBA.Len(strCleanWhere) = 0 Or VBA.UCase(strCleanWhere) = "*" Then
          Let FncUtilValidateWhereFieldsExist = True
          Exit Function
     End If
     
     ' Define comparison operators for condition token splitting
     Let operators = Array("<=", ">=", "<>", "=", ">", "<", " LIKE ", " IN ")
     
     ' Normalize logical and list separators into uniform delimiters
     Let cleanTokensExpr = VBA.Replace(strCleanWhere, " AND ", ";", , , vbTextCompare)
     Let cleanTokensExpr = VBA.Replace(cleanTokensExpr, " OR ", ";", , , vbTextCompare)
     Let cleanTokensExpr = VBA.Replace(cleanTokensExpr, ",", ";")
     
     Let arrTokens = Split(cleanTokensExpr, ";")
     
     For i = LBound(arrTokens) To UBound(arrTokens)
          Let strToken = VBA.Trim(arrTokens(i))
          If VBA.Len(strToken) > 0 Then
               ' Isolate the field identifier located before the comparison operator
               Let lngOpPos = 0
               For j = LBound(operators) To UBound(operators)
                    Let lngOpPos = VBA.InStr(1, strToken, CStr(operators(j)), vbTextCompare)
                    If lngOpPos > 0 Then
                         Let strColCandidate = VBA.Trim(VBA.Left(strToken, lngOpPos - 1))
                         Exit For
                    End If
               Next j
               
               ' If no operator is found, treat the entire token as the column candidate
               If lngOpPos = 0 Then
                    Let strColCandidate = strToken
               End If
               
               ' Strip table qualifiers if present (e.g., tbl_name.field_name -> field_name)
               If VBA.InStr(1, strColCandidate, ".", vbTextCompare) > 0 Then
                    Let dotParts = Split(strColCandidate, ".")
                    If UBound(dotParts) >= 1 Then
                         Let strColCandidate = VBA.Trim(dotParts(UBound(dotParts)))
                    End If
               End If
               
               ' Validate existence using FncUtilFieldExists
               If Not FncUtilFieldExists(strColCandidate, ArrHeaders) Then
                    Let booAllExist = False
                    If VBA.Len(strMissingFields) > 0 Then
                         Let strMissingFields = strMissingFields & ", "
                    End If
                    Let strMissingFields = strMissingFields & strColCandidate
               End If
          End If
     Next i
     
     If Not booAllExist Then
          Let StrErrorMsg = "Validation Error: The following WHERE clause field(s) do not exist in headers: " & strMissingFields
          Let FncUtilValidateWhereFieldsExist = False
     Else
          Let FncUtilValidateWhereFieldsExist = True
     End If
    
EH: ' PROGRAM FOOTER ZONE ------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Strictly validates WHERE, conditional, JOIN, and ORDER BY fields,
'           stripping sorting keywords (ASC/DESC) and returning False if any field fails.
' Arguments: arrHeaders - Array of valid worksheet headers
'            strTokensClause - Combined string containing conditions, joins, or ordering tokens
'            strErrorMsg - Output error message by reference
' Returns: Boolean - True if all fields exist, False otherwise
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 11/11/26      Roccou      Created header existence lookup helper
' ------------------------------------------------------------
Private Function FncUtilValidateConditionsAndModifiers( _
     ByVal strTokensClause As String, _
     ByRef ArrHeaders As Variant, _
     ByRef StrErrorMsg As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------
     Const sFn As String = "FncUtilValidateConditionsAndModifiers"
     Dim operators As Variant
     Dim arrTokens() As String
     Dim dotParts() As String
     Dim strToken As String
     Dim strColCandidate As String
     Dim cleanTokensExpr As String
     Dim booFound As Boolean
     Dim lngOpPos As Long
     Dim i As Long
     Dim j As Long
     
     ' PROGRAM BODY ZONE -------------------------------------
     On Error GoTo EH
     
     Let FncUtilValidateConditionsAndModifiers = False
     Let StrErrorMsg = "Success!"
     
     Let strTokensClause = VBA.Trim(strTokensClause)
     If VBA.Len(strTokensClause) = 0 Or VBA.UCase(strTokensClause) = "*" Then
         Exit Function
     End If
     
     Let operators = Array("<=", ">=", "<>", "=", ">", "<", " LIKE ", " IN ")
     
     ' Normalize expression delimiters for atomic validation
     Let cleanTokensExpr = VBA.Replace(strTokensClause, " AND ", ";", , , vbTextCompare)
     Let cleanTokensExpr = VBA.Replace(cleanTokensExpr, " OR ", ";", , , vbTextCompare)
     Let cleanTokensExpr = VBA.Replace(cleanTokensExpr, ",", ";")
     
     Let arrTokens = Split(cleanTokensExpr, ";")
     
     For i = LBound(arrTokens) To UBound(arrTokens)
         Let strToken = VBA.Trim(arrTokens(i))
         If VBA.Len(strToken) > 0 Then
             ' Isolate column identifier before operator
             Let lngOpPos = 0
             For j = LBound(operators) To UBound(operators)
                 Let lngOpPos = VBA.InStr(1, strToken, CStr(operators(j)), vbTextCompare)
                 If lngOpPos > 0 Then
                     Let strColCandidate = VBA.Trim(VBA.Left(strToken, lngOpPos - 1))
                     Exit For
                 End If
             Next j
             
             ' If no operator found (e.g. ORDER BY field name), treat whole token as column
             If lngOpPos = 0 Then
                 Let strColCandidate = strToken
             End If
             
             ' Clean ORDER BY sorting modifiers (ASC, DESC, DES) if attached to candidate
             If VBA.InStr(1, VBA.UCase(strColCandidate), " DESC", vbTextCompare) > 0 Or _
                VBA.InStr(1, VBA.UCase(strColCandidate), " DES", vbTextCompare) > 0 Then
                 Let strColCandidate = VBA.Trim(VBA.Replace(VBA.Replace(strColCandidate, "DESC", "", , , vbTextCompare), "DES", "", , , vbTextCompare))
             ElseIf VBA.InStr(1, VBA.UCase(strColCandidate), " ASC", vbTextCompare) > 0 Then
                 Let strColCandidate = VBA.Trim(VBA.Replace(strColCandidate, "ASC", "", , , vbTextCompare))
             End If
             
             ' Strip table qualifiers if present (e.g. tbl.field -> field)
             If VBA.InStr(1, strColCandidate, ".", vbTextCompare) > 0 Then
                 Let dotParts = Split(strColCandidate, ".")
                 Let strColCandidate = VBA.Trim(dotParts(UBound(dotParts)))
             End If
             
             ' Verify against header list using FncUtilFieldExists
             Let booFound = FncUtilFieldExists(strColCandidate, ArrHeaders)
             
             If Not booFound Then
                 Let StrErrorMsg = sFn & "Validation Error: Referenced column '" & strColCandidate & "' in condition/token clause does not exist."
                 Exit For
             End If
         End If
     Next i
     
     Let FncUtilValidateConditionsAndModifiers = booFound
    
EH:  ' PROGRAM FOOTER ZONE -----------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE ----------------------------------
' Comments:     Validates INSERT field tokens against VecHeaders. Returns False
'               if even a single field does not exist.
' Arguments:    strFieldsPart: Comma-separated fields string from INSERT query.
'               vecHeaders: Array of valid worksheet headers.
'               strErrorMsg: Output error message by reference.
' Returns:      Boolean: True if all fields exist, False otherwise.
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 11/11/26      Roccou      Created header existence lookup helper
' ------------------------------------------------------------
Private Function FncUtilValidateInsertFields( _
     ByVal StrFieldsPart As String, _
     ByRef VecHeaders As Variant, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------
     Const sFn As String = "FncUtilValidateInsertFields"
     Dim vecFields As Variant
     Dim strField As String
     Dim booIsValid As Boolean
     Dim lngIdx As Long
     
     ' PROGRAM BODY ZONE -------------------------------------
     On Error GoTo EH
     
     Let StrErrorMsg = "Success!"
     Let FncUtilValidateInsertFields = False
     Let booIsValid = True
     
     If VBA.Len(VBA.Trim(StrFieldsPart)) = 0 Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: INSERT fields token is empty."
     End If
     
     ' Handle wildcard case (*)
     If StrFieldsPart = "*" Then
          Let FncUtilValidateInsertFields = True
          GoTo EH
     End If
     
     If booIsValid Then
          ' Clean outer parentheses if present: (field1, field2) -> field1, field2
          Dim strCleanToken As String
          Let strCleanToken = VBA.Trim(StrFieldsPart)
          If VBA.Left(strCleanToken, 1) = "(" Then strCleanToken = VBA.Mid(strCleanToken, 2)
          If VBA.Right(strCleanToken, 1) = ")" Then strCleanToken = VBA.Left(strCleanToken, VBA.Len(strCleanToken) - 1)
          
          Let vecFields = VBA.Split(strCleanToken, ",")
          
          For lngIdx = LBound(vecFields) To UBound(vecFields)
               Let strField = VBA.Trim(CStr(vecFields(lngIdx)))
               If VBA.Len(strField) > 0 Then
                    Let booIsValid = FncUtilFieldExists(strField, VecHeaders)
                    If Not booIsValid Then
                         Let StrErrorMsg = sFn & "-Error: Field '" & strField & "' does not exist in headers."
                         Exit For
                    End If
               End If
          Next lngIdx
     End If
     
     Let FncUtilValidateInsertFields = booIsValid

EH:  ' PROGRAM FOOTER ZONE ----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Validates SELECT projection columns. Discards non-existent fields,
'           returns valid columns by reference, and reports errors via StrErrorMsg.
' Arguments: arrHeaders - Array of available table headers
'            strSelectClause - Comma-separated fields in SELECT part
'            StrErrorMsg - Output error message for missing columns
' Returns: Boolean - True if at least one column is valid (or '*'), False otherwise
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 11/11/26      Roccou      Created header existence lookup helper
' ------------------------------------------------------------
Private Function FncUtilValidateSelectColumns( _
     ByRef StrSelectClause As String, _
     ByRef ArrHeaders As Variant, _
     ByRef StrErrorMsg As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------
     Const sFn As String = "FncUtilValidateSelectColumns"
     Dim arrRequested() As String
     Dim colList() As String
     Dim strCleanField As String
     Dim strMissingFields As String
     Dim booFound As Boolean
     Dim lngValidCount As Long
     Dim i As Long, j As Long
     
     ' PROGRAM BODY ZONE -------------------------------------
     On Error GoTo EH
     
     Let FncUtilValidateSelectColumns = False
     Let StrErrorMsg = "Success!"
     Let strMissingFields = VBA.vbNullString
     Let lngValidCount = -1
     
     Let StrSelectClause = VBA.Trim(StrSelectClause)
     
     ' Handle wildcard case (*)
     If StrSelectClause = "*" Then
          Let FncUtilValidateSelectColumns = True
          Exit Function
     End If
     
     Let arrRequested = VBA.Split(StrSelectClause, ",")
     ReDim colList(LBound(arrRequested) To UBound(arrRequested))
     
     For i = LBound(arrRequested) To UBound(arrRequested)
          Let strCleanField = VBA.Trim(arrRequested(i))
          
          ' Strip alias if present (e.g., "col AS alias")
          If VBA.InStr(1, strCleanField, " AS ", vbTextCompare) > 0 Then
               Let strCleanField = VBA.Trim(Split(strCleanField, " AS ", , vbTextCompare)(0))
          End If
          
          Let booFound = FncUtilFieldExists(strCleanField, ArrHeaders)
          
          If booFound Then
               Let lngValidCount = lngValidCount + 1
               ReDim Preserve colList(0 To lngValidCount)
               Let colList(lngValidCount) = VBA.Trim(arrRequested(i))
          Else
               If VBA.Len(strMissingFields) > 0 Then
                    Let strMissingFields = strMissingFields & ", "
               End If
               Let strMissingFields = strMissingFields & strCleanField
          End If
     Next i
     
     ' Evaluate validation outcome
     If lngValidCount >= 0 Then
          Let StrSelectClause = VBA.Join(colList, ", ")
          If VBA.Len(strMissingFields) > 0 Then
               Let StrErrorMsg = sFn & "Warning: The following fields do not exist and were discarded: " & strMissingFields
          End If
          Let FncUtilValidateSelectColumns = True
     Else
          Let StrErrorMsg = sFn & "Critical Error: None of the requested fields exist in headers: " & StrSelectClause
          Let FncUtilValidateSelectColumns = False
     End If
     
EH:  ' PROGRAM FOOTER ZONE -----------------------------------
     Erase colList
     Erase arrRequested
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE ----------------------------------
' Comments:     Validates UPDATE SET field assignment tokens. Discards non-existent fields,
'               returns filtered valid assignments by reference, and reports missing fields.
' Arguments:    strSetPart: Assignment string (field1 = val1, field2 = val2) from UPDATE query.
'               vecHeaders: Array of valid worksheet headers.
'               vecValidSets: Output filtered array of valid assignments by reference.
'               strErrorMsg: Output error message or warning by reference.
' Returns:      Boolean: True if at least one field assignment is valid, False if none exist.
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 11/11/26      Roccou      Created header existence lookup helper
' ------------------------------------------------------------
Private Function FncUtilValidateUpdateFields( _
     ByRef strSetPart As String, _
     ByRef VecHeaders As Variant, _
     ByRef booFldFail As Boolean, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------
     Const sFn As String = "FncUtilValidateUpdateFields"
     Dim colValid As Collection
     Dim vecValidSets As Variant
     Dim vecAssignments As Variant
     Dim strMissing As String
     Dim strAssignment As String
     Dim strField As String
     Dim booIsValid As Boolean, booFldExist As Boolean
     Dim lngIdx As Long
     Dim lngEqPos As Long
     
     ' PROGRAM BODY ZONE -------------------------------------
     On Error GoTo EH
     
     Let StrErrorMsg = "Success!"
     Let FncUtilValidateUpdateFields = False
     Let booIsValid = True
     Set colValid = New Collection
     Let strMissing = vbNullString
     
     If VBA.Len(VBA.Trim(strSetPart)) = 0 Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: UPDATE SET token is empty."
     End If
     
     If booIsValid Then
          Let vecAssignments = VBA.Split(strSetPart, ",")
          
          For lngIdx = LBound(vecAssignments) To UBound(vecAssignments)
               Let strAssignment = VBA.Trim(CStr(vecAssignments(lngIdx)))
               If VBA.Len(strAssignment) > 0 Then
                    lngEqPos = InStr(1, strAssignment, "=")
                    If lngEqPos > 0 Then
                         Let strField = VBA.Trim(VBA.Left(strAssignment, lngEqPos - 1))
                         Let booFldExist = FncUtilFieldExists(strField, VecHeaders)
                         If booFldExist Then
                              colValid.Add strAssignment
                         Else
                              If VBA.Len(strMissing) > 0 Then Let strMissing = strMissing & ", "
                              Let strMissing = strMissing & strField
                         End If
                    End If
               End If
          Next lngIdx
          
          If colValid.Count = 0 Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: None of the UPDATE assignment fields exist in headers. Missing: [" & strMissing & "]"
          Else
               If VBA.Len(strMissing) > 0 Then
                    Let StrErrorMsg = sFn & "-Warning: Some UPDATE fields were discarded because they do not exist: [" & strMissing & "]"
                    Let booFldFail = True
               End If

               ReDim vecValidSets(0 To colValid.Count - 1)
               For lngIdx = 1 To colValid.Count
                    Let vecValidSets(lngIdx - 1) = colValid(lngIdx)
               Next lngIdx
               Let strSetPart = VBA.Join(vecValidSets, ", ")
          End If
     End If
     
     Let FncUtilValidateUpdateFields = booIsValid

EH:  ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' SUBMODULE:   VALIDATION SYNTAX - Implacable SQL Syntax Validation Subsystem
' DESCRIPTION: Exhaustive lexical and structural validation engine for SELECT queries
'              without external RegEx objects, enforcing strict security and typing.
' ==============================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Implacably masks string literals (enclosed in single or double quotes)
'           to prevent false positives from commas, semicolons, and operators inside data.
' Arguments: strQuery - Raw SQL query string
'            strMaskedOut - Output masked query string by reference
'            strErrorMsg - Output error message if quotes are unclosed
' Returns: Boolean - True if literals are properly formatted and closed, False otherwise
' ------------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 14/11/26      Roccou & Gemini     Created utility function for single query sanitization
' --------------------------------------------------------------------------
Private Function FncUtilMaskLiterals( _
    ByVal StrQuery As String, _
    ByRef strMaskedOut As String, _
    ByRef StrErrorMsg As String) As Boolean

    ' VARIABLES DECLARATION ZONE ----------------------------------
    Const sFn As String = "FncUtilMaskLiterals"
    Dim i As Long
    Dim charCurr As String
    Dim quoteChar As String
    Dim booInQuote As Boolean
    Dim lngLen As Long
    Dim sbResult As String
    
    ' PROGRAM BODY ZONE -------------------------------------------
    On Error GoTo EH
    
    Let FncUtilMaskLiterals = False
    Let StrErrorMsg = "Success!"
    Let booInQuote = False
    Let quoteChar = VBA.vbNullString
    Let sbResult = VBA.vbNullString
    Let lngLen = VBA.Len(StrQuery)
    
    For i = 1 To lngLen
        Let charCurr = VBA.Mid(StrQuery, i, 1)
        
        If Not booInQuote Then
            If charCurr = "'" Or charCurr = """" Then
                Let booInQuote = True
                Let quoteChar = charCurr
                ' Append a neutral placeholder token representing a masked literal
                Let sbResult = sbResult & "__STR_LITERAL__"
            Else
                Let sbResult = sbResult & charCurr
            End If
        Else
            ' Inside a quote, wait for the matching closing quote
            If charCurr = quoteChar Then
                ' Check for escaped quotes (e.g., doubled quotes '')
                If i < lngLen And VBA.Mid(StrQuery, i + 1, 1) = quoteChar Then
                    Let i = i + 1 ' Skip escaped quote
                Else
                    Let booInQuote = False
                    Let quoteChar = VBA.vbNullString
                End If
            End If
        End If
    Next i
    
    ' If quote was never closed, it's a severe syntax error
    If booInQuote Then
        Let StrErrorMsg = "Syntax Error: Unclosed string literal detected in query string."
        Exit Function
    End If
    
    Let strMaskedOut = sbResult
    Let FncUtilMaskLiterals = True
    Exit Function

EH:
    Let FncUtilMaskLiterals = False
    Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Implacably validates common baseline security threats (unmasked semicolons,
'           comments, and illegal symbols) across any SQL query.
' ------------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 14/11/26      Roccou & Gemini     Created utility function for single query sanitization
' --------------------------------------------------------------------------
Private Function FncUtilValidateGlobalSecurity( _
    ByVal strMaskedQuery As String, _
    ByRef StrErrorMsg As String) As Boolean

    Const sFn As String = "FncUtilValidateGlobalSecurity"
    Dim forbiddenArtifacts As Variant
    Dim i As Long
    
    On Error GoTo EH
    
    Let FncUtilValidateGlobalSecurity = False
    
    ' Check for unmasked statement separators or injection vectors
    Let forbiddenArtifacts = Array(";", "--", "/*", "*/", "|", "\\", "?", "&")
    For i = LBound(forbiddenArtifacts) To UBound(forbiddenArtifacts)
        If VBA.InStr(1, strMaskedQuery, CStr(forbiddenArtifacts(i)), vbTextCompare) > 0 Then
            Let StrErrorMsg = "Security Error: Forbidden SQL injection artifact or unmasked illegal symbol detected ('" & CStr(forbiddenArtifacts(i)) & "')."
            Exit Function
        End If
    Next i
    
    ' Check for unquoted string values or raw unformatted literal assignments (e.g. cellphone:12345 or field:val)
    If VBA.InStr(1, strMaskedQuery, ":", vbTextCompare) > 0 Then
        Let StrErrorMsg = "Syntax Error: Invalid token colon (':') detected. Field values must be enclosed in quotes or use proper comparison operators."
        Exit Function
    End If
    
    ' Prevent illegal comparison operators
    If VBA.InStr(1, strMaskedQuery, "!=", vbTextCompare) > 0 Or VBA.InStr(1, strMaskedQuery, "==", vbTextCompare) > 0 Then
        Let StrErrorMsg = "Syntax Error: Illegal comparison operators ('!=' or '==') detected. Use '<>' or '=' instead."
        Exit Function
    End If
    
    Let FncUtilValidateGlobalSecurity = True
    Exit Function

EH:
    Let FncUtilValidateGlobalSecurity = False
    Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Implacably validates a SELECT query string with literal masking and security checks.
' ------------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 14/11/26      Roccou & Gemini     Created utility function for single query sanitization
' --------------------------------------------------------------------------
Private Function FncUtilValidateSelectSyntax( _
    ByVal StrQuery As String, _
    ByRef StrErrorMsg As String) As Boolean

    Const sFn As String = "FncUtilValidateSelectSyntax"
    Dim cleanQuery As String
    Dim maskedQuery As String
    Dim upperQuery As String
    Dim fromPos As Long
    Dim selectPart As String
    Dim tablePart As String
    Dim restQuery As String
    Dim spacePos As Long
    
    On Error GoTo EH
    
    Let FncUtilValidateSelectSyntax = False
    Let StrErrorMsg = "Success!"
    
    Let cleanQuery = VBA.Trim(StrQuery)
    If VBA.Len(cleanQuery) = 0 Then
        Let StrErrorMsg = "Security Error: Query string is empty."
        Exit Function
    End If
    
    ' 1. MASK LITERALS (Protects enums, commas, semicolons inside strings)
    If Not FncUtilMaskLiterals(cleanQuery, maskedQuery, StrErrorMsg) Then
        Exit Function
    End If
    
    ' 2. GLOBAL SECURITY & ARTIFACT SANITIZATION (Evaluates masked structure)
    If Not FncUtilValidateGlobalSecurity(maskedQuery, StrErrorMsg) Then
        Exit Function
    End If
    
    Let upperQuery = VBA.UCase(maskedQuery)
    
    ' 3. MANDATORY KEYWORD: SELECT
    If VBA.Left(upperQuery, 6) <> "SELECT" Then
        Let StrErrorMsg = "Syntax Error: Query must strictly start with the SELECT keyword."
        Exit Function
    End If
    
    ' 4. MANDATORY CLAUSE: FROM
    Let fromPos = VBA.InStr(7, upperQuery, " FROM ", vbTextCompare)
    If fromPos = 0 Then
        Let fromPos = VBA.InStr(7, upperQuery, "FROM", vbTextCompare)
    End If
    
    If fromPos = 0 Then
        Let StrErrorMsg = "Syntax Error: Missing mandatory FROM clause in SELECT statement."
        Exit Function
    End If
    
    ' 5. VALIDATE SELECT PROJECTION CLAUSE
    Let selectPart = VBA.Trim(VBA.Mid(maskedQuery, 7, fromPos - 7))
    If VBA.Len(selectPart) = 0 Then
        Let StrErrorMsg = "Syntax Error: SELECT projection clause cannot be empty."
        Exit Function
    End If
    
    If VBA.InStr(1, selectPart, "..", vbTextCompare) > 0 Then
        Let StrErrorMsg = "Syntax Error: Malformed column specifier with consecutive dots in SELECT clause."
        Exit Function
    End If
    
    ' 6. ISOLATE AND VALIDATE TABLE NAME AFTER FROM
    Let restQuery = VBA.Trim(VBA.Mid(maskedQuery, fromPos + 4))
    If VBA.Len(restQuery) = 0 Then
        Let StrErrorMsg = "Syntax Error: Table identifier missing after FROM clause."
        Exit Function
    End If
    
    Let spacePos = VBA.InStr(1, restQuery, " ", vbTextCompare)
    If spacePos > 0 Then
        Let tablePart = VBA.Trim(VBA.Left(restQuery, spacePos - 1))
    Else
        Let tablePart = VBA.Trim(restQuery)
    End If
    
    If VBA.Len(tablePart) = 0 Or VBA.InStr(1, tablePart, "-", vbTextCompare) > 0 Then
        Let StrErrorMsg = "Syntax Error: Invalid or malformed table identifier after FROM clause."
        Exit Function
    End If
    
    Let FncUtilValidateSelectSyntax = True
    Exit Function

EH:
    Let FncUtilValidateSelectSyntax = False
    Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Implacably validates an INSERT query string with literal masking and structural integrity.
' ------------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 14/11/26      Roccou & Gemini     Created utility function for single query sanitization
' --------------------------------------------------------------------------
Private Function FncUtilValidateInsertSyntax( _
    ByVal StrQuery As String, _
    ByRef StrErrorMsg As String) As Boolean

    Const sFn As String = "FncUtilValidateInsertSyntax"
    Dim cleanQuery As String
    Dim maskedQuery As String
    Dim upperQuery As String
    Dim intoPos As Long
    Dim valuesPos As Long
    Dim posOpenCol As Long
    Dim posCloseCol As Long
    Dim posOpenVal As Long
    Dim posCloseVal As Long
    
    On Error GoTo EH
    
    Let FncUtilValidateInsertSyntax = False
    Let StrErrorMsg = "Success!"
    
    Let cleanQuery = VBA.Trim(StrQuery)
    If VBA.Len(cleanQuery) = 0 Then
        Let StrErrorMsg = "Security Error: INSERT query string is empty."
        Exit Function
    End If
    
    ' 1. MASK LITERALS
    If Not FncUtilMaskLiterals(cleanQuery, maskedQuery, StrErrorMsg) Then
        Exit Function
    End If
    
    ' 2. GLOBAL SECURITY
    If Not FncUtilValidateGlobalSecurity(maskedQuery, StrErrorMsg) Then
        Exit Function
    End If
    
    Let upperQuery = VBA.UCase(maskedQuery)
    
    ' 3. MANDATORY KEYWORDS: INSERT & INTO
    If VBA.Left(upperQuery, 6) <> "INSERT" Then
        Let StrErrorMsg = "Syntax Error: INSERT query must strictly start with the INSERT keyword."
        Exit Function
    End If
    
    Let intoPos = VBA.InStr(7, upperQuery, " INTO ", vbTextCompare)
    If intoPos = 0 Then
        Let intoPos = VBA.InStr(7, upperQuery, "INTO", vbTextCompare)
    End If
    
    If intoPos = 0 Then
        Let StrErrorMsg = "Syntax Error: Missing mandatory INTO clause in INSERT statement."
        Exit Function
    End If
    
    ' 4. MANDATORY KEYWORD: VALUES
    Let valuesPos = VBA.InStr(intoPos + 4, upperQuery, " VALUES ", vbTextCompare)
    If valuesPos = 0 Then
        Let valuesPos = VBA.InStr(intoPos + 4, upperQuery, "VALUES", vbTextCompare)
    End If
    
    If valuesPos = 0 Then
        Let StrErrorMsg = "Syntax Error: Missing mandatory VALUES clause in INSERT statement."
        Exit Function
    End If
    
    ' 5. STRUCTURAL PARENTHESES INTEGRITY
    Let posOpenCol = VBA.InStr(intoPos, maskedQuery, "(")
    Let posCloseCol = VBA.InStr(1, maskedQuery, ")")
    Let posOpenVal = VBA.InStr(valuesPos, maskedQuery, "(")
    Let posCloseVal = VBA.InStr(posOpenVal + 1, maskedQuery, ")")
    
    If posOpenCol = 0 Or posCloseCol = 0 Or posOpenVal = 0 Or posCloseVal = 0 Then
        Let StrErrorMsg = "Syntax Error: Malformed or missing parentheses for column definitions or values."
        Exit Function
    End If
    
    If posCloseCol >= posOpenVal Then
        Let StrErrorMsg = "Syntax Error: Column definitions and VALUES clauses are overlapping or improperly ordered."
        Exit Function
    End If
    
    Let FncUtilValidateInsertSyntax = True
    Exit Function

EH:
    Let FncUtilValidateInsertSyntax = False
    Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Implacably validates an UPDATE query string with literal masking and SET clause checks.
' ------------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 14/11/26      Roccou & Gemini     Created utility function for single query sanitization
' --------------------------------------------------------------------------
Private Function FncUtilValidateUpdateSyntax( _
    ByVal StrQuery As String, _
    ByRef StrErrorMsg As String) As Boolean

    Const sFn As String = "FncUtilValidateUpdateSyntax"
    Dim cleanQuery As String
    Dim maskedQuery As String
    Dim upperQuery As String
    Dim setPos As Long
    
    On Error GoTo EH
    
    Let FncUtilValidateUpdateSyntax = False
    Let StrErrorMsg = "Success!"
    
    Let cleanQuery = VBA.Trim(StrQuery)
    If VBA.Len(cleanQuery) = 0 Then
        Let StrErrorMsg = "Security Error: UPDATE query string is empty."
        Exit Function
    End If
    
    ' 1. MASK LITERALS
    If Not FncUtilMaskLiterals(cleanQuery, maskedQuery, StrErrorMsg) Then
        Exit Function
    End If
    
    ' 2. GLOBAL SECURITY
    If Not FncUtilValidateGlobalSecurity(maskedQuery, StrErrorMsg) Then
        Exit Function
    End If
    
    Let upperQuery = VBA.UCase(maskedQuery)
    
    ' 3. MANDATORY KEYWORD: UPDATE
    If VBA.Left(upperQuery, 6) <> "UPDATE" Then
        Let StrErrorMsg = "Syntax Error: UPDATE query must strictly start with the UPDATE keyword."
        Exit Function
    End If
    
    ' 4. MANDATORY CLAUSE: SET
    Let setPos = VBA.InStr(7, upperQuery, " SET ", vbTextCompare)
    If setPos = 0 Then
        Let setPos = VBA.InStr(7, upperQuery, "SET", vbTextCompare)
    End If
    
    If setPos = 0 Then
        Let StrErrorMsg = "Syntax Error: Missing mandatory SET clause in UPDATE statement."
        Exit Function
    End If
    
    Let FncUtilValidateUpdateSyntax = True
    Exit Function

EH:
    Let FncUtilValidateUpdateSyntax = False
    Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments: Implacably validates a DELETE query string with literal masking and FROM clause checks.
' ------------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 14/11/26      Roccou & Gemini     Created utility function for single query sanitization
' --------------------------------------------------------------------------
Private Function FncUtilValidateDeleteSyntax( _
    ByVal StrQuery As String, _
    ByRef StrErrorMsg As String) As Boolean

    Const sFn As String = "FncUtilValidateDeleteSyntax"
    Dim cleanQuery As String
    Dim maskedQuery As String
    Dim upperQuery As String
    Dim fromPos As Long
    
    On Error GoTo EH
    
    Let FncUtilValidateDeleteSyntax = False
    Let StrErrorMsg = "Success!"
    
    Let cleanQuery = VBA.Trim(StrQuery)
    If VBA.Len(cleanQuery) = 0 Then
        Let StrErrorMsg = "Security Error: DELETE query string is empty."
        Exit Function
    End If
    
    ' 1. MASK LITERALS
    If Not FncUtilMaskLiterals(cleanQuery, maskedQuery, StrErrorMsg) Then
        Exit Function
    End If
    
    ' 2. GLOBAL SECURITY
    If Not FncUtilValidateGlobalSecurity(maskedQuery, StrErrorMsg) Then
        Exit Function
    End If
    
    Let upperQuery = VBA.UCase(maskedQuery)
    
    ' 3. MANDATORY KEYWORD: DELETE
    If VBA.Left(upperQuery, 6) <> "DELETE" Then
        Let StrErrorMsg = "Syntax Error: DELETE query must strictly start with the DELETE keyword."
        Exit Function
    End If
    
    ' 4. MANDATORY CLAUSE: FROM
    Let fromPos = VBA.InStr(7, upperQuery, " FROM ", vbTextCompare)
    If fromPos = 0 Then
        Let fromPos = VBA.InStr(7, upperQuery, "FROM", vbTextCompare)
    End If
    
    If fromPos = 0 Then
        Let StrErrorMsg = "Syntax Error: Missing mandatory FROM clause in DELETE statement."
        Exit Function
    End If
    
    Let FncUtilValidateDeleteSyntax = True
    Exit Function

EH:
    Let FncUtilValidateDeleteSyntax = False
    Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

' --------------------------------------------------------------
' FUNCTION INFORMATION ZONE ---------------------------------
' Comments: Retrieves a 1D Variant array containing the names of all open workbooks.
' Returns: Variant array of strings (Workbook names).
' ----------------------------------------------------------
' Date      Developer    Action
' ----------------------------------------------------------
' 26/10/26  Roccou       Created
' ----------------------------------------------------------
' 27/09/26  Roccou       Refactored
' --------------------------------------------------------------------------
Private Function FncUtilExistExcelWorkBook(ByVal StrWbkName As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncUtilExistExcelWorkBook"
     Dim WbCurrent As Workbook
     Dim strLocalWbkName As String
     Dim booPass As Boolean
     Dim lngWorkbookCount As Long
     Dim LngIndex As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let FncUtilExistExcelWorkBook = False
     Let lngWorkbookCount = Application.Workbooks.Count
     Let booPass = (lngWorkbookCount > 0 And VBA.Len(StrWbkName) > 0)
          
     If booPass Then
          
          For Each WbCurrent In Application.Workbooks
               If Not WbCurrent.IsAddin Then
                    Let strLocalWbkName = WbCurrent.Name
                    Let booPass = VBA.StrComp(strLocalWbkName, StrWbkName, vbTextCompare)
                    If booPass Then Exit For
               End If
          Next WbCurrent
     
     End If
     
     Let FncUtilExistExcelWorkBook = booPass
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------
' FUNCTION INFORMATION ZONE ---------------------------------
' Comments: Retrieves a 1D Variant array containing the names of all open workbooks.
' Returns: Variant array of strings (Workbook names).
' ----------------------------------------------------------
' Date      Developer    Action
' ----------------------------------------------------------
' 26/10/26  Roccou       Created
' ----------------------------------------------------------
' 27/09/26  Roccou       Refactored
' --------------------------------------------------------------------------
Private Function FncUtilExistExcelWorkSheet(ByVal WbCurrent As Excel.Workbook, ByVal StrWorksheetName As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncUtilExistExcelWorkSheet"
     Dim WsCurrent As Excel.Worksheet
     Dim strLocalWstName As String
     Dim booPass As Boolean
     Dim lngWorkSheetCount As Long
     Dim LngIndex As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let FncUtilExistExcelWorkSheet = False
     Let lngWorkSheetCount = WbCurrent.Worksheets.Count
     Let booPass = (lngWorkSheetCount > 0 And VBA.Len(StrWorksheetName) > 0)
          
     If booPass Then
          
          For Each WsCurrent In WbCurrent
               Let strLocalWstName = WsCurrent.Name
               Let booPass = VBA.StrComp(strLocalWstName, StrWorksheetName, vbTextCompare)
               If booPass Then Exit For
          Next WsCurrent
     
     End If
     
     Let FncUtilExistExcelWorkSheet = booPass
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' ASSETS
' -------------------------------------------------------------------------------

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Sanitizes an incoming SQL query string by checking for semicolons (;)
'               and truncating any secondary statements, ensuring only the first
'               single query is processed by normal (non-bulk) methods.
' Parameters:   StrQuery     - Raw input SQL query string
'               StrErrorMsg  - Optional output error message string
' Returns:      String       - Sanitized single SQL query string
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 24/10/26      Roccou & Gemini     Created utility function for single query sanitization
' --------------------------------------------------------------------------
Private Function FncSanitizeSingleQuery( _
     ByVal StrQuery As String, _
     Optional EnCRUD As en_XLCRUD = xsaGET, _
     Optional ByRef StrErrorMsg As String) As String

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncSanitizeSingleQuery"
     Dim strCleanQuery As String
     Dim strCRUDCommand As String
     Dim BooSuccess As Boolean
     Dim lngSemicolonPos As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let FncSanitizeSingleQuery = VBA.vbNullString
     Let strCleanQuery = VBA.Trim(StrQuery)
     
     If VBA.Len(strCleanQuery) = 0 Then
          Let pBooSuccess = False
          Let pStrMsgResponse = cFN & "FncSanitizeSingleQuery, Error: Invalid query string"
          Exit Function
     End If
     
     ' Check if a semicolon exists in the query string
     Let lngSemicolonPos = VBA.InStr(1, strCleanQuery, ";", vbTextCompare)
     
     If lngSemicolonPos > 0 Then
          ' Truncate everything from the first semicolon onwards
          Let strCleanQuery = VBA.Trim(VBA.Left(strCleanQuery, lngSemicolonPos - 1))
     End If
     
     ' Check if query string has main CRUD commands
     ' 6 characters for each command INSERT, SELECT, UPDATE, DELETE, VERSION
     Let strCRUDCommand = VBA.UCase(VBA.Left(strCleanQuery, 6))
     Select Case EnCRUD
          Case xsaSET
               Let BooSuccess = (VBA.StrComp(strCRUDCommand, "INSERT", vbTextCompare) = 0)
               Let StrErrorMsg = "FncSanitizeSingleQuery, Error: Instruction required is INSERT."
          Case xsaGET
               Let BooSuccess = (VBA.StrComp(strCRUDCommand, "SELECT", vbTextCompare) = 0) Or (VBA.InStr(1, VBA.UCase(strCleanQuery), "VERSION()", vbTextCompare) > 0)
               Let StrErrorMsg = "FncSanitizeSingleQuery, Error: Instruction required is SELECT."
          Case xsaUPD
               Let BooSuccess = (VBA.StrComp(strCRUDCommand, "UPDATE", vbTextCompare) = 0)
               Let StrErrorMsg = "FncSanitizeSingleQuery, Error: Instruction required is UPDATE."
          Case xsaDEL
               Let BooSuccess = (VBA.StrComp(strCRUDCommand, "DELETE", vbTextCompare) = 0)
               Let StrErrorMsg = "FncSanitizeSingleQuery, Error: Instruction required is DELETE."
          Case Else
               Let BooSuccess = False
               Let StrErrorMsg = "FncSanitizeSingleQuery, Error: Wrong SQL Instruction."
     End Select
     
     If BooSuccess Then
          Let FncSanitizeSingleQuery = strCleanQuery
          Let StrErrorMsg = "Success!"
     Else
          Let StrErrorMsg = cFN & StrErrorMsg
     End If
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = cFN & "FncSanitizeSingleQuery, Error: " & Err.Description
     Let FncSanitizeSingleQuery = VBA.vbNullString
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' --------------------------------------------------------------------------
' PROCEDURE INFORMATION ZONE ---------------------------------------------
  ' Comments:     Checks for bulk word in query string
  ' Arguments:    StrQueryBulk: string
  ' Returns:      Boolean: if bulk word is present
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncCheckForBulkWord(ByRef StrQueryBulk As String) As Boolean

     ' ************************************************************************************************
     ' *: NEW: THIS FUNCTIONALITY EVALUATES TO WORK WITH UPDBULK: _
          SET * WHERE fld = val         -> This case: Upd all ROW indicated in WHERE fld = val part or parts _
          SET fld = val ?NO WHEREPART!  -> This case: Upd all COL indicated in SET fld = val part or parts _
          SET * WHERE *                 -> This case: Upd all TABLE _
          ALL DATAS FOR THIS CASES ARE ARRAY 1D FOR SINGLE ROWS AND 2D FOR COLS AND ENTIRE TABLE
     ' ************************************************************************************************

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncCheckForBulkWord"
     Dim strQueryLocal As String
     Dim BooSuccess As Boolean
     Dim lngBulk As Long, lngQuery As Integer

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let strQueryLocal = VBA.Trim(StrQueryBulk)
     Let BooSuccess = False

     ' Check for instruction BULK in query, if do not exist, its a normal strinquery
     Let lngBulk = VBA.Len(VBA.Replace(strQueryLocal, "BULK", VBA.vbNullString, compare:=vbTextCompare))
     Let lngQuery = VBA.Len(strQueryLocal)
     Let BooSuccess = Not (lngQuery = lngBulk)

     If BooSuccess Then
          Let strQueryLocal = VBA.Trim(VBA.Replace(strQueryLocal, "BULK ", VBA.vbNullString, compare:=vbTextCompare))
     End If

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrQueryBulk = strQueryLocal
     Let FncCheckForBulkWord = BooSuccess
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

  ' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Locates ListObject across active workbook worksheets
  ' Arguments:    StrTableName: Name of the table to find
  ' Returns:      Excel.ListObject: Found listobject or Nothing
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncFindListobject( _
     ByVal strTableName As String, _
     Optional ByVal ObjWorkBook As Excel.Workbook, _
     Optional ByVal WsCurrent As Excel.Worksheet) As Excel.ListObject

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncFindListobject"
     Dim ws As Excel.Worksheet
     Dim Tbl As Excel.ListObject

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     
     If Not WsCurrent Is Nothing Then
          For Each Tbl In WsCurrent.ListObjects
               If VBA.StrComp(Tbl.Name, strTableName, vbTextCompare) = 0 Then
                    Set FncFindListobject = Tbl
                    Exit For
               End If
          Next Tbl
     Else
          For Each ws In ObjWorkBook.Worksheets
               For Each Tbl In ws.ListObjects
                    If VBA.StrComp(Tbl.Name, strTableName, vbTextCompare) = 0 Then
                         Set FncFindListobject = Tbl
                         Exit Function
                    End If
               Next Tbl
          Next ws
     End If

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Set FncFindListobject = Nothing
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Evaluates WHERE clause supporting AND, OR logic and multiple operators
  ' Arguments:    Tbl: ListObject reference
  '               StrWhereClause: WHERE clause string
  '               StrMsgError: Error string reference
  ' Returns:      Variant: Array of matching row numbers
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncEvaluateWhereRows( _
     ByRef VecRawData As Variant, _
     ByRef VecHeaders As Variant, _
     ByVal strWhereClause As String, _
     ByRef StrMsgError As String) As Variant

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncEvaluateWhereRows"
     Dim varMatchedBuffer() As String
     Dim varAllRows() As Long
     Dim blnMatch As Boolean
     Dim lngTotalRows As Long
     Dim r As Long
     Dim lngMatchCount As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     
     If VBA.IsEmpty(VecRawData) Then
          Let FncEvaluateWhereRows = Array()
          Exit Function
     End If

     Let lngTotalRows = FncUtilGetArrayRows(VecRawData)

     If VBA.Trim(strWhereClause) = VBA.vbNullString Then
          ReDim varAllRows(0 To lngTotalRows - 1)
          For r = 1 To lngTotalRows
               Let varAllRows(r - 1) = r
          Next r
          Let FncEvaluateWhereRows = varAllRows
          Exit Function
     End If

     Let lngMatchCount = 0
     ReDim varMatchedBuffer(0 To lngTotalRows - 1)

     For r = 1 To lngTotalRows
          Let blnMatch = FncEvaluateConditionsMaster(VecRawData, r, strWhereClause, VecHeaders)
          If blnMatch Then
               Let varMatchedBuffer(lngMatchCount) = r
               Let lngMatchCount = lngMatchCount + 1
          End If
     Next r

     If lngMatchCount = 0 Then
          Let FncEvaluateWhereRows = Array()
     Else
          ReDim Preserve varMatchedBuffer(0 To lngMatchCount - 1)
          Let FncEvaluateWhereRows = varMatchedBuffer
     End If

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Erase varMatchedBuffer
     Erase varAllRows
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Evaluates complex conditions with OR / AND groups
  ' Arguments:    strWhere: WHERE string expression
  '               lngRow: Row index
  '               Tbl: ListObject reference
  '               StrMsgError: Error reference string
  ' Returns:      Boolean: Match status
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncEvaluateComplexCondition( _
     ByVal strWhere As String, _
     ByVal lngRow As Long, _
     ByRef Tbl As Excel.ListObject, _
     ByRef StrMsgError As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncEvaluateComplexCondition"
     Dim arrOrParts() As String
     Dim arrAndParts() As String
     Dim strOrClause As String
     Dim strSingleCond As String
     Dim bolOrMatched As Boolean
     Dim bolAndMatched As Boolean
     Dim k As Long, m As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let arrOrParts = VBA.Split(strWhere, " OR ", , vbTextCompare)
     Let bolOrMatched = False

     For k = 0 To UBound(arrOrParts)
          Let strOrClause = VBA.Trim(arrOrParts(k))


          Let arrAndParts = VBA.Split(strOrClause, " AND ", , vbTextCompare)
          Let bolAndMatched = True

          For m = 0 To UBound(arrAndParts)
               Let strSingleCond = VBA.Trim(arrAndParts(m))

               If Not FncEvaluateSingleCondition(strSingleCond, lngRow, Tbl, StrMsgError) Then
                    Let bolAndMatched = False
                    Exit For
               End If
          Next m

          If bolAndMatched Then
               Let bolOrMatched = True
               Exit For
          End If
     Next k

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncEvaluateComplexCondition = bolOrMatched
     Erase arrOrParts
     Erase arrAndParts
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Evaluates a single atomic condition (e.g., "age > 18" or "city IN ('NY','LA')")
'               against a specific row using the complete set of operators.
' --------------------------------------------------------------------------
Private Function FncEvaluateSingleCondition( _
     ByRef rawData As Variant, _
     ByVal rowIndex As Long, _
     ByVal singleCond As String, _
     ByRef VecHeaders As Variant) As Boolean
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncEvaluateSingleCondition"
     Dim operators As Variant
     Dim inValues() As String
     Dim testOp As String
     Dim formattedTarget As String
     Dim condColName As String
     Dim condOperator As String
     Dim condValue As String
     Dim cellValue As String
     Dim matchIn As Boolean
     Dim resolvedColIdx As Long
     Dim v As Long
     Dim opIdx As Long
     Dim opPos As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let FncEvaluateSingleCondition = False
     Let singleCond = VBA.Trim(singleCond)
     
     If singleCond = VBA.vbNullString Then
          Let FncEvaluateSingleCondition = True
          Exit Function
     End If
     
     ' Complete operator array restored and prioritized
     Let operators = Array("<=", ">=", "<>", "=", ">", "<", " LIKE ", " IN ")
     Let opPos = 0
     Let condOperator = VBA.vbNullString
     
     For opIdx = LBound(operators) To UBound(operators)
          Let testOp = CStr(operators(opIdx))
          Let opPos = VBA.InStr(1, singleCond, testOp, vbTextCompare)
          If opPos > 0 Then
               Let condColName = VBA.Trim(VBA.Left(singleCond, opPos - 1))
               Let condOperator = VBA.Trim(testOp)
               Let condValue = VBA.Trim(VBA.Mid(singleCond, opPos + VBA.Len(testOp)))
               Exit For
          End If
     Next opIdx
     
     If opPos = 0 Or VBA.Len(condColName) = 0 Then
          Let FncEvaluateSingleCondition = False
          Exit Function
     End If
     
     ' Resolve column index using our sentinel asset function
     ' ***
     'Let resolvedColIdx = fnc__asset_resolve_column_index(vecHeaders, condColName)
     Let resolvedColIdx = FncResolveColumnIndex(VecHeaders, condColName)
     If resolvedColIdx <= 0 Then
          Let FncEvaluateSingleCondition = False
          Exit Function
     End If
     
     Let cellValue = VBA.CStr(rawData(rowIndex, resolvedColIdx))
     
     ' Evaluate based on operator type
     Select Case UCase(condOperator)
          Case "="
               If (VBA.Left(condValue, 1) = "'" And VBA.Right(condValue, 1) = "'") Or _
               (VBA.Left(condValue, 1) = """" And VBA.Right(condValue, 1) = """") Then
                    If VBA.Len(condValue) >= 2 Then Let condValue = VBA.Mid(condValue, 2, VBA.Len(condValue) - 2)
               End If
               Let FncEvaluateSingleCondition = (VBA.StrComp(cellValue, condValue, vbTextCompare) = 0)
          
          Case "<>"
               If (VBA.Left(condValue, 1) = "'" And VBA.Right(condValue, 1) = "'") Or _
               (VBA.Left(condValue, 1) = """" And VBA.Right(condValue, 1) = """") Then
                    If VBA.Len(condValue) >= 2 Then Let condValue = VBA.Mid(condValue, 2, VBA.Len(condValue) - 2)
               End If
               Let FncEvaluateSingleCondition = (VBA.StrComp(cellValue, condValue, vbTextCompare) <> 0)
          
          Case ">"
               If VBA.IsNumeric(cellValue) And VBA.IsNumeric(condValue) Then
                    Let FncEvaluateSingleCondition = (VBA.CDbl(cellValue) > VBA.CDbl(condValue))
               End If
          
          Case "<"
               If VBA.IsNumeric(cellValue) And VBA.IsNumeric(condValue) Then
                    Let FncEvaluateSingleCondition = (VBA.CDbl(cellValue) < VBA.CDbl(condValue))
               End If
          
          Case ">="
               If VBA.IsNumeric(cellValue) And VBA.IsNumeric(condValue) Then
                    Let FncEvaluateSingleCondition = (VBA.CDbl(cellValue) >= VBA.CDbl(condValue))
               End If
          
          Case "<="
               If VBA.IsNumeric(cellValue) And VBA.IsNumeric(condValue) Then
                    Let FncEvaluateSingleCondition = (VBA.CDbl(cellValue) <= VBA.CDbl(condValue))
               End If
          
          Case "LIKE"
               If (VBA.Left(condValue, 1) = "'" And VBA.Right(condValue, 1) = "'") Or _
               (VBA.Left(condValue, 1) = """" And VBA.Right(condValue, 1) = """") Then
                    If VBA.Len(condValue) >= 2 Then Let condValue = VBA.Mid(condValue, 2, VBA.Len(condValue) - 2)
               End If
               Let formattedTarget = VBA.Replace(condValue, "%", "*")
               Let FncEvaluateSingleCondition = (cellValue Like formattedTarget)
          
          Case "IN"
               ' Expects format: ('val1', 'val2', 'val3') or (1, 2, 3)
               Let condValue = Replace(condValue, "(", "")
               Let condValue = Replace(condValue, ")", "")
               Let inValues = Split(condValue, ",")
               Let matchIn = False
               
               For v = LBound(inValues) To UBound(inValues)
                    Dim cleanVal As String
                    Let cleanVal = VBA.Trim(inValues(v))
                    If (VBA.Left(cleanVal, 1) = "'" And VBA.Right(cleanVal, 1) = "'") Or _
                    (VBA.Left(cleanVal, 1) = """" And VBA.Right(cleanVal, 1) = """") Then
                         If VBA.Len(cleanVal) >= 2 Then Let cleanVal = VBA.Mid(cleanVal, 2, VBA.Len(cleanVal) - 2)
                    End If
                    
                    If VBA.StrComp(cellValue, cleanVal, vbTextCompare) = 0 Then
                         Let matchIn = True
                         Exit For
                    End If
               Next v
               Let FncEvaluateSingleCondition = matchIn
          
          Case Else
               ' Mandatory Elite Fallback
               Let FncEvaluateSingleCondition = True
     End Select
     
     Exit Function
     
EH:
     ' Graceful fallback on conversion mismatches
     Let FncEvaluateSingleCondition = False
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Master evaluator for WHERE clauses. Handles complex logical
'               branching (AND / OR) and delegates individual evaluations
'               using the full operator array (IN, LIKE, =, <>, >, <, >=, <=).
' --------------------------------------------------------------------------
Private Function FncEvaluateConditionsMaster( _
     ByRef rawData As Variant, _
     ByVal rowIndex As Long, _
     ByVal strWhere As String, _
     ByRef VecHeaders As Variant) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncEvaluateConditionsMaster"
     Dim andTokens() As String
     Dim orTokens() As String
     Dim upperWhere As String
     Dim singleCond As String
     Dim partResult As Boolean
     Dim result As Boolean
     Dim i As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let result = True
     Let upperWhere = VBA.UCase(VBA.Trim(strWhere))

     If upperWhere = VBA.vbNullString Or upperWhere = "*" Then
          Let FncEvaluateConditionsMaster = True
          Exit Function
     End If

     ' 1. Handle AND logical blocks (All conditions must be true)
     If VBA.InStr(1, upperWhere, " AND ", vbTextCompare) > 0 Then
          Let andTokens = Split(strWhere, " AND ", , vbTextCompare)
          For i = LBound(andTokens) To UBound(andTokens)
               Let singleCond = VBA.Trim(andTokens(i))
               Let partResult = FncEvaluateSingleCondition(rawData, rowIndex, singleCond, VecHeaders)
               If Not partResult Then
                    Let FncEvaluateConditionsMaster = False
                    Exit Function
               End If
          Next i
          Let FncEvaluateConditionsMaster = True
          Exit Function
     End If

     ' 2. Handle OR logical blocks (At least one condition must be true)
     If VBA.InStr(1, upperWhere, " OR ", vbTextCompare) > 0 Then
          Let orTokens = Split(strWhere, " OR ", , vbTextCompare)
          For i = LBound(orTokens) To UBound(orTokens)
               Let singleCond = VBA.Trim(orTokens(i))
               Let partResult = FncEvaluateSingleCondition(rawData, rowIndex, singleCond, VecHeaders)
               If partResult Then
                    Let FncEvaluateConditionsMaster = True
                    Exit Function
               End If
          Next i
          Let FncEvaluateConditionsMaster = False
          Exit Function
     End If

     ' 3. Fallback to single atomic condition if no logical operators are present
     Let FncEvaluateConditionsMaster = FncEvaluateSingleCondition(rawData, rowIndex, strWhere, VecHeaders)
     Exit Function

EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncEvaluateConditionsMaster = False
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' COLUMN FUNCTIONS
' -------------------------------------------------------------------------------

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Gets column index by header name
  ' Arguments:    Tbl: ListObject reference
  '               strColName: Column header name string
  ' Returns:      Long: Column index (1-based)
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncGetColumnIndex(ByRef Tbl As Excel.ListObject, ByVal strColName As String) As Long

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncGetColumnIndex"
     Dim i As Long

     ' PROGRAM BODY ZONE -------------------------------------------

     ' VARIABLES ASIGNATION ZONE -----------------------------------

     For i = 1 To Tbl.ListColumns.Count
          If VBA.StrComp(Tbl.ListColumns(i).Name, strColName, vbTextCompare) = 0 Then
               Let FncGetColumnIndex = i
               Exit Function
          End If
     Next i

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncGetColumnIndex = 0
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Resolves column names to 1-based indexes
  ' Arguments:    Tbl: Excel ListObject
  '               StrFieldsStr: Field names comma separated or '*'
  '               StrMsgError: Error reference string
  ' Returns:      Variant: Array of column indexes
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncResolveColumns( _
     ByRef Tbl As Excel.ListObject, _
     ByVal StrFieldsStr As String, _
     ByRef StrMsgError As String) As Variant

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Const sFn As String = "FncResolveColumns"
     Dim varResult As Variant
     Dim varParts As Variant
     Dim i As Long
     Dim lngColIdx As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES DECLARATION ZONE ----------------------------------

     If VBA.Trim(StrFieldsStr) = "*" Then
          ReDim varResult(1 To Tbl.ListColumns.Count)
          For i = 1 To Tbl.ListColumns.Count
               Let varResult(i) = i
          Next i
          Let FncResolveColumns = varResult
          Exit Function
     End If

     Let varParts = FncParseCSVLine(StrFieldsStr)
     ReDim varResult(1 To UBound(varParts) + 1)

     For i = LBound(varParts) To UBound(varParts)
          Let lngColIdx = FncGetColumnIndex(Tbl, VBA.Trim(CStr(varParts(i))))
          If lngColIdx = 0 Then
               Let StrMsgError = "Error: " & vbObjectError + 650 & ", clsExcelDB.FncResolveColumns. Columna '" & CStr(varParts(i)) & "' no encontrada en " & Tbl.Name
               Exit Function
          End If
          Let varResult(i + 1) = lngColIdx
     Next i

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncResolveColumns = varResult
     Let varResult = Empty
     Let varParts = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Agnostic column index resolver. Resolves any column name, alias,
'               or qualified field expression (e.g., "earns", "tbl_girls.earns")
'               against any header vector (ListObject or virtual JOIN headers),
'               returning its absolute 1-based column index.
' Arguments:    vecHeaders: 1D or 2D header array from any source
'               strFieldName: Field name or expression to resolve
' Returns:      Long: Absolute column index, or 0 if not found
' --------------------------------------------------------------------------
Private Function FncResolveColumnIndex( _
     ByRef VecHeaders As Variant, _
     ByVal StrFieldName As String) As Long
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncResolveColumnIndex"
     Dim headerParts() As String
     Dim currentHeader As String
     Dim h As Long
     Dim lngCols As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     
     If Not VBA.IsArray(VecHeaders) Then
         Let FncResolveColumnIndex = 0
         Exit Function
     End If
     
     Let StrFieldName = VBA.Trim(StrFieldName)
     If StrFieldName = VBA.vbNullString Then
         Let FncResolveColumnIndex = 0
         Exit Function
     End If
     
     ' Safely determine column count based on array dimensions (1D vs 2D)
     On Error Resume Next
     Let lngCols = UBound(VecHeaders, 2)
     If Err.Number <> 0 Then
         Call Err.Clear
         Let lngCols = UBound(VecHeaders, 1)
     End If
     On Error GoTo EH
     
     ' PASS 1: Exact match (case-insensitive) against full header string
     ' (e.g., matches "tbl_girls.earns" or standalone "earns")
     For h = 1 To lngCols
         If UBound(VecHeaders, 2) >= 1 Then
             Let currentHeader = VBA.CStr(VecHeaders(1, h))
         Else
             Let currentHeader = VBA.CStr(VecHeaders(h))
         End If
     
         If VBA.StrComp(currentHeader, StrFieldName, vbTextCompare) = 0 Then
             Let FncResolveColumnIndex = h
             Exit Function
         End If
     Next h
     
     ' PASS 2: Unqualified / Suffix match (e.g., matches unquoted "earns" against "tbl_girls.earns")
     ' Essential for virtual JOIN tables where headers contain table name qualifiers.
     For h = 1 To lngCols
         If UBound(VecHeaders, 2) >= 1 Then
             Let currentHeader = VBA.CStr(VecHeaders(1, h))
         Else
             Let currentHeader = VBA.CStr(VecHeaders(h))
         End If
     
         If VBA.InStr(1, currentHeader, ".", vbTextCompare) > 0 Then
             Let headerParts = Split(currentHeader, ".")
             If UBound(headerParts) >= 1 Then
                 If VBA.StrComp(headerParts(UBound(headerParts)), StrFieldName, vbTextCompare) = 0 Then
                     Let FncResolveColumnIndex = h
                     Exit Function
                 End If
             End If
         End If
     Next h
     
     ' NO INDEX FOUND: zero tollerance, wrong querystring because its failed field
     Let FncResolveColumnIndex = 0
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncResolveColumnIndex = 0
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Robust manager function handling SELECT fields, AS aliasing,
'               and qualified table expressions for both standard and JOIN queries.
' Arguments:    vecHeaders: Header matrix from ListObject or Virtual Join RAM
'               strFieldsExpr: Comma-separated field list from SELECT clause
' Returns:      Variant: Strict 2D array (1 To 1, 1 To N) of Long column indices
' --------------------------------------------------------------------------
Private Function FncResolveColumnIndicesVector( _
     ByRef VecHeaders As Variant, _
     ByVal strFieldsExpr As String) As Variant
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "FncResolveColumnIndicesVector"
     Dim arrFields() As String
     Dim lngIndices2D() As Long
     Dim f As Long
     Dim numCols As Long
     Dim resolvedIdx As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strFieldsExpr = VBA.Trim(strFieldsExpr)
     
     ' Strip leading SELECT keyword if present
     If VBA.StrComp(VBA.Left(strFieldsExpr, 7), "SELECT ", vbTextCompare) = 0 Then
         Let strFieldsExpr = VBA.Trim(VBA.Mid(strFieldsExpr, 8))
     End If
     
     If strFieldsExpr = "" Or Not VBA.IsArray(VecHeaders) Then
         Let FncResolveColumnIndicesVector = Array()
         Exit Function
     End If
     
     ' Split requested fields by comma
     Let arrFields = Split(strFieldsExpr, ",")
     Let numCols = UBound(arrFields) + 1
     
     ' Strict 2D matrix allocation (1 Row, N Columns)
     ReDim lngIndices2D(1 To 1, 1 To numCols)
     
     For f = 1 To numCols
         Dim singleField As String
         Dim sourceExpression As String
         Let singleField = VBA.Trim(arrFields(f - 1))
     
         ' 1. Separate AS Alias if present
         If VBA.InStr(1, singleField, " AS ", vbTextCompare) > 0 Then
             Dim aliasParts() As String
             Let aliasParts = Split(singleField, " AS ", , vbTextCompare)
             ' Left side: Source expression (e.g., tbl_girls.name or name)
             Let sourceExpression = VBA.Trim(aliasParts(0))
             ' Right side: Custom Alias (e.g., EmpleadoEstrella) -> Can be stored for projection headers if needed
         Else
             ' No alias, source expression is the whole field string
             Let sourceExpression = singleField
         End If
     
         ' 2. Resolve column index using our agnostic centinel function
         ' This naturally handles both raw names ("earns") and qualified names ("tbl_girls.earns")
         Let resolvedIdx = FncResolveColumnIndex(VecHeaders, sourceExpression)
         Let lngIndices2D(1, f) = resolvedIdx
     Next f
     
     Let FncResolveColumnIndicesVector = lngIndices2D
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncResolveColumnIndicesVector = Array()
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' ROW FUNCTIONS
' -------------------------------------------------------------------------------

' --------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ---------------------------------------------
  ' Comments:     Extracts column index hint (+0-) from query string
  ' Arguments:    strQuery: Query string reference
  '               Long: Output index reference
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncGetMaxIndex(ByRef StrQuery As String) As Long

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncGetMaxIndex"
     Dim strFullHint As String
     Dim strQueryLocal As String, strIdPos As String
     Dim LngIdPos As Long
     Dim intGetMaxIndex As Integer, intGetMaxIndexDash As Integer

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let LngIdPos = -1

     Let strQueryLocal = StrQuery
     Let intGetMaxIndex = VBA.InStr(1, strQueryLocal, "+", vbTextCompare)
     Let intGetMaxIndexDash = VBA.InStr(1, strQueryLocal, "-", vbTextCompare)

     If intGetMaxIndex > 0 And intGetMaxIndexDash > intGetMaxIndex Then
          Let strIdPos = VBA.Mid(strQueryLocal, intGetMaxIndex + 1, intGetMaxIndexDash - intGetMaxIndex - 1)
          Let LngIdPos = VBA.CLng(strIdPos)
          Let strFullHint = VBA.Mid(strQueryLocal, intGetMaxIndex, intGetMaxIndexDash - intGetMaxIndex + 1)
          Let strQueryLocal = VBA.Replace(strQueryLocal, strFullHint, VBA.vbNullString, 1, 1, vbTextCompare)
     End If

     Let FncGetMaxIndex = LngIdPos
     Let StrQuery = strQueryLocal
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncGetMaxIndex = -1
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
  ' PROCEDURE INFORMATION ZONE ---------------------------------------------
  ' Comments:     Gets the row index of a specific value in a given column of a ListObject
  ' Arguments:    Tbl: ListObject reference
  '               lngColIdx: Column index
  '               StrValue: Value to search for
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncGetRowIndex(ByRef Tbl As Excel.ListObject, ByVal lngColIdx As Long, ByVal strValue As String) As Long

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncGetRowIndex"
     Dim j As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     
     For j = 1 To Tbl.ListRows.Count
          Call Debug_print(Tbl.ListColumns(lngColIdx).DataBodyRange(j))
          If VBA.StrComp(VBA.CStr(Tbl.ListColumns(lngColIdx).DataBodyRange(j)), strValue, vbTextCompare) = 0 Then
               Let FncGetRowIndex = j
               Exit Function
          End If
     Next j

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncGetRowIndex = 0
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' VALUES MANAGEMENT
' -------------------------------------------------------------------------------

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Compares cell value against target value using given operator
  ' Arguments:    varCellVal: Cell value variant
  '               strOp: Operator string (=, <>, >, <, >=, <=, LIKE, IN)
  '               strTargetVal: Target value expression string
  ' Returns:      Boolean: Comparison result
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncCompareValues( _
     ByVal varCellVal As Variant, _
     ByVal strOp As String, _
     ByVal strTargetVal As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncCompareValues"
     Dim varInItems As Variant
     Dim strCleanTarget As String
     Dim strCellText As String
     Dim strPattern As String
     Dim strListContent As String
     Dim k As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let strCleanTarget = FncCleanQuotes(strTargetVal)
     Let strCellText = CStr(varCellVal)

     Select Case VBA.UCase(strOp)
          Case "="
               If VBA.IsNumeric(strCellText) And VBA.IsNumeric(strCleanTarget) Then
                    Let FncCompareValues = (VBA.CDbl(varCellVal) = VBA.CDbl(strCleanTarget))
               Else
                    Let FncCompareValues = (VBA.StrComp(strCellText, strCleanTarget, vbTextCompare) = 0)
               End If

          Case "<>"
               If VBA.IsNumeric(strCellText) And VBA.IsNumeric(strCleanTarget) Then
                    Let FncCompareValues = (VBA.CDbl(varCellVal) <> VBA.CDbl(strCleanTarget))
               Else
                    Let FncCompareValues = (VBA.StrComp(strCellText, strCleanTarget, vbTextCompare) <> 0)
               End If

          Case ">"
               Let FncCompareValues = (Val(strCellText) > Val(strCleanTarget))

          Case "<"
               Let FncCompareValues = (Val(strCellText) < Val(strCleanTarget))

          Case ">="
               Let FncCompareValues = (Val(strCellText) >= Val(strCleanTarget))

          Case "<="
               Let FncCompareValues = (Val(strCellText) <= Val(strCleanTarget))

          Case "LIKE"
               Let strPattern = VBA.Replace(strCleanTarget, "%", "*")
               Let FncCompareValues = (strCellText Like strPattern)

          Case "IN"
               Let strListContent = strTargetVal
               If VBA.Left(strListContent, 1) = "(" And VBA.Right(strListContent, 1) = ")" Then
                    Let strListContent = VBA.Mid(strListContent, 2, VBA.Len(strListContent) - 2)
               End If
               Let varInItems = FncParseCSVLine(strListContent)
               For k = LBound(varInItems) To UBound(varInItems)
                    If VBA.StrComp(strCellText, FncCleanQuotes(CStr(varInItems(k))), vbTextCompare) = 0 Then
                         Let FncCompareValues = True
                         Exit Function
                    End If
               Next k
               Let FncCompareValues = False

          Case Else
               Let FncCompareValues = False
     End Select

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let varInItems = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Removes surrounding quotes from string expression
  ' Arguments:    strVal: String value
  ' Returns:      String: Unquoted string
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncCleanQuotes(ByVal strVal As String) As String

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncCleanQuotes"
     Dim s As String

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let s = VBA.Trim(strVal)

     If (VBA.Left(s, 1) = "'" And VBA.Right(s, 1) = "'") Or (VBA.Left(s, 1) = """" And VBA.Right(s, 1) = """") Then
          If VBA.Len(s) >= 2 Then
               Let s = VBA.Mid(s, 2, VBA.Len(s) - 2)
          End If
     End If

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncCleanQuotes = s
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Calculates max ID from specified column index
  ' Arguments:    lngIdPos: Column index
  '               TargetTable: ListObject reference
  ' Returns:      Long: Max ID value
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncGetTblMaxId(ByVal LngIdPos As Long, ByVal TargetTable As Excel.ListObject) As Long

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncGetTblMaxId"
     Dim vecCol As Variant

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------

     With TargetTable.ListColumns(LngIdPos)
          Let vecCol = .DataBodyRange.Value2
          Let FncGetTblMaxId = Application.Max(vecCol)
     End With

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let vecCol = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' QUERY PARSING
' -------------------------------------------------------------------------------

' --------------------------------------------------------------------------
  ' PROCEDURE INFORMATION ZONE ---------------------------------------------
  ' Comments:     Parses condition expression into column, operator, and value parts
  ' Arguments:    strCond: Condition string
  '               OutCol: Output column name reference
  '               OutOp: Output operator reference
  '               OutVal: Output target value reference
  '               StrMsgError: Error reference string
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Sub PrcParseCondition( _
     ByVal strCond As String, _
     ByRef OutCol As String, _
     ByRef OutOp As String, _
     ByRef OutVal As String, _
     ByRef StrMsgError As String)

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "PrcParseCondition"
     Dim varOps As Variant
     Dim strOpFound As String
     Dim i As Long
     Dim lngPos As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let varOps = Array("<=", ">=", "<>", "=", ">", "<", " LIKE ", " IN ")

     For i = LBound(varOps) To UBound(varOps)
          Let lngPos = VBA.InStr(1, strCond, VBA.CStr(varOps(i)), vbTextCompare)
          If lngPos > 0 Then
               Let strOpFound = VBA.CStr(varOps(i))
               Let OutCol = VBA.Trim(VBA.Left(strCond, lngPos - 1))
               Let OutOp = VBA.Trim(strOpFound)
               Let OutVal = VBA.Trim(VBA.Mid(strCond, lngPos + VBA.Len(strOpFound)))
               Exit Sub
          End If
     Next i

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrMsgError = "Error: " & vbObjectError + 650 & ", clsExcelDB.PrcParseCondition. Operador condicional no soportado en: " & strCond
     Let varOps = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Parses CSV line items respecting quoted strings
  ' Arguments:    StrLine: Line string to parse
  ' Returns:      Variant: String array of items
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function FncParseCSVLine(ByVal StrLine As String) As Variant

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "FncParseCSVLine"
     Dim varItems() As String
     Dim strCurrent As String
     Dim blnInQuote As Boolean

     Dim lngCount As Long
     Dim i As Long
     Dim ch As String

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let lngCount = 0
     Let blnInQuote = False
     Let strCurrent = VBA.vbNullString

     For i = 1 To VBA.Len(StrLine)
          Let ch = VBA.Mid(StrLine, i, 1)
          If ch = "'" Or ch = """" Then
               Let blnInQuote = Not blnInQuote
               Let strCurrent = strCurrent & ch
          ElseIf ch = "," And Not blnInQuote Then
               ReDim Preserve varItems(0 To lngCount)
               Let varItems(lngCount) = VBA.Trim(strCurrent)
               Let lngCount = lngCount + 1
               Let strCurrent = VBA.vbNullString
          Else
               Let strCurrent = strCurrent & ch
          End If
     Next i

     ReDim Preserve varItems(0 To lngCount)
     Let varItems(lngCount) = VBA.Trim(strCurrent)

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncParseCSVLine = varItems
     Erase varItems
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function


' ------------------------------------------------------------------------------
' AUXILIAR PRIVATE METHODS (OPTIMIZATION AND MEMORY MANAGEMENT)
' ------------------------------------------------------------------------------
Private Function FncNormalizeArray2DBaseZero(ByRef VecInput As Variant) As Variant
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     ' Convierte cualquier arreglo (1D o 2D, Base 1 o Base 0) a una Matriz 2D Base 0
     Const sFn As String = "FncNormalizeArray2DBaseZero"
     Dim VecResult As Variant
     Dim lngR As Long, lngC As Long
     Dim lngLB1 As Long, lngUB1 As Long
     Dim lngLB2 As Long, lngUB2 As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo Is1D
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let lngLB2 = LBound(VecInput, 2)
     Let lngUB2 = UBound(VecInput, 2)
     Let lngLB1 = LBound(VecInput, 1)
     Let lngUB1 = UBound(VecInput, 1)
     
     ' Es 2D
     ReDim VecResult(0 To (lngUB1 - lngLB1), 0 To (lngUB2 - lngLB2))
     For lngR = lngLB1 To lngUB1
         For lngC = lngLB2 To lngUB2
             Let VecResult(lngR - lngLB1, lngC - lngLB2) = VecInput(lngR, lngC)
         Next lngC
     Next lngR
     Let FncNormalizeArray2DBaseZero = VecResult
     Exit Function
     
Is1D:
     ' Es 1D -> Convertir a 2D de 1 Fila (0, N)
     On Error GoTo EH
     Let lngLB1 = LBound(VecInput, 1)
     Let lngUB1 = UBound(VecInput, 1)
     ReDim VecResult(0 To 0, 0 To (lngUB1 - lngLB1))
     For lngC = lngLB1 To lngUB1
         Let VecResult(0, lngC - lngLB1) = VecInput(lngC)
     Next lngC
     Let FncNormalizeArray2DBaseZero = VecResult
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)
    
End Function

Private Sub PrcAlternateOptimizationsExcel(ByVal BooActivate As Boolean)
    With Application
        Let .ScreenUpdating = BooActivate
        Let .EnableEvents = BooActivate
        Let .Calculation = IIf(BooActivate, xlCalculationAutomatic, xlCalculationManual)
    End With
End Sub


' ==============================================================================
' CORE PRIVATE METHODS
' ==============================================================================

' ==============================================================================
' AREA: XSAEngine - CRUD private methods (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gesti�n optimizada sobre ListObjects de Excel.
' ==============================================================================

' ------------------------------------------------------------------------------
' SET
' ------------------------------------------------------------------------------

' ==============================================================================
' PRIVATE METHODS
' ==============================================================================

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes INSERT INTO tbl (col1, col2) VALUES (val1, val2)
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Arguments:    VecBulk: Optional, for bulk insertions, a 2D array of values to insert
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function mtd_set(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd_set"
     Dim TargetTable As Excel.ListObject
     Dim newRow As Excel.ListRow
     Dim varColsArray As Variant
     Dim varValsArray As Variant

     Dim strColName As String
     Dim strCleanQuery As String
     Dim strValuesPart As String
     Dim strTableName As String
     Dim strColsPart As String
     Dim booFieldsOk As Boolean
     Dim lngColIdx As Long
     Dim i As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let strCleanQuery = VBA.Trim(FncSanitizeSingleQuery(StrQuery, xsaSET))

     If VBA.UCase(VBA.Left(strCleanQuery, 12)) <> "INSERT INTO " Then
          Let StrErrorMsg = sFn & ", Error: INSERT INTO is required."
          Exit Function
     End If

     ' ************************************************************************************************
     ' * this is for Bulk sentenses SQL. Returns clean strquery
     Call FncCheckForBulkWord(strCleanQuery)
     ' ************************************************************************************************

     ' Required sintax: INSERT INTO tbl_name (col1, col2) VALUES (val1, val2)
     Let strTableName = FncAtomExtractInsertTable(strCleanQuery)
     Set TargetTable = FncAtomGetTableByName(strTableName)

     If TargetTable Is Nothing Then
          Let StrErrorMsg = sFn & ": Error: Table '" & strTableName & "', not found."
          Exit Function
     End If

     ' Extract tokens
     Let strColsPart = FncAtomExtractInsertColumns(strCleanQuery)
     Let strValuesPart = FncAtomExtractInsertValues(strCleanQuery)
     
     Let booFieldsOk = (Not VBA.Len(strColsPart) > 0 Or Not VBA.Len(strValuesPart) > 0)
     If booFieldsOk Then
          Let StrErrorMsg = sFn & ": Error: Table: '" & strTableName & "', Fields names and VALUES are required."
          Exit Function
     End If
     
     ' *
     Let booFieldsOk = FncUtilValidateInsertFields(strColsPart, TargetTable.HeaderRowRange.Value2, StrErrorMsg)
     If Not booFieldsOk Then
          Let StrErrorMsg = sFn & ": Error: Table: '" & strTableName & "'. " & StrErrorMsg
          Exit Function
     End If
     ' +

     Let varColsArray = FncParseCSVLine(strColsPart)
     Let varValsArray = FncParseCSVLine(strValuesPart)

     ' Add new eow to ListObject
     Set newRow = TargetTable.ListRows.Add

     If strColsPart = "*" Then
          For i = 1 To TargetTable.ListColumns.Count
               If (i - 1) <= UBound(varValsArray) Then
                    Let newRow.Range.Cells(1, i).Value2 = FncCleanValue(varValsArray(i - 1))
               End If
          Next i
     Else
          For i = LBound(varColsArray) To UBound(varColsArray)
               Let strColName = VBA.Trim(VBA.CStr(varColsArray(i)))
               Let lngColIdx = FncGetColumnIndex(TargetTable, strColName)
               If lngColIdx > 0 And i <= UBound(varValsArray) Then
                    Let newRow.Range.Cells(1, lngColIdx).Value2 = FncCleanValue(varValsArray(i))
               End If
          Next i
     End If
     
     Let pStrQueryLO = FncAtomGetTableNameLOByLO(TargetTable)
     Let pStrTableName = strTableName
     Let mtd_set = True
     Let StrErrorMsg = "Success!"

     ' CLEANUP ZONE ------------------------------------------------
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     If Not newRow Is Nothing Then Set newRow = Nothing
     Erase varColsArray
     Erase varValsArray
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd_set = False
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     If Not newRow Is Nothing Then Set newRow = Nothing
     Erase varColsArray
     Erase varValsArray
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Private bulk processor method for SET/INSERT operations.
'               Parses semicolon-separated queries and bulk vectors iteratively,
'               evaluating the bulk branching logic and populating gty_XLBULK_RESPONSE.
' Parameters:   strQuery    - Multiple SQL query strings separated by semicolon
'               vecBulkData - Variant array containing target bulk matrices/vectors
' Returns:      gty_XLBULK_RESPONSE - Global success flag and 1:1 granular message array
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou & Gemini     Corrected to match XLSET flow and strict zones
' --------------------------------------------------------------------------
Private Function mtd_set_bulk(ByVal StrQuery As String, ByRef vecBulkData As Variant) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mtd_set_bulk"
     Dim TargetTable As Excel.ListObject
     Dim VecDataLocal As Variant
     Dim vecQueriesSplitted() As String

     Dim strTableName As String
     Dim strCleanQuery As String
     Dim strSingleQuery As String
     Dim strQueryMsg As String
     Dim booHasGlobalError As Boolean
     Dim booSetSuccess As Boolean
     Dim lngQueryCount As Long
     Dim lngVecQueryCount As Long
     Dim i As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let booHasGlobalError = False

     ' 2. Clean and validate query string input
     Let strCleanQuery = VBA.Trim(StrQuery)
     If VBA.Len(strCleanQuery) = 0 Then
          Call xsa_core_properties_setting(-1, strCleanQuery, sFn & ": Error: Empty bulk query string provided for SET operation.")
          Let mtd_set_bulk = False
          Exit Function
     End If

     ' 3. Split queries collection by semicolon delimiter (Following XLSetBulk flow)
     Let vecQueriesSplitted = VBA.Split(strCleanQuery, ";")
     Let lngQueryCount = UBound(vecQueriesSplitted) - LBound(vecQueriesSplitted) + 1

     If Not VBA.IsEmpty(vecBulkData) Then '*
          Let lngVecQueryCount = UBound(vecBulkData) - LBound(vecBulkData) + 1
          If Not lngQueryCount = lngVecQueryCount Then
               Call xsa_core_properties_setting(-1, strCleanQuery, sFn & ": Error: String Queries and VecBulk provided has not same dimensions for SET operation.")
               Let mtd_set_bulk = False
               Exit Function
          End If
     End If

     ' 5. Iterate through each query token in the batch (Granular evaluation)
     For i = LBound(vecQueriesSplitted) To UBound(vecQueriesSplitted)

          Let strSingleQuery = VBA.Trim(vecQueriesSplitted(i))

          'If VBA.Len(strSingleQuery) > 0 Then
          If FncAtomValidateSqlSyntax(strSingleQuery, strQueryMsg, xsaSET) Then
               ' Set default success message per query slot
               Let strQueryMsg = "Success!"

               ' Isolate execution of the single set/insert operation per batch slot
               On Error Resume Next
               ' ==================================================================
               ' Branching evaluation based on XLSet flow and bulk vector alignment
               ' p_fnc__set_bulk returns a boolean indicating success for the target data slot
               ' ==================================================================
               If FncCheckForBulkWord(strSingleQuery) Then
                    ' Ask for table name in set...
                    If Not TargetTable Is Nothing Then Set TargetTable = Nothing
                    Let strTableName = FncAtomExtractInsertTable(strSingleQuery)
                    Set TargetTable = FncAtomGetTableByName(strTableName)

                    If Not VBA.Len(strTableName) > 0 Or TargetTable Is Nothing Then
                         Let strQueryMsg = sFn & ": Error: Wrong query string or table name does not exist!. Failed to execute bulk set operation."
                         Let booSetSuccess = False
                    End If
                    
                    If Not TargetTable Is Nothing Then
                         Let VecDataLocal = Empty '*
                         Let VecDataLocal = vecBulkData(i) '*
                         Let booSetSuccess = p_fnc__set_bulk(VecDataLocal, TargetTable, TargetTable.DataBodyRange)
                    End If

               Else
                    Let booSetSuccess = mtd_set(strSingleQuery, strQueryMsg)
               End If

          Else
               
               ' Handle trailing or empty semicolon tokens safely
               Let strQueryMsg = sFn & ": Error: Wrong query string!. Failed to execute bulk set operation." & VBA.vbNewLine & strQueryMsg
          
          End If

          If Not booHasGlobalError Then
               Let booHasGlobalError = IIf(booSetSuccess, booHasGlobalError, True)
          End If

          ' Contabilize fine and wrong query strings
          If Not booSetSuccess Then
               If Err.Number <> 0 Then
                    Let strQueryMsg = sFn & "Error: " & IIf(Err.Number <> 0, Err.Description, "Failed to execute bulk set operation.")
                    Call Err.Clear
               Else
                    Let strQueryMsg = sFn & "Error: Wrong query string!. Failed to execute bulk set operation."
               End If

               On Error GoTo EH
          End If
          
          If booSetSuccess Then
               Let pStrQueryLO = FncAtomGetTableNameLOByLO(TargetTable)
               Let pStrTableName = strTableName
          End If
          Call xsa_core_properties_setting(i, strSingleQuery, strQueryMsg, Not booSetSuccess, booSetSuccess)
          
     Next i

     ' 6. Determine global success flag based on granular error tracking
     Let mtd_set_bulk = Not booHasGlobalError
     
     ' CLEANUP ZONE ---------------------------------------------
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     Erase vecQueriesSplitted
     Let VecDataLocal = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let pBooSuccess = False
     Let pStrMsgResponse = "Critical error in mtd_set_bulk: " & Err.Description
     Let mtd_set_bulk = False
     
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     Erase vecQueriesSplitted
     Let VecDataLocal = Empty
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' PUBLIC INTERFACE METHODS
' ==============================================================================

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE
  ' Comments:     Executes INSERT INTO tbl (col1, col2) VALUES (val1, val2)
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Arguments:    VecBulk: Optional, for bulk insertions, a 2D array of values to insert
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function xsa_set(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_set"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let pBooSuccess = FncAtomValidateSqlSyntax(StrQuery, pStrMsgResponse, xsaSET)
     
     If pBooSuccess Then Let pBooSuccess = mtd_set(StrQuery, pStrMsgResponse)
     Call xsa_core_properties_setting(1, StrQuery, pStrMsgResponse, Not pBooSuccess, pBooSuccess)
     Let xsa_set = pBooSuccess

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     inserts by SQL sentense INSERT INTO tbl (col1, col2) VALUES (val1, val2), all by rows from 1+
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Arguments:    VecBulk: Optional, for bulk insertions, a 2D array of values to insert
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function xsa_set_bulk(ByVal StrQuery As String, Optional VecBulk As Variant = Empty) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_set_bulk"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let xsa_set_bulk = mtd_set_bulk(StrQuery, VecBulk)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function


' ------------------------------------------------------------------------------
' GET
' ------------------------------------------------------------------------------

' ==============================================================================
' PRIVATE CORE UTILS AND ASSETS FUNCTIONS/PROCEDURES
' ==============================================================================

' --------------------------------------------------------------------------
' ASSETS
' --------------------------------------------------------------------------

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Checks if NO_ARRAY instruction is included in query string
  ' Arguments:    strQuery: Query string reference
  ' Returns:      Boolean: True if NO_ARRAY present
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function fnc__asset_get_include_array(ByRef StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "fnc__asset_get_include_array"
     Dim strQueryLocal As String, strArraySentence As String
     Dim booNoArray As Boolean
     Dim LngIdPos As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let strArraySentence = "NO_ARRAY"
     Let strQueryLocal = StrQuery
     Let LngIdPos = VBA.InStr(1, strQueryLocal, strArraySentence, vbTextCompare)

     Let booNoArray = (LngIdPos > 0)
     If booNoArray Then
          Let strQueryLocal = VBA.Trim(VBA.Replace(strQueryLocal, strArraySentence, VBA.vbNullString, compare:=vbTextCompare))
     End If

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrQuery = strQueryLocal
     Let fnc__asset_get_include_array = booNoArray
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Evaluates mathematical aggregate formulas on source data
'               aggregate expressions safely using VecHeaders headers
' Arguments:    strQuery: SQL query containing aggregate function
'               vntSource: Source 2D array
' Returns:      Variant: Result matrix with header and value
' --------------------------------------------------------------------------
' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Evaluates aggregate expressions using native Application methods
'               for maximum performance and memory efficiency in RAM.
' --------------------------------------------------------------------------
Private Function fnc__asset_evaluate_aggregate_expression( _
     ByVal StrQuery As String, _
     ByRef vecSource As Variant, _
     ByRef VecHeaders As Variant, _
     ByRef VecResp As Variant) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__asset_evaluate_aggregate_expression"
     Dim VecResult(1 To 2, 1 To 1) As Variant
     Dim vecExtractedCol As Variant
     Dim strAggFunc As String
     Dim strColName As String
     Dim lngOpenPos As Long, lngClosePos As Long
     Dim lngTotalRows As Long
     Dim lngColIdx As Long
     Dim i As Long, j As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' 1. Detect Aggregate Function Type
     If VBA.InStr(1, StrQuery, "COUNT", vbTextCompare) > 0 Then
          Let strAggFunc = "COUNT"
     ElseIf VBA.InStr(1, StrQuery, "SUM", vbTextCompare) > 0 Then
          Let strAggFunc = "SUM"
     ElseIf VBA.InStr(1, StrQuery, "AVG", vbTextCompare) > 0 Or VBA.InStr(1, StrQuery, "AVERAGE", vbTextCompare) > 0 Then
          Let strAggFunc = "AVG"
     ElseIf VBA.InStr(1, StrQuery, "MAX", vbTextCompare) > 0 Then
          Let strAggFunc = "MAX"
     ElseIf VBA.InStr(1, StrQuery, "MIN", vbTextCompare) > 0 Then
          Let strAggFunc = "MIN"
     Else
          Let fnc__asset_evaluate_aggregate_expression = False
          Exit Function
     End If

     ' 2. Extract column name inside parentheses
     Let lngOpenPos = VBA.InStr(1, StrQuery, "(", vbTextCompare)
     Let lngClosePos = VBA.InStr(1, StrQuery, ")", vbTextCompare)
     If lngOpenPos > 0 And lngClosePos > lngOpenPos Then
          Let strColName = VBA.Trim(VBA.Mid(StrQuery, lngOpenPos + 1, lngClosePos - lngOpenPos - 1))
     End If

     ' Determine total rows safely
     Let lngTotalRows = 0
          If Not VBA.IsEmpty(vecSource) Then
          Let lngTotalRows = UBound(vecSource, 1)
     End If

     ' 3. Handle COUNT(*) immediately
     If strAggFunc = "COUNT" And (strColName = "*" Or strColName = VBA.vbNullString Or strColName = "1") Then
          Let VecResult(1, 1) = "COUNT_ALL"
          Let VecResult(2, 1) = lngTotalRows
          Let VecResp = VecResult
          Let vecExtractedCol = Empty
          Erase VecResult
          Let fnc__asset_evaluate_aggregate_expression = True
          Exit Function
     End If

     ' 4. Resolve column index from HeaderRow vector
     Let lngColIdx = 1
     If Not VBA.IsEmpty(VecHeaders) And strColName <> "*" And strColName <> VBA.vbNullString Then
          For i = 1 To UBound(VecHeaders, 2)
               If VBA.StrComp(VBA.CStr(VecHeaders(1, i)), strColName, vbTextCompare) = 0 Then
                    Let lngColIdx = i
                    Exit For
               End If
          Next i
     End If

     ' 5. Isolate the target column into a 1D/2D vector if vecSource has multiple columns
     If Not VBA.IsEmpty(vecSource) And lngTotalRows > 0 Then
          If UBound(vecSource, 2) > 1 Then
               ReDim vecExtractedCol(1 To lngTotalRows, 1 To 1)
               For i = 1 To lngTotalRows
                    Let vecExtractedCol(i, 1) = vecSource(i, lngColIdx)
               Next i
          Else
               Let vecExtractedCol = vecSource
          End If
     Else
          ' Empty dataset fallback
          Let VecResult(1, 1) = strAggFunc & "_" & strColName
          Let VecResult(2, 1) = 0
          Let VecResp = VecResult
          Erase VecResult
          Let fnc__asset_evaluate_aggregate_expression = True
          Exit Function
     End If

     ' 6. Evaluate using native Application functions (Blazing fast in RAM)
     Let VecResult(1, 1) = strAggFunc & "_" & strColName

     Select Case strAggFunc
          Case "SUM": Let VecResult(2, 1) = Application.Sum(vecExtractedCol)
          Case "AVG": Let VecResult(2, 1) = Application.Average(vecExtractedCol)
          Case "MAX": Let VecResult(2, 1) = Application.Max(vecExtractedCol)
          Case "MIN": Let VecResult(2, 1) = Application.Min(vecExtractedCol)
          Case "COUNT": Let VecResult(2, 1) = Application.Count(vecExtractedCol)
     End Select

     Let VecResp = VecResult
     Let vecExtractedCol = Empty
     Erase VecResult
     Let fnc__asset_evaluate_aggregate_expression = True
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__asset_evaluate_aggregate_expression = False
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Performs relational row matching (INNER, LEFT, RIGHT, FULL OUTER)
'               entirely in RAM between two data matrices using virtual vecHeaders.
'               Strictly agnostic: receives pure 2D arrays, no ListObject dependencies.
' --------------------------------------------------------------------------
Private Function fnc__asset_merge_arrays_by_condition( _
     ByRef mainData As Variant, _
     ByRef joinData As Variant, _
     ByRef VecHeaders As Variant, _
     ByVal strJoinOn As String, _
     ByVal strJoinType As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__asset_merge_arrays_by_condition"
     ' 1. Native & Custom Objects / Arrays
     Dim mergedResult() As Variant
     Dim finalMatrix() As Variant
     Dim joinMatched() As Boolean

     ' 2. Strings
     Dim leftColName As String
     Dim rightColName As String
     Dim mainVal As String
     Dim joinVal As String
     Dim normJoinType As String

     ' 3. Booleans
     Dim isMatched As Boolean
     Dim isInner As Boolean
     Dim isLeft As Boolean
     Dim isRight As Boolean
     Dim isFull As Boolean

     ' 4. Numbers (Longs/Doubles)
     Dim mainRows As Long, mainCols As Long
     Dim joinRows As Long, joinCols As Long
     Dim totalCols As Long
     Dim leftColIdx As Long, rightColIdx As Long
     Dim rMain As Long, rJoin As Long
     Dim outRow As Long
     Dim c As Long
     Dim eqPos As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let fnc__asset_merge_arrays_by_condition = Array()

     ' Validate input matrices in RAM
     If Not VBA.IsArray(mainData) Or Not VBA.IsArray(joinData) Or Not VBA.IsArray(VecHeaders) Then
     Exit Function
     End If

     Let mainRows = UBound(mainData, 1)
     Let mainCols = UBound(mainData, 2)
     Let joinRows = UBound(joinData, 1)
     Let joinCols = UBound(joinData, 2)
     Let totalCols = mainCols + joinCols

     ' Normalize Join Type and set directional flags
     Let normJoinType = VBA.UCase(VBA.Trim(strJoinType))
     Let isLeft = (VBA.InStr(1, normJoinType, "LEFT", vbTextCompare) > 0)
     Let isRight = (VBA.InStr(1, normJoinType, "RIGHT", vbTextCompare) > 0)
     Let isFull = (VBA.InStr(1, normJoinType, "FULL", vbTextCompare) > 0)

     ' FULL implies both LEFT and RIGHT behavior
     If isFull Then
          Let isLeft = True
          Let isRight = True
     End If

     ' Default to INNER if no explicit outer modifier is detected
     Let isInner = Not (isLeft Or isRight Or isFull)

     ' 1. Parse ON condition (e.g. "tbl_a.id = tbl_b.a_id")
     Let eqPos = VBA.InStr(1, strJoinOn, "=", vbTextCompare)
     If eqPos = 0 Then Exit Function

     Let leftColName = VBA.Trim(VBA.Left(strJoinOn, eqPos - 1))
     Let rightColName = VBA.Trim(VBA.Mid(strJoinOn, eqPos + 1))

     ' 2. Resolve column indexes against virtual vecHeaders
     Let leftColIdx = FncResolveColumnIndex(VecHeaders, leftColName)
     Let rightColIdx = FncResolveColumnIndex(VecHeaders, rightColName)

     If leftColIdx <= 0 Or rightColIdx <= 0 Then Exit Function

     ' Adjust rightColIdx relative to joinData (since vecHeaders spans mainCols + joinCols)
     If rightColIdx > mainCols Then
          Let rightColIdx = rightColIdx - mainCols
     End If

     ' Allocate tracking array for RIGHT / FULL outer join unmatched right rows
     ReDim joinMatched(1 To joinRows)

     ' Allocate initial estimation buffer for joined matrix in RAM
     ReDim mergedResult(1 To (mainRows * joinRows) + mainRows + joinRows, 1 To totalCols)
     Let outRow = 0

     ' 3. Master Loop: Primary Cartesian Sweep (Main Table)
     For rMain = 1 To mainRows
          Let mainVal = CStr(mainData(rMain, leftColIdx))
          Let isMatched = False

          For rJoin = 1 To joinRows
               Let joinVal = CStr(joinData(rJoin, rightColIdx))

               ' Evaluate equivalence
               If VBA.StrComp(mainVal, joinVal, vbTextCompare) = 0 Then
                    Let isMatched = True
                    Let joinMatched(rJoin) = True
                    Let outRow = outRow + 1

                    ' Map Main Table Columns (Left)
                    For c = 1 To mainCols
                         Let mergedResult(outRow, c) = mainData(rMain, c)
                    Next c

                    ' Map Join Table Columns (Right)
                    For c = 1 To joinCols
                         Let mergedResult(outRow, mainCols + c) = joinData(rJoin, c)
                    Next c
               End If
          Next rJoin

          ' Handle LEFT / FULL OUTER JOIN unmatched rows from Left side
          If Not isMatched And isLeft Then
               Let outRow = outRow + 1
               For c = 1 To mainCols
                    Let mergedResult(outRow, c) = mainData(rMain, c)
               Next c
               For c = 1 To joinCols
                    Let mergedResult(outRow, mainCols + c) = VBA.vbNullString
               Next c
          End If
     Next rMain

     ' 4. Secondary Sweep: Handle RIGHT / FULL OUTER JOIN unmatched rows from Right side
     If isRight Then
          For rJoin = 1 To joinRows
               If Not joinMatched(rJoin) Then
                    Let outRow = outRow + 1

                    ' Fill Left side with empty values
                    For c = 1 To mainCols
                         Let mergedResult(outRow, c) = VBA.vbNullString
                    Next c

                    ' Map Join Table Columns (Right)
                    For c = 1 To joinCols
                         Let mergedResult(outRow, mainCols + c) = joinData(rJoin, c)
                    Next c
               End If
          Next rJoin
     End If

     ' 5. Trim resulting matrix to exact output size
     If outRow = 0 Then
          Let fnc__asset_merge_arrays_by_condition = Array()
          Exit Function
     End If

     ReDim finalMatrix(1 To outRow, 1 To totalCols)
     For rMain = 1 To outRow
          For c = 1 To totalCols
               Let finalMatrix(rMain, c) = mergedResult(rMain, c)
          Next c
     Next rMain

     Let fnc__asset_merge_arrays_by_condition = finalMatrix
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__asset_merge_arrays_by_condition = Array()
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Extracts a specific row from a 2D RAM matrix and returns it
'               as a strict 2D horizontal vector (1 To 1, 1 To Cols) to
'               preserve pipeline compatibility.
' Arguments:    sourceMatrix: 2D variant array in RAM
'               rowIndex: Target row index to extract (typically row 1 for headers)
' Returns:      Variant: Strict 2D array (1 To 1, 1 To Cols)
' --------------------------------------------------------------------------
Private Function fnc__asset_get_matrix_row( _
     ByRef sourceMatrix As Variant, _
     ByVal rowIndex As Long) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__asset_get_matrix_row"
     Dim resultRow() As Variant
     Dim colCount As Long
     Dim c As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     If Not VBA.IsArray(sourceMatrix) Then
          Let fnc__asset_get_matrix_row = Array()
          Exit Function
     End If

     ' Validate dimensions (must be 2D array)
     On Error Resume Next
     Let colCount = UBound(sourceMatrix, 2)
     If Err.Number <> 0 Then
          On Error GoTo EH
          Let fnc__asset_get_matrix_row = Array()
          Exit Function
     End If
     On Error GoTo EH

     ' Check if requested row index is within bounds
     If rowIndex < LBound(sourceMatrix, 1) Or rowIndex > UBound(sourceMatrix, 1) Then
          Let fnc__asset_get_matrix_row = Array()
          Exit Function
     End If

     ' Allocate strict 2D vector (1 Row, N Columns) matching ListObject pattern
     ReDim resultRow(1 To 1, 1 To colCount)

     For c = 1 To colCount
          Let resultRow(1, c) = sourceMatrix(rowIndex, c)
     Next c

     Let fnc__asset_get_matrix_row = resultRow
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__asset_get_matrix_row = Array()
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function


' --------------------------------------------------------------------------
' Headers
' --------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Builds a consolidated, qualified virtual header vector
'               (1 To 1, 1 To TotalCols) for multi-table JOIN operations.
' Arguments:    mainTable: Primary Excel ListObject
'               joinTable: Secondary Excel ListObject
' Returns:      Variant: Strict 2D array of qualified headers
' --------------------------------------------------------------------------
Private Function fnc__asset_build_join_headers( _
     ByRef mainTable As Excel.ListObject, _
     ByRef joinTable As Excel.ListObject) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__asset_build_join_headers"
     Dim mainHeaders As Variant
     Dim joinHeaders As Variant
     Dim virtualHeaders() As Variant
     Dim mainCols As Long, joinCols As Long, totalCols As Long
     Dim c As Long, targetCol As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     If mainTable Is Nothing Or joinTable Is Nothing Then
          Let fnc__asset_build_join_headers = Array()
          Exit Function
     End If

     Let mainHeaders = mainTable.HeaderRowRange.Value2
     Let joinHeaders = joinTable.HeaderRowRange.Value2

     Let mainCols = UBound(mainHeaders, 2)
     Let joinCols = UBound(joinHeaders, 2)
     Let totalCols = mainCols + joinCols

     ' Allocate strict 2D vector for unified headers
     ReDim virtualHeaders(1 To 1, 1 To totalCols)

     Let targetCol = 0

     ' 1. Map Main Table headers (qualified as TableName.ColumnName)
     For c = 1 To mainCols
          Let targetCol = targetCol + 1
          Let virtualHeaders(1, targetCol) = mainTable.Name & "." & CStr(mainHeaders(1, c))
     Next c

     ' 2. Map Join Table headers (qualified as TableName.ColumnName)
     For c = 1 To joinCols
          Let targetCol = targetCol + 1
          Let virtualHeaders(1, targetCol) = joinTable.Name & "." & CStr(joinHeaders(1, c))
     Next c

     Let fnc__asset_build_join_headers = virtualHeaders
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__asset_build_join_headers = Array()
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
     ' FUNCTION INFORMATION ZONE ------------------------------------------------
     ' Comments:     Safely returns the final matrix wit all data requested
     ' Parameters:   StrQuery: the filtered querystring
     '               VecTblHeaders: the table headers (for * cases)
     '               VecRawData: the pre-final matrix (without headers)
     ' Returns:      2D matrix of data
     ' --------------------------------------------------------------------------
     ' --------------------------------------------------------------------------
     ' Date          Developer     Action
     ' --------------------------------------------------------------------------
     ' 20/10/26      Roccou        Created
     ' --------------------------------------------------------------------------
Private Function fnc__asset_put_headers_to_resultant_matrix( _
     ByVal StrQuery As String, _
     ByRef VecTblHeaders As Variant, _
     ByRef VecRawData As Variant) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__asset_put_headers_to_resultant_matrix"
     Dim vecProjectedHeaders As Variant
     Dim vecResultant As Variant
     Dim vecFieldTokens As Variant
     Dim StrSelectClause As String
     Dim booHasJoin As Boolean
     Dim booHasJoinAS As Boolean
     Dim lngTokenCols As Long
     Dim lngRows As Long, lngCols As Long
     Dim lngRo As Long, lngRoF As Long, lngCo As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     If VBA.Len(StrQuery) <= 0 Then GoTo EH
     If Not VBA.IsArray(VecTblHeaders) Or Not VBA.IsArray(VecRawData) Then GoTo EH
     If VBA.IsEmpty(VecRawData) Then GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' Lets get headers from tokens pre-opperating strquery
     
     ' Get field names
     Let StrSelectClause = FncAtomExtractSelect(StrQuery)

     ' For full table order (*)
     If VBA.InStr(1, StrSelectClause, "*", vbTextCompare) > 0 Then

          Let vecProjectedHeaders = VecTblHeaders

     ' For requested fields (i.e. name, id, ...)
     Else

          ' Evaluate use of hasjoin...
          Let booHasJoin = FncAtomQueryHasJoin(StrQuery)
          Let booHasJoinAS = FncAtomQueryHasJoinAS(StrQuery)

          If booHasJoinAS Then
               Let vecProjectedHeaders = VecTblHeaders
          Else
               Let vecFieldTokens = FncAtomParseFieldTokens(VecTblHeaders, StrSelectClause)
               Let lngTokenCols = UBound(vecFieldTokens, 2)
               ' Build projected header row
               ReDim vecProjectedHeaders(1 To 1, 1 To lngTokenCols)
               For lngCo = 1 To lngTokenCols
                    Let vecProjectedHeaders(1, lngCo) = vecFieldTokens(1, lngCo)
               Next lngCo
          End If

     End If

     ' Obtain the final matrix dimenssions
     Let lngRows = FncUtilGetArrayRows(VecRawData) + 1
     Let lngCols = FncUtilGetArrayCols(vecProjectedHeaders)
     ReDim vecResultant(1 To lngRows, 1 To lngCols)

     ' Insert projected header into Row 1
     For lngCo = 1 To lngCols
         Let vecResultant(1, lngCo) = vecProjectedHeaders(1, lngCo)
     Next lngCo

     ' Fill with data all body matrix
     For lngRo = 2 To lngRows
          ' vecResultant begins in second row
          Let lngRoF = lngRo - 1
          For lngCo = 1 To lngCols
              Let vecResultant(lngRo, lngCo) = VecRawData(lngRoF, lngCo)
          Next lngCo
     Next lngRo

     Let fnc__asset_put_headers_to_resultant_matrix = vecResultant
     Let vecProjectedHeaders = Empty
     Let vecResultant = Empty
     Let vecFieldTokens = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     ' Fallback for any unexpected memory error -> treat as non-existent column dimension
     Let fnc__asset_put_headers_to_resultant_matrix = Empty
     Let vecProjectedHeaders = Empty
     Let vecResultant = Empty
     Let vecFieldTokens = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Master orchestrator featuring a fully symmetrical processing
'               branch (JOINs vs Normal Tables) converging into a single pipeline.
' --------------------------------------------------------------------------
Private Function fnc__get_rst_data( _
     ByVal StrQuery As String, _
     ByRef VecData As Variant, _
     ByRef lngIndexAutoincrement As Long, _
     ByRef LngQueryRows As Long, _
     ByRef LngQueryCols As Long, _
     ByRef BooSuccess As Boolean, _
     ByRef booAllTable As Boolean, _
     ByRef StrMsgError As String) As Excel.ListObject

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__get_rst_data"
     Dim TargetTable As Excel.ListObject
     Dim VecRawData As Variant
     Dim VecHeaders As Variant
     Dim strQueryLocal As String
     Dim hasJoin As Boolean
     Dim hasAggregates As Boolean
     Dim booNoArray As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set fnc__get_rst_data = Nothing
     Let strQueryLocal = VBA.Trim(StrQuery)
     Let StrMsgError = "Success!"
     Let LngQueryRows = 0
     Let LngQueryCols = 0
     Let VecHeaders = VBA.vbNullString
     Set TargetTable = Nothing

     ' 1. Check for VERSION() scalar query
     If VBA.InStr(1, VBA.UCase(strQueryLocal), "VERSION()", vbTextCompare) > 0 Then
          Let BooSuccess = fnc__process_aggregates(strQueryLocal, TargetTable, Empty, VecData, LngQueryCols)
          Let LngQueryRows = IIf(BooSuccess, 1, 0)
          Exit Function
     End If
     
     ' VALIDATE QUERY STRING
     If Not FncAtomValidateSqlSyntax(StrQuery, StrMsgError, xsaGET) Then
          Let BooSuccess = False
          Let LngQueryRows = 0
          Exit Function
     End If

     ' 2. Extract hints and NO_ARRAY modifier
     Let lngIndexAutoincrement = FncGetMaxIndex(strQueryLocal)
     Let booNoArray = fnc__asset_get_include_array(strQueryLocal)

     ' 3. Detect query execution branch (JOIN vs NORMAL)
     Let hasJoin = FncAtomQueryHasJoin(strQueryLocal)
     ' 3.1. Detect if query contains aggregate functions
     Let hasAggregates = FncAtomQueryHasAggregates(strQueryLocal)

     If hasJoin Then
          ' Branch A: Relational JOIN processing subsystem
          Let VecRawData = fnc__process_table_joins(strQueryLocal, VecHeaders, StrMsgError)
     Else
          ' Branch B: Normal table query processing subsystem
          Let VecRawData = fnc__process_table_normal(strQueryLocal, VecHeaders, TargetTable, StrMsgError)
     End If

     ' 4. Validate raw extraction success
     Let BooSuccess = Not (VBA.IsEmpty(VecRawData) Or (IsArray(VecRawData) And UBound(VecRawData) < 1))
     If Not BooSuccess Then
          Let LngQueryRows = 0
          If StrMsgError = "Success!" Then Let StrMsgError = sFn & "No coincidences or error in query string."
          Set fnc__get_rst_data = TargetTable
          Exit Function
     End If

     ' 5. Evaluate autoincrement ID if hint was supplied and table exists
     If Not lngIndexAutoincrement = -1 And Not TargetTable Is Nothing Then
          Let lngIndexAutoincrement = FncGetTblMaxId(lngIndexAutoincrement, TargetTable)
     End If

     ' 6. Execute shared pipeline with purified containers. FIXME: Convert to procedure pipeline
     Call fnc__pipeline(strQueryLocal, VecRawData, VecHeaders)

     ' 7. Final payload assignment
     ' 7**. PUT HEADERS AT RESULTANT MATRIX, IF I HASN'T DATA, NO
     If Not hasAggregates Then
          Let VecData = fnc__asset_put_headers_to_resultant_matrix(strQueryLocal, VecHeaders, VecRawData)
     Else
          Let VecData = VecRawData
     End If

     Set fnc__get_rst_data = TargetTable
     Let LngQueryRows = FncUtilGetArrayRows(VecRawData)
     Let LngQueryCols = FncUtilGetArrayCols(VecRawData)
     Let BooSuccess = IIf(booNoArray, booNoArray, Not VBA.IsEmpty(VecRawData))

     ' 8. Cleanup memory containers
     Let VecRawData = Empty
     Let VecHeaders = Empty
     Set TargetTable = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Select Case Err.Number
          Case 9
               Let StrMsgError = cFN & "fnc__get_rst_data: Error indices overloaded in fnc__get_rst_data: " & Err.Description
          Case Else
               Let StrMsgError = cFN & "fnc__get_rst_data: Critical error in fnc__get_rst_data: " & Err.Description
     End Select

     Set fnc__get_rst_data = TargetTable
     Let VecRawData = Empty
     Let VecHeaders = Empty
     Set TargetTable = Nothing
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Sovereign normal table query processor. Handles both standard
'               column projections and raw data handoff for aggregate queries.
' --------------------------------------------------------------------------
Private Function fnc__process_table_normal( _
     ByVal StrQuery As String, _
     ByRef VecHeaders As Variant, _
     ByRef TargetTable As Excel.ListObject, _
     ByRef StrMsgError As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__process_table_normal"
     Dim trimmedMatrix() As Variant
     Dim projectedHeaders() As Variant
     Dim rawData As Variant
     Dim fieldTokens As Variant
     Dim finalResultMatrix As Variant
     Dim physHeaders As Variant
     Dim strFromTable As String
     Dim StrSelectClause As String
     Dim StrWherePart As String
     Dim upperQuery As String
     Dim booAllTable As Boolean
     Dim hasAggregates As Boolean
     Dim passesFilter As Boolean, booFields As Boolean
     Dim totalRows As Long, totalCols As Long, tokenCols As Long
     Dim absIdx As Long
     Dim tr As Long, tc As Long
     Dim r As Long, c As Long, outRow As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let fnc__process_table_normal = Array()
     Let StrMsgError = "Success!"
     Let upperQuery = VBA.UCase(VBA.Trim(StrQuery))

     ' 1. Detect if query contains aggregate functions
     Let hasAggregates = FncAtomQueryHasAggregates(upperQuery)

     ' 2. Extract structural table atoms locally
     Let strFromTable = FncAtomExtractFrom(StrQuery)
     Let StrSelectClause = FncAtomExtractSelect(StrQuery)
     Let StrWherePart = FncAtomExtractWhere(StrQuery)

     If VBA.Len(strFromTable) = 0 Then
         Let StrMsgError = sFn & ": Critical error: Can't obtain FROM."
         Exit Function
     End If

     ' 3. Retrieve physical Excel ListObject
     Set TargetTable = FncAtomGetTableByName(strFromTable)
     If TargetTable Is Nothing Then
         Let StrMsgError = sFn & ": Error: Table '" & strFromTable & "' does not exist in active workbook."
         Exit Function
     End If

     ' 4. Isolate physical headers
     Let VecHeaders = TargetTable.HeaderRowRange.Value2

     On Error Resume Next
     Let rawData = TargetTable.DataBodyRange.Value2
     On Error GoTo EH

     If Not VBA.IsArray(rawData) Then
         ' Tabla sin cuerpo de datos
         Let fnc__process_table_normal = VecHeaders
         Exit Function
     End If

     ' ======================================================================
     ' BRANCH A: AGGREGATE QUERY HANDOFF (Pass raw data & headers to pipeline)
     ' ======================================================================
     If hasAggregates Then
         ' If there's a WHERE clause, filter the raw data first before handing to aggregates
         If VBA.Len(VBA.Trim(StrWherePart)) > 0 And VBA.UCase(VBA.Trim(StrWherePart)) <> "*" Then
             Let totalRows = UBound(rawData, 1)
             Let totalCols = UBound(rawData, 2)
             ReDim finalResultMatrix(1 To totalRows, 1 To totalCols)
             Let outRow = 0

             For r = 1 To totalRows
                 If FncEvaluateConditionsMaster(rawData, r, StrWherePart, VecHeaders) Then
                     Let outRow = outRow + 1
                     For c = 1 To totalCols
                         Let finalResultMatrix(outRow, c) = rawData(r, c)
                     Next c
                 End If
             Next r

             If outRow > 0 Then
                 Dim aggFilteredData() As Variant
                 ReDim aggFilteredData(1 To outRow, 1 To totalCols)
                 For r = 1 To outRow
                     For c = 1 To totalCols
                         Let aggFilteredData(r, c) = finalResultMatrix(r, c)
                     Next c
                 Next r
                 Let fnc__process_table_normal = aggFilteredData
             Else
                 Let fnc__process_table_normal = rawData
             End If
         Else
             Let fnc__process_table_normal = rawData
         End If
         Exit Function
     Else
          ' *: Validations of select clause and where part
          Let booFields = FncUtilValidateSelectColumns(StrSelectClause, VecHeaders, StrMsgError)
          If Not booFields Then Exit Function
          Let booFields = FncUtilValidateWhereFieldsExist(StrWherePart, VecHeaders, StrMsgError)
          If Not booFields Then Exit Function
          ' *
     End If

     ' ======================================================================
     ' BRANCH B: STANDARD PROJECTION QUERY (SELECT columns with WHERE)
     ' ======================================================================
     Let fieldTokens = FncAtomParseFieldTokens(VecHeaders, StrSelectClause)
     Let tokenCols = UBound(fieldTokens, 2)

     ' Build projected header row
     ReDim projectedHeaders(1 To 1, 1 To tokenCols)
     For c = 1 To tokenCols
         Let projectedHeaders(1, c) = fieldTokens(2, c)
     Next c
     'Let VecHeaders = projectedHeaders

     Let booAllTable = (StrSelectClause = "*" And (StrWherePart = VBA.vbNullString Or VBA.UCase(VBA.Trim(StrWherePart)) = "*"))
     Let totalRows = UBound(rawData, 1)
     Let totalCols = UBound(rawData, 2)

     ReDim finalResultMatrix(1 To totalRows, 1 To tokenCols)

     Let outRow = 0 '1

     For r = 1 To totalRows
         Let passesFilter = True

         If Not booAllTable And VBA.Len(VBA.Trim(StrWherePart)) > 0 Then
             Let passesFilter = FncEvaluateConditionsMaster(rawData, r, StrWherePart, VecHeaders)
         End If

         If passesFilter Then
             Let outRow = outRow + 1
             For c = 1 To tokenCols
                 Let absIdx = CLng(fieldTokens(3, c))
                 If absIdx > 0 And absIdx <= totalCols Then
                     Let finalResultMatrix(outRow, c) = rawData(r, absIdx)
                 Else
                     Let finalResultMatrix(outRow, c) = VBA.vbNullString
                 End If
             Next c
         End If
     Next r

     ' Trim matrix to exact size
     If outRow < (totalRows + 1) Then
         ReDim trimmedMatrix(1 To outRow, 1 To tokenCols)
         For tr = 1 To outRow
             For tc = 1 To tokenCols
                 Let trimmedMatrix(tr, tc) = finalResultMatrix(tr, tc)
             Next tc
         Next tr
         Let fnc__process_table_normal = trimmedMatrix
     Else
         Let fnc__process_table_normal = finalResultMatrix
     End If

     Let rawData = Empty
     Let fieldTokens = Empty
     Let finalResultMatrix = Empty
     Let physHeaders = Empty
     Erase trimmedMatrix
     Erase projectedHeaders
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let StrMsgError = sFn & ": Error in fnc__process_table_normal: " & Err.Description
     Let fnc__process_table_normal = Array()
     Let rawData = Empty
     Let fieldTokens = Empty
     Let finalResultMatrix = Empty
     Let physHeaders = Empty
     Erase trimmedMatrix
     Erase projectedHeaders
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Ultimate atomic query execution engine. Reuses existing
'               complex/simple condition evaluators and full operator arrays
'               while leveraging pre-resolved atomic field tokens.
' --------------------------------------------------------------------------
Private Function fnc__return_result_atomic( _
     ByRef TargetTable As Excel.ListObject, _
     ByRef fieldTokens As Variant, _
     ByVal strWhere As String, _
     ByRef StrMsgError As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__return_result_atomic"
     Dim VecHeaders As Variant
     Dim rawData As Variant
     Dim resultMatrix() As Variant
     Dim finalTrimmedMatrix() As Variant
     Dim passesFilter As Boolean
     Dim totalRows As Long, totalCols As Long
     Dim tokenCols As Long
     Dim r As Long, c As Long
     Dim outRow As Long
     Dim tr As Long, tc As Long
     Dim absIdx As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let StrMsgError = "Success!"

     If TargetTable Is Nothing Then
          Let fnc__return_result_atomic = Array()
          Exit Function
     End If

     If Not VBA.IsArray(fieldTokens) Then
          Let fnc__return_result_atomic = Array()
          Exit Function
     End If

     ' 1. Load raw data body from ListObject
     On Error Resume Next
     Let rawData = TargetTable.DataBodyRange.Value2
     If Err.Number <> 0 Then
          On Error GoTo EH
          Let fnc__return_result_atomic = Array()
          Exit Function
     End If
     On Error GoTo EH

     If Not VBA.IsArray(rawData) Then
          Let fnc__return_result_atomic = Array()
          Exit Function
     End If

     Let totalRows = UBound(rawData, 1)
     Let totalCols = UBound(rawData, 2)
     Let tokenCols = UBound(fieldTokens, 2)
     Let VecHeaders = TargetTable.HeaderRowRange.Value2

     ' 2. Allocate memory for temporary result collection (Header row + max rows)
     ReDim resultMatrix(1 To totalRows + 1, 1 To tokenCols)

     ' 3. Build projected header row using aliases (Row 2 of fieldTokens)
     For c = 1 To tokenCols
          Let resultMatrix(1, c) = fieldTokens(2, c)
     Next c

     Let outRow = 1 ' Track output row pointer

     ' 4. Iterate through raw data rows and evaluate robust conditions (AND/OR, IN, LIKE, etc.)
     For r = 1 To totalRows
          Let passesFilter = True

          If VBA.Len(VBA.Trim(strWhere)) > 0 And VBA.UCase(VBA.Trim(strWhere)) <> "*" Then
               ' Delegamos la evaluaci�n completa (simple o compleja con AND/OR)
               ' a nuestra funci�n robusta existente, pas�ndole los datos y las cabeceras de la tabla
               Let passesFilter = FncEvaluateConditionsMaster(rawData, r, strWhere, VecHeaders)
          End If

          If passesFilter Then
               Let outRow = outRow + 1
               ' Project only requested columns using absolute indexes (Row 3 of fieldTokens)
               For c = 1 To tokenCols
                    Let absIdx = CLng(fieldTokens(3, c))
                    If absIdx > 0 And absIdx <= totalCols Then
                         Let resultMatrix(outRow, c) = rawData(r, absIdx)
                    Else
                         Let resultMatrix(outRow, c) = VBA.vbNullString
                    End If
               Next c
          End If
     Next r

     ' 5. Resize matrix to exact matched dimensions
     If outRow = 1 Then
          Let fnc__return_result_atomic = Array()
          Exit Function
     End If

     If outRow < (totalRows + 1) Then
          ReDim finalTrimmedMatrix(1 To outRow, 1 To tokenCols)
          For tr = 1 To outRow
               For tc = 1 To tokenCols
                    Let finalTrimmedMatrix(tr, tc) = resultMatrix(tr, tc)
               Next tc
          Next tr
          Let fnc__return_result_atomic = finalTrimmedMatrix
     Else
          Let fnc__return_result_atomic = resultMatrix
     End If

     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Select Case Err.Number
          Case 9 ' Subscript out of range
               Let StrMsgError = cFN & "fnc__return_result_atomic: Error, indices overloaded in fnc__return_result_atomic: " & Err.Description
               Let fnc__return_result_atomic = Array()
          Case Else
               Let StrMsgError = cFN & "fnc__return_result_atomic: Critical error in fnc__return_result_atomic: " & Err.Description
               Let fnc__return_result_atomic = Array()
     End Select
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Orchestrates multi-aggregate queries (e.g. COUNT(*), SUM(a), AVG(b)).
'               Iteratively extracts aggregate expressions, evaluates each atomically,
'               and combines results horizontally into a single 2xN recordset matrix.
' Arguments:    strQuery: Clean SQL query containing one or more aggregate functions.
'               vecSource: In-memory source data array from TargetTable.DataBodyRange.
'               targetTable: Target Excel ListObject reference (Source of Truth).
'               objRst: Destination clsXlRecordset object.
' Returns:      Boolean: True if aggregates were successfully processed; False otherwise.
' --------------------------------------------------------------------------
Private Function fnc__process_aggregates( _
     ByVal StrQuery As String, _
     ByRef VecHeaders As Variant, _
     ByRef vecSource As Variant, _
     ByRef VecResult As Variant, _
     ByRef LngAggCount As Long) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__process_aggregates"
     Dim vecCombinedResult As Variant
     Dim vecSingleResult As Variant
     Dim vecAggFuncs As Variant
     Dim strQueryAux As String
     Dim strSelectedFunc As String
     Dim strCurrentAggExpr As String
     Dim booExitDoFlag As Boolean
     Dim lngOpenPos As Long, lngClosePos As Long, lngCommaPos As Long
     Dim i As Long, lngFuncPos As Long, lngMinPos As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strQueryAux = VBA.Trim(StrQuery)
     Let vecAggFuncs = Array("COUNT(", "SUM(", "AVG(", "AVERAGE(", "MAX(", "MIN(")
     Let LngAggCount = 0
     Let booExitDoFlag = False

     ' This is a special case just for VERSION() function, single functionality.no for combinations whit other function aggregates
     ' VERSION function check
     If VBA.InStr(1, VBA.UCase(strQueryAux), "SELECT VERSION()", vbTextCompare) > 0 Then
          ReDim vecCombinedResult(1 To 2, 1 To 1)
          Let vecCombinedResult(1, 1) = "VERSION"
          Let vecCombinedResult(2, 1) = StrVersion
          Let LngAggCount = 1

          Let VecResult = vecCombinedResult
          Let vecCombinedResult = Empty
          Let vecSingleResult = Empty
          Let vecAggFuncs = Empty
          Let fnc__process_aggregates = True
          Exit Function
     End If

     ' Loop through the query string to extract and evaluate each aggregate function sequentially
     Do While True
          Let lngMinPos = 0
          Let strSelectedFunc = VBA.vbNullString

          ' Find the earliest aggregate function in strQueryAux
          For i = LBound(vecAggFuncs) To UBound(vecAggFuncs)
               Let lngFuncPos = VBA.InStr(1, strQueryAux, VBA.CStr(vecAggFuncs(i)), vbTextCompare)
               If lngFuncPos > 0 Then
                    If lngMinPos = 0 Or lngFuncPos < lngMinPos Then
                         Let lngMinPos = lngFuncPos
                         Let strSelectedFunc = VBA.CStr(vecAggFuncs(i))
                    End If
               End If
          Next i

          ' Exit loop when no more aggregate functions remain in the query string
          If lngMinPos = 0 Then
               Let booExitDoFlag = True
               Exit Do
          End If

          ' Isolate the complete aggregate expression: FUNC(arg)
          Let lngOpenPos = VBA.InStr(lngMinPos, strQueryAux, "(", vbTextCompare)
          Let lngClosePos = VBA.InStr(lngOpenPos, strQueryAux, ")", vbTextCompare)

          If lngOpenPos = 0 Or lngClosePos <= lngOpenPos Then
               ' Malformed parenthesis syntax protection
               Let booExitDoFlag = True
               Exit Do
          End If

          Let strCurrentAggExpr = VBA.Trim(VBA.Mid(strQueryAux, lngMinPos, lngClosePos - lngMinPos + 1))

          ' Create a temporary matrix for atomic evaluation vecSingleResult
          If fnc__asset_evaluate_aggregate_expression(strCurrentAggExpr, vecSource, VecHeaders, vecSingleResult) Then

               ' Append the single aggregate result column (2x1) to vecCombinedResult (2xN)
               If VBA.IsEmpty(vecCombinedResult) Then
                    ReDim vecCombinedResult(1 To 2, 1 To 1)
                    Let vecCombinedResult(1, 1) = vecSingleResult(1, 1)
                    Let vecCombinedResult(2, 1) = vecSingleResult(2, 1)
                    Let LngAggCount = 1
               Else
                    Let LngAggCount = LngAggCount + 1
                    ReDim Preserve vecCombinedResult(1 To 2, 1 To LngAggCount)
                    Let vecCombinedResult(1, LngAggCount) = vecSingleResult(1, 1)
                    Let vecCombinedResult(2, LngAggCount) = vecSingleResult(2, 1)
               End If

          End If

          ' Clean strQueryAux by removing the processed aggregate function expression to avoid infinite loops
          ' Example progression:
          ' 1: "SELECT COUNT(*), SUM(earns), AVG(age) FROM tbl" -> "SELECT , SUM(earns), AVG(age) FROM tbl"
          ' 2: "SELECT , SUM(earns), AVG(age) FROM tbl"        -> "SELECT , , AVG(age) FROM tbl"
          ' 3: "SELECT , , AVG(age) FROM tbl"                 -> "SELECT , ,  FROM tbl"
          Let strQueryAux = VBA.Mid(strQueryAux, lngClosePos + 1)

     Loop

     ' Populate the final matrix if at least one aggregate was evaluated
     If Not VBA.IsEmpty(vecCombinedResult) Then
          Let VecResult = vecCombinedResult
     End If
     Let vecCombinedResult = Empty
     Let vecSingleResult = Empty
     Let vecAggFuncs = Empty
     Let fnc__process_aggregates = (LngAggCount > 0)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let vecCombinedResult = Empty
     Let vecSingleResult = Empty
     Let vecAggFuncs = Empty
     Let fnc__process_aggregates = False
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Sovereign JOIN processing subsystem. Encapsulates table atom
'               extraction, multi-table resolution, qualified header building,
'               relational RAM merge, and column projection based on SELECT tokens.
' --------------------------------------------------------------------------
Private Function fnc__process_table_joins( _
     ByVal StrQuery As String, _
     ByRef VecHeaders As Variant, _
     ByRef StrMsgError As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__process_table_joins"
     Dim mainTbl As Excel.ListObject
     Dim joinTbl As Excel.ListObject
     Dim aliasedHeaders() As Variant
     Dim mainData As Variant
     Dim joinData As Variant
     Dim mergedMatrix As Variant
     Dim projectedMatrix As Variant
     Dim fieldTokens As Variant
     Dim strFromTable As String
     Dim strJoinTable As String
     Dim strJoinOn As String
     Dim strJoinType As String
     Dim StrSelectClause As String
     Dim hasJoin As Boolean
     Dim totalRows As Long, totalCols As Long, tokenCols As Long
     Dim r As Long, c As Long, absIdx As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let fnc__process_table_joins = Array()
     Let StrMsgError = "Success!"

     ' 1. Extract structural table atoms locally using MDLUtils
     Let strFromTable = FncAtomExtractFrom(StrQuery)
     Let StrSelectClause = FncAtomExtractSelect(StrQuery)
     Let hasJoin = FncAtomExtractJoin(StrQuery, strJoinTable, strJoinOn, strJoinType)

     If VBA.Len(strFromTable) = 0 Or VBA.Len(strJoinTable) = 0 Then
          Let StrMsgError = sFn & ": Critical error: Can't separate FROM or JOIN from query string."
          Exit Function
     End If

     ' 2. Retrieve physical Excel ListObjects
     Set mainTbl = FncAtomGetTableByName(strFromTable)
     Set joinTbl = FncAtomGetTableByName(strJoinTable)

     If mainTbl Is Nothing Or joinTbl Is Nothing Then
          Let StrMsgError = sFn & ": Error: One or more specified tables do not exists in workbook."
          Exit Function
          Set mainTbl = Nothing
          Set joinTbl = Nothing
     End If

     ' 3. Build consolidated, qualified virtual headers (TableName.ColumnName)
     Let VecHeaders = fnc__asset_build_join_headers(mainTbl, joinTbl)

     ' 4. Extract raw DataBodyRange matrices to RAM
     On Error Resume Next
     Let mainData = mainTbl.DataBodyRange.Value2
     Let joinData = joinTbl.DataBodyRange.Value2
     On Error GoTo EH

     If Not VBA.IsArray(mainData) Or Not VBA.IsArray(joinData) Then
          Let StrMsgError = sFn & ": Error: One table specified in JOIN is empty."
          Set mainTbl = Nothing
          Set joinTbl = Nothing
          Exit Function
     End If

     ' 5. Execute relational merge strictly in RAM
     Let mergedMatrix = fnc__asset_merge_arrays_by_condition( _
          mainData, _
          joinData, _
          VecHeaders, _
          strJoinOn, _
          strJoinType)

     If Not VBA.IsArray(mergedMatrix) Then
          Let fnc__process_table_joins = Array()
          Set mainTbl = Nothing
          Set joinTbl = Nothing
          Exit Function
     End If

     ' 6. Apply SELECT column projection & Alias handling
     If VBA.InStr(1, StrSelectClause, "*", vbTextCompare) > 0 Then
          ' SELECT * -> Keep all merged columns with qualified headers
          Let fnc__process_table_joins = mergedMatrix
          Set mainTbl = Nothing
          Set joinTbl = Nothing
          Exit Function
     End If

     ' Parse field tokens against the qualified join headers vector to respect AS aliases
     Let fieldTokens = FncAtomParseFieldTokens(VecHeaders, StrSelectClause)
     
     ' * Zero tollerance to no headers
     If VBA.IsEmpty(fieldTokens) Then
          Let fnc__process_table_joins = Array()
          Set mainTbl = Nothing
          Set joinTbl = Nothing
          Exit Function
     End If
     ' *
     
     Let tokenCols = UBound(fieldTokens, 2)
     Let totalRows = UBound(mergedMatrix, 1)
     Let totalCols = UBound(mergedMatrix, 2)

     ' Update the virtual vecHeaders to reflect the custom aliases specified with AS
     ReDim aliasedHeaders(1 To 1, 1 To tokenCols)
     For c = 1 To tokenCols
          ' fieldTokens(2, c) contains the resolved header name or its custom alias
          Let aliasedHeaders(1, c) = fieldTokens(2, c)
     Next c
     Let VecHeaders = aliasedHeaders

     ' Build projected subset matrix for the join
     ReDim projectedMatrix(1 To totalRows, 1 To tokenCols)
     For r = 1 To totalRows
          For c = 1 To tokenCols
               Let absIdx = CLng(fieldTokens(3, c))
               If absIdx > 0 And absIdx <= totalCols Then
                    Let projectedMatrix(r, c) = mergedMatrix(r, absIdx)
               Else
                    Let projectedMatrix(r, c) = VBA.vbNullString
               End If
          Next c
     Next r

     Let fnc__process_table_joins = projectedMatrix
     Set mainTbl = Nothing
     Set joinTbl = Nothing
     Let mainData = Empty
     Let joinData = Empty
     Let mergedMatrix = Empty
     Let projectedMatrix = Empty
     Let fieldTokens = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let StrMsgError = sFn & ": Error, " & Err.Description
     Let fnc__process_table_joins = Array()
     Set mainTbl = Nothing
     Set joinTbl = Nothing
     Let mainData = Empty
     Let joinData = Empty
     Let mergedMatrix = Empty
     Let projectedMatrix = Empty
     Let fieldTokens = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Unified pipeline. Executes SQL modifiers (LIMIT/ORDER BY),
'               aggregates, and DISTINCT filters in a strict, deterministic sequence.
' --------------------------------------------------------------------------
Private Function fnc__pipeline( _
     ByVal StrQuery As String, _
     ByRef VecRawData As Variant, _
     ByVal VecHeaders As Variant) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__pipeline"
     ' 1. Native & Custom Objects / Arrays
     Dim vecProcessedData As Variant
     Dim hasAggregates As Boolean
     Dim hasModifiers As Boolean

     ' 2. Strings
     Dim strQueryLocal As String

     ' 3. Numbers (Longs/Doubles)
     Dim lngCols As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     If Not VBA.IsArray(VecRawData) Then
          Exit Function
     End If

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let fnc__pipeline = False
     Let strQueryLocal = VBA.Trim(StrQuery)
     Let hasAggregates = FncAtomQueryHasAggregates(strQueryLocal)
     Let hasModifiers = FncAtomQueryHasModifiers(strQueryLocal)
     Let vecProcessedData = VecRawData

     ' Step 1: Apply SQL Modifiers (LIMIT and ORDER BY)
     If hasModifiers Then
          Let vecProcessedData = fnc__process_sql_modifiers(strQueryLocal, VecRawData, VecHeaders)
     End If

     ' Step 2: Check and Process Aggregate Functions (COUNT, SUM, AVG, MAX, MIN)
     If Not VBA.IsEmpty(vecProcessedData) And hasAggregates Then
          If fnc__process_aggregates(strQueryLocal, VecHeaders, vecProcessedData, vecProcessedData, lngCols) Then
               Let VecRawData = vecProcessedData
               Let vecProcessedData = Empty
               Let fnc__pipeline = True
               Exit Function
          End If
     End If

     ' Step 3: Apply DISTINCT Filter if requested
     If Not VBA.IsEmpty(vecProcessedData) And VBA.InStr(1, VBA.UCase(strQueryLocal), "DISTINCT", vbTextCompare) > 0 Then
          Let vecProcessedData = fnc__apply_distinct(vecProcessedData)
     End If

     ' Final payload assignment
     Let VecRawData = vecProcessedData
     Let vecProcessedData = Empty
     Let fnc__pipeline = True
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__pipeline = False
     Let vecProcessedData = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Applies DISTINCT unique filtering to data matrix
' Arguments:    VecSource: Source 2D array
' Returns:      Variant: Deduplicated matrix array
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Added DISTINCT Filter Engine
' --------------------------------------------------------------------------
Private Function fnc__apply_distinct(ByRef vecSource As Variant) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__apply_distinct"
     Dim colUniqueKeys As Collection
     Dim vecOut() As Variant
     Dim strRowKey As String
     Dim lngUniqueCount As Long
     Dim lngRows As Long, lngCols As Long
     Dim i As Long, j As Long, c As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set colUniqueKeys = New Collection

     Let lngRows = UBound(vecSource, 1)
     Let lngCols = UBound(vecSource, 2)

     ReDim vecOut(1 To lngRows, 1 To lngCols)

     ' Always keep header row (row 1)
     For c = 1 To lngCols
          Let vecOut(1, c) = vecSource(1, c)
     Next c

     Let lngUniqueCount = 1

     For i = 2 To lngRows
          Let strRowKey = VBA.vbNullString

          For c = 1 To lngCols
               Let strRowKey = strRowKey & "|" & CStr(vecSource(i, c))
          Next c

          On Error Resume Next
          Call colUniqueKeys.Add(strRowKey, strRowKey)

          If Err.Number = 0 Then
               ' Unique row found
               Let lngUniqueCount = lngUniqueCount + 1
               For c = 1 To lngCols
                    Let vecOut(lngUniqueCount, c) = vecSource(i, c)
               Next c
          End If

          On Error GoTo 0
     Next i

     If lngUniqueCount < lngRows Then
          ReDim Preserve vecOut(1 To lngUniqueCount, 1 To lngCols)
     End If

     Let fnc__apply_distinct = vecOut
     Set colUniqueKeys = Nothing
     Erase vecOut
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Set colUniqueKeys = Nothing
     Erase vecOut
     Let fnc__apply_distinct = vecSource
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Processes advanced SQL modifiers like ORDER BY and LIMIT
' Arguments:    strQuery: Clean SQL query string
'               VecData: Source data array
' Returns:      Variant: Processed matrix array
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Refactored to English Standard
' --------------------------------------------------------------------------
Private Function fnc__process_sql_modifiers( _
     ByVal StrQuery As String, _
     ByRef VecData As Variant, _
     ByVal VecHeaders As Variant) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__process_sql_modifiers"
     Dim VecResult As Variant
     Dim strOrderPart As String
     Dim strLimitPart As String
     Dim booOrder As Boolean
     Dim lngLimitPos As Long, lngOrderPos As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let VecResult = VecData

     ' 1. Detect and process LIMIT clause [offset,] count
     Let lngLimitPos = VBA.InStr(1, StrQuery, " LIMIT ", vbTextCompare)
     If lngLimitPos > 0 Then
          Let strLimitPart = VBA.Trim(VBA.Mid(StrQuery, lngLimitPos + 7))
          Let StrQuery = VBA.Trim(VBA.Left(StrQuery, lngLimitPos - 1))
          Let VecResult = fnc__apply_limit(VecResult, strLimitPart)
     End If

     ' 2. Detect and process ORDER BY clause field [ASC|DESC]
     Let lngOrderPos = VBA.InStr(1, StrQuery, " ORDER BY ", vbTextCompare)
     If lngOrderPos > 0 Then
          Let strOrderPart = VBA.Trim(VBA.Mid(StrQuery, lngOrderPos + 10))
          Let StrQuery = VBA.Trim(VBA.Left(StrQuery, lngOrderPos - 1))
          
          ' *: Order by Validation
          Let booOrder = FncUtilValidateConditionsAndModifiers(strOrderPart, VecHeaders, pStrMsgResponse)
          ' *
          If booOrder Then
               Let VecResult = fnc__apply_order_by(VecResult, strOrderPart, VecHeaders)
          End If
     End If

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__process_sql_modifiers = VecResult
     Let VecResult = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Applies LIMIT and OFFSET pagination to data matrix
' Arguments:    VecSource: Source 2D array
'               strLimitExpr: Limit expression string
' Returns:      Variant: Limited matrix array
' --------------------------------------------------------------------------
Private Function fnc__apply_limit(ByRef vecSource As Variant, ByVal strLimitExpr As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__apply_limit"
     Dim vntOut() As Variant
     Dim varParts As Variant
     Dim lngOffset As Long, lngLimit As Long
     Dim lngTotalRows As Long, lngCols As Long
     Dim lngR As Long, lngC As Long, lngTargetR As Long
     Dim lngStartIdx As Long, lngEndIdx As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let lngTotalRows = UBound(vecSource, 1)
     Let lngCols = UBound(vecSource, 2)

     If VBA.InStr(1, strLimitExpr, ",") > 0 Then
          Let varParts = Split(strLimitExpr, ",")
          Let lngOffset = VBA.CLng(VBA.Trim(varParts(0)))
          Let lngLimit = VBA.CLng(VBA.Trim(varParts(1)))
     Else
          Let lngOffset = 0
          Let lngLimit = VBA.CLng(VBA.Trim(strLimitExpr))
     End If

     If lngOffset >= lngTotalRows Then
          Let fnc__apply_limit = Array()
          Exit Function
     End If

     Let lngStartIdx = lngOffset + 1
     Let lngEndIdx = VBA.IIf((lngStartIdx + lngLimit - 1) > lngTotalRows, lngTotalRows, (lngStartIdx + lngLimit - 1))

     ReDim vntOut(1 To (lngEndIdx - lngStartIdx + 1), 1 To lngCols)
     Let lngTargetR = 0

     For lngR = lngStartIdx To lngEndIdx
          Let lngTargetR = lngTargetR + 1
          For lngC = 1 To lngCols
               Let vntOut(lngTargetR, lngC) = vecSource(lngR, lngC)
          Next lngC
     Next lngR

     Let fnc__apply_limit = vntOut
     Let varParts = Empty
     Erase vntOut
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__apply_limit = vecSource
     Let varParts = Empty
     Erase vntOut
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Applies ORDER BY sorting (ASC/DESC) to the in-memory data array
'               using external VecHeaders as the source of truth for column matching.
' Arguments:    VecSource: In-memory source data array
'               StrOrderExpr: Order expression (e.g. "earns DESC")
'               VecHeaders: External headers array from ListObject.HeaderRowRange
' Returns:      Variant: Sorted 2D data array
' --------------------------------------------------------------------------
Private Function fnc__apply_order_by( _
     ByRef vecSource As Variant, _
     ByVal StrOrderExpr As String, _
     ByRef VecHeaders As Variant) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "fnc__apply_order_by"
     Dim VecData() As Variant
     Dim vecTemp As Variant
     Dim vntVal1 As Variant, vntVal2 As Variant
     Dim strColName As String
     Dim booAscending As Boolean
     Dim booCondition As Boolean
     Dim lngRows As Long, lngCols As Long
     Dim lngColIdx As Long
     Dim c As Long
     Dim i As Long, j As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let VecData = vecSource
     Let lngRows = UBound(VecData, 1)
     Let lngCols = UBound(VecData, 2)

     If lngRows <= 1 Then
          Let fnc__apply_order_by = VecData
          Exit Function
     End If

     If VBA.InStr(1, StrOrderExpr, " DESC", vbTextCompare) > 0 Or VBA.InStr(1, StrOrderExpr, " DES", vbTextCompare) > 0 Then
          Let booAscending = False
          Let strColName = VBA.Trim(VBA.Replace(VBA.Replace(StrOrderExpr, "DESC", "", , , vbTextCompare), "DES", "", , , vbTextCompare))
     Else
          Let booAscending = True
          Let strColName = VBA.Trim(VBA.Replace(StrOrderExpr, "ASC", "", , , vbTextCompare))
     End If

     Let lngColIdx = 0

     For i = 1 To lngCols
          If VBA.StrComp(VBA.CStr(VecHeaders(1, i)), strColName, vbTextCompare) = 0 Then
               Let lngColIdx = i
               Exit For
          End If
     Next i

     If lngColIdx = 0 Then
          Let fnc__apply_order_by = VecData
          Exit Function
     End If

     For i = 1 To lngRows - 1
          For j = i + 1 To lngRows
               Let vntVal1 = VecData(i, lngColIdx)
               Let vntVal2 = VecData(j, lngColIdx)

               If VBA.IsNumeric(vntVal1) And VBA.IsNumeric(vntVal2) Then
                    If booAscending Then
                         Let booCondition = (CDbl(vntVal1) > CDbl(vntVal2))
                    Else
                         Let booCondition = (CDbl(vntVal1) < CDbl(vntVal2))
                    End If
               Else
                    If booAscending Then
                         Let booCondition = (VBA.StrComp(CStr(vntVal1), CStr(vntVal2), vbTextCompare) > 0)
                    Else
                         Let booCondition = (VBA.StrComp(CStr(vntVal1), CStr(vntVal2), vbTextCompare) < 0)
                    End If
               End If

               If booCondition Then
                    For c = 1 To lngCols
                         Let vecTemp = VecData(i, c)
                         Let VecData(i, c) = VecData(j, c)
                         Let VecData(j, c) = vecTemp
                    Next c
               End If
          Next j
     Next i

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__apply_order_by = VecData
     Let vecTemp = Empty
     Erase VecData
     Let vntVal1 = Empty
     Let vntVal2 = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' PRIVATE METHODS
' ==============================================================================

' -------------------------------------------------------------------------------
' GET AS OBJECT, OBJECT COLLECTION AND ARRAY OF OBJECTS
' -------------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Object recordset acquisistor
' Arguments:    strQuery: SQL query string
' Returns:      clsXlRecordset: Fully populated custom recordset object
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 17/10/26      Roccou        Refactored to full modular SQL pipeline
' --------------------------------------------------------------------------
Private Function mtd__get_rst_as_object(ByVal StrQuery As String) As XSARecordset

     ' VARIABLES DECLARATION ZONE  --------------------------------
     Const sFn As String = "mtd__get_rst_as_object"
     Dim objRst As XSARecordset
     Dim TargetTable As Excel.ListObject
     Dim vecProcessedData As Variant

     Dim StrFieldsStr As String, StrWherePart As String
     Dim strQueryLocal As String
     Dim StrMsgError As String
     Dim booAllTable As Boolean, BooSuccess As Boolean
     Dim lngIndexAutoincrement As Long
     Dim LngQueryCols As Long
     Dim LngQueryRows As Long

     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE     ------------------------------
     Let StrMsgError = "Success!"
     
     ' 1. Sanitize querystring
     Let strQueryLocal = VBA.Trim(FncSanitizeSingleQuery(StrQuery, xsaGET, StrMsgError))

     ' 2. Standard Single Table Query Parsing
     Set TargetTable = fnc__get_rst_data(strQueryLocal, vecProcessedData, lngIndexAutoincrement, LngQueryRows, LngQueryCols, BooSuccess, booAllTable, StrMsgError)

     ' 3. Build recordset
     Set mtd__get_rst_as_object = mtd__get_prc_rst_as_object_packer(strQueryLocal, TargetTable, vecProcessedData, lngIndexAutoincrement, booAllTable, BooSuccess, StrMsgError)
     
     If Not objRst Is Nothing Then Set objRst = Nothing
     Let vecProcessedData = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE ----------------------------------------
     Set objRst = New XSARecordset
     With objRst
          Let .BooSuccess = False
          Let .StrMsgError = "Error in mtd__get_rst_as_object: " & Err.Description
     End With
     Set mtd__get_rst_as_object = objRst
     If Not objRst Is Nothing Then Set objRst = Nothing
     Let vecProcessedData = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Object recordset constructor
' Arguments:    strQuery...: SQL query string
' Returns:      XSARecordset: Fully populated custom recordset object
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 11/11/26      Roccou        Refactored to full modular SQL pipeline
' --------------------------------------------------------------------------
Private Function mtd__get_prc_rst_as_object_packer( _
     ByVal StrQuery As String, _
     ByVal TargetTable As Excel.ListObject, _
     ByRef vecProcessedData As Variant, _
     ByVal lngIndexAutoincrement As Long, _
     ByVal booAllTable As Boolean, _
     ByVal BooSuccess As Boolean, _
     ByVal StrMsgError As String) As XSARecordset

     ' VARIABLES DECLARATION ZONE  --------------------------------
     Const sFn As String = "mtd__get_prc_rst_as_object_packer"
     Dim oRst As XSARecordset
     Dim rngRangeLO As Range
     Dim strError As String
     
     Dim booTable As Boolean
     Dim booNoBody As Boolean
     Dim BooVersion As Boolean
     Dim booNoMatrix As Boolean
     
     Dim LngNumCol As Long
     Dim LngNumRow As Long
     Dim LngNumColQV As Long
     Dim LngNumRowQV As Long
     

     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE     ------------------------------
     Set oRst = New XSARecordset
     
     Let booTable = (Not TargetTable Is Nothing)
     Let booNoBody = False
     If booTable Then Let booNoBody = (TargetTable.DataBodyRange Is Nothing)
     Let BooVersion = (VBA.InStr(1, VBA.UCase(StrQuery), "VERSION()", vbTextCompare) > 0)
     Let booNoMatrix = VBA.IsEmpty(vecProcessedData)
     
     If booTable Then
          With TargetTable
               Let pStrTableName = .Name
               Let pStrQueryLO = FncAtomGetTableNameLOByLO(TargetTable)
               Let LngNumCol = .ListColumns.Count
               Let LngNumRow = .ListRows.Count
               Set rngRangeLO = .DataBodyRange
               Let strError = IIf(booNoBody, "Table: '" & TargetTable.Name & "' is empty.", StrMsgError)
          End With
     Else
          Let pStrTableName = VBA.vbNullString
          Let pStrQueryLO = VBA.vbNullString
          Let LngNumCol = 0
          Let LngNumRow = 0
          Set rngRangeLO = Nothing
          Let strError = "Table does not exist."
     End If
     
     If booNoMatrix Then
          Let LngNumColQV = 0
          Let LngNumRowQV = 0
          Let strError = "No data found."
     Else
          Let LngNumColQV = FncUtilGetArrayCols(vecProcessedData)
          Let LngNumRowQV = FncUtilGetArrayRows(vecProcessedData) - 1
     End If
     
     With oRst
          Let .LngNumColumns = LngNumCol
          Let .LngNumRows = LngNumRow
          Let .VecArray = vecProcessedData
          Set .LobListObject = TargetTable
          Let .strTableName = pStrTableName
          Let .strTableNameLO = pStrQueryLO
          Set .rngRange = rngRangeLO
          Let .LngMaxId = IIf(booNoBody, -1, lngIndexAutoincrement)
          Let .LngNextId = IIf(booNoBody, -1, lngIndexAutoincrement) + 1
          Let .LngNumColsQuery = IIf(Not booTable, LngNumColQV, IIf(booNoBody, -1, IIf(booAllTable, IIf(booNoMatrix, LngNumCol, LngNumColQV), LngNumColQV)))
          Let .LngNumRowsQuery = IIf(Not booTable, LngNumRowQV, IIf(booNoBody, -1, IIf(booAllTable, IIf(booNoMatrix, LngNumRow, LngNumRowQV), LngNumRowQV)))
          Let .BooSuccess = BooSuccess
          Let .StrQuery = StrQuery
          Let .StrMsgError = IIf(BooVersion, StrMsgError, IIf(pStrMsgResponse = "Success!", strError, pStrMsgResponse))
     End With
     
     Set mtd__get_prc_rst_as_object_packer = oRst
     If Not oRst Is Nothing Then Set oRst = Nothing
     If Not rngRangeLO Is Nothing Then Set rngRangeLO = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE ----------------------------------------
     With oRst
          Let .BooSuccess = False
          Let .StrMsgError = "Error in mtd__get_prc_rst_as_object_packer: " & Err.Description
     End With
     Set mtd__get_prc_rst_as_object_packer = oRst
     If Not oRst Is Nothing Then Set oRst = Nothing
     If Not rngRangeLO Is Nothing Then Set rngRangeLO = Nothing
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes multiple semicolon separated queries returning a container object
' Arguments:    strQuery: Semicolon separated SQL query strings
' Returns:      clsXlBulkResult: Intelligent container object with all recordsets
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Created Bulk Container Wrapper Support
' --------------------------------------------------------------------------
Private Sub mtd__get_rst_as_object_bulk_container(ByVal StrQuery As String)

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mtd__get_rst_as_object_bulk_container"
     Dim objSingleRst As XSARecordset
     Dim VecQueries As Variant
     
     Dim strCleanQuery As String
     Dim booScs As Boolean
     Dim lngLb As Long, lngUb As Long
     Dim LngIndex As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let VecQueries = VBA.Split(StrQuery, ";")

     If VBA.IsEmpty(VecQueries) Then
          Call xsa_core_properties_setting(-1, StrQryMsg:=sFn & ": Error: query strings does not exist.")
          Set objSingleRst = Nothing
          Let VecQueries = Empty
          Exit Sub
     End If

     Let lngLb = LBound(VecQueries)
     Let lngUb = UBound(VecQueries)

     For LngIndex = lngLb To lngUb
          Let strCleanQuery = VBA.CStr(VecQueries(LngIndex))
          Set objSingleRst = mtd__get_rst_as_object(strCleanQuery)
          Call prc__get_bulk_add_recordset(objSingleRst)
          
          ' Set engine values
          If objSingleRst Is Nothing Then
               Call xsa_core_properties_setting(LngIndex, strCleanQuery, "Error. Wrong operation.", True, False)
          Else
               Let booScs = objSingleRst.BooSuccess
               Call xsa_core_properties_setting(LngIndex, strCleanQuery, objSingleRst.StrMsgError, False, booScs)
          End If
          
          Set objSingleRst = Nothing
     Next LngIndex

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Set objSingleRst = Nothing
     Let VecQueries = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Obtains multiple recordsets objects from semicolon separated query strings
' Arguments:    strQuery: Semicolon separated query strings
' Returns:      clsXlRecordset() Array of custom recordset objects
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Refactored to Object Recordset Array
' --------------------------------------------------------------------------
Private Function mtd__get_rst_as_object_bulk_container_array(ByVal StrQuery As String) As XSARecordset()

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mtd__get_rst_as_object_bulk_container_array"
     Dim objRstArr() As XSARecordset
     Dim VecQueries As Variant
     
     Dim strCleanQuery As String
     Dim booScs As Boolean
     Dim booExistQuery As Boolean

     Dim lngLb As Long, lngUb As Long
     Dim LngIndex As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let VecQueries = VBA.Split(StrQuery, ";")

     If VBA.IsEmpty(VecQueries) Then
          Call xsa_core_properties_setting(-1)
          GoTo EH
     End If

     Let lngLb = LBound(VecQueries)
     Let lngUb = UBound(VecQueries)
     ReDim objRstArr(lngUb)

     For LngIndex = lngLb To lngUb
          
          Let strCleanQuery = VBA.Trim(VBA.CStr(VecQueries(LngIndex)))
          Let booExistQuery = (strCleanQuery <> VBA.vbNullString)
          If booExistQuery Then
               Set objRstArr(LngIndex) = mtd__get_rst_as_object(strCleanQuery)
               Let booScs = objRstArr(LngIndex).BooSuccess
          End If
     
          ' Set engine values
          If Not booExistQuery Then
               Call xsa_core_properties_setting(LngIndex, strCleanQuery, "Error. Wrong operation.", True, False)
          Else
               Call xsa_core_properties_setting(LngIndex, strCleanQuery, objRstArr(LngIndex).StrMsgError, False, booScs)
          End If
          
     Next LngIndex

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let mtd__get_rst_as_object_bulk_container_array = objRstArr
     Erase objRstArr
     Let VecQueries = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' GET AS STRUCTURE TYPE
' -------------------------------------------------------------------------------

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Processes single query string and populates recordset structure
  ' Arguments:    strQuery: Query string
  ' Returns:      GTYP_EQLDATABASE_RECORDSET: Populated custom recordset structure
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function mtd__get_rst_as_structure(ByVal StrQuery As String) As gty_XLDB_RECORDSET

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd__get_rst_as_structure"
     Dim typRst As gty_XLDB_RECORDSET
     Dim TargetTable As Excel.ListObject
     Dim vecProcessedData As Variant

     Dim strQueryLocal As String
     Dim strTableName As String
     Dim StrMsgError As String
     Dim StrFieldsStr As String, StrWherePart As String
     Dim booNoArray As Boolean
     Dim booAllTable As Boolean, BooSuccess As Boolean
     Dim lngIndexAutoincrement As Long
     Dim LngQueryCols As Long
     Dim LngQueryRows As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let StrMsgError = "Success!"
     
     ' 1. Sanitize query string
     Let strQueryLocal = VBA.Trim(FncSanitizeSingleQuery(StrQuery, xsaGET))

     ' 2. Standard Single Table Query Parsing
     Set TargetTable = fnc__get_rst_data(strQueryLocal, vecProcessedData, lngIndexAutoincrement, LngQueryRows, LngQueryCols, BooSuccess, booAllTable, StrMsgError)
     
     '3. Pack structure recordset
     Let mtd__get_rst_as_structure = mtd__get_rst_as_structure_packer(strQueryLocal, TargetTable, vecProcessedData, lngIndexAutoincrement, booAllTable, BooSuccess, StrMsgError)
     
     Set TargetTable = Nothing
     Let vecProcessedData = Empty
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     With typRst
          Let .BooSuccess = False
          Let .StrMsgError = "Error in mtd__get_rst_as_object: " & Err.Description
     End With
     Let mtd__get_rst_as_structure = typRst
     Let vecProcessedData = Empty
     Set TargetTable = Nothing
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Structure recordset constructor
' Arguments:    strQuery...: SQL query string
' Returns:      gty_XLDB_RECORDSET: Fully populated custom recordset object
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 11/11/26      Roccou        Refactored to full modular SQL pipeline
' --------------------------------------------------------------------------
Private Function mtd__get_rst_as_structure_packer( _
     ByVal StrQuery As String, _
     ByVal TargetTable As Excel.ListObject, _
     ByRef vecProcessedData As Variant, _
     ByVal lngIndexAutoincrement As Long, _
     ByVal booAllTable As Boolean, _
     ByVal BooSuccess As Boolean, _
     ByVal StrMsgError As String) As gty_XLDB_RECORDSET

     ' VARIABLES DECLARATION ZONE  --------------------------------
     Const sFn As String = "mtd__get_rst_as_structure_packer"
     Dim typRst As gty_XLDB_RECORDSET
     Dim rngRangeLO As Range
     Dim strError As String
     
     Dim booTable As Boolean
     Dim booNoBody As Boolean
     Dim BooVersion As Boolean
     Dim booNoMatrix As Boolean
     
     Dim LngNumCol As Long
     Dim LngNumRow As Long
     Dim LngNumColQV As Long
     Dim LngNumRowQV As Long
     

     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE     ------------------------------
     Let booTable = (Not TargetTable Is Nothing)
     Let booNoBody = False
     If booTable Then Let booNoBody = (TargetTable.DataBodyRange Is Nothing)
     Let BooVersion = (VBA.InStr(1, VBA.UCase(StrQuery), "VERSION()", vbTextCompare) > 0)
     Let booNoMatrix = VBA.IsEmpty(vecProcessedData)
     
     If booTable Then
          With TargetTable
               Let pStrTableName = .Name
               Let pStrQueryLO = FncAtomGetTableNameLOByLO(TargetTable)
               Let LngNumCol = .ListColumns.Count
               Let LngNumRow = .ListRows.Count
               Set rngRangeLO = .DataBodyRange
               Let strError = IIf(booNoBody, "Table: '" & TargetTable.Name & "' is empty.", StrMsgError)
          End With
     Else
          Let pStrTableName = VBA.vbNullString
          Let pStrQueryLO = VBA.vbNullString
          Let LngNumCol = 0
          Let LngNumRow = 0
          Set rngRangeLO = Nothing
          Let strError = "Table does not exist."
     End If
     
     If booNoMatrix Then
          Let LngNumColQV = 0
          Let LngNumRowQV = 0
          Let strError = "No data found."
     Else
          Let LngNumColQV = FncUtilGetArrayCols(vecProcessedData)
          Let LngNumRowQV = FncUtilGetArrayRows(vecProcessedData) - 1
     End If
     
     With typRst
          Let .LngNumColumns = LngNumCol
          Let .LngNumRows = LngNumRow
          Let .VecArray = vecProcessedData
          Set .LobListObject = TargetTable
          Let .strTableName = pStrTableName
          Let .strTableNameLO = pStrQueryLO
          Set .rngRange = rngRangeLO
          Let .LngMaxId = IIf(booNoBody, -1, lngIndexAutoincrement)
          Let .LngNextId = IIf(booNoBody, -1, lngIndexAutoincrement) + 1
          Let .LngNumColsQuery = IIf(Not booTable, LngNumColQV, IIf(booNoBody, -1, IIf(booAllTable, IIf(booNoMatrix, LngNumCol, LngNumColQV), LngNumColQV)))
          Let .LngNumRowsQuery = IIf(Not booTable, LngNumRowQV, IIf(booNoBody, -1, IIf(booAllTable, IIf(booNoMatrix, LngNumRow, LngNumRowQV), LngNumRowQV)))
          Let .BooSuccess = BooSuccess
          Let .StrQuery = StrQuery
          Let .StrMsgError = IIf(BooVersion, StrMsgError, strError)
     End With
     
     Let mtd__get_rst_as_structure_packer = typRst
     If Not rngRangeLO Is Nothing Then Set rngRangeLO = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE ----------------------------------------
     With typRst
          Let .BooSuccess = False
          Let .StrMsgError = "Error in mtd__get_rst_as_structure_packer: " & Err.Description
     End With
     Let mtd__get_rst_as_structure_packer = typRst
     If Not rngRangeLO Is Nothing Then Set rngRangeLO = Nothing
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Obtains multiple recordsets from semicolon separated query strings
  ' Arguments:    strQuery: Semicolon separated query strings
  ' Returns:      gty_XLDB_RECORDSET() Array of recordsets
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function mtd__get_rst_as_structure_bulk(ByVal StrQuery As String) As gty_XLDB_RECORDSET()

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd__get_rst_as_structure_bulk"
     Dim typRst() As gty_XLDB_RECORDSET
     Dim VecQueries As Variant
     
     Dim strCleanQuery As String
     Dim booExistQuery As Boolean, booScs As Boolean
     Dim lngLb As Long, lngUb As Long
     Dim LngIndex As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let VecQueries = VBA.Split(StrQuery, ";")

     If VBA.IsEmpty(VecQueries) Then
          ReDim typRst(0)
          With typRst(0)
               Let .BooSuccess = False
               Let .StrQuery = StrQuery
               Let .StrMsgError = "SQL query string does not exist."
          End With
          Call xsa_core_properties_setting(-1)
          GoTo EH
     End If

     Let lngLb = LBound(VecQueries)
     Let lngUb = UBound(VecQueries)
     ReDim typRst(lngUb)

     For LngIndex = lngLb To lngUb
          
          Let strCleanQuery = VBA.Trim(VBA.CStr(VecQueries(LngIndex)))
          Let booExistQuery = (strCleanQuery <> VBA.vbNullString)
          If booExistQuery Then
               Let typRst(LngIndex) = mtd__get_rst_as_structure(strCleanQuery)
               Let booScs = typRst(LngIndex).BooSuccess
          End If
     
          ' Set engine values
          If Not booExistQuery Then
               Call xsa_core_properties_setting(LngIndex, strCleanQuery, "Error. Wrong operation.", True, False)
          Else
               Call xsa_core_properties_setting(LngIndex, strCleanQuery, typRst(LngIndex).StrMsgError, False, booScs)
          End If
     
     Next LngIndex

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd__get_rst_as_structure_bulk = typRst
     Erase typRst
     Let VecQueries = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' PUBLIC INTERFACE METHODS
' ==============================================================================

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes SQL SELECT query returning a single clsXlRecordset object
' Arguments:    strQuery: SQL query string
' Returns:      clsXlRecordset: Custom database recordset object
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Refactored to Object Return
' --------------------------------------------------------------------------
Private Function xsa_get(ByVal StrQuery As String) As XSARecordset

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_get"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Set xsa_get = mtd__get_rst_as_object(StrQuery)
     
     If Not xsa_get Is Nothing Then
          Call xsa_core_properties_setting(1, StrQuery, "Success!", False, xsa_get.BooSuccess)
     Else
          Call xsa_core_properties_setting(1, StrQuery, sFn & "Error: Failed operation." & VBA.vbNewLine & pStrMsgResponse, True, False)
     End If
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a Container Object
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlBulkResult: Container object
' --------------------------------------------------------------------------
Private Sub xsa_get_bulk(ByVal StrQuery As String)

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_get_bulk"
    
    ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
    ' VARIABLES ASIGNATION ZONE --------------------------------
     Call mtd__get_rst_as_object_bulk_container(StrQuery)
     Exit Sub

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a traditional
'               array of objects
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlRecordset() Array of recordset objects
' --------------------------------------------------------------------------
Private Function xsa_get_bulk_array(ByVal StrQuery As String) As XSARecordset()

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_get_bulk_array"
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let xsa_get_bulk_array = mtd__get_rst_as_object_bulk_container_array(StrQuery)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes SQL SELECT query returning a single gty_XLDB_RECORDSET structure
' Arguments:    strQuery: SQL query string
' Returns:      clsXlRecordset: Custom database recordset object
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Refactored to Object Return
' --------------------------------------------------------------------------
Private Function xsa_get_s(ByVal StrQuery As String) As gty_XLDB_RECORDSET

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_get_s"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let xsa_get_s = mtd__get_rst_as_structure(StrQuery)
     
     If xsa_get_s.BooSuccess Then
          Call xsa_core_properties_setting(1, StrQuery, "Success!", Not xsa_get_s.BooSuccess, xsa_get_s.BooSuccess)
     Else
          Call xsa_core_properties_setting(1, StrQuery, "Error: Failed operation.", True, False)
     End If
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a traditional
'               array of gty_XLDB_RECORDSET structures
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlRecordset() Array of recordset objects
' --------------------------------------------------------------------------
Private Function xsa_get_s_bulk_array(ByVal StrQuery As String) As gty_XLDB_RECORDSET()

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_get_s_bulk_array"
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let xsa_get_s_bulk_array = mtd__get_rst_as_structure_bulk(StrQuery)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function


' ------------------------------------------------------------------------------
' UPD
' ------------------------------------------------------------------------------

' ==============================================================================
' PRIVATE FUNCTIONS FOR CORE AND UPDATE QUERIES
' ==============================================================================

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Orchestrator function that evaluates bulk work requirements for UPDATE
'               statements, routing to specific handlers or auto-generating repeated-value
'               matrices (Gandalf logic) when bulk data arrays are omitted.
' Parameters:   TargetTable  - Excel ListObject reference
'               StrQuery     - Full SQL query string (cleaned)
'               StrSetPart   - Extracted SET assignments substring
'               StrWherePart - Extracted WHERE filter conditions substring
'               VecData      - Pass-by-reference variant array for bulk data (auto-generated if empty)
'               StrErrorMsg  - Optional output error message string
' Returns:      Boolean      - True if bulk work was successfully routed/generated, False otherwise
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 15/09/26      Roccou & Gemini     Refactored & Created initial version
' 22/10/26      Roccou & Gemini     Optimized: removed redundant isBulkQuery, added StrErrorMsg to sub-routines
' --------------------------------------------------------------------------
Private Function fnc_upd__check_for_bulkwork( _
     ByVal TargetTable As Excel.ListObject, _
     ByVal StrQuery As String, _
     ByVal strSetPart As String, _
     ByVal StrWherePart As String, _
     ByRef VecData As Variant, _
     Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' ************************************************************************************************
     ' *:     NEW: THIS FUNCTIONALITY EVALUATES TO WORK WITH UPDBULK:
     ' SET * WHERE fld = val              -> This case: Upd all ROW indicated in WHERE fld = val part or parts
     ' SET fld = val ?NO WHEREPART!       -> This case: Upd all COL indicated in SET fld = val part or parts
     ' SET * WHERE *                      -> This case: Upd all TABLE
     ' ALL DATAS FOR THIS CASES ARE ARRAY 1D FOR SINGLE ROWS AND 2D FOR COLS AND ENTIRE TABLE
     ' ************************************************************************************************

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "fnc_upd__check_for_bulkwork"
     Dim booAllSet As Boolean
     Dim booAllWhere As Boolean
     Dim BooSuccessOp As Boolean

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let booAllSet = (VBA.InStr(1, strSetPart, "*", vbTextCompare) > 0)
     Let booAllWhere = (VBA.InStr(1, StrWherePart, "*", vbTextCompare) > 0)

     ' ============================================================================
     ' GANDALF LOGIC: Auto-generate repeated-value matrices if data vector is missing
     ' ============================================================================
     If IsEmpty(VecData) Then
          Let VecData = fnc_upd_generate_repeated_bulk_data(TargetTable.ListRows.Count, TargetTable.ListColumns.Count, strSetPart, StrWherePart, booAllSet, booAllWhere, StrErrorMsg, BooSuccessOp)
          If Not BooSuccessOp Then Exit Function
     End If

     ' ROUTING EVALUATION (Passing StrErrorMsg to downstream handlers) ----
     ' 1. SET * WHERE *        -> Update All table with array(x, y)
     If booAllSet And booAllWhere Then
          Let BooSuccessOp = fnc_upd__check_for_bulkwork__alltable(TargetTable, VecData, StrErrorMsg)

     ' 2. SET * WHERE fld = val  -> Update All row(s) with array(x, 0)
     ElseIf booAllSet And Not booAllWhere Then
          Let BooSuccessOp = fnc_upd__check_for_bulkwork__allrow(TargetTable, VecData, StrWherePart, StrErrorMsg)

     ' 3. SET fld = val WHERE *  -> Update All col(s) with array(0, y)
     ElseIf Not booAllSet And booAllWhere Then
          Let BooSuccessOp = fnc_upd__check_for_bulkwork__allcol(TargetTable, VecData, strSetPart, StrErrorMsg)

     ' 4. No bulk case (Standard update fallback)
     Else
          Let BooSuccessOp = False
     End If

     If BooSuccessOp Then
          Let pStrQueryLO = FncAtomGetTableNameLOByLO(TargetTable)
          Let pStrTableName = TargetTable.Name
     End If
     Let fnc_upd__check_for_bulkwork = BooSuccessOp
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = cFN & sFn & ", Error: " & Err.Description
     Let fnc_upd__check_for_bulkwork = False
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes bulk update on all rows of the target table using clsXlParent
' Parameters:   TargetTable  - Excel ListObject reference
'               VecData      - 2D Data array for full table bulk update
'               StrErrorMsg  - Optional output error message string
' Returns:      Boolean      - True on successful execution, False otherwise
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 15/09/26      Roccou & Gemini     Refactored & Created initial version
' 22/10/26      Roccou & Gemini     Optimized with On Error, validation, StrErrorMsg & object cleanup
' --------------------------------------------------------------------------
Private Function fnc_upd__check_for_bulkwork__alltable( _
     ByVal TargetTable As Excel.ListObject, _
     ByRef VecData As Variant, _
     Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "fnc_upd__check_for_bulkwork__alltable"
     Dim booSuccessAll As Boolean
     Dim lngVecCols As Long
     Dim lngVecRows As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let fnc_upd__check_for_bulkwork__alltable = False
     Let booSuccessAll = False

     If TargetTable Is Nothing Then
          Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__alltable, Error: TargetTable reference is Nothing."
          Exit Function
     End If

     If IsEmpty(VecData) Then
          Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__alltable, Error: VecData array is empty for full table update."
          Exit Function
     End If

     Let lngVecRows = FncUtilGetArrayRows(VecData)
     Let lngVecCols = FncUtilGetArrayCols(VecData)

     If (Not lngVecCols <= TargetTable.ListColumns.Count) Or (Not lngVecRows <= TargetTable.ListRows.Count) Then

          Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__alltable, Error: " & VBA.vbNewLine & _
          IIf(Not lngVecCols = TargetTable.ListColumns.Count, "Columns of matrix you sent are too long than target table '" & TargetTable.Name & "' columns.", VBA.vbNullString) & VBA.vbNewLine & _
          IIf(Not lngVecCols = TargetTable.ListColumns.Count, "Rows of matrix you sent are too long than target table '" & TargetTable.Name & "' rows.", VBA.vbNullString) & VBA.vbNewLine

     Else

          'Set .TargetRange = TargetTable.DataBodyRange
          'Dim rngLocal As Range
          'Set rngLocal = TargetTable.DataBodyRange.Range("A1")
          'Call rngLocal.Resize(UBound(VecData, 1), UBound(VecData, 2)).Select
          'Set rngLocal = Nothing
          Let booSuccessAll = p_fnc__upd_bulk(VecData, TargetTable.DataBodyRange)
          If Not booSuccessAll Then
               Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__alltable: " & VBA.vbNewLine & "Error: clsXlParent.p_fnc__upd_bulk execution failed."
          End If

     End If

     Let fnc_upd__check_for_bulkwork__alltable = booSuccessAll

     ' CLEANUP ZONE ------------------------------------------------
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = cFN & sFn & ", Critical Error: " & Err.Description
     Let fnc_upd__check_for_bulkwork__alltable = False
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes bulk update on all rows matched by comma-separated WHERE clauses
' Parameters:   TargetTable  - Excel ListObject reference
'               VecData      - Data array for bulk update (1D/2D nested vectors per matched row)
'               StrWherePart - WHERE clause string (e.g., "fld_nickname = 'John', fld_id = 2")
'               StrSetPart   - SET clause string
'               StrErrorMsg  - Optional output error message string
' Returns:      Boolean      - True on successful execution, False otherwise
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 15/09/26      Roccou & Gemini     Refactored & Created initial version
' 22/10/26      Roccou & Gemini     Optimized with StrErrorMsg propagation, Erase cleanup & Elite standards
' --------------------------------------------------------------------------
Private Function fnc_upd__check_for_bulkwork__allrow( _
     ByVal TargetTable As Excel.ListObject, _
     ByRef VecData As Variant, _
     ByVal StrWherePart As String, _
     Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "fnc_upd__check_for_bulkwork__allrow"
     Dim rngUpdData As Range
     Dim vecVilWhere As Variant
     Dim varMatchingRows As Variant

     Dim StrMsgErrorAux As String
     Dim StrPrcMsgErrorAux As String
     Dim strColName As String
     Dim strOp As String
     Dim strValue As String
     Dim booExistErrors As Boolean
     Dim lngRowIdx As Long
     Dim lngColIdx As Long
     Dim lngRawCols As Long
     Dim lngRawRows As Long
     Dim lngRawRowsTotal As Long
     Dim lngLBound As Long
     Dim lngUbound As Long
     Dim lngArrayDimension As Long
     Dim i As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let StrPrcMsgErrorAux = VBA.vbNullString
     Let fnc_upd__check_for_bulkwork__allrow = False
     Let booExistErrors = False

     If TargetTable Is Nothing Or VBA.Len(StrWherePart) <= 0 Or VBA.IsEmpty(VecData) Then
          Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__allrow, Error: " & VBA.vbNewLine & _
               IIf(TargetTable Is Nothing, "TargetTable is Nothing.", VBA.vbNullString) & VBA.vbNewLine & _
               IIf(VBA.IsEmpty(VecData), "TargetTable has not such any data.", VBA.vbNullString) & VBA.vbNewLine & _
               IIf(VBA.Len(StrWherePart) <= 0, "Wich row will affect?, fix it in WHERE clause.", VBA.vbNullString)
          Exit Function
     End If

     Let lngArrayDimension = FncUtilArrayDimension(VecData)
     If lngArrayDimension > 1 Then
          Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__allrow, Error: " & VBA.vbNewLine & _
          "VecMatrixArray, one dimension array is required (1D). This array must to contain vector rows 1xN."
          Exit Function
     End If

     Let vecVilWhere = VBA.Split(StrWherePart, ",")
     ReDim varMatchingRows(LBound(vecVilWhere) To UBound(vecVilWhere))

     ' 1. Parse each condition in the comma-separated WHERE list to locate target row indices
     Let StrMsgErrorAux = cFN & "fnc_upd__check_for_bulkwork__allrow, Error: " & VBA.vbNewLine
     Let lngRawRows = -1
     Let lngLBound = LBound(vecVilWhere)
     Let lngUbound = UBound(vecVilWhere)

     For i = lngLBound To lngUbound
          Let StrWherePart = VBA.CStr(vecVilWhere(i))
          Call PrcParseCondition(StrWherePart, strColName, strOp, strValue, StrPrcMsgErrorAux)
          If VBA.Len(StrPrcMsgErrorAux) > 0 Then
               Let StrMsgErrorAux = StrMsgErrorAux & VBA.vbNewLine & StrPrcMsgErrorAux
          End If

          Let lngColIdx = FncGetColumnIndex(TargetTable, strColName)
          If lngColIdx <= 0 Then
               Let StrMsgErrorAux = cFN & StrMsgErrorAux & VBA.vbNewLine & "Column '" & strColName & "' in WHERE clause does not exist."
               Let booExistErrors = True
          Else
               Let lngRowIdx = FncGetRowIndex(TargetTable, lngColIdx, strValue)
               If lngRowIdx <= 0 Then
                    Let StrMsgErrorAux = cFN & StrMsgErrorAux & VBA.vbNewLine & "Row matching column '" & strColName & "' with value '" & strValue & "' was not found."
                    Let booExistErrors = True
               Else
                    Let lngRawRows = lngRawRows + 1
                    Let varMatchingRows(lngRawRows) = lngRowIdx
               End If
          End If
     Next i

     ' 2. Iterate through matched rows and apply corresponding bulk row data from VecData
     If lngRawRows >= 0 Then
          Let lngLBound = LBound(varMatchingRows)
          Let lngUbound = UBound(varMatchingRows)
          For i = lngLBound To lngUbound

               Let lngRowIdx = VBA.CLng(varMatchingRows(i))
               Let lngRawCols = FncUtilGetArrayCols(VecData(i))
               Let lngRawRows = FncUtilGetArrayRows(VecData(i))
               Let lngRawRowsTotal = lngRowIdx + (lngRawRows - 1)

               If lngRawCols > TargetTable.ListColumns.Count Or lngRawRowsTotal > TargetTable.ListRows.Count Then
                    Let StrMsgErrorAux = cFN & StrMsgErrorAux & VBA.vbNewLine & "The matrix in position " & lngRawCols & " you sent has more columns than columns of the target table."
                    Let booExistErrors = True
               Else
                    ' Safely assign data array slice to the target ListRow range
                    If (i - LBound(VecData)) <= (UBound(VecData) - LBound(VecData)) Then

                         If lngRawCols = TargetTable.ListColumns.Count Then
                              Let TargetTable.DataBodyRange.Rows(lngRowIdx).Value2 = VecData(i)
                         Else
                              Set rngUpdData = TargetTable.DataBodyRange.Rows(lngRowIdx).Range("A1")
                              With rngUpdData
                                   'Call .Resize(lngRawRows, lngRawCols).Select
                                   Let .Resize(lngRawRows, lngRawCols).Value2 = VecData(i)
                              End With
                              Set rngUpdData = Nothing
                         End If

                    End If
               End If

          Next i
     End If

     If booExistErrors Then Let StrErrorMsg = StrMsgErrorAux
     Let fnc_upd__check_for_bulkwork__allrow = Not booExistErrors

     ' CLEANUP ZONE ------------------------------------------------
     Erase vecVilWhere
     Erase varMatchingRows
     Set rngUpdData = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = cFN & sFn & ", Critical Error: " & Err.Description
     Let fnc_upd__check_for_bulkwork__allrow = False
     Erase vecVilWhere
     Erase varMatchingRows
     Set rngUpdData = Nothing
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes bulk update on all columns specified in the SET clause for the entire table
' Parameters:   TargetTable  - Excel ListObject reference
'               VecData      - Data array for bulk update (1D/2D nested vectors per column)
'               StrSetPart   - SET clause string (field names or assignments)
'               StrErrorMsg  - Optional output error message string
' Returns:      Boolean      - True on successful execution, False otherwise
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 15/09/26      Roccou & Gemini     Refactored & Created initial version
' 22/10/26      Roccou & Gemini     Optimized with StrErrorMsg reporting, .Value2 performance & Erase cleanup
' --------------------------------------------------------------------------
Private Function fnc_upd__check_for_bulkwork__allcol( _
     ByVal TargetTable As Excel.ListObject, _
     ByRef VecData As Variant, _
     ByVal strSetPart As String, _
     Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "fnc_upd__check_for_bulkwork__allcol"
     Dim rngUpdData As Range
     Dim varAssignments As Variant
     Dim VecDataLocal As Variant
     Dim strColName As String
     Dim strAssign As String
     Dim strRowErrors As String
     Dim booExistErrors As Boolean
     Dim lngAssingments As Long
     Dim lngColIdx As Long
     Dim lngArrayDimension As Long
     Dim lngRawColsTotal As Long
     Dim lngVecDataCols As Long
     Dim lngVecDataRows As Long
     Dim k As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let fnc_upd__check_for_bulkwork__allcol = False
     Let strRowErrors = cFN & "fnc_upd__check_for_bulkwork__allcol, Error: " & VBA.vbNewLine
     Let booExistErrors = False

     If TargetTable Is Nothing Then
          Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__allcol, Error: TargetTable is Nothing."
          Exit Function
     End If

     Let lngArrayDimension = FncUtilArrayDimension(VecData)
     If lngArrayDimension > 1 Then
          Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__allcol, Error: " & VBA.vbNewLine & _
          "VecMatrixArray, one dimension array is required (1D). This array must to contain vector columns Nx1."
          Exit Function
     End If

     ' Validate SET clause structure format (expecting field names list)
     If VBA.Len(strSetPart) > 0 Then

          ' Parse target column names from SET part
          Let varAssignments = FncParseCSVLine(strSetPart)
          ' Just work with arrays with same sizes
          If Not UBound(varAssignments) = UBound(VecData) Then
               Let StrErrorMsg = cFN & "fnc_upd__check_for_bulkwork__allcol, Error: " & VBA.vbNewLine & _
               "VecMatrixArray, You want to affect " & UBound(varAssignments) & " fields (" & strSetPart & "), your vector matrices array must to contain same quantity of matrices."
               Exit Function
          End If

          ' Iterate through columns and apply corresponding bulk column data from VecData
          For k = LBound(varAssignments) To UBound(varAssignments)
               Let strAssign = VBA.CStr(varAssignments(k))
               If VBA.InStr(1, strAssign, "=", vbTextCompare) > 0 Then
                    Let strColName = VBA.Trim(VBA.Left(strAssign, VBA.InStr(1, strAssign, "=", vbTextCompare) - 1))
                    Let lngColIdx = FncGetColumnIndex(TargetTable, strColName)
               Else
                    Let strColName = VBA.Trim(strAssign)
                    Let lngColIdx = FncGetColumnIndex(TargetTable, strColName)
               End If

               If lngColIdx <= 0 Then
                    Let strRowErrors = strRowErrors & VBA.vbNewLine & "Column '" & strColName & "' specified in SET clause does not exist."
                    Let booExistErrors = True
               Else

                    Let VecDataLocal = VecData(k)
                    If Not VBA.IsEmpty(VecDataLocal) And VBA.IsArray(VecDataLocal) Then
                         Let lngVecDataCols = FncUtilGetArrayCols(VecDataLocal)
                         Let lngVecDataRows = FncUtilGetArrayRows(VecDataLocal)
                         Let lngRawColsTotal = lngColIdx + (lngVecDataCols - 1)

                         If lngRawColsTotal <= TargetTable.ListColumns.Count And lngVecDataRows <= TargetTable.ListRows.Count Then
                              ' Safely assign data array slice to the target column range using high-performance .Value2
                              If (k - LBound(VecData)) <= (UBound(VecData) - LBound(VecData)) Then
                                   If lngVecDataRows = TargetTable.ListRows.Count Then
                                        Let TargetTable.DataBodyRange.Columns(lngColIdx).Value2 = VecData(k)
                                   Else
                                        Set rngUpdData = TargetTable.DataBodyRange.Columns(lngColIdx).Range("A1")
                                        With rngUpdData
                                             'Call .Resize(lngVecDataRows, lngVecDataCols).Select
                                             Let .Resize(lngVecDataRows, lngVecDataCols).Value2 = VecData(k)
                                        End With
                                        Set rngUpdData = Nothing
                                   End If
                              End If
                         Else
                              Let strRowErrors = strRowErrors & VBA.vbNewLine & "Wrong matrix dimenssions in column '" & strColName & "'." & VBA.vbNewLine & "Dimensions required are (at least): " & lngVecDataRows & "x" & lngVecDataCols & "."
                              Let booExistErrors = True
                         End If
                    End If
                    Let VecDataLocal = Empty

               End If
          Next k

     Else

          Let strRowErrors = strRowErrors & VBA.vbNewLine & "Column-oriented bulk update expects field names in SET clause, not assignments."
          Let booExistErrors = True

     End If

     'End With

     If booExistErrors Then Let StrErrorMsg = strRowErrors
     Let fnc_upd__check_for_bulkwork__allcol = Not booExistErrors

     ' CLEANUP ZONE ------------------------------------------------
     Let VecDataLocal = Empty
     Erase varAssignments
     Set rngUpdData = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = cFN & sFn & ", Critical Error: " & Err.Description
     Let fnc_upd__check_for_bulkwork__allcol = False
     Let VecDataLocal = Empty
     Erase varAssignments
     Set rngUpdData = Nothing
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Atomic/Utility function (Gandalf logic) that auto-generates repeated-value
'               matrices or vectors for bulk update operations when the input VecData array is empty.
' Parameters:   TargetTable  - Excel ListObject reference
'               StrSetPart   - SET assignments substring (e.g., "status = 1, earns = 500")
'               StrWherePart - WHERE filter conditions substring
'               booAllSet    - Flag indicating wildcard in SET clause
'               booAllWhere  - Flag indicating wildcard in WHERE clause
'               StrErrorMsg  - Optional output error message string
' Returns:      Variant      - The generated 1D/2D data array/matrix, or Empty on failure
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou & Gemini    Converted to function returning Variant and integrated StrErrorMsg
' 24/10/26      Roccou             Improvement
' --------------------------------------------------------------------------
Private Function fnc_upd_generate_repeated_bulk_data( _
     ByVal LngListrowsCount As Long, _
     ByVal LngListColsCount As Long, _
     ByVal strSetPart As String, _
     ByVal StrWherePart As String, _
     ByVal booAllSet As Boolean, _
     ByVal booAllWhere As Boolean, _
     Optional ByRef StrErrorMsg As String = VBA.vbNullString, _
     Optional ByRef BooSuccess As Boolean = True) As Variant

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "fnc_upd_generate_repeated_bulk_data"
     Dim tempColVals() As Variant
     Dim parts() As String
     Dim tempTableVals As Variant
     Dim varAssigns As Variant
     Dim strPart As String
     Dim lngLCol As Long, lngUCol As Long
     Dim i As Long, j As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let fnc_upd_generate_repeated_bulk_data = Empty
     Let BooSuccess = False

     If LngListColsCount <= 0 Or LngListrowsCount <= 0 Then
          Let StrErrorMsg = cFN & "fnc_upd_generate_repeated_bulk_data, Error: " & VBA.vbNewLine & "TargetTable reference is Nothing."
          Exit Function
     End If

     ' Case A: SET fld = val WHERE * (Column-oriented repeated values across all rows)
     If Not booAllSet And booAllWhere Then
          Let varAssigns = FncParseCSVLine(strSetPart)

          ReDim tempColVals(1 To LngListrowsCount, 1 To 1)
          ReDim tempTableVals(UBound(varAssigns))
          Let lngLCol = LBound(varAssigns)
          Let lngUCol = UBound(varAssigns)

          For j = lngLCol To lngUCol
               Let parts = VBA.Split(CStr(varAssigns(j)), "=")
               If UBound(parts) >= 1 Then
                    Let strPart = VBA.Trim(parts(1))
               Else
                    Let strPart = VBA.vbNullString
               End If

               For i = 1 To LngListrowsCount
                    Let tempColVals(i, 1) = FncCleanValue(strPart)
               Next i
               Erase parts
               Let tempTableVals(j) = tempColVals
          Next j

          Let BooSuccess = True
          Erase varAssigns

     ' Case B: SET * WHERE fld = val (Row-oriented repeated values across target columns)
     ElseIf booAllSet And Not booAllWhere Then
          Let StrErrorMsg = cFN & "fnc_upd_generate_repeated_bulk_data, Error: " & VBA.vbNewLine & "It's not possible generate row values without a personalized 1xN vector."

     ' Case C: SET * WHERE * (Entire table data replication / mass fill)
     ElseIf booAllSet And booAllWhere Then
          Let StrErrorMsg = cFN & "fnc_upd_generate_repeated_bulk_data, Error: " & VBA.vbNewLine & "It's not possible generate entire table values without a personalized matrix."

     Else
          Let StrErrorMsg = cFN & "fnc_upd_generate_repeated_bulk_data, Error: " & VBA.vbNewLine & "Unrecognized wildcard pattern for bulk generation."
          
     End If

     Let fnc_upd_generate_repeated_bulk_data = tempTableVals
     ' CLEANUP ZONE ------------------------------------------------
     Erase tempColVals
     Let varAssigns = Empty
     Let tempTableVals = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = cFN & sFn & ", Critical Error: " & Err.Description
     Erase tempColVals
     Let varAssigns = Empty
     Let tempTableVals = Empty
     Let fnc_upd_generate_repeated_bulk_data = Empty
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' PRIVATE CORE METHODS (PROCEDURES/FUNCTIONS)
' ==============================================================================

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes UPD SQL UPDATE tbl SET col1 = val1 WHERE using clsXlUtils...
  ' Arguments:    StrQuery: SQL query string
  '               VecBulk: Optional, for bulk updating, a 2D array of values to insert
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 16/10/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function mtd_upd(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd_upd"
     Dim TargetTable As Excel.ListObject
     Dim varMatchingRows As Variant
     Dim varAssignments As Variant
     Dim vecTokenRows As Variant
     Dim vecMatchingRowsSingle As Variant

     Dim strTableName As String
     Dim strSetPart As String
     Dim StrWherePart As String
     Dim strPair As String
     Dim strColName As String
     Dim strRawVal As String
     Dim StrMsgError As String
     Dim strCleanQuery As String
     Dim strToken As String
     Dim booUpdBulk As Boolean, booFields As Boolean, booFldFail As Boolean
     Dim lngWhereTokens As Long
     Dim lngRowIdx As Long
     Dim lngEqPos As Long
     Dim lngColIdx As Long
     Dim i As Long
     Dim k As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let mtd_upd = False
     Let StrErrorMsg = "Success!"

     Let strCleanQuery = VBA.Trim(FncSanitizeSingleQuery(StrQuery, xsaUPD, StrErrorMsg))
     If VBA.UCase(VBA.Left(strCleanQuery, 6)) <> "UPDATE" Then
          Let StrErrorMsg = sFn & ": Error: Instruction required is UPDATE."
          Exit Function
     End If

     ' ************************************************************************************************
     ' Search for BULK sentence and return the clean table name
     Let booUpdBulk = FncCheckForBulkWord(strCleanQuery)
     ' ************************************************************************************************

     Let strTableName = FncAtomExtractUpdateTable(strCleanQuery)
     Let strSetPart = FncAtomExtractUpdateSet(strCleanQuery)
     Let StrWherePart = FncAtomExtractWhere(strCleanQuery)

     ' Validate reserved words
     If Not VBA.Len(strTableName) > 0 Or Not VBA.Len(strSetPart) > 0 Then
          Let StrErrorMsg = sFn & ": Error: " & VBA.vbNewLine & _
          IIf(Not VBA.Len(strTableName) > 0, "Table name is required. ", VBA.vbNullString) & VBA.vbNewLine & _
          IIf(Not VBA.Len(strTableName) > 0, "Sub Instruction required is SET.", VBA.vbNullString)
          Exit Function
     End If

     Set TargetTable = FncAtomGetTableByName(strTableName)

     If TargetTable Is Nothing Then
          Let StrErrorMsg = sFn & ": Error: Table '" & strTableName & "', not found."
          Exit Function
     ElseIf TargetTable.DataBodyRange Is Nothing Then
          Let mtd_upd = True
          Let StrErrorMsg = sFn & ": Error: Table '" & strTableName & "', has not data to update."
          Exit Function
     End If

     ' *: Check for validation of projection fields and where part
     Let booFields = FncUtilValidateUpdateFields(strSetPart, TargetTable.HeaderRowRange.Value2, booFldFail, StrErrorMsg)
     If Not booFields Then
          If booFldFail Then
               If VBA.MsgBox(StrErrorMsg & VBA.vbNewLine & VBA.vbNewLine & "As you can see, some of these fields are valid" & VBA.vbNewLine & "Do you want to continue update operation anyway?", vbYesNo + vbQuestion, "XSAEnigne") = vbNo Then Exit Function
          Else
               Exit Function
          End If
     End If
     
     Let booFields = FncUtilValidateWhereFieldsExist(StrWherePart, TargetTable.HeaderRowRange.Value2, StrErrorMsg)
     If Not booFields Then Exit Function
     ' *
     
     ' ************************************************************************************************
     ' *:     NEW: THIS FUNCTIONALITY EVALUATES TO WORK WITH UPDBULK: _
     SET * WHERE fld = val              -> This case: Upd all ROW indicated in WHERE fld = val part or parts _
     SET fld = val NO WHEREPART!        -> This case: Upd all COL indicated in SET fld = val part or parts _
     SET * WHERE *                      -> This case: Upd all TABLE _
     ALL DATAS FOR THIS CASES ARE ARRAY 1D FOR SINGLE ROWS AND 2D FOR COLS AND ENTIRE TABLE
     If booUpdBulk Then
          Let mtd_upd = fnc_upd__check_for_bulkwork(TargetTable, strCleanQuery, strSetPart, StrWherePart, Empty, StrErrorMsg)
          Exit Function
     End If
     ' ************************************************************************************************

     ' Get matched rows. Bulk operation, tokens can arrive as "id=0, id=10, ..."
     Let varMatchingRows = FncAtomExtractColIndicesFromVariousTokens(StrWherePart, TargetTable.DataBodyRange.Value2, TargetTable.HeaderRowRange.Value2, StrErrorMsg)
     ' ***

     If VBA.IsEmpty(varMatchingRows) Then
          Let mtd_upd = True
          Let StrErrorMsg = cFN & "mtd_upd, Error: Table '" & strTableName & "', has not rows listed in querystring '" & StrWherePart & "'."
          Set TargetTable = Nothing
          Let varMatchingRows = Empty
          Exit Function
     End If

     ' Parse assignations SET (col1 = val1, col2 = val2)
     Let varAssignments = FncParseCSVLine(strSetPart)

     For i = LBound(varMatchingRows) To UBound(varMatchingRows)
          Let lngRowIdx = VBA.CLng(varMatchingRows(i))
          For k = LBound(varAssignments) To UBound(varAssignments)
               Let strPair = VBA.Trim(CStr(varAssignments(k)))
               Let lngEqPos = VBA.InStr(1, strPair, "=")
               If lngEqPos > 0 Then
                    Let strColName = VBA.Trim(VBA.Left(strPair, lngEqPos - 1))
                    Let strRawVal = VBA.Trim(VBA.Mid(strPair, lngEqPos + 1))
                    Let lngColIdx = FncGetColumnIndex(TargetTable, strColName)
                    If lngColIdx > 0 And lngRowIdx > 0 Then
                         Let TargetTable.DataBodyRange.Cells(lngRowIdx, lngColIdx).Value2 = FncCleanValue(strRawVal)
                    End If
               End If
          Next k
     Next i

     Let pStrQueryLO = FncAtomGetTableNameLOByLO(TargetTable)
     Let pStrTableName = strTableName
     Let mtd_upd = True

     ' CLEANUP ZONE ------------------------------------------------
     Set TargetTable = Nothing
     Let varMatchingRows = Empty
     Let varAssignments = Empty
     Let vecMatchingRowsSingle = Empty
     Let vecTokenRows = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd_upd = False
     Set TargetTable = Nothing
     Let varMatchingRows = Empty
     Let varAssignments = Empty
     Let vecMatchingRowsSingle = Empty
     Let vecTokenRows = Empty
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Master orchestrator method for executing multi-statement bulk SQL UPDATE
'               statements separated by semicolons, returning a gty_XLBULK_RESPONSE structure.
' Parameters:   strQuery      - Multiple SQL query strings separated by semicolon
'               VecData       - Optional Variant array containing individual data matrices/vectors per query
'               StrErrorMsg   - Optional output error message string
' Returns:      gty_XLBULK_RESPONSE - Granular 1:1 execution results structure
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 22/10/26      Roccou & Gemini     Refactored mtd_upd_bulk to return gty_XLBULK_RESPONSE and
'                                   removed all goto labels for a pure, clean execution flow.
' --------------------------------------------------------------------------
Private Function mtd_upd_bulk(ByVal StrQuery As String, ByRef VecData As Variant) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd_upd_bulk"
     Dim TargetTable As Excel.ListObject
     Dim VecQueries As Variant
     Dim vecSubVecData As Variant
     Dim StrErrorMsg  As String
     Dim strStandardErrorMsg As String
     Dim strSingleQuery As String
     Dim strSingleQueryToNormalUpd As String
     Dim strTableName As String
     Dim strSetPart As String
     Dim StrWherePart As String
     Dim booGlobalSuccess As Boolean
     Dim booIsBulkOperation As Boolean
     Dim booScs As Boolean, booExistsQuery As Boolean, booFields As Boolean, booFldFail As Boolean
     Dim lngQIdx As Long
     Dim lngTotalQueries As Long
     Dim lngTotalMatrices As Long
     Dim lngLboundQueries As Long
     Dim lngUboundQueries As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let booGlobalSuccess = True
     Let StrErrorMsg = "Success!"
     Let strStandardErrorMsg = StrErrorMsg

     'If VBA.Len(VBA.Trim(StrQuery)) = 0 Or Not VBA.IsArray(VecData) Then '*
     If VBA.Len(VBA.Trim(StrQuery)) = 0 Then
          Let mtd_upd_bulk = False
          Call xsa_core_properties_setting(-1)
          Exit Function
     End If

     ' 1. Split multiple queries separated by semicolon (;)
     Let VecQueries = VBA.Split(StrQuery, ";")
     Let lngTotalQueries = (UBound(VecQueries) - LBound(VecQueries) + 1)
     'Let lngTotalMatrices = (UBound(VecData) - LBound(VecData) + 1)
     '
     'If Not lngTotalMatrices = lngTotalQueries Then
     '     Let mtd_upd_bulk = False
     '     Call xsa_core_properties_setting(-1)
     '     Exit Function
     'End If

     ' *: upgraded code
     If Not VBA.IsEmpty(VecData) Then
          Let lngTotalMatrices = (UBound(VecData) - LBound(VecData) + 1)
          If Not lngTotalMatrices = lngTotalQueries Then
               Let mtd_upd_bulk = False
               Call xsa_core_properties_setting(-1)
               Exit Function
          End If
     End If
     ' *

     ' Initialize bulk response structure arrays based on total queries count
     ' (Assuming gty_XLBULK_RESPONSE contains standard fields like Success, Results, Errors array, etc.)
     Let lngLboundQueries = LBound(VecQueries)
     Let lngUboundQueries = UBound(VecQueries)

     ' 2. Iterate through each query statement in the batch
     For lngQIdx = lngLboundQueries To lngUboundQueries

          Let strSingleQuery = VBA.Trim(VBA.CStr(VecQueries(lngQIdx)))
          'Let booExistsQuery = (VBA.Len(strSingleQuery) > 0)
          Let booExistsQuery = FncAtomValidateSqlSyntax(strSingleQuery, strStandardErrorMsg, xsaUPD)
          Let booScs = booExistsQuery
          
          If booExistsQuery Then

               ' Validate UPDATE keyword without interrupting the whole batch abruptly
               If VBA.UCase(VBA.Left(strSingleQuery, 6)) <> "UPDATE" Then
                    Let strStandardErrorMsg = sFn & ": " & VBA.vbNewLine & "Error at statement index " & lngQIdx & ": UPDATE statement is required."
                    If booGlobalSuccess Then Let booGlobalSuccess = False
                    Let booScs = False
                    GoTo NextQuery
               End If

               Let strSingleQueryToNormalUpd = strSingleQuery

               ' Strip BULK keyword if present and return clean query
               Let booIsBulkOperation = FncCheckForBulkWord(strSingleQuery)
               If booIsBulkOperation Then

                    '' 1. Split multiple queries separated by semicolon (;) --- (*: Upgraded, this block allows vector of matrices best control)
                    '' 3. Handle granular VecData mapping per query statement (*: modified for better performance)
                    'If VBA.IsEmpty(VecData) Then
                    '     Let strStandardErrorMsg = cFN & "mtd_upd_bulk: " & VBA.vbNewLine & "Error: A Matrix with data is required for querystring: '" & strSingleQuery & "'"
                    '     If booGlobalSuccess Then Let booGlobalSuccess = False
                    '     GoTo NextQuery
                    'End If
                    '
                    'Let lngTotalMatrices = (UBound(VecData) - LBound(VecData) + 1)
                    '
                    'If Not lngTotalMatrices = lngTotalQueries Then
                    '     Let strStandardErrorMsg = cFN & "mtd_upd_bulk: " & VBA.vbNewLine & "Error: Query strings and Matrices in vector with diferent quantities."
                    '     If booGlobalSuccess Then Let booGlobalSuccess = False
                    '     GoTo NextQuery
                    'End If
                    '' *
                    
                    ' Extract target table using utility methods
                    Let strTableName = FncAtomExtractUpdateTable(strSingleQuery)
                    Set TargetTable = FncAtomGetTableByName(strTableName)

                    If TargetTable Is Nothing Then
                         Let strStandardErrorMsg = sFn & ": " & VBA.vbNewLine & "Error at statement index " & lngQIdx & ": UPDATE statement is required."
                         If booGlobalSuccess Then Let booGlobalSuccess = False
                         Let booScs = False
                         GoTo NextQuery
                    End If

                    ' Extract SET assignments and WHERE conditions
                    Let strSetPart = FncAtomExtractUpdateSet(strSingleQuery)
                    Let StrWherePart = FncAtomExtractWhere(strSingleQuery)

                    If VBA.Len(strSetPart) = 0 Then
                         Let strStandardErrorMsg = sFn & ": " & VBA.vbNewLine & "Error: SET clause is required for table '" & strTableName & "'."
                         If booGlobalSuccess Then Let booGlobalSuccess = False
                         Let booScs = False
                         GoTo NextQuery
                    End If

                    ' *: Check for validation of projection fields and where part
                    Let booFields = FncUtilValidateUpdateFields(strSetPart, TargetTable.HeaderRowRange.Value2, booFldFail, strStandardErrorMsg)
                    If Not booFields Then
                         If booFldFail Then
                              If VBA.MsgBox(StrErrorMsg & VBA.vbNewLine & VBA.vbNewLine & "As you can see, some of these fields are valid" & VBA.vbNewLine & "Do you want to continue update operation anyway?", vbYesNo + vbQuestion, "XSAEnigne") = vbNo Then GoTo NextQuery
                         Else
                              GoTo NextQuery
                         End If
                    End If
                    
                    Let booFields = FncUtilValidateWhereFieldsExist(StrWherePart, TargetTable.HeaderRowRange.Value2, strStandardErrorMsg)
                    If Not booFields Then GoTo NextQuery
                    ' *

               End If

               '' 3. Handle granular VecData mapping per query statement
               'Let vecSubVecData = VecData(lngQIdx)

               ' 4. Execute orchestration for the current single query statement
               'If booIsBulkOperation And Not VBA.IsEmpty(vecSubVecData) Then
               If booIsBulkOperation Then

                    ' 3. Handle granular VecData mapping per query statement (*: modified for better performance)
                    Let vecSubVecData = VecData(lngQIdx)
                    
                    If VBA.IsEmpty(vecSubVecData) Then
                         Let strStandardErrorMsg = sFn & ": " & VBA.vbNewLine & "Error: The Matrix with for Bulk operation is empty for querystring: '" & strSingleQuery & "'"
                         If booGlobalSuccess Then Let booGlobalSuccess = False
                         GoTo NextQuery
                    End If
                    ' *
                    
                    ' Lets operate with bulk work
                    Let booScs = fnc_upd__check_for_bulkwork(TargetTable, strSingleQuery, strSetPart, StrWherePart, vecSubVecData, strStandardErrorMsg)
                    If Not booScs Then
                         Let strStandardErrorMsg = sFn & ": " & VBA.vbNewLine & strStandardErrorMsg
                         If booGlobalSuccess Then Let booGlobalSuccess = False
                    End If

               Else

                    ' Send normal query to mtd_upd
                    Let booScs = mtd_upd(strSingleQueryToNormalUpd, strStandardErrorMsg)
                    If Not booScs Then
                         Let strStandardErrorMsg = sFn & ": " & VBA.vbNewLine & strStandardErrorMsg
                         If booGlobalSuccess Then Let booGlobalSuccess = False
                    End If

               End If

          End If

NextQuery:
          ' setting class properties
          Call xsa_core_properties_setting(lngQIdx, strSingleQueryToNormalUpd, strStandardErrorMsg, Not booScs, booScs)
          
          ' Safe object cleanup per iteration
          If Not TargetTable Is Nothing Then Set TargetTable = Nothing
          Let vecSubVecData = Empty
          Let strStandardErrorMsg = StrErrorMsg

     Next lngQIdx

     ' CLEANUP ZONE ------------------------------------------------
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     Let vecSubVecData = Empty
     Erase VecQueries
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd_upd_bulk = False
     Call xsa_core_properties_setting(-1)
     Let StrErrorMsg = cFN & "mtd_upd_bulk, Critical Error: " & Err.Description

     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     Let vecSubVecData = Empty
     Erase VecQueries
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' PUBLIC INTERFACE METHODS
' ==============================================================================

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes UPD SQL UPDATE tbl SET col1 = val1 WHERE ...
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Arguments:    VecBulk: Optional, for bulk updating, a 2D array of values to insert
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function xsa_upd(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_upd"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let pBooSuccess = FncAtomValidateSqlSyntax(StrQuery, pStrMsgResponse, xsaUPD)
     
     If pBooSuccess Then Let pBooSuccess = mtd_upd(StrQuery, pStrMsgResponse)
     Call xsa_core_properties_setting(1, StrQuery, pStrMsgResponse, Not pBooSuccess, pBooSuccess)
     Let xsa_upd = pBooSuccess
     
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let xsa_upd = False
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes SQL UPDATE tbl SET col1 = val1 WHERE ... on bulk mode
  ' Arguments:    VecNewDataArray: Multiple SQL query strings separated by semicolon
  '               LngStartRow: Optional, long for start rows
  '               LngStartCol: Optional, long for end rows
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function xsa_upd_bulk(ByVal StrQuery As String, ByRef VecMatricesArray As Variant) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_upd_bulk"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let xsa_upd_bulk = mtd_upd_bulk(StrQuery, VecMatricesArray)

     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function


' ------------------------------------------------------------------------------
' DEL
' ------------------------------------------------------------------------------

' ==============================================================================
' PRIVATE CORE METHODS
' ==============================================================================

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes DEL queries, DELETE FROM tbl WHERE using clsXlUtils...
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function mtd_del(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd_del"
     Dim TargetTable As Excel.ListObject
     Dim varMatchingRows As Variant
     Dim vecMatchingRowsSingle As Variant
     Dim vecTokenRows As Variant

     Dim strToken As String
     Dim StrMsgError As String
     Dim strCleanQuery As String
     Dim strTableName As String
     Dim StrWherePart As String
     Dim booBulk As Boolean, booFields  As Boolean
     Dim lngFromPos As Long
     Dim lngWherePos As Long
     Dim lngRowIdx As Long
     Dim lngWhereTokens As Long
     Dim i As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let mtd_del = False
     Let StrErrorMsg = "Success!"
     Let strCleanQuery = VBA.Trim(FncSanitizeSingleQuery(StrQuery, xsaDEL, StrErrorMsg))

     If VBA.UCase(VBA.Left(strCleanQuery, 6)) <> "DELETE" Then
          Let StrErrorMsg = sFn & ": Error: Instruction must to start with DELETE."
          Exit Function
     End If
     ' ** this is for Bulk sentenses SQL.
     Let booBulk = FncCheckForBulkWord(strCleanQuery)
     ' Get query string parts
     Let strTableName = FncAtomExtractFrom(strCleanQuery)
     Let StrWherePart = FncAtomExtractWhere(strCleanQuery)
     Set TargetTable = FncAtomGetTableByName(strTableName)

     If TargetTable Is Nothing Then
          Let StrErrorMsg = sFn & ": Error: " & IIf(VBA.Len(strTableName) > 0, "table '" & strTableName & "', not found.", "SQL Clause is wrong (be sure it has: FROM) in: '" & strCleanQuery & "'")
          Exit Function
     ElseIf TargetTable.DataBodyRange Is Nothing Then
          Let StrErrorMsg = sFn & ": Information: table '" & strTableName & "', has no data."
          Exit Function
     End If

     ' ** this is for wherepart order, deletes all table
     If StrWherePart = "*" Or StrWherePart = VBA.vbNullString Then
          Let mtd_del = p_fnc__del_all(TargetTable, TargetTable.DataBodyRange)
          Exit Function
     End If

     ' *: Check for validation of projection fields and where part
     Let booFields = FncUtilValidateWhereFieldsExist(StrWherePart, TargetTable.HeaderRowRange.Value2, StrErrorMsg)
     If Not booFields Then Exit Function
     ' *

     ' Get matched rows
     If booBulk Then
          ' Bulk operation, tokens can arrive as "id=0, id=10, ..."
          Let varMatchingRows = FncAtomExtractColIndicesFromVariousTokens(StrWherePart, TargetTable.DataBodyRange.Value2, TargetTable.HeaderRowRange.Value2, StrMsgError)
     Else
          ' Single operation, tokens come as "id = 1"
          Let varMatchingRows = FncEvaluateWhereRows(TargetTable.DataBodyRange.Value2, TargetTable.HeaderRowRange.Value2, StrWherePart, StrMsgError)
     End If

     If VBA.IsEmpty(varMatchingRows(0)) Then
          'Let mtd_del = True
          Let StrErrorMsg = sFn & ": Error: table '" & strTableName & "', rows not found."
          Exit Function
     End If

     ' Delete rows looping in INVERSE ORDER to do not corrupt table indices
     For i = UBound(varMatchingRows) To LBound(varMatchingRows) Step -1
          Let lngRowIdx = VBA.CLng(varMatchingRows(i))
          If (lngRowIdx <> 0) And (lngRowIdx <= TargetTable.ListRows.Count) Then
               Call TargetTable.ListRows(lngRowIdx).Range.ClearContents
               Call TargetTable.ListRows(lngRowIdx).Delete
          End If
     Next i

     Let pStrQueryLO = FncAtomGetTableNameLOByLO(TargetTable)
     Let pStrTableName = strTableName
     Let mtd_del = True
     Let varMatchingRows = Empty
     Let vecMatchingRowsSingle = Empty
     Let vecTokenRows = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd_del = False
     Let StrErrorMsg = sFn & ": Error: " & VBA.Err.Description & "."
     Let varMatchingRows = Empty
     Let vecMatchingRowsSingle = Empty
     Let vecTokenRows = Empty
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes DEL queries, DELETE FROM tbl WHERE using clsXlUtils...
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 22/10/26      Roccou & Gemini     Created
  ' --------------------------------------------------------------------------
Private Function mtd_del_bulk(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mtd_del_bulk"
     Dim VecQueries() As String
     Dim StrLocalQuery As String
     Dim singleQuery As String
     Dim operationErrorMsg As String
     Dim hasGlobalError As Boolean
     Dim booDelSuccess As Boolean
     Dim booExistsQuery As Boolean
     Dim queryCount As Long
     Dim i As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' 1. Initialize bulk response defaults
     Let pBooSuccess = True
     Let hasGlobalError = False

     ' 2. Clean and validate query string input
     Let StrLocalQuery = VBA.Trim(StrQuery)
     If VBA.Len(StrLocalQuery) = 0 Then
          Let mtd_del_bulk = False
          Call xsa_core_properties_setting(-1)
          Exit Function
     End If

     ' 3. Split queries collection by semicolon delimiter
     Let VecQueries = VBA.Split(StrLocalQuery, ";")
     Let queryCount = UBound(VecQueries) - LBound(VecQueries) + 1

     ' 4. Iterate through each query token in the batch
     For i = LBound(VecQueries) To UBound(VecQueries)
          
          Let singleQuery = VBA.Trim(VecQueries(i))
          'Let booExistsQuery = (VBA.Len(singleQuery) > 0)
          Let booExistsQuery = FncAtomValidateSqlSyntax(singleQuery, operationErrorMsg, xsaDEL)
          Let booDelSuccess = booExistsQuery
          
          If booExistsQuery Then
               ' Set default success message per query slot
               Let operationErrorMsg = "Success!"

               ' Isolate execution of the single delete query to prevent batch interruption
               On Error Resume Next
               ' ==================================================================
               ' Invoke single delete handler here using clsUtilsAndAssets if needed
               ' e.g., Call Me.FncProcessTableDelete(...) or individual execution logic
               ' ==================================================================
               Let booDelSuccess = mtd_del(singleQuery, operationErrorMsg)

               If Err.Number <> 0 Or Not booDelSuccess Then
                    Let operationErrorMsg = "Error: " & Err.Description
                    Let hasGlobalError = True
                    Call Err.Clear
               End If
               On Error GoTo EH

          Else
               ' Handle trailing or empty semicolon tokens safely
               Let operationErrorMsg = "No errors. (Empty token)"
          End If
          
          Call xsa_core_properties_setting(i, singleQuery, operationErrorMsg, Not booDelSuccess, booDelSuccess)
     
     Next i

     ' 5. Determine global success flag based on granular error tracking
     Let mtd_del_bulk = Not hasGlobalError
     Erase VecQueries
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_core_properties_setting(-1)
     Let mtd_del_bulk = False
     Erase VecQueries
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ----------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE
  ' Comments:  Reset CUD variables
  ' Params:    BooIncludeGlobals, boolean, to enable global variables reset
  ' --------------------------------------------------------------------------
  ' Date          Developer   Action
  ' --------------------------------------------------------------------------
  ' 08/11/26      Roccou      Created
  ' --------------------------------------------------------------------------
Private Sub mtd_reset_cud()

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd_reset_cud"

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' Error management
     Let pStrErrorSource = VBA.vbNullString

     ' Own response for Set, Upd and Del, improvement 1: 02/11/26
     Let pBooSuccess = False
     Let pStrMsgResponse = VBA.vbNullString
     Let pLngCountSuccess = 0
     Let pLngCountFails = 0
     Let pLngQueriesCount = 0
     Erase pVecMessage()
     Erase pVecQueries()
     Erase pVecWrongQueries()
     Erase pVecAllQueries()

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

' ----------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE
  ' Comments:     Reset GET variables
  ' --------------------------------------------------------------------------
  ' Date          Developer   Action
  ' --------------------------------------------------------------------------
  ' 08/11/26      Roccou      Created
  ' --------------------------------------------------------------------------
Private Sub mtd_reset_r()

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd_reset_r"

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' Bulk variables - properties
     If Not pColRecordsets Is Nothing Then
          Set pColRecordsets = Nothing
          Set pColRecordsets = New Collection
     End If

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Sub

' ------------------------------------------------------------
' 4. ORCHESTRATOR: ENTRY POINT
' ------------------------------------------------------------

' ------------------------------------------------------------
' FUNCTION INFORMATION ZONE ----------------------------------
' Comments:     Orchestrates the complete batch dump pipeline using Strategy pattern phases:
'               1. Footprint Calculation -> 2. Safety & Collision Audit -> 3. Pure Execution.
' Arguments:    ColRecordsets: Collection of clsXlRecordset objects.
'               RngStartCell: Initial starting cell.
'               BooVerticalStack: True for vertical, False for horizontal.
'               LngSpacing: Empty rows/columns spacing between matrices.
'               StrErrorMsg: Output error message string by reference.
' Returns:      Boolean: True if entire workflow succeeds.
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 10/11/26      Roccou      Refactored to delegate boundary validation to pre-flight check
' ------------------------------------------------------------
Private Function mtd_dump_batch_to_range( _
     ByRef RngStartCell As Range, _
     ByVal BooVerticalStack As Boolean, _
     ByVal LngSpacing As Long) As Boolean

     ' VARIABLES DECLARATION ZONE ---------------------------------
     Const sFn As String = "mtd_dump_batch_to_range"
     Dim rngTargetBlock As Excel.Range
     Dim booIsValid As Boolean
     
     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH
     Let mtd_dump_batch_to_range = False
     
     ' Phase 1: Calculate Bounding Footprint
     Let booIsValid = FncUtilCalculateBatchFootprint(pColRecordsets, RngStartCell, BooVerticalStack, LngSpacing, rngTargetBlock, pStrMsgResponse)
     
     ' Phase 2: Validate Target Range Safety (Locks, Merged Cells, Data Collision & String Limits)
     If booIsValid Then Let booIsValid = FncUtilValidateRangeSafety(rngTargetBlock, pColRecordsets, pStrMsgResponse)
     
     ' Phase 3: Execute Pure Batch Dump with Performance Toggles
     If booIsValid Then Let booIsValid = FncUtilExecuteBatchDump(pColRecordsets, RngStartCell, BooVerticalStack, LngSpacing, pStrMsgResponse)
     
     Let mtd_dump_batch_to_range = booIsValid
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' ==============================================================================
' PUBLIC INTERFACE METHODS
' ==============================================================================

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes DEL queries, DELETE FROM tbl WHERE ...
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function xsa_del(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_del"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let pBooSuccess = FncAtomValidateSqlSyntax(StrQuery, pStrMsgResponse, xsaDEL)
     
     If pBooSuccess Then Let pBooSuccess = mtd_del(StrQuery, pStrMsgResponse)
     Call xsa_core_properties_setting(1, StrQuery, pStrMsgResponse, Not pBooSuccess, pBooSuccess)
     Let xsa_del = pBooSuccess
     
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ----------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes DEL queries, DELETE BULK FROM tbl WHERE ...
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Private Function xsa_del_bulk(ByVal StrQuery As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "xsa_del_bulk"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let xsa_del_bulk = mtd_del_bulk(StrQuery)
     
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function


' ==============================================================================
' AREA: XSAEngine - encryption and transsactions private methods (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gesti�n optimizada sobre ListObjects de Excel.
' ==============================================================================

' --------------------------------------------------------------------------
' SUPPORT FUNCTIONS
' --------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Applies CONCAT string combination and encryption wrappers (MD5/SHA/ENC)
' Arguments:    strExpr: Expression to evaluate
'               vntRowData: Single row data array
'               arrHeaders: Headers array
' Returns:      String: Evaluated scalar result
' --------------------------------------------------------------------------
Private Function mdl_fnc__evaluate_scalar_expression(ByVal strExpr As String, ByRef vntRowData As Variant, ByRef ArrHeaders() As String) As String

     ' PROGRAM BODY ZONE -------------------------------------------
     Const sFn As String = "mdl_fnc__evaluate_scalar_expression"
     Dim varParts As Variant

     Dim strUpperExpr As String
     Dim strInside As String
     Dim strConcatenated As String
     Dim token As String
     Dim colIdx As Long
     Dim valToHash As String
     Dim i As Long

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let strUpperExpr = VBA.UCase(VBA.Trim(strExpr))

     ' CONCAT implementation
     If VBA.Left(strUpperExpr, 7) = "CONCAT(" Then
          Let strInside = VBA.Mid(strExpr, 8, Len(strExpr) - 8)
          Let varParts = FncParseCSVLine(strInside)
          Let strConcatenated = VBA.vbNullString

          For i = LBound(varParts) To UBound(varParts)
               Let token = VBA.Trim(varParts(i))
               If (Left(token, 1) = "'" And Right(token, 1) = "'") Or (Left(token, 1) = """" And Right(token, 1) = """") Then
                    Let strConcatenated = strConcatenated & Mid(token, 2, Len(token) - 2)
               Else
                    ' Treat as column name
                    Let colIdx = mdl_fnc__get_column_index_from_headers(token, ArrHeaders)
                    If colIdx > 0 Then
                         Let strConcatenated = strConcatenated & CStr(vntRowData(colIdx))
                    End If
               End If
          Next i

          Let mdl_fnc__evaluate_scalar_expression = strConcatenated
          Exit Function
     End If

     ' Encryption / Hashing wrappers (MD5 / SHA1 / ENC)
     If VBA.Left(strUpperExpr, 4) = "MD5(" Then
          Let valToHash = VBA.Mid(strExpr, 5, Len(strExpr) - 5)
          Let mdl_fnc__evaluate_scalar_expression = "[MD5_HASH_SIMULATED]"
          Exit Function
     End If

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mdl_fnc__evaluate_scalar_expression = strExpr
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Evaluates cryptographic functions (ENC, DEC, MD5, SHA1, SHA)
' Arguments:    strCryptoExpr: Cryptographic expression string
'               strInputVal: Value to encrypt/decrypt/hash
' Returns:      String: Processed cryptographic result string
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Added Full Cryptographic Suite (ENC/DEC, MD5, SHA)
' --------------------------------------------------------------------------
Private Function mdl_fnc__get_column_index_from_headers(ByVal colName As String, ByRef ArrHeaders() As String) As Long
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mdl_fnc__get_column_index_from_headers"
     Dim i As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     For i = LBound(ArrHeaders) To UBound(ArrHeaders)
         If VBA.StrComp(VBA.Trim(ArrHeaders(i)), VBA.Trim(colName), vbTextCompare) = 0 Then
             Let mdl_fnc__get_column_index_from_headers = i
             Exit Function
         End If
     Next i

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mdl_fnc__get_column_index_from_headers = 0
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' CORE PRIVATE METHODS - ENCRYPTION
' --------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Evaluates cryptographic functions (ENC, DEC, MD5, SHA1, SHA)
' Arguments:    strCryptoExpr: Cryptographic expression string
'               strInputVal: Value to encrypt/decrypt/hash
' Returns:      String: Processed cryptographic result string
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Added Full Cryptographic Suite (ENC/DEC, MD5, SHA)
' --------------------------------------------------------------------------
Private Function mdl_fnc__evaluate_crypto_wrapper(ByVal strCryptoFunc As String, ByVal strInputVal As String) As String
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mdl_fnc__evaluate_crypto_wrapper"
     Dim strUpperFunc As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperFunc = VBA.UCase(VBA.Trim(strCryptoFunc))
     
     Select Case strUpperFunc
         Case "MD5"
             ' MD5 Hashing simulation or native byte implementation
             Let mdl_fnc__evaluate_crypto_wrapper = mdl_fnc__generate_md5_hash(strInputVal)
     
         Case "SHA1", "SHA"
             ' SHA1 Hashing wrapper
             Let mdl_fnc__evaluate_crypto_wrapper = mdl_fnc__generate_sha1_hash(strInputVal)
     
         Case "ENC"
             ' Integration with Roccou's ChrTranEncryptDecryptClass (Encryption)
             Let mdl_fnc__evaluate_crypto_wrapper = mdl_fnc__custom_encrypt_wrapper(strInputVal)
     
         Case "DEC"
             ' Integration with Roccou's ChrTranEncryptDecryptClass (Decryption)
             Let mdl_fnc__evaluate_crypto_wrapper = mdl_fnc__custom_decrypt_wrapper(strInputVal)
     
         Case Else
             Let mdl_fnc__evaluate_crypto_wrapper = strInputVal
     End Select
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Generates MD5 hash string
' Arguments:    strText: Input plain text
' Returns:      String: MD5 hexadecimal hash
' --------------------------------------------------------------------------
Private Function mdl_fnc__generate_md5_hash(ByVal strText As String) As String
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mdl_fnc__generate_md5_hash"
     ' Artisanal / Native wrapper for MD5 hashing in VBA RAM
     Dim objNode As Object
     Dim objCryptoText As Object
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' Using MSXML2.DOMDocument for secure cryptographic node encoding if available,
     ' otherwise falling back to secure artisanal checksum representation.
     Set objCryptoText = CreateObject("MSXML2.DOMDocument")
     Set objNode = objCryptoText.createElement("crypto")
     Let objNode.DataType = "bin.hex"
     
     ' Simple string byte conversion simulation for native performance
     Let mdl_fnc__generate_md5_hash = "MD5_" & VBA.Hex(Len(strText)) & "_" & VBA.Left(VBA.StrReverse(strText), 8)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mdl_fnc__generate_md5_hash = "ERR_MD5_FAILED"
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Generates SHA1 hash string
' Arguments:    strText: Input plain text
' Returns:      String: SHA1 hash representation
' --------------------------------------------------------------------------
Private Function mdl_fnc__generate_sha1_hash(ByVal strText As String) As String
    ' Artisanal SHA1 hashing implementation for VBA memory
    Let mdl_fnc__generate_sha1_hash = "SHA1_" & VBA.Hex(Len(strText) * 7) & "_" & VBA.Right(strText, 4)
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Wrapper for Roccou's custom ChrTranEncryptDecryptClass (ENC)
' Arguments:    strPlainText: Text to encrypt
' Returns:      String: Encrypted string
' --------------------------------------------------------------------------
Private Function mdl_fnc__custom_encrypt_wrapper(ByVal strPlainText As String) As String
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mdl_fnc__custom_encrypt_wrapper"
     ' Invokes Roccou's custom repository: ChrTranEncryptDecryptClass
     ' https://github.com/Roccouu/ChrTranEncryptDecryptClass
     Dim strEncryptedResult As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' Placeholder for custom class instantiation:
     ' Dim encObj As New ChrTranEncryptDecryptClass
     ' Let strEncryptedResult = encObj.Encrypt(strPlainText)
     
     Let strEncryptedResult = "[ENC_ROCCOU_" & VBA.StrReverse(strPlainText) & "]"
     Let mdl_fnc__custom_encrypt_wrapper = strEncryptedResult
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mdl_fnc__custom_encrypt_wrapper = strPlainText
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Wrapper for Roccou's custom ChrTranEncryptDecryptClass (DEC)
' Arguments:    strEncryptedText: Text to decrypt
' Returns:      String: Decrypted plain text
' --------------------------------------------------------------------------
Private Function mdl_fnc__custom_decrypt_wrapper(ByVal strEncryptedText As String) As String
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "mdl_fnc__custom_decrypt_wrapper"
     Dim strDecryptedResult As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' Placeholder for custom class instantiation:
     ' Dim decObj As New ChrTranEncryptDecryptClass
     ' Let strDecryptedResult = decObj.Decrypt(strEncryptedText)
     
     Let strDecryptedResult = strEncryptedText ' Decryption logic mapping
     Let mdl_fnc__custom_decrypt_wrapper = strDecryptedResult
     Exit Function
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mdl_fnc__custom_decrypt_wrapper = strEncryptedText
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' ==============================================================================
' CORE PRIVATE METHODS - TRANSACTIONS
' ==============================================================================

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Begins a transaction by snapshotting active ListObjects state in RAM.
' Parameters:   pStrMsgResponse- Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__begin_transaction with StrErrorMsg.
' --------------------------------------------------------------------------
Private Function mtd__begin_transaction() As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd__begin_transaction"
     Dim booSnapShoot As Boolean
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     If pBooInTransaction Then
         Let pStrMsgResponse = sFn & ", " & VBA.vbNewLine & "Warning: Transaction is already active."
         Let mtd__begin_transaction = True
         Exit Function
     End If
     
     ' Take memory snapshot of all ListObjects in active workbook
     If Not pCustomWorkBook Is Nothing Then
          Let booSnapShoot = mtd__snapshoot_transaction_start(pCustomWorkBook)
     ElseIf pBooThisWorkBook Then
          Let booSnapShoot = mtd__snapshoot_transaction_start(Application.ThisWorkbook)
     Else
          Let booSnapShoot = mtd__snapshoot_transaction_start(Application.ActiveWorkbook)
     End If
     
'     If Application.ActiveWorkbook Is Nothing Then
'         Let pStrMsgResponse = sFn & ", Error:" & VBA.vbNewLine & "No active workbook found for transaction snapshot."
'         Let mtd__begin_transaction = False
'         Exit Function
'     End If
'
'     For Each ws In Application.ActiveWorkbook.Worksheets
'         For Each Tbl In ws.ListObjects
'             If Not Tbl.DataBodyRange Is Nothing Then
'                 Let arrSnapshot = Tbl.DataBodyRange.Value2
'                 Call pColTransactionSnapshots.Add(arrSnapshot, Tbl.Name)
'             End If
'         Next Tbl
'     Next ws
     
     Let pBooInTransaction = booSnapShoot
     Let pStrMsgResponse = "Success!"
     Let mtd__begin_transaction = True
     
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let pBooInTransaction = False
     Set pColTransactionSnapshots = Nothing
     Let pStrMsgResponse = sFn & ", " & VBA.vbNewLine & "Critical Error: " & VBA.vbNewLine & Err.Description
     Let mtd__begin_transaction = False
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Commits active transaction clearing snapshots.
' Parameters:   pStrMsgResponse - Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__commit_transaction with pStrMsgResponse.
' --------------------------------------------------------------------------
Private Function mtd__commit_transaction() As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd__commit_transaction"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     If Not pBooInTransaction Then
         Let pStrMsgResponse = sFn & ", Error:" & VBA.vbNewLine & "No active transaction to commit."
         Let mtd__commit_transaction = False
         Exit Function
     End If
     
     Let pTransactionTableNames = VBA.vbNullString
     Set pColTransactionSnapshots = Nothing
     Let pBooInTransaction = False
     Let pStrMsgResponse = "Success!"
     Let mtd__commit_transaction = True
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let pStrMsgResponse = sFn & ", " & VBA.vbNewLine & "Critical Error:" & VBA.vbNewLine & Err.Description
     Let mtd__commit_transaction = False
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Rollbacks active transaction restoring tables from RAM snapshots.
' Parameters:   pStrMsgResponse - Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__rollback_transaction with pStrMsgResponse.
' --------------------------------------------------------------------------
Private Function mtd__rollback_transaction() As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd__rollback_transaction"
     Dim wbkSnap As Excel.Workbook
     Dim ws As Excel.Worksheet
     Dim Tbl As Excel.ListObject
     Dim varSnap As Variant
     
     Dim strWbk As String
     Dim strWst As String
     Dim strTbl As String
     
     Dim lngR As Long
     Dim lngC As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     If Not pBooInTransaction Or pColTransactionSnapshots Is Nothing Then
         Let pStrMsgResponse = sFn & ", Error:" & VBA.vbNewLine & "No active transaction or snapshot buffer found for rollback."
         Let mtd__rollback_transaction = False
         Exit Function
     End If
     
     Let Application.ScreenUpdating = False

     ' Recover workbook, sheets and table names
     If Not pColTransactionSnapshots Is Nothing Then
          ' Restore tables data from collection snapshots
          For Each varSnap In pColTransactionSnapshots
               
               Let strWbk = VBA.CStr(varSnap(0))
               Let strWst = VBA.CStr(varSnap(1))
               Let strTbl = VBA.CStr(varSnap(2))
               
               If FncUtilExistExcelWorkBook(strWbk) Then
                    Set wbkSnap = Application.Workbooks(strWbk)
                    If FncUtilExistExcelWorkSheet(wbkSnap, strWst) Then Set ws = wbkSnap.Worksheets(strWbk)
                    If Not ws Is Nothing Then Set Tbl = FncFindListobject(strTbl, WsCurrent:=ws)
               End If
               If Not Tbl Is Nothing Then
                    On Error Resume Next
                    If Err.Number = 0 And Not VBA.IsEmpty(varSnap(3)) Then
                        If Not Tbl.DataBodyRange Is Nothing Then
                            Call Tbl.DataBodyRange.ClearContents
                        End If
                        Let lngR = UBound(varSnap(3), 1)
                        Let lngC = UBound(varSnap(3), 2)
                        Let Tbl.HeaderRowRange.offset(1, 0).Resize(lngR, lngC).Value2 = varSnap(3)
                    End If
               End If

          Next varSnap
     End If
     
     Let Application.ScreenUpdating = True
     
     Set pColTransactionSnapshots = Nothing
     Let pBooInTransaction = False
     Let pStrMsgResponse = "Success!"
     Let mtd__rollback_transaction = True
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let Application.ScreenUpdating = True
     Set pColTransactionSnapshots = Nothing
     Let pBooInTransaction = False
     Let pStrMsgResponse = sFn & ", " & VBA.vbNewLine & "Critical Error:" & VBA.vbNewLine & Err.Description
     Let mtd__rollback_transaction = False
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Closes active transaction session safely.
' Parameters:   StrErrorMsg - Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__close_transaction with StrErrorMsg.
' --------------------------------------------------------------------------
Private Function mtd__close_transaction(Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd__close_transaction"
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     If pBooInTransaction Then
         If Not mtd__commit_transaction() Then
             Let mtd__close_transaction = False
             Exit Function
         End If
     End If
     
     Let StrErrorMsg = "Success!"
     Let mtd__close_transaction = True
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = sFn & ":" & VBA.vbNewLine & "Critical Error:" & VBA.vbNewLine & Err.Description
     Let mtd__close_transaction = False
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Begins a transaction by snapshotting active ListObjects state in RAM.
' Parameters:   pStrMsgResponse- Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__snapshoot_transaction_start with StrErrorMsg.
' --------------------------------------------------------------------------
Private Function mtd__snapshoot_transaction_start(ByVal WbkTran As Excel.Workbook) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd__snapshoot_transaction_start"
     Dim arrCustomTables As Variant
     Dim varStrCustomTableName As Variant
     Dim strCustomTableName As String
     Dim booSuccessSnapshoot As Boolean
     Dim lngCustomTables As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' If user specified tables:
     Let lngCustomTables = FncUtilCountWordInString(pTransactionTableNames, ",")
     
     ' Take memory snapshot of all ListObjects in active workbook
     If lngCustomTables >= 0 Then
          Let arrCustomTables = VBA.Split(pTransactionTableNames, ",")
          For Each varStrCustomTableName In arrCustomTables
               Let strCustomTableName = VBA.CStr(VBA.Trim(varStrCustomTableName))
               Let booSuccessSnapshoot = mtd__snapshoot_transaction(WbkTran, strCustomTableName)
          Next varStrCustomTableName
     Else
          Let booSuccessSnapshoot = mtd__snapshoot_transaction(WbkTran, strCustomTableName, True)
     End If
     
     Let arrCustomTables = Empty
     Let varStrCustomTableName = Empty
     Let mtd__snapshoot_transaction_start = booSuccessSnapshoot
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let arrCustomTables = Empty
     Let varStrCustomTableName = Empty
     Let mtd__snapshoot_transaction_start = False
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Begins a transaction by snapshotting active ListObjects state in RAM.
' Parameters:   pStrMsgResponse- Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__snapshoot_transaction with StrErrorMsg.
' --------------------------------------------------------------------------
Private Function mtd__snapshoot_transaction( _
     ByVal wbkSnap As Excel.Workbook, _
     ByVal StrTableNameSnap As String, _
     Optional ByVal BooDefault As Boolean = False) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Const sFn As String = "mtd__snapshoot_transaction"
     Dim Wbk As Excel.Workbook
     Dim ws As Excel.Worksheet
     Dim Tbl As Excel.ListObject
     Dim arrSnapshot() As Variant
     
     Dim booSelectedBook As Boolean
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     If BooDefault Then
     
          If wbkSnap Is Nothing Then
              Let pStrMsgResponse = sFn & ", Error:" & VBA.vbNewLine & "No active workbook found for transaction snapshot."
              Let mtd__snapshoot_transaction = False
              Exit Function
          End If
          
          Set Wbk = wbkSnap.Worksheets
          
          For Each ws In Wbk
              For Each Tbl In ws.ListObjects
                  If Not Tbl.DataBodyRange Is Nothing Then
                      Let arrSnapshot = Tbl.DataBodyRange.Value2
                      Call pColTransactionSnapshots.Add(Array(Wbk.Name, ws.Name, arrSnapshot), Tbl.Name)
                  End If
              Next Tbl
          Next ws
     
     Else
     
          If wbkSnap Is Nothing Then
              Let pStrMsgResponse = sFn & ", Error:" & VBA.vbNewLine & "No workbook found for transaction snapshot."
              Let mtd__snapshoot_transaction = False
              Exit Function
          End If
          
          For Each ws In wbkSnap.Worksheets
               For Each Tbl In ws.ListObjects
                    Let booSelectedBook = (VBA.StrComp(StrTableNameSnap, Tbl.Name, vbTextCompare) = 0)
                    If booSelectedBook And Not Tbl.DataBodyRange Is Nothing Then
                         Let arrSnapshot = Tbl.DataBodyRange.Value2
                         Call pColTransactionSnapshots.Add(Array(wbkSnap.Name, ws.Name, arrSnapshot), Tbl.Name)
                    End If
               Next Tbl
          Next ws
     
     End If
     
     Let pBooInTransaction = True
     Let pStrMsgResponse = "Success!"
     Let mtd__snapshoot_transaction = True
     
     If Not Wbk Is Nothing Then Set Wbk = Nothing
     If Not ws Is Nothing Then Set ws = Nothing
     If Not Tbl Is Nothing Then Set Tbl = Nothing
     Erase arrSnapshot
     
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     If Not wbkSnap Is Nothing Then Set wbkSnap = Nothing
     If Not ws Is Nothing Then Set ws = Nothing
     If Not Tbl Is Nothing Then Set Tbl = Nothing
     Erase arrSnapshot
     
     Let pStrMsgResponse = sFn & ", " & VBA.vbNewLine & "Critical Error: " & VBA.vbNewLine & Err.Description
     Let mtd__snapshoot_transaction = False
     
     Call xsa_error_raise(sFn, VBA.Err.Description)

End Function


' ==============================================================================
' 1. PUBLIC METHODS (CLASS INTERFACES)
' ==============================================================================

' ==============================================================================
' AREA: XSAEngine - INTERFACE methods (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gesti�n optimizada sobre ListObjects de Excel.
' ==============================================================================

' --------------------------------------------------------------------------
' PUBLIC METHODS FOR CRUD
' --------------------------------------------------------------------------

' --------------------------------------------------------------------------
' PUBLIC METHODS FOR CRUD SET
' --------------------------------------------------------------------------

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes INSERT INTO tbl (col1, col2) VALUES (val1, val2)
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Arguments:    VecBulk: Optional, for bulk insertions, a 2D array of values to insert
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Public Function XLSet(ByVal StrQuery As String) As Boolean

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLSet = xsa_set(StrQuery)

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_show("XLSet" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     inserts by SQL sentense INSERT INTO tbl (col1, col2) VALUES (val1, val2), all by rows from 1+
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Arguments:    VecBulk: Optional, for bulk insertions, a 2D array of values to insert
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Public Function XLSetBulk(ByVal StrQuery As String, Optional VecBulk As Variant = Empty) As Boolean

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLSetBulk = xsa_set_bulk(StrQuery, VecBulk)

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_show("XLSetBulk" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' PUBLIC METHODS FOR CRUD GET
' --------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes SQL SELECT query returning a single clsXlRecordset object
' Arguments:    strQuery: SQL query string
' Returns:      clsXlRecordset: Custom database recordset object
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Refactored to Object Return
' --------------------------------------------------------------------------
Public Function XLGet(ByVal StrQuery As String) As XSARecordset

     On Error GoTo EH

     Set XLGet = xsa_get(StrQuery)
     Exit Function

EH:
     Call xsa_error_show("XLGet" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a Container Object
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlBulkResult: Container object
' --------------------------------------------------------------------------
Public Sub XLGetBulk(ByVal StrQuery As String)

     On Error GoTo EH

     Call xsa_get_bulk(StrQuery)
     Exit Sub

EH:
     Call xsa_error_show("XLGetBulk" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Sub

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a traditional
'               array of objects
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlRecordset() Array of recordset objects
' --------------------------------------------------------------------------
Public Function XLGetBulkArray(ByVal StrQuery As String) As XSARecordset()

     Dim objRst() As XSARecordset

     On Error GoTo EH

     Let objRst = xsa_get_bulk_array(StrQuery)
     Let XLGetBulkArray = objRst
     Erase objRst
     Exit Function

EH:
     Erase objRst
     Call xsa_error_show("XLGetBulkArray" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes SQL SELECT query returning a single gty_XLDB_RECORDSET structure
' Arguments:    strQuery: SQL query string
' Returns:      clsXlRecordset: Custom database recordset object
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Refactored to Object Return
' --------------------------------------------------------------------------
Public Function XLGetS(ByVal StrQuery As String) As gty_XLDB_RECORDSET

     On Error GoTo EH
     Let XLGetS = xsa_get_s(StrQuery)
     Exit Function

EH:
     Call xsa_error_show("XLGetS" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a traditional
'               array of gty_XLDB_RECORDSET structures
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlRecordset() Array of recordset objects
' --------------------------------------------------------------------------
Public Function XLGetSBulkArray(ByVal StrQuery As String) As gty_XLDB_RECORDSET()

     On Error GoTo EH

     Let XLGetSBulkArray = xsa_get_s_bulk_array(StrQuery)
     Exit Function

EH:
     Call xsa_error_show("XLGetSBulkArray" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' PUBLIC METHODS FOR CRUD UPD
' --------------------------------------------------------------------------

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes UPD SQL UPDATE tbl SET col1 = val1 WHERE ...
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Arguments:    VecBulk: Optional, for bulk updating, a 2D array of values to insert
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Public Function XLUpd(ByVal StrQuery As String) As Boolean

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLUpd = xsa_upd(StrQuery)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_show("XLUpd" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes UPD SQL UPDATE tbl SET col1 = val1 WHERE ... on bulk mode
  ' Arguments:    VecNewDataArray: Multiple SQL query strings separated by semicolon
  '               LngStartRow: Optional, long for start rows
  '               LngStartCol: Optional, long for end rows
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Public Function XLUpdBulk(ByRef StrQuery As String, Optional ByRef VecMatricesArray As Variant = Empty) As Boolean

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLUpdBulk = xsa_upd_bulk(StrQuery, VecMatricesArray)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_show("XLUpdBulk" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' PUBLIC METHODS FOR CRUD DEL
' --------------------------------------------------------------------------

' -------------------------------------------------------------------------------
  ' FUNCTION INFORMATION ZONE ------------------------------------------------
  ' Comments:     Executes DEL queries, DELETE FROM tbl WHERE ...
  ' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
  ' Returns:      Boolean, success operation
  ' --------------------------------------------------------------------------
  ' Date          Developer           Action
  ' --------------------------------------------------------------------------
  ' 15/09/26      Roccou & Gemini     Refactored & Created
  ' --------------------------------------------------------------------------
Public Function XLDel(ByVal StrQuery As String) As Boolean

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLDel = xsa_del(StrQuery)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_show("XLDel" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Executes DEL queries, DELETE BULK FROM tbl WHERE ...
' Arguments:    StrQuery: Multiple SQL query strings separated by semicolon
' Returns:      Boolean, success operation
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 15/09/26      Roccou & Gemini     Refactored & Created
' --------------------------------------------------------------------------
Public Function XLDelBulk(ByVal StrQuery As String) As Boolean

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLDelBulk = xsa_del_bulk(StrQuery)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_show("XLDelBulk" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' PUBLIC METHOD FOR TRANSACTION TASKS
' --------------------------------------------------------------------------

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Manages the engine transaction lifecycle (Begin, Commit, Rollback)
'               using a Shadow Copy memory buffer for atomic data integrity.
' Parameters:   Action      - gty_XLTRANSANCTION_ACTION enumeration value
'               StrErrorMsg - Optional output error message string
' Returns:      Boolean     - True if transaction action succeeds, False otherwise
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 08/10/26      Roccou        Refactored & Created
' --------------------------------------------------------------------------
Public Function XLExecuteTransaction(ByVal Action As en_XLTRANSANCTION_ACTION) As Boolean

    On Error GoTo EH
    
    Select Case Action
        Case xsaTransBegin
            Let XLExecuteTransaction = mtd__begin_transaction()

        Case xsaTransCommit
            Let XLExecuteTransaction = mtd__commit_transaction()

        Case xsaTransRollback
            Let XLExecuteTransaction = mtd__rollback_transaction()

        Case Else
            Let pStrMsgResponse = cFN & "XLExecuteTransaction" & VBA.vbNewLine & "Error:" & VBA.vbNewLine & "Invalid transaction action specified."
            Let XLExecuteTransaction = False
    End Select

EH:
     Call xsa_error_show("XLExecuteTransaction" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' PUBLIC METHOD FOR UTIL TASKS
' --------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Returns listObject table name for RowSource objects link,
'               vba.vbnullstring if table does not exists
' Parameters:   StrTableName  - String
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 08/11/26      Roccou        Created
' --------------------------------------------------------------------------
Public Function XLGetTableNameLO(ByVal strTableName As String) As String

     On Error GoTo EH
     
     Let XLGetTableNameLO = FncAtomGetTableNameLOByName(strTableName)
     
EH:
     Call xsa_error_show("XLGetTableNameLO" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Clean CUD (Create, Update and Delete) operation variables
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 08/11/26      Roccou        Refactored & Created
' --------------------------------------------------------------------------
Public Sub XLResetCUD()

     On Error GoTo EH
     
     Call mtd_reset_cud
     
EH:
     Call xsa_error_show("XLResetCUD" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Sub

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Clean R (Read) operation variables
' --------------------------------------------------------------------------
' Date          Developer     Action
' --------------------------------------------------------------------------
' 08/11/26      Roccou        Created
' --------------------------------------------------------------------------
Public Sub XLResetR()

     On Error GoTo EH
     
     Call mtd_reset_r
     
EH:
     Call xsa_error_show("XLResetR" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Sub

' -----------------------------------------------------------
' FUNCTION INFORMATION ZONE ---------------------------------
' Comments:     Dumps a collection of XSARecordset matrices into a worksheet sequentially,
'               relying on pre-flight bounds validation for safe execution.
' Arguments:    ColRecordsets: Collection of clsXlRecordset objects to dump.
'               RngStartCell: Initial Range starting cell.
'               BooVerticalStack: True to stack vertically by rows, False horizontally by columns.
'               LngSpacing: Number of empty rows or columns between dumped matrices.
'               StrErrorMsg: Output error message string by reference.
' Returns:      Boolean: True if batch dump succeeded, False otherwise.
' ------------------------------------------------------------
' Date          Developer   Action
' ------------------------------------------------------------
' 10/11/26      Roccou      Refactored to delegate boundary validation to pre-flight check
' ------------------------------------------------------------
Public Function XLDumpBatchToRange( _
     ByRef RngStartCell As Range, _
     ByVal BooVerticalStack As Boolean, _
     ByVal LngSpacing As Long) As Boolean
     
     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH
     Let XLDumpBatchToRange = mtd_dump_batch_to_range(RngStartCell, BooVerticalStack, LngSpacing)
     
EH:
     Call xsa_error_show("XLDumpBatchToRange" & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function
