VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "XSARecordset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' A. MODULE INFORMATION AREA
' ==============================================================================

' ==============================================================================
' CLASS: XSAEngine::XSARecordset (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Recordset for 1 to bulk requests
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
' ================================ CREDITS ================================
' Acknowledgments to
'  - Gemini
'  - StarUML v7.0
'  - Pencil v3.1.1
'  - VSCode v1.146
'  - MS Excel v16
'  - VBA7.1 V1158
'
' Roccou: Lets go for more!
' GitHub: https://github.com/roccouu/
' 2026, POTOSÍ - BOLIVIA
' Acknowledgments to Dark World Systems & Alter Ego Projects
' =========================================================================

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
Private pStrErrorSource As String
Private pStrQuery As String

' Variables de control de navegación interna estilo cursor
Private pLngCurrentRow As Long

'* F1
Private Const cFN As String = "XSARst::"
Private sFn As String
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

Public Property Let strTableNameLO(ByVal rhs As String): Let pStrTableNameLO = rhs: End Property
Public Property Get strTableNameLO() As String: strTableNameLO = pStrTableNameLO: End Property

Public Property Let strTableName(ByVal rhs As String): Let pStrTableName = rhs: End Property
Public Property Get strTableName() As String: strTableName = pStrTableName: End Property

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

' ==============================================================================
' RECORDSET PRIVATE METHODS
' ==============================================================================

' ------------------------------------------------------------
' ERRORS MANAGEMENT
' ------------------------------------------------------------

Private Sub xsa_error_raise(ByVal StrErrorSource As String, ByVal StrDescription As String)
     If Not VBA.Err.Number = 0 Then
          Let pStrErrorSource = pStrErrorSource & VBA.vbNewLine & StrErrorSource
          Call VBA.Err.Raise(VBA.Err.Number, pStrErrorSource, StrDescription)
     End If
End Sub

Private Sub xsa_error_show(ByVal StrErrorDescription, ByVal VbaIcon As VbMsgBoxStyle)
     If Not VBA.Err.Number = 0 Then
          Let pStrErrorSource = "Source:" & VBA.vbNewLine & cFN & pStrErrorSource & VBA.vbNewLine & VBA.vbNewLine & "Description: " & StrErrorDescription
          Call VBA.MsgBox(pStrErrorSource, vbOKOnly + VbaIcon, "XSAEngine")
          Let pStrErrorSource = VBA.vbNullString
     End If
End Sub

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
Public Function fnc_util_calculate_batch_footprint( _
     ByRef RngStartCell As Range, _
     ByVal LngSpacing As Long, _
     ByRef rngTargetBlock As Excel.Range, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------
     Dim wsTarget As Excel.Worksheet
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
     Let fnc_util_calculate_batch_footprint = False
     Let StrErrorMsg = "Success!"
     Let sFn = "fnc_util_calculate_batch_footprint"
     Let booIsValid = True
     Let vecMatrix = pVecArray
     
     If Not VBA.IsArray(vecMatrix) Or RngStartCell Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Invalid collection or start cell reference or Matrix data doesn't exists."
     End If
     
     If booIsValid And VBA.IsEmpty(vecMatrix) Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Matrix data is empty."
     End If
     
     If booIsValid Then
          Set wsTarget = RngStartCell.Worksheet
          Let lngMaxRows = wsTarget.Rows.Count
          Let lngMaxCols = wsTarget.Columns.Count
          Let lngCursorRow = RngStartCell.Row
          Let lngCursorCol = RngStartCell.Column
          
          Let lngTotalRows = 0
          Let lngTotalCols = 0
          
          Let lngMatRows = UBound(vecMatrix, 1) - LBound(vecMatrix, 1) + 1
          Let lngMatCols = UBound(vecMatrix, 2) - LBound(vecMatrix, 2) + 1
               
          Let booPass = (lngMatRows > 0 And lngMatCols > 0)
          If booPass Then
               Let lngTotalRows = lngTotalRows + lngMatRows
               If lngMatCols > lngTotalCols Then Let lngTotalCols = lngMatCols
               Let lngTotalCols = lngTotalCols + lngMatCols
               If lngMatRows > lngTotalRows Then Let lngTotalRows = lngMatRows
          
               Let lngTotalRows = lngTotalRows + LngSpacing
               Let lngTotalCols = lngTotalCols + LngSpacing
          
               If (lngCursorRow + lngTotalRows - 1) > lngMaxRows Or (lngCursorCol + lngTotalCols - 1) > lngMaxCols Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Batch footprint exceeds worksheet physical boundaries."
               Else
                    Set rngTargetBlock = wsTarget.Cells(lngCursorRow, lngCursorCol).Resize(lngTotalRows, lngTotalCols)
               End If
          End If
     End If
     
     Let fnc_util_calculate_batch_footprint = booIsValid

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     If Not wsTarget Is Nothing Then Set wsTarget = Nothing
     Let vecMatrix = Empty
     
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
Public Function fnc_util_validate_range_safety( _
     ByRef rngTargetBlock As Excel.Range, _
     ByRef StrErrorMsg As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------
     Dim wsTarget As Excel.Worksheet
     Dim wbTarget As Excel.Workbook
     Dim cellItem As Excel.Range
     Dim vecMatrix As Variant
     Dim booIsValid As Boolean, booPass As Boolean
     Dim booHasData As Boolean
     Dim lngResponse As Long
     Dim lngRowIdx As Long, lngColIdx As Long
     Dim varVal As Variant
     
     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let fnc_util_validate_range_safety = False
     Let StrErrorMsg = "Success!"
     Let sFn = "fnc_util_validate_range_safety"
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
          Let vecMatrix = pVecArray
          If VBA.IsArray(vecMatrix) Then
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
     End If

     Let fnc_util_validate_range_safety = booIsValid

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     If Not wsTarget Is Nothing Then Set wsTarget = Nothing
     If Not wbTarget Is Nothing Then Set wbTarget = Nothing
     If Not cellItem Is Nothing Then Set cellItem = Nothing
     Let vecMatrix = Empty
     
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
Public Function fnc_util_execute_batch_dump( _
     ByRef RngStartCell As Range, _
     ByVal LngSpacing As Long, _
     ByRef StrErrorMsg As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE ----------------------------
     Dim wsTarget As Excel.Worksheet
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
     Let fnc_util_execute_batch_dump = False
     Let StrErrorMsg = "Success!"
     Let sFn = "fnc_util_execute_batch_dump"
     Let booIsValid = True
     Let vecMatrix = pVecArray
     
     ' Performance Optimization Toggles
     Let xlCalcState = Application.Calculation
     Application.ScreenUpdating = False
     Application.Calculation = xlCalculationManual
     Application.EnableEvents = False
     
     Set wsTarget = RngStartCell.Worksheet
     Let lngCursorRow = RngStartCell.Row
     Let lngCursorCol = RngStartCell.Column
     
     If VBA.IsArray(vecMatrix) Then
          Let lngMatRows = UBound(vecMatrix, 1) - LBound(vecMatrix, 1) + 1
          Let lngMatCols = UBound(vecMatrix, 2) - LBound(vecMatrix, 2) + 1
          
          If lngMatRows > 0 And lngMatCols > 0 Then
               Let wsTarget.Cells(lngCursorRow, lngCursorCol).Resize(lngMatRows, lngMatCols).Value2 = vecMatrix
          End If
     End If
     
     Let fnc_util_execute_batch_dump = booIsValid

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     ' Guarantee environment restoration on runtime fault
     Application.EnableEvents = True
     Application.Calculation = xlCalcState
     Application.ScreenUpdating = True
     
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
End Function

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
Public Function mtd_dump_batch_to_range( _
     ByRef RngStartCell As Range, _
     ByVal LngSpacing As Long) As Boolean

     ' VARIABLES DECLARATION ZONE ---------------------------------
     Dim rngTargetBlock As Excel.Range
     Dim booIsValid As Boolean
     
     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH
     Let sFn = "mtd_dump_batch_to_range"
     Let mtd_dump_batch_to_range = False
     
     ' Phase 1: Calculate Bounding Footprint
     Let booIsValid = fnc_util_calculate_batch_footprint(RngStartCell, LngSpacing, rngTargetBlock, pStrMsgError)
     
     ' Phase 2: Validate Target Range Safety (Locks, Merged Cells, Data Collision & String Limits)
     If booIsValid Then Let booIsValid = fnc_util_validate_range_safety(rngTargetBlock, pStrMsgError)
     
     ' Phase 3: Execute Pure Batch Dump with Performance Toggles
     If booIsValid Then Let booIsValid = fnc_util_execute_batch_dump(RngStartCell, LngSpacing, pStrMsgError)
     
     Let mtd_dump_batch_to_range = booIsValid
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call xsa_error_raise(sFn, VBA.Err.Description)
     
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
Public Function DumpToRange(ByRef rTarget As Range, Optional ByVal LngSpacing As Long = 1) As Boolean
    
     On Error GoTo EH
     
     Let DumpToRange = mtd_dump_batch_to_range(rTarget, LngSpacing)
     
EH:
     Call xsa_error_show(VBA.Err.Description, vbInformation)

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
