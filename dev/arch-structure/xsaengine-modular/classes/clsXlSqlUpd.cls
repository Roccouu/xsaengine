VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlSqlUpd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlSqlAEngine - clsXlSqlUpd (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gestión optimizada sobre ListObjects de Excel.
' ==============================================================================

Private sFN As String

' ==============================================================================
' ERRORS MANNAGEMENT AND ASSERTSIONS
' ==============================================================================

Private Sub Debug_assert(ByVal Cond As Boolean, Optional Origin As String = VBA.vbNullString)

     #If Debugging Then
          Debug.Assert Cond
          If Not Cond Then Debug.Print "Debugged from: " & Origin
     #End If

End Sub

Private Sub Debug_print(ParamArray CPrintableData() As Variant)

     #If Debugging Then
          Debug.Print "MDL::-Debug_print: " & VBA.Join(CPrintableData, vbTab)
     #End If

End Sub

Private Sub Debug_msgbox(ByVal DStrWhat As String)

     #If Debugging Then
          Call VBA.MsgBox(DStrWhat, vbInformation, Application.Name)
     #End If

End Sub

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
     Dim booAllSet As Boolean
     Dim booAllWhere As Boolean
     Dim booSuccessOp As Boolean
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let booSuccessOp = False
     Let booAllSet = (VBA.InStr(1, strSetPart, "*", vbTextCompare) > 0)
     Let booAllWhere = (VBA.InStr(1, StrWherePart, "*", vbTextCompare) > 0)
     
     ' ============================================================================
     ' GANDALF LOGIC: Auto-generate repeated-value matrices if data vector is missing
     ' ============================================================================
     If IsEmpty(VecData) Then
          'Let VecData = fnc_upd_generate_repeated_bulk_data(TargetTable, strSetPart, StrWherePart, booAllSet, booAllWhere, StrErrorMsg)
          Let VecData = fnc_upd_generate_repeated_bulk_data(TargetTable.ListRows.Count, TargetTable.ListColumns.Count, strSetPart, StrWherePart, booAllSet, booAllWhere, StrErrorMsg)
          If VBA.IsEmpty(VecData) Then
               Let fnc_upd__check_for_bulkwork = False
               Exit Function
          End If
     End If
     
     ' ROUTING EVALUATION (Passing StrErrorMsg to downstream handlers) ----
     ' 1. SET * WHERE *        -> Update All table with array(x, y)
     If booAllSet And booAllWhere Then
          Let booSuccessOp = fnc_upd__check_for_bulkwork__alltable(TargetTable, VecData, StrErrorMsg)
     
     ' 2. SET * WHERE fld = val  -> Update All row(s) with array(x, 0)
     ElseIf booAllSet And Not booAllWhere Then
          Let booSuccessOp = fnc_upd__check_for_bulkwork__allrow(TargetTable, VecData, StrWherePart, StrErrorMsg)
     
     ' 3. SET fld = val WHERE *  -> Update All col(s) with array(0, y)
     ElseIf Not booAllSet And booAllWhere Then
          Let booSuccessOp = fnc_upd__check_for_bulkwork__allcol(TargetTable, VecData, strSetPart, StrErrorMsg)
     
     ' 4. No bulk case (Standard update fallback)
     Else
          Let booSuccessOp = False
     End If
     
     Let fnc_upd__check_for_bulkwork = booSuccessOp
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork, Error: " & Err.Description
     Let fnc_upd__check_for_bulkwork = False
     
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
     Dim clsBulk As clsXlParent
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim booSuccessAll As Boolean
     Dim lngVecCols As Long
     Dim lngVecRows As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let fnc_upd__check_for_bulkwork__alltable = False
     Let booSuccessAll = False
     
     If TargetTable Is Nothing Then
          Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__alltable, Error: TargetTable reference is Nothing."
          Exit Function
     End If
     
     If IsEmpty(VecData) Then
          Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__alltable, Error: VecData array is empty for full table update."
          Exit Function
     End If
     
     Set clsBulk = New clsXlParent
     Set mdlUtils = New clsXlUtilsAndAssets
     
     With clsBulk
          
          Let lngVecRows = mdlUtils.FncUtilGetArrayRows(VecData)
          Let lngVecCols = mdlUtils.FncUtilGetArrayCols(VecData)
          
          If (Not lngVecCols <= TargetTable.ListColumns.Count) Or (Not lngVecRows <= TargetTable.ListRows.Count) Then
                    
               Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__alltable, Error: " & VBA.vbNewLine & _
               IIf(Not lngVecCols = TargetTable.ListColumns.Count, "Columns of matrix you sent are too long than target table '" & TargetTable.Name & "' columns.", VBA.vbNullString) & VBA.vbNewLine & _
               IIf(Not lngVecCols = TargetTable.ListColumns.Count, "Rows of matrix you sent are too long than target table '" & TargetTable.Name & "' rows.", VBA.vbNullString) & VBA.vbNewLine

          Else
          
               Set .TargetRange = TargetTable.DataBodyRange
               Dim rngLocal As Range
               Set rngLocal = TargetTable.DataBodyRange.Range("A1")
               Call rngLocal.Resize(UBound(VecData, 1), UBound(VecData, 2)).Select
               Set rngLocal = Nothing
               Let booSuccessAll = .UpdateBulk(VecData)
               If Not booSuccessAll Then
                    Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__alltable: " & VBA.vbNewLine & "Error: clsXlParent.UpdateBulk execution failed."
               End If
               
          End If
          
     End With
     
     Let fnc_upd__check_for_bulkwork__alltable = booSuccessAll
     
     ' CLEANUP ZONE ------------------------------------------------
     If Not clsBulk Is Nothing Then Set clsBulk = Nothing
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__alltable, Critical Error: " & Err.Description
     Let fnc_upd__check_for_bulkwork__alltable = False
     If Not clsBulk Is Nothing Then Set clsBulk = Nothing
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing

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
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim rngUpdData As Range
     Dim vecVilWhere As Variant
     Dim varMatchingRows As Variant
     
     Dim StrMsgErrorAux As String
     Dim StrPrcMsgErrorAux As String
     Dim strColName As String
     Dim strOp As String
     Dim StrValue As String
     Dim booExistErrors As Boolean
     Dim lngRowIdx As Long
     Dim lngColIdx As Long
     Dim lngRawCols As Long
     Dim lngRawRows As Long
     Dim lngRawRowsTotal As Long
     Dim lngLBound As Long
     Dim lngUBound As Long
     Dim lngArrayDimension As Long
     Dim i As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Set mdlUtils = New clsXlUtilsAndAssets
     Let StrPrcMsgErrorAux = VBA.vbNullString
     Let fnc_upd__check_for_bulkwork__allrow = False
     Let booExistErrors = False
     
     With mdlUtils

          If TargetTable Is Nothing Or VBA.Len(StrWherePart) <= 0 Or VBA.IsEmpty(VecData) Then
               Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allrow, Error: " & VBA.vbNewLine & _
                    IIf(TargetTable Is Nothing, "TargetTable is Nothing.", VBA.vbNullString) & VBA.vbNewLine & _
                    IIf(VBA.IsEmpty(VecData), "TargetTable has not such any data.", VBA.vbNullString) & VBA.vbNewLine & _
                    IIf(VBA.Len(StrWherePart) <= 0, "Wich row will affect?, fix it in WHERE clause.", VBA.vbNullString)
               Exit Function
          End If
          
          Let lngArrayDimension = .FncUtilArrayDimension(VecData)
          If lngArrayDimension > 1 Then
               Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allrow, Error: " & VBA.vbNewLine & _
               "VecMatrixArray, one dimension array is required (1D). This array must to contain vector rows 1xN."
               Exit Function
          End If
          
          Let vecVilWhere = VBA.Split(StrWherePart, ",")
          ReDim varMatchingRows(LBound(vecVilWhere) To UBound(vecVilWhere))
          
          ' 1. Parse each condition in the comma-separated WHERE list to locate target row indices
          Let StrMsgErrorAux = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allrow, Error: " & VBA.vbNewLine
          Let lngRawRows = -1
          Let lngLBound = LBound(vecVilWhere)
          Let lngUBound = UBound(vecVilWhere)
          
          For i = lngLBound To lngUBound
               Let StrWherePart = VBA.CStr(vecVilWhere(i))
               Call .PrcParseCondition(StrWherePart, strColName, strOp, StrValue, StrPrcMsgErrorAux)
               If VBA.Len(StrPrcMsgErrorAux) > 0 Then
                    Let StrMsgErrorAux = StrMsgErrorAux & VBA.vbNewLine & StrPrcMsgErrorAux
               End If
               
               Let lngColIdx = .FncGetColumnIndex(TargetTable, strColName)
               If lngColIdx <= 0 Then
                    Let StrMsgErrorAux = StrMsgErrorAux & VBA.vbNewLine & "Column '" & strColName & "' in WHERE clause does not exist."
                    Let booExistErrors = True
               Else
                    Let lngRowIdx = .FncGetRowIndex(TargetTable, lngColIdx, StrValue)
                    If lngRowIdx <= 0 Then
                         Let StrMsgErrorAux = StrMsgErrorAux & VBA.vbNewLine & "Row matching column '" & strColName & "' with value '" & StrValue & "' was not found."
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
               Let lngUBound = UBound(varMatchingRows)
               For i = lngLBound To lngUBound
                    
                    Let lngRowIdx = VBA.CLng(varMatchingRows(i))
                    Let lngRawCols = .FncUtilGetArrayCols(VecData(i))
                    Let lngRawRows = .FncUtilGetArrayRows(VecData(i))
                    Let lngRawRowsTotal = lngRowIdx + (lngRawRows - 1)
                    
                    If lngRawCols > TargetTable.ListColumns.Count Or lngRawRowsTotal > TargetTable.ListRows.Count Then
                         Let StrMsgErrorAux = StrMsgErrorAux & VBA.vbNewLine & "The matrix in position " & lngRawCols & " you sent has more columns than columns of the target table."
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
     
     End With
     
     If booExistErrors Then Let StrErrorMsg = StrMsgErrorAux
     Let fnc_upd__check_for_bulkwork__allrow = Not booExistErrors
     
     ' CLEANUP ZONE ------------------------------------------------
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     Erase vecVilWhere
     Erase varMatchingRows
     Set rngUpdData = Nothing
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allrow, Critical Error: " & Err.Description
     Let fnc_upd__check_for_bulkwork__allrow = False
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     Erase vecVilWhere
     Erase varMatchingRows
     Set rngUpdData = Nothing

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
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim rngUpdData As Range
     Dim varAssignments As Variant
     Dim vecDataLocal As Variant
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
     Let strRowErrors = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allcol, Error: " & VBA.vbNewLine
     Let booExistErrors = False
     
     If TargetTable Is Nothing Then
          Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allcol, Error: TargetTable is Nothing."
          Exit Function
     End If
     
     Set mdlUtils = New clsXlUtilsAndAssets
     
     With mdlUtils
          
          Let lngArrayDimension = .FncUtilArrayDimension(VecData)
          If lngArrayDimension > 1 Then
               Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allcol, Error: " & VBA.vbNewLine & _
               "VecMatrixArray, one dimension array is required (1D). This array must to contain vector columns Nx1."
               Exit Function
          End If
          
          ' Validate SET clause structure format (expecting field names list)
          'If VBA.InStr(1, strSetPart, "=", vbTextCompare) > 0 Then
          If VBA.Len(strSetPart) > 0 Then
          
               ' Parse target column names from SET part
               Let varAssignments = .FncParseCSVLine(strSetPart)
               ' Just work with arrays with same sizes
               If Not UBound(varAssignments) = UBound(VecData) Then
                    Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allcol, Error: " & VBA.vbNewLine & _
                    "VecMatrixArray, You want to affect " & UBound(varAssignments) & " fields (" & strSetPart & "), your vector matrices array must to contain same quantity of matrices."
                    Exit Function
               End If
               
               ' Iterate through columns and apply corresponding bulk column data from VecData
               For k = LBound(varAssignments) To UBound(varAssignments)
                    Let strAssign = VBA.CStr(varAssignments(k))
                    If VBA.InStr(1, strAssign, "=", vbTextCompare) > 0 Then
                         Let strColName = VBA.Trim(VBA.Left(strAssign, VBA.InStr(1, strAssign, "=", vbTextCompare) - 1))
                         Let lngColIdx = .FncGetColumnIndex(TargetTable, strColName)
                    Else
                         Let strColName = VBA.Trim(strAssign)
                         Let lngColIdx = .FncGetColumnIndex(TargetTable, strColName)
                    End If
                    
                    If lngColIdx <= 0 Then
                         Let strRowErrors = strRowErrors & VBA.vbNewLine & "Column '" & strColName & "' specified in SET clause does not exist."
                         Let booExistErrors = True
                    Else
                         
                         Let vecDataLocal = VecData(k)
                         If Not VBA.IsEmpty(vecDataLocal) And VBA.IsArray(vecDataLocal) Then
                              Let lngVecDataCols = .FncUtilGetArrayCols(vecDataLocal)
                              Let lngVecDataRows = .FncUtilGetArrayRows(vecDataLocal)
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
                         Let vecDataLocal = Empty
                    
                    End If
               Next k
          
          Else
               
               Let strRowErrors = strRowErrors & VBA.vbNewLine & "Column-oriented bulk update expects field names in SET clause, not assignments."
               Let booExistErrors = True
          
          End If
     
     End With
     
     If booExistErrors Then Let StrErrorMsg = strRowErrors
     Let fnc_upd__check_for_bulkwork__allcol = Not booExistErrors
     
     ' CLEANUP ZONE ------------------------------------------------
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     Let vecDataLocal = Empty
     Erase varAssignments
     Set rngUpdData = Nothing
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = "clsXlSqlUpd.fnc_upd__check_for_bulkwork__allcol, Critical Error: " & Err.Description
     Let fnc_upd__check_for_bulkwork__allcol = False
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     Let vecDataLocal = Empty
     Erase varAssignments
     Set rngUpdData = Nothing
     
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
     Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Variant
     
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim tempColVals() As Variant
     Dim parts() As String
     Dim tempTableVals As Variant
     Dim varAssigns As Variant
     Dim StrPart As String
     Dim lngLCol As Long, lngUCol As Long
     Dim i As Long, j As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let fnc_upd_generate_repeated_bulk_data = Empty
     
     If LngListColsCount <= 0 Or LngListrowsCount <= 0 Then
          Let StrErrorMsg = "clsXlSqlUpd.fnc_upd_generate_repeated_bulk_data, Error: " & VBA.vbNewLine & "TargetTable reference is Nothing."
          Exit Function
     End If
     
     Set mdlUtils = New clsXlUtilsAndAssets
     
     With mdlUtils
     
          ' Case A: SET fld = val WHERE * (Column-oriented repeated values across all rows)
          If Not booAllSet And booAllWhere Then
               Let varAssigns = .FncParseCSVLine(strSetPart)
               
               'ReDim tempColVals(1 To LngListrowsCount, LBound(varAssigns) To UBound(varAssigns))
               ReDim tempColVals(1 To LngListrowsCount, 1 To 1)
               ReDim tempTableVals(UBound(varAssigns))
               Let lngLCol = LBound(varAssigns)
               Let lngUCol = UBound(varAssigns)
               
               For j = lngLCol To lngUCol
                    Let parts = VBA.Split(CStr(varAssigns(j)), "=")
                    If UBound(parts) >= 1 Then
                         Let StrPart = VBA.Trim(parts(1))
                    Else
                         Let StrPart = VBA.vbNullString
                    End If
                    
                    For i = 1 To LngListrowsCount
                         Let tempColVals(i, 1) = .FncCleanValue(StrPart)
                    Next i
                    Erase parts
                    Let tempTableVals(j) = tempColVals
               Next j
               
               Erase varAssigns
               
          ' Case B: SET * WHERE fld = val (Row-oriented repeated values across target columns)
          ElseIf booAllSet And Not booAllWhere Then
               Let StrErrorMsg = "clsXlSqlUpd.fnc_upd_generate_repeated_bulk_data, Error: " & VBA.vbNewLine & "It's not possible generate row values without a personalized 1xN vector."
          
          ' Case C: SET * WHERE * (Entire table data replication / mass fill)
          ElseIf booAllSet And booAllWhere Then
               Let StrErrorMsg = "clsXlSqlUpd.fnc_upd_generate_repeated_bulk_data, Error: " & VBA.vbNewLine & "It's not possible generate entire table values without a personalized matrix."
          
          Else
               Let StrErrorMsg = "clsXlSqlUpd.fnc_upd_generate_repeated_bulk_data, Error: " & VBA.vbNewLine & "Unrecognized wildcard pattern for bulk generation."
          End If
     
     End With
     
     Let fnc_upd_generate_repeated_bulk_data = tempTableVals
     ' CLEANUP ZONE ------------------------------------------------
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     Erase tempColVals
     Let varAssigns = Empty
     Let tempTableVals = Empty
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrErrorMsg = "clsXlSqlUpd.fnc_upd_generate_repeated_bulk_data, Critical Error: " & Err.Description
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     Erase tempColVals
     Let varAssigns = Empty
     Let tempTableVals = Empty
     Let fnc_upd_generate_repeated_bulk_data = Empty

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
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim TargetTable As Excel.ListObject
     Dim varMatchingRows As Variant
     Dim varAssignments As Variant
     Dim vecTokenRows As Variant
     Dim vecMatchingRowsSingle As Variant

     Dim StrTableName As String
     Dim strSetPart As String
     Dim StrWherePart As String
     Dim strPair As String
     Dim strColName As String
     Dim strRawVal As String
     Dim StrMsgError As String
     Dim strCleanQuery As String
     Dim strToken As String
     Dim booUpdBulk As Boolean
     Dim lngWhereTokens As Long
     Dim lngRowIdx As Long
     Dim lngEqPos As Long
     Dim lngColIdx As Long
     Dim i As Long
     Dim k As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     'Let strCleanQuery = VBA.Trim(StrQuery)
     Set mdlUtils = New clsXlUtilsAndAssets
     Let StrErrorMsg = "Success!"

     With mdlUtils
     
          Let strCleanQuery = VBA.Trim(mdlUtils.FncSanitizeSingleQuery(StrQuery, StrErrorMsg))
          If VBA.UCase(VBA.Left(strCleanQuery, 6)) <> "UPDATE" Then
               Let StrErrorMsg = "clsXlSqlUpd.mtd_upd, Error: Instruction required is UPDATE."
               Exit Function
          End If
     
          ' ************************************************************************************************
          ' Search for BULK sentence and return the clean table name
          Let booUpdBulk = .FncCheckForBulkWord(strCleanQuery)
          ' ************************************************************************************************
          
          Let StrTableName = .FncAtomExtractUpdateTable(strCleanQuery)
          Let strSetPart = .FncAtomExtractUpdateSet(strCleanQuery)
          Let StrWherePart = .FncAtomExtractWhere(strCleanQuery)
          
          ' Validate reserved words
          If Not VBA.Len(StrTableName) > 0 Or Not VBA.Len(strSetPart) > 0 Then
               Let StrErrorMsg = "clsXlSqlUpd.mtd_upd, Error: " & VBA.vbNewLine & _
               IIf(Not VBA.Len(StrTableName) > 0, "Table name is required. ", VBA.vbNullString) & VBA.vbNewLine & _
               IIf(Not VBA.Len(StrTableName) > 0, "Sub Instruction required is SET.", VBA.vbNullString)
               Exit Function
          End If
          
          Set TargetTable = .FncAtomGetTableByName(StrTableName)
     
          If TargetTable Is Nothing Then
               Let mtd_upd = False
               Let StrErrorMsg = "clsXlSqlSet.mtd_set, Error: Table '" & StrTableName & "', not found."
               Set mdlUtils = Nothing
               Exit Function
          ElseIf TargetTable.DataBodyRange Is Nothing Then
               Let mtd_upd = True
               Set mdlUtils = Nothing
               Let StrErrorMsg = "clsXlSqlSet.mtd_set, Error: Table '" & StrTableName & "', has not data to update."
               Exit Function
          End If
     
          ' ************************************************************************************************
     
          ' *:     NEW: THIS FUNCTIONALITY EVALUATES TO WORK WITH UPDBULK: _
          SET * WHERE fld = val              -> This case: Upd all ROW indicated in WHERE fld = val part or parts _
          SET fld = val NO WHEREPART!        -> This case: Upd all COL indicated in SET fld = val part or parts _
          SET * WHERE *                      -> This case: Upd all TABLE _
          ALL DATAS FOR THIS CASES ARE ARRAY 1D FOR SINGLE ROWS AND 2D FOR COLS AND ENTIRE TABLE
          If booUpdBulk Then
               Let mtd_upd = fnc_upd__check_for_bulkwork(TargetTable, strCleanQuery, strSetPart, StrWherePart, Empty, StrErrorMsg)
               Set mdlUtils = Nothing
               Exit Function
          End If
          ' ************************************************************************************************
     
          ' Get matched rows. Bulk operation, tokens can arrive as "id=0, id=10, ..."
          Let varMatchingRows = .FncAtomExtractColIndicesFromVariousTokens(StrWherePart, TargetTable.DataBodyRange.Value2, TargetTable.HeaderRowRange.Value2, StrErrorMsg)
          ' ***
          
          If VBA.IsEmpty(varMatchingRows) Then
               Let mtd_upd = True
               Set mdlUtils = Nothing
               Set mdlUtils = Nothing
               Set TargetTable = Nothing
               Let varMatchingRows = Empty
               Exit Function
          End If
     
          ' Parsear asignaciones SET (col1 = val1, col2 = val2)
          Let varAssignments = .FncParseCSVLine(strSetPart)
     
          For i = LBound(varMatchingRows) To UBound(varMatchingRows)
               Let lngRowIdx = varMatchingRows(i)
               For k = LBound(varAssignments) To UBound(varAssignments)
                    Let strPair = VBA.Trim(CStr(varAssignments(k)))
                    Let lngEqPos = VBA.InStr(1, strPair, "=")
                    If lngEqPos > 0 Then
                         Let strColName = VBA.Trim(VBA.Left(strPair, lngEqPos - 1))
                         Let strRawVal = VBA.Trim(VBA.Mid(strPair, lngEqPos + 1))
                         Let lngColIdx = .FncGetColumnIndex(TargetTable, strColName)
                         If lngColIdx > 0 And lngRowIdx > 0 Then
                              Let TargetTable.DataBodyRange.Cells(lngRowIdx, lngColIdx).Value2 = .FncCleanValue(strRawVal)
                         End If
                    End If
               Next k
          Next i
     
     End With
     
     Let mtd_upd = True
     
     ' CLEANUP ZONE ------------------------------------------------
     Set mdlUtils = Nothing
     Set TargetTable = Nothing
     Let varMatchingRows = Empty
     Let varAssignments = Empty
     Let vecMatchingRowsSingle = Empty
     Let vecTokenRows = Empty
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd_upd = False
     Set mdlUtils = Nothing
     Set TargetTable = Nothing
     Let varMatchingRows = Empty
     Let varAssignments = Empty
     Let vecMatchingRowsSingle = Empty
     Let vecTokenRows = Empty
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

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
Private Function mtd_upd_bulk(ByVal StrQuery As String, ByRef VecData As Variant) As gty_XLBULK_RESPONSE

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim gtyResponseBulk As gty_XLBULK_RESPONSE
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim TargetTable As Excel.ListObject
     Dim vecQueries As Variant
     Dim vecSubVecData As Variant
     Dim StrErrorMsg  As String
     Dim strStandardErrorMsg As String
     Dim strSingleQuery As String
     Dim strSingleQueryToNormalUpd As String
     Dim StrTableName As String
     Dim strSetPart As String
     Dim StrWherePart As String
     Dim booGlobalSuccess As Boolean
     Dim booIsBulkOperation As Boolean
     Dim lngQIdx As Long
     Dim lngTotalQueries As Long
     Dim lngTotalMatrices As Long
     Dim lngSuccessCount As Long
     Dim lngLboundQueries As Long
     Dim lngUboundQueries As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Set mdlUtils = New clsXlUtilsAndAssets
     Let lngSuccessCount = 0
     Let booGlobalSuccess = True
     Let StrErrorMsg = "Success!"
     Let strStandardErrorMsg = StrErrorMsg
     
     If VBA.Len(VBA.Trim(StrQuery)) = 0 Or Not VBA.IsArray(VecData) Then
          ReDim gtyResponseBulk.VecMessage(0)
          Let gtyResponseBulk.VecMessage(0) = "clsXlSqlUpd.mtd_upd_bulk, Error: Empty query string or vector of matrices vecData provided."
          Let gtyResponseBulk.booSuccess = False
          Let mtd_upd_bulk = gtyResponseBulk
          Set mdlUtils = Nothing
          Exit Function
     End If
     
     ' 1. Split multiple queries separated by semicolon (;)
     Let vecQueries = VBA.Split(StrQuery, ";")
     Let lngTotalQueries = (UBound(vecQueries) - LBound(vecQueries) + 1)
     Let lngTotalMatrices = (UBound(VecData) - LBound(VecData) + 1)
     
     If Not lngTotalMatrices = lngTotalQueries Then
          ReDim gtyResponseBulk.VecMessage(0)
          Let gtyResponseBulk.VecMessage(0) = "clsXlSqlUpd.mtd_upd_bulk, Error: Query strings and quantity of vector matrices vecData have to be equals."
          Let gtyResponseBulk.booSuccess = False
          Let mtd_upd_bulk = gtyResponseBulk
          Set mdlUtils = Nothing
          Exit Function
     End If
     
     ' Initialize bulk response structure arrays based on total queries count
     ' (Assuming gty_XLBULK_RESPONSE contains standard fields like Success, Results, Errors array, etc.)
     ReDim gtyResponseBulk.VecMessage(0 To lngTotalQueries - 1)
     Let lngLboundQueries = LBound(vecQueries)
     Let lngUboundQueries = UBound(vecQueries)
     
     ' 2. Iterate through each query statement in the batch
     For lngQIdx = lngLboundQueries To lngUboundQueries
     
          Let strSingleQuery = VBA.Trim(VBA.CStr(vecQueries(lngQIdx)))
          
          If VBA.Len(strSingleQuery) > 0 Then
          
               ' Validate UPDATE keyword without interrupting the whole batch abruptly
               If VBA.UCase(VBA.Left(strSingleQuery, 6)) <> "UPDATE" Then
                    Let strStandardErrorMsg = "clsXlSqlUpd.mtd_upd_bulk: " & VBA.vbNewLine & "Error at statement index " & lngQIdx & ": UPDATE statement is required."
                    If booGlobalSuccess Then Let booGlobalSuccess = False
                    GoTo NextQuery
               End If
               
               With mdlUtils
                    Let strSingleQueryToNormalUpd = strSingleQuery
                    
                    ' Strip BULK keyword if present and return clean query
                    'If (.FncCheckForBulkWord(strSingleQuery) And Not VBA.IsEmpty(VecData(lngQIdx))) Or VBA.IsArray(VecData(lngQIdx)) Then
                    Let booIsBulkOperation = .FncCheckForBulkWord(strSingleQuery)
                    If booIsBulkOperation Then
                    
                         ' Extract target table using utility methods
                         Let StrTableName = .FncAtomExtractUpdateTable(strSingleQuery)
                         Set TargetTable = .FncAtomGetTableByName(StrTableName)
                         
                         If TargetTable Is Nothing Then
                              Let strStandardErrorMsg = "clsXlSqlUpd.mtd_upd_bulk: " & VBA.vbNewLine & "Error at statement index " & lngQIdx & ": UPDATE statement is required."
                              If booGlobalSuccess Then Let booGlobalSuccess = False
                              GoTo NextQuery
                         End If
                         
                         ' Extract SET assignments and WHERE conditions
                         Let strSetPart = .FncAtomExtractUpdateSet(strSingleQuery)
                         Let StrWherePart = .FncAtomExtractWhere(strSingleQuery)
                         
                         If VBA.Len(strSetPart) = 0 Then
                              Let strStandardErrorMsg = "clsXlSqlUpd.mtd_upd_bulk: " & VBA.vbNewLine & "Error: SET clause is required for table '" & StrTableName & "'."
                              If booGlobalSuccess Then Let booGlobalSuccess = False
                              GoTo NextQuery
                         End If
                         
                    End If
               End With
               
               ' 3. Handle granular VecData mapping per query statement
               Let vecSubVecData = VecData(lngQIdx)
               
               ' 4. Execute orchestration for the current single query statement
               If booIsBulkOperation And Not VBA.IsEmpty(vecSubVecData) Then
                    
                    ' Lets operate with bulk work
                    If Not fnc_upd__check_for_bulkwork(TargetTable, strSingleQuery, strSetPart, StrWherePart, vecSubVecData, strStandardErrorMsg) Then
                         Let strStandardErrorMsg = "clsXlSqlUpd.mtd_upd_bulk: " & VBA.vbNewLine & strStandardErrorMsg
                         If booGlobalSuccess Then Let booGlobalSuccess = False
                         GoTo NextQuery
                    End If
                    'Let gtyResponseBulk.VecMessage(lngQIdx) = strStandardErrorMsg
                    Let lngSuccessCount = lngSuccessCount + 1
               
               Else
                    
                    ' Send normal query to mtd_upd
                    If Not mtd_upd(strSingleQueryToNormalUpd, strStandardErrorMsg) Then
                         Let strStandardErrorMsg = "clsXlSqlUpd.mtd_upd_bulk: " & VBA.vbNewLine & strStandardErrorMsg
                         If booGlobalSuccess Then Let booGlobalSuccess = False
                         GoTo NextQuery
                    End If
                    'Let strStandardErrorMsg = "clsXlSqlUpd.mtd_upd_bulk: " & VBA.vbNewLine & strStandardErrorMsg
               
               End If
          
          End If
          
NextQuery:
          Let gtyResponseBulk.VecMessage(lngQIdx) = strStandardErrorMsg
          ' Safe object cleanup per iteration
          If Not TargetTable Is Nothing Then Set TargetTable = Nothing
          Let vecSubVecData = Empty
          Let strStandardErrorMsg = StrErrorMsg
          
     Next lngQIdx
     
     ' Finalize bulk response aggregate status
     Let gtyResponseBulk.booSuccess = booGlobalSuccess
     Let gtyResponseBulk.StrUpdMessage = "Report: " & lngSuccessCount & "/" & lngTotalQueries & " Bulk operations successful"
     Let mtd_upd_bulk = gtyResponseBulk
     
     ' CLEANUP ZONE ------------------------------------------------
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     Let vecSubVecData = Empty
     Erase vecQueries
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     ReDim gtyResponseBulk.VecMessage(0)
     Let gtyResponseBulk.VecMessage(0) = "clsXlSqlUpd.mtd_upd_bulk, Critical Error: " & Err.Description
     Let gtyResponseBulk.booSuccess = False
     Let mtd_upd_bulk = gtyResponseBulk
     
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     Let vecSubVecData = Empty
     Erase vecQueries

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
Public Function XLUpd(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLUpd = mtd_upd(StrQuery, StrErrorMsg)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let XLUpd = False
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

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
Public Function XLUpdBulk( _
     ByVal StrQuery As String, _
     ByRef VecMatricesArray As Variant) As gty_XLBULK_RESPONSE

     ' VARIABLES DECLARATION ZONE ----------------------------------
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLUpdBulk = mtd_upd_bulk(StrQuery, VecMatricesArray)

     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

End Function
