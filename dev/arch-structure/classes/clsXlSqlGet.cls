VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlSqlGet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlSqlAEngine - clsXlSqlGet (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gestión optimizada sobre ListObjects de Excel.
' ==============================================================================

Private mdlUtils As clsXlUtilsAndAssets
Private Const StrVersion As String = "v1.0.0"
Private sFN As String

' ==============================================================================
' C. PRIVATE CONSTRUCTOR/DESTRUCTOR PROCEDURES
' ==============================================================================

Private Sub Class_Initialize()
     If mdlUtils Is Nothing Then Set mdlUtils = New clsXlUtilsAndAssets
End Sub

Private Sub Class_Terminate()
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
End Sub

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
          Let strQueryLocal = VBA.Trim(VBA.Replace(strQueryLocal, strArraySentence, VBA.vbNullString, Compare:=vbTextCompare))
     End If

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrQuery = strQueryLocal
     Let fnc__asset_get_include_array = booNoArray
     Exit Function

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
     ByRef VecSource As Variant, _
     ByRef VecHeaders As Variant, _
     ByRef VecResp As Variant) As Boolean
    
     ' VARIABLES DECLARATION ZONE -------------------------------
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
          If Not VBA.IsEmpty(VecSource) Then
          Let lngTotalRows = UBound(VecSource, 1)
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
     If Not VBA.IsEmpty(VecSource) And lngTotalRows > 0 Then
          If UBound(VecSource, 2) > 1 Then
               ReDim vecExtractedCol(1 To lngTotalRows, 1 To 1)
               For i = 1 To lngTotalRows
                    Let vecExtractedCol(i, 1) = VecSource(i, lngColIdx)
               Next i
          Else
               Let vecExtractedCol = VecSource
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
     With mdlUtils
          Let leftColIdx = .FncResolveColumnIndex(VecHeaders, leftColName)
          Let rightColIdx = .FncResolveColumnIndex(VecHeaders, rightColName)
     End With
     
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
     Select Case Err.Number
          Case 9
               Let fnc__asset_merge_arrays_by_condition = Array()
          Case Else
               Let fnc__asset_merge_arrays_by_condition = Array()
     End Select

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
     Select Case Err.Number
          Case 9 ' Subscript out of range
               Let fnc__asset_get_matrix_row = Array()
          Case Else
               ' Catch-all for unexpected anomalies with explicit fallbacks
               Let fnc__asset_get_matrix_row = Array()
     End Select
     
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
Public Function fnc__asset_build_join_headers( _
     ByRef mainTable As Excel.ListObject, _
     ByRef joinTable As Excel.ListObject) As Variant
     
     ' VARIABLES DECLARATION ZONE -------------------------------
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
     Select Case Err.Number
          Case 9
               Let fnc__asset_build_join_headers = Array()
          Case Else
               Let fnc__asset_build_join_headers = Array()
     End Select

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
     Dim vecProjectedHeaders As Variant
     Dim vecResultant As Variant
     Dim vecFieldTokens As Variant
     Dim strSelectClause As String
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
     With mdlUtils
          
          ' Get field names
          Let strSelectClause = .FncAtomExtractSelect(StrQuery)
     
          ' For full table order (*)
          If VBA.InStr(1, strSelectClause, "*", vbTextCompare) > 0 Then
               
               Let vecProjectedHeaders = VecTblHeaders
          
          ' For requested fields (i.e. name, id, ...)
          Else
               
               ' Evaluate use of hasjoin...
               Let booHasJoin = .FncAtomQueryHasJoin(StrQuery)
               Let booHasJoinAS = .FncAtomQueryHasJoinAS(StrQuery)
               
               If booHasJoinAS Then
                    Let vecProjectedHeaders = VecTblHeaders
               Else
                    Let vecFieldTokens = .FncAtomParseFieldTokens(VecTblHeaders, strSelectClause)
                    Let lngTokenCols = UBound(vecFieldTokens, 2)
                    ' Build projected header row
                    ReDim vecProjectedHeaders(1 To 1, 1 To lngTokenCols)
                    For lngCo = 1 To lngTokenCols
                         Let vecProjectedHeaders(1, lngCo) = vecFieldTokens(1, lngCo)
                    Next lngCo
               End If
          
          End If
          
          ' Obtain the final matrix dimenssions
          Let lngRows = .FncUtilGetArrayRows(VecRawData) + 1
          Let lngCols = .FncUtilGetArrayCols(vecProjectedHeaders)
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
          
     End With
     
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
     ByRef booSuccess As Boolean, _
     ByRef booAllTable As Boolean, _
     ByRef StrMsgError As String) As Excel.ListObject
     
     ' VARIABLES DECLARATION ZONE -------------------------------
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
     Let strQueryLocal = VBA.Trim(StrQuery)
     Let StrMsgError = "Success!"
     Let LngQueryRows = 0
     Let LngQueryCols = 0
     Let VecHeaders = VBA.vbNullString
     Set TargetTable = Nothing
     
     ' 1. Check for VERSION() scalar query
     If VBA.InStr(1, VBA.UCase(strQueryLocal), "VERSION()", vbTextCompare) > 0 Then
          Let booSuccess = fnc__process_aggregates(strQueryLocal, TargetTable, Empty, VecData, LngQueryCols)
          Let LngQueryRows = IIf(booSuccess, 1, 0)
          Set fnc__get_rst_data = Nothing
          Exit Function
     End If
     
     ' 2. Extract hints and NO_ARRAY modifier
     Let lngIndexAutoincrement = mdlUtils.FncGetMaxIndex(strQueryLocal)
     Let booNoArray = fnc__asset_get_include_array(strQueryLocal)
     
     ' 3. Detect query execution branch (JOIN vs NORMAL)
     With mdlUtils
          Let hasJoin = .FncAtomQueryHasJoin(strQueryLocal)
          ' 3.1. Detect if query contains aggregate functions
          Let hasAggregates = .FncAtomQueryHasAggregates(strQueryLocal)
     End With
     
     If hasJoin Then
          ' Branch A: Relational JOIN processing subsystem
          Let VecRawData = fnc__process_table_joins(strQueryLocal, VecHeaders, StrMsgError)
     Else
          ' Branch B: Normal table query processing subsystem
          Let VecRawData = fnc__process_table_normal(strQueryLocal, VecHeaders, TargetTable, StrMsgError)
     End If
     
     ' 4. Validate raw extraction success
     Let booSuccess = Not (VBA.IsEmpty(VecRawData) Or (IsArray(VecRawData) And UBound(VecRawData) < 1))
     If Not booSuccess Then
          Let LngQueryRows = 0
          If StrMsgError = "Success!" Then Let StrMsgError = "No coincidences or error in query string."
          Set fnc__get_rst_data = TargetTable
          Exit Function
     End If
     
     ' 5. Evaluate autoincrement ID if hint was supplied and table exists
     If Not lngIndexAutoincrement = -1 And Not TargetTable Is Nothing Then
          Let lngIndexAutoincrement = mdlUtils.FncGetTblMaxId(lngIndexAutoincrement, TargetTable)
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
     With mdlUtils
          Let LngQueryRows = .FncUtilGetArrayRows(VecRawData)
          Let LngQueryCols = .FncUtilGetArrayCols(VecRawData)
          Let booSuccess = IIf(booNoArray, booNoArray, Not VBA.IsEmpty(VecRawData))
     End With
     
     ' 8. Cleanup memory containers
     Let VecRawData = Empty
     Let VecHeaders = Empty
     Set TargetTable = Nothing
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Select Case Err.Number
          Case 9
               Let StrMsgError = "Error indices overloaded in fnc__get_rst_data: " & Err.Description
          Case Else
               Let StrMsgError = "Critical error in fnc__get_rst_data: " & Err.Description
     End Select
     
     Set fnc__get_rst_data = TargetTable
     Let VecRawData = Empty
     Let VecHeaders = Empty
     Set TargetTable = Nothing
     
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
     Dim trimmedMatrix() As Variant
     Dim projectedHeaders() As Variant
     Dim rawData As Variant
     Dim fieldTokens As Variant
     Dim finalResultMatrix As Variant
     Dim physHeaders As Variant
     Dim strFromTable As String
     Dim strSelectClause As String
     Dim StrWherePart As String
     Dim upperQuery As String
     Dim booAllTable As Boolean
     Dim hasAggregates As Boolean
     Dim passesFilter As Boolean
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
     
     With mdlUtils
     
          ' 1. Detect if query contains aggregate functions
          Let hasAggregates = .FncAtomQueryHasAggregates(upperQuery)

          ' 2. Extract structural table atoms locally
          Let strFromTable = .FncAtomExtractFrom(StrQuery)
          Let strSelectClause = .FncAtomExtractSelect(StrQuery)
          Let StrWherePart = .FncAtomExtractWhere(StrQuery)
          
          If VBA.Len(strFromTable) = 0 Then
              Let StrMsgError = "Critical error: Can't obtain FROM."
              Exit Function
          End If
          
          ' 3. Retrieve physical Excel ListObject
          Set TargetTable = .FncAtomGetTableByName(strFromTable)
          If TargetTable Is Nothing Then
              Let StrMsgError = "Error: Table '" & strFromTable & "' does not exist in active workbook."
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
                      If .FncEvaluateConditionsMaster(rawData, r, StrWherePart, VecHeaders) Then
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
          End If
          
          ' ======================================================================
          ' BRANCH B: STANDARD PROJECTION QUERY (SELECT columns with WHERE)
          ' ======================================================================
          Let fieldTokens = .FncAtomParseFieldTokens(VecHeaders, strSelectClause)
          Let tokenCols = UBound(fieldTokens, 2)
          
          ' Build projected header row
          ReDim projectedHeaders(1 To 1, 1 To tokenCols)
          For c = 1 To tokenCols
              Let projectedHeaders(1, c) = fieldTokens(2, c)
          Next c
          'Let VecHeaders = projectedHeaders
          
          Let booAllTable = (strSelectClause = "*" And (StrWherePart = VBA.vbNullString Or VBA.UCase(VBA.Trim(StrWherePart)) = "*"))
          Let totalRows = UBound(rawData, 1)
          Let totalCols = UBound(rawData, 2)
          
          ReDim finalResultMatrix(1 To totalRows, 1 To tokenCols)
          
          Let outRow = 0 '1
          
          For r = 1 To totalRows
              Let passesFilter = True
              
              If Not booAllTable And VBA.Len(VBA.Trim(StrWherePart)) > 0 Then
                  Let passesFilter = .FncEvaluateConditionsMaster(rawData, r, StrWherePart, VecHeaders)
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
     
     End With
     
     Let rawData = Empty
     Let fieldTokens = Empty
     Let finalResultMatrix = Empty
     Let physHeaders = Empty
     Erase trimmedMatrix
     Erase projectedHeaders
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let StrMsgError = "Error in fnc__process_table_normal: " & Err.Description
     Let fnc__process_table_normal = Array()
     Let rawData = Empty
     Let fieldTokens = Empty
     Let finalResultMatrix = Empty
     Let physHeaders = Empty
     Erase trimmedMatrix
     Erase projectedHeaders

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
     Dim rawData As Variant
     Dim resultMatrix() As Variant
     Dim finalTrimmedMatrix() As Variant
     Dim totalRows As Long, totalCols As Long
     Dim tokenCols As Long
     Dim r As Long, c As Long
     Dim outRow As Long
     Dim tr As Long, tc As Long
     Dim passesFilter As Boolean
     Dim absIdx As Long
     Dim VecHeaders As Variant
     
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
               ' Delegamos la evaluación completa (simple o compleja con AND/OR)
               ' a nuestra función robusta existente, pasándole los datos y las cabeceras de la tabla
               Let passesFilter = mdlUtils.FncEvaluateConditionsMaster(rawData, r, strWhere, VecHeaders)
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
               Let StrMsgError = "Error, indices overloaded in fnc__return_result_atomic: " & Err.Description
               Let fnc__return_result_atomic = Array()
          Case Else
               Let StrMsgError = "Critical error in fnc__return_result_atomic: " & Err.Description
               Let fnc__return_result_atomic = Array()
     End Select
     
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
     ByRef VecSource As Variant, _
     ByRef VecResult As Variant, _
     ByRef LngAggCount As Long) As Boolean
     
     ' VARIABLES DECLARATION ZONE -------------------------------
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
          If fnc__asset_evaluate_aggregate_expression(strCurrentAggExpr, VecSource, VecHeaders, vecSingleResult) Then
          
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
     Dim mainTbl As Excel.ListObject
     Dim joinTbl As Excel.ListObject
     Dim mainData As Variant
     Dim joinData As Variant
     Dim mergedMatrix As Variant
     Dim projectedMatrix As Variant
     Dim fieldTokens As Variant
     Dim strFromTable As String
     Dim strJoinTable As String
     Dim strJoinOn As String
     Dim strJoinType As String
     Dim strSelectClause As String
     Dim hasJoin As Boolean
     Dim totalRows As Long, totalCols As Long, tokenCols As Long
     Dim r As Long, c As Long, absIdx As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let fnc__process_table_joins = Array()
     Let StrMsgError = "Success!"
     
     ' 1. Extract structural table atoms locally using MDLUtils
     With mdlUtils
          
          Let strFromTable = .FncAtomExtractFrom(StrQuery)
          Let strSelectClause = .FncAtomExtractSelect(StrQuery)
          Let hasJoin = .FncAtomExtractJoin(StrQuery, strJoinTable, strJoinOn, strJoinType)
          
          If VBA.Len(strFromTable) = 0 Or VBA.Len(strJoinTable) = 0 Then
               Let StrMsgError = "Critical error: No se pudieron aislar los átomos FROM o JOIN en la consulta."
               Exit Function
          End If
          
          ' 2. Retrieve physical Excel ListObjects
          Set mainTbl = .FncAtomGetTableByName(strFromTable)
          Set joinTbl = .FncAtomGetTableByName(strJoinTable)
          
          If mainTbl Is Nothing Or joinTbl Is Nothing Then
               Let StrMsgError = "Error: Una o más tablas especificadas en el JOIN no existen en el libro activo."
               Exit Function
               Set mainTbl = Nothing
               Set joinTbl = Nothing
          End If
          
          ' 3. Build consolidated, qualified virtual headers (TableName.ColumnName)
          Let VecHeaders = fnc__asset_build_join_headers(mainTbl, joinTbl)
          
     End With
     
     ' 4. Extract raw DataBodyRange matrices to RAM
     On Error Resume Next
     Let mainData = mainTbl.DataBodyRange.Value2
     Let joinData = joinTbl.DataBodyRange.Value2
     On Error GoTo EH
     
     If Not VBA.IsArray(mainData) Or Not VBA.IsArray(joinData) Then
          Let StrMsgError = "Una de las tablas especificadas en el JOIN está vacía."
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
          Exit Function
          Set mainTbl = Nothing
          Set joinTbl = Nothing
     End If
     
     ' 6. Apply SELECT column projection & Alias handling
     If VBA.InStr(1, strSelectClause, "*", vbTextCompare) > 0 Then
          ' SELECT * -> Keep all merged columns with qualified headers
          Let fnc__process_table_joins = mergedMatrix
          Set mainTbl = Nothing
          Set joinTbl = Nothing
          Exit Function
     End If
     
     ' Parse field tokens against the qualified join headers vector to respect AS aliases
     Let fieldTokens = mdlUtils.FncAtomParseFieldTokens(VecHeaders, strSelectClause)
     Let tokenCols = UBound(fieldTokens, 2)
     Let totalRows = UBound(mergedMatrix, 1)
     Let totalCols = UBound(mergedMatrix, 2)
     
     ' Update the virtual vecHeaders to reflect the custom aliases specified with AS
     Dim aliasedHeaders() As Variant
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
     Let StrMsgError = "Error in fnc__process_table_joins: " & Err.Description
     Let fnc__process_table_joins = Array()
     Set mainTbl = Nothing
     Set joinTbl = Nothing
     Let mainData = Empty
     Let joinData = Empty
     Let mergedMatrix = Empty
     Let projectedMatrix = Empty
     Let fieldTokens = Empty
     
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
     Let hasAggregates = mdlUtils.FncAtomQueryHasAggregates(strQueryLocal)
     Let hasModifiers = mdlUtils.FncAtomQueryHasModifiers(strQueryLocal)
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
Private Function fnc__apply_distinct(ByRef VecSource As Variant) As Variant
    
     ' VARIABLES DECLARATION ZONE -------------------------------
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
     
     Let lngRows = UBound(VecSource, 1)
     Let lngCols = UBound(VecSource, 2)
     
     ReDim vecOut(1 To lngRows, 1 To lngCols)
     
     ' Always keep header row (row 1)
     For c = 1 To lngCols
          Let vecOut(1, c) = VecSource(1, c)
     Next c
     
     Let lngUniqueCount = 1
     
     For i = 2 To lngRows
          Let strRowKey = VBA.vbNullString
          
          For c = 1 To lngCols
               Let strRowKey = strRowKey & "|" & CStr(VecSource(i, c))
          Next c
          
          On Error Resume Next
          Call colUniqueKeys.Add(strRowKey, strRowKey)
          
          If Err.Number = 0 Then
               ' Unique row found
               Let lngUniqueCount = lngUniqueCount + 1
               For c = 1 To lngCols
                    Let vecOut(lngUniqueCount, c) = VecSource(i, c)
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
     Let fnc__apply_distinct = VecSource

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
     Dim VecResult As Variant
     Dim strOrderPart As String
     Dim strLimitPart As String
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
          Let VecResult = fnc__apply_order_by(VecResult, strOrderPart, VecHeaders)
     End If
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__process_sql_modifiers = VecResult
     Let VecResult = Empty

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Applies LIMIT and OFFSET pagination to data matrix
' Arguments:    VecSource: Source 2D array
'               strLimitExpr: Limit expression string
' Returns:      Variant: Limited matrix array
' --------------------------------------------------------------------------
Private Function fnc__apply_limit(ByRef VecSource As Variant, ByVal strLimitExpr As String) As Variant
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim vntOut() As Variant
     Dim varParts As Variant
     Dim lngOffset As Long, lngLimit As Long
     Dim lngTotalRows As Long, lngCols As Long
     Dim lngR As Long, lngC As Long, lngTargetR As Long
     Dim lngStartIdx As Long, lngEndIdx As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let lngTotalRows = UBound(VecSource, 1)
     Let lngCols = UBound(VecSource, 2)
     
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
               Let vntOut(lngTargetR, lngC) = VecSource(lngR, lngC)
          Next lngC
     Next lngR
     
     Let fnc__apply_limit = vntOut
     Let varParts = Empty
     Erase vntOut
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__apply_limit = VecSource
     Let varParts = Empty
     Erase vntOut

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
     ByRef VecSource As Variant, _
     ByVal StrOrderExpr As String, _
     ByRef VecHeaders As Variant) As Variant
     
     ' VARIABLES DECLARATION ZONE -------------------------------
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
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let VecData = VecSource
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
     
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let fnc__apply_order_by = VecData
     Let vecTemp = Empty
     Erase VecData
     Let vntVal1 = Empty
     Let vntVal2 = Empty

End Function

' ==============================================================================
' PRIVATE METHODS
' ==============================================================================

' -------------------------------------------------------------------------------
' GET AS OBJECT, OBJECT COLLECTION AND ARRAY OF OBJECTS
' -------------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Object recordset acquisistor
' Arguments:    strQuery: SQL query string
' Returns:      clsXlRecordset: Fully populated custom recordset object
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 17/10/26      Roccou & Gemini     Refactored to full modular SQL pipeline
' --------------------------------------------------------------------------
Private Function mtd__get_rst_as_object(ByVal StrQuery As String) As clsXlRecordset

     ' VARIABLES DECLARATION ZONE  --------------------------------
     Dim objRst As clsXlRecordset
     Dim TargetTable As Excel.ListObject
     Dim vecProcessedData As Variant
     
     Dim StrFieldsStr As String, StrWherePart As String
     Dim strQueryLocal As String
     Dim StrMsgError As String
     Dim booAllTable As Boolean, booSuccess As Boolean
     Dim lngIndexAutoincrement As Long
     Dim LngQueryCols As Long
     Dim LngQueryRows As Long
     
     ' PROGRAM BODY ZONE ------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE     ------------------------------
     Set objRst = New clsXlRecordset
     'Let strQueryLocal = VBA.Trim(StrQuery)
     Let StrMsgError = "Success!"
     Let strQueryLocal = VBA.Trim(mdlUtils.FncSanitizeSingleQuery(StrQuery, StrMsgError))
     
     ' 4. Standard Single Table Query Parsing
     Set TargetTable = fnc__get_rst_data(strQueryLocal, vecProcessedData, lngIndexAutoincrement, LngQueryRows, LngQueryCols, booSuccess, booAllTable, StrMsgError)
     
     If TargetTable Is Nothing Then
          With objRst
               If VBA.InStr(1, VBA.UCase(strQueryLocal), "VERSION()", vbTextCompare) > 0 Then
                    Let .booSuccess = booSuccess
                    Let .StrQuery = strQueryLocal
                    Let .StrMsgError = StrMsgError
                    Let .VecArray = vecProcessedData
               ElseIf Not VBA.IsEmpty(vecProcessedData) Then
                    Let .booSuccess = booSuccess
                    Let .StrQuery = strQueryLocal
                    Let .StrMsgError = StrMsgError
                    Let .VecArray = vecProcessedData
                    Let .LngNumColsQuery = mdlUtils.FncUtilGetArrayCols(vecProcessedData)
                    Let .LngNumRowsQuery = mdlUtils.FncUtilGetArrayRows(vecProcessedData) - 1
               Else
                    Let .booSuccess = False
                    Let .StrQuery = strQueryLocal
                    Let .StrMsgError = "Table does not exist."
               End If
          End With
          Set mtd__get_rst_as_object = objRst
          Set objRst = Nothing
          Let vecProcessedData = Empty
          Exit Function
     ElseIf TargetTable.DataBodyRange Is Nothing Then
          With objRst
               Let .VecArray = Empty
               Set .LobListObject = TargetTable
               Let .StrTableName = TargetTable.Name
               Let .StrTableNameLO = "[" & TargetTable.Parent.Parent.Name & "]" & TargetTable.Parent.Name & "!" & TargetTable.Name
               Set .rngRange = Nothing
               Let .LngNumColumns = TargetTable.ListColumns.Count
               Let .LngNumRows = TargetTable.ListRows.Count
               Let .LngMaxId = -1
               Let .LngNextId = 0
               Let .LngNumColsQuery = -1
               Let .LngNumRowsQuery = -1
               Let .booSuccess = booSuccess
               Let .StrQuery = strQueryLocal
               Let .StrMsgError = "Table: '" & TargetTable.Name & "' is empty."
          End With
          Set mtd__get_rst_as_object = objRst
          Set objRst = Nothing
          Let vecProcessedData = Empty
          Exit Function
     End If
     
     ' 10. Populate Final clsXlRecordset Object
     With objRst
          
         If booAllTable Then
             If Not VBA.IsEmpty(vecProcessedData) Then
                 Let .LngNumColsQuery = mdlUtils.FncUtilGetArrayCols(vecProcessedData)
                 Let .LngNumRowsQuery = mdlUtils.FncUtilGetArrayRows(vecProcessedData) - 1
             Else
                 Let .LngNumColsQuery = TargetTable.ListColumns.Count
                 Let .LngNumRowsQuery = TargetTable.ListRows.Count
             End If
         Else
             If Not VBA.IsEmpty(vecProcessedData) Then
                 Let .LngNumColsQuery = mdlUtils.FncUtilGetArrayCols(vecProcessedData)
                 Let .LngNumRowsQuery = mdlUtils.FncUtilGetArrayRows(vecProcessedData) - 1
             End If
         End If
         
         Let .VecArray = vecProcessedData
         
         If Not TargetTable Is Nothing Then
             Set .LobListObject = TargetTable
             Let .StrTableName = TargetTable.Name
             Let .StrTableNameLO = "[" & TargetTable.Parent.Parent.Name & "]" & TargetTable.Parent.Name & "!" & TargetTable.Name
             Set .rngRange = TargetTable.DataBodyRange
             Let .LngNumColumns = TargetTable.ListColumns.Count
             Let .LngNumRows = TargetTable.ListRows.Count
         End If
         Let .LngMaxId = lngIndexAutoincrement
         Let .LngNextId = lngIndexAutoincrement + 1
         Let .booSuccess = booSuccess
         Let .StrQuery = strQueryLocal
         
         If VBA.IsEmpty(vecProcessedData) Then
             Let .StrMsgError = "No data found."
         Else
             Let .StrMsgError = StrMsgError
         End If
     
     End With
     
     Set mtd__get_rst_as_object = objRst
     Set objRst = Nothing
     Let vecProcessedData = Empty
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE ----------------------------------------
     With objRst
          Let .booSuccess = False
          Let .StrMsgError = "Error en mtd__get_rst_as_object: " & Err.Description
     End With
     Set mtd__get_rst_as_object = objRst
     Set objRst = Nothing
     Let vecProcessedData = Empty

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
Private Function mtd__get_rst_as_object_bulk_container(ByVal StrQuery As String) As clsXlBulkResult
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim objBulkRes As clsXlBulkResult
     Dim objSingleRst As clsXlRecordset
     
     Dim vecQueries As Variant
     
     Dim lngLb As Long, lngUb As Long
     Dim sngIndex As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let vecQueries = VBA.Split(StrQuery, ";")
     Set objBulkRes = New clsXlBulkResult
     
     If VBA.IsEmpty(vecQueries) Then
          Let objBulkRes.booSuccess = False
          Let objBulkRes.StrMsgError = "Cadena SQL no existe."
          Set mtd__get_rst_as_object_bulk_container = objBulkRes
          Set objBulkRes = Nothing
          Set objSingleRst = Nothing
          Let vecQueries = Empty
          Exit Function
     End If
     
     Let lngLb = LBound(vecQueries)
     Let lngUb = UBound(vecQueries)
     
     For sngIndex = lngLb To lngUb
          If VBA.Trim(CStr(vecQueries(sngIndex))) <> VBA.vbNullString Then
               Set objSingleRst = mtd__get_rst_as_object(VBA.CStr(vecQueries(sngIndex)))
               Call objBulkRes.AddRecordset(objSingleRst)
          End If
     Next sngIndex
     
     Set mtd__get_rst_as_object_bulk_container = objBulkRes
     Set objBulkRes = Nothing
     Set objSingleRst = Nothing
     Let vecQueries = Empty
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let objBulkRes.booSuccess = False
     Let objBulkRes.StrMsgError = "Error en " & sFN & ": " & Err.Description
     Set mtd__get_rst_as_object_bulk_container = objBulkRes
     
     Set objBulkRes = Nothing
     Set objSingleRst = Nothing
     Let vecQueries = Empty
     
End Function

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
Private Function mtd__get_rst_as_object_bulk_container_array(ByVal StrQuery As String) As clsXlRecordset()
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim objRstArr() As clsXlRecordset
     Dim vecQueries As Variant
     
     Dim lngLb As Long, lngUb As Long
     Dim sngIndex As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let vecQueries = VBA.Split(StrQuery, ";")

     If VBA.IsEmpty(vecQueries) Then
          ReDim objRstArr(0)
          Set objRstArr(0) = New clsXlRecordset
          Let objRstArr(0).booSuccess = False
          Let objRstArr(0).StrMsgError = "Cadena SQL no existe."
          GoTo EH
     End If
     
     Let lngLb = LBound(vecQueries)
     Let lngUb = UBound(vecQueries)
     ReDim objRstArr(lngUb)

     For sngIndex = lngLb To lngUb
          If VBA.Trim(CStr(vecQueries(sngIndex))) <> VBA.vbNullString Then
               Set objRstArr(sngIndex) = mtd__get_rst_as_object(VBA.CStr(vecQueries(sngIndex)))
          End If
     Next sngIndex

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let mtd__get_rst_as_object_bulk_container_array = objRstArr
     Erase objRstArr
     Let vecQueries = Empty
     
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
     Dim typRst As gty_XLDB_RECORDSET
     Dim TargetTable As Excel.ListObject
     Dim vecProcessedData As Variant
     
     Dim strQueryLocal As String
     Dim StrTableName As String
     Dim StrMsgError As String
     Dim StrFieldsStr As String, StrWherePart As String
     Dim booNoArray As Boolean
     Dim booAllTable As Boolean, booSuccess As Boolean
     Dim lngIndexAutoincrement As Long
     Dim LngQueryCols As Long
     Dim LngQueryRows As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     'Let strQueryLocal = VBA.Trim(StrQuery)
     Let StrMsgError = "Success!"
     Let strQueryLocal = VBA.Trim(mdlUtils.FncSanitizeSingleQuery(StrQuery, StrMsgError))

     ' 4. Standard Single Table Query Parsing
     Set TargetTable = fnc__get_rst_data(strQueryLocal, vecProcessedData, lngIndexAutoincrement, LngQueryRows, LngQueryCols, booSuccess, booAllTable, StrMsgError)

     If TargetTable Is Nothing Then
          
          With typRst
               If VBA.InStr(1, VBA.UCase(strQueryLocal), "VERSION()", vbTextCompare) > 0 Then
                    Let .booSuccess = booSuccess
                    Let .StrQuery = strQueryLocal
                    Let .StrMsgError = StrMsgError
                    Let .VecArray = vecProcessedData
               ElseIf Not VBA.IsEmpty(vecProcessedData) Then
                    Let .booSuccess = booSuccess
                    Let .StrQuery = strQueryLocal
                    Let .StrMsgError = StrMsgError
                    Let .VecArray = vecProcessedData
                    Let .LngNumColsQuery = mdlUtils.FncUtilGetArrayCols(vecProcessedData)
                    Let .LngNumRowsQuery = mdlUtils.FncUtilGetArrayRows(vecProcessedData) - 1
               Else
                    Let .booSuccess = False
                    Let .StrQuery = strQueryLocal
                    Let .StrMsgError = "Tabla no existe."
               End If
          End With
     
     ElseIf TargetTable.DataBodyRange Is Nothing Then
          
          With typRst
               Let .VecArray = Empty
               Set .LobListObject = TargetTable
               Let .StrTableName = TargetTable.Name
               Let .StrTableNameLO = "[" & TargetTable.Parent.Parent.Name & "]" & TargetTable.Parent.Name & "!" & TargetTable.Name
               Set .rngRange = Nothing
               Let .LngNumColumns = TargetTable.ListColumns.Count
               Let .LngNumRows = TargetTable.ListRows.Count
               Let .LngMaxId = -1
               Let .LngNextId = 0
               Let .LngNumColsQuery = -1
               Let .LngNumRowsQuery = -1
               Let .booSuccess = True
               Let .StrQuery = strQueryLocal
               Let .StrMsgError = "Tabla: " & TargetTable.Name & " vacía."
          End With
     
     Else

          With typRst
               If booAllTable Then
                   If Not VBA.IsEmpty(vecProcessedData) Then
                       Let .LngNumColsQuery = mdlUtils.FncUtilGetArrayCols(vecProcessedData)
                       Let .LngNumRowsQuery = mdlUtils.FncUtilGetArrayRows(vecProcessedData) - 1
                   Else
                       Let .LngNumColsQuery = TargetTable.ListColumns.Count
                       Let .LngNumRowsQuery = TargetTable.ListRows.Count
                   End If
               Else
                   If Not VBA.IsEmpty(vecProcessedData) Then
                       Let .LngNumColsQuery = mdlUtils.FncUtilGetArrayCols(vecProcessedData)
                       Let .LngNumRowsQuery = mdlUtils.FncUtilGetArrayRows(vecProcessedData) - 1
                   End If
               End If
               Let .VecArray = vecProcessedData
               Set .LobListObject = TargetTable
               Let .StrTableName = TargetTable.Name
               Let .StrTableNameLO = "[" & TargetTable.Parent.Parent.Name & "]" & TargetTable.Parent.Name & "!" & TargetTable.Name
               Set .rngRange = TargetTable.DataBodyRange
               Let .LngNumColumns = TargetTable.ListColumns.Count
               Let .LngNumRows = TargetTable.ListRows.Count
               Let .LngMaxId = lngIndexAutoincrement
               Let .LngNextId = lngIndexAutoincrement + 1
               Let .booSuccess = True
               Let .StrQuery = strQueryLocal
               If VBA.IsEmpty(.VecArray) Then
                    Let .StrMsgError = "Sin datos"
               Else
                    Let .StrMsgError = StrMsgError
               End If
          End With
     
     End If

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd__get_rst_as_structure = typRst
     Set TargetTable = Nothing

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
     Dim typRst() As gty_XLDB_RECORDSET
     Dim vecQueries As Variant
     
     Dim lngLb As Long, lngUb As Long
     Dim sngIndex As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let vecQueries = VBA.Split(StrQuery, ";")

     If VBA.IsEmpty(vecQueries) Then
          ReDim typRst(0)
          With typRst(0)
               Let .booSuccess = False
               Let .StrQuery = StrQuery
               Let .StrMsgError = "Cadena SQL no existe."
          End With
          GoTo EH
     End If

     Let lngLb = LBound(vecQueries)
     Let lngUb = UBound(vecQueries)
     ReDim typRst(lngUb)

     For sngIndex = lngLb To lngUb
          If VBA.Trim(VBA.CStr(vecQueries(sngIndex))) <> VBA.vbNullString Then
               Let typRst(sngIndex) = mtd__get_rst_as_structure(VBA.CStr(vecQueries(sngIndex)))
          End If
     Next sngIndex

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd__get_rst_as_structure_bulk = typRst
     Erase typRst
     Let vecQueries = Empty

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
Public Function XLGet(ByVal StrQuery As String) As clsXlRecordset
     
     On Error GoTo EH
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set XLGet = mtd__get_rst_as_object(StrQuery)
     Exit Function

EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a Container Object
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlBulkResult: Container object
' --------------------------------------------------------------------------
Public Function XLGetBulk(ByVal StrQuery As String) As clsXlBulkResult
     
     On Error GoTo EH
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set XLGetBulk = mtd__get_rst_as_object_bulk_container(StrQuery)
     Exit Function

EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a traditional
'               array of objects
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlRecordset() Array of recordset objects
' --------------------------------------------------------------------------
Public Function XLGetBulkArray(ByVal StrQuery As String) As clsXlRecordset()
     
     On Error GoTo EH
     If StrQuery = VBA.vbNullString Then GoTo EH
     Let XLGetBulkArray = mtd__get_rst_as_object_bulk_container_array(StrQuery)
     Exit Function

EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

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
     If StrQuery = VBA.vbNullString Then GoTo EH
     Let XLGetS = mtd__get_rst_as_structure(StrQuery)
     Exit Function

EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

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
     If StrQuery = VBA.vbNullString Then GoTo EH
     Let XLGetSBulkArray = mtd__get_rst_as_structure_bulk(StrQuery)
     Exit Function
EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

End Function


