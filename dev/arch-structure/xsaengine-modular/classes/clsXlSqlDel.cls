VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlSqlDel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlSqlAEngine - clsXlSqlDel (Class Excel SQL Artisanal Engine)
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
     Dim MDLParent As clsXlParent
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim TargetTable As Excel.ListObject
     Dim varMatchingRows As Variant
     Dim vecMatchingRowsSingle As Variant
     Dim vecTokenRows As Variant
     
     Dim strToken As String
     Dim StrMsgError As String
     Dim strCleanQuery As String
     Dim StrTableName As String
     Dim StrWherePart As String
     Dim booBulk As Boolean
     Dim lngFromPos As Long
     Dim lngWherePos As Long
     Dim lngRowIdx As Long
     Dim lngWhereTokens As Long
     Dim i As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Set mdlUtils = New clsXlUtilsAndAssets
     Let StrErrorMsg = "Success!"
     
     With mdlUtils
          
          Let strCleanQuery = VBA.Trim(.FncSanitizeSingleQuery(StrQuery, StrErrorMsg))
     
          If VBA.UCase(VBA.Left(strCleanQuery, 6)) <> "DELETE" Then
               Let StrErrorMsg = "clsXlSqlDel.mtd_del, Error: Instruction must to start with DELETE."
          End If
          ' ** this is for Bulk sentenses SQL.
          Let booBulk = .FncCheckForBulkWord(strCleanQuery)
          ' Get query string parts
          Let StrTableName = .FncAtomExtractFrom(strCleanQuery)
          Let StrWherePart = .FncAtomExtractWhere(strCleanQuery)
          Set TargetTable = .FncAtomGetTableByName(StrTableName)
     
          If TargetTable Is Nothing Then
               Let mtd_del = True
               Let StrErrorMsg = "clsXlSqlDel.mtd_del, Error: table '" & StrTableName & "', not found."
               Exit Function
          ElseIf TargetTable.DataBodyRange Is Nothing Then
               Let mtd_del = True
               Let StrErrorMsg = "clsXlSqlDel.mtd_del, Information: table '" & StrTableName & "', has no data."
               Exit Function
          End If
          
          ' ** this is for wherepart order, deletes all table
          If StrWherePart = "*" Or StrWherePart = VBA.vbNullString Then
               Set MDLParent = New clsXlParent
               Set MDLParent.targetListObject = TargetTable
               Let mtd_del = MDLParent.DeleteAll()
               Set MDLParent = Nothing
               Exit Function
          End If
          
          ' Get matched rows
          If booBulk Then
               ' Bulk operation, tokens can arrive as "id=0, id=10, ..."
               Let varMatchingRows = .FncAtomExtractColIndicesFromVariousTokens(StrWherePart, TargetTable.DataBodyRange.Value2, TargetTable.HeaderRowRange.Value2, StrMsgError)
          Else
               ' Single operation, tokens come as "id = 1"
               Let varMatchingRows = .FncEvaluateWhereRows(TargetTable.DataBodyRange.Value2, TargetTable.HeaderRowRange.Value2, StrWherePart, StrMsgError)
          End If
          
          If VBA.IsEmpty(varMatchingRows(0)) Then
               Let mtd_del = True
               Let StrErrorMsg = "clsXlSqlDel.mtd_del, Error: table '" & StrTableName & "', rows not found."
               Exit Function
          End If
          
          ' Delete rows looping in INVERSE ORDER to do not corrupt table indices
          For i = UBound(varMatchingRows) To LBound(varMatchingRows) Step -1
               Let lngRowIdx = varMatchingRows(i)
               If (lngRowIdx <> 0) And (lngRowIdx <= TargetTable.ListRows.Count) Then
                    Call TargetTable.ListRows(lngRowIdx).Range.ClearContents
                    Call TargetTable.ListRows(lngRowIdx).Delete
               End If
          Next i
          
          Let mtd_del = True
          Set mdlUtils = Nothing
          Let varMatchingRows = Empty
          Let vecMatchingRowsSingle = Empty
          Let vecTokenRows = Empty
          Exit Function
     
     End With
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Set mdlUtils = Nothing
     Let mtd_del = False
     Let varMatchingRows = Empty
     Let vecMatchingRowsSingle = Empty
     Let vecTokenRows = Empty
  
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
Private Function mtd_del_bulk(ByVal StrQuery As String) As gty_XLBULK_RESPONSE
  
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim resBulk As gty_XLBULK_RESPONSE
     Dim vecQueries() As String
     Dim singleQuery As String
     Dim operationErrorMsg As String
     Dim hasGlobalError As Boolean
     Dim booDelSuccess As Boolean
     Dim queryCount As Long
     Dim i As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' 1. Initialize bulk response defaults
     Let resBulk.booSuccess = True
     Let hasGlobalError = False
     
     ' 2. Clean and validate query string input
     Let StrQuery = VBA.Trim(StrQuery)
     If VBA.Len(StrQuery) = 0 Then
          ReDim resBulk.VecMessage(0)
          Let resBulk.VecMessage(0) = "Error: Empty bulk query string provided."
          Let resBulk.booSuccess = False
          Let mtd_del_bulk = resBulk
          Exit Function
     End If
     
     ' 3. Split queries collection by semicolon delimiter
     Let vecQueries = VBA.Split(StrQuery, ";")
     Let queryCount = UBound(vecQueries) - LBound(vecQueries) + 1
     
     ' Resize 1:1 index alignment vector for messages
     ReDim resBulk.VecMessage(0 To queryCount - 1)
     
     ' 4. Iterate through each query token in the batch
     With resBulk
          
          For i = LBound(vecQueries) To UBound(vecQueries)
               Let singleQuery = VBA.Trim(vecQueries(i))
               
               If VBA.Len(singleQuery) > 0 Then
                    ' Set default success message per query slot
                    Let .VecMessage(i) = "Success!"
                    
                    ' Isolate execution of the single delete query to prevent batch interruption
                    On Error Resume Next
                    ' ==================================================================
                    ' Invoke single delete handler here using clsUtilsAndAssets if needed
                    ' e.g., Call Me.FncProcessTableDelete(...) or individual execution logic
                    ' ==================================================================
                    Let booDelSuccess = mtd_del(singleQuery, .VecMessage(i))
                    
                    If Err.Number <> 0 Or Not booDelSuccess Then
                         Let .VecMessage(i) = "Error: " & Err.Description
                         Let hasGlobalError = True
                         Call Err.Clear
                    End If
                    On Error GoTo EH
                    
               Else
                    ' Handle trailing or empty semicolon tokens safely
                    Let .VecMessage(i) = "No errors. (Empty token)"
               End If
          Next i
          
          ' 5. Determine global success flag based on granular error tracking
          If hasGlobalError Then
               Let .booSuccess = False
          Else
               Let .booSuccess = True
          End If
     
     End With
     
     Let mtd_del_bulk = resBulk
     Erase vecQueries
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let resBulk.booSuccess = False
     ReDim resBulk.VecMessage(0)
     Let resBulk.VecMessage(0) = "Critical error in mtd_del_bulk: " & Err.Description
     Let mtd_del_bulk = resBulk
     Erase vecQueries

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
Public Function XLDel(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLDel = mtd_del(StrQuery, StrErrorMsg)
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
  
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
Public Function XLDelBulk(ByVal StrQuery As String) As gty_XLBULK_RESPONSE
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLDelBulk = mtd_del_bulk(StrQuery)
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
  
End Function



