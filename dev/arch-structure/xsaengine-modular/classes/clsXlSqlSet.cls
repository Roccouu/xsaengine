VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlSqlSet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlSqlAEngine - clsXlSqlSet (Class Excel SQL Artisanal Engine)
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
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim TargetTable As Excel.ListObject
     Dim newRow As Excel.ListRow
     Dim varColsArray As Variant
     Dim varValsArray As Variant
     
     Dim strColName As String
     Dim strCleanQuery As String
     Dim strValuesPart As String
     Dim StrTableName As String
     Dim strColsPart As String
     Dim lngColIdx As Long
     Dim i As Long

     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     'Let strCleanQuery = VBA.Trim(StrQuery)
     Set mdlUtils = New clsXlUtilsAndAssets
     Let StrErrorMsg = "Success!"
     
     With mdlUtils
     
          Let strCleanQuery = VBA.Trim(.FncSanitizeSingleQuery(StrQuery, StrErrorMsg))
     
          If VBA.UCase(VBA.Left(strCleanQuery, 12)) <> "INSERT INTO " Then
               Let StrErrorMsg = "clsXlSqlSet.mtd_set, Error: INSERT INTO is required."
               Exit Function
          End If
          
          ' ************************************************************************************************
          ' * this is for Bulk sentenses SQL. Returns clean strquery
          Call .FncCheckForBulkWord(strCleanQuery)
          ' ************************************************************************************************
          
          ' Required sintax: INSERT INTO tbl_name (col1, col2) VALUES (val1, val2)
          Let StrTableName = .FncAtomExtractInsertTable(strCleanQuery)
          Set TargetTable = .FncAtomGetTableByName(StrTableName)
          
          If TargetTable Is Nothing Then
               Let StrErrorMsg = "clsXlSqlSet.mtd_set, Error: Table '" & StrTableName & "', not found."
               Exit Function
          End If
          
          ' Extract tokens
          Let strColsPart = .FncAtomExtractInsertColumns(strCleanQuery)
          Let strValuesPart = .FncAtomExtractInsertValues(strCleanQuery)
          
          If Not VBA.Len(strColsPart) > 0 Or Not VBA.Len(strValuesPart) > 0 Then
               Let StrErrorMsg = "clsXlSqlSet.mtd_set, Error: Table: '" & StrTableName & "', Fields names and VALUES are required."
               Exit Function
          End If
          
          Let varColsArray = .FncParseCSVLine(strColsPart)
          Let varValsArray = .FncParseCSVLine(strValuesPart)
     
          ' A?adir nueva fila al ListObject
          Set newRow = TargetTable.ListRows.Add
     
          If strColsPart = "*" Then
               For i = 1 To TargetTable.ListColumns.Count
                    If (i - 1) <= UBound(varValsArray) Then
                         Let newRow.Range.Cells(1, i).Value2 = .FncCleanValue(varValsArray(i - 1))
                    End If
               Next i
          Else
               For i = LBound(varColsArray) To UBound(varColsArray)
                    Let strColName = VBA.Trim(VBA.CStr(varColsArray(i)))
                    Let lngColIdx = .FncGetColumnIndex(TargetTable, strColName)
                    If lngColIdx > 0 And i <= UBound(varValsArray) Then
                         Let newRow.Range.Cells(1, lngColIdx).Value2 = .FncCleanValue(varValsArray(i))
                    End If
               Next i
          End If
          
     End With

     Let mtd_set = True
     
     ' CLEANUP ZONE ------------------------------------------------
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     If Not newRow Is Nothing Then Set newRow = Nothing
     Erase varColsArray
     Erase varValsArray
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let mtd_set = False
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     If Not newRow Is Nothing Then Set newRow = Nothing
     Erase varColsArray
     Erase varValsArray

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
Private Function mtd_set_bulk(ByVal StrQuery As String, ByRef vecBulkData As Variant) As gty_XLBULK_RESPONSE
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim MDLParent As clsXlParent
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim gtyResBulk As gty_XLBULK_RESPONSE
     Dim TargetTable As Excel.ListObject
     Dim VecData As Variant
     Dim vecQueries() As String
     
     Dim StrTableName As String
     Dim strSingleQuery As String
     Dim booHasGlobalError As Boolean
     Dim booSetSuccess As Boolean
     Dim lngQueryCount As Long
     Dim lngVecQueryCount As Long
     Dim i As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' 1. Initialize bulk response defaults
     With gtyResBulk
     
          Let .booSuccess = True
          Let booHasGlobalError = False
          
          ' 2. Clean and validate query string input
          Let StrQuery = VBA.Trim(StrQuery)
          If VBA.Len(StrQuery) = 0 Then
               ReDim .VecMessage(0)
               Let .VecMessage(0) = "Error: Empty bulk query string provided for SET operation."
               Let .booSuccess = False
               Let mtd_set_bulk = gtyResBulk
               Exit Function
          End If
          
          ' 3. Split queries collection by semicolon delimiter (Following XLSetBulk flow)
          Let vecQueries = VBA.Split(StrQuery, ";")
          Let lngQueryCount = UBound(vecQueries) - LBound(vecQueries) + 1
          
          If Not VBA.IsEmpty(vecBulkData) Then '*
               Let lngVecQueryCount = UBound(vecBulkData) - LBound(vecBulkData) + 1
               
               If Not lngQueryCount = lngVecQueryCount Then
                    ReDim .VecMessage(0)
                    Let .VecMessage(0) = "Error: Sting Queries and VecBulk provided has not same dimensions for SET operation."
                    Let .booSuccess = False
                    Let mtd_set_bulk = gtyResBulk
                    Exit Function
               End If
          End If
          
          ' Resize 1:1 index alignment vector for messages
          ReDim .VecMessage(0 To lngQueryCount - 1)
          
          ' 4. Instantiate parent class wrapper for execution support
          Set MDLParent = New clsXlParent
          Set mdlUtils = New clsXlUtilsAndAssets
          
          ' 5. Iterate through each query token in the batch (Granular evaluation)
          For i = LBound(vecQueries) To UBound(vecQueries)
          
               Let strSingleQuery = VBA.Trim(vecQueries(i))
'               Let VecData = Empty
'               Let VecData = vecBulkData(i)
               
               If VBA.Len(strSingleQuery) > 0 Then
                    ' Set default success message per query slot
                    Let .VecMessage(i) = "Success!"
                    
                    ' Isolate execution of the single set/insert operation per batch slot
                    On Error Resume Next
                    ' ==================================================================
                    ' Branching evaluation based on XLSet flow and bulk vector alignment
                    ' SetBulk returns a boolean indicating success for the target data slot
                    ' ==================================================================
                    If mdlUtils.FncCheckForBulkWord(strSingleQuery) Then
                         ' Ask for table name in set...
                         If Not TargetTable Is Nothing Then Set TargetTable = Nothing
                         Let StrTableName = mdlUtils.FncAtomExtractInsertTable(strSingleQuery)
                         Set TargetTable = mdlUtils.FncAtomGetTableByName(StrTableName)
                         
                         If Not VBA.Len(StrTableName) > 0 Then
                              Let .VecMessage(i) = "Error: table name does not exist!. Failed to execute bulk set operation."
                              Let booSetSuccess = False
                         End If
                         
                         If TargetTable Is Nothing Then
                              Let .VecMessage(i) = "Error: table listobject connection failed!. Failed to execute bulk set operation."
                              Let booSetSuccess = False
                         Else
                              Let VecData = Empty '*
                              Let VecData = vecBulkData(i) '*
                              If MDLParent.targetListObject Is Nothing Then Set MDLParent.targetListObject = TargetTable
                              Let booSetSuccess = MDLParent.SetBulk(VecData)
                              If Not MDLParent.targetListObject Is Nothing Then Set MDLParent.targetListObject = Nothing
                         End If
                         
                    Else
                         Let booSetSuccess = mtd_set(strSingleQuery, .VecMessage(i))
                    End If
                    
                    If Err.Number <> 0 Then
                         Let .VecMessage(i) = "Error: " & IIf(Err.Number <> 0, Err.Description, "Failed to execute bulk set operation.")
                         Call Err.Clear
                    End If
                    
                    On Error GoTo EH
                    
               Else
                    ' Handle trailing or empty semicolon tokens safely
                    Let .VecMessage(i) = "Sin errores. (Empty token)"
               End If
               
               If Not booHasGlobalError Then
                    Let booHasGlobalError = IIf(booSetSuccess, booHasGlobalError, True)
               End If
          
          Next i
          
          ' 6. Determine global success flag based on granular error tracking
          If booHasGlobalError Then
               Let .booSuccess = False
          Else
               Let .booSuccess = True
          End If
     
     End With
     
     ' Clean up instantiated parent object
     Set MDLParent = Nothing
     
     Let mtd_set_bulk = gtyResBulk
     If Not MDLParent Is Nothing Then Set MDLParent = Nothing
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     Let VecData = Empty
     Erase vecQueries
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let gtyResBulk.booSuccess = False
     ReDim gtyResBulk.VecMessage(0)
     Let gtyResBulk.VecMessage(0) = "Critical error in mtd_set_bulk: " & Err.Description
     Let mtd_set_bulk = gtyResBulk
     If Not MDLParent Is Nothing Then Set MDLParent = Nothing
     If Not mdlUtils Is Nothing Then Set mdlUtils = Nothing
     If Not TargetTable Is Nothing Then Set TargetTable = Nothing
     Let VecData = Empty
     Erase vecQueries

End Function
    
' ==============================================================================
' PUBLIC INTERFACE METHODS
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
Public Function XLSet(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLSet = mtd_set(StrQuery, StrErrorMsg)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let XLSet = False
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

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
Public Function XLSetBulk(ByVal StrQuery As String, Optional VecBulk As Variant = Empty) As gty_XLBULK_RESPONSE

     ' VARIABLES DECLARATION ZONE ----------------------------------
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let XLSetBulk = mtd_set_bulk(StrQuery, VecBulk)
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)

End Function
