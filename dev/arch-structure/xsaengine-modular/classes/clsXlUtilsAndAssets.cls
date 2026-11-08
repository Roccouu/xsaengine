VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlUtilsAndAssets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlSqlAEngine - clsXlUtilsAndAssets (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gestión optimizada sobre ListObjects de Excel.
' ==============================================================================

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
' ASSETS
' ==============================================================================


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
Public Function FncAtomExtractInsertTable(ByVal sqlQuery As String) As String
    
    ' VARIABLES DECLARATION ZONE -------------------------------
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
    
    Erase vecTokens
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
    Let FncAtomExtractInsertTable = VBA.vbNullString
    Erase vecTokens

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
Public Function FncAtomExtractInsertColumns(ByVal sqlQuery As String) As String
    
    ' VARIABLES DECLARATION ZONE -------------------------------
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
    
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
    Let FncAtomExtractInsertColumns = VBA.vbNullString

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
Public Function FncAtomExtractInsertValues(ByVal sqlQuery As String) As String
    
    ' VARIABLES DECLARATION ZONE -------------------------------
    Dim cleanedQuery As String
    Dim upperQuery As String
    Dim posValues As Long
    Dim posOpen As Long
    Dim posClose As Long
    Dim subPart As String
    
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
    
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
    Let FncAtomExtractInsertValues = VBA.vbNullString

End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomExtractSelect
' Comments:     Extracts the projection fields between SELECT and FROM.
' --------------------------------------------------------------------------
Public Function FncAtomExtractSelect(ByVal StrQuery As String) As String
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim selPos As Long, fromPos As Long
     Dim result As String
     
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
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractSelect = "*"

End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomExtractFrom
' Comments:     Extracts the primary table name following the FROM clause.
' --------------------------------------------------------------------------
Public Function FncAtomExtractFrom(ByVal StrQuery As String) As String
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim fromPos As Long
     Dim subStr As String
     Dim parts() As String
     Dim result As String
     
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
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractFrom = VBA.vbNullString

End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomExtractJoin
' Comments:     Extracts JOIN type, target join table, and ON condition.
' --------------------------------------------------------------------------
Public Function FncAtomExtractJoin( _
     ByVal StrQuery As String, _
     ByRef strJoinTable As String, _
     ByRef strJoinOn As String, _
     ByRef strJoinType As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const MOD_NAME As String = "FncAtomExtractJoin"
     Dim joinPos As Long
     Dim subStr As String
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
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractJoin = False
     
End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomParseFieldTokens
' Comments:     Parses select clause into a structured 2D token map:
                ' Row 1: Source Expression (for index lookup)
                ' Row 2: Projected Alias (for final headers)
                ' Row 3: Absolute Resolved Index (Long)
' --------------------------------------------------------------------------
Public Function FncAtomParseFieldTokens( _
     ByRef VecHeaders As Variant, _
     ByVal strSelectClause As String) As Variant
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim arrFields() As String
     Dim fieldTokens() As Variant
     Dim f As Long
     Dim numCols As Long
     Dim lngCols As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strSelectClause = VBA.Trim(strSelectClause)
     If strSelectClause = "" Or Not VBA.IsArray(VecHeaders) Then
          Let FncAtomParseFieldTokens = Array()
          Exit Function
     End If
     
     ' Handle wildcard (*) expansion across all source headers
     If strSelectClause = "*" Then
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
     
     Let arrFields = Split(strSelectClause, ",")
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
          Let resolvedIdx = Me.FncResolveColumnIndex(VecHeaders, srcExpr)
          
          Let fieldTokens(1, f) = srcExpr
          Let fieldTokens(2, f) = aliasName
          Let fieldTokens(3, f) = resolvedIdx
     Next f
     
     Let FncAtomParseFieldTokens = fieldTokens
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomParseFieldTokens = Array()
     
End Function

' --------------------------------------------------------------------------
' FUNCTION:     FncAtomEvaluateWhereCondition
' Comments:     Evaluates row-by-row conditions using pre-resolved column indices.
' --------------------------------------------------------------------------
Public Function FncAtomEvaluateWhereCondition( _
     ByRef dataMatrix As Variant, _
     ByVal rowIndex As Long, _
     ByVal colIndex As Long, _
     ByVal strOperator As String, _
     ByVal strTargetValue As String) As Boolean
     
     ' VARIABLES DECLARATION ZONE -------------------------------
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
     
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomEvaluateWhereCondition = False

End Function

' --------------------------------------------------------------------------
' FUNCTION:     PrcAtomParseLimitBoundaries
' Comments:     Parses LIMIT clause and safely clamps values within valid data bounds.
' Arguments:    StrQuery: Full SQL query string
'               totalRows: Total available rows in the target table/matrix
'               lngStartRow: [ByRef] Returns validated start/offset index
'               lngEndRow: [ByRef] Returns validated end/limit index
' --------------------------------------------------------------------------
Public Sub PrcAtomParseLimitBoundaries( _
     ByVal StrQuery As String, _
     ByVal totalRows As Long, _
     ByRef lngStartRow As Long, _
     ByRef lngEndRow As Long)
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim limitPos As Long
     Dim limitStr As String
     Dim parts() As String
     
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
     
     Exit Sub

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     ' Fallback to safe defaults on any parsing exception
     Let lngStartRow = 1
     Let lngEndRow = totalRows
     
End Sub

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Extracts the WHERE clause from the raw SQL string, stripping
'               trailing modifiers like ORDER BY or LIMIT.
' --------------------------------------------------------------------------
Public Function FncAtomExtractWhere(ByVal StrQuery As String) As String
    
     ' VARIABLES DECLARATION ZONE -------------------------------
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
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractWhere = VBA.vbNullString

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
Public Function FncAtomGetTableByName(ByVal StrTableName As String, Optional ByVal BooForceThisWorkbook As Boolean = False) As Excel.ListObject

    ' VARIABLES DECLARATION ZONE ----------------------------------
    Dim targetLo As Excel.ListObject

    ' PROGRAM BODY ZONE -------------------------------------------
    On Error GoTo EH

    ' VARIABLES ASIGNATION ZONE -----------------------------------
    Set FncAtomGetTableByName = Nothing
    
    If VBA.Len(VBA.Trim(StrTableName)) = 0 Then
        Exit Function
    End If

    ' 1. Priority 1: Search within the Add-in scope (ThisWorkbook)
    Set targetLo = Me.FncFindListobject(StrTableName, Application.ThisWorkbook)
    If Not targetLo Is Nothing Then
        Set FncAtomGetTableByName = targetLo
        If Not targetLo Is Nothing Then Set targetLo = Nothing
        Exit Function
    End If

    ' 2. Priority 2: If not found and not forced, search within the User workbook scope (ActiveWorkbook)
    If Not BooForceThisWorkbook Then
        If Not Application.ActiveWorkbook Is Nothing Then
            If Application.ActiveWorkbook.Name <> ThisWorkbook.Name Then
                Set targetLo = Me.FncFindListobject(StrTableName, Application.ActiveWorkbook)
                If Not targetLo Is Nothing Then
                    Set FncAtomGetTableByName = targetLo
                    If Not targetLo Is Nothing Then Set targetLo = Nothing
                    Exit Function
                End If
            End If
        End If
    End If

    Exit Function

EH:
    ' PROGRAM FOOTER ZONE -----------------------------------------
    If Not targetLo Is Nothing Then Set targetLo = Nothing
    Set FncAtomGetTableByName = Nothing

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
Public Function FncAtomQueryHasAggregates(ByVal StrQuery As String) As Boolean
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim strUpperQuery As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperQuery = VBA.UCase(StrQuery)
     
     Let FncAtomQueryHasAggregates = (VBA.InStr(1, strUpperQuery, "COUNT", vbTextCompare) > 0 Or _
                                        VBA.InStr(1, strUpperQuery, "SUM", vbTextCompare) > 0 Or _
                                        VBA.InStr(1, strUpperQuery, "AVG", vbTextCompare) > 0 Or _
                                        VBA.InStr(1, strUpperQuery, "MAX", vbTextCompare) > 0 Or _
                                        VBA.InStr(1, strUpperQuery, "MIN", vbTextCompare) > 0)
     
     ' PROGRAM FOOTER ZONE --------------------------------------
     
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
Public Function FncAtomQueryHasJoin(ByVal StrQuery As String) As Boolean
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim strUpperQuery As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperQuery = VBA.UCase(StrQuery)
     
     Let FncAtomQueryHasJoin = (VBA.InStr(1, strUpperQuery, " JOIN ", vbTextCompare) > 0)
     
     ' PROGRAM FOOTER ZONE --------------------------------------
     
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
Public Function FncAtomQueryHasJoinAS(ByVal StrQuery As String) As Boolean
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim strUpperQuery As String
     
     ' PROGRAM BODY ZONE ----------------------------------------
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperQuery = VBA.UCase(Me.FncAtomExtractSelect(StrQuery))
     
     Let FncAtomQueryHasJoinAS = (VBA.InStr(1, strUpperQuery, " AS ", vbTextCompare) > 0)
     
     ' PROGRAM FOOTER ZONE --------------------------------------
     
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
Public Function FncAtomQueryHasModifiers(ByVal StrQuery As String) As Boolean
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim strUpperFrom As String
     Dim lngLimitPos As Long
     Dim lngOrderPos As Long
     
     ' PROGRAM BODY ZONE ----------------------------------------
     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strUpperFrom = VBA.UCase(StrQuery)
     Let lngLimitPos = VBA.InStr(1, strUpperFrom, " LIMIT ", vbTextCompare)
     Let lngOrderPos = VBA.InStr(1, strUpperFrom, " ORDER BY ", vbTextCompare)
     
     Let FncAtomQueryHasModifiers = (lngLimitPos > 0 Or lngOrderPos > 0)
     
     ' PROGRAM FOOTER ZONE --------------------------------------
     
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
Public Function FncAtomExtractUpdateTable(ByVal sqlQuery As String) As String
    
    ' VARIABLES DECLARATION ZONE -------------------------------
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
    
    Erase vecTokens
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
    Let FncAtomExtractUpdateTable = VBA.vbNullString
    Erase vecTokens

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
Public Function FncAtomExtractUpdateSet(ByVal sqlQuery As String) As String
    
    ' VARIABLES DECLARATION ZONE -------------------------------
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
    
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
    Let FncAtomExtractUpdateSet = VBA.vbNullString

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Extracts and parses column-value pairs from a SQL SET clause.
' Parameters:   setClause - String containing assignments (e.g., "earns = 2000, dept = 1")
' Returns:      Variant   - 2D array where column 1 is Field Name and column 2 is Target Value
' --------------------------------------------------------------------------
Public Function FncAtomExtractSetPairs(ByVal setClause As String) As Variant
    
    ' VARIABLES DECLARATION ZONE -------------------------------
    Dim vecPairs() As String
    Dim vecSinglePair() As String
    Dim resultPairs() As Variant
    Dim i As Long
    Dim pairCount As Long
    Dim cleanField As String
    Dim cleanVal As String
    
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
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
    Let FncAtomExtractSetPairs = Empty

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Counts WHERE clause tokens as id = 1, id = 0, ...
' Parameters:   StrWherePart  - String containing WHERE tokens (e.g., "id = 1, id = 0, ...")
' Returns:      long          - Number of tokens
' --------------------------------------------------------------------------
Public Function FncAtomCountWhereTokens(ByVal StrWherePart As String) As Long
   
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim strLocalWhereTokens As String
     Dim strNeedle As String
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
     Let strNeedle = ","
     
     ' Calculate
     Let lngNeedle = VBA.Len(strNeedle)
     Let lngInitialLen = VBA.Len(strLocalWhereTokens)
     Let lngFinalLen = VBA.Len(VBA.Replace(strLocalWhereTokens, strNeedle, VBA.vbNullString, Compare:=vbTextCompare))
     
     ' Difference divided by searched text size gives the exactly number
     Let lngTokens = (lngInitialLen - lngFinalLen) / lngNeedle
     
     Let FncAtomCountWhereTokens = lngTokens
     Exit Function
          
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     If Not VBA.Err.Number = 0 Then Call VBA.Err.Clear
     Let FncAtomCountWhereTokens = 0
     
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
Public Function FncAtomExtractColIndicesFromVariousTokens( _
     ByVal StrFullTokens As String, _
     ByRef VecRawData As Variant, _
     ByRef VecHeaders As Variant, _
     ByRef StrMsgError As String) As Variant
    
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim varMatchingRows As Variant
     Dim vecMatchingRowsSingle As Variant
     Dim vecTokenRows As Variant
     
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
     With Me
          
          Let StrCleanTokens = VBA.Trim(StrFullTokens)
          Let lngWhereTokens = .FncAtomCountWhereTokens(StrCleanTokens)
          
          If lngWhereTokens > 0 Then
               Let vecTokenRows = VBA.Split(StrCleanTokens, ",")
               ReDim varMatchingRows(lngWhereTokens)
               
               For i = LBound(vecTokenRows) To UBound(vecTokenRows)
                    Let strToken = VBA.Trim(VBA.CStr(vecTokenRows(i)))
                    Let vecMatchingRowsSingle = .FncEvaluateWhereRows(VecRawData, VecHeaders, strToken, StrMsgError)
                    
                    If VBA.IsEmpty(vecMatchingRowsSingle) Then
                         ' Field doesn't exist, this fail now can be controllable
                         Let varMatchingRows(i) = -1
                    Else
                         Let varMatchingRows(i) = vecMatchingRowsSingle(0)
                    End If
                    
                    Let vecMatchingRowsSingle = Empty
               Next i
          
          Else
               
               ' Single operation, tokens come as "id = 1"
               Let varMatchingRows = .FncEvaluateWhereRows(VecRawData, VecHeaders, StrCleanTokens, StrMsgError)
          
          End If
     
     End With
     
     Let FncAtomExtractColIndicesFromVariousTokens = varMatchingRows
     Let vecMatchingRowsSingle = Empty
     Let varMatchingRows = Empty
     Let vecTokenRows = Empty
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Let FncAtomExtractColIndicesFromVariousTokens = Empty
     Let vecMatchingRowsSingle = Empty
     Let varMatchingRows = Empty
     Let vecTokenRows = Empty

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
    Dim s As String
    Let s = VBA.Trim(ValString)
    If (VBA.Left$(s, 1) = "'" And VBA.Right$(s, 1) = "'") Or _
       (VBA.Left$(s, 1) = """" And VBA.Right$(s, 1) = """") Then
        If VBA.Len(s) >= 2 Then
            Let s = VBA.Mid$(s, 2, VBA.Len(s) - 2)
        End If
    End If
    Let FncAtomStripQuotes = s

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
Public Function FncEngineOrchestrateQueryHeaders( _
     ByVal StrQuery As String, _
     ByRef targetListObject As Object) As Variant
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Const MOD_NAME As String = "FncEngineOrchestrateQueryHeaders"
     Dim strSelectClause As String
     Dim strFromTable As String
     Dim strJoinTable As String
     Dim strJoinOn As String
     Dim strJoinType As String
     Dim hasJoin As Boolean
     Dim VecHeaders As Variant
     Dim fieldTokens As Variant
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE --------------------------------
     ' 1. Extract foundational atoms
     Let strSelectClause = Me.FncAtomExtractSelect(StrQuery)
     Let strFromTable = Me.FncAtomExtractFrom(StrQuery)
     
     If VBA.Len(strFromTable) = 0 Then
          Let FncEngineOrchestrateQueryHeaders = Array()
          Exit Function
     End If
     
     ' 2. Determine header source based on architectural context (Physical vs Virtual JOIN)
     Let hasJoin = Me.FncAtomExtractJoin(StrQuery, strJoinTable, strJoinOn, strJoinType)
     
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
          Let fieldTokens = Me.FncAtomParseFieldTokens(VecHeaders, strSelectClause)
          Let FncEngineOrchestrateQueryHeaders = fieldTokens
     Else
          Let FncEngineOrchestrateQueryHeaders = Array()
     End If
     
     Exit Function
     
EH:
     ' PROGRAM FOOTER ZONE --------------------------------------
     Select Case Err.Number
          Case 9 ' Subscript out of range
               ' Handle dimensions mismatch defensively
               Let FncEngineOrchestrateQueryHeaders = Array()
          Case Else
               ' Catch-all for unexpected runtime anomalies with explicit logging
               Let FncEngineOrchestrateQueryHeaders = Array()
     End Select
     
End Function

' ==============================================================================
' PRIVATE FUNCTIONS ASSETS, SUPPORT, UTILS (FUNCTIONS/PROCEDURES)
' ==============================================================================

' -------------------------------------------------------------------------------
' UTILS
' -------------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Safely returns the column count (Dimension 2 size) of any array.
'               Returns -1 if the array is strictly 1-dimensional (as requested).
'               Returns 0 if the variable is not an array or is unallocated.
' --------------------------------------------------------------------------
Public Function FncUtilGetArrayCols(ByRef VecArr As Variant) As Long
     
     ' VARIABLES DECLARATION ZONE -------------------------------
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

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Safely returns the row count (Dimension 1 size) of any array.
'               Returns 0 if the variable is not an array or is unallocated.
' --------------------------------------------------------------------------
Public Function FncUtilGetArrayRows(ByRef VecArr As Variant) As Long
     
     ' VARIABLES DECLARATION ZONE -------------------------------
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
Public Function FncUtilArrayDimension(ByVal ArrTarget As Variant) As Long

     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim strFN As String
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
Public Function FncCleanValue(ByVal strVal As String) As Variant

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim s As String
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let s = Me.FncCleanQuotes(strVal)
     
     If VBA.IsNumeric(s) Then
          Let FncCleanValue = CDbl(s)
     Else
          Let FncCleanValue = s
     End If
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------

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
Public Function FncSanitizeSingleQuery(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As String

    ' VARIABLES DECLARATION ZONE ----------------------------------
    Dim semicolonPos As Long
    Dim cleanQuery As String

    ' PROGRAM BODY ZONE -------------------------------------------
    On Error GoTo EH

    ' VARIABLES ASIGNATION ZONE -----------------------------------
    Let FncSanitizeSingleQuery = VBA.vbNullString
    Let cleanQuery = VBA.Trim(StrQuery)

    If VBA.Len(cleanQuery) = 0 Then
        Exit Function
    End If

    ' Check if a semicolon exists in the query string
    Let semicolonPos = VBA.InStr(1, cleanQuery, ";", vbTextCompare)

    If semicolonPos > 0 Then
        ' Truncate everything from the first semicolon onwards
        Let cleanQuery = VBA.Trim(VBA.Left(cleanQuery, semicolonPos - 1))
    End If

    Let FncSanitizeSingleQuery = cleanQuery
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE -----------------------------------------
    Let StrErrorMsg = "clsXlUtilsAndAssets.FncSanitizeSingleQuery, Error: " & Err.Description
    Let FncSanitizeSingleQuery = VBA.vbNullString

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
Public Function FncCheckForBulkWord(ByRef StrQueryBulk As String) As Boolean
     
     ' ************************************************************************************************
     ' *: NEW: THIS FUNCTIONALITY EVALUATES TO WORK WITH UPDBULK: _
          SET * WHERE fld = val         -> This case: Upd all ROW indicated in WHERE fld = val part or parts _
          SET fld = val ?NO WHEREPART!  -> This case: Upd all COL indicated in SET fld = val part or parts _
          SET * WHERE *                 -> This case: Upd all TABLE _
          ALL DATAS FOR THIS CASES ARE ARRAY 1D FOR SINGLE ROWS AND 2D FOR COLS AND ENTIRE TABLE
     ' ************************************************************************************************
     
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim strQueryLocal As String
     Dim booSuccess As Boolean
     Dim lngBulk As Long, lngQuery As Integer
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     Let strQueryLocal = VBA.Trim(StrQueryBulk)
     Let booSuccess = False
     
     ' Check for instruction BULK in query, if do not exist, its a normal strinquery
     Let lngBulk = VBA.Len(VBA.Replace(strQueryLocal, "BULK", VBA.vbNullString, Compare:=vbTextCompare))
     Let lngQuery = VBA.Len(strQueryLocal)
     Let booSuccess = Not (lngQuery = lngBulk)
     
     If booSuccess Then
          Let strQueryLocal = VBA.Trim(VBA.Replace(strQueryLocal, "BULK ", VBA.vbNullString, Compare:=vbTextCompare))
     End If
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let StrQueryBulk = strQueryLocal
     Let FncCheckForBulkWord = booSuccess
     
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
Public Function FncFindListobject(ByVal StrTableName As String, ByVal ObjWorkBook As Excel.Workbook) As Excel.ListObject
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim ws As Excel.Worksheet
     Dim Tbl As Excel.ListObject
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     
     ' TODO: ALLOW FOR BOTH ACTIVEWORKBOOK AND THISWORKBOOK
     ' For Each ws In Application.ActiveWorkbook.Worksheets
     ' For Each ws In Application.ThisWorkbook.Worksheets
     For Each ws In ObjWorkBook.Worksheets
          For Each Tbl In ws.ListObjects
               If VBA.StrComp(Tbl.Name, StrTableName, vbTextCompare) = 0 Then
                    Set FncFindListobject = Tbl
                    Exit Function
               End If
          Next Tbl
     Next ws
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Set FncFindListobject = Nothing
  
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
Public Function FncEvaluateWhereRows( _
     ByRef VecRawData As Variant, _
     ByRef VecHeaders As Variant, _
     ByVal StrWhereClause As String, _
     ByRef StrMsgError As String) As Variant
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim varMatchedBuffer() As Long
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
     
     With Me
          
          Let lngTotalRows = .FncUtilGetArrayRows(VecRawData)
          
          If VBA.Trim(StrWhereClause) = VBA.vbNullString Then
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
               Let blnMatch = FncEvaluateConditionsMaster(VecRawData, r, StrWhereClause, VecHeaders)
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
          
     End With

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Erase varMatchedBuffer
     Erase varAllRows
  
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
Public Function FncEvaluateComplexCondition( _
     ByVal strWhere As String, _
     ByVal lngRow As Long, _
     ByRef Tbl As Excel.ListObject, _
     ByRef StrMsgError As String) As Boolean
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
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
  
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Evaluates a single atomic condition (e.g., "age > 18" or "city IN ('NY','LA')")
'               against a specific row using the complete set of operators.
' --------------------------------------------------------------------------
Public Function FncEvaluateSingleCondition( _
     ByRef rawData As Variant, _
     ByVal rowIndex As Long, _
     ByVal singleCond As String, _
     ByRef VecHeaders As Variant) As Boolean
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim operators As Variant
     Dim opIdx As Long
     Dim testOp As String
     Dim opPos As Long
     Dim condColName As String
     Dim condOperator As String
     Dim condValue As String
     Dim resolvedColIdx As Long
     Dim cellValue As String
     Dim formattedTarget As String
     Dim inValues() As String
     Dim v As Long
     Dim matchIn As Boolean
     
     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH
     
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
     Let resolvedColIdx = Me.FncResolveColumnIndex(VecHeaders, condColName)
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
             Let FncEvaluateSingleCondition = (CDbl(cellValue) > CDbl(condValue))
             
         Case "<"
             Let FncEvaluateSingleCondition = (CDbl(cellValue) < CDbl(condValue))
             
         Case ">="
             Let FncEvaluateSingleCondition = (CDbl(cellValue) >= CDbl(condValue))
             
         Case "<="
             Let FncEvaluateSingleCondition = (CDbl(cellValue) <= CDbl(condValue))
             
         Case "LIKE"
             If (VBA.Left(condValue, 1) = "'" And VBA.Right(condValue, 1) = "'") Or _
                (VBA.Left(condValue, 1) = """" And VBA.Right(condValue, 1) = """") Then
                 If VBA.Len(condValue) >= 2 Then Let condValue = VBA.Mid(condValue, 2, VBA.Len(condValue) - 2)
             End If
             Let formattedTarget = Replace(condValue, "%", "*")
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
     
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Master evaluator for WHERE clauses. Handles complex logical
'               branching (AND / OR) and delegates individual evaluations
'               using the full operator array (IN, LIKE, =, <>, >, <, >=, <=).
' --------------------------------------------------------------------------
Public Function FncEvaluateConditionsMaster( _
     ByRef rawData As Variant, _
     ByVal rowIndex As Long, _
     ByVal strWhere As String, _
     ByRef VecHeaders As Variant) As Boolean
     
     ' VARIABLES DECLARATION ZONE -------------------------------
     Dim result As Boolean
     Dim upperWhere As String
     Dim andTokens() As String
     Dim orTokens() As String
     Dim i As Long
     Dim singleCond As String
     Dim partResult As Boolean
     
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
               Let partResult = Me.FncEvaluateSingleCondition(rawData, rowIndex, singleCond, VecHeaders)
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
               Let partResult = Me.FncEvaluateSingleCondition(rawData, rowIndex, singleCond, VecHeaders)
               If partResult Then
                    Let FncEvaluateConditionsMaster = True
                    Exit Function
               End If
          Next i
          Let FncEvaluateConditionsMaster = False
          Exit Function
     End If
     
     ' 3. Fallback to single atomic condition if no logical operators are present
     Let FncEvaluateConditionsMaster = Me.FncEvaluateSingleCondition(rawData, rowIndex, strWhere, VecHeaders)
     Exit Function
     
EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
     Select Case Err.Number
          Case Else
               Let FncEvaluateConditionsMaster = False
     End Select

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
Public Function FncGetColumnIndex(ByRef Tbl As Excel.ListObject, ByVal strColName As String) As Long
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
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
Public Function FncResolveColumns( _
     ByRef Tbl As Excel.ListObject, _
     ByVal StrFieldsStr As String, _
     ByRef StrMsgError As String) As Variant
  
     ' VARIABLES ASIGNATION ZONE -----------------------------------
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
Public Function FncResolveColumnIndex( _
    ByRef VecHeaders As Variant, _
    ByVal strFieldName As String) As Long
    
    ' VARIABLES DECLARATION ZONE -------------------------------
    Dim h As Long
    Dim lngCols As Long
    Dim currentHeader As String
    Dim headerParts() As String
    
    ' PROGRAM BODY ZONE ----------------------------------------
    On Error GoTo EH
    
    ' VARIABLES ASIGNATION ZONE --------------------------------
    If Not VBA.IsArray(VecHeaders) Then
        Let FncResolveColumnIndex = 0
        Exit Function
    End If
    
    Let strFieldName = VBA.Trim(strFieldName)
    If strFieldName = VBA.vbNullString Then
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
        
        If VBA.StrComp(currentHeader, strFieldName, vbTextCompare) = 0 Then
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
                If VBA.StrComp(headerParts(UBound(headerParts)), strFieldName, vbTextCompare) = 0 Then
                    Let FncResolveColumnIndex = h
                    Exit Function
                End If
            End If
        End If
    Next h
    
    Let FncResolveColumnIndex = 0
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE --------------------------------------
    Let FncResolveColumnIndex = 0
    
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Robust manager function handling SELECT fields, AS aliasing,
'               and qualified table expressions for both standard and JOIN queries.
' Arguments:    vecHeaders: Header matrix from ListObject or Virtual Join RAM
'               strFieldsExpr: Comma-separated field list from SELECT clause
' Returns:      Variant: Strict 2D array (1 To 1, 1 To N) of Long column indices
' --------------------------------------------------------------------------
Public Function FncResolveColumnIndicesVector( _
    ByRef VecHeaders As Variant, _
    ByVal strFieldsExpr As String) As Variant
    
    Dim arrFields() As String
    Dim lngIndices2D() As Long
    Dim f As Long
    Dim numCols As Long
    Dim resolvedIdx As Long
    
    On Error GoTo EH
    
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
    Let FncResolveColumnIndicesVector = Array()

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
Public Function FncGetMaxIndex(ByRef StrQuery As String) As Long
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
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
Public Function FncGetRowIndex(ByRef Tbl As Excel.ListObject, ByVal lngColIdx As Long, ByVal StrValue As String) As Long
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim j As Long
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     For j = 1 To Tbl.ListRows.Count
          Call Debug_print(Tbl.ListColumns(lngColIdx).DataBodyRange(j))
          If VBA.StrComp(VBA.CStr(Tbl.ListColumns(lngColIdx).DataBodyRange(j)), StrValue, vbTextCompare) = 0 Then
               Let FncGetRowIndex = j
               Exit Function
          End If
     Next j
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let FncGetRowIndex = 0
  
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
Public Function FncCompareValues( _
     ByVal varCellVal As Variant, _
     ByVal strOp As String, _
     ByVal strTargetVal As String) As Boolean
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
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
Public Function FncCleanQuotes(ByVal strVal As String) As String
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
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
Public Function FncGetTblMaxId(ByVal LngIdPos As Long, ByVal TargetTable As Excel.ListObject) As Long
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim vecCol As Variant
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     
     With TargetTable.ListColumns(LngIdPos)
          Let vecCol = .DataBodyRange.Value2
          Let FncGetTblMaxId = Application.WorksheetFunction.Max(vecCol)
     End With
     
EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Let vecCol = Empty
  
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
Public Sub PrcParseCondition( _
     ByVal strCond As String, _
     ByRef OutCol As String, _
     ByRef OutOp As String, _
     ByRef OutVal As String, _
     ByRef StrMsgError As String)
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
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
Public Function FncParseCSVLine(ByVal StrLine As String) As Variant
  
     ' VARIABLES DECLARATION ZONE ----------------------------------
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
  
End Function


