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
' CLASS:        XSAEngine::XSARecordset (Class Excel SQL Artisanal Engine)
' VERSION:      v2.0.0 Enterprise (Frost Atomic - DRY Modular Unit)
' DESCRIPTION:  Autonomous SQL Resultset container with ADODB-style cursor
'               navigation, strict metadata tracking, and stateless delegation
'               to mod_xsa_res (Equipo Publicista API) for Excel output.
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

Private Const cFN As String = "XSARst::"

' Core Payload & Excel Binding References
Private pVecArray As Variant
Private pRngRange As Excel.Range
Private pLobListObject As Excel.ListObject
Private pStrTableNameLO As String
Private pStrTableName As String

' Dimensions & Query Telemetry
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
Private pStrQueryType As String

' Internal ADODB-Style Cursor State (1-based data record index; 0 = BOF)
Private pLngCurrentRow As Long
Private pBooThisWorkBook As Boolean

' ==============================================================================
' B. CONSTRUCTOR / DESTRUCTOR ZONE
' ==============================================================================

' ------------------------------------------------------------------------------
' PROCEDURE INFORMATION ZONE
' Comments:     Initializes internal recordset state, metadata counters, object
'               references, and cursor position upon class instantiation.
' Arguments:    None
' Returns:      None (Subroutine)
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 19/11/26      Roccou              Created initial constructor
' 26/11/26      Roccou & Gemini     Refactored v2.0: strict VBA typing & full state reset
' ------------------------------------------------------------------------------
Private Sub Class_Initialize()

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "Class_Initialize"

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let pBooSuccess = False
     Let pStrMsgError = "No inicializado."
     Let pStrErrorSource = VBA.vbNullString
     Let pStrQuery = VBA.vbNullString
     Let pStrQueryType = VBA.vbNullString
     Let pStrTableNameLO = VBA.vbNullString
     Let pStrTableName = VBA.vbNullString
     Let pLngNumRows = 0&
     Let pLngNumColumns = 0&
     Let pLngNumRowsQuery = 0&
     Let pLngNumColsQuery = 0&
     Let pLngMaxId = -1&
     Let pLngNextId = 0&
     Let pLngCurrentRow = 0&
     Let pVecArray = Empty
     Set pRngRange = Nothing
     Set pLobListObject = Nothing

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Sub

' ==============================================================================
' C. MAIN PROPERTIES ZONE (GET / LET / SET)
' ==============================================================================

Friend Property Let AllowThisWorkBook(ByVal rhs As Boolean): Let pBooThisWorkBook = rhs: End Property

' ------------------------------------------------------------------------------
' PROPERTY INFORMATION ZONE
' Comments:     Assigns the 2D Variant result matrix (Row 1 = Headers) and
'               positions the internal cursor on record 1 if data rows exist.
' Arguments:    rhs - 2D Variant array containing query headers and rows
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Refactored v2.0: synchronized cursor with HasRows()
' ------------------------------------------------------------------------------
Public Property Let DataMatrix(ByRef rhs As Variant)
     Let pVecArray = rhs
     If Me.HasRows() Then
          Let pLngCurrentRow = 1&
     Else
          Let pLngCurrentRow = 0&
     End If
End Property

Public Property Get DataMatrix() As Variant
     If VBA.IsObject(pVecArray) Then
          Set DataMatrix = pVecArray
     Else
          Let DataMatrix = pVecArray
     End If
End Property

Public Property Set DataRange(ByRef rhs As Excel.Range): Set pRngRange = rhs: End Property
Public Property Get DataRange() As Excel.Range: Set DataRange = pRngRange: End Property

Public Property Set GetListObject(ByRef rhs As Excel.ListObject): Set pLobListObject = rhs: End Property
Public Property Get GetListObject() As Excel.ListObject: Set GetListObject = pLobListObject: End Property

Public Property Let TableNameListObject(ByVal rhs As String): Let pStrTableNameLO = rhs: End Property
Public Property Get TableNameListObject() As String: Let TableNameListObject = pStrTableNameLO: End Property

Public Property Let TableName(ByVal rhs As String): Let pStrTableName = rhs: End Property
Public Property Get TableName() As String: Let TableName = pStrTableName: End Property

Public Property Let LngNumRows(ByVal rhs As Long): Let pLngNumRows = rhs: End Property
Public Property Get LngNumRows() As Long: Let LngNumRows = pLngNumRows: End Property

Public Property Let LngNumCols(ByVal rhs As Long): Let pLngNumColumns = rhs: End Property
Public Property Get LngNumCols() As Long: Let LngNumCols = pLngNumColumns: End Property

Public Property Let LngNumRowsQuery(ByVal rhs As Long): Let pLngNumRowsQuery = rhs: End Property
Public Property Get LngNumRowsQuery() As Long: Let LngNumRowsQuery = pLngNumRowsQuery: End Property

Public Property Let LngNumColsQuery(ByVal rhs As Long): Let pLngNumColsQuery = rhs: End Property
Public Property Get LngNumColsQuery() As Long: Let LngNumColsQuery = pLngNumColsQuery: End Property

Public Property Let lngMaxId(ByVal rhs As Long): Let pLngMaxId = rhs: End Property
Public Property Get lngMaxId() As Long: Let lngMaxId = pLngMaxId: End Property

Public Property Let LngNextId(ByVal rhs As Long): Let pLngNextId = rhs: End Property
Public Property Get LngNextId() As Long: Let LngNextId = pLngNextId: End Property

Public Property Let Success(ByVal rhs As Boolean): Let pBooSuccess = rhs: End Property
Public Property Get Success() As Boolean: Let Success = pBooSuccess: End Property

Public Property Let ErrorMessage(ByVal rhs As String): Let pStrMsgError = rhs: End Property
Public Property Get ErrorMessage() As String: Let ErrorMessage = pStrMsgError: End Property

Public Property Let QueryString(ByVal rhs As String): Let pStrQuery = rhs: End Property
Public Property Get QueryString() As String: Let QueryString = pStrQuery: End Property

Public Property Let QueryType(ByVal rhs As String): Let pStrQueryType = rhs: End Property
Public Property Get QueryType() As String: Let QueryType = pStrQueryType: End Property

' ==============================================================================
' D. COMPUTED STATE & CURSOR PROPERTIES (READ-ONLY)
' ==============================================================================

' ------------------------------------------------------------------------------
' PROPERTY INFORMATION ZONE
' Comments:     Determines whether the recordset payload is uninitialized or
'               contains zero data records (header-only 1-row matrix).
' Returns:      Boolean - True if zero data rows exist
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Refactored v2.0: deterministic header-row check
' ------------------------------------------------------------------------------
Public Property Get IsEmptyMatrix() As Boolean
     Dim lngRows As Long
     If Not VBA.IsArray(pVecArray) Then
          Let IsEmptyMatrix = True
     Else
          Let lngRows = UBound(pVecArray, 1) - LBound(pVecArray, 1) + 1&
          Let IsEmptyMatrix = (lngRows <= 1&) Or (pLngNumRowsQuery <= 0&)
     End If
End Property

' ------------------------------------------------------------------------------
' PROPERTY INFORMATION ZONE
' Comments:     Returns the exact count of data rows in the result matrix,
'               excluding the header row (Row 1).
' Returns:      Long - Number of available data records
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Refactored v2.0: zero On Error Resume Next
' ------------------------------------------------------------------------------
Public Property Get LngRecordCount() As Long
     Dim lngRows As Long
     If Me.IsEmptyMatrix Then
          Let LngRecordCount = 0&
     Else
          Let lngRows = UBound(pVecArray, 1) - LBound(pVecArray, 1) + 1&
          Let LngRecordCount = IIf(lngRows > 1&, lngRows - 1&, 0&)
     End If
End Property

Public Property Get CurrentRow() As Long
     Let CurrentRow = pLngCurrentRow
End Property

Public Property Get BOF() As Boolean
     Let BOF = (Me.IsEmptyMatrix Or (pLngCurrentRow < 1&))
End Property

Public Property Get EOF() As Boolean
     Let EOF = (Me.IsEmptyMatrix Or (pLngCurrentRow > Me.LngRecordCount))
End Property

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Verifies whether query execution succeeded and at least one
'               data record is available for traversal or dumping.
' Arguments:    None
' Returns:      Boolean - True if valid records exist
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Refactored v2.0: aligned with LngRecordCount
' ------------------------------------------------------------------------------
Public Function HasRows() As Boolean
     Let HasRows = (pBooSuccess And (Not Me.IsEmptyMatrix) And (Me.LngRecordCount > 0&))
End Function

' ==============================================================================
' E. ADODB-STYLE CURSOR NAVIGATION METHODS (FROST ATOMIC - ZERO EXIT*)
' ==============================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Positions the internal cursor on the first data record (index 1).
' Arguments:    None
' Returns:      Boolean - True if recordset has rows and cursor moved to record 1
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Created ADODB-style cursor navigation (v2.0)
' ------------------------------------------------------------------------------
Public Function MoveFirst() As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "MoveFirst"
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booIsValid = (Not Me.IsEmptyMatrix)

     If booIsValid Then
          Let pLngCurrentRow = 1&
     Else
          Let pLngCurrentRow = 0&
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let MoveFirst = booIsValid
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Positions the internal cursor on the last data record.
' Arguments:    None
' Returns:      Boolean - True if recordset has rows and cursor moved to last row
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Created ADODB-style cursor navigation (v2.0)
' ------------------------------------------------------------------------------
Public Function MoveLast() As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "MoveLast"
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booIsValid = (Not Me.IsEmptyMatrix)

     If booIsValid Then
          Let pLngCurrentRow = Me.LngRecordCount
     Else
          Let pLngCurrentRow = 0&
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let MoveLast = booIsValid
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Advances the internal cursor one record forward; sets EOF state
'               when advancing past the final record.
' Arguments:    None
' Returns:      Boolean - True if cursor rests on a valid record after moving
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Created ADODB-style cursor navigation (v2.0)
' ------------------------------------------------------------------------------
Public Function MoveNext() As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "MoveNext"
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booIsValid = (Not Me.IsEmptyMatrix)

     If booIsValid Then
          If pLngCurrentRow <= Me.LngRecordCount Then
               Let pLngCurrentRow = pLngCurrentRow + 1&
          End If
          Let booIsValid = (pLngCurrentRow <= Me.LngRecordCount)
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let MoveNext = booIsValid
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Moves the internal cursor one record backward; sets BOF state
'               when moving prior to record 1.
' Arguments:    None
' Returns:      Boolean - True if cursor rests on a valid record after moving
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Created ADODB-style cursor navigation (v2.0)
' ------------------------------------------------------------------------------
Public Function MovePrevious() As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "MovePrevious"
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booIsValid = (Not Me.IsEmptyMatrix)

     If booIsValid Then
          If pLngCurrentRow >= 1& Then
               Let pLngCurrentRow = pLngCurrentRow - 1&
          End If
          Let booIsValid = (pLngCurrentRow >= 1&)
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let MovePrevious = booIsValid
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Moves the internal cursor directly to a specific 1-based data
'               record index.
' Arguments:    LngRecordIndex - Target 1-based record index (1..LngRecordCount)
' Returns:      Boolean        - True if target record index is valid
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Created ADODB-style random-access cursor (v2.0)
' ------------------------------------------------------------------------------
Public Function MoveTo(ByVal LngRecordIndex As Long) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "MoveTo"
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booIsValid = (Not Me.IsEmptyMatrix) And (LngRecordIndex >= 1&) And (LngRecordIndex <= Me.LngRecordCount)

     If booIsValid Then
          Let pLngCurrentRow = LngRecordIndex
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let MoveTo = booIsValid
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ==============================================================================
' F. DATA ACCESS & DML PROJECTION METHODS (FROST ATOMIC - ZERO EXIT*)
' ==============================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Retrieves raw value from physical 1-based matrix coordinates
'               (Row 1 = Headers, Rows 2..N = Data Records).
' Arguments:    LngRow - Physical 1-based matrix row index
'               LngCol - Physical 1-based matrix column index
' Returns:      Variant - Cell value or Empty if out of bounds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Refactored v2.0: eliminated Exit Function
' ------------------------------------------------------------------------------
Public Function GetValue(ByVal lngRow As Long, ByVal LngCol As Long) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "GetValue"
     Dim varOut As Variant

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let varOut = Empty

     If VBA.IsArray(pVecArray) Then
          If (lngRow >= LBound(pVecArray, 1)) And (lngRow <= UBound(pVecArray, 1)) And _
             (LngCol >= LBound(pVecArray, 2)) And (LngCol <= UBound(pVecArray, 2)) Then
               Let varOut = pVecArray(lngRow, LngCol)
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     Let GetValue = varOut
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Retrieves column header name by 1-based column index.
' Arguments:    LngCol - 1-based column index
' Returns:      String - Column header text or vbNullString if invalid
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Created typed header accessor (v2.0)
' ------------------------------------------------------------------------------
Public Function GetHeader(ByVal LngCol As Long) As String

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "GetHeader"
     Dim strOut As String

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strOut = VBA.vbNullString

     If VBA.IsArray(pVecArray) Then
          If (LngCol >= LBound(pVecArray, 2)) And (LngCol <= UBound(pVecArray, 2)) Then
               Let strOut = VBA.CStr(pVecArray(LBound(pVecArray, 1), LngCol))
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     Let GetHeader = strOut
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Retrieves field value at the current cursor row by column name
'               (case-insensitive lookup).
' Arguments:    StrColumnName - Target column header name
' Returns:      Variant       - Field value at current record or Empty
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Created cursor-aware field accessor (v2.0)
' ------------------------------------------------------------------------------
Public Function GetFieldValue(ByVal StrColumnName As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "GetFieldValue"
     Dim varOut As Variant
     Dim strTargetCol As String
     Dim lngRowLb As Long
     Dim lngColLb As Long
     Dim lngColUb As Long
     Dim lngC As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let varOut = Empty
     Let strTargetCol = VBA.Trim$(StrColumnName)

     If (Not Me.BOF) And (Not Me.EOF) And (VBA.Len(strTargetCol) > 0&) Then
          Let lngRowLb = LBound(pVecArray, 1)
          Let lngColLb = LBound(pVecArray, 2)
          Let lngColUb = UBound(pVecArray, 2)

          For lngC = lngColLb To lngColUb
               If VBA.StrComp(VBA.CStr(pVecArray(lngRowLb, lngC)), strTargetCol, VBA.vbTextCompare) = 0& Then
                    Let varOut = pVecArray(lngRowLb + pLngCurrentRow, lngC)
               End If
          Next lngC
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     Let GetFieldValue = varOut
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Extracts a 2D data-only Variant array (stripping Row 1 headers)
'               ready for batch DML INSERT or UPDATE operations.
' Arguments:    None
' Returns:      Variant - 1-based 2D Variant array of data rows, or Empty if empty
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Created DML headerless matrix projector (v2.0)
' ------------------------------------------------------------------------------
Public Function GetDataMatrixWithoutHeaders() As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "GetDataMatrixWithoutHeaders"
     Dim VecData() As Variant
     Dim lngRecCount As Long
     Dim lngColCount As Long
     Dim lngRowLb As Long
     Dim lngColLb As Long
     Dim lngR As Long
     Dim lngC As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let GetDataMatrixWithoutHeaders = Empty
     Let lngRecCount = Me.LngRecordCount

     If lngRecCount > 0& Then
          Let lngRowLb = LBound(pVecArray, 1)
          Let lngColLb = LBound(pVecArray, 2)
          Let lngColCount = UBound(pVecArray, 2) - lngColLb + 1&

          ReDim VecData(1& To lngRecCount, 1& To lngColCount)
          For lngR = 1& To lngRecCount
               For lngC = 1& To lngColCount
                    Let VecData(lngR, lngC) = pVecArray(lngRowLb + lngR, lngColLb + lngC - 1&)
               Next lngC
          Next lngR
          Let GetDataMatrixWithoutHeaders = VecData
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     Erase VecData
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ==============================================================================
' G. EXCEL OUTPUT INTERFACE (100% DRY DELEGATION TO EQUIPO PUBLICISTA API)
' ==============================================================================
'
'' ------------------------------------------------------------------------------
'' FUNCTION INFORMATION ZONE
'' Comments:     Dumps the current XSARecordset matrix into a target worksheet
''               by delegating statelessly to the Equipo Publicista public API
''               (XSADumpSingleRecordset in mod_xsa_rst.bas) with zero circular
''               references, full ListObject styling, collision dodging, and
''               automatic reverse back-binding onto rngRange and LobListObject.
'' Arguments:    RngStartCell      - Initial anchor Excel.Range cell on target sheet
''               LngSpacing        - Optional empty rows/columns gap
''               EnXSADumpMode     - Optional raw range or native ListObject mode
''               NewListObjectName - Optional custom table name ("", "-", or name)
''               EnXSATableStyle   - Optional predefined Excel table style
''               EnXSAHeaders      - Optional header inclusion flag for raw range mode
''               EnXSACollision    - Optional auto-shift collision avoidance behavior
''               EnXSAOverwrite    - Optional silent or interactive overwrite policy
'' Returns:      Boolean           - True if dump execution succeeds
'' ------------------------------------------------------------------------------
'' Date          Developer           Action
'' ------------------------------------------------------------------------------
'' 27/11/26      Roccou & Gemini     Refactored v2.3: wired to XSADumpSingleRecordset API
'' ------------------------------------------------------------------------------
Public Function DumpToRange( _
     ByRef RngStartCell As Excel.Range, _
     Optional ByVal LngSpacing As Long = 1&, _
     Optional ByVal EnXSADumpMode As En_XSA_DUMP_MODE = xsaAsRawRange, _
     Optional ByVal NewListObjectName As String = VBA.vbNullString, _
     Optional ByVal EnXSATableStyle As En_XSA_DUMP_TABLESTYLE = xsaTblStyleDefault, _
     Optional ByVal EnXSAHeaders As En_XSA_DUMP_HEADERS = xsaIncludeHeaders, _
     Optional ByVal EnXSACollision As En_XSA_DUMP_COLLISION = xsaAutoShiftCollision, _
     Optional ByVal EnXSAOverwrite As En_XSA_DUMP_OVERWRITE = xsaSilentOverwrite) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "DumpToRange"
     Dim BooResult As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let BooResult = False
     Let pStrMsgError = VBA.vbNullString

     ' 1. DELEGATE TO EQUIPO PUBLICISTA SINGLE-RECORDSET API
     Let BooResult = XSADumpSingleRecordset( _
          Me, _
          RngStartCell, _
          LngSpacing, _
          EnXSADumpMode, _
          NewListObjectName, _
          EnXSATableStyle, _
          EnXSAHeaders, _
          EnXSACollision, _
          EnXSAOverwrite, _
          pStrMsgError, _
          pBooThisWorkBook)

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let BooResult = False
     Let DumpToRange = BooResult
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & VBA.Err.Description, vbInformation)

End Function

' ==============================================================================
' H. RESET & PRIVATE ERROR MANAGEMENT ZONE
' ==============================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Resets all internal payload arrays, object references, metadata
'               counters, and cursor pointers back to uninitialized defaults.
' Arguments:    None
' Returns:      Boolean - True upon clean reset completion
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 26/11/26      Roccou & Gemini     Refactored v2.0: flat cascade, zero Exit Function
' ------------------------------------------------------------------------------
Public Function ClearRecordset() As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "ClearRecordset"
     Dim booCleared As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booCleared = False

     Let pVecArray = Empty
     Set pRngRange = Nothing
     Set pLobListObject = Nothing
     Let pStrTableNameLO = VBA.vbNullString
     Let pStrTableName = VBA.vbNullString
     Let pLngNumRows = 0&
     Let pLngNumColumns = 0&
     Let pLngNumRowsQuery = 0&
     Let pLngNumColsQuery = 0&
     Let pLngMaxId = -1&
     Let pLngNextId = 0&
     Let pBooSuccess = False
     Let pStrMsgError = "Cleaned Recordset."
     Let pStrErrorSource = VBA.vbNullString
     Let pStrQuery = VBA.vbNullString
     Let pStrQueryType = VBA.vbNullString
     Let pLngCurrentRow = 0&
     Let booCleared = True

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booCleared = False
     Let ClearRecordset = booCleared
     Call xsa_core__prc_error_show(sFn & VBA.vbNewLine & "Number: " & VBA.Err.Number & VBA.vbNewLine & "Description: " & VBA.Err.Description, vbInformation)

End Function

' ==============================================================================
' E. ERRORS MANNAGEMENT
' ==============================================================================

' ==============================================================================
' AREA: ERROR MANNAGEMENT (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gesti�n optimizada sobre ListObjects de Excel.
' ==============================================================================

'-------------------------------------------------------------------------------
' XSA CORE ERRORS HANDLER
'-------------------------------------------------------------------------------

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Global silent error interceptor for XSA System
' Arguments:        StrErrorSource: Procedure or function name where error occurred
'                   StrDescription: Native VBA.Err.Description string
' Returns:          None (Sub)
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 19/11/26     Roccou         Created
'----------------------------------------------------------
Private Sub xsa_core__prc_error_raise(ByVal StrErrorSource As String, ByVal StrDescription As String)
     If Not VBA.Err.Number = 0 Then
          Let pStrErrorSource = pStrErrorSource & IIf(VBA.Len(pStrErrorSource) <= 0, VBA.vbNullString, VBA.vbNewLine & "-> ") & StrErrorSource
          Call VBA.Err.Raise(VBA.Err.Number, pStrErrorSource, StrDescription)
     End If
End Sub

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Global error publisher. Shows alerts windows if system's not in silent mode
' Arguments:        StrErrorDescription: Public Interface Procedure or function name where error occurred
'                   VbaIcon: Native VBA.Err.vbIcon alert window to show
' Returns:          None (Sub)
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 19/11/26     Roccou         Created
'----------------------------------------------------------
Private Sub xsa_core__prc_error_show(ByVal StrErrorDescription As String, ByVal VbaIcon As VbMsgBoxStyle)
     If VBA.Err.Number <> 0& Then
          Let pStrErrorSource = "Source:" & VBA.vbNewLine & cFN & VBA.vbNewLine & "-> " & pStrErrorSource & VBA.vbNewLine & VBA.vbNewLine & "Interface: " & StrErrorDescription
          If pBooSilenceMode Then
               Call VBA.Err.Clear
          Else
               Call VBA.MsgBox(pStrErrorSource, vbOKOnly + VbaIcon, p_STR_ENGINE_NAME)
          End If
          Let pStrErrorSource = VBA.vbNullString
     End If
End Sub



