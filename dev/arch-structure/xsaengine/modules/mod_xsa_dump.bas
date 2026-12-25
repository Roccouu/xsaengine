Attribute VB_Name = "mod_xsa_dump"
Option Explicit
Option Private Module

' ============================== CREDITS AND LICENSE =============================== '
' LICENSE & ACKNOWLEDGMENTS
'
' MIT License
'
' Copyright (c) 2019 - 2021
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
'  - Gemini
'
' GitHub: https://github.com/roccouu/
' 2026, POTOSIç - BOLIVIA
' ============================== CREDITS AND LICENSE =============================== '

' ========================= RECORDSET MODULE STRUCTURE ============================ '

' ==============================================================================
' RESOURCES PRIVATE GLOBAL COMMON VARIABLES (HIERARCHY COMPLIANT) ---
' ==============================================================================

' Version, functions and procedures naming
Public Const p_STR_ENGINE_NAME As String = "XSAEngine"
Public Const p_STR_VERSION As String = "v1.0.0"
Public Const cFN As String = "XSA::"

' ==============================================================================
' RESOURCES public ERROR CONSTANTS & ENGINE METADATA (APP ORION BELT)
' ==============================================================================
Public Const SQL_ERR_BASE As Long = VBA.vbObjectError + 5100
Public Const sqlErrSyntax As Long = VBA.vbObjectError + 5110
Public Const sqlErrColumnNotFound As Long = VBA.vbObjectError + 5120
Public pStrErrorSource  As String
'Public pBooThisWorkBook As Boolean
Public pBooSilenceMode  As Boolean

' =======================================================================================
' SECTION 11: PUBLISHER TEAM v2.2 - PUBLIC ENUMS & UDT STRUCTURES (STATELESS API)
' =======================================================================================

' ------------------------------------------------------------------------------
' ENUMERATION INFORMATION ZONE
' Comments:     Defines worksheet output format (native Excel Table vs raw cells).
' ------------------------------------------------------------------------------
Public Enum En_XSA_DUMP_MODE
     xsaAsListObject = 1
     xsaAsRawRange
End Enum

' ------------------------------------------------------------------------------
' ENUMERATION INFORMATION ZONE
' Comments:     Defines stacking axis when dumping multiple recordsets in batch.
' ------------------------------------------------------------------------------
Public Enum En_XSA_DUMP_ORIENTATION_STACK
     xsaVertical = 1
     xsaHorizontal
End Enum

' ------------------------------------------------------------------------------
' ENUMERATION INFORMATION ZONE
' Comments:     Maps built-in Excel TableStyle names to strongly-typed VBA constants.
' ------------------------------------------------------------------------------
Public Enum En_XSA_DUMP_TABLESTYLE
     xsaTblStyleDefault = 0
     xsaTblStyleLight1 = 1
     xsaTblStyleLight2 = 2
     xsaTblStyleLight9 = 9
     xsaTblStyleMedium2 = 102
     xsaTblStyleMedium6 = 106
     xsaTblStyleMedium9 = 109
     xsaTblStyleDark1 = 201
     xsaTblStyleDark2 = 202
End Enum

' ------------------------------------------------------------------------------
' ENUMERATION INFORMATION ZONE
' Comments:     Controls header row rendering when dumping in xsaAsRawRange mode.
' ------------------------------------------------------------------------------
Public Enum En_XSA_DUMP_HEADERS
     xsaIncludeHeaders = 1
     xsaNoHeaders
End Enum

' ------------------------------------------------------------------------------
' ENUMERATION INFORMATION ZONE
' Comments:     Controls automatic anchor shifting upon obstacle detection.
' ------------------------------------------------------------------------------
Public Enum En_XSA_DUMP_COLLISION
     xsaAutoShiftCollision = 1
     xsaNoShiftCollision
End Enum

' ------------------------------------------------------------------------------
' ENUMERATION INFORMATION ZONE
' Comments:     Controls interactive prompt vs silent overwrite policy.
' ------------------------------------------------------------------------------
Public Enum En_XSA_DUMP_OVERWRITE
     xsaSilentOverwrite = 1
     xsaAskForOverwrite
End Enum

'-------------------------------------------------------------------------------
' RESOURCES: PRIVATE XSA CORE ERRORS HANDLER (REISE)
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

' =======================================================================================
' RESOURCES: PRIVATE NATIVE DICTS (THREE SISTERS OF SIX) & HER UNCLE'S DELIMITER
' =======================================================================================

' --------------------------------------------------------------------------------------
' SECTION 2: NATIVE VBA DICTIONARY INFRASTRUCTURE (ZERO COM - WINDOWS & MACOS SAFE)
' --------------------------------------------------------------------------------------

' ----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Creates a native 2-Collection dictionary (Keys, Values) with O(1) lookup
' Arguments:        StrError: ByRef error accumulator string
' Returns:          Variant: 2-element array Array(keysCol, valsCol)
' ----------------------------------------------------------
' Date         Developer      Action
' ----------------------------------------------------------
' 19/11/26     Roccou         Created
' 19/11/26     Gemini         Refactored to strict VBA typing, atomic Frost & silent mode
'----------------------------------------------------------
Private Function res_util__fnc_create_native_dict(ByRef StrError As String) As Variant

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "res_util__fnc_create_native_dict"
     Dim colKeys As VBA.Collection
     Dim colVals As VBA.Collection
     Dim booPass As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set colKeys = New VBA.Collection
     Set colVals = New VBA.Collection
     Let booPass = True

     If colKeys Is Nothing Or colVals Is Nothing Then
          Let booPass = False
          Let StrError = sFn & ", Error: Failed to instantiate native VBA.Collection objects."
     End If

     If booPass Then
          Let res_util__fnc_create_native_dict = VBA.Array(colKeys, colVals)
     End If

EH:  ' CLEANUP ZONE ---------------------------------------------
     Set colKeys = Nothing
     Set colVals = Nothing

     ' PROGRAM FOOTER ZONE --------------------------------------
     'Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' ----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Checks if a normalized key exists in the native dictionary in O(1)
' Arguments:        VecDict: Native dictionary Variant array
'                   strKey: Lookup key string
'                   StrError: ByRef error accumulator string
' Returns:          Boolean: True if key exists, False otherwise
' ----------------------------------------------------------
' Date         Developer      Action
' ----------------------------------------------------------
' 19/11/26     Roccou         Created
' 19/11/26     Gemini         Refactored to strict VBA typing & silent mode
'----------------------------------------------------------
Private Function res_util__fnc_native_dict_exists(ByRef VecDict As Variant, _
                                           ByVal strKey As String, _
                                           ByRef StrError As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "res_util__fnc_native_dict_exists"
     Dim colKeys As VBA.Collection
     Dim varProbe As Variant
     Dim strNormKey As String
     Dim booExists As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booExists = False
     If VBA.IsArray(VecDict) Then
          Set colKeys = VecDict(0)
          Let strNormKey = VBA.UCase$(VBA.Trim$(strKey))
          On Error Resume Next
          Let varProbe = colKeys(strNormKey)
          Let booExists = (VBA.Err.Number = 0&)
          Call VBA.Err.Clear
          On Error GoTo EH
     End If
     Let res_util__fnc_native_dict_exists = booExists

EH:  ' CLEANUP ZONE ---------------------------------------------
     Set colKeys = Nothing
     Let varProbe = Empty
     Let strNormKey = VBA.vbNullString

     ' PROGRAM FOOTER ZONE --------------------------------------
     'Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' ----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Inserts or updates a key/value entry inside the native dictionary
' Arguments:        VecDict: Native dictionary Variant array (auto-initialized if empty)
'                   strKey: Entry key string
'                   VarVal: Entry value (scalar, array, or object)
'                   StrError: ByRef error accumulator string
' Returns:          None (Subroutine)
' ----------------------------------------------------------
' Date         Developer      Action
' ----------------------------------------------------------
' 19/11/26     Roccou         Created
' 19/11/26     Gemini         Refactored to strict VBA typing & silent mode
'----------------------------------------------------------
Private Sub res_util__prc_native_dict_set(ByRef VecDict As Variant, _
                                   ByVal strKey As String, _
                                   ByVal varVal As Variant, _
                                   ByRef StrError As String)

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "res_util__prc_native_dict_set"
     Dim colKeys As VBA.Collection
     Dim colVals As VBA.Collection
     Dim strNormKey As String
     Dim booPass As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booPass = True
     If Not VBA.IsArray(VecDict) Then
          Let VecDict = res_util__fnc_create_native_dict(StrError)
          If VBA.Len(StrError) > 0 Then Let booPass = False
     End If

     If booPass Then
          Set colKeys = VecDict(0)
          Set colVals = VecDict(1)
          Let strNormKey = VBA.UCase$(VBA.Trim$(strKey))

          If res_util__fnc_native_dict_exists(VecDict, strNormKey, StrError) Then
               Call colVals.Remove(strNormKey)
               Call colVals.Add(varVal, strNormKey)
          Else
               Call colKeys.Add(strNormKey, strNormKey)
               Call colVals.Add(varVal, strNormKey)
          End If
     End If

EH:  ' CLEANUP ZONE ---------------------------------------------
     Set colKeys = Nothing
     Set colVals = Nothing
     Let strNormKey = VBA.vbNullString

     ' PROGRAM FOOTER ZONE --------------------------------------
     'Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Sub

' ----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Splits SQL text by a top-level delimiter outside quotes and parentheses
' Arguments:        StrText: Input SQL list string
'                   StrDelim: Delimiter token (e.g., ",")
'                   StrError: ByRef error accumulator string
' Returns:          VBA.Collection: Collection of trimmed segment strings
' ----------------------------------------------------------
' Date         Developer      Action
' ----------------------------------------------------------
' 19/11/26     Roccou         Created
' 19/11/26     Gemini         Refactored to strict VBA typing & silent mode
'----------------------------------------------------------
Private Function res_util__fnc_split_top_level_by_delimiter(ByVal StrText As String, _
                                                   ByVal StrDelim As String, _
                                                   ByRef StrError As String) As VBA.Collection

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "res_util__fnc_split_top_level_by_delimiter"
     Dim colRes As VBA.Collection
     Dim strCh As String
     Dim booInQuote As Boolean
     Dim lngDepth As Long
     Dim lngDelimLen As Long
     Dim lngTextLen As Long
     Dim lngSegStart As Long
     Dim i As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set colRes = New VBA.Collection
     Let lngDelimLen = VBA.Len(StrDelim)
     Let lngTextLen = VBA.Len(StrText)
     Let lngSegStart = 1&
     Let booInQuote = False
     Let lngDepth = 0&

     For i = 1 To lngTextLen
          Let strCh = VBA.Mid$(StrText, i, 1)
          If strCh = "'" Then
               If booInQuote And i < lngTextLen And VBA.Mid$(StrText, i + 1&, 1) = "'" Then
                    Let i = i + 1&
               Else
                    Let booInQuote = Not booInQuote
               End If
          ElseIf Not booInQuote Then
               If strCh = "(" Then
                    Let lngDepth = lngDepth + 1&
               ElseIf strCh = ")" Then
                    Let lngDepth = lngDepth - 1&
               ElseIf lngDepth = 0& And (i + lngDelimLen - 1& <= lngTextLen) Then
                    If VBA.StrComp(VBA.Mid$(StrText, i, lngDelimLen), StrDelim, VBA.vbTextCompare) = 0 Then
                         Call colRes.Add(VBA.Trim$(VBA.Mid$(StrText, lngSegStart, i - lngSegStart)))
                         Let lngSegStart = i + lngDelimLen
                         Let i = i + lngDelimLen - 1&
                    End If
               End If
          End If
     Next i

     Call colRes.Add(VBA.Trim$(VBA.Mid$(StrText, lngSegStart)))
     Set res_util__fnc_split_top_level_by_delimiter = colRes

EH:  ' CLEANUP ZONE ---------------------------------------------
     Set colRes = Nothing
     Let strCh = VBA.vbNullString

     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Obtains [WorkBookName] ! [WorkSheetName] . TableName
'               From a vil string
' Parameters:   candidateName:     String table name part of evaluation
'               errorMsg:          byref string for error control
' Returns:      Boolean:           Operation status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 24/10/26      Roccou & Gemini     Refactored to reuse FindList Object operations (DRY)
'----------------------------------------------------------
Private Function res_atom__fnc_is_valid_excel_table_name(ByVal candidateName As String, _
                                                         ByRef ErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "res_atom__fnc_is_valid_excel_table_name"
     Dim currentChar As String
     Dim firstChar As String
     Dim i As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let res_atom__fnc_is_valid_excel_table_name = False

     ' Excel table names must be between 1 and 255 characters
     If VBA.Len(candidateName) = 0 Then
          Let ErrorMsg = sFn & ", Table name cannot be empty."
          Exit Function
     ElseIf Len(candidateName) > 255 Then
          Let ErrorMsg = sFn & ", Table name exceeds Excel's 255-character limit."
          Exit Function
     End If

     ' First character must be a letter (including accents/—), underscore (_), or backslash (\)
     Let firstChar = VBA.Left$(candidateName, 1)
     If Not (res_atom__fnc_is_unicode_letter(firstChar) Or firstChar = "_" Or firstChar = "\") Then
          Let ErrorMsg = sFn & ", Table name must start with a letter, underscore (_), or backslash (\)."
          Exit Function
     End If

     ' Table names cannot be "C", "c", "R", or "r"
     If VBA.UCase$(candidateName) = "C" Or VBA.UCase$(candidateName) = "R" Then
          Let ErrorMsg = sFn & ", Table name cannot be the reserved character 'C' or 'R'."
          Exit Function
     End If

     ' Remaining characters can only be letters (including accents/—), numbers, periods (.), or underscores (_)
     For i = 2 To VBA.Len(candidateName)
          Let currentChar = Mid$(candidateName, i, 1)
          If Not (res_atom__fnc_is_unicode_letter(currentChar) Or (currentChar Like "#") Or currentChar = "." Or currentChar = "_") Then
               Let ErrorMsg = sFn & ", Table name contains an invalid character: '" & currentChar & "'."
               Exit Function
          End If
     Next i

     Let res_atom__fnc_is_valid_excel_table_name = True
     Exit Function

EH:
     ' CLEANUP ZONE ---------------------------------------------
     Let ErrorMsg = sFn & ", Validation Error (Table) " & VBA.CStr(VBA.Err.Number) & ": " & VBA.Err.Description
     Let res_atom__fnc_is_valid_excel_table_name = False

     ' PROGRAM FOOTER ZONE --------------------------------------
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Retrieves for unicode chars
'               From a vil string
' Parameters:   singleChar:     String part of evaluation
' Returns:      Boolean:           Operation status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 24/10/26      Roccou & Gemini     Refactored to reuse FindList Object operations (DRY)
'----------------------------------------------------------
Private Function res_atom__fnc_is_unicode_letter(ByVal singleChar As String) As Boolean

     Const sFn As String = "res_atom__fnc_is_unicode_letter"
     
     On Error GoTo EH

     ' In VBA, any alphabetic Unicode character (including ¡, …, Õ, ”, ⁄, ‹, —, «, etc.)
     ' changes case between UCase$ and LCase$, whereas symbols, spaces, and digits do not.
     Let res_atom__fnc_is_unicode_letter = (StrComp(UCase$(singleChar), LCase$(singleChar), vbBinaryCompare) <> 0)
     Exit Function

EH:
     Let res_atom__fnc_is_unicode_letter = False
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' RESOURCES: AGNOSTIC SAFETY & ENVIRONMENT AUDITOR (SHARED ACROSS FULL CRUD)
' =======================================================================================

'----------------------------------------------------------
' XSA SKYGUARD SAFETY SUITE :: LEVEL 1 - WORKBOOK PRE-IGNITION AUDITOR
'----------------------------------------------------------

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Pre-ignition O(1) Workbook environment auditor shared across
'                   Dumper, Recordset, and CRUD engines. Validates application
'                   readiness, calculation state, Add-in isolation, read-only locks,
'                   co-authoring/shared mode, structure protection, and visibility.
' Arguments:        WbTarget                  - Target Excel.Workbook to audit
'                   BooIsWriteOperation       - True for INSERT/UPDATE/DELETE/DUMP; False for SELECT
'                   BooRequiresStructureChange- True when creating/resizing sheets or ListObjects
'                   BooAllowAddinWrite        - True to permit writing to ThisWorkbook
'                   StrErrorMsg               - ByRef output diagnostic message (English)
' Returns:          Boolean                   - True if Workbook gives green light
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Created XSA SkyGuard Level 1 Book Auditor (Frost Atomic)
'----------------------------------------------------------
Public Function ResUtilFncValidateBookSafety( _
     ByRef WbTarget As Excel.Workbook, _
     ByVal BooIsWriteOperation As Boolean, _
     ByVal BooRequiresStructureChange As Boolean, _
     ByVal BooAllowAddinWrite As Boolean, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "ResUtilFncValidateBookSafety"
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booIsValid = True
     Let StrErrorMsg = VBA.vbNullString

     ' 1. WORKBOOK OBJECT & APPLICATION ENGINE READINESS
     If WbTarget Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target workbook reference is Nothing."
     ElseIf Not Application.Ready Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Excel application is busy or in active cell edit mode."
     ElseIf Application.CalculationState <> xlDone Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Excel calculation engine has pending calculations."
     End If

     ' 2. ADD-IN ISOLATION, READ-ONLY, SHARED MODE, STRUCTURE & VISIBILITY
     If booIsValid Then
          If BooIsWriteOperation And (Not BooAllowAddinWrite) And _
             ((VBA.StrComp(WbTarget.Name, Application.ThisWorkbook.Name, VBA.vbTextCompare) = 0&) Or WbTarget.IsAddin) Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Write access to internal Add-in workbook '" & WbTarget.Name & "' is restricted."
          ElseIf BooIsWriteOperation And WbTarget.ReadOnly Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Target workbook '" & WbTarget.Name & "' is open in read-only mode."
          ElseIf BooIsWriteOperation And WbTarget.MultiUserEditing Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Target workbook '" & WbTarget.Name & "' is in legacy Shared/MultiUser mode."
          ElseIf BooIsWriteOperation And BooRequiresStructureChange And WbTarget.ProtectStructure Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Target workbook '" & WbTarget.Name & "' has protected structure."
          ElseIf WbTarget.Windows.Count = 0& Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Target workbook '" & WbTarget.Name & "' has no active window."
          ElseIf Not WbTarget.Windows(1&).Visible Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Target workbook '" & WbTarget.Name & "' is currently hidden."
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let ResUtilFncValidateBookSafety = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' XSA SKYGUARD SAFETY SUITE :: LEVEL 2 - WORKSHEET PRE-IGNITION AUDITOR
' =======================================================================================

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Pre-ignition O(1) Worksheet environment auditor shared across
'                   Dumper, Recordset, and CRUD engines. Validates sheet object type,
'                   visibility, UserInterfaceOnly protection mode, and granular
'                   row/column structure permissions.
' Arguments:        WsTarget                  - Target Excel.Worksheet to audit
'                   BooIsWriteOperation       - True for INSERT/UPDATE/DELETE/DUMP; False for SELECT
'                   BooRequiresStructureChange- True when creating/resizing ListObjects
'                   StrErrorMsg               - ByRef output diagnostic message (English)
' Returns:          Boolean                   - True if Worksheet gives green light
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Created XSA SkyGuard Level 2 Sheet Auditor (Frost Atomic)
'----------------------------------------------------------
Public Function ResUtilFncValidateSheetSafety( _
     ByRef wsTarget As Excel.Worksheet, _
     ByVal BooIsWriteOperation As Boolean, _
     ByVal BooRequiresStructureChange As Boolean, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "ResUtilFncValidateSheetSafety"
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let booIsValid = True
     Let StrErrorMsg = VBA.vbNullString

     ' 1. WORKSHEET REFERENCE & VISIBILITY
     If wsTarget Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target worksheet reference is Nothing."
     ElseIf Not (TypeOf wsTarget Is Excel.Worksheet) Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target sheet is not a valid Worksheet object."
     ElseIf wsTarget.Visible <> xlSheetVisible Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target worksheet '" & wsTarget.Name & "' is hidden or very hidden."
     End If

     ' 2. CONTENT PROTECTION & USERINTERFACEONLY GRANULAR CHECK
     If booIsValid And BooIsWriteOperation Then
          If wsTarget.ProtectContents And (Not wsTarget.ProtectionMode) Then
               If BooRequiresStructureChange Then
                    If (Not wsTarget.Protection.AllowInsertingRows) Or (Not wsTarget.Protection.AllowDeletingRows) Then
                         Let booIsValid = False
                         Let StrErrorMsg = sFn & "-Error: Protected worksheet '" & wsTarget.Name & "' restricts row insertion/deletion."
                    End If
               End If
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let ResUtilFncValidateSheetSafety = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' XSA SKYGUARD SAFETY SUITE :: LEVEL 3 - RANGE & LISTOBJECT WRITE-TIME AUDITOR
' =======================================================================================

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Write-time O(1) Range & ListObject safety auditor shared across
'                   Dumper, Recordset, and CRUD engines. Enforces single-area guard,
'                   optional ListObject/CurrentRegion expansion + 1-row/1-col isolation
'                   gap, external SourceType block, ShowTotals & AutoFilter reporting,
'                   locked/merged/CSE/spill guards, formula evasion (RngOutSafeWrite)
'                   unless BooOverwriteFormulas = True, and optional data collision prompt.
' Arguments:        TargetRange               - Target Excel.Range to audit
'                   BooRequiresStructureChange- True when creating/resizing ListObjects
'                   BooCheckDataCollision     - True to audit non-empty cells (Dump/Insert)
'                   BooSilentOverwrite        - True to bypass interactive MsgBox prompt
'                   StrErrorMsg               - ByRef output diagnostic message (English)
'                   BooAutoDetectRegion       - Optional: expand to ListObject/CurrentRegion + 1x1 gap
'                   BooOverwriteFormulas      - Optional: True when OVERWRITE_FORMULAS_CELL(TRUE) is active
'                   BooOutHasAutoFilter       - Optional ByRef: True if table/sheet has active filter
'                   BooOutHasTotalsRow        - Optional ByRef: True if ListObject has ShowTotals = True
'                   BooOutHasFormulas         - Optional ByRef: True if range contains formula cells
'                   RngOutSafeWrite           - Optional ByRef: Sub-range excluding formulas when evading
' Returns:          Boolean                   - True if target range is safe to write
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Created XSA SkyGuard Level 3 Range Auditor (Frost Atomic)
'----------------------------------------------------------
Public Function ResUtilFncValidateRangeSafety( _
     ByRef TargetRange As Excel.Range, _
     ByVal BooRequiresStructureChange As Boolean, _
     ByVal BooCheckDataCollision As Boolean, _
     ByVal BooSilentOverwrite As Boolean, _
     ByRef StrErrorMsg As String, _
     Optional ByVal BooAutoDetectRegion As Boolean = False, _
     Optional ByVal BooOverwriteFormulas As Boolean = False, _
     Optional ByRef BooOutHasAutoFilter As Boolean = False, _
     Optional ByRef BooOutHasTotalsRow As Boolean = False, _
     Optional ByRef BooOutHasFormulas As Boolean = False, _
     Optional ByRef RngOutSafeWrite As Excel.Range = Nothing) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "ResUtilFncValidateRangeSafety"
     Dim wsTarget As Excel.Worksheet
     Dim rngAudit As Excel.Range
     Dim RngDataArea As Excel.Range
     Dim lstTarget As Excel.ListObject
     Dim lngResponse As Long
     Dim booHasSheetFilter As Boolean
     Dim booHasTableFilter As Boolean
     Dim booHasSpill As Boolean
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set wsTarget = Nothing
     Set rngAudit = Nothing
     Set RngDataArea = Nothing
     Set lstTarget = Nothing
     Set RngOutSafeWrite = Nothing
     Let booIsValid = True
     Let booHasSheetFilter = False
     Let booHasTableFilter = False
     Let booHasSpill = False
     Let BooOutHasAutoFilter = False
     Let BooOutHasTotalsRow = False
     Let BooOutHasFormulas = False
     Let StrErrorMsg = VBA.vbNullString
     Let lngResponse = 0&

     ' 1. TARGET RANGE REFERENCE & SINGLE-AREA GUARD
     If TargetRange Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target range reference is Nothing."
     ElseIf TargetRange.Areas.Count > 1& Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Multi-area target ranges are not supported."
     Else
          Set rngAudit = TargetRange
          Set wsTarget = rngAudit.Worksheet
     End If

     ' 2. OPTIONAL AUTO-REGION EXPANSION & 1-ROW/1-COL PERIMETER GAP AUDIT
     If booIsValid And BooAutoDetectRegion Then
          Set lstTarget = rngAudit.ListObject

          If Not lstTarget Is Nothing Then
               Set rngAudit = lstTarget.Range
          Else
               Set rngAudit = rngAudit.CurrentRegion
          End If

          Let booIsValid = res_atom__fnc_audit_perimeter_gap(rngAudit, wsTarget, StrErrorMsg)
     ElseIf booIsValid Then
          Set lstTarget = rngAudit.ListObject
     End If

     ' 3. LISTOBJECT SOURCE BINDING, TOTALS ROW & AUTOFILTER STATE DETECTION
     If booIsValid Then
          If Not lstTarget Is Nothing Then
               If lstTarget.SourceType <> xlSrcRange Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Target table '" & lstTarget.Name & "' is bound to an external data source."
               End If

               If booIsValid Then
                    Let BooOutHasTotalsRow = lstTarget.ShowTotals
                    If Not lstTarget.AutoFilter Is Nothing Then
                         Let booHasTableFilter = lstTarget.AutoFilter.FilterMode
                    End If
               End If
          End If

          Let booHasSheetFilter = wsTarget.FilterMode
          Let BooOutHasAutoFilter = (booHasTableFilter Or booHasSheetFilter)
     End If

     ' 4. CELL-LEVEL LOCKS ON PROTECTED SHEET (RESPECTING USERINTERFACEONLY)
     If booIsValid Then
          If wsTarget.ProtectContents And (Not wsTarget.ProtectionMode) Then
               If BooRequiresStructureChange Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Cannot modify table structure on protected worksheet '" & wsTarget.Name & "'."
               ElseIf VBA.IsNull(rngAudit.Locked) Or (rngAudit.Locked = True) Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Target range intersects locked cells on protected worksheet '" & wsTarget.Name & "'."
               End If
          End If
     End If

     ' 5. MERGED CELLS, LEGACY CSE ARRAYS & DYNAMIC SPILL COLLISION CHECK (O(1))
     If booIsValid Then
          If VBA.IsNull(rngAudit.MergeCells) Or (rngAudit.MergeCells = True) Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Target range intersects merged cells."
          ElseIf VBA.IsNull(rngAudit.HasArray) Or (rngAudit.HasArray = True) Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Target range intersects an existing CSE array formula."
          Else
               On Error Resume Next
               Let booHasSpill = (VBA.IsNull(rngAudit.HasSpill) Or (rngAudit.HasSpill = True))
               VBA.Err.Clear
               On Error GoTo EH

               If booHasSpill Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Target range intersects a dynamic spilled array formula."
               End If
          End If
     End If

     ' 6. FORMULA CELLS AUDIT & EVASION SUB-RANGE BUILDER (O(1))
     If booIsValid Then
          If Not lstTarget Is Nothing Then
               If Not lstTarget.DataBodyRange Is Nothing Then
                    Set RngDataArea = lstTarget.DataBodyRange
               Else
                    Set RngDataArea = rngAudit
               End If
          Else
               Set RngDataArea = rngAudit
          End If

          If VBA.IsNull(RngDataArea.HasFormula) Or (RngDataArea.HasFormula = True) Then
               Let BooOutHasFormulas = True

               If BooOverwriteFormulas Then
                    Set RngOutSafeWrite = RngDataArea
               Else
                    Let booIsValid = res_atom__fnc_extract_non_formula_range(RngDataArea, RngOutSafeWrite, StrErrorMsg)
               End If
          Else
               Let BooOutHasFormulas = False
               Set RngOutSafeWrite = RngDataArea
          End If
     End If

     ' 7. DATA COLLISION AUDIT & OPTIONAL OVERWRITE CONFIRMATION (O(1))
     If booIsValid And BooCheckDataCollision Then
          'Let RngOutSafeWrite.Interior.Color = VBA.ColorConstants.vbGreen
          If Application.WorksheetFunction.CountA(RngOutSafeWrite) > 0# Then
               If Not BooSilentOverwrite Then
                    Let lngResponse = VBA.MsgBox( _
                         "The target range already contains data. Do you wish to overwrite existing information?", _
                         vbYesNo + vbExclamation, _
                         "XSA SkyGuard :: - Data Collision Warning")
                    If lngResponse = vbNo Then
                         Let booIsValid = False
                         Let StrErrorMsg = sFn & "-Aborted: Operation cancelled by user due to data collision."
                    End If
               End If
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let ResUtilFncValidateRangeSafety = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Set lstTarget = Nothing
     Set RngDataArea = Nothing
     Set rngAudit = Nothing
     Set wsTarget = Nothing

     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function


'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Captures active AutoFilter criteria from a ListObject (or parent
'                   Worksheet) into a state Collection and clears all filters
'                   (ShowAllData) so CRUD operations can safely write to all rows.
' Arguments:        TargetRange: Range inside the target ListObject or Worksheet
'                   ColOutFilterState: ByRef Collection storing filter state arrays
'                   StrErrorMsg: ByRef diagnostic message on failure
' Returns:          Boolean: True if filter state was captured and cleared cleanly
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Created AutoFilter state snapshot & clear utility
'----------------------------------------------------------
Public Function ResUtilFncSuspendAutofilter( _
     ByRef TargetRange As Excel.Range, _
     ByRef ColOutFilterState As VBA.Collection, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "resUtilFncSuspendAutofilter"
     Dim afTarget As Excel.AutoFilter
     Dim fltItem As Excel.Filter
     Dim lstTarget As Excel.ListObject
     Dim wsTarget As Excel.Worksheet
     Dim vecFilterSnap(0& To 3&) As Variant
     Dim lngFieldIdx As Long
     Dim booHasOperator As Boolean
     Dim booHasCriteria2 As Boolean
     Dim booPass As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set afTarget = Nothing
     Set fltItem = Nothing
     Set lstTarget = Nothing
     Set wsTarget = Nothing
     Set ColOutFilterState = New VBA.Collection
     Let StrErrorMsg = VBA.vbNullString
     Let booPass = True

     If TargetRange Is Nothing Then
          Let booPass = False
          Let StrErrorMsg = sFn & "-Error: TargetRange is Nothing."
     End If

     If booPass Then
          Set wsTarget = TargetRange.Worksheet
          Set lstTarget = TargetRange.ListObject

          If Not lstTarget Is Nothing Then
               Set afTarget = lstTarget.AutoFilter
          Else
               Set afTarget = wsTarget.AutoFilter
          End If
     End If

     If booPass And (Not afTarget Is Nothing) Then
          If afTarget.FilterMode Then
               For lngFieldIdx = 1& To afTarget.Filters.Count
                    Set fltItem = afTarget.Filters.item(lngFieldIdx)

                    If fltItem.On Then
                         Let vecFilterSnap(0&) = lngFieldIdx
                         Let vecFilterSnap(1&) = fltItem.Criteria1

                         ' Operator and Criteria2 throw runtime error if single-value filter
                         On Error Resume Next
                         Let vecFilterSnap(2&) = fltItem.Operator
                         Let booHasOperator = (VBA.Err.Number = 0&)
                         VBA.Err.Clear

                         Let vecFilterSnap(3&) = fltItem.Criteria2
                         Let booHasCriteria2 = (VBA.Err.Number = 0&)
                         VBA.Err.Clear
                         On Error GoTo EH

                         If Not booHasOperator Then Let vecFilterSnap(2&) = Empty
                         If Not booHasCriteria2 Then Let vecFilterSnap(3&) = Empty

                         Call ColOutFilterState.Add(vecFilterSnap)
                    End If
               Next lngFieldIdx

               Call afTarget.ShowAllData
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booPass = False
     Let ResUtilFncSuspendAutofilter = booPass

     ' CLEANUP ZONE ---------------------------------------------
     Set fltItem = Nothing
     Set afTarget = Nothing
     Set lstTarget = Nothing
     Set wsTarget = Nothing
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Reapplies previously captured AutoFilter criteria from
'                   ColFilterState back onto the target ListObject or Worksheet.
' Arguments:        TargetRange: Range inside the target ListObject or Worksheet
'                   ColFilterState: Collection captured by res_util__fnc_suspend_autofilter
'                   StrErrorMsg: ByRef diagnostic message on failure
' Returns:          Boolean: True if all filters were restored cleanly
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Created AutoFilter state restore utility
'----------------------------------------------------------
Public Function ResUtilFncRestoreAutofilter( _
     ByRef TargetRange As Excel.Range, _
     ByRef colFilterState As VBA.Collection, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "ResUtilFncRestoreAutofilter"
     Dim rngFilterBase As Excel.Range
     Dim lstTarget As Excel.ListObject
     Dim wsTarget As Excel.Worksheet
     Dim varSnap As Variant
     Dim lngFieldIdx As Long
     Dim booPass As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set rngFilterBase = Nothing
     Set lstTarget = Nothing
     Set wsTarget = Nothing
     Let StrErrorMsg = VBA.vbNullString
     Let booPass = True

     If TargetRange Is Nothing Then
          Let booPass = False
          Let StrErrorMsg = sFn & "-Error: TargetRange is Nothing."
     ElseIf colFilterState Is Nothing Then
          Let booPass = False
          Let StrErrorMsg = sFn & "-Error: ColFilterState collection is Nothing."
     End If

     If booPass And (colFilterState.Count > 0&) Then
          Set wsTarget = TargetRange.Worksheet
          Set lstTarget = TargetRange.ListObject

          If Not lstTarget Is Nothing Then
               Set rngFilterBase = lstTarget.Range
          ElseIf Not wsTarget.AutoFilter Is Nothing Then
               Set rngFilterBase = wsTarget.AutoFilter.Range
          Else
               Let booPass = False
               Let StrErrorMsg = sFn & "-Error: Target sheet no longer has an AutoFilter range."
          End If

          If booPass Then
               For Each varSnap In colFilterState
                    Let lngFieldIdx = VBA.CLng(varSnap(0&))

                    If (Not VBA.IsEmpty(varSnap(2&))) And (Not VBA.IsEmpty(varSnap(3&))) Then
                         Call rngFilterBase.AutoFilter( _
                              Field:=lngFieldIdx, _
                              Criteria1:=varSnap(1&), _
                              Operator:=VBA.CLng(varSnap(2&)), _
                              Criteria2:=varSnap(3&))
                    ElseIf Not VBA.IsEmpty(varSnap(2&)) Then
                         Call rngFilterBase.AutoFilter( _
                              Field:=lngFieldIdx, _
                              Criteria1:=varSnap(1&), _
                              Operator:=VBA.CLng(varSnap(2&)))
                    Else
                         Call rngFilterBase.AutoFilter( _
                              Field:=lngFieldIdx, _
                              Criteria1:=varSnap(1&))
                    End If
               Next varSnap
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booPass = False
     Let ResUtilFncRestoreAutofilter = booPass

     ' CLEANUP ZONE ---------------------------------------------
     Set rngFilterBase = Nothing
     Set lstTarget = Nothing
     Set wsTarget = Nothing
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' XSA SKYGUARD SAFETY SUITE :: LISTOBJECT TOTALS ROW SUSPEND & RESTORE
' =======================================================================================

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Captures a lossless 4-attribute snapshot per ListColumn
'                   (Column Name, TotalsCalculation, Formula/Literal, NumberFormat)
'                   into ColOutTotalsState and sets ShowTotals = False before write/resize.
' Arguments:        TargetRange       - Range inside the target ListObject
'                   ColOutTotalsState - ByRef Collection storing 4-element state arrays
'                   StrErrorMsg       - ByRef diagnostic message on failure
' Returns:          Boolean           - True if Totals row was captured and suspended cleanly
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Upgraded to lossless 4-attribute snapshot (Frost Atomic)
'----------------------------------------------------------
Public Function ResUtilFncSuspendTotalsRow( _
     ByRef TargetRange As Excel.Range, _
     ByRef ColOutTotalsState As VBA.Collection, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "ResUtilFncSuspendTotalsRow"
     Dim lstTarget As Excel.ListObject
     Dim colItem As Excel.ListColumn
     Dim vecTotalSnap(0& To 3&) As Variant
     Dim booPass As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set lstTarget = Nothing
     Set colItem = Nothing
     Set ColOutTotalsState = New VBA.Collection
     Let StrErrorMsg = VBA.vbNullString
     Let booPass = True

     If TargetRange Is Nothing Then
          Let booPass = False
          Let StrErrorMsg = sFn & "-Error: TargetRange is Nothing."
     Else
          Set lstTarget = TargetRange.ListObject
     End If

     If booPass And (Not lstTarget Is Nothing) Then
          If lstTarget.ShowTotals Then
               For Each colItem In lstTarget.ListColumns
                    Let vecTotalSnap(0&) = colItem.Name
                    Let vecTotalSnap(1&) = colItem.TotalsCalculation
                    Let vecTotalSnap(2&) = colItem.Total.Formula
                    Let vecTotalSnap(3&) = colItem.Total.NumberFormat

                    Call ColOutTotalsState.Add(vecTotalSnap)
               Next colItem

               Let lstTarget.ShowTotals = False
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booPass = False
     Let ResUtilFncSuspendTotalsRow = booPass

     ' CLEANUP ZONE ---------------------------------------------
     Set colItem = Nothing
     Set lstTarget = Nothing
     Erase vecTotalSnap
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Re-enables ShowTotals = True on the target ListObject and restores
'                   standard calculations, custom formulas, static labels, and
'                   NumberFormats matched by Column Name (immune to column reordering).
' Arguments:        TargetRange    - Range inside the target ListObject
'                   ColTotalsState - Collection captured by ResUtilFncSuspendTotalsRow
'                   StrErrorMsg    - ByRef diagnostic message on failure
' Returns:          Boolean        - True if Totals row was restored cleanly
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Upgraded to lossless name-matched restore (Frost Atomic)
'----------------------------------------------------------
Public Function ResUtilFncRestoreTotalsRow( _
     ByRef TargetRange As Excel.Range, _
     ByRef colTotalsState As VBA.Collection, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "ResUtilFncRestoreTotalsRow"
     Dim lstTarget As Excel.ListObject
     Dim colItem As Excel.ListColumn
     Dim varSnap As Variant
     Dim strColName As String
     Dim lngCalcType As Excel.XlTotalsCalculation
     Dim booPass As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set lstTarget = Nothing
     Set colItem = Nothing
     Let StrErrorMsg = VBA.vbNullString
     Let booPass = True

     If TargetRange Is Nothing Then
          Let booPass = False
          Let StrErrorMsg = sFn & "-Error: TargetRange is Nothing."
     ElseIf colTotalsState Is Nothing Then
          Let booPass = False
          Let StrErrorMsg = sFn & "-Error: ColTotalsState collection is Nothing."
     Else
          Set lstTarget = TargetRange.ListObject
     End If

     If booPass And (Not lstTarget Is Nothing) And (colTotalsState.Count > 0&) Then
          Let lstTarget.ShowTotals = True

          For Each varSnap In colTotalsState
               Let strColName = VBA.CStr(varSnap(0&))
               Let lngCalcType = VBA.CLng(varSnap(1&))

               Set colItem = Nothing
               On Error Resume Next
               Set colItem = lstTarget.ListColumns.item(strColName)
               VBA.Err.Clear
               On Error GoTo EH

               If Not colItem Is Nothing Then
                    If (lngCalcType <> xlTotalsCalculationCustom) And (lngCalcType <> xlTotalsCalculationNone) Then
                         Let colItem.TotalsCalculation = lngCalcType
                    Else
                         If lngCalcType = xlTotalsCalculationNone Then
                              Let colItem.TotalsCalculation = xlTotalsCalculationNone
                         End If
                         Let colItem.Total.Formula = varSnap(2&)
                    End If

                    Let colItem.Total.NumberFormat = VBA.CStr(varSnap(3&))
               End If
          Next varSnap
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booPass = False
     Let ResUtilFncRestoreTotalsRow = booPass

     ' CLEANUP ZONE ---------------------------------------------
     Set colItem = Nothing
     Set lstTarget = Nothing
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Audits a 1-row and 1-column isolation perimeter around RngCore
'                   in O(1) using WorksheetFunction.CountA to ensure no adjacent
'                   user data will collide or merge into the target region.
' Arguments:        RngCore     - Expanded target Excel.Range (ListObject or CurrentRegion)
'                   WsTarget    - Parent Excel.Worksheet
'                   StrErrorMsg - ByRef diagnostic message if perimeter is breached
' Returns:          Boolean     - True if 1-cell perimeter gap is completely empty
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Created O(1) perimeter isolation gap auditor
'----------------------------------------------------------
Private Function res_atom__fnc_audit_perimeter_gap( _
     ByRef RngCore As Excel.Range, _
     ByRef wsTarget As Excel.Worksheet, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "res_atom__fnc_audit_perimeter_gap"
     Dim rngBorder As Excel.Range
     Dim lngTopRow As Long
     Dim lngBottomRow As Long
     Dim lngLeftCol As Long
     Dim lngRightCol As Long
     Dim lngGapTop As Long
     Dim lngGapBottom As Long
     Dim lngGapLeft As Long
     Dim lngGapRight As Long
     Dim lngMaxRows As Long
     Dim lngMaxCols As Long
     Dim booIsClean As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set rngBorder = Nothing
     Let booIsClean = True
     Let lngTopRow = RngCore.Row
     Let lngBottomRow = lngTopRow + RngCore.Rows.Count - 1&
     Let lngLeftCol = RngCore.Column
     Let lngRightCol = lngLeftCol + RngCore.Columns.Count - 1&
     Let lngMaxRows = wsTarget.Rows.Count
     Let lngMaxCols = wsTarget.Columns.Count

     Let lngGapTop = IIf(lngTopRow > 1&, lngTopRow - 1&, 1&)
     Let lngGapBottom = IIf(lngBottomRow < lngMaxRows, lngBottomRow + 1&, lngMaxRows)
     Let lngGapLeft = IIf(lngLeftCol > 1&, lngLeftCol - 1&, 1&)
     Let lngGapRight = IIf(lngRightCol < lngMaxCols, lngRightCol + 1&, lngMaxCols)

     ' 1. Top perimeter row (if RngCore is not touching row 1)
     If lngTopRow > 1& Then
          Set rngBorder = wsTarget.Range(wsTarget.Cells(lngGapTop, lngGapLeft), wsTarget.Cells(lngGapTop, lngGapRight))
          If Application.WorksheetFunction.CountA(rngBorder) > 0# Then
               Let booIsClean = False
               Let StrErrorMsg = sFn & "-Error: Perimeter breach above target region (row " & VBA.CStr(lngGapTop) & ")."
          End If
     End If

     ' 2. Bottom perimeter row (if RngCore is not touching bottom sheet edge)
     If booIsClean And (lngBottomRow < lngMaxRows) Then
          Set rngBorder = wsTarget.Range(wsTarget.Cells(lngGapBottom, lngGapLeft), wsTarget.Cells(lngGapBottom, lngGapRight))
          If Application.WorksheetFunction.CountA(rngBorder) > 0# Then
               Let booIsClean = False
               Let StrErrorMsg = sFn & "-Error: Perimeter breach below target region (row " & VBA.CStr(lngGapBottom) & ")."
          End If
     End If

     ' 3. Left perimeter column (if RngCore is not touching column A)
     If booIsClean And (lngLeftCol > 1&) Then
          Set rngBorder = wsTarget.Range(wsTarget.Cells(lngTopRow, lngGapLeft), wsTarget.Cells(lngBottomRow, lngGapLeft))
          If Application.WorksheetFunction.CountA(rngBorder) > 0# Then
               Let booIsClean = False
               Let StrErrorMsg = sFn & "-Error: Perimeter breach to the left of target region (col " & VBA.CStr(lngGapLeft) & ")."
          End If
     End If

     ' 4. Right perimeter column (if RngCore is not touching right sheet edge)
     If booIsClean And (lngRightCol < lngMaxCols) Then
          Set rngBorder = wsTarget.Range(wsTarget.Cells(lngTopRow, lngGapRight), wsTarget.Cells(lngBottomRow, lngGapRight))
          If Application.WorksheetFunction.CountA(rngBorder) > 0# Then
               Let booIsClean = False
               Let StrErrorMsg = sFn & "-Error: Perimeter breach to the right of target region (col " & VBA.CStr(lngGapRight) & ")."
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsClean = False
     Let res_atom__fnc_audit_perimeter_gap = booIsClean

     ' CLEANUP ZONE ---------------------------------------------
     Set rngBorder = Nothing
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

'----------------------------------------------------------
' FUNCTION/PROCEDURE INFORMATION ZONE
' Comments:         Builds a formula-free sub-range (Union of Constants + Blanks) in O(1)
'                   so write operations evade formula cells without overwriting them.
' Arguments:        RngDataArea    - Target data body Excel.Range to inspect
'                   RngOutWritable - ByRef output sub-range containing only non-formula cells
'                   StrErrorMsg    - ByRef diagnostic message if 100% of range is formulas
' Returns:          Boolean        - True if at least one writable non-formula cell exists
'----------------------------------------------------------
' Date         Developer      Action
'----------------------------------------------------------
' 29/11/26     Roccou         Created
' 29/11/26     Gemini         Created O(1) formula-evasion sub-range extractor
'----------------------------------------------------------
Private Function res_atom__fnc_extract_non_formula_range( _
     ByRef RngDataArea As Excel.Range, _
     ByRef RngOutWritable As Excel.Range, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "res_atom__fnc_extract_non_formula_range"
     Dim rngConstants As Excel.Range
     Dim rngBlanks As Excel.Range
     Dim booHasSafeCells As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set rngConstants = Nothing
     Set rngBlanks = Nothing
     Set RngOutWritable = Nothing
     Let booHasSafeCells = True

     ' SpecialCells throws runtime error 1004 if no cells of that type exist
     On Error Resume Next
     Set rngConstants = RngDataArea.SpecialCells(xlCellTypeConstants)
     VBA.Err.Clear
     Set rngBlanks = RngDataArea.SpecialCells(xlCellTypeBlanks)
     VBA.Err.Clear
     On Error GoTo EH

     If (Not rngConstants Is Nothing) And (Not rngBlanks Is Nothing) Then
          Set RngOutWritable = Application.Union(rngConstants, rngBlanks)
     ElseIf Not rngConstants Is Nothing Then
          Set RngOutWritable = rngConstants
     ElseIf Not rngBlanks Is Nothing Then
          Set RngOutWritable = rngBlanks
     Else
          Let booHasSafeCells = False
          Let StrErrorMsg = sFn & "-Error: All cells in target range contain formulas and OVERWRITE_FORMULAS_CELL(TRUE) is not active."
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booHasSafeCells = False
     Let res_atom__fnc_extract_non_formula_range = booHasSafeCells

     ' CLEANUP ZONE ---------------------------------------------
     Set rngConstants = Nothing
     Set rngBlanks = Nothing
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' 0. STRATEGY PHASE 0: INDEX, KEY & TABLE NAME RESOLVERS (STATELESS)
' =======================================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless Phase 0A resolver that parses and validates user-requested
'               recordset indices or collection keys (supports empty string for all,
'               comma-separated items, hyphen ranges like "3-5", mixed expressions
'               "1-3, 5, 9", or collection keys) into a deduplicated 1-based Variant
'               array under Frost Atomic flat cascade flow (zero Exit*, zero external
'               dependencies, Boolean storage flag).
' Arguments:    ColRecordsets           - Source VBA.Collection of XSARecordset objects
'               ArrStructureRecordsets  - Source 1-based array of TXSARecordset UDTs
'               LngStructureCount       - Active count of valid UDT items in array
'               BooAsObjectOrStructure  - True for Collection mode, False for UDT mode
'               RecordsetIndices        - Raw user index/key specification string
'               VecResolvedKeys         - ByRef output 1-based Variant array of keys/indices
'               LngResolvedCount        - ByRef output count of resolved items
'               StrErrorMsg             - ByRef output descriptive error message string
' Returns:      Boolean                 - True if all requested indices/keys are valid
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix, Boolean flag, native Split
'----------------------------------------------------------
Private Function dump_util__fnc_resolve_target_indices( _
     ByRef ColRecordsets As VBA.Collection, _
     ByRef ArrStructureRecordsets() As TXSARecordset, _
     ByVal LngStructureCount As Long, _
     ByVal BooAsObjectOrStructure As Boolean, _
     ByVal RecordsetIndices As String, _
     ByRef vecResolvedKeys As Variant, _
     ByRef lngResolvedCount As Long, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_resolve_target_indices"
     Const C_STR_COMMA As String = ","
     Const C_STR_HYPHEN As String = "-"

     Dim arrTokens() As String
     Dim varSeenDict As Variant
     Dim varProbeItem As Variant
     Dim vecKeysTemp() As Variant
     Dim strCleanSpec As String
     Dim strToken As String
     Dim strLeftPart As String
     Dim strRightPart As String
     Dim strNormKey As String

     Dim booIsValid As Boolean
     Dim booHasHyphen As Boolean
     Dim lngMaxAvailable As Long
     Dim lngTokIdx As Long
     Dim lngHyphenPos As Long
     Dim lngRangeStart As Long
     Dim lngRangeEnd As Long
     Dim lngIdxCursor As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set varProbeItem = Nothing
     Let vecResolvedKeys = Empty
     Let lngResolvedCount = 0&
     Let StrErrorMsg = VBA.vbNullString
     Let strCleanSpec = VBA.Trim$(RecordsetIndices)
     Let booIsValid = True
     Let lngMaxAvailable = 0&

     ' 1. INITIAL GUARD VALIDATION ON SOURCE CONTAINER
     If BooAsObjectOrStructure Then
          If ColRecordsets Is Nothing Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Recordsets collection reference is Nothing."
          ElseIf ColRecordsets.Count = 0& Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Recordsets collection is empty."
          Else
               Let lngMaxAvailable = ColRecordsets.Count
          End If
     Else
          If LngStructureCount <= 0& Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Recordsets structure array is empty."
          Else
               Let lngMaxAvailable = LngStructureCount
          End If
     End If

     ' 2. RESOLVE ALL ITEMS WHEN SPEC IS EMPTY (FULL BATCH MODE)
     If booIsValid Then
          If VBA.Len(strCleanSpec) = 0& Then
               ReDim vecKeysTemp(1& To lngMaxAvailable)
               For lngIdxCursor = 1& To lngMaxAvailable
                    Let vecKeysTemp(lngIdxCursor) = lngIdxCursor
               Next lngIdxCursor
               Let lngResolvedCount = lngMaxAvailable
               Let vecResolvedKeys = vecKeysTemp
          Else

               ' 3. INITIALIZE NATIVE DICTIONARY & SPLIT COMMA TOKENS
               Let varSeenDict = res_util__fnc_create_native_dict(StrErrorMsg)
               If VBA.Len(StrErrorMsg) > 0& Then Let booIsValid = False

               If booIsValid Then
                    Let arrTokens = VBA.Split(strCleanSpec, C_STR_COMMA)
               End If

               ' 4. EVALUATE EACH TOKEN (HYPHEN RANGE, NUMERIC INDEX, OR COLLECTION KEY)
               If booIsValid Then
                    For lngTokIdx = LBound(arrTokens) To UBound(arrTokens)
                         If booIsValid Then
                              Let strToken = VBA.Trim$(arrTokens(lngTokIdx))
                              If VBA.Len(strToken) = 0& Then
                                   Let booIsValid = False
                                   Let StrErrorMsg = sFn & "-Error: Empty index token detected near ',' in '" & RecordsetIndices & "'."
                              Else
                                   Let lngHyphenPos = VBA.InStr(2&, strToken, C_STR_HYPHEN)
                                   Let booHasHyphen = (lngHyphenPos > 0&)

                                   If booHasHyphen Then
                                        Let strLeftPart = VBA.Trim$(VBA.Left$(strToken, lngHyphenPos - 1&))
                                        Let strRightPart = VBA.Trim$(VBA.Mid$(strToken, lngHyphenPos + 1&))

                                        If (Not VBA.IsNumeric(strLeftPart)) Or (Not VBA.IsNumeric(strRightPart)) Or _
                                           (VBA.InStr(1&, strRightPart, C_STR_HYPHEN) > 0&) Then
                                             Let booIsValid = False
                                             Let StrErrorMsg = sFn & "-Error: Invalid index range syntax '" & strToken & "'."
                                        Else
                                             Let lngRangeStart = VBA.CLng(strLeftPart)
                                             Let lngRangeEnd = VBA.CLng(strRightPart)

                                             If (lngRangeStart < 1&) Or (lngRangeEnd > lngMaxAvailable) Or (lngRangeStart > lngRangeEnd) Then
                                                  Let booIsValid = False
                                                  Let StrErrorMsg = sFn & "-Error: Index range '" & strToken & "' is out of bounds (1.." & VBA.CStr(lngMaxAvailable) & ")."
                                             Else
                                                  For lngIdxCursor = lngRangeStart To lngRangeEnd
                                                       Let strNormKey = "IDX:" & VBA.CStr(lngIdxCursor)
                                                       If Not res_util__fnc_native_dict_exists(varSeenDict, strNormKey, StrErrorMsg) Then
                                                            Call res_util__prc_native_dict_set(varSeenDict, strNormKey, True, StrErrorMsg)
                                                            Let lngResolvedCount = lngResolvedCount + 1&
                                                            ReDim Preserve vecKeysTemp(1& To lngResolvedCount)
                                                            Let vecKeysTemp(lngResolvedCount) = lngIdxCursor
                                                       End If
                                                  Next lngIdxCursor
                                             End If
                                        End If

                                   ElseIf VBA.IsNumeric(strToken) Then
                                        Let lngIdxCursor = VBA.CLng(strToken)
                                        If (lngIdxCursor < 1&) Or (lngIdxCursor > lngMaxAvailable) Then
                                             Let booIsValid = False
                                             Let StrErrorMsg = sFn & "-Error: Recordset index " & VBA.CStr(lngIdxCursor) & " does not exist (valid: 1.." & VBA.CStr(lngMaxAvailable) & ")."
                                        Else
                                             Let strNormKey = "IDX:" & VBA.CStr(lngIdxCursor)
                                             If Not res_util__fnc_native_dict_exists(varSeenDict, strNormKey, StrErrorMsg) Then
                                                  Call res_util__prc_native_dict_set(varSeenDict, strNormKey, True, StrErrorMsg)
                                                  Let lngResolvedCount = lngResolvedCount + 1&
                                                  ReDim Preserve vecKeysTemp(1& To lngResolvedCount)
                                                  Let vecKeysTemp(lngResolvedCount) = lngIdxCursor
                                             End If
                                        End If

                                   ElseIf BooAsObjectOrStructure Then
                                        On Error Resume Next
                                        Set varProbeItem = ColRecordsets(strToken)
                                        Let booIsValid = (VBA.Err.Number = 0&)
                                        Call VBA.Err.Clear
                                        On Error GoTo EH

                                        If Not booIsValid Then
                                             Let StrErrorMsg = sFn & "-Error: Collection key '" & strToken & "' was not found in recordsets collection."
                                        Else
                                             Let strNormKey = "KEY:" & VBA.UCase$(strToken)
                                             If Not res_util__fnc_native_dict_exists(varSeenDict, strNormKey, StrErrorMsg) Then
                                                  Call res_util__prc_native_dict_set(varSeenDict, strNormKey, True, StrErrorMsg)
                                                  Let lngResolvedCount = lngResolvedCount + 1&
                                                  ReDim Preserve vecKeysTemp(1& To lngResolvedCount)
                                                  Let vecKeysTemp(lngResolvedCount) = strToken
                                             End If
                                        End If
                                   Else
                                        Let booIsValid = False
                                        Let StrErrorMsg = sFn & "-Error: String key '" & strToken & "' is not supported when SelectType is Structure."
                                   End If
                              End If
                         End If
                    Next lngTokIdx

                    If booIsValid Then
                         If lngResolvedCount > 0& Then
                              Let vecResolvedKeys = vecKeysTemp
                         Else
                              Let booIsValid = False
                              Let StrErrorMsg = sFn & "-Error: No valid recordset indices were resolved."
                         End If
                    End If
               End If
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_util__fnc_resolve_target_indices = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Set varProbeItem = Nothing
     Let varSeenDict = Empty
     Erase arrTokens
     Erase vecKeysTemp
     Let strCleanSpec = VBA.vbNullString
     Let strToken = VBA.vbNullString
     Let strLeftPart = VBA.vbNullString
     Let strRightPart = VBA.vbNullString
     Let strNormKey = VBA.vbNullString
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless Phase 0B resolver that parses and validates custom
'               ListObject base names aligned 1:1 with resolved Phase 0A recordset
'               keys under Frost Atomic flat cascade flow (zero Exit*, native
'               VBA.Split):
'               1. Empty string ("") -> vbNullString (uses recordset metadata/default)
'               2. Hyphen token ("-") -> "XSAReport" (forces system generic name)
'               3. Single name ("tbl_cool") -> broadcasts base name to all items
'               4. Comma-separated list ("tbl_a, tbl_b, -, tbl_1") -> maps per
'                  position, validating every explicit name against Excel rules.
' Arguments:    StrNamesSpec      - Raw user ListObject names specification string
'               LngResolvedCount  - Number of resolved recordsets from Phase 0A
'               VecResolvedNames  - ByRef output 1-based String array (1..K)
'               StrErrorMsg       - ByRef output descriptive error message string
' Returns:      Boolean           - True if all explicit table names are valid
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix + native VBA.Split
'----------------------------------------------------------
Private Function dump_util__fnc_resolve_table_names( _
     ByVal StrNamesSpec As String, _
     ByVal lngResolvedCount As Long, _
     ByRef vecResolvedNames As Variant, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_resolve_table_names"
     Const C_STR_COMMA As String = ","
     Const C_STR_GENERIC_TOKEN As String = "-"
     Const C_STR_SYSTEM_PREFIX As String = "XSAReport"

     Dim arrTokens() As String
     Dim vecNamesTemp() As String
     Dim strCleanSpec As String
     Dim strToken As String
     Dim strValidationErr As String

     Dim booIsValid As Boolean
     Dim lngTokenLb As Long
     Dim lngTokenUb As Long
     Dim lngTokenCount As Long
     Dim lngIdx As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let vecResolvedNames = Empty
     Let StrErrorMsg = VBA.vbNullString
     Let strValidationErr = VBA.vbNullString
     Let strCleanSpec = VBA.Trim$(StrNamesSpec)
     Let booIsValid = True
     Let lngTokenLb = 0&
     Let lngTokenUb = -1&
     Let lngTokenCount = 0&
     Let lngIdx = 0&

     ' 1. INITIAL GUARD VALIDATION
     If lngResolvedCount <= 0& Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Resolved recordset count must be greater than zero."
     End If

     ' 2. ALLOCATE OUTPUT NAME VECTOR & HANDLE EMPTY SPECIFICATION
     If booIsValid Then
          ReDim vecNamesTemp(1& To lngResolvedCount)
          For lngIdx = 1& To lngResolvedCount
               Let vecNamesTemp(lngIdx) = VBA.vbNullString
          Next lngIdx

          If VBA.Len(strCleanSpec) = 0& Then
               Let vecResolvedNames = vecNamesTemp
          Else
               ' 3. SPLIT COMMA-SEPARATED TOKENS NATIVELY & EVALUATE MODE
               Let arrTokens = VBA.Split(strCleanSpec, C_STR_COMMA)
               Let lngTokenLb = LBound(arrTokens)
               Let lngTokenUb = UBound(arrTokens)
               Let lngTokenCount = lngTokenUb - lngTokenLb + 1&

               ' 3a. Single token without commas -> broadcast to all items
               If lngTokenCount = 1& Then
                    Let strToken = VBA.Trim$(arrTokens(lngTokenLb))
                    If strToken = C_STR_GENERIC_TOKEN Then
                         For lngIdx = 1& To lngResolvedCount
                              Let vecNamesTemp(lngIdx) = C_STR_SYSTEM_PREFIX
                         Next lngIdx
                    ElseIf VBA.Len(strToken) > 0& Then
                         If Not res_atom__fnc_is_valid_excel_table_name(strToken, strValidationErr) Then
                              Let booIsValid = False
                              Let StrErrorMsg = sFn & "-Error: Invalid ListObject name '" & strToken & "'. " & strValidationErr
                         Else
                              For lngIdx = 1& To lngResolvedCount
                                   Let vecNamesTemp(lngIdx) = strToken
                              Next lngIdx
                         End If
                    End If
               Else
                    ' 3b. Positional comma list -> validate and map up to LngResolvedCount
                    For lngIdx = 1& To lngResolvedCount
                         If booIsValid And (lngIdx <= lngTokenCount) Then
                              Let strToken = VBA.Trim$(arrTokens(lngTokenLb + lngIdx - 1&))
                              If strToken = C_STR_GENERIC_TOKEN Then
                                   Let vecNamesTemp(lngIdx) = C_STR_SYSTEM_PREFIX
                              ElseIf VBA.Len(strToken) > 0& Then
                                   If Not res_atom__fnc_is_valid_excel_table_name(strToken, strValidationErr) Then
                                        Let booIsValid = False
                                        Let StrErrorMsg = sFn & "-Error: Invalid ListObject name at position " & VBA.CStr(lngIdx) & " ('" & strToken & "'). " & strValidationErr
                                   Else
                                        Let vecNamesTemp(lngIdx) = strToken
                                   End If
                              End If
                         End If
                    Next lngIdx
               End If

               If booIsValid Then
                    Let vecResolvedNames = vecNamesTemp
               End If
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_util__fnc_resolve_table_names = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Erase arrTokens
     Erase vecNamesTemp
     Let strCleanSpec = VBA.vbNullString
     Let strToken = VBA.vbNullString
     Let strValidationErr = VBA.vbNullString
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless DRY payload extractor that retrieves matrix data,
'               empty state, suggested ListObject name, and optional object
'               reference from either ColRecordsets (BooAsObjectOrStructure=True)
'               or ArrStructureRecordsets (BooAsObjectOrStructure=False) under
'               Frost Atomic flat cascade flow (zero Exit*).
' Arguments:    ColRecordsets           - Source VBA.Collection of XSARecordset objects
'               ArrStructureRecordsets  - Source 1-based array of TXSARecordset UDTs
'               LngStructureCount       - Active count of valid UDT items in array
'               BooAsObjectOrStructure  - True for Collection mode, False for UDT mode
'               VarItemKey              - 1-based Long index or String collection key
'               VecMatrixOut            - ByRef output 2D Variant matrix
'               BooIsEmptyOut           - ByRef output Boolean indicating empty recordset
'               StrTableNameOut         - ByRef output preferred table name from metadata
'               ObjRecordsetOut         - ByRef output XSARecordset ref (Nothing if UDT)
'               StrErrorMsg             - ByRef output descriptive error message string
' Returns:      Boolean                 - True if payload extraction succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix + Boolean storage flag
'----------------------------------------------------------
Private Function dump_util__fnc_get_recordset_payload( _
     ByRef ColRecordsets As VBA.Collection, _
     ByRef ArrStructureRecordsets() As TXSARecordset, _
     ByVal LngStructureCount As Long, _
     ByVal BooAsObjectOrStructure As Boolean, _
     ByVal VarItemKey As Variant, _
     ByRef vecMatrixOut As Variant, _
     ByRef BooIsEmptyOut As Boolean, _
     ByRef StrTableNameOut As String, _
     ByRef ObjRecordsetOut As XSARecordset, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_get_recordset_payload"
     Dim booIsValid As Boolean
     Dim lngIndex As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set ObjRecordsetOut = Nothing
     Let vecMatrixOut = Empty
     Let BooIsEmptyOut = True
     Let StrTableNameOut = VBA.vbNullString
     Let StrErrorMsg = VBA.vbNullString
     Let booIsValid = True
     Let lngIndex = 0&

     ' 1. EXTRACT PAYLOAD FROM OBJECT COLLECTION (BooAsObjectOrStructure = True)
     If booIsValid And BooAsObjectOrStructure Then
          Set ObjRecordsetOut = ColRecordsets(VarItemKey)
          If ObjRecordsetOut Is Nothing Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Recordset instance at '" & VBA.CStr(VarItemKey) & "' is Nothing."
          Else
               Let vecMatrixOut = ObjRecordsetOut.DataMatrix
               Let BooIsEmptyOut = ObjRecordsetOut.IsEmptyMatrix
               If VBA.Len(VBA.Trim$(ObjRecordsetOut.TableNameListObject)) > 0& Then
                    Let StrTableNameOut = VBA.Trim$(ObjRecordsetOut.TableNameListObject)
               Else
                    Let StrTableNameOut = VBA.Trim$(ObjRecordsetOut.TableName)
               End If
          End If
     End If

     ' 2. EXTRACT PAYLOAD FROM UDT STRUCTURE ARRAY (BooAsObjectOrStructure = False)
     If booIsValid And (Not BooAsObjectOrStructure) Then
          Let lngIndex = VBA.CLng(VarItemKey)
          If (lngIndex < 1&) Or (lngIndex > LngStructureCount) Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Structure index " & VBA.CStr(lngIndex) & " is out of valid range."
          Else
               Let vecMatrixOut = ArrStructureRecordsets(lngIndex).DataMatrix
               Let BooIsEmptyOut = ArrStructureRecordsets(lngIndex).IsEmptyMatrix
               If VBA.Len(VBA.Trim$(ArrStructureRecordsets(lngIndex).TableNameListObject)) > 0& Then
                    Let StrTableNameOut = VBA.Trim$(ArrStructureRecordsets(lngIndex).TableNameListObject)
               Else
                    Let StrTableNameOut = VBA.Trim$(ArrStructureRecordsets(lngIndex).TableName)
               End If
          End If
     End If

     ' 3. VERIFY THAT EXTRACTED MATRIX IS A VALID 2D ARRAY
     If booIsValid Then
          If Not VBA.IsArray(vecMatrixOut) Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Recordset payload at '" & VBA.CStr(VarItemKey) & "' does not contain a valid matrix."
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_util__fnc_get_recordset_payload = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     If Not booIsValid Then
          Set ObjRecordsetOut = Nothing
          Let vecMatrixOut = Empty
     End If
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' 1. STRATEGY PHASE 1: FOOTPRINT & GEOMETRY CALCULATOR (STATELESS)
' =======================================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Accumulates the bounding row and column footprint contribution
'               of a single resolved matrix based on empty state, header rendering
'               rules, ListObject mode, and stacking orientation (Frost Atomic).
' Arguments:    LngMatRows          - Input matrix row count
'               LngMatCols          - Input matrix column count
'               LngRenderedCount    - ByRef accumulator of valid rendered blocks
'               LngTotalRows        - ByRef accumulator of total footprint rows
'               LngTotalCols        - ByRef accumulator of total footprint columns
'               BooIsEmpty          - True if source recordset contains zero data rows
'               BooAsListObject     - True if dumping as Excel ListObject (forces headers)
'               BooIncludeHeaders   - True to render header row in raw range mode
'               BooVerticalStack    - True for vertical stacking, False for horizontal
'               StrErrorMsg         - ByRef output descriptive error message string
' Returns:      Boolean             - True if single-matrix footprint accumulation succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix + xsa_core__prc_error_raise
'----------------------------------------------------------
Private Function dump_util__fnc_calculate_batch_footprint_single( _
     ByVal lngMatRows As Long, _
     ByVal lngMatCols As Long, _
     ByRef lngRenderedCount As Long, _
     ByRef lngTotalRows As Long, _
     ByRef lngTotalCols As Long, _
     ByVal BooIsEmpty As Boolean, _
     ByVal BooAsListObject As Boolean, _
     ByVal BooIncludeHeaders As Boolean, _
     ByVal BooVerticalStack As Boolean, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_calculate_batch_footprint_single"
     Dim booIsValid As Boolean
     Dim booRenderHeaders As Boolean
     Dim lngEffectiveRows As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let StrErrorMsg = VBA.vbNullString
     Let booIsValid = True
     Let booRenderHeaders = (BooAsListObject Or BooIncludeHeaders)
     Let lngEffectiveRows = lngMatRows

     ' 1. DETERMINE EFFECTIVE RENDERED ROWS FOR EMPTY OR HEADERLESS MATRICES
     If booIsValid And BooIsEmpty Then
          If BooAsListObject And (lngMatRows >= 1&) And (lngMatCols > 0&) Then
               Let lngEffectiveRows = 1&
          Else
               Let lngEffectiveRows = 0&
          End If
     End If

     If booIsValid And (Not BooIsEmpty) And (Not booRenderHeaders) And (lngEffectiveRows > 0&) Then
          Let lngEffectiveRows = lngEffectiveRows - 1&
     End If

     ' 2. ACCUMULATE BOUNDING FOOTPRINT DIMENSIONS BY STACKING ORIENTATION
     If booIsValid And (lngEffectiveRows > 0&) And (lngMatCols > 0&) Then
          Let lngRenderedCount = lngRenderedCount + 1&

          If BooVerticalStack Then
               Let lngTotalRows = lngTotalRows + lngEffectiveRows
               If lngMatCols > lngTotalCols Then Let lngTotalCols = lngMatCols
          Else
               Let lngTotalCols = lngTotalCols + lngMatCols
               If lngEffectiveRows > lngTotalRows Then Let lngTotalRows = lngEffectiveRows
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_util__fnc_calculate_batch_footprint_single = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless Phase 1 calculator that determines the exact bounding
'               target range footprint for all resolved recordsets (from Phase 0A)
'               based on stacking orientation, spacing, header inclusion, and
'               ListObject mode under Frost Atomic flat cascade flow (zero Exit*,
'               Boolean storage flag).
' Arguments:    ColRecordsets           - Source VBA.Collection of XSARecordset objects
'               ArrStructureRecordsets  - Source 1-based array of TXSARecordset UDTs
'               LngStructureCount       - Active count of valid UDT items in array
'               BooAsObjectOrStructure  - True for Collection mode, False for UDT mode
'               VecResolvedKeys         - 1-based Variant array of resolved keys/indices
'               LngResolvedCount        - Number of resolved items in VecResolvedKeys
'               RngStartCell            - Initial anchor Excel.Range cell
'               BooVerticalStack        - True for vertical stacking, False for horizontal
'               LngSpacing              - Empty rows/columns spacing between valid matrices
'               BooAsListObject         - True if dumping as Excel ListObjects (forces headers)
'               BooIncludeHeaders       - True to include header row in raw range mode
'               rngTargetBlock          - ByRef output bounding Excel.Range object
'               StrErrorMsg             - ByRef output descriptive error message string
' Returns:      Boolean                 - True if footprint calculation succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix + Boolean storage flag
'----------------------------------------------------------
Private Function dump_util__fnc_calculate_batch_footprint( _
     ByRef ColRecordsets As VBA.Collection, _
     ByRef ArrStructureRecordsets() As TXSARecordset, _
     ByVal LngStructureCount As Long, _
     ByVal BooAsObjectOrStructure As Boolean, _
     ByRef vecResolvedKeys As Variant, _
     ByVal lngResolvedCount As Long, _
     ByRef RngStartCell As Excel.Range, _
     ByVal BooVerticalStack As Boolean, _
     ByVal LngSpacing As Long, _
     ByVal BooAsListObject As Boolean, _
     ByVal BooIncludeHeaders As Boolean, _
     ByRef rngTargetBlock As Excel.Range, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_calculate_batch_footprint"
     Dim wsTarget As Excel.Worksheet
     Dim objRst As XSARecordset
     Dim VecMatrix As Variant
     Dim strTableHint As String

     Dim booIsValid As Boolean
     Dim booIsEmptyMat As Boolean
     Dim lngMaxRows As Long
     Dim lngMaxCols As Long
     Dim lngMatRows As Long
     Dim lngMatCols As Long
     Dim lngTotalRows As Long
     Dim lngTotalCols As Long
     Dim lngRenderedCount As Long
     Dim lngCursorRow As Long
     Dim lngCursorCol As Long
     Dim lngItemIdx As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set wsTarget = Nothing
     Set objRst = Nothing
     Set rngTargetBlock = Nothing
     Let VecMatrix = Empty
     Let strTableHint = VBA.vbNullString
     Let StrErrorMsg = VBA.vbNullString
     Let booIsValid = True
     Let booIsEmptyMat = True
     Let lngMaxRows = 0&
     Let lngMaxCols = 0&
     Let lngMatRows = 0&
     Let lngMatCols = 0&
     Let lngTotalRows = 0&
     Let lngTotalCols = 0&
     Let lngRenderedCount = 0&
     Let lngCursorRow = 0&
     Let lngCursorCol = 0&
     Let lngItemIdx = 0&

     ' 1. INITIAL GUARD VALIDATION ON ANCHOR CELL, SPACING & RESOLVED KEYS
     If RngStartCell Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Anchor cell reference is Nothing."
     ElseIf RngStartCell.Areas.Count > 1& Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Multi-area anchor range is not supported."
     ElseIf LngSpacing < 0& Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Spacing offset cannot be negative."
     ElseIf (lngResolvedCount <= 0&) Or (Not VBA.IsArray(vecResolvedKeys)) Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Resolved recordset index list is empty."
     End If

     ' 2. ACCUMULATE BOUNDING FOOTPRINT ACROSS RESOLVED RECORDSETS
     If booIsValid Then
          Set wsTarget = RngStartCell.Worksheet
          Let lngMaxRows = wsTarget.Rows.Count
          Let lngMaxCols = wsTarget.Columns.Count
          Let lngCursorRow = RngStartCell.Row
          Let lngCursorCol = RngStartCell.Column

          For lngItemIdx = 1& To lngResolvedCount
               If booIsValid Then
                    Let booIsValid = dump_util__fnc_get_recordset_payload( _
                         ColRecordsets, ArrStructureRecordsets, LngStructureCount, BooAsObjectOrStructure, _
                         vecResolvedKeys(lngItemIdx), VecMatrix, booIsEmptyMat, _
                         strTableHint, objRst, StrErrorMsg)
               End If

               If booIsValid Then
                    Let lngMatRows = UBound(VecMatrix, 1) - LBound(VecMatrix, 1) + 1&
                    Let lngMatCols = UBound(VecMatrix, 2) - LBound(VecMatrix, 2) + 1&

                    Let booIsValid = dump_util__fnc_calculate_batch_footprint_single( _
                         lngMatRows, lngMatCols, lngRenderedCount, lngTotalRows, lngTotalCols, _
                         booIsEmptyMat, BooAsListObject, BooIncludeHeaders, BooVerticalStack, _
                         StrErrorMsg)
               End If
          Next lngItemIdx
     End If

     ' 3. ADD INTER-BLOCK SPACING & VALIDATE WORKSHEET PHYSICAL BOUNDARIES
     If booIsValid Then
          If (lngRenderedCount = 0&) Or (lngTotalRows <= 0&) Or (lngTotalCols <= 0&) Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: No renderable data or headers found in selected batch."
          Else
               If lngRenderedCount > 1& Then
                    If BooVerticalStack Then
                         Let lngTotalRows = lngTotalRows + (LngSpacing * (lngRenderedCount - 1&))
                    Else
                         Let lngTotalCols = lngTotalCols + (LngSpacing * (lngRenderedCount - 1&))
                    End If
               End If

               If ((lngCursorRow + lngTotalRows - 1&) > lngMaxRows) Or _
                  ((lngCursorCol + lngTotalCols - 1&) > lngMaxCols) Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Batch footprint (" & VBA.CStr(lngTotalRows) & "x" & VBA.CStr(lngTotalCols) & ") exceeds worksheet physical boundaries."
               Else
                    Set rngTargetBlock = wsTarget.Cells(lngCursorRow, lngCursorCol).Resize(lngTotalRows, lngTotalCols)
               End If
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_util__fnc_calculate_batch_footprint = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Set objRst = Nothing
     Set wsTarget = Nothing
     Let VecMatrix = Empty
     Let strTableHint = VBA.vbNullString
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' 2. STRATEGY PHASE 2: COLLISION DODGING & LISTOBJECT REPORT BUILDERS (STATELESS)
' =======================================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless Phase 2 resolver that iteratively locates a collision-free
'               target Range block (zero recursion) by shifting the anchor cell
'               vertically or horizontally past existing ListObjects, floating
'               Shapes/Charts/Slicers, and optionally non-empty cells while
'               enforcing worksheet physical row/column limits (Frost Atomic).
' Arguments:    RngStartCell      - In/Out anchor cell (mutated to free position)
'               LngTotalRows      - Required bounding height in rows
'               LngTotalCols      - Required bounding width in columns
'               BooVerticalStack  - True shifts downward, False shifts rightward
'               LngSpacing        - Offset gap applied after each detected obstacle
'               BooAutoShiftData  - True to also dodge non-empty cells automatically
'               rngFreeBlockOut   - ByRef output verified free Excel.Range block
'               StrErrorMsg       - ByRef output diagnostic message (English)
' Returns:      Boolean           - True if a collision-free block fits in sheet
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix + xsa_core__prc_error_raise
'----------------------------------------------------------
Private Function dump_util__fnc_resolve_free_target_block( _
     ByRef RngStartCell As Excel.Range, _
     ByVal lngTotalRows As Long, _
     ByVal lngTotalCols As Long, _
     ByVal BooVerticalStack As Boolean, _
     ByVal LngSpacing As Long, _
     ByVal BooAutoShiftData As Boolean, _
     ByRef rngFreeBlockOut As Excel.Range, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_resolve_free_target_block"
     Dim wsTarget As Excel.Worksheet
     Dim loItem As Excel.ListObject
     Dim shpItem As Excel.Shape
     Dim rngCandidate As Excel.Range
     Dim rngShapeBounds As Excel.Range
     Dim rngOverlap As Excel.Range
     Dim rngLastUsed As Excel.Range

     Dim booIsValid As Boolean
     Dim booSearching As Boolean
     Dim booHasCollision As Boolean
     Dim lngMaxRows As Long
     Dim lngMaxCols As Long
     Dim lngCursorRow As Long
     Dim lngCursorCol As Long
     Dim lngNextRow As Long
     Dim lngNextCol As Long
     Dim lngGap As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set wsTarget = Nothing
     Set loItem = Nothing
     Set shpItem = Nothing
     Set rngCandidate = Nothing
     Set rngShapeBounds = Nothing
     Set rngOverlap = Nothing
     Set rngLastUsed = Nothing
     Set rngFreeBlockOut = Nothing
     Let booIsValid = True
     Let booSearching = True
     Let booHasCollision = False
     Let StrErrorMsg = VBA.vbNullString
     Let lngGap = IIf(LngSpacing > 0&, LngSpacing, 1&)

     ' 1. INITIAL GUARD VALIDATION
     If RngStartCell Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Anchor cell reference is Nothing."
     ElseIf (lngTotalRows <= 0&) Or (lngTotalCols <= 0&) Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target footprint dimensions must be greater than zero."
     End If

     ' 2. ITERATIVE COLLISION DODGING LOOP (ZERO RECURSION)
     If booIsValid Then
          Set wsTarget = RngStartCell.Worksheet
          Let lngMaxRows = wsTarget.Rows.Count
          Let lngMaxCols = wsTarget.Columns.Count
          Let lngCursorRow = RngStartCell.Row
          Let lngCursorCol = RngStartCell.Column

          Do While booSearching And booIsValid
               If ((lngCursorRow + lngTotalRows - 1&) > lngMaxRows) Or _
                  ((lngCursorCol + lngTotalCols - 1&) > lngMaxCols) Then
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Unable to locate free target range without exceeding worksheet boundaries."
               Else
                    Set rngCandidate = wsTarget.Cells(lngCursorRow, lngCursorCol).Resize(lngTotalRows, lngTotalCols)
                    Let booHasCollision = False
                    Let lngNextRow = lngCursorRow
                    Let lngNextCol = lngCursorCol

                    ' 2a. Check overlap against all existing ListObjects on worksheet
                    For Each loItem In wsTarget.ListObjects
                         Set rngOverlap = Application.Intersect(rngCandidate, loItem.Range)
                         If Not (rngOverlap Is Nothing) Then
                              Let booHasCollision = True
                              If BooVerticalStack Then
                                   If (loItem.Range.Row + loItem.Range.Rows.Count + lngGap) > lngNextRow Then
                                        Let lngNextRow = loItem.Range.Row + loItem.Range.Rows.Count + lngGap
                                   End If
                              Else
                                   If (loItem.Range.Column + loItem.Range.Columns.Count + lngGap) > lngNextCol Then
                                        Let lngNextCol = loItem.Range.Column + loItem.Range.Columns.Count + lngGap
                                   End If
                              End If
                         End If
                    Next loItem

                    ' 2b. Check overlap against floating Shapes, Charts, Slicers, and Controls
                    If Not booHasCollision Then
                         For Each shpItem In wsTarget.Shapes
                              Set rngShapeBounds = wsTarget.Range(shpItem.TopLeftCell, shpItem.BottomRightCell)
                              Set rngOverlap = Application.Intersect(rngCandidate, rngShapeBounds)
                              If Not (rngOverlap Is Nothing) Then
                                   Let booHasCollision = True
                                   If BooVerticalStack Then
                                        If (shpItem.BottomRightCell.Row + lngGap + 1&) > lngNextRow Then
                                             Let lngNextRow = shpItem.BottomRightCell.Row + lngGap + 1&
                                        End If
                                   Else
                                        If (shpItem.BottomRightCell.Column + lngGap + 1&) > lngNextCol Then
                                             Let lngNextCol = shpItem.BottomRightCell.Column + lngGap + 1&
                                        End If
                                   End If
                              End If
                         Next shpItem
                    End If

                    ' 2c. Optional check against non-empty cells when auto-shift is enabled
                    If (Not booHasCollision) And BooAutoShiftData Then
                         If Application.WorksheetFunction.CountA(rngCandidate) > 0# Then
                              Let booHasCollision = True
                              Set rngLastUsed = rngCandidate.Find( _
                                   What:="*", _
                                   LookIn:=xlValues, _
                                   SearchOrder:=IIf(BooVerticalStack, xlByRows, xlByColumns), _
                                   SearchDirection:=xlPrevious)
                              If Not (rngLastUsed Is Nothing) Then
                                   If BooVerticalStack Then
                                        Let lngNextRow = rngLastUsed.Row + lngGap
                                   Else
                                        Let lngNextCol = rngLastUsed.Column + lngGap
                                   End If
                              ElseIf BooVerticalStack Then
                                   Let lngNextRow = lngCursorRow + 1&
                              Else
                                   Let lngNextCol = lngCursorCol + 1&
                              End If
                         End If
                    End If

                    ' 2d. Advance cursor past obstacle or lock verified free target block
                    If booHasCollision Then
                         Let lngCursorRow = lngNextRow
                         Let lngCursorCol = lngNextCol
                    Else
                         Let booSearching = False
                         Set RngStartCell = wsTarget.Cells(lngCursorRow, lngCursorCol)
                         Set rngFreeBlockOut = rngCandidate
                    End If
               End If
          Loop
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_util__fnc_resolve_free_target_block = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Set rngLastUsed = Nothing
     Set rngOverlap = Nothing
     Set rngShapeBounds = Nothing
     Set rngCandidate = Nothing
     Set shpItem = Nothing
     Set loItem = Nothing
     Set wsTarget = Nothing
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Creates an Excel ListObject with optional styling over a dumped
'               target range (including header-only empty tables), guarantees
'               workbook-wide unique naming via native worksheet iteration, and
'               outputs the created ListObject reference for recordset back-binding
'               under Frost Atomic flat cascade flow (zero external dependencies).
' Arguments:    RngTableArea      - Bounding Excel.Range containing headers (+ optional rows)
'               StrDesiredName    - Desired base name for the new ListObject
'               StrFinalNameOut   - ByRef output assigned unique ListObject name
'               EnXSATableStyle   - Predefined table style enumeration value
'               ListObjectOut     - ByRef output created Excel.ListObject reference
'               StrErrorMsg       - ByRef output diagnostic message (English)
' Returns:      Boolean           - True if ListObject creation succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix, native loop, xsa_core__prc_error_raise
'----------------------------------------------------------
Private Function dump_util__fnc_create_report_list_object( _
     ByRef RngTableArea As Excel.Range, _
     ByVal StrDesiredName As String, _
     ByRef StrFinalNameOut As String, _
     ByVal EnXSATableStyle As En_XSA_DUMP_TABLESTYLE, _
     ByRef ListObjectOut As Excel.ListObject, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_create_report_list_object"
     Const C_STR_DEFAULT_PREFIX As String = "XSAReport"
     Const C_STR_UNDERSCORE As String = "_"

     Dim wsTarget As Excel.Worksheet
     Dim WbTarget As Excel.Workbook
     Dim wsLoop As Excel.Worksheet
     Dim loLoop As Excel.ListObject
     Dim strBaseName As String
     Dim strCandidateName As String
     Dim strValidationErr As String

     Dim booIsValid As Boolean
     Dim booNameExists As Boolean
     Dim booSearchingName As Boolean
     Dim lngSuffix As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set wsTarget = Nothing
     Set WbTarget = Nothing
     Set wsLoop = Nothing
     Set loLoop = Nothing
     Set ListObjectOut = Nothing
     Let StrFinalNameOut = VBA.vbNullString
     Let StrErrorMsg = VBA.vbNullString
     Let strValidationErr = VBA.vbNullString
     Let strBaseName = VBA.Trim$(StrDesiredName)
     Let strCandidateName = VBA.vbNullString
     Let booIsValid = True
     Let booNameExists = False
     Let booSearchingName = True
     Let lngSuffix = 0&

     ' 1. INITIAL GUARD VALIDATION ON TARGET TABLE RANGE
     If RngTableArea Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target table range is Nothing."
     ElseIf (RngTableArea.Rows.Count < 1&) Or (RngTableArea.Columns.Count < 1&) Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target table range must contain at least a header row."
     End If

     ' 2. SANITIZE BASE NAME & RESOLVE WORKBOOK-WIDE UNIQUE LISTOBJECT NAME
     If booIsValid Then
          Set wsTarget = RngTableArea.Worksheet
          Set WbTarget = wsTarget.Parent

          If VBA.Len(strBaseName) = 0& Then
               Let strBaseName = C_STR_DEFAULT_PREFIX
          ElseIf Not res_atom__fnc_is_valid_excel_table_name(strBaseName, strValidationErr) Then
               Let strBaseName = C_STR_DEFAULT_PREFIX
               Let strValidationErr = VBA.vbNullString
          End If

          Let strCandidateName = strBaseName
          Do While booSearchingName
               Let booNameExists = False
               For Each wsLoop In WbTarget.Worksheets
                    For Each loLoop In wsLoop.ListObjects
                         If VBA.StrComp(loLoop.Name, strCandidateName, vbTextCompare) = 0& Then
                              Let booNameExists = True
                         End If
                    Next loLoop
               Next wsLoop

               If booNameExists Then
                    Let lngSuffix = lngSuffix + 1&
                    Let strCandidateName = strBaseName & C_STR_UNDERSCORE & VBA.CStr(lngSuffix)
               Else
                    Let booSearchingName = False
               End If
          Loop
     End If

     ' 3. CREATE LISTOBJECT & APPLY SELECTED EXCEL TABLE STYLE
     If booIsValid Then
          Set ListObjectOut = wsTarget.ListObjects.Add( _
               SourceType:=xlSrcRange, _
               Source:=RngTableArea, _
               XlListObjectHasHeaders:=xlYes)

          If ListObjectOut Is Nothing Then
               Let booIsValid = False
               Let StrErrorMsg = sFn & "-Error: Failed to create report ListObject on worksheet '" & wsTarget.Name & "'."
          Else
               Let ListObjectOut.Name = strCandidateName
               Let StrFinalNameOut = ListObjectOut.Name

               If EnXSATableStyle <> xsaTblStyleDefault Then
                    Let booIsValid = dump_util__fnc_apply_table_style(ListObjectOut, EnXSATableStyle, StrErrorMsg)
               End If
          End If
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_util__fnc_create_report_list_object = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Set loLoop = Nothing
     Set wsLoop = Nothing
     Set wsTarget = Nothing
     Set WbTarget = Nothing
     If Not booIsValid Then Set ListObjectOut = Nothing
     Let strBaseName = VBA.vbNullString
     Let strCandidateName = VBA.vbNullString
     Let strValidationErr = VBA.vbNullString
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Applies a built-in Excel TableStyle string mapped from the
'               En_XSA_DUMP_TABLESTYLE enumeration onto a target ListObject
'               under Frost Atomic flat cascade flow (zero Exit*).
' Arguments:    TargetListObject  - Target Excel.ListObject instance to style
'               EnuStyle          - Selected En_XSA_DUMP_TABLESTYLE value
'               StrErrorMsg       - ByRef output error message string
' Returns:      Boolean           - True if style application succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix + xsa_core__prc_error_raise
'----------------------------------------------------------
Private Function dump_util__fnc_apply_table_style( _
     ByRef TargetListObject As Excel.ListObject, _
     ByVal EnuStyle As En_XSA_DUMP_TABLESTYLE, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_apply_table_style"
     Dim strStyleName As String
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let strStyleName = VBA.vbNullString
     Let StrErrorMsg = VBA.vbNullString
     Let booIsValid = True

     If TargetListObject Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Target ListObject reference is Nothing."
     Else
          Select Case EnuStyle
               Case xsaTblStyleDefault: Let strStyleName = VBA.vbNullString
               Case xsaTblStyleLight1:  Let strStyleName = "TableStyleLight1"
               Case xsaTblStyleLight2:  Let strStyleName = "TableStyleLight2"
               Case xsaTblStyleLight9:  Let strStyleName = "TableStyleLight9"
               Case xsaTblStyleMedium2: Let strStyleName = "TableStyleMedium2"
               Case xsaTblStyleMedium6: Let strStyleName = "TableStyleMedium6"
               Case xsaTblStyleMedium9: Let strStyleName = "TableStyleMedium9"
               Case xsaTblStyleDark1:   Let strStyleName = "TableStyleDark1"
               Case xsaTblStyleDark2:   Let strStyleName = "TableStyleDark2"
               Case Else
                    Let booIsValid = False
                    Let StrErrorMsg = sFn & "-Error: Unsupported table style enum value."
          End Select
     End If

     If booIsValid And (VBA.Len(strStyleName) > 0&) Then
          Let TargetListObject.TableStyle = strStyleName
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_util__fnc_apply_table_style = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Let strStyleName = VBA.vbNullString
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' 3. STRATEGY PHASE 3: PURE EXECUTION ENGINE (STATELESS)
' =======================================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless Phase 3 execution engine that dumps resolved matrices
'               to Excel ranges via .Value2, enforces Excel's 32,767-char string
'               limit, toggles Application UI states safely, builds styled
'               ListObjects with 1:1 custom names, and performs reverse
'               back-binding onto XSARecordset or TXSARecordset sources.
' Arguments:    ColRecordsets           - Source VBA.Collection of XSARecordset objects
'               ArrStructureRecordsets  - Source 1-based array of TXSARecordset UDTs
'               LngStructureCount       - Active count of valid UDT items in array
'               BooAsObjectOrStructure  - True for Collection mode, False for UDT mode
'               VecResolvedKeys         - 1-based Variant array of resolved keys/indices
'               VecResolvedNames        - 1-based String array of resolved LO base names
'               LngResolvedCount        - Number of resolved items in VecResolvedKeys
'               RngStartCell            - Verified free anchor Excel.Range cell
'               BooVerticalStack        - True for vertical stacking, False for horizontal
'               LngSpacing              - Empty rows/columns gap between matrices
'               BooAsListObject         - True to convert each dumped block into ListObject
'               BooIncludeHeaders       - True to render headers in raw range mode
'               EnXSATableStyle         - Predefined table style enumeration value
'               StrErrorMsg             - ByRef output diagnostic message (English)
' Returns:      Boolean                 - True if batch dump succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix + Boolean storage flag
' 04/12/26      Roccou & Gemini     Fixed Sim M01 UDT back-binding (.DataRange)
'----------------------------------------------------------
Private Function dump_util__fnc_execute_batch_dump( _
     ByRef ColRecordsets As VBA.Collection, _
     ByRef ArrStructureRecordsets() As TXSARecordset, _
     ByVal LngStructureCount As Long, _
     ByVal BooAsObjectOrStructure As Boolean, _
     ByRef vecResolvedKeys As Variant, _
     ByRef vecResolvedNames As Variant, _
     ByVal lngResolvedCount As Long, _
     ByRef RngStartCell As Excel.Range, _
     ByVal BooVerticalStack As Boolean, _
     ByVal LngSpacing As Long, _
     ByVal BooAsListObject As Boolean, _
     ByVal BooIncludeHeaders As Boolean, _
     ByVal EnXSATableStyle As En_XSA_DUMP_TABLESTYLE, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_util__fnc_execute_batch_dump"
     Const C_LNG_MAX_CELL_LEN As Long = 32767&

     Dim wsTarget As Excel.Worksheet
     Dim rngDumpArea As Excel.Range
     Dim loCreated As Excel.ListObject
     Dim objRst As XSARecordset
     Dim VecMatrix As Variant
     Dim vecOutput As Variant
     Dim varCellVal As Variant
     Dim strMetaTableName As String
     Dim strUserLoName As String
     Dim strEffectiveLoName As String
     Dim strAssignedLoName As String

     Dim booIsValid As Boolean
     Dim booIsEmptyMat As Boolean
     Dim booRenderHeaders As Boolean
     Dim booAppCaptured As Boolean
     Dim xlCalcState As Excel.XlCalculation

     Dim lngItemIdx As Long
     Dim lngUdtIdx As Long
     Dim lngRowLb As Long
     Dim lngRowUb As Long
     Dim lngColLb As Long
     Dim lngColUb As Long
     Dim lngSrcRows As Long
     Dim lngOutRows As Long
     Dim lngOutCols As Long
     Dim lngStartRowOffset As Long
     Dim lngCursorRow As Long
     Dim lngCursorCol As Long
     Dim lngR As Long
     Dim lngC As Long

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set wsTarget = Nothing
     Set rngDumpArea = Nothing
     Set loCreated = Nothing
     Set objRst = Nothing
     Let VecMatrix = Empty
     Let vecOutput = Empty
     Let varCellVal = Empty
     Let strMetaTableName = VBA.vbNullString
     Let strUserLoName = VBA.vbNullString
     Let strEffectiveLoName = VBA.vbNullString
     Let strAssignedLoName = VBA.vbNullString
     Let StrErrorMsg = VBA.vbNullString
     Let booIsValid = True
     Let booIsEmptyMat = True
     Let booRenderHeaders = (BooAsListObject Or BooIncludeHeaders)
     Let booAppCaptured = False

     ' 1. INITIAL GUARD VALIDATION
     If (lngResolvedCount <= 0&) Or (Not VBA.IsArray(vecResolvedKeys)) Or (RngStartCell Is Nothing) Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Invalid resolved recordset list or anchor cell."
     ElseIf BooAsListObject And (Not VBA.IsArray(vecResolvedNames)) Then
          Let booIsValid = False
          Let StrErrorMsg = sFn & "-Error: Resolved ListObject names array is invalid."
     End If

     ' 2. PRE-FLIGHT STRING LENGTH CHECK (EXCEL 32,767 CHARS LIMIT)
     If booIsValid Then
          For lngItemIdx = 1& To lngResolvedCount
               If booIsValid Then
                    Let booIsValid = dump_util__fnc_get_recordset_payload( _
                         ColRecordsets, ArrStructureRecordsets, LngStructureCount, BooAsObjectOrStructure, _
                         vecResolvedKeys(lngItemIdx), VecMatrix, booIsEmptyMat, _
                         strMetaTableName, objRst, StrErrorMsg)
               End If

               If booIsValid Then
                    Let lngRowLb = LBound(VecMatrix, 1)
                    Let lngRowUb = UBound(VecMatrix, 1)
                    Let lngColLb = LBound(VecMatrix, 2)
                    Let lngColUb = UBound(VecMatrix, 2)

                    For lngR = lngRowLb To lngRowUb
                         For lngC = lngColLb To lngColUb
                              If booIsValid Then
                                   Let varCellVal = VecMatrix(lngR, lngC)
                                   If VBA.VarType(varCellVal) = VBA.vbString Then
                                        If VBA.Len(VBA.CStr(varCellVal)) > C_LNG_MAX_CELL_LEN Then
                                             Let booIsValid = False
                                             Let StrErrorMsg = sFn & "-Error: Cell text exceeds Excel's 32,767-character limit."
                                        End If
                                   End If
                              End If
                         Next lngC
                    Next lngR
               End If
          Next lngItemIdx
     End If
     ' 3. CAPTURE APPLICATION STATE & EXECUTE HIGH-THROUGHPUT BATCH DUMP
     If booIsValid Then
          Let xlCalcState = Application.Calculation
          Let booAppCaptured = True
          Let Application.ScreenUpdating = False
          Let Application.Calculation = xlCalculationManual
          Let Application.EnableEvents = False

          Set wsTarget = RngStartCell.Worksheet
          Let lngCursorRow = RngStartCell.Row
          Let lngCursorCol = RngStartCell.Column

          For lngItemIdx = 1& To lngResolvedCount
               If booIsValid Then
                    Let booIsValid = dump_util__fnc_get_recordset_payload( _
                         ColRecordsets, ArrStructureRecordsets, LngStructureCount, BooAsObjectOrStructure, _
                         vecResolvedKeys(lngItemIdx), VecMatrix, booIsEmptyMat, _
                         strMetaTableName, objRst, StrErrorMsg)
               End If

               If booIsValid Then
                    Let lngRowLb = LBound(VecMatrix, 1)
                    Let lngRowUb = UBound(VecMatrix, 1)
                    Let lngColLb = LBound(VecMatrix, 2)
                    Let lngColUb = UBound(VecMatrix, 2)
                    Let lngSrcRows = lngRowUb - lngRowLb + 1&
                    Let lngOutCols = lngColUb - lngColLb + 1&
                    Let lngOutRows = 0&
                    Let lngStartRowOffset = lngRowLb

                    If booIsEmptyMat Then
                         If BooAsListObject And (lngSrcRows >= 1&) And (lngOutCols > 0&) Then
                              Let lngOutRows = 1&
                         End If
                    ElseIf booRenderHeaders Then
                         Let lngOutRows = lngSrcRows
                    ElseIf lngSrcRows > 1& Then
                         Let lngOutRows = lngSrcRows - 1&
                         Let lngStartRowOffset = lngRowLb + 1&
                    End If

                    If (lngOutRows > 0&) And (lngOutCols > 0&) Then
                         If (lngStartRowOffset = lngRowLb) And (lngOutRows = lngSrcRows) Then
                              Let vecOutput = VecMatrix
                         Else
                              ReDim vecOutput(1& To lngOutRows, 1& To lngOutCols)
                              For lngR = 1& To lngOutRows
                                   For lngC = 1& To lngOutCols
                                        Let vecOutput(lngR, lngC) = VecMatrix(lngStartRowOffset + lngR - 1&, lngColLb + lngC - 1&)
                                   Next lngC
                              Next lngR
                         End If

                         Set rngDumpArea = wsTarget.Cells(lngCursorRow, lngCursorCol).Resize(lngOutRows, lngOutCols)
                         Let rngDumpArea.Value2 = vecOutput
                         Set loCreated = Nothing
                         Let strAssignedLoName = VBA.vbNullString

                         If BooAsListObject Then
                              Let strUserLoName = VBA.Trim$(VBA.CStr(vecResolvedNames(lngItemIdx)))
                              If VBA.Len(strUserLoName) > 0& Then
                                   Let strEffectiveLoName = strUserLoName
                              Else
                                   Let strEffectiveLoName = strMetaTableName
                              End If

                              Let booIsValid = dump_util__fnc_create_report_list_object( _
                                   rngDumpArea, strEffectiveLoName, strAssignedLoName, _
                                   EnXSATableStyle, loCreated, StrErrorMsg)
                         End If

                         If booIsValid Then
                              If BooAsObjectOrStructure Then
                                   Set objRst.DataRange = rngDumpArea
                                   If BooAsListObject Then
                                        Set objRst.GetListObject = loCreated
                                        Let objRst.TableNameListObject = strAssignedLoName
                                   End If
                              Else
                                   Let lngUdtIdx = VBA.CLng(vecResolvedKeys(lngItemIdx))
                                   Set ArrStructureRecordsets(lngUdtIdx).DataRange = rngDumpArea
                                   If BooAsListObject Then
                                        Set ArrStructureRecordsets(lngUdtIdx).GetListObject = loCreated
                                        Let ArrStructureRecordsets(lngUdtIdx).TableNameListObject = strAssignedLoName
                                   End If
                              End If

                              If BooVerticalStack Then
                                   Let lngCursorRow = lngCursorRow + lngOutRows + LngSpacing
                              Else
                                   Let lngCursorCol = lngCursorCol + lngOutCols + LngSpacing
                              End If
                         End If
                    End If
               End If
          Next lngItemIdx
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     If booAppCaptured Then
          Let Application.EnableEvents = True
          Let Application.Calculation = xlCalcState
          Let Application.ScreenUpdating = True
     End If
     Let dump_util__fnc_execute_batch_dump = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Set loCreated = Nothing
     Set rngDumpArea = Nothing
     Set objRst = Nothing
     Set wsTarget = Nothing
     Let VecMatrix = Empty
     Let vecOutput = Empty
     Let varCellVal = Empty
     Let strMetaTableName = VBA.vbNullString
     Let strUserLoName = VBA.vbNullString
     Let strEffectiveLoName = VBA.vbNullString
     Let strAssignedLoName = VBA.vbNullString
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function


' =======================================================================================
' 4. ORCHESTRATOR: STATELESS PIPELINE ENTRY POINT
' =======================================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless orchestrator for the complete 5-phase batch dump
'               pipeline under Frost Atomic flat cascade flow (zero Exit*,
'               Boolean storage flag, dump_ prefix).
' Arguments:    ColRecordsets           - Source VBA.Collection of XSARecordset objects
'               ArrStructureRecordsets  - Source 1-based array of TXSARecordset UDTs
'               LngStructureCount       - Active count of valid UDT items in array
'               BooAsObjectOrStructure  - True for Collection mode, False for UDT mode
'               BooAllowAddinWrite      - True to permit writing to ThisWorkbook
'               RngStartCell            - Initial anchor Excel.Range cell
'               RecordsetIndices        - Raw user index/key filter string (or "")
'               LngSpacing              - Empty rows/columns gap between matrices
'               BooVerticalStack        - True for vertical stacking, False for horizontal
'               BooAsListObject         - True to create ListObject reports, False for raw
'               EnXSATableStyle         - Predefined table style enumeration value
'               NewListObjectName       - Custom table names spec ("", "-", "tbl_a, ...")
'               BooIncludeHeaders       - Include header row in raw range mode
'               BooAutoShiftCollision   - Auto-shift range if colliding with objects/data
'               BooSilentOverwrite      - Suppress interactive MsgBox on data overwrite
'               StrErrorMsg             - ByRef output diagnostic error message string
' Returns:      Boolean                 - True if entire workflow succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: dump_ prefix + Boolean storage flag
'----------------------------------------------------------
' TODO ZONE:
' 1. [] ALIGN BooAllowAddinWrite IN THIS FUNCTION
'----------------------------------------------------------
Private Function dump_mtd__fnc_batch_to_range( _
     ByRef ColRecordsets As VBA.Collection, _
     ByRef ArrStructureRecordsets() As TXSARecordset, _
     ByVal LngStructureCount As Long, _
     ByVal BooAsObjectOrStructure As Boolean, _
     ByVal BooAllowAddinWrite As Boolean, _
     ByRef RngStartCell As Excel.Range, _
     ByVal RecordsetIndices As String, _
     ByVal LngSpacing As Long, _
     ByVal BooVerticalStack As Boolean, _
     ByVal BooAsListObject As Boolean, _
     ByVal EnXSATableStyle As En_XSA_DUMP_TABLESTYLE, _
     ByVal NewListObjectName As String, _
     ByVal BooIncludeHeaders As Boolean, _
     ByVal BooAutoShiftCollision As Boolean, _
     ByVal BooSilentOverwrite As Boolean, _
     ByRef StrErrorMsg As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "dump_mtd__fnc_batch_to_range"
     Dim rngAnchor As Excel.Range
     Dim rngTargetBlock As Excel.Range
     Dim vecResolvedKeys As Variant
     Dim vecResolvedNames As Variant
     Dim lngResolvedCount As Long
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set rngAnchor = RngStartCell
     Set rngTargetBlock = Nothing
     Let vecResolvedKeys = Empty
     Let vecResolvedNames = Empty
     Let lngResolvedCount = 0&
     Let booIsValid = True
     Let StrErrorMsg = VBA.vbNullString

     ' PHASE 0A: RESOLVE & VALIDATE TARGET RECORDSET INDICES / KEYS
     If booIsValid Then
          Let booIsValid = dump_util__fnc_resolve_target_indices( _
               ColRecordsets, ArrStructureRecordsets, LngStructureCount, _
               BooAsObjectOrStructure, RecordsetIndices, vecResolvedKeys, _
               lngResolvedCount, StrErrorMsg)
     End If

     ' PHASE 0B: RESOLVE & VALIDATE 1:1 CUSTOM LISTOBJECT NAMES
     If booIsValid And BooAsListObject Then
          Let booIsValid = dump_util__fnc_resolve_table_names( _
               NewListObjectName, lngResolvedCount, vecResolvedNames, StrErrorMsg)
     End If

     ' PHASE 1: CALCULATE EXACT BOUNDING FOOTPRINT FOR RESOLVED BATCH
     If booIsValid Then
          Let booIsValid = dump_util__fnc_calculate_batch_footprint( _
               ColRecordsets, ArrStructureRecordsets, LngStructureCount, _
               BooAsObjectOrStructure, vecResolvedKeys, lngResolvedCount, _
               rngAnchor, BooVerticalStack, LngSpacing, BooAsListObject, _
               BooIncludeHeaders, rngTargetBlock, StrErrorMsg)
     End If

     ' PHASE 2: ITERATIVELY RESOLVE COLLISION-FREE TARGET BLOCK
     If booIsValid And BooAutoShiftCollision Then
          Let booIsValid = dump_util__fnc_resolve_free_target_block( _
               rngAnchor, rngTargetBlock.Rows.Count, rngTargetBlock.Columns.Count, _
               BooVerticalStack, LngSpacing, True, rngTargetBlock, StrErrorMsg)
     End If

     ' PHASE 3: XSA SKYGUARD SAFETY SUITE (LEVEL 1 -> LEVEL 2 -> LEVEL 3)
     If booIsValid Then
          Let booIsValid = ResUtilFncValidateBookSafety( _
               WbTarget:=rngAnchor.Worksheet.Parent, _
               BooIsWriteOperation:=True, _
               BooRequiresStructureChange:=BooAsListObject, _
               BooAllowAddinWrite:=BooAllowAddinWrite, _
               StrErrorMsg:=StrErrorMsg)
     End If

     If booIsValid Then
          Let booIsValid = ResUtilFncValidateSheetSafety( _
               wsTarget:=rngAnchor.Worksheet, _
               BooIsWriteOperation:=True, _
               BooRequiresStructureChange:=BooAsListObject, _
               StrErrorMsg:=StrErrorMsg)
     End If

     If booIsValid Then
          Let booIsValid = ResUtilFncValidateRangeSafety( _
               TargetRange:=rngTargetBlock, _
               BooRequiresStructureChange:=BooAsListObject, _
               BooCheckDataCollision:=(Not BooAutoShiftCollision), _
               BooSilentOverwrite:=BooSilentOverwrite, _
               StrErrorMsg:=StrErrorMsg, _
               BooAutoDetectRegion:=False, _
               BooOverwriteFormulas:=False)
     End If

     ' PHASE 4: HIGH-THROUGHPUT BATCH EXECUTION & LISTOBJECT REPORT
     If booIsValid Then
          Let booIsValid = dump_util__fnc_execute_batch_dump( _
               ColRecordsets, ArrStructureRecordsets, LngStructureCount, _
               BooAsObjectOrStructure, vecResolvedKeys, vecResolvedNames, _
               lngResolvedCount, rngAnchor, BooVerticalStack, LngSpacing, _
               BooAsListObject, BooIncludeHeaders, EnXSATableStyle, StrErrorMsg)
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let dump_mtd__fnc_batch_to_range = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Set rngTargetBlock = Nothing
     Set rngAnchor = Nothing
     Let vecResolvedKeys = Empty
     Let vecResolvedNames = Empty
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' =======================================================================================
' INTERFACE
' =======================================================================================

' =======================================================================================
' PUBLIC API: EQUIPO PUBLICISTA ENTRY POINTS (STATELESS & ENUM-DECOUPLED)
' =======================================================================================

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless public API entry point for the Equipo Publicista v2.3
'               batch dump engine inside mod_xsa_rst.bas. Translates public dump
'               enums into pure Booleans and delegates to dump_mtd__fnc_batch_to_range
'               under Frost Atomic flat cascade flow (zero Exit*).
' Arguments:    ColRecordsets           - Source VBA.Collection of XSARecordset objects
'               ArrStructureRecordsets  - Source 1-based array of TXSARecordset UDTs
'               LngStructureCount       - Active count of valid UDT items in array
'               BooAsObjectOrStructure  - True for Collection mode, False for UDT mode
'               BooAllowAddinWrite      - True to permit writing to ThisWorkbook (Debug)
'               RngStartCell            - Initial anchor Excel.Range cell
'               RecordsetIndices        - Raw user index/key filter string (or "")
'               LngSpacing              - Empty rows/columns gap between matrices
'               EnXSAOrientationStack   - Vertical or horizontal stacking mode
'               EnXSADumpMode           - Raw range or native ListObject mode
'               NewListObjectName       - Custom table names spec ("", "-", "tbl_a, ...")
'               EnXSATableStyle         - Predefined Excel table style enumeration
'               EnXSAHeaders            - Header inclusion flag for raw range mode
'               EnXSACollision          - Auto-shift collision avoidance behavior
'               EnXSAOverwrite          - Silent or interactive overwrite policy
'               StrErrorMsgOut          - ByRef output diagnostic error message string
' Returns:      Boolean                 - True if complete batch dump pipeline succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: XSADump* naming + Boolean storage flag
'----------------------------------------------------------
Public Function XSADumpBatch( _
     ByRef ColRecordsets As VBA.Collection, _
     ByRef ArrStructureRecordsets() As TXSARecordset, _
     ByVal LngStructureCount As Long, _
     ByVal BooAsObjectOrStructure As Boolean, _
     ByVal BooAllowAddinWrite As Boolean, _
     ByRef RngStartCell As Excel.Range, _
     ByVal RecordsetIndices As String, _
     ByVal LngSpacing As Long, _
     ByVal EnXSAOrientationStack As En_XSA_DUMP_ORIENTATION_STACK, _
     ByVal EnXSADumpMode As En_XSA_DUMP_MODE, _
     ByVal NewListObjectName As String, _
     ByVal EnXSATableStyle As En_XSA_DUMP_TABLESTYLE, _
     ByVal EnXSAHeaders As En_XSA_DUMP_HEADERS, _
     ByVal EnXSACollision As En_XSA_DUMP_COLLISION, _
     ByVal EnXSAOverwrite As En_XSA_DUMP_OVERWRITE, _
     ByRef StrErrorMsgOut As String) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "XSADumpBatch"
     Dim booIsValid As Boolean
     Dim BooVerticalStack As Boolean
     Dim BooAsListObject As Boolean
     Dim BooIncludeHeaders As Boolean
     Dim BooAutoShiftCollision As Boolean
     Dim BooSilentOverwrite As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Let StrErrorMsgOut = VBA.vbNullString
     Let booIsValid = True
     Let BooVerticalStack = (EnXSAOrientationStack = xsaVertical)
     Let BooAsListObject = (EnXSADumpMode = xsaAsListObject)
     Let BooIncludeHeaders = (EnXSAHeaders = xsaIncludeHeaders)
     Let BooAutoShiftCollision = (EnXSACollision = xsaAutoShiftCollision)
     Let BooSilentOverwrite = (EnXSAOverwrite = xsaSilentOverwrite)

     ' 1. DELEGATE TO INTERNAL 5-PHASE ORCHESTRATOR
     Let booIsValid = dump_mtd__fnc_batch_to_range( _
          ColRecordsets, _
          ArrStructureRecordsets, _
          LngStructureCount, _
          BooAsObjectOrStructure, _
          BooAllowAddinWrite, _
          RngStartCell, _
          RecordsetIndices, _
          LngSpacing, _
          BooVerticalStack, _
          BooAsListObject, _
          EnXSATableStyle, _
          NewListObjectName, _
          BooIncludeHeaders, _
          BooAutoShiftCollision, _
          BooSilentOverwrite, _
          StrErrorMsgOut)

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let XSADumpBatch = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function

' ------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE
' Comments:     Stateless public API entry point for dumping a single standalone
'               XSARecordset instance into a worksheet via XSADumpBatch (zero
'               circular references, full ListObject styling, collision dodging,
'               and reverse back-binding).
' Arguments:    ObjRecordset          - Source XSARecordset instance to dump
'               RngStartCell          - Initial anchor Excel.Range cell on target sheet
'               LngSpacing            - Optional empty rows/columns gap
'               EnXSADumpMode         - Optional raw range or native ListObject mode
'               NewListObjectName     - Optional custom table name ("", "-", or name)
'               EnXSATableStyle       - Optional predefined Excel table style
'               EnXSAHeaders          - Optional header inclusion flag for raw range mode
'               EnXSACollision        - Optional auto-shift collision avoidance behavior
'               EnXSAOverwrite        - Optional silent or interactive overwrite policy
'               StrErrorMsgOut        - ByRef output descriptive error message string
'               BooAllowAddinWrite    - Optional: True to allow dumping into ThisWorkbook
' Returns:      Boolean               - True if single-recordset dump succeeds
' ------------------------------------------------------------------------------
' Date          Developer           Action
' ------------------------------------------------------------------------------
' 27/11/26      Roccou & Gemini     Refactored v2.3: XSADump* naming + Boolean True flag
'----------------------------------------------------------
Public Function XSADumpSingleRecordset( _
     ByRef ObjRecordset As XSARecordset, _
     ByRef RngStartCell As Excel.Range, _
     Optional ByVal LngSpacing As Long = 1&, _
     Optional ByVal EnXSADumpMode As En_XSA_DUMP_MODE = xsaAsRawRange, _
     Optional ByVal NewListObjectName As String = VBA.vbNullString, _
     Optional ByVal EnXSATableStyle As En_XSA_DUMP_TABLESTYLE = xsaTblStyleDefault, _
     Optional ByVal EnXSAHeaders As En_XSA_DUMP_HEADERS = xsaIncludeHeaders, _
     Optional ByVal EnXSACollision As En_XSA_DUMP_COLLISION = xsaAutoShiftCollision, _
     Optional ByVal EnXSAOverwrite As En_XSA_DUMP_OVERWRITE = xsaSilentOverwrite, _
     Optional ByRef StrErrorMsgOut As String = VBA.vbNullString, _
     Optional ByVal BooAllowAddinWrite As Boolean = False) As Boolean

     ' VARIABLES DECLARATION ZONE -------------------------------
     Const sFn As String = "XSADumpSingleRecordset"
     Dim colSingleBatch As VBA.Collection
     Dim arrEmptyUdt() As TXSARecordset
     Dim booIsValid As Boolean

     ' PROGRAM BODY ZONE ----------------------------------------
     On Error GoTo EH

     ' VARIABLES ASIGNATION ZONE --------------------------------
     Set colSingleBatch = Nothing
     Let StrErrorMsgOut = VBA.vbNullString
     Let booIsValid = True

     ' 1. INITIAL GUARD VALIDATION ON RECORDSET INSTANCE
     If ObjRecordset Is Nothing Then
          Let booIsValid = False
          Let StrErrorMsgOut = sFn & "-Error: Source XSARecordset reference is Nothing."
     End If

     ' 2. WRAP SINGLE RECORDSET INTO EPHEMERAL COLLECTION & DELEGATE TO XSADumpBatch
     If booIsValid Then
          Set colSingleBatch = New VBA.Collection
          Call colSingleBatch.Add(ObjRecordset)

          Let booIsValid = XSADumpBatch( _
               colSingleBatch, _
               arrEmptyUdt, _
               0&, _
               True, _
               BooAllowAddinWrite, _
               RngStartCell, _
               VBA.vbNullString, _
               LngSpacing, _
               xsaVertical, _
               EnXSADumpMode, _
               NewListObjectName, _
               EnXSATableStyle, _
               EnXSAHeaders, _
               EnXSACollision, _
               EnXSAOverwrite, _
               StrErrorMsgOut)
     End If

EH:  ' PROGRAM FOOTER ZONE --------------------------------------
     If VBA.Err.Number <> 0& Then Let booIsValid = False
     Let XSADumpSingleRecordset = booIsValid

     ' CLEANUP ZONE ---------------------------------------------
     Set colSingleBatch = Nothing
     Erase arrEmptyUdt
     Call xsa_core__prc_error_raise(sFn, VBA.Err.Description)

End Function





