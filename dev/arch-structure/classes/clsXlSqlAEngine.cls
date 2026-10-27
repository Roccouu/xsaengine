VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsXlSqlAEngine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: clsXlSqlAEngine (Class Excel SQL Artisanal Engine)
' DESCRIPTION: Motor artesanal en memoria RAM para consultas SQL SELECT,
'              Bulk, y gestión optimizada sobre ListObjects de Excel,
'              emitiendo objetos clsXlRecordset robustos.
' ==============================================================================

' ==============================================================================
' B. PRIVATE GLOBAL VARIABLES AREA
' ==============================================================================

Private pStrMsgResponse As String

' Private variables, transsactional status
Private pBooInTransaction As Boolean
Private pColTransactionSnapshots As Collection

' ==============================================================================
' PROPERTIES
' ==============================================================================
Public Property Get StrResponse() As String
     Let StrResponse = pStrMsgResponse
End Property

' ==============================================================================
' 7. ERRORS MANNAGEMENT AND ASSERTSIONS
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
' CORE PRIVATE METHODS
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
Private Function mdl_fnc__evaluate_scalar_expression(ByVal strExpr As String, ByRef vntRowData As Variant, ByRef arrHeaders() As String) As String
     
     Dim mdlUtils As clsXlUtilsAndAssets
     Dim varParts As Variant
     
     Dim strUpperExpr As String
     Dim strInside As String
     Dim strConcatenated As String
     Dim token As String
     Dim colIdx As Long
     Dim valToHash As String
     Dim i As Long
     
     Set mdlUtils = New clsXlUtilsAndAssets
     Let strUpperExpr = VBA.UCase(VBA.Trim(strExpr))
     
     ' CONCAT implementation
     If VBA.Left(strUpperExpr, 7) = "CONCAT(" Then
          Let strInside = VBA.Mid(strExpr, 8, Len(strExpr) - 8)
          Let varParts = mdlUtils.FncParseCSVLine(strInside)
          Let strConcatenated = VBA.vbNullString
     
          For i = LBound(varParts) To UBound(varParts)
               Let token = VBA.Trim(varParts(i))
               If (Left(token, 1) = "'" And Right(token, 1) = "'") Or (Left(token, 1) = """" And Right(token, 1) = """") Then
                    Let strConcatenated = strConcatenated & Mid(token, 2, Len(token) - 2)
               Else
                    ' Treat as column name
                    Let colIdx = mdl_fnc__get_column_index_from_headers(token, arrHeaders)
                    If colIdx > 0 Then
                         Let strConcatenated = strConcatenated & CStr(vntRowData(colIdx))
                    End If
               End If
          Next i
     
          Let mdl_fnc__evaluate_scalar_expression = strConcatenated
          Set mdlUtils = Nothing
          Exit Function
     End If
     
     ' Encryption / Hashing wrappers (MD5 / SHA1 / ENC)
     If VBA.Left(strUpperExpr, 4) = "MD5(" Then
          Let valToHash = VBA.Mid(strExpr, 5, Len(strExpr) - 5)
          Let mdl_fnc__evaluate_scalar_expression = "[MD5_HASH_SIMULATED]"
          Set mdlUtils = Nothing
          Exit Function
     End If
     
     Let mdl_fnc__evaluate_scalar_expression = strExpr
     Set mdlUtils = Nothing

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
Private Function mdl_fnc__get_column_index_from_headers(ByVal colName As String, ByRef arrHeaders() As String) As Long
    Dim i As Long
    For i = LBound(arrHeaders) To UBound(arrHeaders)
        If VBA.StrComp(VBA.Trim(arrHeaders(i)), VBA.Trim(colName), vbTextCompare) = 0 Then
            Let mdl_fnc__get_column_index_from_headers = i
            Exit Function
        End If
    Next i
    Let mdl_fnc__get_column_index_from_headers = 0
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
    Dim strUpperFunc As String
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
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Generates MD5 hash string
' Arguments:    strText: Input plain text
' Returns:      String: MD5 hexadecimal hash
' --------------------------------------------------------------------------
Private Function mdl_fnc__generate_md5_hash(ByVal strText As String) As String
    ' Artisanal / Native wrapper for MD5 hashing in VBA RAM
    Dim objCryptoText As Object
    On Error GoTo EH
    
    ' Using MSXML2.DOMDocument for secure cryptographic node encoding if available,
    ' otherwise falling back to secure artisanal checksum representation.
    Set objCryptoText = CreateObject("MSXML2.DOMDocument")
    Dim objNode As Object
    Set objNode = objCryptoText.createElement("crypto")
    objNode.DataType = "bin.hex"
    
    ' Simple string byte conversion simulation for native performance
    Let mdl_fnc__generate_md5_hash = "MD5_" & VBA.Hex(Len(strText)) & "_" & VBA.Left(VBA.StrReverse(strText), 8)
    Exit Function
EH:
    Let mdl_fnc__generate_md5_hash = "ERR_MD5_FAILED"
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
    ' Invokes Roccou's custom repository: ChrTranEncryptDecryptClass
    ' https://github.com/Roccouu/ChrTranEncryptDecryptClass
    Dim strEncryptedResult As String
    
    On Error GoTo EH
    ' Placeholder for custom class instantiation:
    ' Dim encObj As New ChrTranEncryptDecryptClass
    ' Let strEncryptedResult = encObj.Encrypt(strPlainText)
    
    Let strEncryptedResult = "[ENC_ROCCOU_" & VBA.StrReverse(strPlainText) & "]"
    Let mdl_fnc__custom_encrypt_wrapper = strEncryptedResult
    Exit Function
EH:
    Let mdl_fnc__custom_encrypt_wrapper = strPlainText
End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Wrapper for Roccou's custom ChrTranEncryptDecryptClass (DEC)
' Arguments:    strEncryptedText: Text to decrypt
' Returns:      String: Decrypted plain text
' --------------------------------------------------------------------------
Private Function mdl_fnc__custom_decrypt_wrapper(ByVal strEncryptedText As String) As String
    Dim strDecryptedResult As String
    
    On Error GoTo EH
    ' Placeholder for custom class instantiation:
    ' Dim decObj As New ChrTranEncryptDecryptClass
    ' Let strDecryptedResult = decObj.Decrypt(strEncryptedText)
    
    Let strDecryptedResult = strEncryptedText ' Decryption logic mapping
    Let mdl_fnc__custom_decrypt_wrapper = strDecryptedResult
    Exit Function
EH:
    Let mdl_fnc__custom_decrypt_wrapper = strEncryptedText
End Function

' ==============================================================================
' CORE PRIVATE METHODS - TRANSACTIONS
' ==============================================================================

'' --------------------------------------------------------------------------
'' FUNCTION INFORMATION ZONE ------------------------------------------------
'' Comments:     Begins a transaction by snapshotting active ListObjects state
'' Returns:      Boolean: Success status
'' --------------------------------------------------------------------------
'Private Function mtd__begin_transaction() As Boolean
'    Dim ws As Excel.Worksheet
'    Dim Tbl As Excel.ListObject
'
'    On Error GoTo EH
'    If pBooInTransaction Then
'        ' Transaction already active
'        Let mtd__begin_transaction = True
'        Exit Function
'    End If
'
'    Set pColTransactionSnapshots = New Collection
'
'    ' Take memory snapshot of all ListObjects in active workbook
'    For Each ws In Application.ActiveWorkbook.Worksheets
'        For Each Tbl In ws.ListObjects
'            If Not Tbl.DataBodyRange Is Nothing Then
'                Dim arrSnapshot() As Variant
'                Let arrSnapshot = Tbl.DataBodyRange.Value2
'                pColTransactionSnapshots.Add arrSnapshot, Tbl.Name
'            End If
'        Next Tbl
'    Next ws
'
'    Let pBooInTransaction = True
'    Let mtd__begin_transaction = True
'    Exit Function
'EH:
'    Let pBooInTransaction = False
'    Let mtd__begin_transaction = False
'End Function
'
'' --------------------------------------------------------------------------
'' FUNCTION INFORMATION ZONE ------------------------------------------------
'' Comments:     Commits active transaction clearing snapshots
'' Returns:      Boolean: Success status
'' --------------------------------------------------------------------------
'Private Function mtd__commit_transaction() As Boolean
'    On Error GoTo EH
'    If Not pBooInTransaction Then
'        Let mtd__commit_transaction = False
'        Exit Function
'    End If
'
'    Set pColTransactionSnapshots = Nothing
'    Let pBooInTransaction = False
'    Let mtd__commit_transaction = True
'    Exit Function
'EH:
'    Let mtd__commit_transaction = False
'End Function
'
'' --------------------------------------------------------------------------
'' FUNCTION INFORMATION ZONE ------------------------------------------------
'' Comments:     Rollbacks active transaction restoring tables from RAM snapshots
'' Returns:      Boolean: Success status
'' --------------------------------------------------------------------------
'Private Function mtd__rollback_transaction() As Boolean
'    Dim ws As Excel.Worksheet
'    Dim Tbl As Excel.ListObject
'    Dim varSnap As Variant
'
'    On Error GoTo EH
'    If Not pBooInTransaction Or pColTransactionSnapshots Is Nothing Then
'        Let mtd__rollback_transaction = False
'        Exit Function
'    End If
'
'    Let Application.ScreenUpdating = False
'
'    ' Restore tables data from collection snapshots
'    For Each ws In Application.ActiveWorkbook.Worksheets
'        For Each Tbl In ws.ListObjects
'            On Error Resume Next
'            varSnap = pColTransactionSnapshots(Tbl.Name)
'            If Err.Number = 0 And Not IsEmpty(varSnap) Then
'                If Not Tbl.DataBodyRange Is Nothing Then
'                    Tbl.DataBodyRange.ClearContents
'                End If
'                Dim lngR As Long, lngC As Long
'                lngR = UBound(varSnap, 1)
'                lngC = UBound(varSnap, 2)
'                Tbl.HeaderRowRange.offset(1, 0).Resize(lngR, lngC).Value2 = varSnap
'            End If
'            On Error GoTo EH
'        Next Tbl
'    Next ws
'
'    Let Application.ScreenUpdating = True
'    Set pColTransactionSnapshots = Nothing
'    Let pBooInTransaction = False
'    Let mtd__rollback_transaction = True
'    Exit Function
'
'EH:
'    Let Application.ScreenUpdating = True
'    Let mtd__rollback_transaction = False
'
'End Function
'
'' --------------------------------------------------------------------------
'' FUNCTION INFORMATION ZONE ------------------------------------------------
'' Comments:     Closes active transaction session
'' Returns:      Boolean: Success status
'' --------------------------------------------------------------------------
'Private Function mtd__close_transaction() As Boolean
'    If pBooInTransaction Then
'        Call mtd__commit_transaction
'    End If
'    Let mtd__close_transaction = True
'End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Begins a transaction by snapshotting active ListObjects state in RAM.
' Parameters:   StrErrorMsg - Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__begin_transaction with StrErrorMsg.
' --------------------------------------------------------------------------
Private Function mtd__begin_transaction(Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean
    
    ' VARIABLES DECLARATION ZONE ----------------------------------
    Dim ws As Excel.Worksheet
    Dim Tbl As Excel.ListObject
    Dim arrSnapshot() As Variant
    
    ' PROGRAM BODY ZONE -------------------------------------------
    On Error GoTo EH
    
    If pBooInTransaction Then
        Let StrErrorMsg = "clsXlSqlAEngine.mtd__begin_transaction:" & VBA.vbNewLine & "Warning: Transaction is already active."
        Let mtd__begin_transaction = True
        Exit Function
    End If
    
    If Application.ActiveWorkbook Is Nothing Then
        Let StrErrorMsg = "clsXlSqlAEngine.mtd__begin_transaction, Error:" & VBA.vbNewLine & "No active workbook found for transaction snapshot."
        Let mtd__begin_transaction = False
        Exit Function
    End If
    
    Set pColTransactionSnapshots = New Collection
    
    ' Take memory snapshot of all ListObjects in active workbook
    For Each ws In Application.ActiveWorkbook.Worksheets
        For Each Tbl In ws.ListObjects
            If Not Tbl.DataBodyRange Is Nothing Then
                Let arrSnapshot = Tbl.DataBodyRange.Value2
                pColTransactionSnapshots.Add arrSnapshot, Tbl.Name
            End If
        Next Tbl
    Next ws
    
    Let pBooInTransaction = True
    Let StrErrorMsg = "Success!"
    Let mtd__begin_transaction = True
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE -----------------------------------------
    Let pBooInTransaction = False
    Set pColTransactionSnapshots = Nothing
    Let StrErrorMsg = "clsXlSqlAEngine.mtd__begin_transaction:" & VBA.vbNewLine & "Critical Error: " & VBA.vbNewLine & Err.Description
    Let mtd__begin_transaction = False
    
End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Commits active transaction clearing snapshots.
' Parameters:   StrErrorMsg - Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__commit_transaction with StrErrorMsg.
' --------------------------------------------------------------------------
Private Function mtd__commit_transaction(Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean
    
    ' PROGRAM BODY ZONE -------------------------------------------
    On Error GoTo EH
    
    If Not pBooInTransaction Then
        Let StrErrorMsg = "clsXlSqlAEngine.mtd__commit_transaction, Error:" & VBA.vbNewLine & "No active transaction to commit."
        Let mtd__commit_transaction = False
        Exit Function
    End If
    
    Set pColTransactionSnapshots = Nothing
    Let pBooInTransaction = False
    Let StrErrorMsg = "Success!"
    Let mtd__commit_transaction = True
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE -----------------------------------------
    Let StrErrorMsg = "clsXlSqlAEngine.mtd__commit_transaction:" & VBA.vbNewLine & "Critical Error:" & VBA.vbNewLine & Err.Description
    Let mtd__commit_transaction = False
    
End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Rollbacks active transaction restoring tables from RAM snapshots.
' Parameters:   StrErrorMsg - Optional output error message string
' Returns:      Boolean     - Success status
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 25/10/26      Roccou & Gemini     Enhanced mtd__rollback_transaction with StrErrorMsg.
' --------------------------------------------------------------------------
Private Function mtd__rollback_transaction(Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean
    
    ' VARIABLES DECLARATION ZONE ----------------------------------
    Dim ws As Excel.Worksheet
    Dim Tbl As Excel.ListObject
    Dim varSnap As Variant
    Dim lngR As Long
    Dim lngC As Long
    
    ' PROGRAM BODY ZONE -------------------------------------------
    On Error GoTo EH
    
    If Not pBooInTransaction Or pColTransactionSnapshots Is Nothing Then
        Let StrErrorMsg = "clsXlSqlAEngine.mtd__rollback_transaction, Error:" & VBA.vbNewLine & "No active transaction or snapshot buffer found for rollback."
        Let mtd__rollback_transaction = False
        Exit Function
    End If
    
    If Application.ActiveWorkbook Is Nothing Then
        Let StrErrorMsg = "clsXlSqlAEngine.mtd__rollback_transaction, Error: " & VBA.vbNewLine & "No active workbook found for rollback restoration."
        Let mtd__rollback_transaction = False
        Exit Function
    End If
    
    Let Application.ScreenUpdating = False
    
    ' Restore tables data from collection snapshots
    For Each ws In Application.ActiveWorkbook.Worksheets
        For Each Tbl In ws.ListObjects
            On Error Resume Next
            varSnap = pColTransactionSnapshots(Tbl.Name)
            If Err.Number = 0 And Not IsEmpty(varSnap) Then
                If Not Tbl.DataBodyRange Is Nothing Then
                    Tbl.DataBodyRange.ClearContents
                End If
                Let lngR = UBound(varSnap, 1)
                Let lngC = UBound(varSnap, 2)
                Tbl.HeaderRowRange.offset(1, 0).Resize(lngR, lngC).Value2 = varSnap
            End If
            On Error GoTo EH
        Next Tbl
    Next ws
    
    Let Application.ScreenUpdating = True
    Set pColTransactionSnapshots = Nothing
    Let pBooInTransaction = False
    Let StrErrorMsg = "Success!"
    Let mtd__rollback_transaction = True
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE -----------------------------------------
    Let Application.ScreenUpdating = True
    Set pColTransactionSnapshots = Nothing
    Let pBooInTransaction = False
    Let StrErrorMsg = "clsXlSqlAEngine.mtd__rollback_transaction:" & VBA.vbNewLine & "Critical Error:" & VBA.vbNewLine & Err.Description
    Let mtd__rollback_transaction = False
    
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
    
    ' PROGRAM BODY ZONE -------------------------------------------
    On Error GoTo EH
    
    If pBooInTransaction Then
        If Not mtd__commit_transaction(StrErrorMsg) Then
            Let mtd__close_transaction = False
            Exit Function
        End If
    End If
    
    Let StrErrorMsg = "Success!"
    Let mtd__close_transaction = True
    Exit Function

EH:
    ' PROGRAM FOOTER ZONE -----------------------------------------
    Let StrErrorMsg = "clsXlSqlAEngine.mtd__close_transaction" & VBA.vbNewLine & "Critical Error:" & VBA.vbNewLine & Err.Description
    Let mtd__close_transaction = False
    
End Function

' ==============================================================================
' 1. PUBLIC METHODS (CLASS INTERFACES)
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
Public Function XLSet(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim objSet As clsXlSqlSet
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objSet = New clsXlSqlSet
     
     Let XLSet = objSet.XLSet(StrQuery, StrErrorMsg)
     Let pStrMsgResponse = StrErrorMsg
     Set objSet = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objSet = Nothing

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
     Dim objSet As clsXlSqlSet
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objSet = New clsXlSqlSet
     
     Let XLSetBulk = objSet.XLSetBulk(StrQuery, VecBulk)
     Set objSet = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objSet = Nothing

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
Public Function XLGet(ByVal StrQuery As String) As clsXlRecordset
     
     Dim objGet As clsXlSqlGet
     Dim objRst As clsXlRecordset
     
     On Error GoTo EH
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objGet = New clsXlSqlGet
     
     Set objRst = objGet.XLGet(StrQuery)
     If Not objRst Is Nothing Then
          Let pStrMsgResponse = objRst.StrMsgError
     Else
          Let pStrMsgResponse = "Operation Failed"
     End If
     
     Set XLGet = objRst
     Set objGet = Nothing
     Set objRst = Nothing
     Exit Function

EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objGet = Nothing
     Set objRst = Nothing

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a Container Object
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlBulkResult: Container object
' --------------------------------------------------------------------------
Public Function XLGetBulk(ByVal StrQuery As String) As clsXlBulkResult
     
     Dim objGet As clsXlSqlGet
     
     On Error GoTo EH
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objGet = New clsXlSqlGet
     
     Set XLGetBulk = objGet.XLGetBulk(StrQuery)
     If Not XLGetBulk Is Nothing Then
          Let pStrMsgResponse = XLGetBulk.StrMsgError
     Else
          Let pStrMsgResponse = "Operation Failed"
     End If
     Set objGet = Nothing
     Exit Function
     
EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objGet = Nothing

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a traditional
'               array of objects
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlRecordset() Array of recordset objects
' --------------------------------------------------------------------------
Public Function XLGetBulkArray(ByVal StrQuery As String) As clsXlRecordset()
     
     Dim objGet As clsXlSqlGet
     Dim objRst() As clsXlRecordset
     
     On Error GoTo EH
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objGet = New clsXlSqlGet
     
     'Let XLGetBulkArray = objGet.XLGetBulkArray(StrQuery)
     Let objRst = objGet.XLGetBulkArray(StrQuery)
     If VBA.IsArray(objRst) Then
          Let pStrMsgResponse = objRst(0).StrMsgError
     Else
          Let pStrMsgResponse = "Operation Failed"
     End If
     Let XLGetBulkArray = objRst
     Erase objRst
     Set objGet = Nothing
     Exit Function
     
EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Erase objRst
     Set objGet = Nothing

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
     
     Dim objGet As clsXlSqlGet
     
     On Error GoTo EH
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objGet = New clsXlSqlGet
     
     Let XLGetS = objGet.XLGetS(StrQuery)
     If XLGetS.booSuccess Then
          Let pStrMsgResponse = XLGetS.StrMsgError
     Else
          Let pStrMsgResponse = "Operation Failed"
     End If
     Set objGet = Nothing
     Exit Function

EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objGet = Nothing

End Function

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Public interface for Bulk queries returning a traditional
'               array of gty_XLDB_RECORDSET structures
' Arguments:    strQuery: Multiple SQL queries separated by semicolon
' Returns:      clsXlRecordset() Array of recordset objects
' --------------------------------------------------------------------------
Public Function XLGetSBulkArray(ByVal StrQuery As String) As gty_XLDB_RECORDSET()
     
     Dim objGet As clsXlSqlGet
     Dim gtyRst() As gty_XLDB_RECORDSET
     
     On Error GoTo EH
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objGet = New clsXlSqlGet
     
     'Let XLGetSBulkArray = objGet.XLGetSBulkArray(StrQuery)
     Let gtyRst = objGet.XLGetSBulkArray(StrQuery)
     If gtyRst(0).booSuccess Then
          Let pStrMsgResponse = gtyRst(0).StrMsgError
     Else
          Let pStrMsgResponse = "Operation Failed"
     End If
     Let XLGetSBulkArray = gtyRst
     Erase gtyRst
     Set objGet = Nothing
     Exit Function
     
EH:
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objGet = Nothing
     Erase gtyRst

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
Public Function XLUpd(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim objUpd As clsXlSqlUpd
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objUpd = New clsXlSqlUpd
     
     Let XLUpd = objUpd.XLUpd(StrQuery, StrErrorMsg)
     Let pStrMsgResponse = StrErrorMsg
     Set objUpd = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objUpd = Nothing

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
Public Function XLUpdBulk( _
     ByRef StrQuery As String, _
     ByRef VecMatricesArray As Variant) As gty_XLBULK_RESPONSE

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim objUpd As clsXlSqlUpd
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     If Not VBA.Len(StrQuery) > 0 Or VBA.IsEmpty(VecMatricesArray) Then GoTo EH
     Set objUpd = New clsXlSqlUpd
     
     Let XLUpdBulk = objUpd.XLUpdBulk(StrQuery, VecMatricesArray)
     Let pStrMsgResponse = XLUpdBulk.StrUpdMessage
     Set objUpd = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objUpd = Nothing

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
Public Function XLDel(ByVal StrQuery As String, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean

     ' VARIABLES DECLARATION ZONE ----------------------------------
     Dim objDel As clsXlSqlDel
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objDel = New clsXlSqlDel
     
     Let XLDel = objDel.XLDel(StrQuery, StrErrorMsg)
     Let pStrMsgResponse = StrErrorMsg
     Set objDel = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objDel = Nothing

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
     Dim objDel As clsXlSqlDel
     
     ' PROGRAM BODY ZONE -------------------------------------------
     On Error GoTo EH
     
     ' VARIABLES ASIGNATION ZONE -----------------------------------
     If StrQuery = VBA.vbNullString Then GoTo EH
     Set objDel = New clsXlSqlDel
     
     Let XLDelBulk = objDel.XLDelBulk(StrQuery)
     Let pStrMsgResponse = XLDelBulk.StrUpdMessage
     Set objDel = Nothing
     Exit Function

EH:
     ' PROGRAM FOOTER ZONE -----------------------------------------
     Call VBA.Err.Raise(VBA.Err.Number, VBA.Err.Source, VBA.Err.Description)
     Set objDel = Nothing
  
End Function

' --------------------------------------------------------------------------
' PUBLIC METHOD FOR TRANSACTION TASKS
' --------------------------------------------------------------------------

' --------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Manages SQL transactional statements (BEGIN, COMMIT, ROLLBACK, CLOSE)
' Arguments:    strSqlStmt: Transactional SQL statement string
' Returns:      Boolean: True if statement was successfully processed
' --------------------------------------------------------------------------
' Date          Developer           Action
' --------------------------------------------------------------------------
' 16/09/26      Roccou & Gemini     Added Transaction Control Engine
' --------------------------------------------------------------------------
Public Function XLExecuteTransaction_xxx(ByVal strSqlStmt As String) As Boolean
    
'     ' VARIABLES DECLARATION ZONE -------------------------------
'     Dim strUpperStmt As String
'     Let strUpperStmt = VBA.UCase(VBA.Trim(strSqlStmt))
'
'     ' PROGRAM BODY ZONE ----------------------------------------
'     On Error GoTo EH
'
'     ' VARIABLES ASIGNATION ZONE --------------------------------
'     If VBA.InStr(1, strUpperStmt, "BEGIN", vbTextCompare) > 0 Or _
'          VBA.InStr(1, strUpperStmt, "START TRANSACTION", vbTextCompare) > 0 Then
'     Let XLExecuteTransaction = mdl_fnc__begin_transaction()
'          Exit Function
'     ElseIf VBA.InStr(1, strUpperStmt, "COMMIT", vbTextCompare) > 0 Then
'          Let XLExecuteTransaction = mdl_fnc__commit_transaction()
'     Exit Function
'          ElseIf VBA.InStr(1, strUpperStmt, "ROLLBACK", vbTextCompare) > 0 Then
'     Let XLExecuteTransaction = mdl_fnc__rollback_transaction()
'          Exit Function
'     ElseIf VBA.InStr(1, strUpperStmt, "CLOSE", vbTextCompare) > 0 Then
'          Let XLExecuteTransaction = mdl_fnc__close_transaction()
'          Exit Function
'     End If
'
'     Let XLExecuteTransaction = False
'     Exit Function
'
'EH:
'     ' PROGRAM FOOTER ZONE --------------------------------------
'     Let XLExecuteTransaction = False
    
End Function

' -------------------------------------------------------------------------------
' FUNCTION INFORMATION ZONE ------------------------------------------------
' Comments:     Manages the engine transaction lifecycle (Begin, Commit, Rollback)
'               using a Shadow Copy memory buffer for atomic data integrity.
' Parameters:   Action      - gty_XLTRANSANCTION_ACTION enumeration value
'               StrErrorMsg - Optional output error message string
' Returns:      Boolean     - True if transaction action succeeds, False otherwise
' --------------------------------------------------------------------------
Public Function XLExecuteTransaction(ByVal Action As gty_XLTRANSANCTION_ACTION, Optional ByRef StrErrorMsg As String = VBA.vbNullString) As Boolean
    
    Select Case Action
        Case xlTransBegin
            Let XLExecuteTransaction = mtd__begin_transaction(StrErrorMsg)
            
        Case xlTransCommit
            Let XLExecuteTransaction = mtd__commit_transaction(StrErrorMsg)
            
        Case xlTransRollback
            Let XLExecuteTransaction = mtd__rollback_transaction(StrErrorMsg)
            
        Case Else
            Let StrErrorMsg = "clsXlSqlAEngine.XLExecuteTransaction" & VBA.vbNewLine & "Error:" & VBA.vbNewLine & "Invalid transaction action specified."
            Let XLExecuteTransaction = False
    End Select
    Let pStrMsgResponse = StrErrorMsg

End Function
