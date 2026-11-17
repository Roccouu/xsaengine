Attribute VB_Name = "mod_exm_simple"
Option Explicit

Sub evaluation_engine()

     Dim m As XSAEngine
     Dim r As XSARecordset
     Dim ra() As XSARecordset
     Dim brs As gty_XLDB_RECORDSET
     Dim brsa() As gty_XLDB_RECORDSET
     Dim arr0 As Variant
     Dim StrMsg As String
     Dim boo As Boolean
     
     Dim transMsg As String
     Dim initialEarns As Variant
     Dim currentEarns As Variant

     Set m = New XSAEngine
     
'     ' test set normal
'     Call m.XLSet("INSERT INTO tbl_girls (*) VALUES (12, 'Mila', 1500, 1, 2)")
'     If m.XLSet("INSERT INTO tbl_girls (id, name, earns) VALUES (11, 'Sophia', 1500)") Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     If m.XLSet("INSERT INTO tbl_users (nickname, role) VALUES ('roccou', 'System Architect')") Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     If m.XLSet("INSERT INTO tbl_girls (status, earns) VALUES (1, 800)") Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     ' test set bulk
'     Let arr0 = Hoja1.Range("Y16:AC20").Value2
'     If m.XLSetBulk("INSERT BULK INTO tbl_users (*) VALUES (*)", Array(arr0)) Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     Let arr0 = Hoja1.Range("Y1:AC11").Value2
'     If m.XLSetBulk("INSERT BULK INTO tbl_girls (*) VALUES (*)", Array(arr0)) Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     If m.XLSetBulk( _
          "INSERT INTO tbl_departaments (id, departament) VALUES (5, 'Testing'); " & _
          "INSERT INTO tbl_departaments (id, departament) VALUES (6, 'Engine Core')") Then _
     Call VBA.MsgBox(m.ResponseMsg & VBA.vbNewLine & m.QueriesCorrect(0) & VBA.vbNewLine & m.QueriesCorrect(1), vbInformation, "XLS-SQL-Engine")
'     Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'
'     GoTo Success
'     ' SET Passed successfully the test!
     
     ' test get normal
     ' ---> Object
'     Set r = Nothing
'     Let boo = r.BooSuccess
'     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     Set r = Nothing
'     Set r = m.XLGet("SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000")
'     Let boo = r.BooSuccess
'     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     Set r = Nothing
'     Set r = m.XLGet("SELECT * FROM tbl_girls WHERE *")
'     Let boo = r.BooSuccess
'     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     Set r = Nothing
'     Set r = m.XLGet("SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0")
'     Let boo = r.BooSuccess
'     Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     Set r = Nothing
'     Set r = m.XLGet("SELECT * FROM tbl_departaments WHERE id = 2 OR id = 0")
'     Let boo = r.BooSuccess
'     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     Set r = Nothing
'     Set r = m.XLGet("SELECT nickname, status FROM tbl_users WHERE age >= 25")
'     Let boo = r.BooSuccess
'     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     Set r = Nothing
'     Set r = m.XLGet("SELECT nickname, role FROM tbl_users WHERE status = 0")
'     Let boo = r.BooSuccess
'     If boo Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
'     Set r = Nothing
     
     '' ---> Structure
     'Let brs = m.XLGetS("SELECT * FROM tbl_girls WHERE id = 1")
     'If brs.booSuccess Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     '
     'Let brs = m.XLGetS("SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000")
     'If brs.booSuccess Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     '
     'Let brs = m.XLGetS("SELECT * FROM tbl_girls WHERE *")
     'If brs.booSuccess Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     '
     'Let brs = m.XLGetS("SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0")
     'If brs.booSuccess Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     '
     'Let brs = m.XLGetS("SELECT nickname, status FROM tbl_users WHERE age >= 25")
     'If brs.booSuccess Then Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     ' test get bulk
     '' ---> Object collection
'     Call m.XLGetBulk( _
          "SELECT * FROM tbl_girls WHERE id = 1; " & _
          "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
          "SELECT * FROM tbl_girls WHERE *; " & _
          "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
          "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
     )
'     Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     ' ---> Object collection
     'Call m.XLGetBulk( _
          "SELECT * FROM tbl_girls WHERE id = 1; " & _
          "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
          "SELECT * FROM tbl_girls WHERE *; " & _
          "SELECT * FROM tbl_departaments WHERE id = 2 OR id = 0; " & _
          "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
     )
     'Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     ' ---> Array of Objects
     'Let ra = m.XLGetBulkArray( _
          "SELECT * FROM tbl_girls WHERE id = 1; " & _
          "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
          "SELECT * FROM tbl_girls WHERE *; " & _
          "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
          "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
     )
     'Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     ' ---> Array of structures
     'Let brsa = m.XLGetSBulkArray( _
          "SELECT * FROM tbl_girls WHERE id = 1; " & _
          "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
          "SELECT * FROM tbl_girls WHERE *; " & _
          "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
          "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
     )
     'Call VBA.MsgBox(m.ResponseMsg, vbInformation, "XLS-SQL-Engine")
     
     ' Select passed successfully!
     'GoTo Success
     
     ' test upd normal
     ' WHERE id = 0, id = 6;"
     'call m.XLUpd("UPDATE tbl_girls SET status = 0 WHERE id = 0")
     'Call m.XLUpd("UPDATE tbl_girls SET earns = 500 WHERE id = 3")
     'Call m.XLUpd("UPDATE tbl_girls SET earns = 1300 WHERE id = 1, id = 5, id = 8")
     'Call m.XLUpd("UPDATE BULK tbl_girls SET earns = 1300 WHERE id = 1, id = 5, id = 8")'Wrong qs, because unnecesary term BULK
     'Call m.XLUpd("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *")
     'Call m.XLUpd("UPDATE BULK tbl_girls SET earns = 1500 WHERE *")
     'Call m.XLUpd("UPDATE BULK tbl_girls SET * WHERE id = 0") 'Wrong qs
     'Call m.XLUpd("UPDATE BULK tbl_girls SET * WHERE *") 'Wrong qs
     'Call VBA.MsgBox(m.ResponseMsg & " Upd!")
     ' test upd bulk
     'Call m.XLUpdBulk("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *", Array(Hoja1.Range("Y1:AC11").Value2)) 'Wrong qs, because wrong array, also it is unnecesary
     'Call m.XLUpdBulk("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2))) 'Wrong qs, because wrong array, also it is unnecesary
     'Call m.XLUpdBulk("UPDATE BULK tbl_girls SET earns, status WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2))) 'Wrong qs because wrong array
     'Call m.XLUpdBulk("UPDATE BULK tbl_girls SET earns WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2))) 'Wrong qs because wrong array
     'Call m.XLUpdBulk("UPDATE BULK tbl_girls SET earns WHERE *", Array(Array(Hoja1.Range("AA1:AB11").Value2)))
     'call m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AC1").Value2)))
     'Call m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AD1").Value2))) 'Wrong qs because wrong array
     'call m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AB1").Value2)))
     'Call m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AB15").Value2))
     'Call m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AB5").Value2))
     'call m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AC11").Value2))
     'Call m.XLUpdBulk( _
          "UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *;" & _
          "UPDATE tbl_girls SET earns = 100, status = 1 WHERE id = 3;" & _
          "UPDATE BULK tbl_girls SET * WHERE *", _
          Array(Empty, Empty, Hoja1.Range("Y1:AC11").Value2) _
     )
     'Call VBA.MsgBox(m.ResponseMsg & " Upd Bulk!")

     ' Update passed successfully!
     'GoTo Success
     
     ' test del normal
'     Call m.XLDel("DELETE FROM tbl_departaments WHERE id = 6")
'     Call m.XLDel("DELETE FROM tbl_girls WHERE id = 7")
'     Call m.XLDel("DELETE FROM tbl_users WHERE status = 0 AND role = 'Guest'")
'     Call m.XLDel("DELETE BULK tbl_girls WHERE id = 2, id = 4, id = 9") ' Wrong sintax
'     Call m.XLDel("DELETE tbl_girls WHERE id = 2, id = 4, id = 9") ' Wrong sintax
'     Call m.XLDel("DELETE FROM tbl_girls WHERE id = 2, id = 4, id = 9") ' Wrong sintax
'     Call m.XLDel("DELETE BULK FROM tbl_girls WHERE id = 2, id = 4, id = 9") ' Good sintax
'     Call m.XLDel("DELETE BULK FROM tbl_girls WHERE *")
'      test del bulk
'     Call m.XLDelBulk("DELETE FROM tbl_users WHERE id = 26; DELETE FROM tbl_departaments WHERE id = 5")
     
'     ' Delete passed successfully!
'     Call VBA.MsgBox(m.ResponseMsg & " Upd Bulk!")
'     GoTo Success

     
'     ' --- TEST SUITE: TRANSACTION INTEGRITY (ACID) ---
'     ' 1. Capturar estado inicial
'     initialEarns = Hoja1.Range("B2").Value2 ' Asumiendo que id=1 está en la fila base
'
'     ' 2. Test Rollback Scenario
'     If m.XExecuteTransaction(xlTransBegin) Then
'         ' Modificamos intencionalmente el dato
'         Call m.XUpd("UPDATE tbl_girls SET earns = 7777 WHERE id = 1", transMsg)
'
'         ' Simulamos un fallo y ordenamos ROLLBACK
'         If m.XExecuteTransaction(xlTransRollback) Then
'             currentEarns = Hoja1.Range("B2").Value2
'             If currentEarns = initialEarns Then
'                 Call VBA.MsgBox("¡ROLLBACK exitoso! Los datos se restauraron al estado original de forma impecable.", vbInformation, "XLS-SQL-Engine Test")
'             Else
'                 Call VBA.MsgBox("Error de Rollback: Los datos no coincidieron con el snapshot.", vbCritical, "XLS-SQL-Engine Test")
'             End If
'         End If
'     End If
'
'     ' 3. Test Commit Scenario
'     If m.XLExecuteTransaction(xlTransBegin, transMsg) Then
'         Call m.XLUpd("UPDATE tbl_girls SET earns = 5555 WHERE id = 1", transMsg)
'
'         ' Consolidamos cambios con COMMIT
'         If m.XLExecuteTransaction(xlTransCommit, transMsg) Then
'             currentEarns = Hoja1.Range("B2").Value2
'             If currentEarns = 5555 Then
'                 Call VBA.MsgBox("¡COMMIT exitoso! Los cambios se consolidaron permanentemente.", vbInformation, "XLS-SQL-Engine Test")
'             End If
'         End If
'     End If

Success:
     Set m = Nothing
     Set r = Nothing
     Erase ra
     Erase brsa
     Let initialEarns = Empty
     Let currentEarns = Empty

End Sub

Sub evaluation_engine_modular()
'
'     Dim m As clsXlSqlAEngine
'     Dim r As clsXlRecordset
'     Dim br As clsXlBulkResult
'     Dim ra() As clsXlRecordset
'     Dim c As gty_XLBULK_RESPONSE
'     Dim brs() As gty_XLDB_RECORDSET
'     Dim arr0 As Variant
'     Dim StrMsg As String
'     Dim boo As Boolean
'
'     Dim transMsg As String
'     Dim initialEarns As Variant
'     Dim currentEarns As Variant
'
'     Set m = New clsXlSqlAEngine
'
'     ' test set normal
'     'If m.XLSet("INSERT INTO tbl_girls (id, name, earns) VALUES (11, 'Sophia', 1500)", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'If m.XLSet("INSERT INTO tbl_users (nickname, role) VALUES ('roccou', 'System Architect')", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'If m.XLSet("INSERT INTO tbl_girls (status, earns) VALUES (1, 800)", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     ' test set bulk
'     'Let arr0 = Hoja1.Range("Y16:AC20").Value2
'     'Let c = m.XLSetBulk("INSERT BULK INTO tbl_users (*) VALUES (*)", Array(arr0))
'     'Let arr0 = Hoja1.Range("Y1:AC11").Value2
'     'Let c = m.XLSetBulk("INSERT BULK INTO tbl_girls (*) VALUES (*)", Array(arr0))
'     'If c.BooSuccess Then Call VBA.MsgBox(c.VecMessage(0), vbInformation, "XLS-SQL-Engine")
'     'Let c = m.XLSetBulk( _
'          "INSERT INTO tbl_departaments (id, departament) VALUES (5, 'Testing'); " & _
'          "INSERT INTO tbl_departaments (id, departament) VALUES (6, 'Engine Core')")
'     'If c.BooSuccess Then Call VBA.MsgBox(c.VecMessage(0) & VBA.vbNewLine & c.VecMessage(1), vbInformation, "XLS-SQL-Engine")
'
'     'GoTo Success
'     ' SET Passed successfully the test!
'
'     ' test get normal
'     ' ---> Object
'     'Set r = m.XLGet("SELECT * FROM tbl_girls WHERE id = 1")
'     'Let boo = r.BooSuccess
'     'If boo Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     'Set r = Nothing
'     'Set r = m.XLGet("SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000")
'     'Let boo = r.BooSuccess
'     'If boo Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     'Set r = Nothing
'     'Set r = m.XLGet("SELECT * FROM tbl_girls WHERE *")
'     'Let boo = r.BooSuccess
'     'If boo Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     'Set r = Nothing
'     'Set r = m.XLGet("SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0")
'     'Let boo = r.BooSuccess
'     'If boo Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     'Set r = Nothing
'     'Set r = m.XLGet("SELECT nickname, status FROM tbl_users WHERE age >= 25")
'     'Let boo = r.BooSuccess
'     'If boo Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     'Set r = Nothing
'
'     '' ---> Structure
'     'Let brs = m.XLGetS("SELECT * FROM tbl_girls WHERE id = 1")
'     'If brs.BooSuccess Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     '
'     'Let brs = m.XLGetS("SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000")
'     'If brs.BooSuccess Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     '
'     'Let brs = m.XLGetS("SELECT * FROM tbl_girls WHERE *")
'     'If brs.BooSuccess Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     '
'     'Let brs = m.XLGetS("SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0")
'     'If brs.BooSuccess Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     '
'     'Let brs = m.XLGetS("SELECT nickname, status FROM tbl_users WHERE age >= 25")
'     'If brs.BooSuccess Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'
'     ' test get bulk
'     '' ---> Object collection
'     'Set br = m.XLGetBulk( _
'     '     "SELECT * FROM tbl_girls WHERE id = 1; " & _
'     '     "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
'     '     "SELECT * FROM tbl_girls WHERE *; " & _
'     '     "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
'     '     "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
'     ')
'     'Let boo = br.BooSuccess
'     'If boo Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'     'Set r = Nothing
'
'     '' ---> Array of Objects
'     'Let ra = m.XLGetBulkArray( _
'     '     "SELECT * FROM tbl_girls WHERE id = 1; " & _
'     '     "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
'     '     "SELECT * FROM tbl_girls WHERE *; " & _
'     '     "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
'     '     "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
'     ')
'     'Let boo = ra(0).BooSuccess
'     'If boo Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'
'     '' ---> Array of structures
'     'Let brs = m.XLGetSBulkArray( _
'     '     "SELECT * FROM tbl_girls WHERE id = 1; " & _
'     '     "SELECT name, earns FROM tbl_girls WHERE status = 1 AND earns > 1000; " & _
'     '     "SELECT * FROM tbl_girls WHERE *; " & _
'     '     "SELECT * FROM tbl_users WHERE departament = 2 OR departament = 0; " & _
'     '     "SELECT nickname, status FROM tbl_users WHERE age >= 25" _
'     ')
'     'Let boo = brs(0).BooSuccess
'     'If boo Then Call VBA.MsgBox(m.StrResponse, vbInformation, "XLS-SQL-Engine")
'
'     ' Select passed successfully!
'     'GoTo Success
'
'     ' test upd normal
'     'WHERE id = 0, id = 6;" & _
'     Set m = New clsXlSqlAEngine
'     'If m.XLUpd("UPDATE tbl_girls SET status = 0 WHERE id = 0") Then Call VBA.MsgBox("OK!")
'     'If m.XLUpd("UPDATE tbl_girls SET earns = 500 WHERE id = 3", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'If m.XLUpd("UPDATE tbl_girls SET earns = 1300 WHERE id = 1, id = 5, id = 8", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'If m.XLUpd("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'If m.XLUpd("UPDATE BULK tbl_girls SET earns = 1200 WHERE *", strMsg) Then Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'If m.XLUpd("UPDATE BULK tbl_girls SET * WHERE id = 0", strMsg) Then
'     '     Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'Else
'     '     Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'End If
'     'If m.XLUpd("UPDATE BULK tbl_girls SET * WHERE *", strMsg) Then
'     '     Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'Else
'     '     Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     'End If
'
'     ' test upd bulk
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *", Array(Hoja1.Range("Y1:AC11").Value2))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2)))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET earns, status WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2)))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET earns WHERE *", Array(Array(Hoja1.Range("Y1:AC11").Value2)))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET earns WHERE *", Array(Array(Hoja1.Range("AA1:AB11").Value2)))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AC1").Value2)))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AD1").Value2)))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE id = 10", Array(Array(Hoja1.Range("Y1:AB1").Value2)))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AB15").Value2))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AB5").Value2))
'     'Let c = m.XLUpdBulk("UPDATE BULK tbl_girls SET * WHERE *", Array(Hoja1.Range("Y1:AC11").Value2))
'     'Let c = m.XLUpdBulk( _
'     '     "UPDATE BULK tbl_girls SET earns = 1200, status = 1 WHERE *;" & _
'     '     "UPDATE tbl_girls SET earns = 100, status = 1 WHERE id = 3;" & _
'     '     "UPDATE BULK tbl_girls SET * WHERE *", _
'     '     Array(Empty, Empty, Hoja1.Range("Y1:AC11").Value2) _
'     ')
'     'If c.BooSuccess Then
'     '     Call VBA.MsgBox(m.StrResponse)
'     'Else
'     '     Call VBA.MsgBox(c.StrUpdMessage)
'     'End If
'
'     ' Update passed successfully!
'     'GoTo Success
'
'     ' test del normal
'     'Let boo = m.XLDel("DELETE FROM tbl_girls WHERE id = 7", strMsg)
'     'Let boo = m.XLDel("DELETE FROM tbl_users WHERE status = 0 AND role = 'Guest'", strMsg)
'     'Let boo = m.XLDel("DELETE BULK tbl_girls WHERE id = 2, id = 4, id = 9", strMsg)' Wrong sintax
'     'Let boo = m.XLDel("DELETE tbl_girls WHERE id = 2, id = 4, id = 9", strMsg)' Wrong sintax
'     'Let boo = m.XLDel("DELETE FROM tbl_girls WHERE id = 2, id = 4, id = 9", strMsg) ' Wrong sintax
'     'Let boo = m.XLDel("DELETE BULK FROM tbl_girls WHERE id = 2, id = 4, id = 9", strMsg) ' Good sintax
'     'Let boo = m.XLDel("DELETE BULK FROM tbl_girls WHERE *", strMsg)
'     'Call VBA.MsgBox(strMsg, vbInformation, "XLS-SQL-Engine")
'     ' test del bulk
'     'Let c = m.XLDelBulk("DELETE FROM tbl_users WHERE id = 26; DELETE FROM tbl_departaments WHERE id = 5")
'     'If c.BooSuccess Then
'     '     Call VBA.MsgBox(m.StrResponse)
'     'Else
'     '     Call VBA.MsgBox(c.StrUpdMessage)
'     'End If
'
'     ' Delete passed successfully!
'
'
''     ' --- TEST SUITE: TRANSACTION INTEGRITY (ACID) ---
''     ' 1. Capturar estado inicial
''     initialEarns = Hoja1.Range("B2").Value2 ' Asumiendo que id=1 está en la fila base
''
''     ' 2. Test Rollback Scenario
''     If m.XLExecuteTransaction(xlTransBegin, transMsg) Then
''         ' Modificamos intencionalmente el dato
''         Call m.XLUpd("UPDATE tbl_girls SET earns = 7777 WHERE id = 1", transMsg)
''
''         ' Simulamos un fallo y ordenamos ROLLBACK
''         If m.XLExecuteTransaction(xlTransRollback, transMsg) Then
''             currentEarns = Hoja1.Range("B2").Value2
''             If currentEarns = initialEarns Then
''                 Call VBA.MsgBox("¡ROLLBACK exitoso! Los datos se restauraron al estado original de forma impecable.", vbInformation, "XLS-SQL-Engine Test")
''             Else
''                 Call VBA.MsgBox("Error de Rollback: Los datos no coincidieron con el snapshot.", vbCritical, "XLS-SQL-Engine Test")
''             End If
''         End If
''     End If
''
''     ' 3. Test Commit Scenario
''     If m.XLExecuteTransaction(xlTransBegin, transMsg) Then
''         Call m.XLUpd("UPDATE tbl_girls SET earns = 5555 WHERE id = 1", transMsg)
''
''         ' Consolidamos cambios con COMMIT
''         If m.XLExecuteTransaction(xlTransCommit, transMsg) Then
''             currentEarns = Hoja1.Range("B2").Value2
''             If currentEarns = 5555 Then
''                 Call VBA.MsgBox("¡COMMIT exitoso! Los cambios se consolidaron permanentemente.", vbInformation, "XLS-SQL-Engine Test")
''             End If
''         End If
''     End If
''
'Success:
''     Set m = Nothing
''     Set r = Nothing
''     Set br = Nothing
''     Erase ra
''     Let initialEarns = Empty
''     Let currentEarns = Empty
'
End Sub


Sub test_tables()

'     Dim m As clsXlSqlAEngine
'     Dim b As Boolean
'
'     ' test model upd
'     Set m = New clsXlSqlAEngine
'     If m.XLUpd("UPDATE tbl_girls SET status = 0 WHERE id = 0") Then Call VBA.MsgBox("OK!")
'     Set m = Nothing
'
End Sub

Sub tableranges()

'     Dim lo As Excel.ListObject
'     Dim arr As Variant
'
'     Set lo = Hoja1.ListObjects("tbl_girls")
'
'     Let arr = lo.ListRows(2).Range
'     Let arr = Empty
'     Let arr = lo.ListColumns(2).DataBodyRange
'
'     Let arr = Empty
'     Set lo = Nothing

End Sub

Sub update_rows()

'     Dim lo As Excel.ListObject
'     Dim arr As Variant
'
'     Set lo = Hoja1.ListObjects("tbl_girls")
'
'     Let arr = lo.DataBodyRange
'
'     Let arr = Array(2, "Carla", 3000, 0)
'
'     Let lo.DataBodyRange.Rows(3) = arr
'
'     Let arr = Empty
'     Set lo = Nothing

End Sub

Sub update_cols()

'     Dim lo As Excel.ListObject
'     Dim arr As Variant
'     Dim i As Single, j As Single
'
'     Set lo = Hoja1.ListObjects("tbl_girls")
'
'     Let arr = lo.DataBodyRange.Columns(4)
'
'     For i = LBound(arr) To UBound(arr)
'          For j = LBound(arr, 2) To UBound(arr, 2)
'               Debug.Print (arr(i, j))
'          Next j
'     Next i
'
'     For i = LBound(arr) To UBound(arr)
'          For j = LBound(arr, 2) To UBound(arr, 2)
'               Let arr(i, j) = j & ". A: i=" & i & " j=" & j
'               Debug.Print (arr(i, j))
'          Next j
'     Next i
'
'     Let lo.DataBodyRange.Columns(4) = arr
'
'     Let arr = Empty
'     Set lo = Nothing

End Sub

Sub update_cols_bulk()

'     Dim lo As Excel.ListObject
'     Dim m As clsXlSqlAEngine
'     Dim b As Boolean
'
'     ' test model upd
'     Set m = New clsXlSqlAEngine
'
'     Dim arr As Variant, Arr2 As Variant
'     Dim i As Single, j As Single
'
'     Set lo = Hoja1.ListObjects("tbl_girls")
'
'     Let arr = lo.DataBodyRange.Columns(4)
'     Let Arr2 = lo.DataBodyRange.Columns(3)
'
'     For i = LBound(arr) To UBound(arr)
'          For j = LBound(arr, 2) To UBound(arr, 2)
'               Debug.Print (arr(i, j))
'          Next j
'     Next i
'
'     For i = LBound(arr) To UBound(arr)
'          For j = LBound(arr, 2) To UBound(arr, 2)
'               Let arr(i, j) = j
'               Debug.Print (arr(i, j))
'          Next j
'     Next i
'
'     For i = LBound(Arr2) To UBound(Arr2)
'          For j = LBound(Arr2, 2) To UBound(Arr2, 2)
'               Let Arr2(i, j) = Arr2(i, j) - 150
'               Debug.Print (Arr2(i, j))
'          Next j
'     Next i
'
'     Let b = m.XLUpd("UPDATE BULK tbl_girls SET earns, status WHERE *", Array(Arr2, arr))
'
'     Let arr = Empty
'     Set m = Nothing
'     Set lo = Nothing
'     Let Arr2 = Empty

End Sub

Sub update_rows_bulk()

'     Dim lo As Excel.ListObject
'     Dim m As clsXlSqlAEngine
'     Dim b As Boolean
'
'     ' test model upd
'     Set m = New clsXlSqlAEngine
'
'     Dim arr As Variant, Arr2 As Variant
'     Dim i As Single, j As Single
'
'     Set lo = Hoja1.ListObjects("tbl_girls")
'
'     Let arr = lo.DataBodyRange.Rows(3)
'     Let Arr2 = lo.DataBodyRange.Rows(1)
'
'     For i = LBound(arr) To UBound(arr)
'          For j = LBound(arr, 2) To UBound(arr, 2)
'               Debug.Print (arr(i, j))
'          Next j
'     Next i
'
'     For i = LBound(arr) To UBound(arr)
'          For j = LBound(arr, 2) To UBound(arr, 2)
'               Let arr(i, j) = j
'               Debug.Print (arr(i, j))
'          Next j
'     Next i
'
'     For i = LBound(Arr2) To UBound(Arr2)
'          For j = LBound(Arr2, 2) To UBound(Arr2, 2)
'               Let Arr2(i, j) = Arr2(i, j)
'               Debug.Print (Arr2(i, j))
'          Next j
'     Next i
'
'     Let b = m.XLUpd("UPDATE BULK tbl_girls SET * WHERE id = 2, id = 1", Array(Arr2, arr))
'     Let b = m.XLUpd("UPDATE BULK tbl_girls SET * WHERE id = 2, name = Kattie", Array(Arr2, arr))
'
'     Let arr = Empty
'     Set m = Nothing
'     Set lo = Nothing
'     Let Arr2 = Empty

End Sub

Sub update_tbl_bulk()

'     Dim m As clsXlSqlAEngine
'     Dim b As Boolean
'
'     ' test model upd
'     Set m = New clsXlSqlAEngine
'
'     Dim arr As Variant
'
'     Let arr = Hoja1.Range("A9:D12").Value
'
'     Let b = m.XLUpd("UPDATE BULK tbl_girls SET * WHERE *")
'     Call VBA.MsgBox(m.StrResponse, vbInformation, "XLUpd-Engine")
'
'     Let arr = Empty
'     Set m = Nothing

End Sub

Sub insert_bulk()

'     Dim m As clsXlSqlAEngine
'     Dim b As Boolean
'     Dim c As gty_XLBULK_RESPONSE
'
'     ' test model set
'     Set m = New clsXlSqlAEngine
'
'     Dim arr As Variant
'     Let arr = Hoja1.Range("Q8:U11").Value
'
'     Let b = m.XLSet("INSERT INTO tbl_departaments (id, departament) VALUES (3, 'IT')")
'     Call VBA.MsgBox(m.StrResponse, vbInformation, "XLSQLEgine")
'
'     Let c = m.XLSetBulk( _
'     "INSERT BULK INTO tbl_girls (*) VALUES (*);" & _
'     "INSERT INTO tbl_departaments (id, departament) VALUES (4, 'Debugging')", Array(arr, Empty))
'     Call VBA.MsgBox(m.StrResponse, vbInformation, "XLSQLEgine")
'
'     Let arr = Empty
'     Set m = Nothing

End Sub

Sub del_bulk()

'     Dim m As clsXlSqlAEngine
'     Dim b As Boolean
'     Dim c As gty_XLBULK_RESPONSE
'
'     ' test model set
'     Set m = New clsXlSqlAEngine
'
'     'Let b = m.XLDel("DELETE FROM tbl_girls WHERE id = 2")
'     'Let b = m.XLDel("DELETE BULK FROM tbl_girls WHERE id = 0, id = 6")
'     'Let b = m.XLDel("DELETE FROM tbl_girls WHERE *")
'     'Let b = m.XLDel("DELETE FROM tbl_girls")
'     Let c = m.XLDelBulk( _
'     "DELETE FROM tbl_girls WHERE id = 2;" & _
'     "DELETE BULK FROM tbl_girls WHERE id = 0, id = 6;" & _
'     "DELETE BULK FROM tbl_departaments")
'
'     Set m = Nothing

End Sub

