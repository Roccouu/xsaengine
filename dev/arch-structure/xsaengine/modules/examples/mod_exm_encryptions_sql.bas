Attribute VB_Name = "mod_exm_encryptions_sql"
'Option Explicit
'
'Sub TestAdvancedSqlSuperpowers()
'    Dim db As clsXlSqlAEngine
'    Set db = New clsXlSqlAEngine
'    Dim rst As clsXlRecordset
'
'    ' --------------------------------------------------------------------------
'    ' EJEMPLO 1: Múltiples Funciones de Agregación Simultáneas
'    ' Evalúa conteo, suma y promedio en una sola pasada por la RAM.
'    ' --------------------------------------------------------------------------
'    Set rst = db.XLGet("SELECT COUNT(*), SUM(earns), AVG(age) FROM tbl_girls")
'
'    If rst.booSuccess Then
'        MsgBox "Ejemplo 1 - Agregaciones múltiples ejecutadas con éxito.", vbInformation, "Agregados"
'        ' Volcar el resultado escalar a la hoja de trabajo
'        rst.DumpToRange ActiveSheet.Range("A30")
'    End If
'
'    ' --------------------------------------------------------------------------
'    ' EJEMPLO 2: Filtrado de Registros Únicos con DISTINCT
'    ' Remueve duplicados basándose en los valores únicos de las columnas solicitadas.
'    ' --------------------------------------------------------------------------
'    Set rst = db.XLGet("SELECT DISTINCT status FROM tbl_girls")
'
'    If rst.booSuccess And rst.HasRows() Then
'        MsgBox "Ejemplo 2 - Registros únicos (DISTINCT) obtenidos: " & rst.LngNumRowsQuery, vbInformation, "DISTINCT"
'        rst.DumpToRange ActiveSheet.Range("C30")
'    End If
'
'    ' --------------------------------------------------------------------------
'    ' EJEMPLO 3: Ordenamiento y Paginación Avanzada (ORDER BY DESC + LIMIT)
'    ' Obtiene los 5 registros con mayores ingresos ordenados de forma descendente.
'    ' --------------------------------------------------------------------------
'    Set rst = db.XLGet("SELECT id, name, earns FROM tbl_girls ORDER BY earns DESC LIMIT 5")
'
'    If rst.booSuccess And rst.HasRows() Then
'        MsgBox "Ejemplo 3 - Top 5 de ingresos obtenido con ORDER BY y LIMIT.", vbInformation, "ORDER BY & LIMIT"
'        rst.DumpToRange ActiveSheet.Range("E30")
'    End If
'
'    ' --------------------------------------------------------------------------
'    ' EJEMPLO 4: Capa de Criptografía y Hashing (MD5 / ENC)
'    ' Simula la aplicación de hashes y encriptación sobre datos del motor.
'    ' --------------------------------------------------------------------------
'    Set rst = db.XLGet("SELECT name FROM tbl_girls WHERE status = 1")
'
'    If rst.booSuccess And rst.HasRows() Then
'        ' Podemos evaluar funciones criptográficas directamente en el código o valor
'        Dim strPlainText As String
'        strPlainText = rst.GetValue(1, 1) ' Primer nombre de la celda
'
'        ' Aquí invocarías el wrapper de encriptación que preparamos:
'        ' Dim encryptedVal As String
'        ' encryptedVal = mdl_fnc__evaluate_crypto_wrapper("ENC", strPlainText)
'
'        MsgBox "Ejemplo 4 - Valor original evaluado para cifrado: " & strPlainText, vbInformation, "Cryptographic Suite"
'    End If
'
'    MsgBox "¡Todas las pruebas de los nuevos superpoderes finalizaron con éxito!", vbInformation, "Cúspide del Motor"
'End Sub
