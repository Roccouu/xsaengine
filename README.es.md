<div align="center">

# XSAEngine

![XSAEngine](docs/project-arch/img-design/xsa-advanced256.svg)

## Excel SQL Artisanal Engine — Motor SQL Relacional en Memoria y DBMS Multi-BD en 100% VBA Puro

[![Language: English](https://img.shields.io/badge/Language-English-blue)](README.md)
[![Idioma: Español](https://img.shields.io/badge/Idioma-Espa%C3%B1ol-blue)](README.es.md)
[![VBA 7.1+](https://img.shields.io/badge/VBA-7.1%2B-green)](#)
[![Dependencies: Zero](https://img.shields.io/badge/Dependencies-Zero-brightgreen)](#)
[![Architecture: 32/64-Bit](https://img.shields.io/badge/Architecture-32%2F64--Bit-blue)](#)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow)](LICENSE.md)

**Un motor relacional SQL de alto rendimiento y Sistema de Gestión de Bases de Datos (DBMS) sin dependencias externas, diseñado nativamente en VBA puro para libros de Excel y complementos `.xlam`.**

[Arquitectura](#arquitectura) • [Instalación](#instalación) • [Inicio Rápido: Modo Libre](#inicio-rápido-modo-libre) • [Inicio Rápido: Modo DBMS](#inicio-rápido-modo-dbms) • [Capacidades SQL y Directivas](#capacidades-sql-y-directivas-nativas) • [Criptografía Nativa](#criptografía-nativa-en-sql-chrtran-y-encdec)

</div>

---

## Descripción General

**XSAEngine** (*Excel SQL Artisanal Engine*) lleva la ingeniería real de bases de datos relacionales directamente a Microsoft Excel sin depender de ADO, DAO, `Scripting.Dictionary`, controladores ACE/Jet ni librerías DLL externas. Al operar al 100% sobre matrices nativas en memoria RAM de VBA 7.1 (`Value2` / `FormulaR1C1`), funciona de forma idéntica en **Excel de 32 y 64 bits**, tanto en **Windows como en macOS**.

### Doble Modo de Operación

1. **Modo Libre (*Free Mode* — SQL Ad-Hoc sobre Tablas de Excel):** Consulta, cruza (`JOIN`), agrupa, actualiza y elimina registros directamente sobre tablas estándar (`Excel.ListObject`) en cualquier libro abierto (`[Libro.xlsx]Hoja!Tabla`) sin configuración previa.
2. **Modo DBMS (Motor Multi-Base de Datos):** Crea y administra bases de datos relacionales aisladas dentro de tu libro o complemento `.xlam`, con claves primarias autoincrementales, integridad referencial en cascada (`ON DELETE` / `ON UPDATE`), transacciones ACID *Copy-on-Write*, control de acceso basado en roles (RBAC) y cifrado a nivel de consulta SQL.

---

## Arquitectura

XSAEngine está construido bajo el estándar de ingeniería **Frost Atomic** utilizando estrictamente **cuatro archivos fuente modulares**, con limpieza explícita de memoria (`Erase`, `Set = Nothing`) y propagación silenciosa de errores (`SilenceMode`):

![Pipeline de Ejecución y Arquitectura Modular de XSAEngine](docs/project-web/assets/diagrams/xsa-architecture.svg)

| Archivo | Tipo de Módulo | Rol Arquitectónico |
| :--- | :--- | :--- |
| **`dis/classes/XSAEngine.cls`** | Módulo de Clase | **Núcleo del Motor y Fachada Pública (`XSA*`).** Contiene el Lexer/Parser SQL, el Motor de Ejecución en RAM, el Gestor de Catálogo DBMS, el Motor Transaccional *Copy-on-Write* (`XSA_TX_V2`), el Gestor de Sesiones RBAC, la Criptografía Nativa (`CHRTRAN` / `ENCDEC`) y el SDK de Sanitización Regional. |
| **`dis/classes/XSARecordset.cls`** | Módulo de Clase | **Contenedor Autónomo de Resultados.** Implementa un cursor estilo ADODB (`MoveFirst`, `MoveNext`, `MovePrevious`, `MoveLast`, `MoveTo`, `BOF`, `EOF`, `GetFieldValue`), telemetría de consulta y delegación sin estado para volcado a hojas. |
| **`dis/modules/mod_xsa_dump.bas`** | Módulo Estándar (`Private`) | **Equipo Publicista y Suite de Seguridad SkyGuard.** Gestiona el volcado individual y por lotes (`XSADumpBatchToRange`, `DumpToRange`) con evasión de colisiones y auditoría preventiva en 3 niveles (Libro, Hoja y Rango). |
| **`dis/modules/mod_xsa_rst.bas`** | Módulo Estándar (`Public`) | **Contrato de Datos Ligero (UDT).** Define la estructura pública `TXSARecordset` para ejecución ultrarrápida orientada a pilas/arreglos (`xsaAsStructure`) sin sobrecarga de instanciación de objetos. |

---

## Estructura del Repositorio

```text
XSAEngine/
├── README.md                        # Documentación en Inglés (Por defecto)
├── README.es.md                     # Documentación en Español
├── LICENSE.md                       # Licencia MIT
├── CONTRIBUTING.md                  # Reglas para contribuir
├── CODE_OF_CONDUCT.md               # Código de conducta para colaboradores
├── dev/                             # Archivos fuente de producción (4 módulos VBA)
│   ├── xsaengine.xlsm               # Proyecto XSAEngine XLSM (incluye ejemplos)
│   └── arch-structure/
│       └── xsaengine/
│           ├── classes/             # Archivos XSAEngine (.cls y .txt)
│           ├── modules/             # Archivos XSAEngine (.mod y .txt)
│           └── examples/            # Archivos de ejemplo *.mod
├── dis/                             # Clases y módulos estándar de XSAEngine para aplicaciones
│   ├── classes/
│   │   ├── XSAEngine.cls
│   │   └── XSARecordset.cls
│   └── modules/
│       ├── mod_xsa_rst.bas
│       └── mod_xsa_dump.bas
└── docs/                            # Recursos visuales y documentación técnica
    ├── project-arch/                # Diseño técnico y arquitectónico
    ├── project-book/                # Libro técnico y manual de usuario
    └── project-web/                 # Portal técnico (GitHub Pages)
```

---

## Instalación

1. Abre tu libro de Excel (`.xlsm`) o proyecto de complemento (`.xlam`) y presiona **`Alt + F11`** para abrir el Editor de VBA (VBE).
2. Importa los **4 archivos** ubicados en `dis/` (`Archivo` → `Importar archivo...`):
   * `XSAEngine.cls`
   * `XSARecordset.cls`
   * `mod_xsa_dump.bas`
   * `mod_xsa_rst.bas`
3. **Nota sobre Encapsulación en Add-ins:** Ambos archivos `.cls` incluyen `Attribute VB_Exposed = False` para mantenerse encapsulados dentro de tu complemento `.xlam`. Si deseas exponer `XSAEngine` directamente hacia libros externos mediante Referencias VBA, cambia `Exposed = True` en la ventana de Propiedades del VBE (`F4`).

---

## Inicio Rápido: Modo Libre

Consulta tablas `Excel.ListObject` existentes de inmediato utilizando cruces multi-tabla (`JOIN`), Expresiones de Tabla Común (`WITH`), funciones de ventana (`ROW_NUMBER()`) y vuelca los resultados formateados a una hoja:

```vb
Public Sub DemoFreeModeAnalytics()
     Dim oEngine As XSAEngine
     Dim oRst As XSARecordset
     Dim strSql As String

     Set oEngine = New XSAEngine
     Let oEngine.SilenceMode = True

     ' Consulta multi-CTE con UNION ALL, agregación, ranking de ventana y cifrado XOR
     Let strSql = _
          "WITH ConsolidatedSales AS (" & _
          "    SELECT 'Norte' AS Region, client_id, product_id, total_sale FROM sales_north " & _
          "    UNION ALL " & _
          "    SELECT 'Sur' AS Region, client_id, product_id, total_sale FROM sales_south" & _
          "), ClientSummary AS (" & _
          "    SELECT client_id, COUNT(DISTINCT product_id) AS ProductMix, SUM(total_sale) AS Revenue " & _
          "    FROM ConsolidatedSales " & _
          "    GROUP BY client_id HAVING SUM(total_sale) >= 300" & _
          ") " & _
          "SELECT u.full_name AS Client, ENCDEC('ENC', u.email) AS ProtectedEmail, " & _
          "       cs.ProductMix, cs.Revenue, " & _
          "       ROW_NUMBER() OVER (ORDER BY cs.Revenue DESC) AS VIPRank " & _
          "FROM ClientSummary cs " & _
          "INNER JOIN users u ON cs.client_id = u.id " & _
          "ORDER BY VIPRank ASC"

     If oEngine.XSAGet(strSql) Then
          Set oRst = oEngine.GetRecordsetItem(1&)

          ' Iterar mediante cursor estilo ADODB
          Do While Not oRst.EOF
               Debug.Print oRst.GetFieldValue("VIPRank"), oRst.GetFieldValue("Client"), oRst.GetFieldValue("Revenue")
               Call oRst.MoveNext
          Loop

          ' Volcar resultado como ListObject estilizado con protección de colisiones SkyGuard
          Call oRst.DumpToRange(Sheet1.Range("A1"), , xsaAsListObject, , xsaTblStyleLight1, , , xsaSilentOverwrite)
     Else
          Debug.Print "Error SQL: " & oEngine.ResponseMsg
     End If

     Set oRst = Nothing
     Set oEngine = Nothing
End Sub
```

> **Consejo de Alto Rendimiento:** Pasa `xsaAsStructure` en `oEngine.XSAGet(strSql, xsaAsStructure)` y recupera los datos mediante `oEngine.GetRecordsetsStructure` para obtener arreglos de estructuras puras `TXSARecordset` sin instanciación de objetos.

---

## Inicio Rápido: Modo DBMS

Crea una base de datos relacional completa gestionada por el catálogo maestro oculto de XSAEngine (`sht_xsa_dbms` en modo `xlSheetVeryHidden`), con claves primarias/foráneas, cifrado polimórfico (`CHRTRAN`), transacciones *Copy-on-Write* y seguridad RBAC:

![Esquema del Catálogo Maestro DBMS de XSAEngine](docs/project-web/assets/diagrams/xsa-dbms-schema.svg)

```vb
Public Sub DemoDBMSLifecycle()
     Dim oDb As XSAEngine
     Dim oRst As XSARecordset

     Set oDb = New XSAEngine
     Let oDb.SilenceMode = True

     ' 1. Inicialización automática del Catálogo Maestro y creación de BD
     Call oDb.XSADBCreate("CREATE DATABASE sales_db SHEET('sht_sales') VISIBLE")

     ' 2. Esquema DDL con PK, Autoincremental (AI), Restricciones y Clave Foránea en Cascada
     Call oDb.XSATableCreate( _
          "CREATE TABLE customers (id LONG PK AI, name STRING NOT NULL, status STRING DEFAULT 'ACTIVE'); " & _
          "CREATE TABLE orders (order_id LONG PK AI, cust_id LONG NOT NULL FK(customers.id ON UPDATE CASCADE ON DELETE RESTRICT), total DOUBLE NOT NULL)")

     ' 3. Inserción con IDs autoincrementales y cifrado polimórfico dinámico (CHRTRAN)
     Call oDb.XSASet( _
          "INSERT INTO customers (name) VALUES (CHRTRAN('ENC', 'Acme Corp')); " & _
          "INSERT INTO orders (cust_id, total) VALUES (1, 1250.50)")

     ' 4. Transacción ACID Copy-on-Write con Rollback en O(1)
     If oDb.XSATransaction(xsaTransBegin) Then
          Call oDb.XSAUpd("UPDATE orders SET total = 9999.99 WHERE order_id = 1")
          ' Simular fallo -> Rollback restaura valores originales en hoja y contadores AI
          Call oDb.XSATransaction(xsaTransRollback)
     End If

     ' 5. Consulta con JOIN y descifrado al vuelo
     If oDb.XSAGet("SELECT o.order_id, CHRTRAN('DEC', c.name) AS client_name, o.total FROM orders o INNER JOIN customers c ON o.cust_id = c.id") Then
          Set oRst = oDb.GetRecordsetItem(1&)
          Debug.Print oRst.GetFieldValue("client_name"), oRst.GetFieldValue("total") ' -> Acme Corp | 1250.5
     End If

     ' 6. Control de Acceso Basado en Roles (RBAC)
     Call oDb.XSASesRegisterUser("auditor_ro", "Pass123", "READ_ONLY", "sales_db")
     If oDb.XSASesOpenSession("auditor_ro", "Pass123") Then
          Call oDb.XSADBUse("sales_db")
          Debug.Print "¿Puede borrar el usuario READ_ONLY? -> " & oDb.XSADel("DELETE FROM orders") ' -> False
          Call oDb.XSASesCloseSession
     End If

     Set oRst = Nothing
     Set oDb = Nothing
End Sub
```

---

## Capacidades SQL y Directivas Nativas

### Gramática SQL Soportada

| Categoría | Cláusulas, Operadores y Funciones Soportadas |
| :--- | :--- |
| **DQL (`XSAGet`)** | `SELECT`, `DISTINCT`, `TOP N`, `LIMIT N`, `FROM` (tablas, subconsultas derivadas, CTEs `WITH`), `INNER / LEFT / RIGHT / FULL OUTER / CROSS JOIN` (Hash Equi-Join O(N+M) y Theta Join), `WHERE`, `GROUP BY`, `HAVING`, `ORDER BY` (QuickSort iterativo), `UNION`, `UNION ALL` |
| **Ventana y Agregación** | `ROW_NUMBER() OVER (PARTITION BY ... ORDER BY ...)`, `SUM`, `COUNT`, `COUNT(DISTINCT ...)`, `AVG`, `MIN`, `MAX` |
| **Escalares y Patrones** | `CASE WHEN ... THEN ... ELSE ... END`, `COALESCE`, `NULLIF`, `CONCAT`, `UPPER`, `LOWER`, `TRIM`, `LEN`, `SUBSTRING`, `ROUND`, `YEAR`, `BETWEEN`, `IN`, `NOT IN`, `IS [NOT] NULL`, `LIKE` (comodines SQL `%`, `_`, `[A-M]`, `[!0-1]` **y** expresiones regulares RegEx `^[A-Z]+$`) |
| **DML (`XSASet`, `XSAUpd`, `XSADel`)** | `INSERT INTO ... VALUES` (uni y multifila), `INSERT INTO ... SELECT`, `UPDATE ... SET`, predicados masivos separados por coma (`WHERE id=1,id=5,id=8`), mutaciones comodín (`UPDATE BULK tbl SET * WHERE *`), `DELETE FROM` con alias de tabla |
| **DDL e Introspección** | `CREATE DATABASE [VISIBLE | HIDDEN | VERYHIDDEN]`,`DROP DATABASE`,`CREATE TABLE`(`LONG`,`DOUBLE`,`STRING`,`DATE`,`BOOL`,`PK`,`AI`,`NOT NULL`,`DEFAULT`,`FK(... ON DELETE/UPDATE CASCADE | SET NULL | RESTRICT)`),`ALTER TABLE`,`DROP TABLE [IF EXISTS] [CASCADE]`,`TRUNCATE TABLE [RESTART IDENTITY]`,`SHOW DATABASES`,`SHOW TABLES`,`SHOW RELATIONS`,`SHOW SESSIONS`,`DESCRIBE` |

### Directivas Nativas Pre-Lexer de XSA

* **`BULK`:** Ingesta matricial de alta velocidad (`INSERT BULK INTO tbl VALUES (*)`, `Array(Range.Value2)`).
* **`NO_MATRIX`:** Ejecuta consultas sin reservar matrices de retorno en memoria RAM.
* **`AI_FIELD(col)` y `AI_PRESERVE(TRUE|FALSE)`:** Controla o preserva el comportamiento de columnas autoincrementales durante inserciones manuales o masivas.
* **`OVERWRITE_FORMULAS_CELL(TRUE|FALSE)`:** Escudo protector que resguarda fórmulas `FormulaR1C1` existentes dentro de columnas calculadas durante actualizaciones.
* **`OWN_APP_TABLE`:** Autorización explícita de seguridad requerida al consultar o modificar tablas alojadas dentro del propio libro del Add-in.
* **`VERSION()`:** Devuelve metadatos de versión y arquitectura del motor.

---

## Criptografía Nativa en SQL (`CHRTRAN` y `ENCDEC`)

XSAEngine integra **dos motores criptográficos nativos** invocables directamente dentro de sentencias `INSERT`, `UPDATE`, `SELECT` y `WHERE`:

| Característica | `CHRTRAN` (Motor Criptográfico Polimórfico) | `ENCDEC` (Flujo XOR Determinista) |
| :--- | :--- | :--- |
| **Sintaxis SQL** | `CHRTRAN('ENC' | 'DEC', val, [key], [type], [pos], [len])` | `ENCDEC('ENC' | 'DEC', val, [key])` |
| **Modos de Operación** | **`DYNAMIC`** (por defecto): Paquete cifrado autocontenido con generación aleatoria de clave, cabecera cifrada con **Codec A** de 9 caracteres y bloques ASCII imprimibles **Codec B** de 3 caracteres (clave embebida en posición `LEFT`, `RIGHT` o `RANDOM`). **`STATIC`**: Cifrado de desplazamiento cíclico de bytes con clave fija. | **Flujo Hexadecimal Determinista**: Cifrado de flujo XOR que genera cadenas hexadecimales en mayúsculas usando `CipherKey` o una clave personalizada en línea. |
| **Caso de Uso Ideal** | Máxima confidencialidad para datos sensibles (PII), credenciales y registros multi-tenant donde textos planos idénticos deben producir textos cifrados distintos. | Tokenización determinista cuando se requieren búsquedas por igualdad exacta en cláusulas `WHERE` (`WHERE ENCDEC('DEC', col) = 'Valeria'`). |

---

## Suite de Seguridad SkyGuard y SDK de Sanitización Regional

### Auditoría SkyGuard en 3 Niveles (`mod_xsa_dump.bas`)

Antes de escribir una sola celda en Excel, SkyGuard inspecciona el libro destino, la hoja y el rango exacto:

* Bloquea sobrescrituras accidentales sobre hojas protegidas, celdas combinadas, rangos de desbordamiento dinámico (**Spills**) y fórmulas matriciales CSE heredadas.
* Detecta automáticamente filtros activos (`AutoFilter`) y filas de totales (`ListObject.ShowTotals`), suspendiéndolos limpiamente antes de la inyección masiva y restaurándolos intactos al finalizar.

### SDK de Sanitización Regional (`XSAEngine.cls`)

Elimina problemas de configuración regional (separadores decimales `,` vs `.`, formatos locales de fecha y errores de celda como `#N/A` o `#DIV/0!`) al construir cadenas SQL dinámicas:

```vb
' Seguro sin importar si la celda B5 muestra "3.200,50", "3200.50" o está vacía:
strSql = "SELECT * FROM sales WHERE amount >= " & oEngine.XSAToDouble(Range("B5").Value) & _
         " AND customer = " & oEngine.XSAToString("Linda O'Connor")
```

Funciones auxiliares disponibles: `XSAToDouble`, `XSAToString`, `XSAToDate`, `XSAToBoolean` y `XSAToValue`.

---

## Galería de Ejecución

| Catálogo Maestro DBMS (`sht_xsa_dbms`) | Tablas Físicas y Cifrado `CHRTRAN` (`sht_sales`) |
| :---: | :---: |
| Catálogo Maestro DBMS | Tablas Físicas y Cifrado `CHRTRAN` |
| *Catálogo normalizado de 5 tablas del sistema (`dbs`, `reg`, `rel`, `ses`, `usr`) alojado en `xlSheetVeryHidden`.* | *Tablas `customers` y `orders` autogeneradas mostrando texto cifrado polimórfico `CHRTRAN`.* |

| Reporte Ejecutivo Multi-CTE + `ENCDEC` | Esquema Relacional Multi-Tabla (Modo Libre) |
| :---: | :---: |
| Reporte Ejecutivo Multi-CTE | Esquema Relacional Multi-Tabla (Modo Libre) |
| *`ListObject` estilizado volcado vía SkyGuard desde CTEs encadenados, `UNION ALL`, `ROW_NUMBER()` y `ENCDEC`.* | *Cinco tablas `ListObject` estándar consultadas simultáneamente sin registro previo en DBMS.* |

---

## Ejecución de la Suite de Pruebas

Importa los módulos estándar de `dev/arch-structure/xsaengine/examples/` en un libro de pruebas junto con los 4 archivos principales de `dis/`, abre la **Ventana Inmediato (`Ctrl + G`)** y ejecuta:

* `RunAllXSAIntegrationTests` y `RunAllXSAIntegrationTests_Part2` — Valida el arranque automático del DBMS, DDL, cascadas `FK`, `CHRTRAN`, Rollback *Copy-on-Write* y sesiones RBAC.
* `RunAllEnterpriseInsertTests` — Ejecuta 15 escenarios progresivos de `INSERT` (matrices masivas, funciones escalares, `CASE WHEN`, `CTE -> INSERT`).
* `TestSuiteSelect` — Ejecuta 49 consultas analíticas (`JOIN`, `GROUP BY`, `HAVING`, `ROW_NUMBER()`, `UNION`, `WITH`, `LIKE` con RegEx).
* `RunAllEnterpriseUpdateTests` y `RunAllEnterpriseDeleteTests` — Valida predicados masivos separados por coma, tolerancia a `NULL` y filtros con `ENCDEC`.

---

## Trabajo colaborativo

* [**Términos de colaboración**](CONTRIBUTING.md).
* [**Código de conducta**](CODE_OF_CONDUCT.md).

---

## Materiales

* **Libro:** [XSAEngine + Manual API](docs/project-book/xsaengine-v100-book-es.pdf)
* **Web:** [XSAEngine Web](https://roccouu.github.io/xsaengine/docs/project-web/index.html)

---

## Autoría y Licencia

* **Por:** [Roberto Carlos Romay Medina (*Roccou*)](<https://www.linkedin.com/in/roberto-carlos-romay-medina/>)
* [**Correo Electrónico:** <rocky.romay@gmail.com>](mailto:rocky.romay@gmail.com)
* **Licencia:** Distribuido bajo [Licencia MIT](LICENSE.md).
* **Potosí, Bolivia**
