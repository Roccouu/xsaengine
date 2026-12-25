Attribute VB_Name = "mod_xsa_rst"
Option Explicit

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
' 2026, POTOSÍ - BOLIVIA
' ============================== CREDITS AND LICENSE =============================== '

' ========================= RECORDSET MODULE STRUCTURE ============================ '

' ---------------------------------------
' TYPE VARIABLES CUSTOM
' ---------------------------------------

' ------------------------------------------------------------------------------
' TYPE INFORMATION ZONE
' Comments:     Lightweight User-Defined Type (UDT) alternative to XSARecordset
'               for high-speed stack/array query execution (xsaAsStructure).
' ------------------------------------------------------------------------------
Public Type TXSARecordset
     DataMatrix As Variant
     DataRange As Excel.Range
     GetListObject As Excel.ListObject
     TableNameListObject As String
     TableName As String
     LngNumRows As Long
     LngNumCols As Long
     LngNumRowsQuery As Long
     LngNumColsQuery As Long
     lngMaxId As Long
     LngNextId As Long
     Success As Boolean
     IsEmptyMatrix As Boolean
     ErrorMessage As String
     QueryString As String
     QueryType As String
End Type

