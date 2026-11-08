Attribute VB_Name = "mod_str_rst"
Option Explicit
'Option Private Module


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

' DATABASE RECORDSET
Public Type gty_XLDB_RECORDSET
     VecArray As Variant
     rngRange As Range
     LobListObject As Excel.ListObject
     StrTableNameLO As String
     StrTableName As String
     LngNumRows As Long
     LngNumColumns As Long
     LngNumRowsQuery As Long
     LngNumColsQuery As Long
     LngMaxId As Long
     LngNextId As Long
     booSuccess As Boolean
     StrMsgError As String
     StrQuery As String
End Type

Public Type gty_XLBULK_RESPONSE
     booSuccess As Boolean
     StrUpdMessage As String
     VecMessage() As String
End Type

' Enums for Transaction Management
Public Enum gty_XLTRANSANCTION_ACTION
    xlTransBegin = 1
    xlTransCommit = 2
    xlTransRollback = 3
End Enum

' ========================= INDEX VARS MODULE STRUCTURE ============================ '

