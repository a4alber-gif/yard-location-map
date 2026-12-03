Attribute VB_Name = "modConfig"
' =====================================================================
'  YARD LOCATION MAP (DEMO) - SETTINGS AND SHARED HELPERS
'  All data in this workbook is fictional. Links point to example.com.
' =====================================================================
Option Explicit

' --- Sheets / tables ---
Public Const MAP_SHEET As String = "Yard Map"
Public Const DATA_SHEET As String = "Unit Data"
Public Const STALL_SHEET As String = "Stall Index"
Public Const INSPECT_TABLE As String = "Inspections"

' --- Sheet protection (demo password; the map ships unprotected) ---
Public Const SHEET_PASSWORD As String = "demo"

' --- Placeholder web app the link buttons open ---
Public Const BASE_URL As String = "https://example.com/yard-demo"

' --- Map regions ---
Public Const ARRIVAL_PANEL As String = "AQ10:BO110"   ' expected arrivals, one column per build month
Public Const DEPARTED_GRID As String = "BR8:CJ68"     ' departed units
Public Const OFFSITE_COL As String = "CN"             ' offsite list
Public Const OFFSITE_FIRST_ROW As Long = 10
Public Const OFFSITE_LAST_ROW As Long = 40
Public Const ARRIVALS_COL As String = "AD"            ' arrivals list on the map
Public Const ARRIVALS_FIRST_ROW As Long = 22
Public Const ARRIVALS_LAST_ROW As Long = 44
Public Const SYNC_STAMP_CELL As String = "AQ2"

' --- Unit Data table columns ---
Public Const COL_JOBNO As Long = 1
Public Const COL_JOBNAME As Long = 2
Public Const COL_CUSTOMER As Long = 3
Public Const COL_VIN As Long = 4
Public Const COL_SLOT As Long = 5
Public Const COL_MONTH As Long = 7
Public Const COL_MODEL As Long = 8
Public Const COL_YEAR As Long = 9
Public Const COL_JOBLINK As Long = 14
Public Const COL_DOCSLINK As Long = 15

' --- Look ---
Public Const EMPTY_STALL_COLOR As Long = 4206603      ' RGB(11, 48, 64) navy = empty stall
Public Const STALL_FONT As String = "Aptos Narrow"
Public Const STALL_FONT_SIZE As Long = 18

' ---------------------------------------------------------------------
'  Protection helpers
' ---------------------------------------------------------------------
Public Function UnlockSheet(ByVal ws As Worksheet) As Boolean
    If ws.ProtectContents Then
        ws.Unprotect Password:=SHEET_PASSWORD
        UnlockSheet = True
    End If
End Function

Public Sub RelockSheet(ByVal ws As Worksheet, ByVal wasLocked As Boolean)
    If wasLocked Then ws.Protect Password:=SHEET_PASSWORD, UserInterfaceOnly:=True
End Sub

' ---------------------------------------------------------------------
'  Unit notes (job name / job no / model / month | slot, one per line)
' ---------------------------------------------------------------------
Public Function NoteText(ByVal c As Range) As String
    Set c = c.Cells(1, 1)
    If Not c.Comment Is Nothing Then NoteText = c.Comment.Text
End Function

Public Function NoteLine(ByVal c As Range, ByVal idx As Long) As String
    Dim t As String, parts() As String
    t = Replace(NoteText(c), vbCr, vbLf)
    If t = "" Then Exit Function
    parts = Split(t, vbLf)
    If idx <= UBound(parts) Then NoteLine = Trim(parts(idx))
End Function

Public Sub SetNote(ByVal c As Range, ByVal txt As String)
    Set c = c.Cells(1, 1)
    If Not c.Comment Is Nothing Then c.Comment.Delete
    c.AddComment txt
    c.Comment.Shape.TextFrame.AutoSize = True
End Sub

Public Sub ClearNote(ByVal c As Range)
    Set c = c.Cells(1, 1)
    If Not c.Comment Is Nothing Then c.Comment.Delete
End Sub

' ---------------------------------------------------------------------
'  Stall helpers
' ---------------------------------------------------------------------
Public Sub ResetStall(ByVal c As Range)
    c.ClearContents
    ClearNote c
    c.Interior.Color = EMPTY_STALL_COLOR
    With c.Font
        .Name = STALL_FONT
        .Size = STALL_FONT_SIZE
        .Bold = True
        .Color = vbWhite
    End With
End Sub

Public Function SelectedVin() As String
    Dim v As String
    v = UCase(Trim(CStr(ActiveCell.MergeArea.Cells(1, 1).Value)))
    SelectedVin = Trim(Replace(v, "VIN:", ""))
End Function

Public Function FindUnitRow(ByVal vin As String) As Long
    ' Returns the row index inside the Unit Data table (0 if not found)
    Dim tbl As ListObject, hit As Range
    Set tbl = ThisWorkbook.Worksheets(DATA_SHEET).ListObjects(1)
    If tbl.DataBodyRange Is Nothing Then Exit Function
    Set hit = tbl.ListColumns(COL_VIN).DataBodyRange.Find(What:=vin, LookIn:=xlValues, LookAt:=xlWhole)
    If Not hit Is Nothing Then FindUnitRow = hit.Row - tbl.HeaderRowRange.Row
End Function

Public Sub OpenUrl(ByVal url As String)
    If Trim(url) = "" Then
        MsgBox "No link available.", vbExclamation
        Exit Sub
    End If
    On Error Resume Next
    ThisWorkbook.FollowHyperlink Address:=url
    If Err.Number <> 0 Then MsgBox "Could not open the link: " & url, vbExclamation
    On Error GoTo 0
End Sub

Public Function MonthColor(ByVal monthText As String) As Long
    Select Case LCase(Left(Trim(monthText), 3))
        Case "jan": MonthColor = RGB(20, 90, 150)
        Case "feb": MonthColor = RGB(30, 110, 70)
        Case "mar": MonthColor = RGB(150, 30, 40)
        Case "apr": MonthColor = RGB(200, 140, 20)
        Case "may": MonthColor = RGB(90, 50, 140)
        Case "jun": MonthColor = RGB(0, 130, 180)
        Case "jul": MonthColor = RGB(170, 40, 90)
        Case "aug": MonthColor = RGB(100, 140, 40)
        Case "sep": MonthColor = RGB(190, 80, 20)
        Case "oct": MonthColor = RGB(80, 80, 90)
        Case "nov": MonthColor = RGB(110, 60, 30)
        Case "dec": MonthColor = RGB(10, 40, 80)
        Case Else:  MonthColor = RGB(64, 64, 64)
    End Select
End Function
