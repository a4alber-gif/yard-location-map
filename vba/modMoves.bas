Attribute VB_Name = "modMoves"
' =====================================================================
'  MOVING UNITS AROUND THE MAP
' =====================================================================
Option Explicit

' Move the selected unit(s) into the Departed grid
Sub MoveToStorageGrid()
    Dim ws As Worksheet, r As Range, src As Range, grid As Range
    Dim destRow As Long, destCol As Long, placed As Boolean, wasLocked As Boolean

    Set ws = ActiveSheet
    Set grid = ws.Range(DEPARTED_GRID)
    wasLocked = UnlockSheet(ws)
    On Error GoTo Done

    For Each r In Selection
        Set src = r.MergeArea
        If src.Cells(1, 1).Value <> "" And Intersect(src, grid) Is Nothing Then
            placed = False
            For destRow = grid.Row To grid.Row + grid.Rows.Count - 1 Step 2
                For destCol = grid.Column To grid.Column + grid.Columns.Count - 1 Step 2
                    If ws.Cells(destRow, destCol).Value = "" Then
                        src.Copy Destination:=ws.Cells(destRow, destCol)
                        ResetStall src
                        placed = True
                        Exit For
                    End If
                Next destCol
                If placed Then Exit For
            Next destRow
            If Not placed Then
                MsgBox "The Departed grid is full!", vbCritical
                Exit For
            End If
        End If
    Next r

Done:
    RelockSheet ws, wasLocked
End Sub

' Move the selected unit(s) to the Offsite list
Sub MoveToSpecialList()
    Dim ws As Worksheet, r As Range, src As Range, listRng As Range
    Dim destRow As Long, placed As Boolean, wasLocked As Boolean

    Set ws = ActiveSheet
    Set listRng = ws.Range(OFFSITE_COL & OFFSITE_FIRST_ROW & ":" & OFFSITE_COL & OFFSITE_LAST_ROW)
    wasLocked = UnlockSheet(ws)
    On Error GoTo Done

    For Each r In Selection
        Set src = r.MergeArea
        If src.Cells(1, 1).Value <> "" And Intersect(src, listRng) Is Nothing Then
            placed = False
            For destRow = OFFSITE_FIRST_ROW To OFFSITE_LAST_ROW Step 2
                If ws.Cells(destRow, OFFSITE_COL).Value = "" Then
                    src.Copy Destination:=ws.Cells(destRow, OFFSITE_COL)
                    ResetStall src
                    placed = True
                    Exit For
                End If
            Next destRow
            If Not placed Then
                MsgBox "The Offsite list is full!", vbCritical
                Exit For
            End If
        End If
    Next r

Done:
    RelockSheet ws, wasLocked
End Sub

' Move the selected unit to the Arrivals list
Sub SendToStaging()
    Dim ws As Worksheet, src As Range, dest As Range, i As Long, wasLocked As Boolean

    Set ws = ThisWorkbook.Worksheets(MAP_SHEET)
    wasLocked = UnlockSheet(ws)

    For i = ARRIVALS_FIRST_ROW To ARRIVALS_LAST_ROW Step 2
        If Trim(ws.Cells(i, ARRIVALS_COL).Value) = "" Then
            Set dest = ws.Cells(i, ARRIVALS_COL).MergeArea
            Exit For
        End If
    Next i

    If dest Is Nothing Then
        MsgBox "The Arrivals list is full!", vbCritical
    Else
        Set src = Selection.Cells(1, 1).MergeArea
        If src.Cells(1, 1).Value = "" Then
            MsgBox "The selected cell is empty. Please select a VIN to move.", vbExclamation
        Else
            src.Copy Destination:=dest
            ResetStall src
        End If
    End If

    RelockSheet ws, wasLocked
End Sub

' Empty the selected stall(s)
Sub UniversalClearCell()
    Dim ws As Worksheet, r As Range, seen As Object, wasLocked As Boolean

    Set ws = ActiveSheet
    wasLocked = UnlockSheet(ws)
    Set seen = CreateObject("Scripting.Dictionary")

    On Error Resume Next
    For Each r In Selection
        If Not seen.Exists(r.MergeArea.Address) Then
            ResetStall r.MergeArea
            seen.Add r.MergeArea.Address, True
        End If
    Next r
    On Error GoTo 0

    RelockSheet ws, wasLocked
End Sub

' Unit now has a job: switch it from the red "No Job" font back to white
Sub SetFontToWhite()
    Dim ws As Worksheet, wasLocked As Boolean
    Set ws = ActiveSheet
    wasLocked = UnlockSheet(ws)
    Selection.Font.Color = vbWhite
    RelockSheet ws, wasLocked
End Sub

' Manually add a unit to the Arrivals list
Sub AddUnitButton()
    Dim ws As Worksheet, dest As Range, i As Long, wasLocked As Boolean
    Dim vin As String, jobName As String, jobNo As String, slot As String
    Dim pick As Variant, months As Variant, msg As String, monthName As String

    Set ws = ThisWorkbook.Worksheets(MAP_SHEET)
    wasLocked = UnlockSheet(ws)
    On Error GoTo CleanExit

    For i = ARRIVALS_FIRST_ROW To ARRIVALS_LAST_ROW Step 2
        If ws.Cells(i, ARRIVALS_COL).Value = "" Then
            Set dest = ws.Cells(i, ARRIVALS_COL).MergeArea
            Exit For
        End If
    Next i
    If dest Is Nothing Then
        MsgBox "No more space in ARRIVALS.", vbCritical
        GoTo CleanExit
    End If

    vin = UCase(Trim(InputBox("Enter the 6-character VIN:", "New Unit")))
    If vin = "" Then GoTo CleanExit

    ResetStall dest
    dest.NumberFormat = "@"

    If MsgBox("Is this a 'No Job' unit?", vbYesNo + vbQuestion, "Job Status") = vbYes Then
        dest.Value = vin
        dest.Interior.Color = RGB(255, 199, 206)
        dest.Font.Color = RGB(255, 0, 0)
    Else
        jobName = InputBox("Enter Job Name:", "Details")
        If jobName = "" Then GoTo CleanExit
        jobNo = InputBox("Enter Job Number:", "Details")

        months = Array("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "N/A")
        msg = "Select build month (1-13):" & vbLf
        For i = 0 To 12: msg = msg & (i + 1) & " - " & months(i) & vbLf: Next i
        pick = InputBox(msg, "Month Picker", Month(Date))
        If pick = "" Then GoTo CleanExit
        If Not IsNumeric(pick) Then
            MsgBox "Please enter a number only.", vbCritical
            GoTo CleanExit
        ElseIf CInt(pick) < 1 Or CInt(pick) > 13 Then
            MsgBox "Please choose a number between 1 and 13.", vbCritical
            GoTo CleanExit
        End If
        monthName = months(CInt(pick) - 1)
        slot = InputBox("Enter Slot:", "Details")

        dest.Value = vin
        SetNote dest, jobName & vbLf & jobNo & vbLf & "Slot - " & monthName & " " & slot
        dest.Interior.Color = MonthColor(monthName)
        dest.Font.Color = vbWhite
    End If

    With dest
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Name = STALL_FONT
        .Font.Size = STALL_FONT_SIZE
        .Font.Bold = True
    End With

CleanExit:
    If Err.Number <> 0 Then MsgBox "An error occurred: " & Err.Description, vbInformation
    RelockSheet ws, wasLocked
End Sub
