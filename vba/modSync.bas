Attribute VB_Name = "modSync"
' =====================================================================
'  SYNC MAP: reads every unit in the Unit Data table and
'   - recolours its stall on the map by build month and writes its note
'   - or, if the unit is not on the map yet, lists it in the
'     Expected Arrivals panel under its build month
' =====================================================================
Option Explicit

Sub MasterSync_AllDashboards()
    RunMasterSync False
End Sub

Public Sub RunMasterSync(Optional ByVal silent As Boolean = False)
    Dim wsMap As Worksheet, tbl As ListObject, panel As Range
    Dim data As Variant, monthCols As Variant, monthKeys As Variant
    Dim tracker(0 To 12) As Long
    Dim r As Long, m As Long, yrPass As Long, i As Long, nRows As Long
    Dim vCode As String, mVal As String, bYear As String, targetYear As String
    Dim noteTxt As String, model As String, monthText As String
    Dim hit As Range, wasLocked As Boolean
    Dim isMonth As Boolean, isYear As Boolean
    Dim errMsg As String

    Set wsMap = ThisWorkbook.Worksheets(MAP_SHEET)
    Set tbl = ThisWorkbook.Worksheets(DATA_SHEET).ListObjects(1)
    If tbl.DataBodyRange Is Nothing Then
        MsgBox "The Unit Data table is empty.", vbExclamation
        Exit Sub
    End If

    wasLocked = UnlockSheet(wsMap)
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.Cursor = xlWait
    On Error GoTo CleanUp

    monthKeys = Array("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec", "else")
    monthCols = Array("AQ", "AS", "AU", "AW", "AY", "BA", "BC", "BE", "BG", "BI", "BK", "BM", "BO")

    ' 1. Clear the Expected Arrivals panel
    Set panel = wsMap.Range(ARRIVAL_PANEL)
    For i = wsMap.Comments.Count To 1 Step -1
        If Not Intersect(wsMap.Comments(i).Parent, panel) Is Nothing Then wsMap.Comments(i).Delete
    Next i
    panel.ClearContents
    For m = 0 To 12
        For r = panel.Row To panel.Row + panel.Rows.Count - 1 Step 2
            wsMap.Cells(r, monthCols(m)).Interior.Color = EMPTY_STALL_COLOR
        Next r
        tracker(m) = panel.Row
    Next m

    ' 2. Walk the data: 2026 first, then 2027, then everything else
    data = tbl.DataBodyRange.Value
    nRows = UBound(data, 1)

    For yrPass = 1 To 3
        targetYear = Choose(yrPass, "2026", "2027", "OTHER")
        For m = 0 To 12
            For r = 1 To nRows
                vCode = Trim(CStr(data(r, COL_VIN)))
                If vCode <> "" Then
                    monthText = Trim(CStr(data(r, COL_MONTH)))
                    mVal = LCase(monthText)
                    bYear = Trim(CStr(data(r, COL_YEAR)))

                    If m < 12 Then
                        isMonth = (InStr(mVal, monthKeys(m)) > 0)
                    Else
                        isMonth = True
                        For i = 0 To 11
                            If InStr(mVal, monthKeys(i)) > 0 Then isMonth = False
                        Next i
                    End If

                    Select Case targetYear
                        Case "OTHER": isYear = (bYear <> "2026" And bYear <> "2027")
                        Case Else:    isYear = (bYear = targetYear)
                    End Select

                    If isMonth And isYear Then
                        model = Trim(CStr(data(r, COL_MODEL)))
                        noteTxt = IIf(Trim(CStr(data(r, COL_JOBNAME))) = "", "N/A", data(r, COL_JOBNAME)) & vbLf & _
                                  IIf(Trim(CStr(data(r, COL_JOBNO))) = "", "N/A", data(r, COL_JOBNO)) & vbLf & _
                                  IIf(model <> "", model & vbLf, "") & _
                                  monthText & IIf(bYear <> "", "-" & bYear, "") & " | Slot-" & data(r, COL_SLOT)

                        Set hit = Nothing
                        If UCase(vCode) <> "TBD" Then
                            Set hit = wsMap.Cells.Find(What:=vCode, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
                        End If

                        If Not hit Is Nothing Then
                            ' Unit is already parked somewhere on the map: colour it + note
                            If Intersect(hit, panel) Is Nothing Then
                                hit.Interior.Color = MonthColor(IIf(m < 12, monthKeys(m), "n/a"))
                                SetNote hit, noteTxt
                            End If
                        ElseIf tracker(m) <= panel.Row + panel.Rows.Count - 1 Then
                            ' Not on the map yet: list it under its build month
                            With wsMap.Cells(tracker(m), monthCols(m))
                                .NumberFormat = "@"
                                .Value = vCode
                                .Interior.Color = MonthColor(IIf(m < 12, monthKeys(m), "n/a"))
                                SetNote .Cells(1, 1), noteTxt
                                .Font.Name = STALL_FONT: .Font.Size = STALL_FONT_SIZE
                                .Font.Bold = True: .Font.Color = vbWhite
                                .HorizontalAlignment = xlCenter
                            End With
                            tracker(m) = tracker(m) + 2
                        End If
                    End If
                End If
            Next r
        Next m
    Next yrPass

    wsMap.Range(SYNC_STAMP_CELL).Value = "Last synced: " & Format(Now, "mmm-dd hh:mm AM/PM")

CleanUp:
    If Err.Number <> 0 Then errMsg = Err.Description
    RelockSheet wsMap, wasLocked
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Cursor = xlDefault

    If errMsg <> "" Then
        MsgBox "Sync stopped: " & errMsg, vbCritical
    ElseIf Not silent Then
        MsgBox "Sync complete! The map has been updated from Unit Data.", vbInformation
    End If
End Sub
