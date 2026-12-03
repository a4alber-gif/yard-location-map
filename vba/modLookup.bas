Attribute VB_Name = "modLookup"
' =====================================================================
'  FIND, COPY, OPEN LINKS, PRINT LABEL
' =====================================================================
Option Explicit

' Excel Find dialog searching cell values (VIN)
Sub SearchVin()
    Application.Dialogs(xlDialogFormulaFind).Show "", 2, 2, 1, 1, False, False, False
End Sub

' Excel Find dialog searching notes (job name / job number)
Sub OpenFindInComments()
    Application.Dialogs(xlDialogFormulaFind).Show "", 3, 2, 1, 1, False, False, False
End Sub

' Copy "Job | Job No | VIN | Location - Stall" for the selected unit to the clipboard
Sub CopyYardData_Universal_V9()
    Dim ws3 As Worksheet, hit As Range, dataObj As Object
    Dim cellAddr As String, vin As String, locName As String, stallNum As String
    Dim jobName As String, jobNum As String, fullMsg As String

    cellAddr = ActiveCell.MergeArea.Cells(1, 1).Address(False, False)
    vin = SelectedVin()
    If vin = "" Then
        MsgBox "Please select a stall with a VIN first.", vbExclamation
        Exit Sub
    End If

    Set ws3 = ThisWorkbook.Worksheets(STALL_SHEET)
    Set hit = ws3.Columns("A").Find(What:=cellAddr, LookIn:=xlValues, LookAt:=xlWhole)
    If hit Is Nothing Then
        locName = "Unknown": stallNum = "N/A"
    Else
        locName = ws3.Cells(hit.Row, 2).Value
        stallNum = ws3.Cells(hit.Row, 3).Value
    End If

    jobName = NoteLine(ActiveCell, 0): If jobName = "" Then jobName = "No Job Name"
    jobNum = NoteLine(ActiveCell, 1): If jobNum = "" Then jobNum = "No Job #"

    fullMsg = jobName & " | " & jobNum & " | VIN: " & vin & " | " & locName & " - Stall " & stallNum

    Set dataObj = CreateObject("New:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    dataObj.SetText fullMsg
    dataObj.PutInClipboard

    Application.StatusBar = "COPIED: " & vin
    MsgBox "COPIED TO CLIPBOARD:" & vbCrLf & fullMsg, vbInformation, "Yard Move Ready"
End Sub

' Open the schedule, filtered to the selected VIN
Sub OpenJobSchedule_DirectSearch()
    Dim vin As String: vin = SelectedVin()
    If vin = "" Then MsgBox "Please select a VIN first.", vbExclamation: Exit Sub
    OpenUrl BASE_URL & "/schedule?vin=" & vin
End Sub

' Open the yard movement log, filtered to the selected VIN
Sub YardLocation_DirectSearch()
    Dim vin As String: vin = SelectedVin()
    If vin = "" Then MsgBox "Please select a VIN first.", vbExclamation: Exit Sub
    OpenUrl BASE_URL & "/yard-log?vin=" & vin
End Sub

' Open the job page stored for this unit in Unit Data
Sub OpenJobPage()
    OpenUnitLink COL_JOBLINK
End Sub

' Open the customer documents stored for this unit in Unit Data
Sub OpenCustomerDocs()
    OpenUnitLink COL_DOCSLINK
End Sub

Private Sub OpenUnitLink(ByVal linkCol As Long)
    Dim vin As String, idx As Long, tbl As ListObject
    vin = SelectedVin()
    If vin = "" Then MsgBox "Please select a stall with a VIN first.", vbExclamation: Exit Sub

    idx = FindUnitRow(vin)
    If idx = 0 Then
        MsgBox "VIN " & vin & " was not found in " & DATA_SHEET & ".", vbExclamation
        Exit Sub
    End If
    Set tbl = ThisWorkbook.Worksheets(DATA_SHEET).ListObjects(1)
    OpenUrl CStr(tbl.DataBodyRange(idx, linkCol).Value)
End Sub

' Print a large window label (job name / job no / VIN) through Word
Sub PrintLabelButton()
    Dim wdApp As Object, wdDoc As Object
    Dim vin As String, jobName As String, jobNo As String

    vin = SelectedVin()
    If vin = "" Then MsgBox "Please select a cell with a VIN number.", vbExclamation: Exit Sub

    jobName = NoteLine(ActiveCell, 0): If jobName = "" Then jobName = "NO JOB"
    jobNo = NoteLine(ActiveCell, 1)

    On Error Resume Next
    Set wdApp = CreateObject("Word.Application")
    On Error GoTo 0
    If wdApp Is Nothing Then MsgBox "Microsoft Word is needed to print labels.", vbExclamation: Exit Sub

    Set wdDoc = wdApp.Documents.Add
    With wdApp.Selection
        .ParagraphFormat.Alignment = 1
        .Font.Size = 72
        .Font.Bold = True
        .Font.Name = "Arial"
        .TypeText Text:=jobName: .TypeParagraph: .TypeParagraph
        .TypeText Text:=jobNo: .TypeParagraph: .TypeParagraph
        .TypeText Text:="VIN - " & vin
    End With
    wdDoc.PrintOut
    DoEvents
    wdDoc.Close SaveChanges:=0
    wdApp.Quit
    MsgBox "Label sent to printer.", vbInformation
End Sub
