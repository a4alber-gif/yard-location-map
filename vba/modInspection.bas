Attribute VB_Name = "modInspection"
' =====================================================================
'  INSPECTION STATUS: shows the checklist status for the selected unit
'  from the Inspections table and opens the matching form link
' =====================================================================
Option Explicit

' Inspections table columns
Private Const I_VIN As Long = 3
Private Const I_DELIVERY As Long = 5
Private Const I_DELIVERY_LINK As Long = 6
Private Const I_ARRIVAL As Long = 7
Private Const I_ARRIVAL_LINK As Long = 8
Private Const I_DRIVELINE As Long = 9
Private Const I_DRIVELINE_LINK As Long = 10
Private Const I_WEIGHT As Long = 11
Private Const I_WEIGHT_LINK As Long = 12

Sub ShowInspectionStatus()
    Dim tbl As ListObject, ws As Worksheet, hit As Range
    Dim vin As String, header As String, menuMsg As String, choice As String
    Dim idx As Long, listUrl As String

    listUrl = BASE_URL & "/inspections"

    For Each ws In ThisWorkbook.Worksheets
        On Error Resume Next
        Set tbl = ws.ListObjects(INSPECT_TABLE)
        On Error GoTo 0
        If Not tbl Is Nothing Then Exit For
    Next ws
    If tbl Is Nothing Then
        MsgBox "The " & INSPECT_TABLE & " table was not found.", vbCritical
        Exit Sub
    End If

    vin = SelectedVin()
    If vin = "" Then MsgBox "Please select a cell containing a VIN.", vbExclamation: Exit Sub

    If NoteLine(ActiveCell, 0) <> "" Then
        header = NoteLine(ActiveCell, 0) & " | " & NoteLine(ActiveCell, 1) & " | VIN-" & vin
    Else
        header = "NO JOB INFO | VIN-" & vin
    End If

    Set hit = tbl.ListColumns(I_VIN).DataBodyRange.Find(What:=vin, LookIn:=xlValues, LookAt:=xlWhole)
    If hit Is Nothing Then
        If MsgBox("No inspection record found for VIN " & vin & "." & vbCrLf & vbCrLf & _
                  "Open the inspection list to check?", vbYesNo + vbInformation, "Inspection Status") = vbYes Then
            OpenUrl listUrl & "?vin=" & vin
        End If
        Exit Sub
    End If
    idx = hit.Row - tbl.HeaderRowRange.Row

    menuMsg = header & vbCrLf & vbCrLf & _
              "1. Delivery Sign-off ......  " & StatusOf(tbl, idx, I_DELIVERY) & vbCrLf & _
              "2. Arrival Inspection .....  " & StatusOf(tbl, idx, I_ARRIVAL) & vbCrLf & _
              "3. Driveline Check ........  " & StatusOf(tbl, idx, I_DRIVELINE) & vbCrLf & _
              "4. Weight Record ..........  " & StatusOf(tbl, idx, I_WEIGHT) & vbCrLf & _
              "5. Open the inspection list" & vbCrLf & vbCrLf & _
              "Choice (1-5), or Cancel to exit:"

    choice = InputBox(menuMsg, "Inspection Status", "1")
    Select Case choice
        Case "1": OpenUrl CStr(tbl.DataBodyRange(idx, I_DELIVERY_LINK).Value)
        Case "2": OpenUrl CStr(tbl.DataBodyRange(idx, I_ARRIVAL_LINK).Value)
        Case "3": OpenUrl CStr(tbl.DataBodyRange(idx, I_DRIVELINE_LINK).Value)
        Case "4": WeightConverter CStr(tbl.DataBodyRange(idx, I_WEIGHT_LINK).Value)
        Case "5": OpenUrl listUrl & "?vin=" & vin
    End Select
End Sub

' Front + rear axle weight (kg) -> kg and lb, then optionally open the weight record
Public Sub WeightConverter(Optional ByVal recordLink As String = "")
    Dim f As Variant, r As Variant, fKG As Double, rKG As Double, tKG As Double, msg As String

    f = InputBox("Front axle weight (kg):", "Weight Converter (kg / lb)")
    If f = "" Then Exit Sub
    r = InputBox("Rear axle weight (kg):", "Weight Converter (kg / lb)")
    If r = "" Then Exit Sub
    fKG = Val(f): rKG = Val(r): tKG = fKG + rKG

    msg = "FRONT : " & fKG & " kg  |  " & Round(fKG * 2.20462, 0) & " lb" & vbCrLf & _
          "REAR   : " & rKG & " kg  |  " & Round(rKG * 2.20462, 0) & " lb" & vbCrLf & _
          "-------------------------------------" & vbCrLf & _
          "TOTAL : " & tKG & " kg  |  " & Round(tKG * 2.20462, 0) & " lb"

    If recordLink <> "" Then
        If MsgBox(msg & vbCrLf & vbCrLf & "Open the weight record?", vbYesNo + vbInformation, "Weight Converter") = vbYes Then OpenUrl recordLink
    Else
        MsgBox msg, vbInformation, "Weight Converter"
    End If
End Sub

Private Function StatusOf(ByVal tbl As ListObject, ByVal idx As Long, ByVal col As Long) As String
    StatusOf = IIf(UCase(Trim(CStr(tbl.DataBodyRange(idx, col).Value))) = "ACTIVE", "PENDING", "COMPLETED")
End Function
