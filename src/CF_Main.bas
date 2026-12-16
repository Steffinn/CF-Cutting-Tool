Attribute VB_Name = "CF_Main"
' CF_Main: the "Create part and DXF" workflow. Ties the other modules together.
Option Explicit

Private gBusy As Boolean
Private gLastEnd As Double

' Button macro.
Public Sub CreatePartAndDxf()
    RunJob True
End Sub

' Same job without message boxes; returns the status text (used for testing).
Public Function RunJobForTest() As String
    RunJobForTest = RunJob(False)
End Function

Private Function RunJob(ByVal interactive As Boolean) As String
    If gBusy Then
        If interactive Then MsgBox "A job is already running. Please wait.", vbExclamation, "CF Cutting Tool"
        RunJob = "BUSY": Exit Function
    End If
    If gLastEnd > 0 And Abs(Timer - gLastEnd) < 1 Then RunJob = "IGNORED (double click)": Exit Function
    gBusy = True

    ' Settings to restore
    Dim oldScreen As Boolean, oldEvents As Boolean, oldAlerts As Boolean, oldCursor As Long
    oldScreen = Application.ScreenUpdating: oldEvents = Application.EnableEvents
    oldAlerts = Application.DisplayAlerts: oldCursor = Application.Cursor

    Dim j As CFJob, cat As Object, partDoc As Object, origWin As Object
    Dim catAlerts As Boolean, catTouched As Boolean
    Dim recWb As Workbook, recWs As Worksheet, recWasOpen As Boolean
    Dim id As String, partName As String, dxfName As String, tmp As String
    Dim finalPart As String, finalDxf As String, createdPart As String, createdDxf As String
    Dim stage As String, msg As String, warn As String, ok As Boolean

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Cursor = 2   ' xlWait
    SetStatus "Working... please wait.", RGB(0, 0, 0)

    ' 1. Pre-check
    stage = "checking the inputs"
    j = ReadJob()
    If Len(j.Problems) > 0 Then Err.Raise vbObjectError + 1, , "Please fix the inputs:" & vbLf & j.Problems
    stage = "checking the folders"
    CheckFolders
    stage = "connecting to CATIA"
    Set cat = GetCatia()
    PingCatia cat
    stage = "opening the record workbook"
    Set recWb = OpenRecord(recWs, recWasOpen)

    ' 2. ID and names
    stage = "creating the unique ID"
    id = NextId(recWs, j)
    partName = PartFileName(j, id)
    dxfName = DxfFileName(j, id)
    tmp = MakeTempFolder(id)

    ' 3. Part
    stage = "building the part in CATIA"
    catAlerts = cat.DisplayFileAlerts: catTouched = True
    cat.DisplayFileAlerts = False
    On Error Resume Next
    Set origWin = cat.ActiveWindow
    On Error GoTo Fail
    Set partDoc = BuildPart(cat, j, Left$(partName, Len(partName) - Len(".CATPart")))
    partDoc.SaveAs tmp & "\" & partName

    ' 4. DXF
    stage = "exporting the DXF"
    ExportDxf cat, partDoc, j, tmp & "\" & dxfName

    ' 5. Check DXF
    stage = "checking the DXF"
    msg = CheckDxf(tmp & "\" & dxfName, j)
    If Len(msg) > 0 Then Err.Raise vbObjectError + 2, , "The DXF did not pass the check, so nothing was saved:" & vbLf & msg
    CloseDocQuiet partDoc: Set partDoc = Nothing
    RestoreCatia cat, catTouched, catAlerts, origWin

    ' 6. Save to 01 and 02
    stage = "saving the files"
    finalPart = SubFolder("PartFolder") & "\" & partName
    finalDxf = SubFolder("DxfFolder") & "\" & dxfName
    SafeCopy tmp & "\" & partName, finalPart: createdPart = finalPart
    SafeCopy tmp & "\" & dxfName, finalDxf: createdDxf = finalDxf

    ' 7. Record row
    stage = "writing the record"
    AddRecordRow recWb, recWs, j, id, finalPart, finalDxf, "Created by CF Cutting Tool"
    createdPart = "": createdDxf = ""       ' job is now complete; never roll these back
    ok = True

    ' 8. 04_User (failure here only warns)
    stage = "updating the 04_User folder"
    On Error Resume Next
    warn = UpdateUserFolder(finalDxf)
    If Err.Number <> 0 Then warn = "Could not update the 04_User folder: " & Err.Description
    Err.Clear
    On Error GoTo Fail

    ' 9. Result
    With ThisWorkbook
        .Names("Out_LastID").RefersToRange.Value = id
        .Names("Out_PartFile").RefersToRange.Value = partName
        .Names("Out_DxfFile").RefersToRange.Value = dxfName
    End With
    If Len(warn) = 0 Then
        RunJob = "DONE: " & id
        SetStatus "Done. Part and DXF created (ID " & id & ").", RGB(0, 128, 0)
    Else
        RunJob = "DONE WITH WARNING: " & id & " - " & warn
        SetStatus "Done (ID " & id & "), but: " & warn, RGB(191, 143, 0)
    End If
    GoTo Cleanup

Fail:
    msg = Err.Description
    Resume Rollback
Rollback:
    On Error Resume Next
    CloseDocQuiet partDoc
    RestoreCatia cat, catTouched, catAlerts, origWin
    If Len(createdPart) > 0 Then DeleteQuiet createdPart
    If Len(createdDxf) > 0 Then DeleteQuiet createdDxf
    RunJob = "ERROR while " & stage & ": " & msg
    SetStatus "ERROR while " & stage & ":" & vbLf & msg, RGB(192, 0, 0)
    On Error GoTo 0

Cleanup:
    On Error Resume Next
    If Not recWb Is Nothing And Not recWasOpen Then recWb.Close SaveChanges:=False
    DeleteFolderQuiet tmp
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    Application.Cursor = oldCursor
    gBusy = False
    gLastEnd = Timer
    On Error GoTo 0
    If interactive Then
        If ok Then
            MsgBox ThisWorkbook.Names("Out_Status").RefersToRange.Value & vbLf & vbLf & "Part: " & partName & vbLf & "DXF:  " & dxfName, _
                IIf(Len(warn) = 0, vbInformation, vbExclamation), "CF Cutting Tool"
        Else
            MsgBox ThisWorkbook.Names("Out_Status").RefersToRange.Value, vbCritical, "CF Cutting Tool"
        End If
    End If
End Function

Private Sub RestoreCatia(cat As Object, ByRef touched As Boolean, ByVal alerts As Boolean, origWin As Object)
    On Error Resume Next
    If touched Then
        cat.DisplayFileAlerts = alerts
        If Not origWin Is Nothing Then origWin.Activate
        touched = False
    End If
    On Error GoTo 0
End Sub

Private Sub SetStatus(ByVal txt As String, ByVal colour As Long)
    With ThisWorkbook.Names("Out_Status").RefersToRange
        .Value = txt
        .Font.Color = colour
    End With
End Sub
