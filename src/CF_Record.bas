Attribute VB_Name = "CF_Record"
' CF_Record: opens the record workbook for writing and adds one row per job.
Option Explicit

Public Function RecordHeaders() As Variant
    RecordHeaders = Array("Unique ID", "Date", "Time", "Created By", "Plane (DXF view)", "Length (mm)", "Breadth (mm)", _
        "Depth (mm)", "Holes (Yes/No)", "Hole Count", "Hole Position (mm)", "Hole Diameter (mm)", "DXF Size", _
        "Part File Name", "DXF File Name", "Part Link", "DXF Link", "Remarks")
End Function

Public Function RecordPath() As String
    RecordPath = SubFolder("RecordFolder") & "\" & GetSetting("RecordFile")
End Function

' Opens the record workbook and checks it can be written. wasOpen tells the caller not to close it.
Public Function OpenRecord(ByRef ws As Worksheet, ByRef wasOpen As Boolean) As Workbook
    Dim p As String, wb As Workbook, nm As String
    p = RecordPath()
    nm = Fso.GetFileName(p)
    If Not Fso.FileExists(p) Then Err.Raise vbObjectError + 500, , "The record workbook was not found: " & p & vbLf & "Check the Settings sheet."

    ' Already open in this Excel?
    On Error Resume Next
    Set wb = Workbooks(nm)
    On Error GoTo 0
    If Not wb Is Nothing Then
        wasOpen = True
        If wb.ReadOnly Then Err.Raise vbObjectError + 501, , "The record workbook '" & nm & "' is open read-only. Close it and try again."
    Else
        wasOpen = False
        On Error Resume Next
        Set wb = Workbooks.Open(Filename:=p, UpdateLinks:=0, ReadOnly:=False, Notify:=False, AddToMru:=False, IgnoreReadOnlyRecommended:=True)
        On Error GoTo 0
        If wb Is Nothing Then Err.Raise vbObjectError + 502, , "The record workbook could not be opened: " & p & vbLf & "It may be open on another computer or locked by OneDrive. Close it and try again."
        If wb.ReadOnly Then
            wb.Close SaveChanges:=False
            Err.Raise vbObjectError + 503, , "The record workbook is open or locked by someone else, so the job cannot be logged:" & vbLf & p & vbLf & "Close it everywhere and try again. No files were created."
        End If
    End If

    On Error GoTo Fail
    Set ws = PrepareSheet(wb)
    Set OpenRecord = wb
    Exit Function
Fail:
    Dim m As String: m = Err.Description
    Resume CloseIt
CloseIt:
    On Error Resume Next
    If Not wasOpen Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise vbObjectError + 504, , m
End Function

' Finds the record sheet; adds it with headers when missing or empty. Refuses unknown layouts.
Private Function PrepareSheet(wb As Workbook) As Worksheet
    Dim ws As Worksheet, sn As String, h As Variant, i As Long
    sn = GetSetting("RecordSheet")
    h = RecordHeaders()
    On Error Resume Next
    Set ws = wb.Worksheets(sn)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sn
    End If
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
        For i = 0 To UBound(h)
            ws.Cells(1, i + 1).Value = h(i)
        Next i
        ws.Rows(1).Font.bold = True
        ws.Columns("A:R").ColumnWidth = 14
    Else
        For i = 0 To UBound(h)
            If Trim$(CStr(ws.Cells(1, i + 1).Value)) <> h(i) Then
                Err.Raise vbObjectError + 510, , "The sheet '" & sn & "' in the record workbook has different headers (column " & (i + 1) & _
                    " is '" & ws.Cells(1, i + 1).Value & "', expected '" & h(i) & "'). Nothing was changed. Fix the headers or choose another sheet name on the Settings sheet."
            End If
        Next i
    End If
    Set PrepareSheet = ws
End Function

' Adds the job row and saves. On failure the row is removed again and the error is raised.
Public Sub AddRecordRow(wb As Workbook, ws As Worksheet, j As CFJob, ByVal id As String, _
                        ByVal partFile As String, ByVal dxfFile As String, ByVal remarks As String)
    Dim r As Long, w As Double, h As Double, added As Boolean
    On Error GoTo Fail
    r = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1
    DxfSize j, w, h
    ws.Cells(r, 1).NumberFormat = "@"
    ws.Cells(r, 1).Value = id
    added = True
    ws.Cells(r, 2).Value = Date: ws.Cells(r, 2).NumberFormat = "yyyy-mm-dd"
    ws.Cells(r, 3).Value = Time: ws.Cells(r, 3).NumberFormat = "hh:mm:ss"
    ws.Cells(r, 4).Value = Environ$("USERNAME")
    ws.Cells(r, 5).Value = j.Plane
    ws.Cells(r, 6).Value = j.L
    ws.Cells(r, 7).Value = j.b
    ws.Cells(r, 8).Value = j.D
    ws.Cells(r, 9).Value = IIf(j.Holes, "Yes", "No")
    ws.Cells(r, 10).Value = IIf(j.Holes, 4, 0)
    If j.Holes Then
        ws.Cells(r, 11).Value = j.p
        ws.Cells(r, 12).Value = j.Dia
    End If
    ws.Cells(r, 13).Value = Fmt(w) & " x " & Fmt(h)
    ws.Cells(r, 14).Value = Fso.GetFileName(partFile)
    ws.Cells(r, 15).Value = Fso.GetFileName(dxfFile)
    ws.Hyperlinks.Add Anchor:=ws.Cells(r, 16), Address:=partFile, TextToDisplay:="Open part"
    ws.Hyperlinks.Add Anchor:=ws.Cells(r, 17), Address:=dxfFile, TextToDisplay:="Open DXF"
    ws.Cells(r, 18).Value = remarks
    wb.Save
    Exit Sub
Fail:
    Dim m As String: m = Err.Description
    Resume Undo
Undo:
    On Error Resume Next
    If added Then ws.Rows(r).Delete
    On Error GoTo 0
    Err.Raise vbObjectError + 520, , "The record workbook could not be saved: " & m
End Sub
