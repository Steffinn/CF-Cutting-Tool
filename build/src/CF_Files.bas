Attribute VB_Name = "CF_Files"
' CF_Files: folder checks, unique ID, file names, copying and clean-up.
Option Explicit

Private Const DXF_PATTERN As String = "CF_*_Cutting_*x*x*_mm_########-###.dxf"

Public Function Fso() As Object
    Static f As Object
    If f Is Nothing Then Set f = CreateObject("Scripting.FileSystemObject")
    Set Fso = f
End Function

' Raises a readable error if any working folder is missing.
Public Sub CheckFolders()
    Dim k As Variant, p As String
    p = BaseFolder()
    If Left$(LCase$(p), 4) = "http" Then Err.Raise vbObjectError + 400, , "The base folder on the Settings sheet is a web address. Enter the local folder path (for example C:\Users\...\CF Automation (Drobots))."
    If Not Fso.FolderExists(p) Then Err.Raise vbObjectError + 401, , "The base folder does not exist: " & p & vbLf & "Check the Settings sheet."
    For Each k In Array("PartFolder", "DxfFolder", "RecordFolder", "UserFolder")
        p = SubFolder(CStr(k))
        If Not Fso.FolderExists(p) Then Err.Raise vbObjectError + 402, , "This folder is missing: " & p & vbLf & "Create it, or correct its name on the Settings sheet."
    Next k
End Sub

Public Function PartFileName(j As CFJob, ByVal id As String) As String
    PartFileName = "CF_part_" & Fmt(j.D) & "_Cutting_" & Fmt(j.L) & "x" & Fmt(j.B) & "x" & Fmt(j.D) & "_mm_" & id & ".CATPart"
End Function

Public Function DxfFileName(j As CFJob, ByVal id As String) As String
    DxfFileName = "CF_" & Fmt(j.D) & "_Cutting_" & Fmt(j.L) & "x" & Fmt(j.B) & "x" & Fmt(j.D) & "_mm_" & id & ".dxf"
End Function

' Next free ID YYYYMMDD-NNN: highest number used today in the record AND in folders 01 and 02, plus 1.
Public Function NextId(recWs As Worksheet, j As CFJob) As String
    Dim today As String, mx As Long, n As Long, r As Long, lastRow As Long, id As String
    today = Format$(Date, "yyyymmdd")
    lastRow = recWs.Cells(recWs.Rows.Count, 1).End(-4162).Row     ' xlUp
    For r = 2 To lastRow
        n = SeqFromText(CStr(recWs.Cells(r, 1).Value), today)
        If n > mx Then mx = n
    Next r
    n = MaxSeqInFolder(SubFolder("PartFolder"), today): If n > mx Then mx = n
    n = MaxSeqInFolder(SubFolder("DxfFolder"), today): If n > mx Then mx = n
    Do
        mx = mx + 1
        If mx > 999 Then Err.Raise vbObjectError + 410, , "More than 999 jobs today - the ID counter is full."
        id = today & "-" & Format$(mx, "000")
    Loop While Fso.FileExists(SubFolder("PartFolder") & "\" & PartFileName(j, id)) _
            Or Fso.FileExists(SubFolder("DxfFolder") & "\" & DxfFileName(j, id))
    NextId = id
End Function

' Finds "yyyymmdd-NNN" for today inside a text; returns NNN or 0.
Private Function SeqFromText(ByVal s As String, ByVal today As String) As Long
    Dim p As Long, t As String
    p = InStr(1, s, today & "-")
    Do While p > 0
        t = Mid$(s, p + 9, 3)
        If t Like "###" Then
            If Val(t) > SeqFromText Then SeqFromText = Val(t)
        End If
        p = InStr(p + 1, s, today & "-")
    Loop
End Function

Private Function MaxSeqInFolder(ByVal folder As String, ByVal today As String) As Long
    Dim f As Object, n As Long
    For Each f In Fso.GetFolder(folder).Files
        n = SeqFromText(f.Name, today)
        If n > MaxSeqInFolder Then MaxSeqInFolder = n
    Next f
End Function

' Copies a file; refuses to overwrite.
Public Sub SafeCopy(ByVal src As String, ByVal dst As String)
    If Fso.FileExists(dst) Then Err.Raise vbObjectError + 420, , "A file with this name already exists and will not be overwritten: " & dst
    Fso.CopyFile src, dst, False
    If Not Fso.FileExists(dst) Then Err.Raise vbObjectError + 421, , "The file could not be copied to: " & dst
End Sub

Public Sub DeleteQuiet(ByVal path As String)
    On Error Resume Next
    If Fso.FileExists(path) Then Fso.DeleteFile path, True
    On Error GoTo 0
End Sub

Public Sub DeleteFolderQuiet(ByVal path As String)
    On Error Resume Next
    If Fso.FolderExists(path) Then Fso.DeleteFolder path, True
    On Error GoTo 0
End Sub

' Local temporary working folder for one job.
Public Function MakeTempFolder(ByVal id As String) As String
    Dim root As String, p As String
    root = Environ$("TEMP") & "\CF_Automation"
    If Not Fso.FolderExists(root) Then Fso.CreateFolder root
    p = root & "\" & id & "_" & Format$(Now, "hhnnss")
    If Fso.FolderExists(p) Then Fso.DeleteFolder p, True
    Fso.CreateFolder p
    MakeTempFolder = p
End Function

' Copies the new DXF into 04_User, confirms it, then deletes older DXFs made by this tool.
' Returns a warning text ("" when all went well).
Public Function UpdateUserFolder(ByVal newDxf As String) As String
    Dim uf As String, dst As String, f As Object, nm As String, warn As String
    Dim old As New Collection, v As Variant
    uf = SubFolder("UserFolder")
    dst = uf & "\" & Fso.GetFileName(newDxf)
    Fso.CopyFile newDxf, dst, False
    If Not Fso.FileExists(dst) Then UpdateUserFolder = "The new DXF could not be copied into " & uf & ". The old DXF was kept.": Exit Function
    If Fso.GetFile(dst).Size <> Fso.GetFile(newDxf).Size Then UpdateUserFolder = "The DXF copied into " & uf & " looks incomplete. The old DXF was kept.": Exit Function
    For Each f In Fso.GetFolder(uf).Files
        nm = f.Name
        If LCase$(nm) <> LCase$(Fso.GetFileName(newDxf)) And nm Like DXF_PATTERN Then old.Add f.path
    Next f
    On Error Resume Next
    For Each v In old
        Err.Clear
        Fso.DeleteFile CStr(v), True
        If Err.Number <> 0 Then warn = warn & "Could not delete old DXF " & Fso.GetFileName(CStr(v)) & " (it may be open). "
    Next v
    On Error GoTo 0
    UpdateUserFolder = warn
End Function
