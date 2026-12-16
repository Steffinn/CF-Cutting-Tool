Attribute VB_Name = "CF_Catia"
' CF_Catia: connects to CATIA V5 (late binding) and builds the plate part.
Option Explicit

' Returns the running CATIA, or starts one. Raises a readable error if neither works.
Public Function GetCatia() As Object
    Dim c As Object
    On Error Resume Next
    Set c = GetObject(, "CATIA.Application")
    If c Is Nothing Then
        Err.Clear
        Set c = CreateObject("CATIA.Application")
        If Not c Is Nothing Then c.Visible = True
    End If
    On Error GoTo 0
    If c Is Nothing Then Err.Raise vbObjectError + 200, , _
        "CATIA V5 could not be reached. Start CATIA, wait until it is fully open, then try again."
    Set GetCatia = c
End Function

' Quick "is CATIA answering" test used by the pre-check.
Public Sub PingCatia(cat As Object)
    Dim n As Long
    On Error GoTo NoAnswer
    n = cat.Documents.Count
    Exit Sub
NoAnswer:
    Err.Raise vbObjectError + 201, , "CATIA is open but not answering (it may be busy or showing a dialog). Close any CATIA dialog and try again."
End Sub

' Builds the plate: sketch on XY (rectangle 0,0 to L,B plus holes), pad by depth toward +Z.
' Returns the new PartDocument. partNumber = file name without extension.
Public Function BuildPart(cat As Object, j As CFJob, ByVal partNumber As String) As Object
    Dim doc As Object, part As Object, body As Object, sk As Object, f2d As Object, pad As Object
    Set doc = cat.Documents.Add("Part")
    Set BuildPart = doc                       ' hand back early so the caller can close it on error
    doc.Product.partNumber = partNumber
    Set part = doc.part
    Set body = part.MainBody
    Set sk = body.Sketches.Add(part.OriginElements.PlaneXY)
    Set f2d = sk.OpenEdition()
    f2d.CreateLine 0, 0, j.L, 0
    f2d.CreateLine j.L, 0, j.L, j.B
    f2d.CreateLine j.L, j.B, 0, j.B
    f2d.CreateLine 0, j.B, 0, 0
    If j.Holes Then
        f2d.CreateClosedCircle j.P, j.P, j.Dia / 2
        f2d.CreateClosedCircle j.L - j.P, j.P, j.Dia / 2
        f2d.CreateClosedCircle j.P, j.B - j.P, j.Dia / 2
        f2d.CreateClosedCircle j.L - j.P, j.B - j.P, j.Dia / 2
    End If
    sk.CloseEdition
    part.InWorkObject = body
    Set pad = part.ShapeFactory.AddNewPad(sk, j.D)
    part.Update
End Function

' Closes a document this run opened, without saving. Never raises.
Public Sub CloseDocQuiet(doc As Object)
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close
    On Error GoTo 0
End Sub
