Attribute VB_Name = "CF_Dxf"
' CF_Dxf: exports the selected view of the part to DXF (via a temporary drawing) and checks the result.
Option Explicit

Private Const TOL As Double = 0.01
Private Const HLR_OFF As Long = 0        ' catHlrModeOff (R21)
Private Const FILLET_NONE As Long = 0    ' catFilletRepNone (R21)

' Creates a temporary drawing with one 1:1 view, exports it to dxfPath, closes the drawing.
Public Sub ExportDxf(cat As Object, partDoc As Object, j As CFJob, ByVal dxfPath As String)
    Dim drw As Object, sh As Object, vw As Object, gb As Object, i As Long
    Dim sz(3) As Variant
    On Error GoTo Fail
    Set drw = cat.Documents.Add("Drawing")
    Set sh = drw.Sheets.ActiveSheet
    CallByName sh, "Scale", VbLet, 1   ' "Scale" is a reserved word in VBA, so set it by name
    Set vw = sh.Views.Add("CFV")
    Set gb = vw.GenerativeBehavior
    gb.Document = partDoc.part
    Select Case j.Plane              ' horizontal axis, vertical axis
        Case "XY": gb.DefineFrontView 1, 0, 0, 0, 1, 0
        Case "YZ": gb.DefineFrontView 0, 1, 0, 0, 0, 1
        Case "ZX": gb.DefineFrontView 1, 0, 0, 0, 0, 1
    End Select
    vw.x = 0: vw.y = 0
    CallByName vw, "Scale", VbLet, 1
    gb.HiddenLineMode = HLR_OFF      ' R21 has no API for axis/centre lines; they follow Tools > Options
    gb.FilletRepresentation = FILLET_NONE
    gb.Update
    ' Move the view so the lower-left corner of the outline sits at 0,0
    Dim vwV As Variant               ' Variant object: needed for CATIA methods that fill arrays in VBA
    Set vwV = vw
    vwV.Size sz
    vw.x = -CDbl(sz(0))
    vw.y = -CDbl(sz(2))
    ' Remove all text from every view (view name, scale)
    For i = 1 To sh.Views.Count
        Do While sh.Views.Item(i).Texts.Count > 0
            sh.Views.Item(i).Texts.Remove 1
        Loop
    Next i
    drw.ExportData dxfPath, "dxf"
    drw.Close
    Exit Sub
Fail:
    Dim m As String: m = Err.Description
    Resume CloseIt
CloseIt:
    CloseDocQuiet drw
    Err.Raise vbObjectError + 300, , "The DXF could not be exported from CATIA: " & m
End Sub

' Reads the DXF back and compares it with the inputs. Returns "" if it is correct, otherwise the problem.
Public Function CheckDxf(ByVal dxfPath As String, j As CFJob) As String
    Dim Fso As Object, txt As String, ln() As String, i As Long
    Dim code As String, sv As String, inEnt As Boolean, curType As String
    Dim lines As New Collection, circles As New Collection, others As String
    Dim e(1 To 5) As Double     ' x1,y1,x2,y2 (LINE) or cx,cy,r (CIRCLE)

    Set Fso = CreateObject("Scripting.FileSystemObject")
    If Not Fso.FileExists(dxfPath) Then CheckDxf = "The DXF file was not created.": Exit Function
    txt = Fso.OpenTextFile(dxfPath, 1).ReadAll
    txt = Replace(txt, vbCrLf, vbLf)
    ln = Split(txt, vbLf)

    For i = 0 To UBound(ln) - 1 Step 2
        code = Trim$(ln(i)): sv = Trim$(ln(i + 1))
        If Not inEnt Then
            If code = "2" And sv = "ENTITIES" Then inEnt = True
        Else
            If code = "0" Then
                FlushEntity curType, e, lines, circles
                If sv = "ENDSEC" Then Exit For
                curType = sv
                Erase e
                If sv <> "LINE" And sv <> "CIRCLE" And sv <> "VIEWPORT" Then others = others & sv & " "
            ElseIf curType = "LINE" Or curType = "CIRCLE" Then
                Select Case code
                    Case "10": e(1) = Val(sv)
                    Case "20": e(2) = Val(sv)
                    Case "11", "40": e(3) = Val(sv)
                    Case "21": e(4) = Val(sv)
                End Select
            End If
        End If
    Next i

    If Not inEnt Then CheckDxf = "The DXF has no ENTITIES section.": Exit Function
    If Len(others) > 0 Then CheckDxf = "The DXF contains unexpected items: " & others & "(only 4 lines and the hole circles are allowed).": Exit Function

    Dim w As Double, h As Double, nHoles As Long
    DxfSize j, w, h
    If DxfHasHoles(j) Then nHoles = 4
    If lines.Count <> 4 Then CheckDxf = "The DXF has " & lines.Count & " lines; expected exactly 4 (the outline).": Exit Function
    If circles.Count <> nHoles Then CheckDxf = "The DXF has " & circles.Count & " circles; expected " & nHoles & ".": Exit Function

    ' Outline: each expected edge must appear exactly once
    Dim ex(1 To 4, 1 To 4) As Double, used(1 To 4) As Boolean, k As Long, m As Long, ok As Boolean, v As Variant
    ex(1, 1) = 0: ex(1, 2) = 0: ex(1, 3) = w: ex(1, 4) = 0
    ex(2, 1) = w: ex(2, 2) = 0: ex(2, 3) = w: ex(2, 4) = h
    ex(3, 1) = w: ex(3, 2) = h: ex(3, 3) = 0: ex(3, 4) = h
    ex(4, 1) = 0: ex(4, 2) = h: ex(4, 3) = 0: ex(4, 4) = 0
    Dim minX As Double, minY As Double, maxX As Double, maxY As Double
    minX = 1E+30: minY = 1E+30: maxX = -1E+30: maxY = -1E+30
    For Each v In lines
        If v(0) < minX Then minX = v(0)
        If v(2) < minX Then minX = v(2)
        If v(1) < minY Then minY = v(1)
        If v(3) < minY Then minY = v(3)
        If v(0) > maxX Then maxX = v(0)
        If v(2) > maxX Then maxX = v(2)
        If v(1) > maxY Then maxY = v(1)
        If v(3) > maxY Then maxY = v(3)
    Next v
    If Abs(maxX - minX - w) > TOL Or Abs(maxY - minY - h) > TOL Then
        CheckDxf = "The DXF outline is " & Fmt(maxX - minX) & " x " & Fmt(maxY - minY) & " mm; expected " & Fmt(w) & " x " & Fmt(h) & " mm.": Exit Function
    End If
    If Abs(minX) > TOL Or Abs(minY) > TOL Then
        CheckDxf = "The DXF lower-left corner is at " & Fmt(minX) & ", " & Fmt(minY) & "; expected 0, 0.": Exit Function
    End If
    For Each v In lines
        ok = False
        For k = 1 To 4
            If Not used(k) Then
                If (Near(v(0), ex(k, 1)) And Near(v(1), ex(k, 2)) And Near(v(2), ex(k, 3)) And Near(v(3), ex(k, 4))) Or _
                   (Near(v(0), ex(k, 3)) And Near(v(1), ex(k, 4)) And Near(v(2), ex(k, 1)) And Near(v(3), ex(k, 2))) Then
                    used(k) = True: ok = True: Exit For
                End If
            End If
        Next k
        If Not ok Then CheckDxf = "The DXF has a line from " & Fmt(CDbl(v(0))) & "," & Fmt(CDbl(v(1))) & " to " & Fmt(CDbl(v(2))) & "," & Fmt(CDbl(v(3))) & " that is not a plate edge (or is a duplicate).": Exit Function
    Next v

    ' Holes: each expected centre exactly once, radius D/2
    If nHoles > 0 Then
        Dim hc(1 To 4, 1 To 2) As Double, hu(1 To 4) As Boolean
        hc(1, 1) = j.p: hc(1, 2) = j.p
        hc(2, 1) = j.L - j.p: hc(2, 2) = j.p
        hc(3, 1) = j.p: hc(3, 2) = j.b - j.p
        hc(4, 1) = j.L - j.p: hc(4, 2) = j.b - j.p
        For Each v In circles
            If Not Near(v(2), j.Dia / 2) Then CheckDxf = "A DXF hole has radius " & Fmt(CDbl(v(2))) & "; expected " & Fmt(j.Dia / 2) & ".": Exit Function
            ok = False
            For m = 1 To 4
                If Not hu(m) And Near(v(0), hc(m, 1)) And Near(v(1), hc(m, 2)) Then hu(m) = True: ok = True: Exit For
            Next m
            If Not ok Then CheckDxf = "A DXF hole is at " & Fmt(CDbl(v(0))) & ", " & Fmt(CDbl(v(1))) & ", which does not match any expected hole centre (or is a duplicate).": Exit Function
        Next v
    End If
    CheckDxf = ""
End Function

Private Sub FlushEntity(ByVal t As String, e() As Double, lines As Collection, circles As Collection)
    If t = "LINE" Then
        lines.Add Array(e(1), e(2), e(3), e(4))
    ElseIf t = "CIRCLE" Then
        circles.Add Array(e(1), e(2), e(3))
    End If
End Sub

Private Function Near(ByVal a As Double, ByVal b As Double) As Boolean
    Near = (Abs(a - b) <= TOL)
End Function
