Attribute VB_Name = "CF_Draw"
' CF_Draw: draws the 2D preview with native shapes named CFV_*.
Option Explicit

Private Const PFX As String = "CFV_"
Private Const MIN_THICK As Double = 4    ' points: thinnest drawn plate
Private Const MARGIN As Double = 28      ' points: room for labels

Public Sub Redraw()
    Dim ws As Worksheet, j As CFJob
    Set ws = ThisWorkbook.Worksheets("User")
    Application.ScreenUpdating = False
    On Error GoTo Fail
    ClearShapes ws
    UpdateHoleInputs
    j = ReadJob()
    If Len(j.Problems) > 0 Then
        Dim a As Range: Set a = ThisWorkbook.Names("Area_DXF").RefersToRange
        Dim t As Shape
        Set t = ws.Shapes.AddTextbox(1, a.Left + 6, a.Top + 6, a.Width - 12, a.Height - 12)
        t.Name = PFX & "Msg"
        t.TextFrame2.WordWrap = True
        t.TextFrame2.TextRange.Text = "Cannot draw - please fix:" & vbLf & j.Problems
        t.TextFrame2.TextRange.Font.Size = 11
        t.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(192, 0, 0)
        t.Line.Visible = False
        t.Fill.Visible = False
        GoTo Done
    End If

    Dim w As Double, h As Double
    DxfSize j, w, h
    DrawView ws, ThisWorkbook.Names("Area_DXF").RefersToRange, w, h, DxfHasHoles(j), j, "1", _
        "DXF view (" & j.Plane & "): " & Fmt(w) & " x " & Fmt(h) & " mm" & IIf(j.Holes And j.Plane <> "XY", "  - holes hidden in this view", ""), (j.Plane <> "XY")
    If j.Plane = "XY" Then
        DrawView ws, ThisWorkbook.Names("Area_Ref").RefersToRange, j.L, j.D, False, j, "2", _
            "Reference: side view, length x depth " & Fmt(j.L) & " x " & Fmt(j.D) & " mm", True
    Else
        DrawView ws, ThisWorkbook.Names("Area_Ref").RefersToRange, j.L, j.b, j.Holes, j, "2", _
            "Reference: face view, length x breadth " & Fmt(j.L) & " x " & Fmt(j.b) & " mm", False
    End If
Done:
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
End Sub

Public Sub ClearShapes(ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(PFX)) = PFX Then ws.Shapes(i).Delete
    Next i
End Sub

' Draws one plate rectangle of w x h (mm) fitted into area, with optional holes.
Private Sub DrawView(ws As Worksheet, area As Range, ByVal w As Double, ByVal h As Double, _
                     ByVal withHoles As Boolean, j As CFJob, ByVal tag As String, ByVal title As String, ByVal hIsThick As Boolean)
    Dim sc As Double, dw As Double, dh As Double, x0 As Double, y0 As Double
    Dim availW As Double, availH As Double, s As Shape

    availW = area.Width - 2 * MARGIN - 70   ' room on the right for the height label
    availH = area.Height - 2 * MARGIN - 14
    sc = availW / w
    If availH / h < sc Then sc = availH / h
    dw = w * sc: dh = h * sc
    If dh < MIN_THICK Then dh = MIN_THICK
    If dw < MIN_THICK Then dw = MIN_THICK
    x0 = area.Left + MARGIN + (availW - dw) / 2
    y0 = area.Top + 14 + (area.Height - 14 - dh) / 2

    AddLabel ws, PFX & tag & "_Title", area.Left + 4, area.Top + 2, area.Width - 8, title, True, 1

    Set s = ws.Shapes.AddShape(1, x0, y0, dw, dh)       ' msoShapeRectangle
    s.Name = PFX & tag & "_Plate"
    s.Fill.ForeColor.RGB = RGB(220, 30, 30)
    s.Line.ForeColor.RGB = RGB(0, 0, 0)
    s.Line.Weight = 0.75
    s.Placement = 2

    If withHoles Then
        Dim cx(1 To 4) As Double, cy(1 To 4) As Double, k As Long, r As Double
        cx(1) = j.p: cy(1) = j.p
        cx(2) = j.L - j.p: cy(2) = j.p
        cx(3) = j.p: cy(3) = j.b - j.p
        cx(4) = j.L - j.p: cy(4) = j.b - j.p
        r = j.Dia / 2 * sc
        If r < 1.5 Then r = 1.5               ' keep tiny holes visible
        For k = 1 To 4
            Set s = ws.Shapes.AddShape(9, x0 + cx(k) * sc - r, y0 + dh - cy(k) * sc - r, 2 * r, 2 * r) ' msoShapeOval
            s.Name = PFX & tag & "_Hole" & k
            s.Fill.ForeColor.RGB = RGB(255, 255, 255)
            s.Line.ForeColor.RGB = RGB(0, 0, 0)
            s.Line.Weight = 0.5
            s.Placement = 2
        Next k
        AddLabel ws, PFX & tag & "_HoleLbl", x0, y0 + dh + 16, dw, _
            "4 holes  dia " & Fmt(j.Dia) & "  at " & Fmt(j.p) & " from edges", False, 2
    End If

    ' Width below, height to the right
    AddLabel ws, PFX & tag & "_W", x0, y0 + dh + 2, dw, Fmt(w), False, 2
    AddLabel ws, PFX & tag & "_H", x0 + dw + 3, y0 + dh / 2 - 8, MARGIN + 40, _
        IIf(hIsThick, "thickness " & Fmt(h), Fmt(h)), False, 1
End Sub

Private Sub AddLabel(ws As Worksheet, ByVal nm As String, ByVal x As Double, ByVal y As Double, _
                     ByVal w As Double, ByVal txt As String, ByVal bold As Boolean, ByVal align As Long)
    Dim t As Shape
    Set t = ws.Shapes.AddTextbox(1, x, y, w, 14)
    t.Name = nm
    With t.TextFrame2
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .WordWrap = False
        .TextRange.Text = txt
        .TextRange.Font.Size = 9
        .TextRange.Font.bold = bold
        .TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
        .TextRange.ParagraphFormat.Alignment = align   ' 1 left, 2 centre
    End With
    t.Line.Visible = False
    t.Fill.Visible = False
    t.Placement = 2
End Sub
