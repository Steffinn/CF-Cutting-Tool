Attribute VB_Name = "CF_Input"
' CF_Input: reads inputs and settings, validates them, formats numbers.
Option Explicit

Public Type CFJob
    Plane As String          ' XY, YZ or ZX
    L As Double              ' length  (X)
    B As Double              ' breadth (Y)
    D As Double              ' depth   (Z)
    Holes As Boolean
    P As Double              ' hole position from edges
    Dia As Double            ' hole diameter
    MinGap As Double
    Problems As String       ' empty when valid
End Type

' ---------- Settings ----------
Public Function GetSetting(ByVal key As String) As String
    Dim v As Variant
    On Error GoTo Missing
    v = ThisWorkbook.Names("Set_" & key).RefersToRange.Value
    GetSetting = Trim$(CStr(v))
    If Len(GetSetting) = 0 Then GoTo Missing
    Exit Function
Missing:
    Err.Raise vbObjectError + 100, , "Setting '" & key & "' is missing on the Settings sheet. Please fill it in."
End Function

Public Function BaseFolder() As String
    BaseFolder = GetSetting("BaseFolder")
    If Right$(BaseFolder, 1) = "\" Then BaseFolder = Left$(BaseFolder, Len(BaseFolder) - 1)
End Function

Public Function SubFolder(ByVal key As String) As String
    ' key: PartFolder, DxfFolder, RecordFolder, UserFolder
    SubFolder = BaseFolder() & "\" & GetSetting(key)
End Function

' ---------- Inputs ----------
Private Function Inp(ByVal nm As String) As Range
    Set Inp = ThisWorkbook.Names("In_" & nm).RefersToRange
End Function

Public Function ReadJob() As CFJob
    Dim j As CFJob, msg As String, gap As Variant
    j.Plane = UCase$(Trim$(CStr(Inp("Plane").Value)))
    If j.Plane <> "XY" And j.Plane <> "YZ" And j.Plane <> "ZX" Then msg = msg & "- Plane must be XY, YZ or ZX." & vbLf

    msg = msg & ReadPositive(Inp("Length"), "Length", j.L)
    msg = msg & ReadPositive(Inp("Breadth"), "Breadth", j.B)
    msg = msg & ReadPositive(Inp("Depth"), "Depth", j.D)

    Select Case LCase$(Trim$(CStr(Inp("Holes").Value)))
        Case "yes": j.Holes = True
        Case "no": j.Holes = False
        Case Else: msg = msg & "- Holes must be Yes or No." & vbLf
    End Select

    gap = ThisWorkbook.Names("Set_MinGap").RefersToRange.Value
    If VarType(gap) = vbDouble Or VarType(gap) = vbLong Or VarType(gap) = vbInteger Then
        j.MinGap = CDbl(gap)
    Else
        msg = msg & "- MinGap on the Settings sheet must be a number." & vbLf
    End If

    If j.Holes Then
        msg = msg & ReadPositive(Inp("HolePos"), "Hole position", j.P)
        msg = msg & ReadPositive(Inp("HoleDia"), "Hole diameter", j.Dia)
    End If

    ' Geometry checks only make sense once all numbers are valid
    If Len(msg) = 0 And j.Holes Then
        If j.P - j.Dia / 2 < j.MinGap - 0.0000001 Then
            msg = msg & "- Holes are too close to the plate edge: hole position " & Fmt(j.P) & " - half the diameter " & Fmt(j.Dia / 2) & _
                  " leaves " & Fmt(j.P - j.Dia / 2) & " mm of material, but at least " & Fmt(j.MinGap) & " mm is needed. Increase the hole position or reduce the diameter." & vbLf
        End If
        If Min2(j.L, j.B) - 2 * j.P - j.Dia < j.MinGap - 0.0000001 Then
            msg = msg & "- Holes clash with each other: the shorter side " & Fmt(Min2(j.L, j.B)) & " - 2 x hole position " & Fmt(2 * j.P) & _
                  " - diameter " & Fmt(j.Dia) & " leaves " & Fmt(Min2(j.L, j.B) - 2 * j.P - j.Dia) & " mm between holes, but at least " & Fmt(j.MinGap) & _
                  " mm is needed. Make the plate bigger, or reduce the hole position or diameter." & vbLf
        End If
    End If
    j.Problems = msg
    ReadJob = j
End Function

Private Function ReadPositive(ByVal c As Range, ByVal label As String, ByRef outVal As Double) As String
    Dim v As Variant
    v = c.Value
    If IsEmpty(v) Then
        ReadPositive = "- " & label & " is empty. Enter a number in mm." & vbLf
    ElseIf VarType(v) <> vbDouble And VarType(v) <> vbLong And VarType(v) <> vbInteger And VarType(v) <> vbCurrency Then
        ReadPositive = "- " & label & " must be a number in mm (now: '" & CStr(v) & "')." & vbLf
    ElseIf CDbl(v) <= 0 Then
        ReadPositive = "- " & label & " must be greater than 0 (now: " & Fmt(CDbl(v)) & ")." & vbLf
    Else
        outVal = CDbl(v)
    End If
End Function

Public Function Min2(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Min2 = a Else Min2 = b
End Function

' Number as text with a dot decimal, no trailing zeros, whatever the region.
Public Function Fmt(ByVal x As Double) As String
    Dim s As String
    s = Trim$(Str$(Round(x, 4)))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    Fmt = s
End Function

' Width and height of the DXF view for the job's plane.
Public Sub DxfSize(j As CFJob, ByRef w As Double, ByRef h As Double)
    Select Case j.Plane
        Case "XY": w = j.L: h = j.B
        Case "YZ": w = j.B: h = j.D
        Case "ZX": w = j.L: h = j.D
    End Select
End Sub

' Holes appear in the DXF only on the XY view.
Public Function DxfHasHoles(j As CFJob) As Boolean
    DxfHasHoles = (j.Holes And j.Plane = "XY")
End Function

' Grey out hole inputs when Holes = No.
Public Sub UpdateHoleInputs()
    Dim on_ As Boolean, r As Range
    on_ = (LCase$(Trim$(CStr(Inp("Holes").Value))) <> "no")
    For Each r In Union(Inp("HolePos"), Inp("HoleDia")).Cells
        If on_ Then
            r.Interior.Color = RGB(255, 242, 204)
            r.Font.Color = RGB(0, 0, 0)
            r.Offset(0, -1).Font.Color = RGB(0, 0, 0)
        Else
            r.Interior.Color = RGB(217, 217, 217)
            r.Font.Color = RGB(150, 150, 150)
            r.Offset(0, -1).Font.Color = RGB(150, 150, 150)
        End If
    Next r
End Sub
