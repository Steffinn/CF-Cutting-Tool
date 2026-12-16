' CATIA R21 proof: build plate part + clean DXF.
' Usage: cscript proof.vbs plane L B D holes(Yes/No) P Dia outdir basename
Option Explicit
Dim a: Set a = WScript.Arguments
Dim plane, L, B, D, holes, P, Dia, outDir, baseName
plane = a(0): L = CDbl(a(1)): B = CDbl(a(2)): D = CDbl(a(3))
holes = (a(4) = "Yes"): P = CDbl(a(5)): Dia = CDbl(a(6))
outDir = a(7): baseName = a(8)

Dim cat: Set cat = GetObject(, "CATIA.Application")
Dim oldAlerts: oldAlerts = cat.DisplayFileAlerts
cat.DisplayFileAlerts = False

Dim partDoc, part, body, sk, f2d, pad, hb, sf
Set partDoc = cat.Documents.Add("Part")
partDoc.Product.PartNumber = "CF_part_" & baseName
Set part = partDoc.Part
Set body = part.MainBody
Set sk = body.Sketches.Add(part.OriginElements.PlaneXY)
Set f2d = sk.OpenEdition()
f2d.CreateLine 0, 0, L, 0
f2d.CreateLine L, 0, L, B
f2d.CreateLine L, B, 0, B
f2d.CreateLine 0, B, 0, 0
If holes Then
  f2d.CreateClosedCircle P, P, Dia / 2
  f2d.CreateClosedCircle L - P, P, Dia / 2
  f2d.CreateClosedCircle P, B - P, Dia / 2
  f2d.CreateClosedCircle L - P, B - P, Dia / 2
End If
sk.CloseEdition
part.InWorkObject = body
Set sf = part.ShapeFactory
Set pad = sf.AddNewPad(sk, D)
part.Update
WScript.Echo "Part updated"

' --- temp drawing ---
Dim drw, sh, vw, gb
Set drw = cat.Documents.Add("Drawing")
Set sh = drw.Sheets.ActiveSheet
sh.Scale = 1
Set vw = sh.Views.Add("CFV")
Set gb = vw.GenerativeBehavior
gb.Document = part
Select Case plane
  Case "XY": gb.DefineFrontView 1, 0, 0, 0, 1, 0
  Case "YZ": gb.DefineFrontView 0, 1, 0, 0, 0, 1
  Case "ZX": gb.DefineFrontView 1, 0, 0, 0, 0, 1
End Select
vw.x = 0: vw.y = 0: vw.Scale = 1
WScript.Echo "Modes before: HLR=" & gb.HiddenLineMode & " Fillet=" & gb.FilletRepresentation
gb.HiddenLineMode = CLng(a(9))
gb.FilletRepresentation = CLng(a(10))
gb.Update
Dim sz(3)
On Error Resume Next
vw.Size sz
If Err.Number <> 0 Then WScript.Echo "Size ERR " & Err.Description Else WScript.Echo "Size=" & sz(0) & "," & sz(1) & "," & sz(2) & "," & sz(3)
On Error GoTo 0
Select Case plane
  Case "XY": vw.x = L / 2: vw.y = B / 2
  Case "YZ": vw.x = B / 2: vw.y = D / 2
  Case "ZX": vw.x = L / 2: vw.y = D / 2
End Select
WScript.Echo "Modes after: HLR=" & gb.HiddenLineMode & " Fillet=" & gb.FilletRepresentation
Dim i
WScript.Echo "Texts=" & vw.Texts.Count
For i = vw.Texts.Count To 1 Step -1
  vw.Texts.Remove i
Next
WScript.Echo "Views=" & sh.Views.Count
For i = 1 To sh.Views.Count
  WScript.Echo "  view " & i & " " & sh.Views.Item(i).Name & " texts=" & sh.Views.Item(i).Texts.Count
Next
drw.ExportData outDir & "\" & baseName & ".dxf", "dxf"
WScript.Echo "Exported"
partDoc.SaveAs outDir & "\CF_part_" & baseName & ".CATPart"
drw.Close
partDoc.Close
cat.DisplayFileAlerts = oldAlerts
WScript.Echo "Done"
