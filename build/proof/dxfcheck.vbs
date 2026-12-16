' Dump + check DXF: cscript dxfcheck.vbs file W H holes P Dia
Option Explicit
Dim a: Set a = WScript.Arguments
Dim fso: Set fso = CreateObject("Scripting.FileSystemObject")
Dim txt: txt = fso.OpenTextFile(a(0), 1).ReadAll
txt = Replace(txt, vbCrLf, vbLf)
Dim ln: ln = Split(txt, vbLf)
Dim i, inEnt, typ, code, val, out
inEnt = False
Dim cur: cur = ""
Dim cnt: Set cnt = CreateObject("Scripting.Dictionary")
For i = 0 To UBound(ln) - 1 Step 2
  code = Trim(ln(i)): val = Trim(ln(i + 1))
  If code = "2" And val = "ENTITIES" Then inEnt = True
  If inEnt Then
    If code = "0" Then
      If cur <> "" Then WScript.Echo cur
      If val = "ENDSEC" Then inEnt = False: cur = "" Else cur = val: cnt(val) = cnt(val) + 1
    ElseIf InStr(",8,6,10,20,30,11,21,31,40,67,", "," & code & ",") > 0 Then
      cur = cur & " " & code & "=" & val
    End If
  End If
Next
Dim k
For Each k In cnt.Keys: WScript.Echo k & ": " & cnt(k): Next
