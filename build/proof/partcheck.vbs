Dim cg(2)
Set c = GetObject(, "CATIA.Application")
For i = c.Documents.Count To 1 Step -1
  If InStr(c.Documents.Item(i).Name, "_20261216-") > 0 Then c.Documents.Item(i).Close
Next
Set fso = CreateObject("Scripting.FileSystemObject")
For Each f In fso.GetFolder(WScript.Arguments(0)).Files
  Set d = c.Documents.Open(f.Path)
  Set spa = d.GetWorkbench("SPAWorkbench")
  Set m = spa.GetMeasurable(d.Part.CreateReferenceFromObject(d.Part.MainBody))
  m.GetCOG cg
  WScript.Echo f.Name & "  PN=" & (d.Product.PartNumber & ".CATPart" = f.Name) & "  Vol=" & Round(m.Volume * 1E9, 3) & "  COG=(" & Round(cg(0),3) & "," & Round(cg(1),3) & "," & Round(cg(2),3) & ")"
  d.Close
Next
