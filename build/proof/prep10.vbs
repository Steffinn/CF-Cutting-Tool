Set c = GetObject(, "CATIA.Application")
c.DisplayFileAlerts = False
For i = c.Documents.Count To 1 Step -1
  If InStr(c.Documents.Item(i).Name, "_20261216-") > 0 Then WScript.Echo "closing " & c.Documents.Item(i).Name: c.Documents.Item(i).Close
Next
c.DisplayFileAlerts = True
Set d = c.Documents.Open(WScript.Arguments(0))
WScript.Echo "opened " & d.Name & " saved=" & d.Saved
