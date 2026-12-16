Set c = GetObject(, "CATIA.Application")
WScript.Echo "Version=" & c.SystemConfiguration.Version & " Release=" & c.SystemConfiguration.Release & " SP=" & c.SystemConfiguration.ServicePack
WScript.Echo "Docs=" & c.Documents.Count
For i = 1 To c.Documents.Count
  Set d = c.Documents.Item(i)
  WScript.Echo d.Name & " | " & d.FullName & " | saved=" & d.Saved
Next
WScript.Echo "Visible=" & c.Visible & " Alerts=" & c.DisplayFileAlerts
