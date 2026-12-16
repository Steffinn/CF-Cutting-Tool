VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
' Settings sheet: MinGap affects validation, so redraw when it changes.
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, ThisWorkbook.Names("Set_MinGap").RefersToRange) Is Nothing Then CF_Draw.Redraw
End Sub

