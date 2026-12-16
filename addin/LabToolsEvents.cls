VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LabToolsEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Excel's events for the GaussView mode: exists only while the mode is on (LabTools.SetGaussViewMode).

Public WithEvents App As Application
Attribute App.VB_VarHelpID = -1

' A double-click on a name in column A opens its log in GaussView instead of editing the cell (unless the user says
' this workbook isn't one with logs: then the cell is edited as usual).
Private Sub App_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    If Target.Column <> 1 Or Target.Cells.Count <> 1 Then Exit Sub
    If IsError(Target.Value) Then Exit Sub
    If Trim(CStr(Target.Value)) = "" Then Exit Sub
    Cancel = LabTools.OpenInGaussView(Target)
End Sub
