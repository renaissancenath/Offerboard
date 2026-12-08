VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AppHook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' listens for edits anywhere in excel and passes the ones on our Tasks tab
' over to LinkMagic. lives in a class so nobody has to paste code into a sheet.

Public WithEvents App As Application

Private Sub App_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Not Sh.Parent Is ThisWorkbook Then Exit Sub
    If Sh.Name <> "Tasks" Then Exit Sub
    LinkMagic.OnTasksChanged Target
End Sub

Private Sub App_SheetActivate(ByVal Sh As Object)
    If Not Sh.Parent Is ThisWorkbook Then Exit Sub
    If Sh.Name = "Dashboard" Then LinkMagic.FitToScreen
End Sub
