VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hyperlink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
' UserControl.Hyperlink (vb6-lang/23-components.md "Hyperlink"). A form keeps no history to go back or forward in; the window of a
' UserDocument does (DocumentFrame.frm).
Option Explicit

Private mFrom As UserControl       ' whose it is

Friend Sub Start(ByVal From As UserControl)
    Set mFrom = From
End Sub

' Goes to another document of the program, from a document; else opens the target with the program that the system has for it.
Public Sub NavigateTo(ByVal Target As String, Optional ByVal Location As Variant, Optional ByVal FrameName As Variant)
    Dim place As String
    If mFrom.Travel(0, Target) Then Exit Sub
    If Not IsMissing(Location) Then place = Location
    If place <> "" Then Target = Target & IIf(Left$(place, 1) = "#", "", "#") & place
    If Target = "" Then RaiseNumber 5
    SysOpen Target
End Sub

Public Sub GoBack()
    If Not mFrom.Travel(-1, "") Then NoHistory
End Sub

Public Sub GoForward()
    If Not mFrom.Travel(1, "") Then NoHistory
End Sub

Private Sub NoHistory()
    Err.Raise &H80004002, , "System Error &H80004002 (-2147467262). There is no history here"
End Sub
