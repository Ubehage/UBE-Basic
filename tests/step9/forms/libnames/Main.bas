Attribute VB_Name = "Main"
Option Explicit
' Names of VB6's libraries without a prefix (Default, Monochrome, VgaColor, Color, Unchecked, Checked, Gray): a program's own ones win everywhere.
' Other.bas uses the library's. What VB6 says: vb6-lang/measure/m175-stdole-names.
Public Checked As String
Private Enum Paint
    Gray = 100
    Monochrome = 200
End Enum
Private Const Unchecked As String = "const"
Private Type Look
    Color As Long
    Default As String
End Type

Private Sub Color(ByVal s As String)
    Say "Sub Color " & s
End Sub

Private Function Locals(ByVal Checked As Long) As String
    Dim Color As Double, VgaColor As String
    Static Gray As Long
    Color = 2.5: VgaColor = "local": Gray = Gray + 1
    Locals = Checked & " " & Color & " " & VgaColor & " " & Gray
End Function

Private Function Named(Optional ByVal Default As Long = 3, Optional ByVal Color As Long = 9) As String
    Named = Default & " " & Color
End Function

Public Sub Say(ByVal s As String)
    Dim n As Integer
    n = FreeFile
    Open App.Path & "/results.txt" For Append As #n
    Print #n, s
    Close #n
End Sub

Private Sub Labels()
    GoTo Monochrome
    Say "not here"
Monochrome:
    Say "label"
End Sub

Sub Main()
    Dim l As Look, o As Own, late As Object
    Open App.Path & "/results.txt" For Output As #1: Close #1
    Checked = "variable"
    Color Checked
    Say Locals(7) & ", " & Locals(8)
    Say Gray & " " & Monochrome & " " & Unchecked & ", the library's " & Default & " " & stdole.Checked & stdole.Gray & stdole.Color
    l.Color = 77: l.Default = "field": Say l.Color & " " & l.Default
    Set o = New Own: o.Color = 6: o.Default = 8: Say o.Color & " " & o.Default & " " & o.Inside
    Set late = o: late.Color = 7: Say late.Color & ""
    Say Named(Color:=4) & ", " & Named(Default:=1)
    Labels
    Load F
    Say F.Ask
    Unload F
    TheLibrary
End Sub
