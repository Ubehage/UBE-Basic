VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Selfish"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Class_Terminate drops the program's last reference to its own object.
Public Name As String
Private Sub Class_Terminate()
    Console.WriteLine "selfish terminate, name=[" & Name & "]"
    Set Self = Nothing
    Console.WriteLine "after Set Self = Nothing, name=[" & Name & "]"
End Sub
