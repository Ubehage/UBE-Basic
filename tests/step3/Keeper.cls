VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Keeper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Class_Terminate keeps Me in a module variable: the object must live on.
Public Name As String
Private Sub Class_Terminate()
    Console.WriteLine "keeper terminate, name=[" & Name & "]"
    Set Kept = Me
End Sub
