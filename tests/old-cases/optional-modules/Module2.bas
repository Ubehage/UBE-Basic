Attribute VB_Name = "Module2"
Option Explicit
Public Const PC As Long = 40
Private Const PrivateText As String = "priv"
Public Function Other(Optional A As Long = PC + 2, Optional B As Long = 3) As Long
  Other = A * 100 + B
End Function
Public Sub Two(Optional S As String = PrivateText)
  Console.WriteLine "Two " & S
End Sub
