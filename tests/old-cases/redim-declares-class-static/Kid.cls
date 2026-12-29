VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Kid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public N As Long

Public Static Sub Tick(ByVal First As Boolean)
  If First Then ReDim C(1) As String
  C(1) = C(1) & "t"
  Console.WriteLine "tick " & C(1)
End Sub

Public Sub Plain()
  ReDim P(1) As Long
  P(1) = P(1) + 1
  Console.WriteLine "plain " & P(1)
End Sub
