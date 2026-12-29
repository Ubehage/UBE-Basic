VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Box"
Option Explicit

Private Type Pair
  N As Long
  S As String
End Type

Public Name As String
Public Other As Box
Private P As Pair
Private Items(1 To 3) As Pair

Private Sub Class_Terminate()
  Console.WriteLine "  end " & Name
End Sub

Public Function Describe() As String
  With Me
    .Name = .Name & "!"
    Describe = .Name
  End With
End Function

Public Sub Fill(ByVal N As Long)
  With P
    .N = N
    .S = "s" & N
  End With
  With Items(2)
    .N = (N * 2)
    .S = P.S & "x"
  End With
  Console.WriteLine "fill " & P.N & " " & P.S & " " & Items(2).N & " " & Items(2).S
End Sub

Public Sub Link(ByVal Name As String)
  Set Other = New Box
  With Other
    .Name = Name
    .Fill 3
    With .Other
      Console.WriteLine "inner other nothing"
    End With
  End With
End Sub
