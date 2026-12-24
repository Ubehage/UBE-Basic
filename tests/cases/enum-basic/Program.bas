Attribute VB_Name = "Module1"
Option Explicit
Public Enum Color
  Red
  Green
  Blue = 5
  Cyan
  Neg = -3
  AfterNeg
  Big = 2147483647
End Enum
Private Enum Other
  OA = Red + 10
  OB = OA * 2
  OC = &HFF
  OD
  OE = OD \ 2 Mod 7
  OF = &H80000000
  OG = 40000
End Enum
Const K As Long = Blue * 100
Enum FromConst
  FC = K + 1
End Enum
Public Type R
  E As Color
  L As Long
End Type

Function Pick(ByVal X As Color) As Color
  On Error Resume Next
  Pick = X + 1
End Function

Sub TakeLong(L As Long)
  On Error Resume Next
  L = L + 100
End Sub

Sub TakeColor(C As Color)
  On Error Resume Next
  C = C + 1000
End Sub

Function Main() As Long
  On Error Resume Next
  Console.Show
  Dim C As Color
  Dim T As R
  Dim L As Long
  Console.WriteLine Red & " " & Green & " " & Blue & " " & Cyan & " " & Neg & " " & AfterNeg & " " & Big
  Console.WriteLine OA & " " & OB & " " & OC & " " & OD & " " & OE & " " & OF & " " & OG
  Console.WriteLine FC & " " & K
  Console.WriteLine Color.Blue & " " & Module1.Cyan & " " & Module1.Color.Neg & " " & Other.OB
  C = 99
  Console.WriteLine C
  C = Big
  C = C + 1
  Console.WriteLine Err.Number & " " & C
  Console.WriteLine Len(C) & " " & LenB(T) & " " & Len(T)
  Console.WriteLine Pick(Blue) & " " & Pick(1234)
  C = Blue
  TakeLong C
  Console.WriteLine C
  L = 5
  TakeColor L
  Console.WriteLine L
  T.E = Cyan
  Console.WriteLine T.E
  Select Case C
    Case Blue + 100
      Console.WriteLine "select ok"
    Case Else
      Console.WriteLine "select else"
  End Select
  Console.WriteLine Blue Or Green
End Function
