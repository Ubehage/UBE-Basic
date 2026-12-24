Attribute VB_Name = "Program"
Option Explicit

Private Type Rec
  Flag As Boolean
End Type

Private Function F() As Boolean
  F = True
End Function

Private Sub W(ByVal T As String)
  Console.WriteLine T & " err " & Err.Number
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim B As Boolean, C As Boolean, A(1) As Boolean, R As Rec, I As Integer, L As Long, X As Double
  Dim By As Byte, D As Date, V As Variant
  On Error Resume Next
  On Error Resume Next
  B = True: C = False: A(1) = True: R.Flag = True
  Select Case (Not C)
    Case "True": W "not true"
    Case Else: W "not else"
  End Select
  Select Case (Not C)
    Case "5": W "not 5"
    Case Else: W "not 5 else"
  End Select
  Select Case (B And C)
    Case "False": W "and false"
    Case Else: W "and else"
  End Select
  Select Case (B Or C)
    Case "True": W "or true"
    Case Else: W "or else"
  End Select
  Select Case (B Xor C)
    Case "True": W "xor true"
    Case Else: W "xor else"
  End Select
  Select Case (B Eqv C)
    Case "False": W "eqv false"
    Case Else: W "eqv else"
  End Select
  Select Case (B Imp C)
    Case "False": W "imp false"
    Case Else: W "imp else"
  End Select
  Select Case F()
    Case "True": W "func true"
    Case Else: W "func else"
  End Select
  Select Case A(1)
    Case "True": W "elem true"
    Case Else: W "elem else"
  End Select
  Select Case R.Flag
    Case "True": W "member true"
    Case Else: W "member else"
  End Select
  Select Case CBool(1)
    Case "True": W "cbool true"
    Case Else: W "cbool else"
  End Select
  Select Case IIf(B, True, False)
    Case "True": W "iif true"
    Case Else: W "iif else"
  End Select
  Select Case IIf(B, True, False)
    Case "-1": W "iif -1"
    Case Else: W "iif -1 else"
  End Select
  I = 0
  Select Case (Not I)
    Case "True": W "int not true"
    Case Else: W "int not else"
  End Select
  L = 0
  Select Case L
    Case "True": W "long true"
    Case Else: W "long else"
  End Select
  L = 1
  Select Case (L + 1)
    Case "2.6": W "l+1 2.6"
    Case "2.4": W "l+1 2.4"
    Case Else: W "l+1 else"
  End Select
  Select Case (L + 1)
    Case "3000000000": W "l+1 big"
    Case Else: W "l+1 big else"
  End Select
  I = 2
  Select Case (I + 1)
    Case "40000": W "i+1 40000"
    Case Else: W "i+1 else"
  End Select
  By = 2
  Select Case (By + By)
    Case "300": W "by+by 300"
    Case Else: W "by+by else"
  End Select
  X = 2.4
  Select Case CInt(X)
    Case "2.4": W "cint 2.4"
    Case Else: W "cint else"
  End Select
  Select Case CInt(X)
    Case "40000": W "cint 40000"
    Case Else: W "cint 40000 else"
  End Select
  D = CDate(1.25)
  Select Case (D * 2)
    Case "2.5": W "d*2 2.5"
    Case Else: W "d*2 else"
  End Select
  D = #1/2/2000#
  Select Case (D + 1)
    Case "2000-01-03": W "d+1 date"
    Case Else: W "d+1 else"
  End Select
  V = "True"
  Select Case (Not C)
    Case V: W "not var true"
    Case Else: W "not var else"
  End Select
  V = 5
  Select Case (Not C)
    Case V: W "not var 5"
    Case Else: W "not var 5 else"
  End Select
  V = "2.4"
  L = 1
  Select Case (L + 1)
    Case V: W "l+1 var 2.4"
    Case Else: W "l+1 var else"
  End Select
  V = "40000"
  Select Case (I + 1)
    Case V: W "i+1 var 40000"
    Case Else: W "i+1 var else"
  End Select
End Sub
