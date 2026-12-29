' Select Case with Variants gives back its Strings (0.0.100): the Select's copy, typed and Variant Cases, a
' Function's Variant and Cases that fail, 2 million times in 32 MB.
Option Explicit
Private Function Named(ByVal K As Long) As Variant
  Named = "name " & K
End Function
Sub Main()
  Console.Show
  Dim V
  Dim W
  Dim K As Long
  Dim Count As Long
  Dim S As String
  On Error Resume Next
  For K = 1 To 2000000
    V = "text " & K
    W = "text 7"
    S = "text"
    Select Case V
      Case W, S & " 3"
        Count = (Count + 1)
      Case "a" & K To "b"
        Count = (Count + 1)
      Case CLng("x"), Null
        Count = (Count + 1)
      Case Is > W & S
        Count = (Count + 1)
    End Select
    Select Case Named(K)
      Case "name 5", V
        Count = (Count + 1)
    End Select
    Select Case S
      Case V
        Count = (Count + 1)
    End Select
  Next K
  If (Count = 0) Then Console.WriteLine "never"
End Sub
