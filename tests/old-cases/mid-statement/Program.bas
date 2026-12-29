Private Function Check(ByVal Which As Long) As Long
  Dim S As String
  Dim T As String
  S = "abcdef"
  T = "/"
  Select Case Which
    Case 1
      Mid$(S, 2, 3) = "XYZW"
      T = "aXYZef"
    Case 2
      Mid$(S, 2) = "XY"
      T = "aXYdef"
    Case 3
      Mid$(S, 5) = "XYZW"
      T = "abcdXY"
    Case 4
      Mid$(S, 2, 1) = "XYZ"
      T = "aXcdef"
    Case 5
      Mid$(S, 2, 0) = "X"
      T = "abcdef"
    Case 6
      Mid$(S, 2) = ""
      T = "abcdef"
    Case 7
      Mid(S, 3, 2) = "XY"
      T = "abXYef"
    Case 8
      Mid$(S, 6) = "XYZ"
      T = "abcdeX"
  End Select
  If S = T And Err.Number = 0 Then Check = 1
End Function

Function Main() As Long
  Dim I As Long
  For I = 1 To 8
    Main = Main + Check(I)
  Next I
End Function
