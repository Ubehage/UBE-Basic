Private Function Yes() As Boolean
  Yes = True
End Function

Function Main() As Long
  Dim B As Boolean
  Dim A(1 To 2) As Boolean
  Dim S As String
  If (CStr(True) <> "True") Or (CStr(False) <> "False") Or (CStr(1 < 2) <> "True") Then Exit Function
  B = True: A(2) = False
  If (CStr(B) <> "True") Or (CStr(A(2)) <> "False") Or (CStr(Yes()) <> "True") Or (CStr(Not B) <> "False") Then Exit Function
  S = CStr(B) & CStr(A(2))
  If (S = "TrueFalse") And (Len(CStr(True)) = 4) Then Main = 1
End Function
