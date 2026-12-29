Private Function TextOf(ByVal Number As Long) As String
  Err.Number = Number
  TextOf = Err.Description
  Err.Clear
End Function

Function Main() As Long
  If (TextOf(3) <> "Return without GoSub") Or (TextOf(7) <> "Out of memory") Or (TextOf(10) <> "This array is fixed or temporarily locked") Then Exit Function
  If (TextOf(13) <> "Type mismatch") Or (TextOf(20) <> "Resume without error") Or (TextOf(28) <> "Out of stack space") Then Exit Function
  If (TextOf(53) <> "File not found") Or (TextOf(75) <> "Path/File access error") Or (TextOf(453) <> "Specified DLL function not found") Then Exit Function
  If (TextOf(96) <> "Unable to sink events of object because the object is already firing events to the maximum number of event receivers that it supports") Then Exit Function
  If (TextOf(442) <> "Connection to type library or object library for remote process has been lost. Press OK for dialog to remove reference.") Then Exit Function
  If (TextOf(746) <> "Replacements too long") Or (TextOf(1) <> "Application-defined or object-defined error") Then Exit Function
  If (TextOf(4) <> "Application-defined or object-defined error") Or (TextOf(747) <> "Application-defined or object-defined error") Then Exit Function
  If (TextOf(65535) <> "Application-defined or object-defined error") Or (TextOf(-2147483647 - 1) <> "Automation error") Then Exit Function
  Main = 1
End Function
