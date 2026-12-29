'A program of one file: Err.Source is the file's name without its extension.
Function Main() As Long
  Dim Zero As Long
  Dim X As Long
  On Error Resume Next
  Raise1
  If (Err.Source <> "Tool") Then Main = 1
  X = 1 / Zero
  If (Err.Source <> "Tool") Then Main = (Main + 2)
End Function

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise 5
End Sub
