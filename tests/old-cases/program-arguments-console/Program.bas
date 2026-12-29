'Writes the arguments the program got (program-arguments: one "two words" {case}) and whether the third is the case's
'folder (its case.txt can be read); exit 0 when all three are as given, else 1.
Option Explicit

'Returns the next argument of Command$ from Place on (quoted or not), and moves Place past it.
Private Function NextArgument(ByVal Text As String, ByRef Place As Long) As String
  Dim Finish As Long
  Do While (Place <= Len(Text))
    If (Mid$(Text, Place, 1) <> " ") Then Exit Do
    Place = (Place + 1)
  Loop
  If (Place > Len(Text)) Then Exit Function
  If (Mid$(Text, Place, 1) = """") Then
    Finish = InStr(Place + 1, Text, """")
    If (Finish = 0) Then Finish = (Len(Text) + 1)
    NextArgument = Mid$(Text, Place + 1, Finish - Place - 1)
    Place = (Finish + 1)
  Else
    Finish = InStr(Place, Text, " ")
    If (Finish = 0) Then Finish = (Len(Text) + 1)
    NextArgument = Mid$(Text, Place, Finish - Place)
    Place = Finish
  End If
End Function

'Tells whether the file Path can be opened for reading.
Private Function Readable(ByVal Path As String) As Boolean
  Dim F As Integer
  On Error GoTo Missing
  F = FreeFile
  Open Path For Input As #F
  Close #F
  Readable = True
Missing:
End Function

Function Main() As Long
  Dim Place As Long
  Dim One As String
  Dim Other As String
  Dim Folder As String
  Dim Found As Boolean
  Console.Show
  Place = 1
  One = NextArgument(Command$, Place)
  Other = NextArgument(Command$, Place)
  Folder = NextArgument(Command$, Place)
  Found = (Len(Folder) > 0)
  If Found Then Found = Readable(Folder & "/case.txt")
  Console.WriteLine "first: " & One
  Console.WriteLine "second: " & Other
  Console.WriteLine "case folder found: " & CStr(Found)
  If ((One = "one") And (Other = "two words") And Found) Then Main = 0 Else Main = 1
End Function
