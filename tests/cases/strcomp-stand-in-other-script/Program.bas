Attribute VB_Name = "Program"
'StrComp by the locale IDs of three cultures glibc has no locale for (sixth fix round of 0.0.296): ba-RU (&H46D,
'Bashkir, Cyrillic) sorts by tk_TM on Linux, which puts Cyrillic e (U+044D) before schwa (U+04D8) as Windows does;
'gn-PY (&H474, Guarani) and moh-CA (&H47C, Mohawk) by en_US, which sorts their letter apostrophe U+02BC as a letter
'after z, where Windows weighs it only when all else is equal (Linux's output differs there: output-linux.txt).
Option Explicit

'Prints the result of one StrComp, or the error it gave.
Private Sub Show(ByVal Label As String, ByVal A As String, ByVal B As String, ByVal Locale As Long)
  Dim R As String
  On Error GoTo Failed
  R = CStr(StrComp(A, B, Locale))
  Console.WriteText Label & " " & R & vbLf
  Exit Sub
Failed:
  Console.WriteText Label & " e" & CStr(Err.Number) & vbLf
End Sub

Sub Main()
  Console.Show
  Show "ba e/schwa", ChrW$(&H44D), ChrW$(&H4D8), &H46D
  Show "ba schwa/e", ChrW$(&H4D8), ChrW$(&H44D), &H46D
  Show "ba E/Schwa", ChrW$(&H42D), ChrW$(&H4D9), &H46D
  Show "gn apostrophe/a", ChrW$(&H2BC), "a", &H474
  Show "gn a/apostrophe", "a", ChrW$(&H2BC), &H474
  Show "gn apostrophe-a/a", ChrW$(&H2BC) & "a", "a", &H474
  Show "gn apostrophe/A", ChrW$(&H2BC), "A", &H474
  Show "moh apostrophe/a", ChrW$(&H2BC), "a", &H47C
  Show "moh ka/k-apostrophe", "ka", "k" & ChrW$(&H2BC), &H47C
End Sub
