Attribute VB_Name = "Program"
Option Explicit

'Tells whether a String is the null String or an empty text.
Function Kind(S As String) As String
  If (StrPtr(S) = 0) Then Kind = "null" Else Kind = "text"
End Function

'An empty line read with Line Input # (from a UTF-8 file, utf8.txt, and from one in the PC's code page, ansi.txt,
'whose E9 is no UTF-8) or with Console.ReadLine is an empty text, as VB6's Line Input gives it.
Sub Main()
  Dim I As Integer, L As String, V As Variant
  Console.Show
  I = FreeFile
  Open "utf8.txt" For Input As #I
  Line Input #I, L
  Console.WriteLine "line input empty " & Kind(L) & " " & CStr(Len(L))
  Line Input #I, L
  Console.WriteLine "line input [" & L & "]"
  Line Input #I, V
  L = V
  Console.WriteLine "line input empty Variant " & CStr(VarType(V)) & " " & CStr(Len(V)) & " " & Kind(L)
  Close #I
  I = FreeFile
  Open "ansi.txt" For Input As #I
  Line Input #I, L
  Console.WriteLine "line input empty, code page file " & Kind(L) & " " & CStr(Len(L))
  Line Input #I, L
  Console.WriteLine "code page line " & CStr(AscW(L))
  Close #I
  L = Console.ReadLine()
  Console.WriteLine "ReadLine empty " & Kind(L) & " " & CStr(Len(L))
  L = Console.ReadLine()
  Console.WriteLine "ReadLine [" & L & "]"
End Sub
