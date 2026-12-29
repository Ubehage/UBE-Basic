Attribute VB_Name = "Program"
Option Explicit

Sub Main()
  Dim Name As String
  Dim Line As String
  Dim D As Date
  Console.Show
  Name = "colon.txt"
  Open Name For Output As #9: Print #9, "one": Close #9
  Open Name For Input As #9: Line Input #9, Line: Close #9
  Console.WriteLine Line
  Open Name For Output As #9: Print #9, Year(#2/3/2026#): Close #9
  Open Name For Input As #9: Line Input #9, Line: Close #9
  Console.WriteLine Line
  D = #2/3/2026#: Console.WriteLine Format(D, "yyyy-mm-dd")
End Sub
