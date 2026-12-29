Attribute VB_Name = "Program"
'InStrRev, Replace and Split take how to compare by name, Compare:= (VB6 measured 2026-12-13: their arguments may be
'named; InStr's and StrComp's may not).
Option Explicit

Sub Main()
  Console.Show
  Console.WriteLine CStr(InStrRev("aBcb", "B", Compare:=vbTextCompare)) & " " & CStr(InStrRev("aBcb", "B", Start:=3, Compare:=vbTextCompare)) & " " & CStr(InStrRev(StringMatch:="B", StringCheck:="abc", Compare:=1))
  Console.WriteLine Replace("aBcb", "b", "#", Compare:=vbTextCompare) & " " & Join(Split("aBcb", "b", Compare:=vbTextCompare), ",")
End Sub
