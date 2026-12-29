Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#if win32 then
  Console.WriteLine "lower T"
#elseif 1 then
#else
#end if
#IF WIN32 THEN
  Console.WriteLine "upper T"
#END IF
End Sub
