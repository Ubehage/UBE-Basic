Attribute VB_Name = "CmdLine"
Option Explicit
' Command$ (00-foundations.md "Command$"): the command line without the program's name. Each character
' is printed as its code too, so the output is ASCII only.

Sub Main(): Console.Show
    Dim s As String, k As Long, codes As String
    s = Command$
    For k = 1 To Len(s)
        codes = codes & " " & CStr(AscW(Mid$(s, k, 1)))
    Next
    Console.WriteLine "[" & s & "]" & " len " & CStr(Len(s))
    Console.WriteLine "codes" & codes
    Console.WriteLine "same " & CStr(Command() = s)
End Sub
