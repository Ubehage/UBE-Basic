Attribute VB_Name = "K1"
' AppActivate and SendKeys on other programs: K1 step/step/... ; A=title, P=pid, S=keys, W=wait keys, Z=ms ("^" stands for "/")
Option Explicit
Option Console
Private Declare Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
Sub Main()
    Dim s As Variant, v As String, t As Double
    Console.Show
    For Each s In Split(Replace(Command$, """", ""), "/")
        v = Mid$(s, 3)
        On Error Resume Next
        Err.Clear
        t = Timer
        Select Case Left$(s, 1)
        Case "A": AppActivate v
        Case "P": AppActivate Val(v)
        Case "S": SendKeys v
        Case "W": SendKeys v, True
        Case "U": SendKeys "æøå ÆØÅ € ß " & ChrW$(&H65E5) & ChrW$(&H672C) & " " & ChrW$(&HD83D) & ChrW$(&HDE00) & " ñ" & ChrW$(&H416), True
        Case "X": End
        Case "V": AppActivate v, True
        Case "N": AppActivate Null
        Case "E": AppActivate ""
        Case "Z": usleep Val(v) * 1000
        Case "R": Console.WriteLine "shell " & (Shell(v, 1) > 0)
        Case "Q": Dim id As Double: id = Shell(v, 1): usleep 2500000: AppActivate id: Console.WriteLine "activated " & (id > 0)
        End Select
        Console.WriteLine s & " -> " & Err.Number & " " & Err.Description & " " & Int((Timer - t) * 1000) & " ms"
        On Error GoTo 0
    Next
End Sub
