Attribute VB_Name = "BG"
' Groups of radio buttons. Command line: seeds from, to
Option Explicit
Option Console
Sub Main()
    Dim s As Long, c() As String
    ProbeStart: BenchStart "out/bg.txt": ProbeRegister
    BenchQuiet = True: Console.Show
    c = Split(Command$, " ")
    For s = Val(c(0)) To Val(c(1)): BenchCheck "seed " & s, ProbeGroup(0, s), ProbeGroup(1, s): Next
    BenchEnd
End Sub
