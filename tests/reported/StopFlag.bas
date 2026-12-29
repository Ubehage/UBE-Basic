' A loop that looks at a shared module variable never sees what another thread stores in it (-O2 moves the read out of the loop).
Option Console
Option Explicit
Private mStop As Boolean
Private mN As Long
Sub Spin()
    Dim i As Long
    Do Until mStop
        i = (i + 1) And 65535
    Loop
    mN = i
End Sub
Sub Main()
    Dim t As Thread, u As Double
    Console.Show
    Set t = CallNew Spin
    u = Timer: Do While Timer - u < 0.3: DoEvents: Loop
    mStop = True
    Console.WriteLine "ended " & t.Wait(2000)
    End
End Sub
