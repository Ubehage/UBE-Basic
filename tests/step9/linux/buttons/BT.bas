Attribute VB_Name = "BT"
' Pictures of the class BUTTON: every kind, style and state.
Option Explicit
Option Console
Dim mN As Long
Sub Main()
    Dim k As Variant, x As Variant, s As Variant, t As Variant, f As Long, z As Long, st As Long, name As String
    BenchStart "out/bt.txt"
    ProbeRegister
    BenchQuiet = True
    Dim fonts(0 To 3) As LongLong
    fonts(0) = BenchFont: fonts(1) = ProbeFont("Arial", 13): fonts(2) = ProbeFont("Times New Roman", 21): fonts(3) = ProbeFont("Tahoma", 11)
    For f = 0 To 3
        BenchFont = fonts(f)
        For Each k In Array(0, 1, 2, 3, 4, 5, 6, 7, 9, &H1002, &H1004, &H1006, 8, 12)
            For Each x In Array(0, &H20, &H100, &H200, &H300, &H400, &H800, &HC00, &H8000&, &H2000, &H2300, &H2420, &H2A20, &H8000000, &HA008000, &HA000100)
                For Each t In Array("", "b", "A&bg one two", "Some text that is longer than the control" & vbCrLf & "and a second line")
                    z = z + 1
                    BenchColors = z Mod 3
                    If (x And &H2000) = 0 Then t = Replace(t, vbCrLf, " ")
                    name = "f" & f & " " & Hex$(k Or x) & " " & Left$(t, 12) & " c" & BenchColors
                    BenchPair "BUTTON", "UBE.Button", k Or x, 0, t, 30 + (z * 7) Mod 90, 12 + (z * 5) Mod 41
                    BenchLook name
                    BenchTold name
                    st = z Mod 4
                    If st > 1 And (x And &H8000&) <> 0 Then st = 1
                    If st Then Both name, 241, st, 0
                    If (z And 4) <> 0 And (x And &H8000000) = 0 Then Both name, 243, 1, 0
                    BenchLook name & " state"
                    BenchFocused = True
                    BenchLook name & " focus"
                    BenchFocused = False
                    BenchLook name & " left"
                    BenchTold name
                Next
            Next
        Next
    Next
    BenchEnd
End Sub
