Attribute VB_Name = "HexOct"
Option Explicit
' Hex and Oct: VB6 and UBE compile this same file, and their outputs are compared
' (vb6-lang/measure/m104-hex-oct holds VB6's).
Private Type Rec
    I As Integer
    L As Long
End Type

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function E() As String
    If Err.Number <> 0 Then E = " e" & Err.Number
    Err.Clear
End Function

Private Sub Dbl(ByVal D As Double)
    Dim s As String, o As String
    On Error Resume Next
    s = "-": o = "-"
    s = Hex(D)
    o = Oct$(D)
    W "Double " & CStr(CCur(D) * 10) & ": " & s & " " & o & E()
End Sub

Private Sub Txt(ByVal T As String)
    Dim s As String, o As String
    On Error Resume Next
    s = "-": o = "-"
    s = Hex$(T)
    o = Oct(T)
    W "'" & T & "': " & s & " " & o & E()
End Sub

Private Sub Lng(ByVal L As Long)
    Dim i As Integer, b As Byte, c As Currency, f As Single, r As Rec
    c = L
    W Hex(L) & " " & Oct(L) & " " & Hex$(c) & " " & Oct$(c)
    b = L And 255
    W Hex(b) & " " & Oct(b)
    i = (L And 65535) - 32768
    W Hex(i) & " " & Oct(i) & " " & Hex(Int(i)) & " " & Hex(Fix(i)) & " " & Hex(Round(i))
    f = i
    r.I = i: r.L = L
    W Hex(f) & " " & Oct(f) & " " & Hex$(r.I) & " " & Hex$(r.L) & " " & Len(Hex(L) & Oct(b))
End Sub

Sub Main(): Console.Show
    Dim i As Long, l As Long, a(1 To 2) As Integer
    #If UBE Then
    #Else
    Open App.Path & "\results.txt" For Output As #1
    #End If
    W Hex(0) & Oct(0) & " " & Hex(255) & " " & Hex(&HABCDEF) & " " & Hex(True) & " " & Hex(False) & " " & Oct(True) & " " & Hex(65535) & " " & Hex(&HFFFF) & " " & Hex(&HFFFF&) & " " & Oct(&O777) & " " & Hex(Number:=16)
    a(2) = -2
    W Hex$(a(2)) & " " & Oct$(a(2)) & " " & Hex(CByte(200)) & " " & Hex(CInt(-1)) & " " & Hex(CLng(-1)) & " " & Hex(CBool(5)) & " " & LCase$(Hex(48879)) & " " & Hex("&H" & Hex(48879))
    Dbl 0: Dbl 2.5: Dbl 3.5: Dbl -2.5: Dbl -1: Dbl 0.4: Dbl -0.4: Dbl 2147483647: Dbl -2147483648#: Dbl 2147483647.4: Dbl -2147483648.4
    Txt "255": Txt " 16 ": Txt "-1": Txt "&HFF": Txt "&O17": Txt "2147483647": Txt "": Txt "x": Txt "1E3"
    Lng 0: Lng 1: Lng -1: Lng 2147483647: Lng &H80000000: Lng 65535: Lng 65536: Lng 32768
    l = 1
    For i = 1 To 60
        l = (l And 32767) * 40503 + 12345 - i * 1000000
        Lng l
    Next
    #If UBE Then
    #Else
    Close #1
    #End If
End Sub
