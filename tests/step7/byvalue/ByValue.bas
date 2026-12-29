Attribute VB_Name = "ByValue"
Option Explicit
' Types passed by value (ByVal before the argument), against shapes.c: every line must end with the same number twice.
Private Type Tb1
    A As Byte
End Type
Private Type Ts2
    A As Integer
    B As Byte
End Type
Private Type Ts3
    A As Integer
    B As Integer
    C As Integer
End Type
Private Type Ti1
    A As Long
End Type
Private Type Ti2
    A As Long
    B As Long
End Type
Private Type Ti3
    A As Long
    B As Long
    C As Long
End Type
Private Type Ti4
    A As Long
    B As Long
    C As Long
    D As Long
End Type
Private Type Tf1
    A As Single
End Type
Private Type Tf2
    A As Single
    B As Single
End Type
Private Type Tf3
    A As Single
    B As Single
    C As Single
End Type
Private Type Tf4
    A As Single
    B As Single
    C As Single
    D As Single
End Type
Private Type Tfi
    A As Single
    B As Long
End Type
Private Type Tffi
    A As Single
    B As Single
    C As Long
End Type
Private Type Tiff
    A As Long
    B As Single
    C As Single
End Type
Private Type Td1
    A As Double
End Type
Private Type Td2
    A As Double
    B As Double
End Type
Private Type Tdi
    A As Double
    B As Long
End Type
Private Type Tid
    A As Long
    B As Double
End Type
Private Type Td3
    A As Double
    B As Double
    C As Double
End Type
Private Type Ttx
    S As String
    F As String * 6
End Type
Private Type Tfd
    F As String * 3
    D As Double
End Type
Private Type Tnest
    I As Ti1
    F As Tf1
    D As Td1
End Type
Private Type Tarr
    V(0 To 4) As Integer
End Type
Private Type Tbig
    V(0 To 19) As LongLong
End Type
Private Declare Function Pb1 Lib "shapes" Alias "tb1" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Ps2 Lib "shapes" Alias "ts2" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Ps3 Lib "shapes" Alias "ts3" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pi1 Lib "shapes" Alias "ti1" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pi2 Lib "shapes" Alias "ti2" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pi3 Lib "shapes" Alias "ti3" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pi4 Lib "shapes" Alias "ti4" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pf1 Lib "shapes" Alias "tf1" (ByVal K As Long, S As Any, ByVal E As Double) As Double
Private Declare Function Pf2 Lib "shapes" Alias "tf2" (ByVal K As Long, S As Any, ByVal E As Double) As Double
Private Declare Function Pf3 Lib "shapes" Alias "tf3" (ByVal K As Long, S As Any, ByVal E As Double) As Double
Private Declare Function Pf4 Lib "shapes" Alias "tf4" (ByVal K As Long, S As Any, ByVal E As Double) As Double
Private Declare Function Pfi Lib "shapes" Alias "tfi" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pffi Lib "shapes" Alias "tffi" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Piff Lib "shapes" Alias "tiff" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pd1 Lib "shapes" Alias "td1" (ByVal K As Long, S As Any, ByVal E As Double) As Double
Private Declare Function Pd2 Lib "shapes" Alias "td2" (ByVal K As Long, S As Any, ByVal E As Double) As Double
Private Declare Function Pdi Lib "shapes" Alias "tdi" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pid Lib "shapes" Alias "tid" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pd3 Lib "shapes" Alias "td3" (ByVal K As Long, S As Any, ByVal E As Double) As Double
Private Declare Function Ptx Lib "shapes" Alias "ttx" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pfd Lib "shapes" Alias "tfd" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pnest Lib "shapes" Alias "tnest" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Parr Lib "shapes" Alias "tarr" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Pbig Lib "shapes" Alias "tbig" (ByVal K As Long, S As Any, ByVal E As Long) As Double
Private Declare Function Full Lib "shapes" Alias "full" (ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal D As LongLong, ByVal E As LongLong, S As Any, ByVal F As LongLong, ByVal G As LongLong) As Double
Private Declare Function FullF Lib "shapes" Alias "fullf" (ByVal A As Double, ByVal B As Double, ByVal C As Double, ByVal D As Double, ByVal E As Double, ByVal F As Double, ByVal G As Double, S As Any, ByVal H As Double, ByVal I As Double) As Double
Private Declare Function Mixed Lib "shapes" Alias "mixed" (ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal D As LongLong, ByVal E As LongLong, ByVal F As LongLong, S As Any, ByVal G As Double, T As Any, ByVal H As LongLong) As Double

Private Sub Check(ByVal Name As String, ByVal Got As Double, ByVal Want As Double)
    Console.WriteLine IIf(Got = Want, "ok ", "WRONG ") & Name & " " & Got & " " & Want
End Sub

Public Sub Main()
    Dim x As Ttx, y As Tfd, n As Tnest, a As Tarr, b As Tbig, t As Thread
    Console.Show
    Dim vb1 As Tb1
    vb1.A = 2: Check "b1", Pb1(1, ByVal vb1, 5), 5021
    Dim vs2 As Ts2
    vs2.A = 2: vs2.B = 3: Check "s2", Ps2(1, ByVal vs2, 5), 5321
    Dim vs3 As Ts3
    vs3.A = 2: vs3.B = 3: vs3.C = 4: Check "s3", Ps3(1, ByVal vs3, 5), 54321
    Dim vi1 As Ti1
    vi1.A = 2: Check "i1", Pi1(1, ByVal vi1, 5), 5021
    Dim vi2 As Ti2
    vi2.A = 2: vi2.B = 3: Check "i2", Pi2(1, ByVal vi2, 5), 5321
    Dim vi3 As Ti3
    vi3.A = 2: vi3.B = 3: vi3.C = 4: Check "i3", Pi3(1, ByVal vi3, 5), 54321
    Dim vi4 As Ti4
    vi4.A = 2: vi4.B = 3: vi4.C = 4: vi4.D = 5: Check "i4", Pi4(1, ByVal vi4, 5), 554321
    Dim vf1 As Tf1
    vf1.A = 2: Check "f1", Pf1(1, ByVal vf1, 5), 5021
    Dim vf2 As Tf2
    vf2.A = 2: vf2.B = 3: Check "f2", Pf2(1, ByVal vf2, 5), 5321
    Dim vf3 As Tf3
    vf3.A = 2: vf3.B = 3: vf3.C = 4: Check "f3", Pf3(1, ByVal vf3, 5), 54321
    Dim vf4 As Tf4
    vf4.A = 2: vf4.B = 3: vf4.C = 4: vf4.D = 5: Check "f4", Pf4(1, ByVal vf4, 5), 554321
    Dim vfi As Tfi
    vfi.A = 2: vfi.B = 3: Check "fi", Pfi(1, ByVal vfi, 5), 5321
    Dim vffi As Tffi
    vffi.A = 2: vffi.B = 3: vffi.C = 4: Check "ffi", Pffi(1, ByVal vffi, 5), 54321
    Dim viff As Tiff
    viff.A = 2: viff.B = 3: viff.C = 4: Check "iff", Piff(1, ByVal viff, 5), 54321
    Dim vd1 As Td1
    vd1.A = 2: Check "d1", Pd1(1, ByVal vd1, 5), 5021
    Dim vd2 As Td2
    vd2.A = 2: vd2.B = 3: Check "d2", Pd2(1, ByVal vd2, 5), 5321
    Dim vdi As Tdi
    vdi.A = 2: vdi.B = 3: Check "di", Pdi(1, ByVal vdi, 5), 5321
    Dim vid As Tid
    vid.A = 2: vid.B = 3: Check "id", Pid(1, ByVal vid, 5), 5321
    Dim vd3 As Td3
    vd3.A = 2: vd3.B = 3: vd3.C = 4: Check "d3", Pd3(1, ByVal vd3, 5), 54321
    x.S = "2": x.F = "3zzzz4": Check "tx", Ptx(1, ByVal x, 5), 54321
    y.F = "2z3": y.D = 4: Check "fd", Pfd(1, ByVal y, 5), 54321
    n.I.A = 2: n.F.A = 3: n.D.A = 4: Check "nest", Pnest(1, ByVal n, 5), 54321
    a.V(0) = 2: a.V(3) = 3: a.V(4) = 4: Check "arr", Parr(1, ByVal a, 5), 54321
    b.V(0) = 2: b.V(1) = 7: b.V(19) = 3: Check "big", Pbig(1, ByVal b, 5), 5321: Check "big kept", b.V(1), 7
    vi4.A = 1: vi4.B = 2: vi4.C = 3: vi4.D = 4
    Check "full", Full(1, 1, 1, 1, 1, ByVal vi4, 5, 6), 6543215
    vd2.A = 1: vd2.B = 2
    Check "fullf", FullF(1, 1, 1, 1, 1, 1, 1, ByVal vd2, 3, 4), 432107
    vid.A = 1: vid.B = 2: vf2.A = 4: vf2.B = 5
    Check "mixed", Mixed(1, 1, 1, 1, 1, 1, ByVal vid, 3, ByVal vf2, 6), 65432106
    Set t = CallNew Pi3(1, ByVal vi3, 5): t.Wait: Check "thread i3", t.Result, 54321
    Set t = CallNew Ptx(1, ByVal x, 5): t.Wait: Check "thread tx", t.Result, 54321
End Sub
