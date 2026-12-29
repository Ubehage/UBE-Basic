Attribute VB_Name = "ThreadVarErr"
Option Explicit
' What CallNew refuses, one in each procedure (messages: ThreadVarErr.txt).
Private Declare Function LenA Lib "kernel32" Alias "lstrlenA" (ByVal S As String) As Long
Private Declare Function FormatC Lib "msvcrt" Alias "sprintf" (ByVal B As String, ByVal F As String, ParamArray P()) As Long
Private Declare Sub Fill Lib "kernel32" Alias "RtlZeroMemory" (V As Any, ByVal N As LongLong)
Private Type Rec
    N As Long
End Type
Private Type Other
    N As Long
End Type
Sub Main()
End Sub
Sub Longs(A() As Long)
End Sub
Sub TakeRec(R As Rec)
End Sub
Sub TakeThread(T As Thread)
End Sub
Sub Two(ByVal A As Long, B As Variant)
End Sub
Sub E1()
    Dim t As Thread, o As Other, s As String, v As Variant
    Set t = CallNew LenA()
End Sub
Sub E2()
    Dim t As Thread, o As Other, s As String, v As Variant
    Set t = CallNew Longs(5)
End Sub
Sub E3()
    Dim t As Thread, o As Other, s As String, v As Variant
    Set t = CallNew TakeRec(o)
End Sub
Sub E4()
    Dim t As Thread, o As Other, s As String, v As Variant
    Set t = CallNew Two(1)
End Sub
Sub E5()
    Dim t As Thread, o As Other, s As String, v As Variant
    Set t = CallNew Two(1, 2, 3)
End Sub
Sub E6()
    Dim t As Thread, o As Other, s As String, v As Variant
    Set t = CallNew v.Foo(1)
End Sub
Sub E7()
    Dim t As Thread, o As Other, s As String, v As Variant
    Set t = CallNew t.Nope(1)
End Sub
Sub E8()
    Dim t As Thread, o As Other, s As String, v As Variant
    Set t = CallNew t.ID
End Sub
Sub E9()
    Dim t As Thread, o As Other, s As String, v As Variant
    CallNew FormatC(s, s, v)
End Sub
Sub E10()
    Dim t As Thread, o As Other, s As String, v As Variant
    CallNew FormatC(s, s, , 1)
End Sub
Sub E11()
    Dim t As Thread, o As Other, s As String, v() As Variant
    CallNew Fill(v, 4)
End Sub
Sub E12()
    Dim t As Thread, o As Other, s As String, v As Variant
    t.Result = 5
End Sub
Sub E13()
    Dim t As Thread, o As Other, s As String, v As Variant
    CallNew Two(, 2)
End Sub
Sub E14()
    Dim t As Thread, o As Other, s As String, v As Variant
    CallNew NoSuch(1)
End Sub
Sub E15()
    Dim t As Thread, o As Other, s As String, v As Variant
    CallNew Two(1, C:=3)
End Sub
Sub E16()
    Dim t As Thread, o As Other, s As String, v As Variant
    CallNew TakeThread(o)
End Sub
Sub E17()
    Dim t As Thread, o As Other, s As String, v As Variant
    CallNew TakeThread(5)
End Sub
Sub E18()
    Dim t As Thread, o As Other, s As String, v As Variant
    CallNew o(1)
End Sub
