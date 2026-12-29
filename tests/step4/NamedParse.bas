Attribute VB_Name = "NamedParse"
Option Explicit
' Named-argument parse errors: one per procedure.

Sub Main()
    Foo A:=1, 2
End Sub

Sub NoValue()
    Foo A:=
End Sub

Sub Foo(ByVal A As Long, Optional ByVal B As Long)
End Sub
