' Every procedure below is refused (errors.txt).
Option Explicit
Sub Main()
    Dim o As Object
    Set o = 5
End Sub
Sub A1(ByVal T As ErrThing)
    Dim x As Variant
    For Each x In T: Next
End Sub
Sub A2(ByVal O As Object)
    Dim n As Long
    For Each n In O: Next
End Sub
Sub A3(ByVal O As Object)
    Dim th As Thread
    Set th = CallNew O.Pair(1)
End Sub
Sub A4(ByVal T As ErrThing)
    T.Nowhere = 5
End Sub
Sub A5()
    Dim x As Variant
    For Each x In Nothing: Next
End Sub
Sub A6(ByVal O As Object)
    TakeLong O
End Sub
Sub A7(ByVal V As Variant)
    V(N:=1) = 2
End Sub
Sub TakeLong(N As Long)
End Sub
