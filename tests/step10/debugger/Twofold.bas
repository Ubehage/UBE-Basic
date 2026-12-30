Attribute VB_Name = "TwoMain"
' Code that is changed while it runs, in a program whose code is made twice: BindingCollection shows only while it is made
' that the program needs COM (compiler/DESIGN.md "COM"). See running-twofold.txt.
Option Explicit
Private mAll As New Collection

Sub Main()
    Dim o As Object, k As Long
    mAll.Add "one", "a": mAll.Add "two", "b": mAll.Add "three", "c"
    Set o = mAll
    For k = 1 To 3
        Debug.Print "main"; k; Pick(o, k)
    Next
    Debug.Print Binds()
End Sub

Private Function Pick(ByVal o As Object, ByVal N As Long) As String
    Dim s As String, v As Variant
    For Each v In mAll
        If N = 1 Then
            s = s & v & o!a
        Else
            s = s & o(N) & mAll(N)
        End If
    Next
    Pick = s
End Function

Private Function Binds() As String
    Dim L As New BindingCollection
    Binds = "bindings" & L.Count
End Function
