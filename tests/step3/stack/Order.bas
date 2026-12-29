Attribute VB_Name = "Order"
' A tree and a chain freed with much and with little stack left: Class_Terminate in the same order.
Option Explicit
Public Text As String
Public Count As Long
Public LastId As Long
Public Wrong As Long
Public Mode As Long

Private Function Tree(ByVal Id As String, ByVal Levels As Long) As Kid
    Dim k As New Kid
    k.Id = Id
    If Levels > 0 Then
        Set k.A = Tree(Id & "a", Levels - 1)
        Set k.B = Tree(Id & "b", Levels - 1)
        k.V = Array(1, Tree(Id & "v", Levels - 2), "x")
        k.Arr = Array(Tree(Id & "r", Levels - 2), 1)
    End If
    Set Tree = k
End Function

Private Sub Low(ByVal N As Long)
    Dim k As Kid
    On Error Resume Next
    Low N + 1
    If Err.Number = 28 Then
        Err.Clear
        ' (not much is left here)
        If Text = "" Then
            Set k = Keep: Set Keep = Nothing
            Set k = Nothing
        End If
    End If
End Sub
Public Keep As Kid

Public Function CountUp(ByVal N As Long) As Long
    If N > 0 Then CountUp = CountUp(N - 1) + 1
End Function

Private Sub Chain(ByVal N As Long, ByVal Deep As Boolean, ByVal How As Long)
    Dim i As Long, k As Kid, last As Kid, c As Collection, d As Collection
    Mode = 1: Count = 0: LastId = N + 1: Wrong = 0
    For i = 1 To N
        Set k = New Kid
        k.Id = i
        Select Case How
        Case 0: Set k.A = last
        Case 1: Set k.V = last
        Case 2: k.Arr = Array(0, last)
        Case 3: Set k.C = New Collection: k.C.Add last
        End Select
        Set last = k
    Next
    Set k = Nothing
    If Deep Then Text = "": Set Keep = last: Set last = Nothing: Low 1 Else Set last = Nothing
    Console.WriteLine "chain " & How & " " & Deep & ": " & Count & ", wrong " & Wrong
    Mode = 0
End Sub

Sub Main(): Console.Show
    Dim t As Kid, plain As String, k As Long, v As Variant, i As Long
    Set t = Tree("t", 5)
    Set t = Nothing
    plain = Text
    Console.WriteLine Len(plain) & " " & Left$(plain, 60)
    Text = ""
    Set Keep = Tree("t", 5)
    Low 1
    Console.WriteLine "the same when the stack is low: " & (Text = plain)
    For k = 0 To 3
        Chain 1000, False, k
        Chain 1000, True, k
        Chain 1000000, False, k
        Chain 100000, True, k
    Next
    Console.WriteLine "end"
End Sub
