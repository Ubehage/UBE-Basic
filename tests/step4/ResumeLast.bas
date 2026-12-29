Attribute VB_Name = "ResumeLast"
Option Explicit
Option Console
' On Error Resume Next goes on in the block when its last statement fails.
Private Zero As Long
Private Out As String

Private Sub Bad(ByVal i As Long)
    Out = Out & i
    If i = 2 Then i = i \ Zero
    Out = Out & "."
End Sub

Private Sub Show(ByVal Name As String)
    Console.WriteLine Name & ": " & Out
    Out = ""
End Sub

Sub Main()
    Dim i As Long, v As Variant, c As Collection, a(1 To 3) As Long
    Console.Show
    On Error Resume Next
    Set c = New Collection
    For i = 1 To 3: c.Add i: a(i) = i: Next
    For i = 1 To 3: Bad i: Next
    Show "For"
    For v = 1 To 3: Bad v: Next
    Show "For, a Variant"
    For Each v In a: Bad v: Next
    Show "For Each, an array"
    For Each v In Array(1, 2, 3): Bad v: Next
    Show "For Each, an array in a Variant"
    For Each v In c: Bad v: Next
    Show "For Each, a Collection"
    For Each v In c: For Each v In a: Bad v: Next: Next
    Show "For Each in a For Each"
    i = 0
    Do While i < 3: i = i + 1: Bad i: Loop
    Show "Do While"
    i = 0
    Do: i = i + 1: Bad i: Loop Until i = 3
    Show "Loop Until"
    i = 0
    Do: i = i + 1: If i = 4 Then Exit Do
    Bad i: Loop
    Show "Do"
    i = 0
    While i < 3: i = i + 1: Bad i: Wend
    Show "While"
    For i = 1 To 3
        Select Case i
        Case 2: Bad i
        Case Else: Out = Out & "e"
        End Select
    Next
    Show "Select"
    For i = 1 To 3
        If i = 2 Then
            Bad i
        Else
            Out = Out & "e"
        End If
    Next
    Show "If"
    For i = 1 To 3
        With c
            Bad .Item(i)
        End With
        Out = Out & "w"
    Next
    Show "With"
End Sub
