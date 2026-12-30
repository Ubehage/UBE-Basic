Attribute VB_Name = "Running"
' Procedures that are changed while they run: running.txt stops in the middle of each and replaces lines of it.
Option Explicit

Public Alive As Long
Private Type Big
    N(1 To 20000) As Long
    Text As String
End Type

Sub Main()
    Locals 3
    Debug.Print "locals"; Alive
    Loops
    Debug.Print "loops"; Alive
    Eaches
    Debug.Print "eaches"; Alive
    Withs
    Debug.Print "withs"; Alive
    Handlers
    Debug.Print "handlers"; Alive
    Subs
    Debug.Print "subs"; Alive
    Debug.Print "deep"; Deep(1); Alive
    Branches 1
    Branches 2: Arrivals 2
    Debug.Print "large"; Large(5); Alive
    Debug.Print "over"; Alive
End Sub

Private Sub Locals(ByVal N As Long)
    Dim s As String, o As Counted, gone As Counted, v As Variant
    s = "text" & N
    Set o = New Counted
    Set gone = New Counted
    v = s & "!"
    Debug.Print "one"; Alive
    Debug.Print "two "; s; " "; v; o.Name
End Sub

Private Sub Loops()
    Dim i As Long, j As Integer, v As Variant, total As Long
    For i = 1 To 4
        For j = 10 To 30 Step 10
            total = total + i * j
        Next
        Debug.Print "i"; i; total
    Next
    For v = 1 To 2 Step 0.5
        Debug.Print "v "; v
    Next
End Sub

Private Sub Eaches()
    Dim c As New Collection, a(1 To 3) As String, o As Counted, x As Variant, k As Long
    For k = 1 To 3
        c.Add New Counted
        a(k) = "a" & k
    Next
    For Each o In c
        Debug.Print "object "; o.Name
    Next
    For Each x In a
        Debug.Print "element "; x
    Next
End Sub

Private Sub Withs()
    Dim o As Counted
    Set o = New Counted
    With New Counted
        .Name = "with"
        Debug.Print "in "; .Name
    End With
    With o
        .Name = "other"
        Debug.Print "in "; .Name
    End With
End Sub

Private Sub Handlers()
    Dim n As Long
    On Error GoTo Wrong
    n = 1 \ n
    Debug.Print "after"; n
    Err.Raise 1000, , "raised"
    Exit Sub
Wrong:
    Debug.Print "error"; Err.Number
    n = n + 1
    If n < 3 Then Resume Next
End Sub

Private Sub Subs()
    Dim n As Long
    GoSub First
    GoSub Second
    Debug.Print "back"; n
    Exit Sub
First:
    n = n + 1
    Return
Second:
    n = n + 10
    GoSub First
    Return
End Sub

Private Function Deep(ByVal N As Long) As String
    Dim s As String, o As Counted
    Set o = New Counted
    s = "<" & N
    If N < 4 Then s = s & Deep(N + 1)
    Deep = s & ">" & N
End Function

Private Sub Branches(ByVal N As Long)
    If N = 1 Then
        Debug.Print "then"
        Debug.Print "last of then"
    Else
        Debug.Print "else"
    End If
    Select Case N
    Case 1
        Debug.Print "case 1"
    Case 2
        Debug.Print "case 2"
    End Select
End Sub

Private Function Large(ByVal N As Long) As Long
    Dim b As Big
    b.N(N) = N
    b.Text = "large"
    Large = b.N(N) + Len(b.Text)
End Function

Private Function Ask(ByVal N As Long) As Boolean
    Ask = (N = 1)
End Function

Private Sub Arrivals(ByVal N As Long)
    Dim k As Long
    If Ask(N) Then
        Debug.Print "yes"
    Else
        Debug.Print "no"
    End If
    Do
        k = k + 1
        Debug.Print "loop"; k
    Loop While Ask(k)
    On Error GoTo Wrong
    k = 1 \ (Ask(0) And 0)
    Exit Sub
Wrong:
    Debug.Print "wrong"
End Sub
