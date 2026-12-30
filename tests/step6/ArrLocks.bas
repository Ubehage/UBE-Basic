Attribute VB_Name = "ArrLocks"
' An array is locked while a call has one of its elements, and only then (bug report 2026-12-30: until the end of the statement).
' The numbers are VB6's.
Option Explicit
Private Type Item
    Name As String
    N As Long
End Type
Private a() As Item
Private b() As String
Private v As Variant
Private mWrong As Long
Private mBox As LockBox
#If Linux Then
Private Declare Function Compare Lib "libc.so.6" Alias "strcmp" (ByVal A As String, ByVal B As String) As Long
Private Declare Sub CopyLong Lib "libc.so.6" Alias "memcpy" (T As Any, F As Any, ByVal N As LongPtr)
#Else
Private Declare Function Compare Lib "kernel32" Alias "lstrcmpA" (ByVal A As String, ByVal B As String) As Long
Private Declare Sub CopyLong Lib "kernel32" Alias "RtlMoveMemory" (T As Any, F As Any, ByVal N As LongPtr)
#End If

Private Function Join2(F As String, N As String) As String
    Join2 = F & "/" & N
End Function

Private Function Fails(N As String) As String
    Err.Raise 1000
End Function

Private Function Inside(N As String) As String
    On Error Resume Next
    ReDim a(0 To 9)
    Inside = Err.Number
End Function

Private Function Whole(T As Item) As Long
    Whole = T.N
End Function

Private Function OfAny(X As Variant) As String
    OfAny = X
End Function

Public Function Again(ByVal P As String) As Long
    On Error Resume Next
    ReDim a(0 To 3)
    Again = Err.Number
    a(1).Name = "one"
    Err.Clear
    ReDim b(0 To 3)
    If Err.Number <> 0 Then Again = Err.Number
    Err.Clear
    ReDim v(0 To 3)
    If Err.Number <> 0 Then Again = Err.Number
End Function

Private Function Moved(ByVal I As Long) As Long
    a(I).N = 5
    CopyLong a(I + 1).N, a(I).N, 4
    Moved = a(I + 1).N
End Function

Private Sub Check(ByVal What As String, ByVal Got As Long, ByVal Want As Long)
    If Got <> Want Then mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & ": " & Got & ", not " & Want
End Sub

Sub Main()
    Dim s As String, k As Long, o As New Collection, late As Object
    Console.Show
    k = Again("")
    Check "plain", Again("plain"), 0
    Check "member of an element", Again(Join2("x", a(1).Name)), 0
    Check "element", Again(Join2("y", b(1))), 0
    Check "two", Again(Join2(b(0), b(1)) & Join2(a(0).Name, b(2))), 0
    Check "nested", Again(Join2(Join2(b(0), b(1)), "z")), 0
    Check "a Type", Again(Whole(a(1))), 0
    Check "of a Variant", Again(OfAny(v(1))), 0
    Check "library", Again(Left$(b(1), 2) & Len(a(1).Name)), 0
    Check "joined", Again("v" & a(1).Name), 0
    s = Join2("x", a(1).Name): Check "before", Again(s), 0
    If a(1).Name = "one" Then Check "in If", Again(""), 0
    With a(1)
        Check "in With", Again(""), 10
    End With
    Check "in the call itself", Inside(a(1).Name), 10
    Check "twice around", Again(Inside(a(1).Name)), 0
    Set mBox = New LockBox: Set late = mBox
    Check "method", Again(mBox.Join(a(1).Name)), 0
    Check "late", Again(late.Join(a(1).Name)), 0
    Check "late, a String", Again(late.Join(b(1))), 0
    Check "late, a Variant", Again(late.Join(v(1))), 0
    a(1).Name = "one": b(1) = "b"
    Check "Declare", Again(Compare(a(1).Name, b(1))), 0
    Check "an array's element for As Any", Again(Moved(1)), 0
    Check "event", mBox.Tell(b(1)), 10
    Check "after the event", Again(""), 0
    CopyLong a(0).N, a(1).N, 4: Check "Declare as a statement", Again(""), 0
    late.Join b(1): Check "late as a statement", Again(""), 0
    ' after an error in the call, or in a later one of the statement, the array is free too
    On Error Resume Next
    For k = 1 To 3
        s = Join2("x", Fails(b(1)))
        s = Fails(a(1).Name)
        s = late.Fails(b(1))
        s = mBox.Fails(a(1).Name)
        s = Join2("x", a(1).Name) & Fails(b(1))
        o.Add Fails(b(1)), Fails(a(1).Name)
        Check "after an error", Again(""), 0
    Next
    If mWrong = 0 Then Console.WriteLine "all right"
End Sub
