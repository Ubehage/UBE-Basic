Attribute VB_Name = "Borrowed"
Option Explicit
' Values read from variables are borrowed: a later part of the same statement must not be able to
' free them. Also casts of ByRef object arguments, As New fields read from outside, and objects that
' Class_Terminate keeps or lets go.

Public Live As Long
Public Kept As Keeper
Public Self As Selfish
Public G As String

Sub Main(): Console.Show
    TestByRefCast
    TestReceiver
    TestIs
    TestStrings
    TestAsNewField
    TestKeeper
    Console.WriteLine "live at the end of Main: " & Live
    Set Self = New Selfish
    Self.Name = "abc"
End Sub

Sub ShowArea(s As BShape)
    Console.WriteLine "area=" & s.Area()
End Sub

Function MakeSquare(ByVal Side As Long) As BSquare
    Set MakeSquare = New BSquare
    MakeSquare.Side = Side
End Function

Sub TestByRefCast()
    ' a ByRef BShape parameter given an expression of another class: a cast copy
    ShowArea MakeSquare(3)
    ShowArea New BSquare
    Dim t As New Tracked
    Set t.Shape = MakeSquare(4)
    Console.WriteLine "Property Set ByRef, area=" & t.Shape.Area()
End Sub

Function Kill(t As Tracked) As Long
    Set t = Nothing
    Kill = 7
End Function

Function Swap(t As Tracked) As Tracked
    Set t = Nothing
    Set Swap = New Tracked
    Swap.V = 2
End Function

Sub TestReceiver()
    Dim t As Tracked
    Set t = New Tracked
    t.V = 42
    t.Show Kill(t)
    Console.WriteLine "t is Nothing: " & (t Is Nothing) & ", live " & Live
    Set t = New Tracked
    t.V = 43
    t.Show 1 + Kill(t)
    Console.WriteLine "nested: live " & Live
    Set t = New Tracked
    t.V = Kill(t)
    Console.WriteLine "member assignment: live " & Live
End Sub

Sub TestIs()
    Dim t As Tracked
    Set t = New Tracked
    t.V = 1
    Console.WriteLine "t Is Swap(t): " & (t Is Swap(t)) & ", live " & Live
End Sub

Function Change(s As String) As String
    Dim filler As String
    s = vbNullString
    filler = "XXXXXXXXXXXXXXXXXXXXXXXX"
    Change = "!"
End Function

Function ChangeG() As String
    Dim filler As String
    G = vbNullString
    filler = "YYYYYYYYYYYYYYYYYYYYYYYY"
    ChangeG = "?"
End Function

Sub TestStrings()
    Dim s As String, r As String
    s = "old local value, long enough"
    r = s & Change(s)
    Console.WriteLine "local: [" & r & "] s now [" & s & "]"
    G = "old module value, long enough"
    r = G & ChangeG()
    Console.WriteLine "module: [" & r & "]"
    s = "same"
    Console.WriteLine "compare: " & (s = Change(s))
End Sub

Sub TestAsNewField()
    Dim t As New Tracked
    t.Child.W = 5
    Console.WriteLine "As New field from outside: " & t.Child.W
    Console.WriteLine "Me.Child inside: " & t.OwnChild()
End Sub

Sub TestKeeper()
    Dim k As Keeper
    Set k = New Keeper
    k.Name = "k1"
    Set k = Nothing
    Console.WriteLine "kept object alive: " & (Not Kept Is Nothing) & ", name=[" & Kept.Name & "]"
    Set Kept = Nothing
    Console.WriteLine "released again: no second terminate"
End Sub
