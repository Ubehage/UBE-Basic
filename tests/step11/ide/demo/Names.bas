Attribute VB_Name = "Names"
Option Explicit

Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Const MOST As Long = 9
Private mCount As Long, Trim As Long
Public Type Pair
    First As Point
    Second1 As Long
End Type

' Names of every kind, for the test Definitions.
Public Function Pick(ByVal Left As String, ByVal Size As Long, _
    Optional ByVal Colour1 As Colour = clGreen) As String
    Dim t As Pair, c As New Counter, box As FMain
    Static calls As Long
    If Size > MOST Then GoTo TooLong
    t.First.X = Colour.clRed
    mCount = mCount + GetTickCount()
    Pick = VBA.Left(Left, Size) & Mid$(Left, 2)
    c.Add t.Second1
    With t.First
        .Label = Pick
    End With
    Set box = FMain
    box.Label1.Caption = CStr(calls)
    calls = Start.Twice(c.Value)
    Debug.Print Left(Left, 1), Err.Number, App.Path, Len(Left)
    Exit Function
TooLong:
    Pick = "": Resume Next
End Function

' Variables with the names of functions.
Private Sub Sides()
    Dim Right As Long
    Right = Trim
    Debug.Print Right(Trim("abc"), Right)
End Sub

' And of procedures of the program.
Private Sub Others()
    Dim Pick As Long, Twice As Long
    Pick = 1: Twice = 2
    Debug.Print Pick("abc", Pick); Twice(Twice); Names.Pick("a", 1)
End Sub
