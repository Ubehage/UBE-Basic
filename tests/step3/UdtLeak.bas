Attribute VB_Name = "UdtLeak"
Option Explicit
' Memory must stay flat: build with -d LONGRUN=1 for ten times the rounds and compare the peak memory
' (measured from outside).
Public ObjsGone As Long
Public Quiet As Boolean

Private Type Part
    Name As String
    Items() As String
    Fix(1) As String
End Type

Private Type Whole
    Id As Long
    P As Part
    Parts() As Part
    O As UdtObj
End Type

Private Keep As Whole

Function Build(ByVal S As String) As Whole
    Build.P.Name = S
    ReDim Build.P.Items(1)
    Build.P.Items(1) = S & "i"
    ReDim Build.Parts(1)
    Build.Parts(1) = Build.P
    Set Build.O = New UdtObj
End Function

Sub Change(w As Whole)
    w.P.Fix(0) = w.P.Fix(0) & "."
    w.Id = w.Id + 1
    If w.Id > 50 Then w.P.Fix(0) = "": w.Id = 0
End Sub

Sub Main(): Console.Show
    Dim i As Long, rounds As Long, a As Whole, b As Whole, arr() As Whole, f(2) As Whole
#If LONGRUN Then
    rounds = 1000000
#Else
    rounds = 100000
#End If
    Quiet = True
    For i = 1 To rounds
        a = Build("x" & i)
        b = a
        b.P.Items(0) = "changed"
        ReDim arr(1)
        arr(1) = Build("y")
        arr(0) = b
        ReDim Preserve arr(3)
        f(i Mod 3) = a
        If i Mod 7 = 0 Then Erase f
        Change Keep
        Keep.Parts = a.Parts
        CallNewless a
    Next
    Erase arr
    Console.WriteLine "rounds " & rounds & " objects gone " & ObjsGone
End Sub

Sub CallNewless(w As Whole)
    Dim t As Whole
    t = w
    t.P.Name = t.P.Name & "!"
End Sub
