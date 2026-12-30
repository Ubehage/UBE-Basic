Attribute VB_Name = "TwiceMain"
' The code of this program is made twice: BindingCollection shows only while it is made that the program needs COM (compiler/DESIGN.md "COM").
' What the compiler puts into the program's statements the first time must be out again the second time.
Option Explicit
Private mGood As Long, mWrong As Long

Private Sub Check(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & ": " & Found & ", not " & Expected
End Sub

Sub Main()
    Dim L As New BindingCollection, c As New Collection, o As Object, v As Variant
    Console.Show
    Check "a program with BindingCollection", CStr(L.Count), "0"
    Check "an element of a control array with !", Rack!Cmd(2).Caption, "two"
    Check "the same with a dot", Rack.Cmd(1).Caption, "one"
    Check "a control with !", Rack!Free, "text"
    Check "through Controls", Rack.Controls("Cmd")(0).Caption, "none"
    Load Rack.Cmd(5)
    Rack!Cmd(5).Caption = "five"
    Check "a new element", Rack.Cmd(5).Caption & Rack.Cmd.UBound, "five5"
    c.Add "in it", "k"
    Set o = c
    Set v = c
    Check "a Collection with !", c!k, "in it"
    Check "an Object with !", o!k, "in it"
    Check "a Variant with !", v!k, "in it"
    Check "a default member", c(1) & o(1) & v(1), "in itin itin it"
    Check "InStr without a start", CStr(InStr("abc", "c")), "3"
    Unload Rack
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub
