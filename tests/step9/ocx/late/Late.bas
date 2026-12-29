Attribute VB_Name = "Late"
' A control made with CreateObject, without a container: its properties, its notes, its font.
Option Explicit
Private Good As Long, Bad As Long

Private Sub Check(ByVal What As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then Good = Good + 1 Else Bad = Bad + 1: Console.WriteLine "WRONG " & What & ": [" & Got & "] instead of [" & Want & "]"
End Sub

Public Sub Main()
    Dim k As Object, notes As Object, o As Object, p As Object
    Console.Show
    Set notes = CreateObject("UbeKnobs.KnobLog")
    Set k = CreateObject("UbeKnobs.Knob")
    Check "start", notes.Take(), "Initialize InitProperties Resize"
    k.Value = 12
    k.Caption = "Alone"
    Check "properties", k.Caption & " " & k.Value & " " & k.Text, "Alone 12 text"
    Check "around", Left$(k.Around(), 22), "name=Control mode=True"
    k.Grow 180, 90
    Check "size", k.Size(), "180x90"
    Set o = k.Font
    o.Name = "Arial": o.Size = 12: o.Bold = True
    Set o = k.Font
    Check "font", o.Name & " " & CLng(o.Size) & " " & o.Bold & " " & o.Italic, "Arial 12 True False"
    Set p = CreateObject("UbeKnobs.Pair")
    p.Turn 45
    Check "pair", p.State, "Inside 45 0 0 20>45"
    notes.Take
    Set k = Nothing
    Check "end", notes.Take(), "Terminate"
    Set p = Nothing
    Check "end of the pair", notes.Take(), "Terminate"
    Console.WriteLine Good & " good, " & Bad & " wrong"
End Sub
