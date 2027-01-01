Attribute VB_Name = "ApartMain"
' Two threads use a DLL whose module variables each thread has for itself.
Option Explicit

Sub Main()
    Dim o As Object, t As Thread
    Set o = CreateObject("DebugApart.Tally")
    o.Add 5
    Set t = CallNew Other
    t.Wait
    o.Add 1
    Debug.Print "main"; o.Count
End Sub

Sub Other()
    Dim o As Object
    Set o = CreateObject("DebugApart.Tally")
    o.Add 2
    o.Add 3
    Debug.Print "other"; o.Count
End Sub
