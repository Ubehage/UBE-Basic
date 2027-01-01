Attribute VB_Name = "Shown"
Option Explicit
Sub Main()
    World.Show
End Sub

Public Sub SecondForm()
    Dim f As World
    Set f = New World
    f.Tag = "2"
    f.Show
End Sub

Public Sub CloseAll()
    Dim f As Form
    For Each f In Forms: Unload f: Next f
End Sub
