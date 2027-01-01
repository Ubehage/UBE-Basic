Attribute VB_Name = "Seen"
' Is GTK there? What the IDE asks (std-lib/GtkSeen.bas), in a program without GtkControls: Seen [folder of the project]. It loads nothing and opens nothing.
Option Explicit

Sub Main()
    Dim folder As String, gone As String, first As Double
    Console.Show
    folder = Trim$(Command$)
    If folder = "" Then folder = CurDir$()
    first = Timer
    gone = [@GtkMissing](folder)
    first = Timer - first
    Debug.Assert first >= 0
    If gone = "" Then Console.WriteLine "GTK is there" Else Console.WriteLine "missing: " & gone
    If first > 0.2 Then Console.WriteLine "it took " & Format$(first, "0.00") & " s"
End Sub
