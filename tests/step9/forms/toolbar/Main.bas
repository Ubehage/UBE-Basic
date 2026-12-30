Attribute VB_Name = "Main"
Option Explicit
' Which windows have a button in the taskbar: two tool windows (BorderStyle 4 and 5) and a plain one with ShowInTaskbar, one tool window without.

Sub Main()
    Fixed.Show: Sizable.Show: Unlisted.Show: Plain.Show
End Sub
