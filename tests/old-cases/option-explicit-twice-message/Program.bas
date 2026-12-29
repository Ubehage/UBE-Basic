Attribute VB_Name = "Program"
' Option Explicit twice in a module, here after a colon (VB6, measured 2026-12-21: Duplicate Option statement).
' Before 0.0.290: "Nothing more was expected on this line" (the colon); on a line of its own the second was taken.
Option Explicit
Dim X As Long: Option Explicit
Sub Main()
End Sub
