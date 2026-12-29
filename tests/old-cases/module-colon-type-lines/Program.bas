Attribute VB_Name = "Program"
' Colons between a module's declarations that VB6 takes too (measured 2026-12-21): a Type on one line (Type TT: A As
' Long: End Type), members after a colon, a Dim after End Type and a colon, a colon alone on a line and one before a
' Dim. Before: "Nothing more was expected on this line", "Only members ... one on each line" or "Only a Sub or a
' Function can be written here".
Option Explicit
Type TT: A As Long: End Type: Dim X As TT
Type T2: B As Long
  C As Long: D As Long
End Type
:
: Dim Y As Long
Sub Main()
  Dim Z As T2
  Console.Show
  X.A = 3: Y = 4: Z.B = 1: Z.C = 2: Z.D = 5
  Console.WriteLine X.A & " " & Y & " " & (Z.B + Z.C + Z.D)
End Sub
