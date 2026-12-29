Attribute VB_Name = "Program"
' Declarations outside procedures joined by colons, as VB6 takes them (measured 2026-12-21): Const after Const, Dim
' after Dim, a scope word, a colon at the end, Option Base, a Type or Enum after a colon and a Dim after End Type or a
' Declare, and a comment after the colon. Before 0.0.290: "Nothing more was expected on this line."
Option Explicit
Const C = 1: Const D = C
Private Const E = 2: Public Z As Long: Dim Q As Long:
Option Base 1: Dim A(2) As Long
Dim X2 As Long: Type TT
  F As Long
End Type: Dim Y2 As Long
Dim X3: Enum EE
  EA = 4
End Enum
Private Declare Function GetTickCount Lib "kernel32" () As Long: Dim W As Long
Dim P As Long: Dim R As Long: Dim T As TT ' three in a row
Sub Main()
  Console.Show
  Z = 1: Q = 2: W = 3: T.F = 5
  Console.WriteLine C + D + E + Z + Q + W + T.F & " " & LBound(A) & " " & EA
End Sub
