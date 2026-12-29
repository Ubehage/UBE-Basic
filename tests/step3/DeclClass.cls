VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DeclClass"
Option Explicit
' A Declare in a class module must be Private (as VB6).
Public Declare Function GetTickCount Lib "kernel32" () As Long
