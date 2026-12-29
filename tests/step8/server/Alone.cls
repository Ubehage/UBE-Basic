VERSION 1.0 CLASS
BEGIN
  MultiUse = 0   'False
END
Attribute VB_Name = "Alone"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Instancing SingleUse: each object that others make has a program of its own.
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long

Public Property Get Process() As Long
    Process = GetCurrentProcessId()
End Property
