VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WinKind"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class of windows (RegisterClassEx).
Option Explicit

Public Name As String
Public Proc As LongLong
Public Style As Long
Public Pointer As LongLong
Public Brush As LongLong
Public Icon As LongLong
