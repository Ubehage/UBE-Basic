VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LastErrorObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What LastError gives (vb6-lang/14-interaction-info-errors.md "LastError"): the last error raised on the thread that asks. Err.Clear
' and the like do not change it, and nothing in a program can. Like ErrObject it keeps nothing itself.
Option Explicit

Public Property Get Number() As Long
Attribute Number.VB_UserMemId = 0
    Number = LastErrorNumber()
End Property

Public Property Get Source() As String
    Source = LastErrorSource()
End Property

Public Property Get Description() As String
    Description = LastErrorDescription()
End Property
