VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Keeper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public At As LongLong

' A module variable holds it: this runs when the thread ends. 0 the thread, 1 how often, 2 and 3 what the module variables are then.
Private Sub Class_Terminate()
    Tell At, 0, App.ThreadID
    Tell At, 1, Told(At, 1) + 1
    Tell At, 2, gCount
    Tell At, 3, Len(gText & gParts(2))
End Sub
