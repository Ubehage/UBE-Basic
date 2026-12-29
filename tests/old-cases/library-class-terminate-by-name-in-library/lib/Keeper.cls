VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Keeper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'A test library's class whose Public Class_Terminate has an error of its own and reads it (KeeperSeen). Called by name it
'is a library procedure as any other, and keeps its caller's Err; run as the object ends, @ube.obj.terminate keeps it.
Option Explicit

'Raises error N.
Private Function Fails(ByVal N As Long) As Long
  Err.Raise N
End Function

'Gets error 9 from Fails and notes it.
Public Sub Class_Terminate()
  On Error Resume Next
  Call Fails(9)
  KeeperSeen = Err.Number
End Sub
