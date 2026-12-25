Attribute VB_Name = "Keep"
'A test library with a class (Keeper.cls) whose Public Class_Terminate a procedure here calls by name, written after the
'class (0.0.302).
Option Explicit

'What Keeper's Class_Terminate read: its own error's number.
Public KeeperSeen As Long

'Calls K's Class_Terminate by name.
Public Sub KeepEndKeeper(ByVal K As Keeper)
  K.Class_Terminate
End Sub
