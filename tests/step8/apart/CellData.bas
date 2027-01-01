Attribute VB_Name = "CellData"
' The module variables that each thread of the host has for itself, or that all share.
Option Explicit
#If Linux Then
Private Declare Sub CopyBytes Lib "libc.so.6" Alias "memcpy" (ByVal D As LongPtr, ByVal S As LongPtr, ByVal N As LongPtr)
#Else
Private Declare Sub CopyBytes Lib "kernel32" Alias "RtlMoveMemory" (ByVal D As LongPtr, ByVal S As LongPtr, ByVal N As LongPtr)
#End If
Public gCount As Long, gMains As Long, gMainThread As Long, gText As String, gParts(1 To 2) As String
Public gKeeper As Keeper, gTell As LongLong

Sub Main()
    gMains = gMains + 1
    gMainThread = App.ThreadID
    gText = "main": gParts(2) = "two"
End Sub

Public Function Counted() As Long
    Static n As Long
    n = n + 1
    Counted = n
End Function

' The host's record of Longs at At: number K gets V.
Public Sub Tell(ByVal At As LongLong, ByVal K As Long, ByVal V As Long)
    If At <> 0 Then CopyBytes At + 4 * K, VarPtr(V), 4
End Sub

Public Function Told(ByVal At As LongLong, ByVal K As Long) As Long
    If At <> 0 Then CopyBytes VarPtr(Told), At + 4 * K, 4
End Function
