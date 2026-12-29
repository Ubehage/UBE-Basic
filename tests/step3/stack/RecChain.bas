Attribute VB_Name = "RecChain"
Option Explicit
' Types in Variants, each held by the one before, copied and freed when the stack is nearly used up.
Public Type Link
    N As Long
    V As Variant
End Type
Private Made As Variant, Copies As Long, Failed As Long, Freed As Long, Deepest As Long

Private Function Chain(ByVal Count As Long) As Variant
    Dim i As Long, k As Link, v As Variant
    For i = 1 To Count
        k.N = i
        k.V = v
        v = k
    Next
    Chain = v
End Function

' On the way back from the end of the stack: a copy, and the end of the one that was made before.
Private Sub Dive(ByVal Depth As Long, ByRef Given As Variant)
    Dim c As Variant, pad As String
    pad = "x" & Depth
    On Error GoTo Full
    Dive Depth + 1, Given
    If Copies + Failed < 40 Then
        On Error GoTo NoCopy
        c = Given
        Copies = Copies + 1
    End If
    Exit Sub
Full:
    If Err.Number <> 28 Then Console.WriteLine "wrong error " & Err.Number
    Deepest = Depth
    Made = Empty
    Freed = Freed + 1
    Exit Sub
NoCopy:
    If Err.Number <> 28 Then Console.WriteLine "wrong error " & Err.Number
    Failed = Failed + 1
End Sub

Sub Main()
    Dim v As Variant, i As Long
    Console.Show
    v = Chain(4000)
    Console.WriteLine "made " & v.N & " " & v.V.V.N
    For i = 1 To 20
        Made = v
        Copies = 0: Failed = 0
        Dive 1, v
        Console.WriteLine i & ": freed " & Freed & ", copies that fail: " & (Failed > 0) & ", deep: " & (Deepest > 1000)
    Next
    v = Empty
    Console.WriteLine "end"
End Sub
