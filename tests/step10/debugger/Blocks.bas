Attribute VB_Name = "Blocks"
' A program with variables that each thread has for itself, changed while two threads use them: blocks.txt.
Option Explicit

Private PerThread mSum As Long
Private PerThread mName As String, mPair(1 To 2) As Long
Private PerThread mLast As LongLong
Public Gate As Long

Sub Main()
    Dim t As Thread, k As Long
    mName = "main"
    mLast = 1000
    Set t = CallNew Lane(): Do Until Gate = 2: DoEvents: Loop
    For k = 1 To 6
        Count k
        Debug.Print mName; k; mSum; mPair(1); mLast
    Next
    Gate = 1
    t.Wait
    Debug.Print mName; mSum; mPair(1); mLast
End Sub

Private Sub Lane()
    mName = "lane"
    Count 100: Gate = 2
    Do Until Gate = 1
        DoEvents
    Loop
    Count 200
    Debug.Print mName; mSum; mPair(1); mLast
End Sub

Private Sub Count(ByVal N As Long)
    mSum = mSum + N
    mPair(1) = N
    mLast = mLast + 1
End Sub
