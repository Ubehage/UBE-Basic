Attribute VB_Name = "PrintThreads"
' Printer used by several threads, in a program without a form (compiler/DESIGN.md "Forms and threads"): a document belongs to one thread, from its first
' output to EndDoc or KillDoc or the end of the thread; the others wait. Only in a virtual machine: it prints. Linux: also without an X server.
Option Explicit

Private mDone As Long
Private mInside As Long
Private mMixed As Long
Private mGate As New Collection

Private Sub Say(ByVal Text As String)
    SyncLock mGate
        Open "PrintThreads.txt" For Append As #1
        Print #1, Text
        Close #1
        Debug.Print Text
    End SyncLock
End Sub

' Two documents of two pages: rows of this thread's letter, without any lock. The last one is ended by the end of the thread where Number is even.
Public Sub Two(ByVal Number As Long)
    Dim i As Long, k As Long, p As Long
    On Error GoTo Failed
    For k = 1 To 2
        Printer.Print "Document " & Number & "." & k
        If AtomicAdd(mInside, 1) <> 1 Then AtomicAdd mMixed, 1
        For p = 1 To 2
            If Printer.Page <> p Then AtomicAdd mMixed, 1
            For i = 0 To 59
                Printer.CurrentX = 500 + (i Mod 20) * 400: Printer.CurrentY = 1000 + (i \ 20) * 400
                Printer.ForeColor = QBColor(1 + Number Mod 6)
                Printer.Print Chr$(64 + Number);
                If AtomicAdd(mInside, 0) <> 1 Then AtomicAdd mMixed, 1
            Next
            If p = 1 Then Printer.NewPage
        Next
        AtomicAdd mDone, 1
        AtomicAdd mInside, -1
        If k = 1 Or Number Mod 2 = 1 Then Printer.EndDoc
    Next
    Exit Sub
Failed:
    Say "thread " & Number & ": error " & Err.Number & " " & Err.Description
End Sub

Public Sub Whole()
    On Error GoTo Failed
    Say "printers " & (Printers.Count > 0) & ", page " & Printer.Page
    Printer.FontName = "Arial": Printer.FontSize = 20
    Printer.Print "Page of a thread"
    Exit Sub
Failed:
    Say "whole: error " & Err.Number & " " & Err.Description
End Sub

Public Sub Killed()
    Printer.Print "Nobody sees this"
    Printer.KillDoc
End Sub

Sub Main()
    Dim t(1 To 6) As Thread, i As Long, w As Thread, x As Double
    Open "PrintThreads.txt" For Output As #1
    Close #1
    ' Main computes: the printer is not held up by that, and the document is ended with the thread
    Set w = CallNew Whole
    x = Timer
    Do While w.Running
        If Timer - x > 20 Then Say "it waited for Main": Exit Do
    Loop
    w.Wait
    On Error GoTo Failed
    Say "after the thread page " & Printer.Page
    Printer.FontSize = 12
    For i = 1 To 6: Set t(i) = CallNew Two(i): Next
    Set w = CallNew Killed
    For i = 1 To 6: t(i).Wait: Next
    w.Wait
    Say "documents " & mDone & ", mixed " & mMixed
    ' one of Main's, for which a thread waits
    Printer.Print "Main's"
    Set t(1) = CallNew Two(1)
    If t(1).Wait(500) Then Say "it did not wait for Main's document"
    Printer.EndDoc
    t(1).Wait
    Say "documents " & mDone & ", mixed " & mMixed
    Say "done"
    Exit Sub
Failed:
    Say "Main: error " & Err.Number & " " & Err.Description
    Resume Next
End Sub
