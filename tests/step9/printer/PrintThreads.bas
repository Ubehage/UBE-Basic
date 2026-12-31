Attribute VB_Name = "PrintThreads"
' Printer used by several threads, in a program without a form (compiler/DESIGN.md "Forms and threads"). Only in a virtual machine: it prints two pages. Linux: also
' without an X server.
Option Explicit

Private mDone As Long
Private mGate As New Collection

Private Sub Say(ByVal Text As String)
    SyncLock mGate
        Open "PrintThreads.txt" For Append As #1
        Print #1, Text
        Close #1
        Debug.Print Text
    End SyncLock
End Sub

' A line of 40 pieces in a place and a color of its own, a piece at a time. (Without the lock a letter may land where another thread's box ended.)
Public Sub Row(ByVal Number As Long)
    Dim i As Long
    On Error GoTo Failed
    For i = 0 To 39
        SyncLock Printer
            Printer.CurrentX = 500 + i * 220: Printer.CurrentY = 500 + Number * 400
            Printer.ForeColor = QBColor(1 + Number Mod 6)
            Printer.Print Chr$(65 + Number);
            Printer.Line (500 + i * 220, 760 + Number * 400)-Step(150, 60), QBColor(1 + Number Mod 6), BF
        End SyncLock
    Next
    SyncLock mGate
        mDone = mDone + 1
    End SyncLock
    Exit Sub
Failed:
    Say "row " & Number & ": error " & Err.Number & " " & Err.Description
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

Sub Main()
    Dim t(1 To 20) As Thread, i As Long, w As Thread, x As Double
    Open "PrintThreads.txt" For Output As #1
    Close #1
    ' Main computes: the printer is not held up by that
    Set w = CallNew Whole
    x = Timer
    Do While w.Running
        If Timer - x > 20 Then Say "it waited for Main": Exit Do
    Loop
    w.Wait
    On Error GoTo Failed
    Printer.NewPage
    Printer.FontSize = 12
    For i = 1 To 20: Set t(i) = CallNew Row(i): Next
    For i = 1 To 20: t(i).Wait: Next
    Say "page " & Printer.Page & ", rows " & mDone
    Printer.EndDoc
    Say "done"
    Exit Sub
Failed:
    Say "Main: error " & Err.Number & " " & Err.Description
    Resume Next
End Sub
