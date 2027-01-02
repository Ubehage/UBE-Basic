Attribute VB_Name = "FirstMain"
Option Explicit
' Six threads make their first object of an ActiveX EXE at the same moment: COM and the descriptions of the classes must be ready for
' each of them. The project has no Reference= to UbeFar.exe, which must be registered: with one, each thread tells COM of itself and hides the fault.
' Only the first use in a program can show a fault, so the program starts itself again for every round.

Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal h As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal Access As Long, ByVal Inherit As Long, ByVal Id As Long) As LongPtr
Private Declare Function CloseHandle Lib "kernel32" (ByVal h As LongPtr) As Long
Private Const ROUNDS As Long = 40
Private Const THREADS As Long = 6
Private Here As Long, Good As Long

Sub Main()
    Dim i As Long, h As LongPtr, f As Integer, s As String, bad As Long, path As String
    path = App.Path & "\first.txt"
    If Command$ <> "" Then OneRound path: Exit Sub
    Console.Show
    For i = 1 To ROUNDS
        If Dir$(path) <> "" Then Kill path
        h = OpenProcess(&H100000, 0, Shell("""" & App.Path & "\" & App.EXEName & ".exe"" round", vbHide))
        If WaitForSingleObject(h, 30000) <> 0 Then Console.WriteLine "WRONG round " & i & " does not end"
        CloseHandle h
        s = "nothing"
        If Dir$(path) <> "" Then
            f = FreeFile
            Open path For Input As #f
            If Not EOF(f) Then Line Input #f, s
            Close #f
        End If
        If s <> CStr(THREADS) Then bad = bad + 1: Console.WriteLine "WRONG round " & i & ": " & s
    Next
    If Dir$(path) <> "" Then Kill path
    Console.WriteLine ROUNDS & " checks, " & bad & " wrong"
End Sub

Private Sub OneRound(ByVal Path As String)
    Dim t(1 To THREADS) As Thread, i As Long, f As Integer
    For i = 1 To THREADS
        Set t(i) = CallNew FirstUse(i)
    Next
    For i = 1 To THREADS
        t(i).Wait
    Next
    f = FreeFile
    Open Path For Output As #f
    Print #f, CStr(Good)
    Close #f
End Sub

Private Sub FirstUse(ByVal No As Long)
    Dim o As Object
    AtomicAdd Here, 1
    Do While AtomicAdd(Here, 0) < THREADS
    Loop
    On Error GoTo Failed
    Set o = CreateObject("UbeFar.Life")
    If Not o Is Nothing Then AtomicAdd Good, 1
Failed:
End Sub
