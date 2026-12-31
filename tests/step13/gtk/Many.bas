Attribute VB_Name = "Many"
' A form with every control of GTK is opened and closed 200 times; controls and menus of a control array come and go 1000 times. What the program holds of
' the system must not grow. Many.exe writes many.txt (expected-many.txt), and the numbers to manytime.txt; "show" stays open for a picture.
Option Explicit

#If Win32 Then
Private Declare Function GetGuiResources Lib "user32" (ByVal Process As LongPtr, ByVal Kind As Long) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetProcessHandleCount Lib "kernel32" (ByVal Process As LongPtr, N As Long) As Long
Private Declare Function GetProcessHeaps Lib "kernel32" (ByVal Count As Long, P As Any) As Long
Private Declare Function HeapSummary Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, P As Any) As Long
#Else
Private Declare Function malloc_trim Lib "libc.so.6" (ByVal Pad As LongPtr) As Long
Private Declare Function open_memstream Lib "libc.so.6" (P As LongPtr, N As LongPtr) As LongPtr
Private Declare Function malloc_info Lib "libc.so.6" (ByVal Options As Long, ByVal F As LongPtr) As Long
Private Declare Function fclose Lib "libc.so.6" (ByVal F As LongPtr) As Long
Private Declare Sub free Lib "libc.so.6" (ByVal P As LongPtr)
Private Declare Function strlen Lib "libc.so.6" (ByVal P As LongPtr) As LongPtr
Private Declare Function memcpy Lib "libc.so.6" (Into As Any, ByVal From As LongPtr, ByVal N As LongPtr) As LongPtr
#End If
' (GTK and the display driver keep 2 to 8 KB of each window that was shown: a window of GTK alone does it too)
Private Const FOR_WINDOW As Long = 10000
Private mFile As Integer, mTime As Integer

Private Sub Tell(ByVal Text As String)
    Print #mFile, Text
End Sub

Private Sub Pause(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
    Loop
End Sub

' Bytes that the program has in use; Handles: of the system (Windows: GDI, USER and all; Linux: open files).
Private Function InUse(ByRef Handles As Long, ByRef Others As Long, ByRef Third As Long) As LongLong
#If Win32 Then
    ' (what is given out of all the heaps: what they have of the system goes up and down by megabytes)
    Dim m(0 To 4) As LongLong, h(0 To 99) As LongPtr, i As Long
    For i = 0 To GetProcessHeaps(100, h(0)) - 1
        m(0) = 40
        If HeapSummary(h(i), 0, m(0)) <> 0 Then InUse = InUse + m(1)
    Next
    Handles = GetGuiResources(GetCurrentProcess(), 0)
    Others = GetGuiResources(GetCurrentProcess(), 1)
    GetProcessHandleCount GetCurrentProcess(), Third
#Else
    Dim f As LongPtr, p As LongPtr, n As LongPtr, b() As Byte, s As String, i As Long, d As String
    ' (what is in use: what the heaps have of the system, less what is free in them)
    malloc_trim 0
    f = open_memstream(p, n)
    malloc_info 0, f
    fclose f
    ReDim b(0 To n)
    memcpy b(0), p, n
    free p
    s = StrConv(b, vbUnicode)
    i = InStrRev(s, "<system type=""current"" size=""")
    InUse = CLngLng(Val(Mid$(s, i + 29)))
    i = InStrRev(s, "<total type=""mmap""")
    InUse = InUse + CLngLng(Val(Mid$(s, InStr(i, s, "size=") + 6)))
    i = InStrRev(s, "<total type=""rest""")
    InUse = InUse - CLngLng(Val(Mid$(s, InStr(i, s, "size=") + 6)))
    i = InStrRev(s, "<total type=""fast""")
    InUse = InUse - CLngLng(Val(Mid$(s, InStr(i, s, "size=") + 6)))
    d = Dir$("/proc/self/fd/*", vbDirectory Or vbHidden Or vbSystem)
    Do While d <> "": Handles = Handles + 1: d = Dir$(): Loop
#End If
End Function

Private Sub OpenAndClose(ByVal Times As Long)
    Dim i As Long
    For i = 1 To Times
        GMany.Show
        Pause 0.05
        GMany.Combo1.SetFocus
        GMany.Text1.SetFocus
        GMany.List2.Selected(3) = True
        DoEvents
        Unload GMany
        Set GMany = Nothing
        DoEvents
    Next
End Sub

Private Sub ComeAndGo(ByVal Times As Long)
    Dim i As Long, k As Long, c As Object
    For i = 1 To Times
        For k = 6 To 10
            Load GMany.Row(k)
            GMany.Row(k).Visible = True
            Load GMany.mnuRecent(k)
        Next
        Set c = GMany.Controls.Add("VB.GtkTextBox", "Extra")
        c.Visible = True
        Set c = Nothing
        If i Mod 10 = 0 Then DoEvents
        For k = 6 To 10
            Unload GMany.Row(k)
            Unload GMany.mnuRecent(k)
        Next
        GMany.Controls.Remove "Extra"
        If i Mod 10 = 0 Then DoEvents
    Next
End Sub

' What came since the time before, with so many bytes allowed for one round.
Private Sub Compare(ByVal What As String, ByVal First As Boolean, ByVal Rounds As Long, ByVal Allowed As Long)
    Static b As LongLong, h As Long, u As Long, t As Long
    Dim b2 As LongLong, h2 As Long, u2 As Long, t2 As Long, text As String
    Pause 0.5
    b2 = InUse(h2, u2, t2)
    Print #mTime, What & " " & b2 & " bytes, " & h2 & " " & u2 & " " & t2 & " handles"
    If Not First Then
        Print #mTime, "   " & (b2 - b) / Rounds & " bytes a round"
        If (b2 - b) / Rounds > Allowed Then text = " MEMORY GROWS"
        If h2 > h + 10 Or u2 > u + 10 Or t2 > t + 10 Then text = text & " HANDLES GROW"
        Tell What & IIf(text = "", " nothing grows", text)
    End If
    b = b2: h = h2: u = u2: t = t2
End Sub

Sub Main()
    If Command$ = "show" Then GMany.Show: Exit Sub
    mFile = FreeFile
    Open "many.txt" For Output As #mFile
    mTime = FreeFile
    Open "manytime.txt" For Output As #mTime
    OpenAndClose 20
    Compare "forms", True, 0, 0
    OpenAndClose 90
    Compare "forms (90)", False, 90, FOR_WINDOW
    OpenAndClose 90
    Compare "forms (90 more)", False, 90, FOR_WINDOW
    GMany.Show
    Pause 0.3
    ComeAndGo 200
    Compare "controls", True, 0, 0
    ComeAndGo 400
    Compare "controls (400)", False, 400, 100
    ComeAndGo 400
    Compare "controls (400 more)", False, 400, 100
    Tell GMany.Row.Count & " " & GMany.mnuRecent.Count & " " & GMany.Controls.Count & " " & (GMany.Ticks > 0)
    Unload GMany
    Tell "Forms " & Forms.Count
    Close #mFile
    Close #mTime
End Sub
