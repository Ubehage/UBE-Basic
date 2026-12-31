VERSION 5.00
Begin VB.Form FLooks 
   AutoRedraw      =   -1  'True
   Caption         =   "What the designer shows of GTK"
   ClientHeight    =   9960
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14850
   LinkTopic       =   "FLooks"
   ScaleHeight     =   664
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   990
   Begin VB.TextBox Keys 
      Height          =   300
      Left            =   9000
      TabIndex        =   0
      Top             =   9360
      Width           =   3000
   End
End
Attribute VB_Name = "FLooks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Plays the IDE's designer: starts Live.exe, a program of the set that was made with -live, asks it for a control of every class (std-lib/gtk-lib/GtkSpot.cls),
' and shows the pictures that come. It has nothing of GTK itself. Writes looks.txt, and how long it took into lookstime.txt.
' "Looks missing": only what comes first, for a folder without GTK. "Looks end": closes itself.
Option Explicit
Private WithEvents mLink As LiveLink
Private mWhat(0 To 40) As String, mNote(0 To 40) As String, mWide(0 To 40) As Long, mHigh(0 To 40) As Long, mGot(0 To 40) As String
Private mCount As Long, mAnswers As Long, mGone As Boolean, mTimes As String, mLooks As Long, mPictures(0 To 40) As StdPicture
Private mQ As PropertyBag, mNames As String

Private Sub Form_Activate()
    Static went As Boolean
    If went Then Exit Sub
    went = True
    On Error GoTo bad
    If Dir$("looks.txt") <> "" Then Kill "looks.txt"
    If Dir$("lookstime.txt") <> "" Then Kill "lookstime.txt"
    Work
    If InStr(Command$, "end") + InStr(Command$, "missing") > 0 Then Unload Me
    Exit Sub
bad:
    Say "WRONG error " & Err.Number & " " & Err.Description
    Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not mLink Is Nothing Then mLink.Finish
End Sub

Private Sub Say(ByVal Text As String)
    Dim n As Integer
    n = FreeFile
    Open "looks.txt" For Append As #n
    Print #n, Text
    Close #n
End Sub

Private Sub Work()
    Dim s As String, t As Double, k As Long, icon As StdPicture, f As StdFont, n As Integer, b() As Byte, here As String
    here = CurDir$()
    If Right$(here, 1) <> "\" And Right$(here, 1) <> "/" Then here = here & IIf(InStr(here, "/") > 0, "/", "\")
    Set mLink = New LiveLink
    s = mLink.Begin(here & "Live" & IIf(InStr(here, "/") > 0, "", ".exe"), here)
    If s <> "" Then Say "WRONG " & s: Exit Sub
    t = Timer
    NewOne "GtkCommandButton", 121, 33: Has "Caption", "&Button": Ask1
    WaitFor 1
    mTimes = "the first picture: " & Took(t)
    If InStr(Command$, "missing") > 0 Then Say mGot(0): Exit Sub
    Set icon = LoadPicture("picture.ico")
    Set f = New StdFont: f.Name = "Arial": f.Size = 14: f.Bold = True
    t = Timer
    NewOne "GtkCommandButton", 121, 60, "Style 1, Picture": Has "Caption", "Face": Has "Style", 1: Has "Picture", icon: Ask1
    NewOne "GtkCommandButton", 121, 33, "Enabled False": Has "Caption", "Off": Has "Enabled", 0: Ask1
    NewOne "GtkLabel", 151, 60, "WordWrap, BackColor, Font": Has "BackColor", &HC0FFFF: Has "Caption", "Some words in it": Has "Font", f: Has "WordWrap", -1: Ask1
    NewOne "GtkLabel", 151, 24, "BackStyle 0 on a blue form", &HFFC0A0: Has "BackStyle", 0: Has "Caption", "One sees the form": Ask1
    NewOne "GtkTextBox", 151, 34: Has "Text", "Text " & ChrW$(9786) & " " & ChrW$(229): Ask1
    NewOne "GtkTextBox", 151, 80, "MultiLine, ScrollBars 3": Has "MultiLine", -1: Has "ScrollBars", 3: Has "Text", "One" & vbCrLf & "Two" & vbCrLf & "Three" & vbCrLf & "Four" & vbCrLf & "Five": Ask1
    NewOne "GtkCheckBox", 121, 24: Has "Caption", "Chec&k": Has "Value", 1: Ask1
    NewOne "GtkOptionButton", 121, 24: Has "Caption", "Option": Has "Value", -1: Ask1
    NewOne "GtkFrame", 151, 81: Has "Caption", "Frame": Ask1
    NewOne "GtkListBox", 121, 90, "Sorted": Has "Sorted", -1: Has "List", ItemsOf("pear", "apple", "fig"): Has "ItemData", ItemsOf("3", "1", "2"): Ask1
    NewOne "GtkListBox", 121, 90, "Style 1": Has "Style", 1: Has "List", ItemsOf("one", "two", "three"): Ask1
    NewOne "GtkComboBox", 121, 21: Has "Text", "Combo": Has "List", ItemsOf("a", "b"): Ask1
    NewOne "GtkComboBox", 121, 100, "Style 1": Has "Style", 1: Has "Text", "Simple": Has "List", ItemsOf("a", "b"): Ask1
    NewOne "GtkComboBox", 121, 21, "Style 2": Has "Style", 2: Has "List", ItemsOf("a", "b"): Ask1
    NewOne "GtkHScrollBar", 121, 17: Has "Max", 100: Has "LargeChange", 30: Has "Value", 40: Ask1
    NewOne "GtkVScrollBar", 17, 90: Has "Max", 100: Has "LargeChange", 30: Has "Value", 40: Ask1
    NewOne "GtkPictureBox", 121, 70, "Picture, BackColor": Has "BackColor", &H80FF80: Has "Picture", icon: Has "Align", 1: Ask1
    NewOne "GtkPictureBox", 121, 40, "BorderStyle 0": Has "BorderStyle", 0: Has "BackColor", &HFFFF80: Ask1
    NewOne "GtkImage", 80, 80, "Stretch": Has "Stretch", -1: Has "Picture", icon: Ask1
    NewOne "GtkImage", 80, 80, "as large as its picture": Has "Picture", icon: Ask1
    NewOne "GtkShape", 121, 70, "Shape 4, FillStyle 0": Has "Shape", 4: Has "FillStyle", 0: Has "FillColor", &H4040FF: Has "BorderWidth", 3: Ask1
    NewOne "GtkDriveListBox", 151, 21: Ask1
    NewOne "GtkDirListBox", 151, 90: Ask1
    NewOne "GtkFileListBox", 151, 90: Has "Pattern", "*.ico": Has "MultiSelect", 1: Ask1
    NewOne "GtkForm", 171, 90, "BackColor, Picture": Has "BackColor", &HE0C0FF: Has "Picture", icon: Has "BorderStyle", 1: Has "StartUpPosition", 3: Ask1
    NewOne "GtkForm", 171, 60, "the theme's color": Has "Caption", "Form": Ask1
    NewOne "GtkCommandButton", 0, 0, "a new one": mQ.WriteProperty "fresh", True: Has "Caption", "Command1": Ask1
    NewOne "GtkPictureBox", 700, 500, "a large one": Has "BackColor", &HFF: Ask1
    NewOne "GtkTimer", 28, 28: Has "Interval", 10: Ask1
    NewOne "GtkLine", 28, 28: Ask1
    NewOne "GtkCheckBox", 121, 24, "Value 7": Has "Value", 7: Ask1
    NewOne "GtkGauge", 28, 28: Ask1
    WaitFor mCount
    mTimes = mTimes & vbCrLf & mCount - 1 & " more: " & Took(t)
    For k = 0 To mCount - 1: Say mWhat(k) & IIf(mNote(k) = "", "", " (" & mNote(k) & ")") & ": " & mGot(k): Next
    Draw1
    ' other questions about controls that are there
    t = Timer: Question "size", 1: mQ.WriteProperty "w", 160&: mQ.WriteProperty "h", 40&: mWide(0) = 160: mHigh(0) = 40: mLink.Ask mQ: WaitFor mAnswers + 1
    mTimes = mTimes & vbCrLf & "another size: " & Took(t)
    Say "size: " & mGot(0)
    t = Timer
    For k = 1 To 30: Question "size", 1: mQ.WriteProperty "w", 160 + k: mQ.WriteProperty "h", 40&: mLink.Ask mQ: Next
    mWide(0) = 190: mLooks = 0
    n = mAnswers
    Do While mPictures(0).Width < ScaleX(190, 3, 8) - 20 And Timer - t < 5: mLink.Poll 20: DoEvents: Loop
    mTimes = mTimes & vbCrLf & "30 sizes at once: " & Took(t) & ", " & mLooks & " pictures"
    Say "30 sizes: " & mGot(0)
    Question "size", 11: mQ.WriteProperty "w", 121&: mQ.WriteProperty "h", 111&: mWide(10) = 121: mHigh(10) = 111: mLink.Ask mQ: WaitFor mAnswers + 1
    Say "a list as high as its rows: " & mGot(10)
    Question "name", 1: mQ.WriteProperty "name", "Other": mLink.Ask mQ: WaitFor mAnswers + 1
    Say "name: " & mGot(0)
    Question "set", 1: mQ.WriteProperty "name", "Caption": mQ.WriteProperty "value", "Set": mLink.Ask mQ: WaitFor mAnswers + 1
    Say "set: " & mGot(0)
    Question "watch", 2: mQ.WriteProperty "watched", "Caption|Style|Nothing": mLink.Ask mQ: WaitFor mAnswers + 1
    Say "watch: " & mGot(1)
    Question "around", 5: mQ.WriteProperty "back", &HA0FFA0: mGot(4) = "nothing came": mLink.Ask mQ, False
    t = Timer: Do While mGot(4) = "nothing came" And Timer - t < 5: mLink.Poll 20: DoEvents: Loop
    Say "around: " & mGot(4)
    Question "drop", 3: mLink.Ask mQ, False
    Question "pages", 1: mQ.WriteProperty "x1", 0&: mQ.WriteProperty "y1", 0&: mQ.WriteProperty "x2", 9&: mQ.WriteProperty "y2", 9&: mLink.Ask mQ: WaitFor mAnswers + 1
    Say "pages: " & mGot(0)
    ' nothing happens by itself, and the window of the other program takes neither the place nor the keys of this one
    mLooks = 0
    t = Timer: Do While Timer - t < 1.5: mLink.Poll 20: DoEvents: Loop
    Say "pictures that nobody asked for: " & mLooks
    Keys.SetFocus
    SendKeys "keys come here", True
    t = Timer: Do While Timer - t < 0.5: DoEvents: Loop
    Say "text box: " & Keys.Text
    Say IIf(mLink.Runs, "it still runs", "WRONG it has ended")
    Draw1
    n = FreeFile
    Open "lookstime.txt" For Output As #n
    Print #n, mTimes
    Close #n
    Say "end"
End Sub

Private Function Took(ByVal Since As Double) As String
    Took = Format$((Timer - Since) * 1000, "0") & " ms"
End Function

Private Sub Question(ByVal What As String, ByVal Id As Long)
    Set mQ = New PropertyBag
    mQ.WriteProperty "do", What
    mQ.WriteProperty "id", Id
End Sub

Private Sub NewOne(ByVal Class As String, ByVal Wide As Long, ByVal High As Long, Optional ByVal Note As String, Optional ByVal Back As Long = &H8000000F)
    mWhat(mCount) = Class: mNote(mCount) = Note: mWide(mCount) = Wide: mHigh(mCount) = High
    mCount = mCount + 1
    Question "new", mCount
    mQ.WriteProperty "class", "VB." & Class
    mQ.WriteProperty "name", Mid$(Class, 4) & "1"
    mQ.WriteProperty "w", Wide
    mQ.WriteProperty "h", High
    mQ.WriteProperty "back", Back
    mNames = ""
End Sub

Private Sub Has(ByVal Name As String, ByVal Value As Variant)
    mQ.WriteProperty "v:" & Name, Value
    mNames = mNames & IIf(mNames = "", "", "|") & Name
End Sub

Private Sub Ask1()
    mQ.WriteProperty "names", mNames
    mLink.Ask mQ
End Sub

' As a .frx has them: how many, 0, and each with its length.
Private Function ItemsOf(ParamArray Items() As Variant) As Byte()
    Dim b() As Byte, n As Long, i As Long, k As Long
    ReDim b(0 To 200)
    b(0) = UBound(Items) + 1
    n = 4
    For i = 0 To UBound(Items)
        b(n) = Len(Items(i)): n = n + 2
        For k = 1 To Len(Items(i)): b(n) = Asc(Mid$(Items(i), k, 1)): n = n + 1: Next
    Next
    ReDim Preserve b(0 To n - 1)
    ItemsOf = b
End Function

Private Sub WaitFor(ByVal Answers As Long)
    Dim t As Double
    t = Timer
    Do While mAnswers < Answers And Not mGone
        mLink.Poll 20
        DoEvents
        If Timer - t > 25 Then Say "WRONG no answer: " & mAnswers & " of " & Answers: Exit Do
    Loop
End Sub

Private Sub mLink_Answered(ByVal A As PropertyBag, ByVal Look As StdPicture)
    Dim k As Long, s As String, w As Long, h As Long, v As Variant
    k = A.ReadProperty("id", 0) - 1
    If A.ReadProperty("do") <> "look" Then mAnswers = mAnswers + 1
    If k < 0 Then Say "WRONG last words: " & A.ReadProperty("text", ""): Exit Sub
    If A.ReadProperty("error", 0) <> 0 Then
        s = "error " & A.ReadProperty("error") & " " & Replace(A.ReadProperty("text"), vbLf, " / ")
    Else
        w = A.ReadProperty("w", 0): h = A.ReadProperty("h", 0)
        If w > 0 Then
            s = IIf(w = mWide(k), "", "its own width, ") & IIf(h = mHigh(k), "", "its own height, ")
            mWide(k) = w: mHigh(k) = h
        End If
        If Look Is Nothing Then
            s = s & "no picture"
        Else
            mLooks = mLooks + 1
            Set mPictures(k) = Look
            s = s & IIf(CLng(ScaleX(Look.Width, 8, 3)) = mWide(k) And CLng(ScaleY(Look.Height, 8, 3)) = mHigh(k), "picture", "WRONG picture of another size " & CLng(ScaleX(Look.Width, 8, 3)) & " x " & CLng(ScaleY(Look.Height, 8, 3)))
        End If
        For Each v In Array("Caption", "Style", "Nothing")
            If Not IsEmpty(A.ReadProperty("p:" & v, Empty)) Then s = s & ", " & v & "=" & A.ReadProperty("p:" & v)
        Next
    End If
    mGot(k) = s
End Sub

Private Sub mLink_Gone(ByVal Code As Long)
    mGone = True
    Say "WRONG the program has ended: " & Code
End Sub

Private Sub Draw1()
    Dim k As Long, x As Long, y As Long, w As Long, h As Long
    Cls
    Font.Size = 8
    For k = 0 To mCount - 1
        x = 8 + (k Mod 5) * 196: y = 2 + (k \ 5) * 94
        If k < 40 Then
            CurrentX = x: CurrentY = y
            Print Mid$(mWhat(k), 4) & " " & Left$(mNote(k), 22)
            If Not mPictures(k) Is Nothing Then
                w = ScaleX(mPictures(k).Width, 8, 3): h = ScaleY(mPictures(k).Height, 8, 3)
                If h > 78 Then w = w * 78 / h: h = 78
                PaintPicture mPictures(k), x, y + 14, w, h
            End If
        End If
    Next
    DoEvents
End Sub
