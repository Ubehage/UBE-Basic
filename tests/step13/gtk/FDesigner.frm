VERSION 5.00
Begin VB.Form FDesigner 
   AutoRedraw      =   -1  'True
   Caption         =   "What the designer shows of GTK"
   ClientHeight    =   9960
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14850
   LinkTopic       =   "FDesigner"
   ScaleHeight     =   664
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   990
   End
Attribute VB_Name = "FDesigner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Plays the IDE's designer: starts LiveSet, which was made with -live, asks it for controls of GTK, changes them, and asks for each picture a second time a second later:
' the first one has to be the last one. Writes designer.txt (expected-designer.txt); "show" stays open with the pictures.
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
    If Dir$("designer.txt") <> "" Then Kill "designer.txt"
    If Dir$("designertime.txt") <> "" Then Kill "designertime.txt"
    Work
    If Command$ <> "show" Then Unload Me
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
    Open "designer.txt" For Append As #n
    Print #n, Text
    Close #n
End Sub

Private Sub Work()
    Dim s As String, here As String, i As Long
    here = CurDir$()
    If Right$(here, 1) <> "\" And Right$(here, 1) <> "/" Then here = here & IIf(InStr(here, "/") > 0, "/", "\")
    Set mLink = New LiveLink
    s = mLink.Begin(here & "LiveSet" & IIf(InStr(here, "/") > 0, "", ".exe"), here)
    If s <> "" Then Say "WRONG " & s: Exit Sub
    NewOne "GtkCommandButton", 121, 33: Has "Caption", "Button": Ask1
    NewOne "GtkCheckBox", 121, 33: Has "Caption", "Check": Ask1
    NewOne "GtkTextBox", 121, 33: Has "Text", "Text": Ask1
    NewOne "GtkShape", 121, 60: Has "Shape", 3: Has "FillStyle", 0: Has "FillColor", 255&: Ask1
    NewOne "GtkPictureBox", 121, 60: Has "BackColor", &HFFFF&: Ask1
    NewOne "GtkForm", 300, 200: Has "Caption", "A form": Has "BorderStyle", 1: Has "BackColor", &HFFE0C0: Ask1
    NewOne "GtkTextBox", 121, 60: Has "MultiLine", True: Has "ScrollBars", 2: Has "Text", "one" & vbCrLf & "two": Has "Nonsense", 5: Ask1
    NewOne "GtkComboBox", 121, 33: Has "Style", 2: Ask1
    NewOne "GtkFrame", 121, 60: Has "Caption", "Frame": Ask1
    NewOne "GtkLabel", 121, 33: Has "Caption", "Label": Has "Alignment", 2: Ask1
    NewOne "GtkOptionButton", 121, 33: Has "Caption", "Option": Has "Value", True: Ask1
    NewOne "GtkHScrollBar", 121, 20: Ask1
    WaitFor 12
    Draw1
    For i = 1 To mCount: Say mWhat(i - 1) & ": " & mGot(i - 1): Next
    Spend 1
    Say "pictures that came by themselves since: " & mLooks - 12
    Change 1, "Caption", "Other"
    Change 1, "Enabled", False
    Change 1, "Enabled", True
    Change 1, "BackColor", 255&
    Change 1, "ForeColor", &HFF00&
    Change 2, "Value", 1
    Change 2, "Enabled", False
    Change 3, "Enabled", False
    Change 3, "BackColor", 255&
    Change 4, "FillColor", &HFF0000
    Change 5, "BackColor", &HFF00FF
    Change 6, "BackColor", &H80FF80
    Change 11, "Enabled", False
    Draw1
End Sub

Private Sub Spend(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds: mLink.Poll 20: DoEvents: Loop
End Sub

Private Sub Change(ByVal Id As Long, ByVal Name As String, ByVal Value As Variant)
    Dim n As Long, k As Long, a As StdPicture
    mLooks = 0
    Question "set", Id: mQ.WriteProperty "name", Name: mQ.WriteProperty "value", Value: mLink.Ask mQ
    Spend 1.2
    n = mLooks
    Set a = mPictures(Id - 1)
    mLooks = 0
    Question "set", Id: mQ.WriteProperty "name", "Tag": mQ.WriteProperty "value", "x": mLink.Ask mQ
    Spend 1.2
    Say mWhat(Id - 1) & "." & Name & ": " & n & " picture(s); a second later, asked again with nothing changed: " & IIf(mLooks = 0, "the same picture", "ANOTHER picture came")
    If mLooks > 0 Then Set mPictures(mCount) = a: mWhat(mCount) = "xxx" & "first": mNote(mCount) = Name: mCount = mCount + 1: Set mPictures(mCount) = mPictures(Id - 1): mWhat(mCount) = "xxx" & "later": mNote(mCount) = Name: mCount = mCount + 1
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
        If A.ReadProperty("refused", "") <> "" Then s = s & "refused " & A.ReadProperty("refused") & ", "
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
