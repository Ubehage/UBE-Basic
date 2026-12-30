VERSION 5.00
Begin VB.Form CompareBox
   Caption         =   "Compare with the Library"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   435
   ClientWidth     =   13500
   KeyPreview      =   -1  'True
   MaxButton       =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   13500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label1
      Caption         =   "&Procedure:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   225
      Width           =   1080
   End
   Begin VB.ComboBox Names
      Height          =   315
      Left            =   1290
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   180
      Width           =   4800
   End
   Begin VB.Label State1
      Height          =   240
      Left            =   6300
      TabIndex        =   2
      Top             =   225
      UseMnemonic     =   0   'False
      Width           =   7000
   End
   Begin VB.Label Side
      Height          =   240
      Index           =   0
      Left            =   180
      TabIndex        =   3
      Top             =   660
      UseMnemonic     =   0   'False
      Width           =   6000
   End
   Begin VB.Label Side
      Height          =   240
      Index           =   1
      Left            =   6840
      TabIndex        =   4
      Top             =   660
      UseMnemonic     =   0   'False
      Width           =   6000
   End
   Begin UBEIde.CodeBox Text1
      Height          =   5400
      Index           =   0
      Left            =   180
      TabIndex        =   5
      Top             =   960
      Width           =   6480
   End
   Begin UBEIde.CodeBox Text1
      Height          =   5400
      Index           =   1
      Left            =   6840
      TabIndex        =   6
      Top             =   960
      Width           =   6480
   End
   Begin VB.CommandButton UseTheirs
      Caption         =   "&Use the Library's Again"
      Height          =   390
      Left            =   180
      TabIndex        =   7
      Top             =   6600
      Width           =   2700
   End
   Begin VB.CommandButton KeepOwn
      Caption         =   "&Keep My Copy"
      Height          =   390
      Left            =   3000
      TabIndex        =   8
      Top             =   6600
      Width           =   1980
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Close"
      Default         =   -1  'True
      Height          =   390
      Left            =   11940
      TabIndex        =   9
      Top             =   6600
      Width           =   1380
   End
   Begin VB.Timer Together
      Interval        =   40
      Left            =   7800
      Top             =   6600
   End
End
Attribute VB_Name = "CompareBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The project's copies of procedures of the library beside the library's own (ide/DESIGN.md "Changing the library").
Option Explicit

Private mProject As ProjectDoc
Private mDocs() As ModuleDoc, mKind() As String, mName() As String, mState() As String, mCount As Long
Private mTop(0 To 1) As Long
Private mFills As Boolean

' Doc, Name: what is shown first, Nothing and "" for the first one that is newer in the library. False: the project has no changed copies.
Public Function Look(ByVal Project As ProjectDoc, ByVal Doc As ModuleDoc, ByVal Name As String) As Boolean
    Dim k As Long, first As Long
    Set mProject = Project
    Gather
    If mCount = 0 Then Unload Me: Exit Function
    Look = True
    Dress Me
    For k = 0 To 1
        Text1(k).UseFont OptFace, OptPoints
        Text1(k).TabSize = OptTab
        Text1(k).ReadOnly = True
        Text1(k).Looks
    Next
    first = -1
    For k = mCount - 1 To 0 Step -1
        If Doc Is Nothing Then
            If InStr(mState(k), "newer") > 0 Then first = k
        ElseIf mDocs(k) Is Doc Then
            If first < 0 Or LCase$(mName(k)) = LCase$(Name) Then first = k
        End If
    Next
    FillNames IIf(first < 0, 0, first)
    Show vbModal, MainWindow
End Function

Private Sub Gather()
    Dim d As ModuleDoc, t As String, w() As String, v() As String, k As Long
    mCount = 0
    ReDim mDocs(0 To 15): ReDim mKind(0 To 15): ReDim mName(0 To 15): ReDim mState(0 To 15)
    For Each d In mProject.Docs
        If d.CopyOf <> "" Then
            If d.OpenText() = "" Then
                t = OriginalText(d)
                If t <> "" Then
                    w = Split(CompareCopy(t, d.FileText()), vbLf)
                    For k = 0 To UBound(w)
                        v = Split(w(k) & "        ", " ")
                        If v(0) = "changed" Then
                            If mCount > UBound(mDocs) Then ReDim Preserve mDocs(0 To 2 * mCount): ReDim Preserve mKind(0 To 2 * mCount): ReDim Preserve mName(0 To 2 * mCount): ReDim Preserve mState(0 To 2 * mCount)
                            Set mDocs(mCount) = d
                            mKind(mCount) = v(1): mName(mCount) = v(2): mState(mCount) = w(k)
                            mCount = mCount + 1
                        End If
                    Next
                End If
            End If
        End If
    Next
End Sub

Private Sub FillNames(ByVal Chosen As Long)
    Dim k As Long
    mFills = True
    Names.Clear
    For k = 0 To mCount - 1
        Names.AddItem mDocs(k).Name & "." & mName(k) & IIf(mKind(k) = "sub", "", " (" & UCase$(Left$(mKind(k), 1)) & Mid$(mKind(k), 2) & ")") & IIf(InStr(mState(k), "newer") > 0, "  - new in the library", "")
    Next
    mFills = False
    If mCount = 0 Then
        Hide
    Else
        If Chosen >= mCount Then Chosen = mCount - 1
        Names.ListIndex = Chosen
    End If
End Sub

' The lines First to Last (from 1) of a file, without the hidden ones.
Private Function PartOf(ByVal Text As String, ByVal First As Long, ByVal Last As Long) As String()
    Dim w() As String, out() As String, k As Long, n As Long
    w = Split(Replace(Text, vbCrLf, vbLf), vbLf)
    ReDim out(0 To Last - First)
    For k = First - 1 To Last - 1
        If NoteName(w(k)) = "" Then out(n) = w(k): n = n + 1
    Next
    ReDim Preserve out(0 To n - 1)
    PartOf = out
End Function

Private Sub ShowOne(ByVal K As Long)
    Dim v() As String, a() As String, b() As String, h() As Long, n As Long, i As Long, j As Long, la As Long, lb As Long, most As Long, x() As String, y() As String, m As Long, how() As Long, buf As TextBuffer, t As String
    Dim newer As Boolean, firstOne As Long
    v = Split(mState(K), " ")
    t = OriginalText(mDocs(K))
    a = PartOf(t, Val(v(5)), Val(v(6)))
    b = PartOf(mDocs(K).FileText(), Val(v(3)), Val(v(4)))
    n = Hunks(a, b, h)
    ReDim x(0 To UBound(a) + UBound(b) + 2): ReDim y(0 To UBound(x)): ReDim how(0 To UBound(x))
    firstOne = -1
    For i = 0 To n
        ' the equal lines before it
        Do While la <= UBound(a)
            If i < n Then If la >= h(i, 0) Then Exit Do
            x(m) = a(la): y(m) = b(lb): la = la + 1: lb = lb + 1: m = m + 1
        Loop
        If i < n Then
            If firstOne < 0 Then firstOne = m
            most = h(i, 1) - h(i, 0): If h(i, 3) - h(i, 2) > most Then most = h(i, 3) - h(i, 2)
            For j = 0 To most - 1
                how(m) = 0
                If h(i, 0) + j < h(i, 1) Then x(m) = a(h(i, 0) + j) Else how(m) = 1
                If h(i, 2) + j < h(i, 3) Then y(m) = b(h(i, 2) + j) Else how(m) = 2
                how(m) = how(m) + 4
                m = m + 1
            Next
            la = h(i, 1): lb = h(i, 3)
        End If
    Next
    ReDim Preserve x(0 To m - 1): ReDim Preserve y(0 To m - 1)
    For j = 0 To 1
        Set buf = New TextBuffer
        If j = 0 Then buf.Take Join(x, vbCrLf) Else buf.Take Join(y, vbCrLf)
        For i = 0 To m - 1
            If how(i) >= 4 Then buf.Mark(i) = IIf(how(i) - 4 = j + 1, 8, 4)
        Next
        Set Text1(j).Buffer = buf
        Text1(j).TopLine = IIf(firstOne > 4, firstOne - 4, 0)
        mTop(j) = Text1(j).TopLine
        Text1(j).Draw
    Next
    newer = InStr(mState(K), "newer") > 0
    Side(0).Caption = "The library's " & mDocs(K).CopyOf
    Side(1).Caption = "This project's " & FilePart(mDocs(K).Path)
    State1.Caption = IIf(newer, "The library has a newer one. The program uses your copy.", "The library has the one that the copy was made of.")
    KeepOwn.Enabled = newer
End Sub

Private Sub Names_Click()
    On Error GoTo Fault
    If Not mFills Then ShowOne Names.ListIndex
    Exit Sub
Fault:
    Oops "Names_Click"
End Sub

' The two sides go up and down together.
Private Sub Together_Timer()
    Dim k As Long
    On Error GoTo Fault
    For k = 0 To 1
        If Text1(k).TopLine <> mTop(k) Then
            Text1(1 - k).TopLine = Text1(k).TopLine
            mTop(0) = Text1(0).TopLine: mTop(1) = Text1(1).TopLine
            Exit For
        End If
    Next
    Exit Sub
Fault:
    Oops "Together_Timer"
End Sub

Private Sub KeepOwn_Click()
    Dim k As Long
    On Error GoTo Fault
    k = Names.ListIndex
    If Not MainWindow.MayChangeCopy(mDocs(k)) Then Exit Sub
    PutText1 mDocs(k), KeepCopy(OriginalText(mDocs(k)), mDocs(k).FileText(), mName(k), mKind(k))
    MainWindow.CopyChanged
    Gather
    FillNames k
    Exit Sub
Fault:
    Oops "KeepOwn_Click"
End Sub

Private Sub UseTheirs_Click()
    Dim k As Long
    On Error GoTo Fault
    k = Names.ListIndex
    If MsgBox("Take your " & mName(k) & " out of the project? The program uses the library's again. (Undo in " & mDocs(k).Name & " brings it back.)", vbQuestion + vbOKCancel, IDE_NAME) <> vbOK Then Exit Sub
    If Not MainWindow.MayChangeCopy(mDocs(k)) Then Exit Sub
    DropCopy mDocs(k), mKind(k), mName(k)
    MainWindow.CopyChanged
    Gather
    FillNames k
    Exit Sub
Fault:
    Oops "UseTheirs_Click"
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "LeaveIt_Click"
End Sub

Private Sub Form_Resize()
    Dim g As Single, w As Single, h As Single, k As Long, y As Single
    On Error GoTo Fault
    If WindowState = vbMinimized Then Exit Sub
    g = Label1.Left
    y = ScaleHeight - LeaveIt.Height - g
    w = (ScaleWidth - 3 * g) / 2: h = y - g - Text1(0).Top
    If w < 100 Or h < 100 Then Exit Sub
    For k = 0 To 1
        Text1(k).Move g + k * (w + g), Text1(0).Top, w, h
        Side(k).Move g + k * (w + g), Side(0).Top, w
    Next
    UseTheirs.Top = y: KeepOwn.Top = y
    LeaveIt.Move ScaleWidth - g - LeaveIt.Width, y
    If ScaleWidth > State1.Left + g Then State1.Width = ScaleWidth - State1.Left - g
    Exit Sub
Fault:
    Oops "Form_Resize"
End Sub
