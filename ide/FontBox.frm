VERSION 5.00
Begin VB.Form FontBox 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Font"
   ClientHeight    =   5145
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5145
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton LeaveIt 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   4440
      TabIndex        =   7
      Top             =   4575
      Width           =   1380
   End
   Begin VB.CommandButton TakeIt 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   2970
      TabIndex        =   6
      Top             =   4575
      Width           =   1380
   End
   Begin VB.Frame Frame2 
      Caption         =   "Sample"
      Height          =   1455
      Left            =   2280
      TabIndex        =   10
      Top             =   2940
      Width           =   3540
      Begin VB.Label Sample 
         Alignment       =   2  'Center
         Caption         =   "AaBbYyZz"
         Height          =   1050
         Left            =   90
         TabIndex        =   11
         Top             =   300
         Width           =   3360
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Effects"
      Height          =   1455
      Left            =   180
      TabIndex        =   9
      Top             =   2940
      Width           =   1920
      Begin VB.CheckBox Lined 
         Caption         =   "&Underline"
         Height          =   285
         Left            =   150
         TabIndex        =   4
         Top             =   840
         Width           =   1620
      End
      Begin VB.CheckBox Struck 
         Caption         =   "Stri&keout"
         Height          =   285
         Left            =   150
         TabIndex        =   3
         Top             =   420
         Width           =   1620
      End
   End
   Begin VB.ComboBox Sizes 
      Height          =   2310
      Left            =   4800
      Style           =   1  'Simple Combo
      TabIndex        =   2
      Top             =   420
      Width           =   1020
   End
   Begin VB.ComboBox Styles 
      Height          =   2310
      Left            =   3060
      Style           =   1  'Simple Combo
      TabIndex        =   1
      Top             =   420
      Width           =   1620
   End
   Begin VB.ComboBox Names 
      Height          =   2310
      Left            =   180
      Sorted          =   -1  'True
      Style           =   1  'Simple Combo
      TabIndex        =   0
      Top             =   420
      Width           =   2760
   End
   Begin VB.Label Label3 
      Caption         =   "&Size:"
      Height          =   240
      Left            =   4800
      TabIndex        =   13
      Top             =   150
      Width           =   900
   End
   Begin VB.Label Label2 
      Caption         =   "Font st&yle:"
      Height          =   240
      Left            =   3060
      TabIndex        =   12
      Top             =   150
      Width           =   1380
   End
   Begin VB.Label Label1 
      Caption         =   "&Font:"
      Height          =   240
      Left            =   180
      TabIndex        =   8
      Top             =   150
      Width           =   2400
   End
End
Attribute VB_Name = "FontBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The font of a form or a control, for the Properties window.
Option Explicit

Private mTaken As Boolean, mFilling As Boolean

' The fields come with what is there and go back with what was chosen. False: cancelled.
Public Function Ask(ByRef Name1 As String, ByRef Size As Double, ByRef Weight As Long, ByRef Underline As Boolean, ByRef Italic As Boolean, ByRef Strike As Boolean) As Boolean
    Dim k As Long, v As Variant
    mTaken = False: mFilling = True
    Dress Me
    For k = 0 To Screen.FontCount - 1
        If Left$(Screen.Fonts(k), 1) <> "@" Then Names.AddItem Screen.Fonts(k)
    Next
    For Each v In Array("Regular", "Italic", "Bold", "Bold Italic"): Styles.AddItem v: Next
    For Each v In Array(8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72): Sizes.AddItem CStr(v): Next
    PickIn Names, Name1
    PickIn Styles, IIf(Weight > 500, IIf(Italic, "Bold Italic", "Bold"), IIf(Italic, "Italic", "Regular"))
    PickIn Sizes, Trim$(Str$(Size))
    Lined.Value = IIf(Underline, 1, 0): Struck.Value = IIf(Strike, 1, 0)
    mFilling = False
    ShowSample
    Show vbModal, MainWindow
    If Not mTaken Then Exit Function
    Name1 = Names.Text
    Size = SizeOf()
    Weight = IIf(LCase$(Left$(Styles.Text, 4)) = "bold", 700, 400)
    Italic = InStr(1, Styles.Text, "italic", vbTextCompare) > 0
    Underline = Lined.Value = 1: Strike = Struck.Value = 1
    Ask = True
End Function

Private Sub PickIn(ByVal Box As ComboBox, ByVal Text As String)
    Dim k As Long
    For k = 0 To Box.ListCount - 1
        If StrComp(Box.List(k), Text, vbTextCompare) = 0 Then Box.ListIndex = k: Exit Sub
    Next
    Box.Text = Text
End Sub

' A size as VB has it: whole dots of a screen with 96 to the inch (8 is 8.25). 0: not a size.
Private Function SizeOf() As Double
    Dim d As Double
    d = Val(Replace(Sizes.Text, ",", "."))
    If d < 1 Or d > 1638 Then Exit Function
    SizeOf = CLng(d * 96 / 72) * 72 / 96
End Function

Private Sub ShowSample()
    If mFilling Then Exit Sub
    On Error Resume Next
    If Names.Text <> "" Then Sample.Font.Name = Names.Text
    If SizeOf() > 0 Then Sample.Font.Size = SizeOf()
    Sample.Font.Bold = LCase$(Left$(Styles.Text, 4)) = "bold"
    Sample.Font.Italic = InStr(1, Styles.Text, "italic", vbTextCompare) > 0
    Sample.Font.Underline = Lined.Value = 1
    Sample.Font.Strikethrough = Struck.Value = 1
End Sub

Private Sub Names_Click()
    On Error GoTo Fault
    ShowSample
    Exit Sub
Fault:
    Oops "Names_Click"
End Sub

Private Sub Names_Change()
    On Error GoTo Fault
    ShowSample
    Exit Sub
Fault:
    Oops "Names_Change"
End Sub

Private Sub Styles_Click()
    On Error GoTo Fault
    ShowSample
    Exit Sub
Fault:
    Oops "Styles_Click"
End Sub

Private Sub Sizes_Click()
    On Error GoTo Fault
    ShowSample
    Exit Sub
Fault:
    Oops "Sizes_Click"
End Sub

Private Sub Sizes_Change()
    On Error GoTo Fault
    ShowSample
    Exit Sub
Fault:
    Oops "Sizes_Change"
End Sub

Private Sub Lined_Click()
    On Error GoTo Fault
    ShowSample
    Exit Sub
Fault:
    Oops "Lined_Click"
End Sub

Private Sub Struck_Click()
    On Error GoTo Fault
    ShowSample
    Exit Sub
Fault:
    Oops "Struck_Click"
End Sub

Private Sub TakeIt_Click()
    On Error GoTo Fault
    If Names.Text = "" Or SizeOf() = 0 Then
        MsgBox IIf(Names.Text = "", "Give the name of a font.", "Size must be a number."), vbExclamation, IDE_NAME
        Exit Sub
    End If
    mTaken = True
    Hide
    Exit Sub
Fault:
    Oops "TakeIt_Click"
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "LeaveIt_Click"
End Sub
