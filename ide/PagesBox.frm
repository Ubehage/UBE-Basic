VERSION 5.00
Begin VB.Form PagesBox 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Connect Property Pages"
   ClientHeight    =   3900
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5100
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3900
   ScaleWidth      =   5100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox Pages 
      Height          =   2760
      IntegralHeight  =   0   'False
      Left            =   180
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   420
      Width           =   4740
   End
   Begin VB.CommandButton Arrow 
      Height          =   390
      Index           =   0
      Left            =   180
      TabIndex        =   2
      Top             =   3330
      Width           =   480
   End
   Begin VB.CommandButton Arrow 
      Height          =   390
      Index           =   1
      Left            =   720
      TabIndex        =   3
      Top             =   3330
      Width           =   480
   End
   Begin VB.CommandButton TakeIt 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   2070
      TabIndex        =   4
      Top             =   3330
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   3540
      TabIndex        =   5
      Top             =   3330
      Width           =   1380
   End
   Begin VB.Label Label1 
      Caption         =   "&Property pages, in their order:"
      Height          =   225
      Left            =   180
      TabIndex        =   0
      Top             =   150
      Width           =   3360
   End
End
Attribute VB_Name = "PagesBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The property pages of a UserControl: which ones, and in which order.
Option Explicit

Private mDone As Boolean

' Chosen: the names with | between them, before and after. All: those that there are. False: cancelled.
Public Function Ask(ByRef Chosen As String, ByVal All As String) As Boolean
    Dim w() As String, k As Long
    mDone = False                             ' (a form keeps its variables when it is unloaded)
    Dress Me
    Arrow(0).Caption = ChrW$(8593): Arrow(1).Caption = ChrW$(8595)
    w = Split(Chosen, "|")
    For k = 0 To UBound(w)
        Pages.AddItem w(k)
        Pages.Selected(Pages.NewIndex) = True
    Next
    w = Split(All, "|")
    For k = 0 To UBound(w)
        If InStr(1, "|" & Chosen & "|", "|" & w(k) & "|", vbTextCompare) = 0 Then Pages.AddItem w(k)
    Next
    Pages.ListIndex = 0
    Show vbModal, MainWindow
    If Not mDone Then Exit Function
    Chosen = ""
    For k = 0 To Pages.ListCount - 1
        If Pages.Selected(k) Then Chosen = Chosen & IIf(Chosen = "", "", "|") & Pages.List(k)
    Next
    Ask = True
End Function

Private Sub MoveIt(ByVal By As Long)
    Dim k As Long, s As String, isOn As Boolean
    k = Pages.ListIndex
    If k < 0 Or k + By < 0 Or k + By >= Pages.ListCount Then Exit Sub
    s = Pages.List(k): isOn = Pages.Selected(k)
    Pages.RemoveItem k
    Pages.AddItem s, k + By
    Pages.Selected(k + By) = isOn
    Pages.ListIndex = k + By
End Sub

Private Sub Arrow_Click(Index As Integer)
    On Error GoTo Fault
    MoveIt IIf(Index = 0, -1, 1)
    Exit Sub
Fault:
    Oops "Arrow_Click"
End Sub

Private Sub Pages_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Fault
    If Shift = vbAltMask And (KeyCode = vbKeyUp Or KeyCode = vbKeyDown) Then MoveIt IIf(KeyCode = vbKeyUp, -1, 1): KeyCode = 0
    Exit Sub
Fault:
    Oops "Pages_KeyDown"
End Sub

Private Sub TakeIt_Click()
    On Error GoTo Fault
    mDone = True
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
