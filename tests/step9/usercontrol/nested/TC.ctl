VERSION 5.00
Begin VB.UserControl TC
   ClientHeight    =   900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
   ScaleHeight     =   900
   ScaleWidth      =   1500
   Begin VB.Timer tmr
      Enabled         =   0   'False
      Interval        =   100
      Left            =   120
      Top             =   120
   End
   Begin VB.Label Lab
      Caption         =   "label"
      Height          =   255
      Left            =   600
      TabIndex        =   0
      Top             =   0
      Width           =   600
   End
   Begin VB.TextBox Txt
      Height          =   285
      Left            =   600
      TabIndex        =   1
      Text            =   "text"
      Top             =   300
      Width           =   600
   End
End
Attribute VB_Name = "TC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mName As String

Private Sub UserControl_InitProperties()
    mName = Ambient.DisplayName
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    mName = Ambient.DisplayName
    Tell mName & " read"
End Sub

Private Sub UserControl_Show()
    Tell mName & " show"
End Sub

Private Sub UserControl_Hide()
    Tell mName & " hide"
End Sub

Private Sub UserControl_Terminate()
    Dim s As String
    On Error Resume Next
    Tell mName & " terminate"
    tmr.Enabled = False: Note s, "Timer"
    tmr.Enabled = True: Note s, "Timer on"
    s = s & " " & Lab.Caption: Note s, "Label"
    Lab.Caption = "new": Note s, "Label set"
    s = s & " " & Lab.Caption
    s = s & " " & Txt.Text: Note s, "Text"
    Txt.Text = "new": Note s, "Text set"
    s = s & " " & Txt.Text: Note s, "Text again"
    s = s & " hwnd " & (UserControl.hWnd <> 0): Note s, "hWnd"
    s = s & " " & (Txt.hWnd <> 0): Note s, "Txt.hWnd"
    s = s & " " & UserControl.Controls.Count: Note s, "Controls"
    s = s & " " & ScaleWidth: Note s, "ScaleWidth"
    s = s & " " & Extender.Name: Note s, "Extender"
    s = s & " " & Ambient.DisplayName: Note s, "Ambient"
    s = s & " " & TypeName(Parent): Note s, "Parent"
    BackColor = vbRed: Note s, "BackColor"
    Line (0, 0)-(90, 90): Note s, "Line"
    Tell "   " & s
End Sub

Public Function Ask() As String
    Ask = Lab.Caption
End Function
