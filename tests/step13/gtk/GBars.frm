VERSION 5.00
Begin VB.GtkForm GBars
   Caption         =   "Bars and the mouse"
   ClientHeight    =   3600
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   6000
   Begin VB.GtkCommandButton Command1
      Caption         =   "Press"
      Height          =   480
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1440
   End
   Begin VB.GtkCheckBox Check1
      Caption         =   "Check"
      Height          =   360
      Left            =   2160
      TabIndex        =   1
      Top             =   240
      Width           =   1440
   End
   Begin VB.GtkHScrollBar HScroll1
      Height          =   300
      LargeChange     =   10
      Left            =   240
      Max             =   100
      TabIndex        =   2
      Top             =   1200
      Value           =   20
      Width           =   3600
   End
   Begin VB.GtkVScrollBar VScroll1
      Height          =   3000
      LargeChange     =   20
      Left            =   5400
      Max             =   0
      Min             =   100
      SmallChange     =   5
      TabIndex        =   3
      Top             =   240
      Value           =   50
      Width           =   300
   End
   Begin VB.GtkListBox List1
      Height          =   1440
      Left            =   240
      TabIndex        =   4
      Top             =   1800
      Width           =   1920
   End
   Begin VB.GtkTextBox Text1
      Height          =   420
      Left            =   2400
      TabIndex        =   5
      Text            =   "Some words"
      Top             =   1800
      Width           =   1920
   End
   Begin VB.GtkLabel Label1
      Caption         =   "A label"
      Height          =   300
      Left            =   2400
      TabIndex        =   6
      Top             =   2520
      Width           =   1920
   End
End
Attribute VB_Name = "GBars"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean
Public Scrolls As Long

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub GtkForm_Click()
    Tell "Form Click"
End Sub

Private Sub GtkForm_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Form MouseDown " & Button & " " & Near(X, Y)
End Sub

Private Sub GtkForm_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Form MouseUp " & Button
End Sub

Private Sub Command1_Click()
    Tell "Command1 Click"
End Sub

Private Sub Command1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Command1 MouseDown " & Button & " " & Near(X, Y)
End Sub

Private Sub Command1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Command1 MouseUp " & Button & " " & Near(X, Y)
End Sub

Private Sub Check1_Click()
    Tell "Check1 Click " & Check1.Value
End Sub

Private Sub Label1_Click()
    Tell "Label1 Click"
End Sub

Private Sub Label1_DblClick()
    Tell "Label1 DblClick"
End Sub

Private Sub List1_Click()
    Tell "List1 Click " & List1.ListIndex
End Sub

Private Sub List1_DblClick()
    Tell "List1 DblClick"
End Sub

Private Sub List1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "List1 MouseUp " & Button
End Sub

Private Sub Text1_Click()
    Tell "Text1 Click"
End Sub

Private Sub Text1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Text1 MouseUp " & Button
End Sub

Private Sub HScroll1_Change()
    Tell "HScroll1 Change " & HScroll1.Value
End Sub

Private Sub HScroll1_Scroll()
    Scrolls = Scrolls + 1
End Sub

Private Sub VScroll1_Change()
    Tell "VScroll1 Change " & VScroll1.Value
End Sub

' The mouse is where the test put it: 180, 120.
Private Function Near(ByVal X As Single, ByVal Y As Single) As Boolean
    Near = Abs(X - 180) <= 30 And Abs(Y - 120) <= 30
    If Not Near Then Tell X & " " & Y
End Function
