VERSION 5.00
Begin VB.GtkForm GMoment
   Caption = "Moments of GTK"
   ClientHeight = 3000
   ClientLeft = 1500
   ClientTop = 1500
   ClientWidth = 6000
   StartUpPosition = 0
   Begin VB.GtkTextBox Text1
      Height = 420
      Left = 240
      TabIndex = 0
      Top = 240
      Width = 2400
   End
   Begin VB.GtkTextBox Text2
      Height = 900
      Left = 240
      MultiLine = -1
      TabIndex = 1
      Top = 900
      Width = 2400
   End
   Begin VB.GtkMenu mnuFile
      Caption = "&File"
      Begin VB.GtkMenu mnuSub
         Caption = "&Sub"
         Begin VB.GtkMenu mnuIn
            Caption = "&In"
         End
      End
      Begin VB.GtkMenu mnuOther
         Caption = "&Other"
         Begin VB.GtkMenu mnuDeep
            Caption = "&Deep"
         End
      End
   End
End
Attribute VB_Name = "GMoment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub mnuSub_Click()
    Subs = Subs + 1
End Sub
Private Sub Text1_Change()
    If Picks Then Text1.SelStart = 0: Text1.SelLength = Len(Text1.Text)
End Sub
Private Sub Text2_Change()
    If Picks Then Text2.SelStart = 0: Text2.SelLength = Len(Text2.Text)
End Sub
