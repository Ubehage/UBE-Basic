VERSION 5.00
Begin VB.Form M 
   Caption         =   "Menus"
   ClientHeight    =   3600
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   6000
   RightToLeft     =   -1  'True
   StartUpPosition =   0
   Begin VB.Timer T 
      Interval        =   1500
      Left            =   0
      Top             =   0
   End
   Begin VB.Menu mFile 
      Caption         =   "&File"
      Begin VB.Menu mOpen 
         Caption         =   "&Open (1)"
         Shortcut        =   ^O
      End
      Begin VB.Menu mChk 
         Caption         =   "Checked."
         Checked         =   -1  'True
      End
      Begin VB.Menu mBar 
         Caption         =   "-"
      End
      Begin VB.Menu mMore 
         Caption         =   "&More"
         Begin VB.Menu mA 
            Caption         =   "Item A."
         End
         Begin VB.Menu mB 
            Caption         =   "Item B"
            Begin VB.Menu mX 
               Caption         =   "Deep one"
            End
         End
      End
      Begin VB.Menu mGray 
         Caption         =   "Gray (2)"
         Enabled         =   0   'False
      End
   End
   Begin VB.Menu mEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mCopy 
         Caption         =   "Copy"
      End
   End
   Begin VB.Menu mHelp 
      Caption         =   "Help."
      Begin VB.Menu mAbout 
         Caption         =   "About"
      End
   End
End
Attribute VB_Name = "M"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Menus of a form with RightToLeft, a step every 1.5 seconds. The argument: codes of keys with commas between them, a70 is Alt+F; c a click on File;
' p and pr a menu by PopupMenu, with vbPopupMenuRightAlign too.
#If Win32 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal Wnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal How As Long) As Long
#End If
Private mStep As Long
Private mHow As Long

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 2 Then PopupMenu mFile, mHow
End Sub

Private Sub Form_Load()
    mEdit.Caption = ChrW$(&H5E2) & ChrW$(&H5E8) & ChrW$(&H5D9) & ChrW$(&H5DB) & ChrW$(&H5D4) & " 2"
    mCopy.Caption = "(" & ChrW$(&H5D4) & ChrW$(&H5E2) & ChrW$(&H5EA) & ChrW$(&H5E7) & ") 12."
End Sub

Private Sub T_Timer()
    Dim s() As String, k As Long
    s = Split(Command$, ",")
    If Tag = "" Then
        Tag = "x"
        #If Win32 Then
        SetWindowPos hWnd, -1, 0, 0, 0, 0, 3
        #End If
        ClickAt 1, (Left + 3000) / 15, Top / 15 + 14
        Exit Sub
    End If
    If mStep > UBound(s) Then
        If mStep > UBound(s) + 1 Then Unload Me
        mStep = mStep + 1: Exit Sub
    End If
    mStep = mStep + 1
    Select Case s(mStep - 1)
    Case "p", "pr": mHow = IIf(s(mStep - 1) = "p", 0, 8): ClickAt 2, (Left + 3000) / 15, (Top + 2400) / 15
    Case "c": ClickAt 1, (Left + Width) / 15 - 30, (Top + Height - ScaleHeight) / 15 - 12
    Case Else
        If Left$(s(mStep - 1), 1) = "a" Then KeyPress Val(Mid$(s(mStep - 1), 2)), 18 Else KeyPress Val(s(mStep - 1))
    End Select
End Sub
