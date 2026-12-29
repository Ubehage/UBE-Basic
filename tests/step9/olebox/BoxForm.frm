VERSION 5.00
Begin VB.Form BoxForm 
   Caption         =   "OLE containers"
   ClientHeight    =   5600
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   7700
   LinkTopic       =   "BoxForm"
   ScaleHeight     =   5600
   ScaleWidth      =   7700
   Begin VB.TextBox txtNote 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Text            =   "text"
      Top             =   5160
      Width           =   3000
   End
   Begin VB.OLE Drawn 
      Height          =   2000
      Left            =   120
      OleObjectBlob   =   "BoxForm.frx":0000
      SizeMode        =   0
      TabIndex        =   1
      Top             =   120
      Width           =   3000
   End
   Begin VB.OLE Box 
      Height          =   2000
      Left            =   3300
      SizeMode        =   1
      TabIndex        =   2
      Top             =   120
      Width           =   3000
   End
   Begin VB.Timer tmrDrag 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   6400
      Top             =   1700
   End
   Begin VB.PictureBox Source 
      BackColor       =   &H0000C0C0&
      Height          =   500
      Left            =   6400
      ScaleHeight     =   440
      ScaleWidth      =   1140
      TabIndex        =   6
      Top             =   1100
      Width           =   1200
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Height          =   300
      Left            =   3300
      Top             =   5160
      Width           =   3000
   End
   Begin VB.OLE Field 
      DataField       =   "Thing"
      DataSource      =   "Data1"
      Height          =   900
      Left            =   6400
      TabIndex        =   5
      Top             =   120
      Width           =   1200
   End
   Begin VB.OLE Many 
      Height          =   2700
      Index           =   0
      Left            =   120
      OLETypeAllowed  =   0  'Linked
      SizeMode        =   3
      TabIndex        =   3
      Top             =   2300
      Width           =   3000
   End
   Begin VB.OLE Many 
      BackColor       =   &H00C0FFC0&
      BorderStyle     =   0  'None
      Height          =   2700
      Index           =   1
      Left            =   3300
      OLEDropAllowed  =   -1  'True
      TabIndex        =   4
      Top             =   2300
      Width           =   4200
   End
   Begin VB.Menu mFile 
      Caption         =   "&File"
      NegotiatePosition=   1  'Left
      Begin VB.Menu mOpen 
         Caption         =   "&Open"
      End
   End
   Begin VB.Menu mMine 
      Caption         =   "&Mine"
      Begin VB.Menu mTwo 
         Caption         =   "&Two"
      End
   End
   Begin VB.Menu mView 
      Caption         =   "&View"
      NegotiatePosition=   2  'Middle
      Begin VB.Menu mThree 
         Caption         =   "T&hree"
      End
   End
   Begin VB.Menu mHelp 
      Caption         =   "&Help"
      NegotiatePosition=   3  'Right
      Begin VB.Menu mFour 
         Caption         =   "&Four"
      End
   End
End
Attribute VB_Name = "BoxForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public WideNew As Single          ' what Resize asks for
Private mStep As Long

Private Sub Source_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    tmrDrag.Enabled = True
    Source.OLEDrag
End Sub

Private Sub Source_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
    Dim b() As Byte
    b = App.Path & "\Picture.bmp" & vbNullChar
    Data.SetData b, NamedFormat("FileNameW")                     ' as Explorer does
    AllowedEffects = vbDropEffectCopy
End Sub

Private Sub Source_OLECompleteDrag(Effect As Long)
    Tell "dropped " & Effect
End Sub

Private Sub tmrDrag_Timer()
    mStep = mStep + 1
#If Linux = 0 Then
    Drag mStep
#End If
    If mStep = 5 Then mStep = 0: tmrDrag.Enabled = False
End Sub

Private Sub mOpen_Click()
    Tell "Open"
End Sub

Private Sub Box_Updated(Code As Integer)
    Tell "Updated " & Code
End Sub

Private Sub Box_Resize(HeightNew As Single, WidthNew As Single)
    Tell "Resize " & HeightNew & " " & WidthNew
    If WideNew > 0 Then WidthNew = WideNew
End Sub

Private Sub Box_ObjectMove(Left As Single, Top As Single, Width As Single, Height As Single)
    Tell "ObjectMove " & Left & " " & Top & " " & Width & " " & Height
End Sub

Private Sub Box_GotFocus()
    Tell "GotFocus"
End Sub

Private Sub Box_LostFocus()
    Tell "LostFocus"
End Sub

Private Sub Box_Click()
    Tell "Click"
End Sub

Private Sub Box_DblClick()
    Tell "DblClick"
End Sub

Private Sub Box_KeyDown(KeyCode As Integer, Shift As Integer)
    Tell "KeyDown " & KeyCode
End Sub

Private Sub Many_Updated(Index As Integer, Code As Integer)
    Tell "Many(" & Index & ") Updated " & Code
End Sub

Private Sub Many_Resize(Index As Integer, HeightNew As Single, WidthNew As Single)
    Tell "Many(" & Index & ") Resize"
End Sub

#If Linux Then
Private Function NamedFormat(ByVal Name As String) As Integer
    NamedFormat = vbCFText
End Function
#End If
