VERSION 5.00
Begin VB.UserControl Plate 
   ClientHeight    =   345
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2700
   DataBindingBehavior=   1  'vbSimpleBound
   PropertyPages   =   "Plate.ctx":0000
   ScaleHeight     =   345
   ScaleWidth      =   2700
   Begin VB.Label Label1 
      Height          =   300
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   2600
   End
End
Attribute VB_Name = "Plate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A UserControl whose Caption can show a field, and which has a data format of its own for the standard property page.
Option Explicit
Private mLook As StdDataFormat

Public Property Get Caption() As String
Attribute Caption.VB_MemberFlags = "34"
    Caption = Label1.Caption
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Label1.Caption = NewCaption
    PropertyChanged "Caption"
End Property

Public Property Get Look() As StdDataFormat
    Set Look = mLook
End Property

Public Property Set Look(ByVal NewLook As StdDataFormat)
    Set mLook = NewLook
    PropertyChanged "Look"
End Property
