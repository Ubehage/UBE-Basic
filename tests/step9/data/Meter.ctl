VERSION 5.00
Begin VB.UserControl Meter 
   ClientHeight    =   360
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   DataBindingBehavior=   1  'vbSimpleBound
   ScaleHeight     =   360
   ScaleWidth      =   3000
   Begin VB.Label Label1 
      Height          =   300
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   2800
   End
End
Attribute VB_Name = "Meter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' A UserControl with two properties that can show a field; Points is the one that DataField is for.
Option Explicit
Private mPoints As Long
Private mTitle As String

Public Property Get Title() As String
Attribute Title.VB_MemberFlags = "4"
    Title = mTitle
End Property

Public Property Let Title(ByVal NewTitle As String)
    mTitle = NewTitle
    Label1.Caption = mTitle & ": " & mPoints
    PropertyChanged "Title"
End Property

Public Property Get Points() As Long
Attribute Points.VB_MemberFlags = "34"
    Points = mPoints
End Property

Public Property Let Points(ByVal NewPoints As Long)
    mPoints = NewPoints
    Label1.Caption = mTitle & ": " & mPoints
    PropertyChanged "Points"
End Property
