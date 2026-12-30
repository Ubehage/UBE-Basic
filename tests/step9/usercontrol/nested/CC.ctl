VERSION 5.00
Begin VB.UserControl CC
   ClientHeight    =   900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
   ScaleHeight     =   900
   ScaleWidth      =   1500
   Begin NestedCtl.TC Inner
      Height          =   700
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   1300
   End
End
Attribute VB_Name = "CC"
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
    s = s & " " & Inner.Width: Note s, "Inner.Width"
    s = s & " " & Inner.Ask: Note s, "Inner.Ask"
    Tell "   " & s
End Sub
