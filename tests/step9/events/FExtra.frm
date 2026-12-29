VERSION 5.00
Begin VB.Form FExtra
   Caption         =   "Extra events"
   ClientHeight    =   3000
   ClientLeft      =   3000
   ClientTop       =   2000
   ClientWidth     =   4500
   Begin VB.TextBox Text1
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   900
   End
   Begin SysInfoLib.SysInfo Sys
      Left            =   3000
      Top             =   120
   End
End
Attribute VB_Name = "FExtra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Sys_HotKey(ByVal KeyCode As Integer, ByVal Shift As Integer)
    Ev "HotKey " & KeyCode & " " & Shift
End Sub
Private Sub Sys_CompositorChanged()
    Ev "Compositor"
End Sub
Private Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode > 18 Then Ev "KeyDown " & KeyCode & " " & Shift
End Sub
Private Sub Form_AppCommand(ByVal Cmd As Integer, Handled As Boolean)
    Ev "AppCommand " & Cmd
    Handled = (Cmd = vbCommandBrowserRefresh)
End Sub
Private Sub Form_DpiChanged(ByVal Dpi As Integer)
    Ev "Dpi " & Dpi
End Sub
Private Sub Form_DataReceived(ByVal ID As LongPtr, Data() As Byte)
    Dim i As Long, n As Long, bad As Long
    On Error Resume Next
    n = UBound(Data) + 1
    On Error GoTo 0
    For i = 0 To n - 1
        If Data(i) <> i Mod 251 Then bad = bad + 1
    Next
    Ev "Data " & ID & " bytes " & n & " bad " & bad
End Sub
