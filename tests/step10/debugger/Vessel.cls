VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Vessel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mCount As Long
Private mName As String
Private WithEvents mBell As Bell
Public Count As Long

Public Property Get Bell() As Bell
    If mBell Is Nothing Then Set mBell = New Bell
    Set Bell = mBell
End Property

Public Function Work(ByVal K As Long) As String
    mCount = mCount + 1
    mName = mName & K
    Count = mCount
    Work = mName
End Function
