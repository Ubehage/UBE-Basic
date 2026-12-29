VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LateOther"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Has the same members as LateItem, others behind them.
Option Explicit
Private mMoney As Integer
Public Property Let Money(ByVal Value As Integer)
    mMoney = Value
End Property
Public Function Total(ByVal A As Long, ByVal B As Long) As Long
    Total = 2 * (A + B)
End Function
