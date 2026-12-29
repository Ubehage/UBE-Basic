VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Account"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Owner As String
Private mSaldo As Currency
Private mHistory(1 To 4) As Currency
Private mCount As Integer

Public Sub Deposit(ByVal Amount As Currency)
    mSaldo = mSaldo + Amount
    mCount = mCount + 1
    mHistory(mCount) = Amount
End Sub

Public Property Get Saldo() As Currency
    Saldo = mSaldo
End Property

Public Property Let Saldo(ByVal NewSaldo As Currency)
    If NewSaldo < 0 Then Err.Raise vbObjectError + 1, "Account", "a saldo cannot be negative"
    mSaldo = NewSaldo
End Property

Public Function Interest(ByVal Percent As Double) As Double
    Interest = mSaldo * Percent / 100
End Function
