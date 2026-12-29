VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DecHolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mFlag As Boolean
Public Amount As Decimal
Private mKept As Decimal

Public Property Get Half() As Decimal
Attribute Half.VB_UserMemId = 0
    Half = Amount / 2
End Property

Public Property Get Kept() As Decimal
    Kept = mKept
End Property

Public Property Let Kept(ByVal Value As Decimal)
    mKept = Value
End Property
