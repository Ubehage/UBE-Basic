VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "KeptObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An object as a PropertyBag keeps it: the CLSID of its class as two halves, and the bytes that it wrote of itself (Kept.bas).
Option Explicit
Public Lo As LongLong
Public Hi As LongLong
Private mData() As Byte

Friend Property Get Data() As Variant
    Data = mData
End Property

Friend Property Let Data(ByVal NewData As Variant)
    mData = NewData
End Property
