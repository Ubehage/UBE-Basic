VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiThing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What every object of GDI is. The program holds one reference of it, by its handle (GdiHandles.bas), until DeleteObject or its like.
Option Explicit

Private mLasting As Boolean       ' one of GetStockObject and the like: it cannot be deleted
Private mHandle As Long            ' the number the program knows it by, also when that is no longer valid; 0: none yet

' 1 pen, 2 brush, 3 device context, 6 font, 7 bitmap, 8 region (as GetObjectType), 9 metafile, 13 enhanced metafile, 20 icon.
Friend Property Get Kind() As Long
End Property

Friend Property Get Lasting() As Boolean
    Lasting = mLasting
End Property

Friend Property Let Lasting(ByVal Yes As Boolean)
    mLasting = Yes
End Property

Friend Property Get Handle() As Long
    Handle = mHandle
End Property

Friend Property Let Handle(ByVal Number As Long)
    mHandle = Number
End Property
