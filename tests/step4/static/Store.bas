Attribute VB_Name = "Store"
Option Explicit
' Properties of a standard module, assigned from another module by plain name and as Store.Name.

Private mLevel As Long
Private mHeld As Made

Public Property Get Level() As Long
    Level = mLevel
End Property

Public Property Let Level(ByVal NewLevel As Long)
    Static times As Long
    times = times + 1
    mLevel = NewLevel * 10 + times
End Property

Public Property Get Held() As Made
    Set Held = mHeld
End Property

Public Property Set Held(ByVal NewHeld As Made)
    Set mHeld = NewHeld
End Property

Public Property Get Cell(ByVal i As Long) As Long
    Cell = mLevel + i
End Property

Public Property Let Cell(ByVal i As Long, ByVal NewValue As Long)
    mLevel = NewValue - i
End Property
