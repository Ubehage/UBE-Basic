Attribute VB_Name = "FontHolds"
' The font handles that AddRefHfont keeps, of all fonts of the program: one stays when its StdFont changes or ends, until ReleaseHfont has come as often.
Option Explicit

Private HoldLock As LongLong          ' guards the others
Private Handles() As LongLong
Private Times() As Long            ' how often it is kept
Private IsLeft() As Boolean        ' its StdFont has it no more: it goes with the last ReleaseHfont
Private Count As Long

Private Function PlaceOf(ByVal H As LongLong) As Long
    For PlaceOf = Count To 1 Step -1
        If Handles(PlaceOf) = H Then Exit Function
    Next
End Function

Public Sub HoldFont(ByVal H As LongLong)
    Dim i As Long
    SysLockEnter HoldLock
    FontGivesBack = AddressOf HeldBack
    i = PlaceOf(H)
    If i = 0 Then
        Count = Count + 1
        i = Count
        ReDim Preserve Handles(1 To i)
        ReDim Preserve Times(1 To i)
        ReDim Preserve IsLeft(1 To i)
        Handles(i) = H: Times(i) = 0: IsLeft(i) = False
    End If
    Times(i) = Times(i) + 1
    SysLockLeave HoldLock
End Sub

' (One that nobody keeps: nothing happens.)
Public Sub LetFontGo(ByVal H As LongLong)
    Dim i As Long
    SysLockEnter HoldLock
    i = PlaceOf(H)
    If i > 0 Then
        Times(i) = Times(i) - 1
        If Times(i) = 0 Then
            If IsLeft(i) Then Win32.DeleteObject H
            Handles(i) = Handles(Count): Times(i) = Times(Count): IsLeft(i) = IsLeft(Count)
            Count = Count - 1
        End If
    End If
    SysLockLeave HoldLock
End Sub

' StdFont.GiveBack, once something has been kept: the font does not use the handle any more.
Public Function HeldBack(ByVal H As LongLong) As Long
    Dim i As Long
    SysLockEnter HoldLock
    i = PlaceOf(H)
    If i > 0 Then IsLeft(i) = True Else Win32.DeleteObject H
    SysLockLeave HoldLock
End Function
