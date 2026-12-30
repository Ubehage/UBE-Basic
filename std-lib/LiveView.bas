Attribute VB_Name = "LiveView"
' The IDE's side of Lives.bas: the only one of these modules that a program sees, by a name that nobody writes by chance.
Option Explicit

' The picture whose pixels are at Address: 32 bits each, the lowest row first.
Public Function [@LivePicture](ByVal Address As LongPtr, ByVal Wide As Long, ByVal High As Long) As StdPicture
    Dim p As StdPicture
    Set p = New StdPicture
    p.TakeRows Address, Wide, High
    Set [@LivePicture] = p
End Function
