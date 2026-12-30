Attribute VB_Name = "Other"
Option Explicit
Public Total As Long
Public Hidden As Long
Public Go As Long
Public Const Rate = 6
Public Enum Kinds
    Small = 1
    Large = 9
End Enum
Public List() As Long
' (std-lib has modules of these names)
Public Feeds As New Thing
Public Function Kept() As Thing
    Set Kept = Feeds
End Function
Public Function Far(ByVal N As Long) As Long
    Far = N * 100
End Function
Public Sub FarSub(ByVal N As Long)
    Total = N + 50
End Sub
Public Property Get Level() As Long
    Level = Total
End Property
Public Property Let Level(ByVal V As Long)
    Total = V
End Property
