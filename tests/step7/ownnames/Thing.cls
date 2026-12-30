VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Thing"
Option Explicit
Private mValue As Long
Public Function Meth(ByVal N As Long) As Long
    Meth = N * 1000
End Function
Public Property Get Prop() As Long
    Prop = mValue
End Property
Public Property Let Prop(ByVal V As Long)
    mValue = V
End Property
Public Sub Act(ByVal N As Long)
    mValue = N
End Sub
Public Function Locals() As String
    Dim Meth As Long, Prop As Long, Act As Long, Far As Long
    Meth = 1: Prop = 2: Act = 3: Far = 4
    Me.Prop = 44
    Locals = Me.Meth(2) & " " & Meth & " " & Me.Prop & " " & Prop & " " & Act & " " & Far
    Act 7
    Locals = Locals & " " & mValue & " " & Meth(3) & " " & Far(5) & " " & Act
End Function
