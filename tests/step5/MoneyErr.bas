Attribute VB_Name = "MoneyErr"
Option Explicit
Sub A()
    Dim c As Currency
    c = 922337203685477.5808@
End Sub
Sub B()
    Dim c As Currency
    c = 1E+15@
End Sub
Sub C()
    Dim c As Currency
    c = -922337203685477.5809@
End Sub
Sub D()
    Dim c As Currency
    c = 1E+999999999@
End Sub
Sub E()
    Dim c As Currency
    c = &HFF@
End Sub
Sub Main()
End Sub
