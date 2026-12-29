Attribute VB_Name = "AoParse"
Option Explicit
' Step 4.10: AddressOf parse errors (compiler/DESIGN.md "AddressOf").

Private Function Cb(ByVal A As Long) As Long
End Function

Sub Main()
    Dim p As LongPtr
    p = AddressOf Cb()
    p = AddressOf Cb(1)
    p = AddressOf 5
    p = AddressOf
    p = AddressOf AoParse.
    p = AddressOf AoParse.5
    p = AddressOf Cb%
End Sub
