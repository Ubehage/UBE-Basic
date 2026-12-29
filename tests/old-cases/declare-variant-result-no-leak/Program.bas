Attribute VB_Name = "Program"
'A Declare's Variant result holding an OLE BSTR 1000000 times leaves no memory behind (0.0.277): VariantCopy copies
'a VARIANT holding a BSTR, so each result holds a new BSTR, which becomes the program's String and is freed. Exit 7:
'every copy had the text expected.
Option Explicit

Private Declare Function VariantCopyV Lib "oleaut32" Alias "VariantCopy" (ByVal Source As LongPtr) As Variant
Private Declare Function SysAllocStringLen Lib "oleaut32" (ByVal Text As String, ByVal Count As Long) As LongPtr
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal Text As LongPtr)

Function Main() As Long
  Dim B(2) As LongLong
  Dim I As Long
  Dim V As Variant
  Dim Wrong As Long

  B(0) = 8
  B(1) = SysAllocStringLen("Hello there", 11)
  For I = 1 To 1000000
    V = VariantCopyV(VarPtr(B(0)))
    If (V <> "Hello there") Then Wrong = (Wrong + 1)
  Next I
  SysFreeString B(1)
  If (Wrong = 0) Then Main = 7
End Function
