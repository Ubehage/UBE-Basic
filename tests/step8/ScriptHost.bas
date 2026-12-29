Attribute VB_Name = "ScriptHost"
' The VBScript and JScript engines (web pages do not run VBScript any more): what a script host needs, through their COM interfaces.
Option Explicit

Private Type GuidParts
    A As LongLong
    B As LongLong
End Type
Private Declare Function CoCreateInstance Lib "ole32" (ByRef Clsid As GuidParts, ByVal Outer As LongPtr, ByVal Ctx As Long, ByRef Iid As GuidParts, _
    ByRef Obj As LongLong) As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal Obj As LongPtr, ByVal Offset As LongPtr, ByVal cc As Long, ByVal Vt As Integer, _
    ByVal N As Long, ByVal Types As LongPtr, ByVal Args As LongPtr, ByVal Result As LongPtr) As Long

Private mSite As LongLong
Private mTable(0 To 10) As LongLong

' Slot number Slot of the COM object at Obj.
Private Function Slot(ByVal Obj As LongLong, ByVal Number As Long, ParamArray p() As Variant) As Long
    Dim t(0 To 9) As Integer, a(0 To 9) As LongLong, v(0 To 9) As Variant, k As Long, hr As Long, r As Variant
    For k = 0 To UBound(p): v(k) = p(k): t(k) = VarType(v(k)): a(k) = VarPtr(v(k)): Next
    hr = DispCallFunc(Obj, 8 * Number, 4, 3, UBound(p) + 1, VarPtr(t(0)), VarPtr(a(0)), VarPtr(r))
    If hr < 0 Then Err.Raise hr
    Slot = r
End Function

Private Sub Must(ByVal What As String, ByVal hr As Long)
    If hr < 0 Then Err.Raise 1000, "ScriptHost", What & ": &H" & Hex$(hr)
End Sub

' The functions of the script Text, as an object.
Public Function RunScript(ByVal Text As String, ByVal IsJava As Boolean) As Object
    Dim c As GuidParts, i As GuidParts, e As LongLong, p As LongLong, d As Object
    mTable(0) = AddressOf SiteQuery: mTable(1) = AddressOf SiteCount: mTable(2) = AddressOf SiteCount: mTable(3) = AddressOf SiteNone
    mTable(4) = AddressOf SiteNone4: mTable(5) = AddressOf SiteNone: mTable(6) = AddressOf SiteOk: mTable(7) = AddressOf SiteOk
    mTable(8) = AddressOf SiteOk: mTable(9) = AddressOf SiteOk: mTable(10) = AddressOf SiteOk
    mSite = VarPtr(mTable(0))
    c.A = &H11CF5B07B54F3741^: c.B = &HE8554A00AA00B0A4^
    If IsJava Then c.A = &H11CF6AC0F414C260^: c.B = &H58BBBB00AA00D1B6^
    i.A = &H11CFA4F9BB1A2AE1^: i.B = &H64D02C5F8000208F^
    Must "the engine", CoCreateInstance(c, 0, 1, i, e)
    i.A = &H480EE1EEC7EF7658^: i.B = &H176DD7B42CD5EA97^
    Must "QueryInterface", Slot(e, 0, VarPtr(i), VarPtr(p))
    Must "SetScriptSite", Slot(e, 3, VarPtr(mSite))
    Must "InitNew", Slot(p, 3)
    Must "ParseScriptText", Slot(p, 5, StrPtr(Text), 0^, 0^, 0^, 0^, 0&, 2&, 0^, 0^)
    Must "SetScriptState", Slot(e, 5, 2&)
    Must "GetScriptDispatch", Slot(e, 10, 0^, VarPtr(d))
    Set RunScript = d
End Function

Private Function SiteQuery(ByVal This As LongLong, ByRef Iid As GuidParts, ByRef Out As LongLong) As Long
    ' IUnknown or IActiveScriptSite
    If Iid.A = 0 Or Iid.A = &H11CFA42BDB01A1E3^ Then Out = This Else Out = 0: SiteQuery = &H80004002
End Function
Private Function SiteCount(ByVal This As LongLong) As Long
    SiteCount = 2
End Function
Private Function SiteNone(ByVal This As LongLong, ByVal A As LongLong) As Long
    SiteNone = &H80004001
End Function
Private Function SiteNone4(ByVal This As LongLong, ByVal A As LongLong, ByVal B As Long, ByVal C As LongLong, ByVal D As LongLong) As Long
    SiteNone4 = &H8002802B
End Function
Private Function SiteOk(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
End Function
