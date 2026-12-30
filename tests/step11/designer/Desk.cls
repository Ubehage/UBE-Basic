VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Desk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Answers what the designer asks.
Option Explicit

Public WithEvents Design As Designer
Public WantArray As Boolean
Public Asked As Long
Public Changes As Long
Public Lives As Boolean             ' it plays a live control:
Public Said As String               ' that was asked for this
Private mValue As Long

Private Sub Class_Initialize()
    Set Design = New Designer
End Sub

Private Sub Design_Asking(ByVal Name As String, Yes As Boolean)
    Asked = Asked + 1
    Yes = WantArray
End Sub

Private Sub Design_OwnSet(ByVal It As FormItem, ByVal Name As String, ByVal Value As Variant, Taken As Boolean, Problem As String)
    Dim a As PropertyBag, f As StdFont
    If Not Lives Then Exit Sub
    Set a = New PropertyBag
    If Name = "Font" Then
        Set f = Value
        Said = "Font=" & f.Name & " " & f.Size
        a.WriteProperty "o:Font", f: a.WriteProperty "p:Font", f
    Else
        Said = Name & "=" & Value
        If Name = "Value" Then If Value > 100 Then Problem = "Invalid property value (" & Value & ")": Exit Sub
        If Name = "Value" Then mValue = Value
    End If
    a.WriteProperty "o:Value", mValue: a.WriteProperty "o:Caption", "Fuel ""\""": a.WriteProperty "o:Flat", True
    a.WriteProperty "p:Value", mValue: a.WriteProperty "p:Edge", 1&: a.WriteProperty "p:BarColor", &HC8A050
    a.WriteProperty "names", "Value|Caption|Flat" & IIf(Name = "Font", "|Font", "")
    Design.WriteOwn It, a
    Taken = True
End Sub

Private Sub Design_Changed()
    Changes = Changes + 1
End Sub
