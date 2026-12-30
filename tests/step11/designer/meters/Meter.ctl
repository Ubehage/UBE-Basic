VERSION 5.00
Begin VB.UserControl Meter 
   Alignable       =   -1  'True
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000005&
   ClientHeight    =   495
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2700
   PropertyPages   =   "Meter.ctx":0000
   ScaleHeight     =   33
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   180
   ToolboxBitmap   =   "Meter.ctx":002F
End
Attribute VB_Name = "Meter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A bar that shows a value between 0 and 100. In the designer it says so in a corner.
Option Explicit

Public Enum MeterEdges
    meNone = 0
    meLine = 1
End Enum

Public Event Changed()

Private mValue As Long, mBarColor As OLE_COLOR, mEdge As MeterEdges, mCaption As String

Public Property Get Value() As Long
Attribute Value.VB_Description = "How far the bar goes, 0 to 100."
Attribute Value.VB_ProcData.VB_Invoke_Property = "MeterPage;Data"
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    If NewValue < 0 Or NewValue > 100 Then Err.Raise 380
    mValue = NewValue
    PropertyChanged "Value"
    ShowIt
    RaiseEvent Changed
End Property

Public Property Get BarColor() As OLE_COLOR
Attribute BarColor.VB_Description = "The colour of the bar."
    BarColor = mBarColor
End Property

Public Property Let BarColor(ByVal NewColor As OLE_COLOR)
    mBarColor = NewColor
    PropertyChanged "BarColor"
    ShowIt
End Property

Public Property Get Edge() As MeterEdges
Attribute Edge.VB_Description = "Whether a line stands around the control."
    Edge = mEdge
End Property

Public Property Let Edge(ByVal NewEdge As MeterEdges)
    mEdge = NewEdge
    PropertyChanged "Edge"
    ShowIt
End Property

Public Property Get Caption() As String
Attribute Caption.VB_Description = "The text on the bar."
    Caption = mCaption
End Property

Public Property Let Caption(ByVal NewCaption As String)
    mCaption = NewCaption
    PropertyChanged "Caption"
    ShowIt
End Property

Public Property Get Font() As StdFont
Attribute Font.VB_Description = "The font of the text."
    Set Font = UserControl.Font
End Property

Public Property Set Font(ByVal NewFont As StdFont)
    Set UserControl.Font = NewFont
    PropertyChanged "Font"
    ShowIt
End Property

Private Sub UserControl_InitProperties()
    mValue = 40: mBarColor = &HC8A050: mEdge = meLine: mCaption = Ambient.DisplayName
    ShowIt
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    mValue = PropBag.ReadProperty("Value", 40)
    mBarColor = PropBag.ReadProperty("BarColor", &HC8A050)
    mEdge = PropBag.ReadProperty("Edge", meLine)
    mCaption = PropBag.ReadProperty("Caption", "")
    Set UserControl.Font = PropBag.ReadProperty("Font", Ambient.Font)
    ShowIt
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Value", mValue, 40
    PropBag.WriteProperty "BarColor", mBarColor, &HC8A050
    PropBag.WriteProperty "Edge", mEdge, meLine
    PropBag.WriteProperty "Caption", mCaption, ""
    PropBag.WriteProperty "Font", UserControl.Font, Ambient.Font
End Sub

Private Sub UserControl_Resize()
    ShowIt
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= 0 And X <= ScaleWidth And ScaleWidth > 0 Then Value = X * 100 \ ScaleWidth
End Sub

Private Sub ShowIt()
    Dim s As String
    Cls
    Line (0, 0)-(ScaleWidth * mValue / 100, ScaleHeight), mBarColor, BF
    If mEdge = meLine Then Line (0, 0)-(ScaleWidth - 1, ScaleHeight - 1), vbBlack, B
    s = mCaption & " " & mValue & " %"
    CurrentX = (ScaleWidth - TextWidth(s)) / 2: CurrentY = (ScaleHeight - TextHeight(s)) / 2
    Print s
    If Not Ambient.UserMode Then Line (ScaleWidth - 7, 2)-(ScaleWidth - 3, 6), vbRed, BF
End Sub
