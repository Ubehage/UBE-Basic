VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Screen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "ActiveControl ActiveForm FontCount Fonts Height Width"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "All"
Attribute VB_Ext_KEY = "Homes", "-"
' The primary screen and what is active on it (vb6-lang/24-app-and-globals.md "Screen object").
Option Explicit

Private mFonts() As String        ' the fonts' names, asked for once, and again when a form heard of new ones
Private mFontCount As Long
Private mTurn As Long

Public Property Get Width() As Single
    Width = ScreenSize(0)
End Property

Public Property Get Height() As Single
    Height = ScreenSize(1)
End Property

Public Property Get TwipsPerPixelX() As Single
    TwipsPerPixelX = 1440 / ScreenDpi()
End Property

Public Property Get TwipsPerPixelY() As Single
    TwipsPerPixelY = 1440 / ScreenDpi()
End Property

' The names of the fonts, from 0; "" for one that there is not.
Public Property Get Fonts(ByVal Index As Long) As String
    If mFontCount = 0 Or mTurn <> FontTurn Then ListFonts
    If Index >= 0 And Index < mFontCount Then Fonts = mFonts(Index)
End Property

Public Property Get FontCount() As Long
    If mFontCount = 0 Or mTurn <> FontTurn Then ListFonts
    FontCount = mFontCount
End Property

Private Sub ListFonts()
    Dim dc As LongLong
    mTurn = FontTurn
    dc = Win32.GetDC(0)
    mFontCount = FontsOf(dc, mFonts)
    Win32.ReleaseDC 0, dc
End Sub

' The program's form that is active or was so last, and its control with the focus; Nothing when there is none.
#If GtkControls Then
Public Property Get ActiveForm() As Object
    Set ActiveForm = GtkOrOther(FormWithFocus())
End Property

Public Property Get ActiveControl() As Object
    Set ActiveControl = GtkOrOtherControl(FormWithFocus())
End Property
#Else
Public Property Get ActiveForm() As Form
    Set ActiveForm = FormWithFocus()
End Property

Public Property Get ActiveControl() As Control
    Dim f As Form
    Set f = FormWithFocus()
    ' (a minimised form shows none)
    If f Is Nothing Then Exit Property
    If f.WindowState <> vbMinimized Then Set ActiveControl = f.ActiveControl
End Property
#End If

Public Property Get MousePointer() As Integer
    MousePointer = ScreenPointer
End Property

Public Property Let MousePointer(ByVal NewPointer As Integer)
    If (NewPointer < 0 Or NewPointer > 15) And NewPointer <> 99 Then RaiseNumber 380
    ScreenPointer = NewPointer
    If ProjectCarried Then ScreenPointed Else ShowPointer
#If GtkControls Then
    GtkPointers
#End If
End Property

Public Property Get MouseIcon() As StdPicture
    If ProjectCarried Then
        Set MouseIcon = ScreenIconNow()
        If MouseIcon Is Nothing Then Set MouseIcon = NoPicture()
        Exit Property
    End If
    If ScreenIcon Is Nothing Then Set ScreenIcon = NoPicture()
    Set MouseIcon = ScreenIcon
End Property

Public Property Set MouseIcon(ByVal NewIcon As StdPicture)
    If ProjectCarried Then
        PutScreenIcon IconOrNone(NewIcon)
        ScreenPointed
#If GtkControls Then
        GtkPointers
#End If
        Exit Property
    End If
    Set ScreenIcon = IconOrNone(NewIcon)
    ShowPointer
#If GtkControls Then
    GtkPointers
#End If
End Property

Public Property Let MouseIcon(ByVal NewIcon As StdPicture)
    Set MouseIcon = NewIcon
End Property
