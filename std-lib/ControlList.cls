VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ControlList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "All"
' The Controls of a form: by number from 0 or by name; a control array by its name. Controls can come and go in it.
Option Explicit

Private mForm As LongLong

Friend Sub Start(ByVal Form As LongLong)
    mForm = Form
End Sub

Private Function Owner() As Form
    Set Owner = FormObject(mForm)
    Owner.Ready
End Function

Public Property Get Item(ByVal Index As Variant) As Object
Attribute Item.VB_UserMemId = 0
Attribute Item.VB_Ext_KEY = "Index", "344"
    Dim f As Form, i As Long
    Set f = Owner()
    If VarType(Index) = vbString Then
        Set Item = f.ArrayNamed(Index)
        If Item Is Nothing Then Set Item = f.ControlNamed(Index)
        If Item Is Nothing Then FormError 730, Index
        Exit Property
    End If
    i = Index
    If i < 0 Or i >= f.Items.Count Then RaiseNumber 9
    Set Item = f.Items.At(i + 1)
End Property

Public Property Get Count() As Long
Attribute Count.VB_Ext_KEY = "Index", "450"
Attribute Count.VB_Ext_KEY = "Let", "380"
    Count = Owner().Items.Count
End Property

' A new control of the class ProgID (VB.CommandButton ...), not visible yet, on the form or on Container.
Public Function Add(ByVal ProgID As String, ByVal Name As String, Optional ByVal Container As Object) As Object
    Dim f As Form, c As Control, box As Visual
    Set f = Owner()
    Set c = NewControl(ProgID)
    If c Is Nothing And LCase$(ProgID) = "vb.menu" Then FormError 720, "Menu"
    If c Is Nothing Then Err.Raise 711, , "Invalid class string." & vbLf & "Looking for object with ProgID: " & ProgID
    If Name = "" Then FormError 728, Name
    If Not f.ControlNamed(Name) Is Nothing Or Not f.ArrayNamed(Name) Is Nothing Then FormError 727, Name
    Set box = f
    If Not Container Is Nothing Then
        If Not TypeOf Container Is Visual Then FormError 425
        Set box = Container
        box.Ready
        If Not box.IsContainer Then FormError 721, TypeName(Container)
        If Not box.FormOf() Is f Then FormError 425
    End If
    If box Is f Then If Not f.Takes(c) Then FormError 726, TypeName(c)
    c.ByCode = True
    c.Attach box, Name
    c.StartSize
    c.Built
    Set Add = c
End Function

' Takes a control away that Add made: by name, or the control itself.
Public Sub Remove(ByVal Control As Variant)
    Dim f As Form, c As Control
    Set f = Owner()
    If IsObject(Control) Then
        If Not TypeOf Control Is Control Then FormError 729
        Set c = Control
        c.Ready
    ElseIf VarType(Control) = vbString Then
        If Not f.ArrayNamed(Control) Is Nothing Then FormError 729
        Set c = f.ControlNamed(Control)
        If c Is Nothing Then FormError 730, Control
    Else
        FormError 729
    End If
    If c.ElementIndex >= 0 Or Not c.ByCode Then FormError 729
    f.DropControl c
End Sub

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(Owner().Items)
End Function
