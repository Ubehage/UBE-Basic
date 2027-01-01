VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkControlList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "All"
' The Controls of a form that GTK draws: by number from 0 or by name; a control array by its name.
Option Explicit

Private mForm As LongLong

Friend Property Get FormAddress() As LongLong
    FormAddress = mForm
End Property

Friend Sub Start(ByVal Form As LongLong)
    mForm = Form
End Sub

Private Function Owner() As GtkForm
    Set Owner = GtkFormAt(mForm)
    Owner.Ready
End Function

Public Property Get Item(ByVal Index As Variant) As Object
Attribute Item.VB_UserMemId = 0
    Dim f As GtkForm, i As Long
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
    Count = Owner().Items.Count
End Property

' A new control of the class ProgID (VB.GtkCommandButton ...), not visible yet, on the form or on Container.
Public Function Add(ByVal ProgID As String, ByVal Name As String, Optional ByVal Container As Object) As Object
    Dim f As GtkForm, c As GtkControl, box As GtkVisual
    Set f = Owner()
    Set c = NewGtkControl(ProgID)
    If c Is Nothing Then Err.Raise 711, , "Invalid class string." & vbLf & "Looking for object with ProgID: " & ProgID
    If Name = "" Then FormError 728, Name
    If Not f.ControlNamed(Name) Is Nothing Or Not f.ArrayNamed(Name) Is Nothing Then FormError 727, Name
    Set box = f
    If Not Container Is Nothing Then
        If Not TypeOf Container Is GtkVisual Then FormError 425
        Set box = Container
        box.Ready
        If Not box.IsContainer Then FormError 721, TypeName(Container)
        If Not box.FormOf() Is f Then FormError 425
    End If
    c.ByCode = True
    c.Attach box, Name
    c.StartSize
    c.Built
    Set Add = c
End Function

' Takes a control away that Add made: by name, or the control itself.
Public Sub Remove(ByVal Control As Variant)
    Dim f As GtkForm, c As GtkControl
    Set f = Owner()
    If IsObject(Control) Then
        If Not TypeOf Control Is GtkControl Then FormError 729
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
