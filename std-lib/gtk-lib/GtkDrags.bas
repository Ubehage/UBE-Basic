Attribute VB_Name = "GtkDrags"
' Drag and drop inside the program, between the controls of GTK's forms (Drags.bas does it for the other set). While a button is held, GTK tells all of the mouse
' to the widget that was pressed; GtkVisual gives that to DragMouse as long as something is dragged. The pointer shows it: DragIcon, or a hand that holds.
Option Explicit

Public GtkDragging As LongLong    ' the control that is dragged, 0: none
Private mTarget As LongLong       ' what the mouse is over, or 0
Private mHeld As LongLong         ' what shows the pointer: that has the mouse
Private mX As Single              ' the place there that its last event told
Private mY As Single
Private mPixX As Double           ' and in the form's units, to know whether the mouse moved
Private mPixY As Double

Public Sub GtkDragStart(ByVal Source As GtkControl, ByVal Held As LongLong)
    GtkDragEnd
    If Source.FormOf() Is Nothing Or Source.Widget = 0 Then Exit Sub
    GtkDragging = ObjPtr(Source)
    mTarget = GtkDragging
    mHeld = Held
    PlaceOf Source, mX, mY
    ShowPointers
    Source.RaiseDragOver Source, mX, mY, 0
End Sub

Public Sub GtkDragEnd()
    Dim v As GtkVisual
    If GtkDragging = 0 Then Exit Sub
    GtkDragging = 0
    mTarget = 0
    Set v = GtkAt(mHeld)
    mHeld = 0
    If Not v Is Nothing Then v.PutPointer
End Sub

' A control or a form goes.
Public Sub GtkDragLeaves(ByVal Address As LongLong)
    If GtkDragging = 0 Then Exit Sub
    If mHeld = Address Then mHeld = 0
    If GtkDragging = Address Then GtkDragEnd
    If mTarget = Address Then mTarget = 0
End Sub

' The mouse moved, or a button went up.
Public Sub GtkDragMouse(ByVal What As GtkSignals)
    If What = sgMove Then Follow
    If What = sgRelease Then GtkDropHere
End Sub

' Where the mouse is on the widget; False: not on it.
Private Function OnWidget(ByVal Widget As LongLong, ByRef X As Double, ByRef Y As Double) As Boolean
    Dim n As LongLong, a As Double, b As Double, k As Long
    n = gtk_widget_get_native(Widget)
    If n = 0 Then Exit Function
    gdk_surface_get_device_position gtk_native_get_surface(n), gdk_seat_get_pointer(gdk_display_get_default_seat(gdk_display_get_default())), VarPtr(X), VarPtr(Y), 0
    gtk_native_get_surface_transform n, VarPtr(a), VarPtr(b)
    k = gtk_widget_translate_coordinates(n, Widget, X - a, Y - b, VarPtr(X), VarPtr(Y))
    OnWidget = X >= 0 And Y >= 0 And X < gtk_widget_get_width(Widget) And Y < gtk_widget_get_height(Widget)
End Function

Private Sub PlaceOf(ByVal Target As GtkVisual, ByRef X As Single, ByRef Y As Single)
    Dim px As Double, py As Double
    Dim w As LongLong, on1 As Boolean
    w = Target.Place
    If w = 0 Then w = Target.Area
    on1 = OnWidget(w, px, py)
    X = Target.MouseX(px): Y = Target.MouseY(py)
End Sub

' The control or form below the mouse. The active form comes first, as it is the one in front.
Private Function Beneath() As GtkVisual
    Dim f As GtkForm, x As Double, y As Double
    Set f = GtkFormAt(GtkActive)
    If Not f Is Nothing Then If OnWidget(f.Area, x, y) Then Set Beneath = OwnerOf(gtk_widget_pick(f.Area, x, y, 0))
    mPixX = x: mPixY = y
    If Not Beneath Is Nothing Then Exit Function
    For Each f In GtkForms
        If f.IsLoaded Then
            If gtk_widget_get_visible(f.Widget) <> 0 Then
                If OnWidget(f.Area, x, y) Then Set Beneath = OwnerOf(gtk_widget_pick(f.Area, x, y, 0)): Exit Function
            End If
        End If
    Next
End Function

Private Sub Follow()
    Dim v As GtkVisual, s As GtkControl, old As GtkVisual, x As Single, y As Single, px As Double, py As Double
    px = mPixX: py = mPixY
    Set v = Beneath()
    Set s = GtkControlAt(GtkDragging)
    If ObjPtr(v) = mTarget Then
        If v Is Nothing Or (px = mPixX And py = mPixY) Then Exit Sub
        PlaceOf v, mX, mY
        v.RaiseDragOver s, mX, mY, 2
        Exit Sub
    End If
    Set old = GtkAt(mTarget): x = mX: y = mY
    mTarget = ObjPtr(v)
    If Not v Is Nothing Then PlaceOf v, mX, mY
    ShowPointers
    If Not old Is Nothing Then old.RaiseDragOver s, x, y, 1
    ' (the event may have ended it, or begun another)
    If GtkDragging <> ObjPtr(s) Or v Is Nothing Or mTarget <> ObjPtr(v) Then Exit Sub
    v.RaiseDragOver s, mX, mY, 0
End Sub

' It falls where it is. (All is over before the event, which may show a message box.)
Public Sub GtkDropHere()
    Dim s As GtkControl, v As GtkVisual, x As Single, y As Single
    If GtkDragging = 0 Then Exit Sub
    Set s = GtkControlAt(GtkDragging): Set v = GtkAt(mTarget): x = mX: y = mY
    GtkDragEnd
    If Not v Is Nothing Then v.RaiseDragDrop s, x, y
End Sub

Private Sub ShowPointers()
    Dim c As LongLong, t As LongLong, i As StdPicture, v As GtkVisual
    Set v = GtkAt(mHeld)
    If v Is Nothing Then Exit Sub
    Set i = GtkControlAt(GtkDragging).DragPicture
    If mTarget = 0 Then
        c = gdk_cursor_new_from_name(U("not-allowed"), 0)
    Else
        If Not i Is Nothing Then t = TextureOfPicture(i, i.PixW, i.PixH)
        If t <> 0 Then
            c = gdk_cursor_new_from_texture(t, i.PixW \ 2, i.PixH \ 2, 0)
            g_object_unref t
        Else
            c = gdk_cursor_new_from_name(U("grabbing"), 0)
        End If
    End If
    gtk_widget_set_cursor v.Widget, c
    If v.InkWidget <> 0 Then gtk_widget_set_cursor v.InkWidget, c
    If c <> 0 Then g_object_unref c
End Sub
