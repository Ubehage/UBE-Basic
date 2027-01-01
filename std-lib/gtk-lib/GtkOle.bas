Attribute VB_Name = "GtkOle"
' OLE drag and drop of the forms and controls that GTK draws. OleCarry.bas and OleDrag.bas do it for them too: a GtkOleFace stands there for each. So they give and
' take the same data as the other set, in the program and between programs, in the same order of events. GTK's own drag and drop is not used: it tells
' what there is only later, and a program asks for it in the event. Here is what is different: where they are, their pointer, and the mark where something would go.
' The first member of a program that has to do with it sets GtkDrags.GtkOleProc.
Option Explicit

Private mHeld As LongLong         ' what shows the pointer while this program drags from one of them: that has the mouse
Private mHeldForm As LongLong
Private mKept As GtkVisual        ' that one, so that it is there at the end

' GtkDrags.GtkOleProc. What 1: the window Handle takes what is dropped from now on; 2: the control at the address Handle is dragged by itself (OLEDragMode 1).
Public Function GtkOleWork(ByVal What As Long, ByVal Handle As LongLong) As Long
    Dim held As Variant, may As Long, c As GtkControl
    If What = 2 Then
        Set c = GtkControlAt(Handle)
        c.TakePend held, may
        GtkOleGo c, held, may
        Exit Function
    End If
#If Win32 Then
    GtkSys.NoDrops Handle
    Handle = OleDrag.OleMessage(Handle, 1, 0, 0)
#Else
    Handle = OleDrag.OleMessage(Handle, 3, 0, 0)
#End If
End Function

' OLEDrag of V (Held is Empty), or V is an automatic source and has Held.
Public Sub GtkOleGo(ByVal V As GtkVisual, ByVal Held As Variant, ByVal Allowed As Long)
    Dim f As LongLong
    f = OleDrag.OleMessage(0, 0, 0, 0)                               ' (its start)
    If GtkDragging <> 0 Then GtkDragEnd
    DragCarry V.Face(), Held, Allowed
End Sub

' DragCarry: From is about to be dragged. The mouse button that holds it (MK_...), or 0.
Public Function GtkCarryBegins(ByVal From As GtkOleFace) As Long
    GtkCarries = GtkCarries + 1
    GtkCarrying = True: GtkEscaped = False
    mHeld = GtkPressed
    If mHeld = 0 Then mHeld = ObjPtr(From.Owner)
    Set mKept = GtkAt(mHeld)
    mHeldForm = ObjPtr(mKept.FormOf())
    GtkCarryBegins = GtkSys.HeldButton()
End Function

Public Sub GtkCarryEnds(ByVal Button As Long)
    Dim v As GtkVisual, f As GtkForm, pressed As Boolean
    GtkCarrying = False
    pressed = GtkPressed <> 0
    GtkPressed = 0
    GtkAtePress = True: GtkPresses = 0
    If IsFormThere(mHeldForm) Then
        Set v = GtkAt(mHeld): Set f = GtkFormAt(mHeldForm)
        If Not v.FormOf() Is Nothing Then v.PutPointer
        ' (what heard the press waits for the button to go up, and may never hear of it: then it would not hear the next press)
        If pressed And v.Widget <> 0 Then gtk_event_controller_reset GtkHeard
        If Button <> 0 Then GtkCarried = GtkSys.ButtonLost(f.Handle, Button)
    End If
    ' (Esc: it is still down)
    If GtkSys.HeldButton() <> 0 Then GtkCarried = GtkCarried + 1
    mHeld = 0: mHeldForm = 0
    Set mKept = Nothing
End Sub

Private Function IsFormThere(ByVal Address As LongLong) As Boolean
    Dim f As GtkForm
    For Each f In GtkForms
        If ObjPtr(f) = Address Then IsFormThere = True: Exit Function
    Next
End Function

' ---- where the mouse is

' One of the program's windows.
Public Function GtkFormOfWindow(ByVal Handle As LongLong) As GtkForm
    Dim f As GtkForm
    If Handle = 0 Or GtkForms Is Nothing Then Exit Function
    For Each f In GtkForms
        If f.Handle = Handle Then Set GtkFormOfWindow = f: Exit Function
    Next
End Function

' A place of the screen in pixels as one on V, in GTK's units. False: it is not on the area of its form.
Public Function ToVisual(ByVal V As GtkVisual, ByVal Px As Long, ByVal Py As Long, ByRef X As Double, ByRef Y As Double) As Boolean
    Dim f As GtkForm, w As LongLong
    Set f = V.FormOf()
    If f Is Nothing Then Exit Function
    w = V.Place
    If w = 0 Or V.IsContainer Then w = V.Area
    ToVisual = OnTarget(f, w, Px, Py, X, Y)
End Function

Private Function OnTarget(ByVal F As GtkForm, ByVal Target As LongLong, ByVal Px As Long, ByVal Py As Long, ByRef X As Double, ByRef Y As Double) As Boolean
    Dim a As Double, b As Double, k As Long, s As Double
    GtkSys.ToClient F.Handle, Px, Py
    s = WindowScale(F.Widget)
    gtk_native_get_surface_transform F.Widget, VarPtr(a), VarPtr(b)
    k = gtk_widget_translate_coordinates(F.Widget, Target, Px / s - a, Py / s - b, VarPtr(X), VarPtr(Y))
    OnTarget = X >= 0 And Y >= 0 And X < gtk_widget_get_width(Target) And Y < gtk_widget_get_height(Target)
End Function

' The form or control at a place of the screen; none while its form waits for another one.
Public Function GtkFaceAt(ByVal Px As Long, ByVal Py As Long) As GtkOleFace
    Dim f As GtkForm, x As Double, y As Double, v As GtkVisual
    If GtkForms Is Nothing Then Exit Function                ' (GTK may not be loaded)
    Set f = GtkFormOfWindow(GtkSys.TopWindowAt(Px, Py))
    If f Is Nothing Then Exit Function
    If Not f.CanBeUsed Then Exit Function
    If Not OnTarget(f, f.Area, Px, Py, x, y) Then Exit Function
    Set v = OwnerOf(gtk_widget_pick(f.Area, x, y, 0))
    If Not v Is Nothing Then Set GtkFaceAt = v.Face()
End Function

' ---- the pointer, where the system does not show one of its own (Linux)

' Effect: 0 nothing would be done with it, 1 a copy, 2 it goes there, 3 a link.
Public Sub GtkOlePointer(ByVal Effect As Long)
    ShowPointer gdk_cursor_new_from_name(U(Choose(Effect + 1, "no-drop", "copy", "move", "alias")), 0)
End Sub

' The program's own.
Public Sub GtkOwnPointer(ByVal Pointer As Long, ByVal Icon As StdPicture)
    Dim c As LongLong
    If Pointer = 99 Then c = PointerOf(Icon)
    If c = 0 Then c = gdk_cursor_new_from_name(U(PointerName(Pointer)), 0)
    ShowPointer c
End Sub

Private Sub ShowPointer(ByVal Cursor As LongLong)
    Dim v As GtkVisual
    If IsFormThere(mHeldForm) Then
        Set v = GtkAt(mHeld)
        If v.Widget <> 0 Then
            gtk_widget_set_cursor v.Widget, Cursor
            If v.InkWidget <> 0 Then gtk_widget_set_cursor v.InkWidget, Cursor
        End If
    End If
    If Cursor <> 0 Then g_object_unref Cursor
End Sub

' ---- places in a line of text (GtkText in a GtkEntry). GTK tells only where the place between two characters is

Private Function EdgeOf(ByVal Text As LongLong, ByVal At As Long) As Double
    Dim r(0 To 3) As Single
    gtk_text_compute_cursor_extents Text, At, VarPtr(r(0)), 0
    EdgeOf = r(0)
End Function

' The place between two characters nearest to X; Whole: the character there, -1 for none. X and Y are places on From.
Public Function EntryAt(ByVal Entry As LongLong, ByVal From As LongLong, ByVal X As Double, ByVal Y As Double, ByVal Count As Long, ByVal Whole As Boolean) As Long
    Dim t As LongLong, a As Long, b As Long, m As Long, k As Long
    t = gtk_editable_get_delegate(Entry)
    k = gtk_widget_translate_coordinates(From, t, X, Y, VarPtr(X), VarPtr(Y))
    b = Count
    Do While a < b
        m = (a + b + 1) \ 2
        If EdgeOf(t, m) <= X Then a = m Else b = m - 1
    Loop
    If Whole Then
        If a >= Count Or X < EdgeOf(t, 0) Then a = -1
    ElseIf a < Count Then
        If X - EdgeOf(t, a) > EdgeOf(t, a + 1) - X Then a = a + 1
    End If
    EntryAt = a
End Function

' The bar between two characters shows where the text would go.
Public Sub MarkEntry(ByVal Entry As LongLong, ByVal Cell As LongLong, ByVal At As Long)
    Dim r(0 To 3) As Single, t As LongLong, x As Double, y As Double, k As Long
    t = gtk_editable_get_delegate(Entry)
    gtk_text_compute_cursor_extents t, At, VarPtr(r(0)), 0
    k = gtk_widget_translate_coordinates(t, Cell, r(0), r(1), VarPtr(x), VarPtr(y))
    GtkShowMark Cell, x, y, 1, r(3), False
End Sub

' ---- what is done with it (OLEDropMode 2): Move, or Copy with Ctrl or when only that is allowed

Public Function EffectFor(ByVal Keys As Long, ByVal May As Long) As Long
    If ((Keys And 8) <> 0 And (May And 1) <> 0) Or (May And 2) = 0 Then EffectFor = May And 1 Else EffectFor = 2
End Function

' The best kind of picture that there is, or 0.
Public Function PictureThere(ByVal D As DataObject) As Long
    If D.Has(14) Then PictureThere = 14
    If D.Has(3) Then PictureThere = 3
    If D.Has(2) Then PictureThere = 2
    If D.Has(8) Then PictureThere = 8
End Function
