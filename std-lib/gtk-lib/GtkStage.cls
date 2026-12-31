VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkStage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The form that the controls of GTK stand on which the IDE's designer shows (GtkSpot.cls). GTK draws only what is shown: so it is shown, where nobody sees
' it. All controls are in its corner, one over the other: each has a picture of its own.
Option Explicit
Inherits GtkForm

Private mStale As Boolean         ' something was changed that GTK has not drawn yet

Friend Sub Raise()
    Ready
    gtk_window_set_decorated Widget, 0
    gtk_window_set_default_size Widget, 200, 100
    gtk_widget_realize Widget
    GtkSys.HideStage Widget
    gtk_widget_set_visible Widget, 1
    GtkSys.HideStage Widget
    mStale = True
End Sub

' (A GtkShape draws only what is inside this.)
Friend Sub AreaPixels(ByRef Wide As Long, ByRef High As Long)
    Wide = 16384: High = 16384
End Sub

Friend Sub Changed()
    mStale = True
End Sub

' GTK draws all that was changed. False: it did not in half a second.
Friend Function Settled() As Boolean
    Dim clock As LongLong, ends As LongLong, first As LongLong, last As LongLong, n As LongLong, k As Long
    Settled = True
    If Not mStale Then Exit Function
    clock = gtk_widget_get_frame_clock(Widget)
    first = gdk_frame_clock_get_frame_counter(clock)
    last = first
    ends = SysMilliseconds() + 500
    gtk_widget_queue_draw Area
    Do
        GtkSys.GuestTurn
        n = gdk_frame_clock_get_frame_counter(clock)
        ' (what is drawn with the Canvas is a texture only at the first one)
        If n >= first + 3 Then mStale = False: Exit Function
        If n <> last Then last = n: gtk_widget_queue_draw Area
        If SysMilliseconds() >= ends Then Settled = False: Exit Function
        k = 0
        k = SysWaitWhile(VarPtr(k), 0, 1)
    Loop
End Function

' How a control looks on a form of the color Under: Wide by High pixels, 32 bits each, the lowest row first.
Friend Sub LookOf(ByVal Cell As LongLong, ByVal Wide As Long, ByVal High As Long, ByVal Under As Long, b() As Byte)
    Dim p As LongLong, s As LongLong, t As LongLong, r(0 To 3) As Single, top() As Long, c As Long, x As Long, y As Long, v As Long, k As Long, at As LongLong, from As Long
    ReDim top(0 To CLngLng(Wide) * High - 1)
    p = gtk_widget_paintable_new(Cell)
    s = gtk_snapshot_new()
    gdk_paintable_snapshot p, s, gdk_paintable_get_intrinsic_width(p) * GtkSys.GtkScale(), gdk_paintable_get_intrinsic_height(p) * GtkSys.GtkScale()
    g_object_unref p
    s = gtk_snapshot_free_to_node(s)
    If s <> 0 Then                                                   ' (0: there is nothing to be seen)
        r(2) = Wide: r(3) = High
        t = gsk_renderer_render_texture(gtk_native_get_renderer(Widget), s, VarPtr(r(0)))
        gsk_render_node_unref s
        If gdk_texture_get_width(t) = Wide And gdk_texture_get_height(t) = High Then gdk_texture_download t, VarPtr(top(0)), Wide * 4^
        g_object_unref t
    End If
    ' (a pixel is blue, green, red, each times the last one, how solid it is)
    c = (Under And 255) * 65536 Or (Under And 65280) Or ((Under \ 65536) And 255)
    ReDim b(0 To CLngLng(Wide) * High * 4 - 1)
    at = VarPtr(b(0))
    For y = High - 1 To 0 Step -1
        from = y * Wide
        For x = from To from + Wide - 1
            v = top(x)
            If v = 0 Then
                v = c
            ElseIf (v And &HFF000000) <> &HFF000000 Then
                k = 255 - (((v And &HFF000000) \ &H1000000) And 255)
                v = (v And &HFFFFFF) + ((c And 255) * k + 127) \ 255 + ((((c \ 256) And 255) * k + 127) \ 255) * 256 + ((((c \ 65536) And 255) * k + 127) \ 255) * 65536
            End If
            MemLong(at) = v Or &HFF000000
            at = at + 4
        Next
    Next
End Sub
