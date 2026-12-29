Attribute VB_Name = "GdiHandles"
' The handles of GDI's objects. A handle is a number: the low 18 bits are a place in a table, the 13 above them count how often the place was used, so an
' old handle is known as one for a long time. It is positive, fits in a Long, and is never as small as a system color's number.
' The table grows in chunks that never move or go away. So looking a handle up takes no lock; making and freeing one does. A place cannot be freed
' while a thread is just taking its object (H_READERS).
Option Explicit

Private Const PLACES As Long = 262144
Private Const CHUNK As Long = 1024
Private Const SPARE As Long = 1000         ' so many free places are kept before the oldest is used again

Private Const H_THING As Long = 0          ' LongLong: the object; the handle has one reference of it
Private Const H_HANDLE As Long = 8         ' Long: the handle that is valid here, 0 for none
Private Const H_READERS As Long = 12       ' Long: how many threads are taking the object now
Private Const H_LAST As Long = 16          ' Long: the last handle here
Private Const H_NEXT As Long = 20          ' Long: the free place after this one
Private Const H_SIZE As Long = 24

Private mLock As LongLong                  ' guards what follows
Private mChunk(0 To 255) As LongLong       ' (read without it)
Private mUsed As Long                      ' how many places were ever used
Private mFree As Long                      ' how many of them are free, the first and the last
Private mFirst As Long
Private mLast As Long

Private Function PlaceAt(ByVal I As Long) As LongLong
    PlaceAt = mChunk(I \ CHUNK) + (I And CHUNK - 1) * CLngLng(H_SIZE)
End Function

' The object of a handle, Nothing for 0, an old one, and what never was one.
Public Function ThingAt(ByVal Handle As LongLong) As GdiThing
    Dim t As GdiThing, p As LongLong, n As Long
    If Handle < PLACES Or Handle > 2147483647 Then Exit Function
    p = mChunk((Handle And PLACES - 1) \ CHUNK)
    If p = 0 Then Exit Function
    p = p + (Handle And CHUNK - 1) * H_SIZE
    n = AtomicAdd(MemLong(p + H_READERS), 1)
    If MemLong(p + H_HANDLE) = Handle Then
        MemLongLong(VarPtr(t)) = MemLongLong(p + H_THING)              ' borrowed
        Set ThingAt = t
        MemLongLong(VarPtr(t)) = 0
    End If
    n = AtomicAdd(MemLong(p + H_READERS), -1)
End Function

' The handle of an object, made when it has none. 0: there are too many.
Public Function GdiHandle(ByVal T As GdiThing) As LongLong
    Dim i As Long, p As LongLong, n As Long
    If T.Handle <> 0 Then GdiHandle = T.Handle: Exit Function
    SysLockEnter mLock
    If mFree > SPARE Or mUsed = PLACES And mFree > 0 Then
        i = mFirst: p = PlaceAt(i)
        mFirst = MemLong(p + H_NEXT): mFree = mFree - 1
        n = MemLong(p + H_LAST) \ PLACES + 1
        If n > 8191 Then n = 1
    ElseIf mUsed < PLACES Then
        i = mUsed: n = 1
        If mChunk(i \ CHUNK) = 0 Then mChunk(i \ CHUNK) = SysAlloc(CHUNK * CLngLng(H_SIZE))
        If mChunk(i \ CHUNK) <> 0 Then p = PlaceAt(i): mUsed = mUsed + 1
    End If
    SysLockLeave mLock
    If p = 0 Then Exit Function
    n = n * PLACES + i
    ObjAddRef ObjPtr(T)
    T.Handle = n
    MemLongLong(p + H_THING) = ObjPtr(T): MemLong(p + H_LAST) = n
    i = AtomicExchange(MemLong(p + H_HANDLE), n)
    GdiHandle = n
End Function

' The handle is no longer one and its reference goes; the object stays while something else has it. False: it was none.
Public Function DropHandle(ByVal Handle As LongLong) As Boolean
    Dim p As LongLong, n As Long, thing As LongLong
    If Handle < PLACES Or Handle > 2147483647 Then Exit Function
    p = mChunk((Handle And PLACES - 1) \ CHUNK)
    If p = 0 Then Exit Function
    p = p + (Handle And CHUNK - 1) * H_SIZE
    If AtomicCompareExchange(MemLong(p + H_HANDLE), 0, Handle) <> Handle Then Exit Function
    DropHandle = True
    ' (who began to take it before may still be at it)
    Do
        n = MemLong(p + H_READERS)
        If n = 0 Then Exit Do
        If SysWaitWhile(p + H_READERS, n, 1) Then n = 0
    Loop
    thing = MemLongLong(p + H_THING)
    MemLongLong(p + H_THING) = 0
    SysLockEnter mLock
    n = Handle And PLACES - 1
    If mFree = 0 Then mFirst = n Else MemLong(PlaceAt(mLast) + H_NEXT) = n
    mLast = n: mFree = mFree + 1
    SysLockLeave mLock
    ObjRelease thing
End Function
