Attribute VB_Name = "Strings"
'The Strings part of a test library: only the names the compiler asks for (the compile stops before they are used).
Option Explicit

Private Function StringCopy(ByVal Text As LongPtr) As LongPtr
End Function

Private Sub StringFree(ByVal Text As LongPtr)
End Sub

Private Function StringLength(ByVal Text As LongPtr) As LongLong
End Function

Private Function StringJoin(ByVal First As LongPtr, ByVal Other As LongPtr) As LongPtr
End Function

Private Function StringFromWhole(ByVal Number As LongLong) As LongPtr
End Function

Private Function StringCompare(ByVal First As LongPtr, ByVal Other As LongPtr) As Long
End Function

Private Function StringToWhole(ByVal Text As LongPtr) As LongLong
End Function

Private Function StringToBoolean(ByVal Text As LongPtr) As Long
End Function
