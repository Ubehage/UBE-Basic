VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ScrollData"
' A scroll bar: a control of its own, or one of the two at the edge of a window.
Option Explicit

Public Owner As LongLong          ' the window that it belongs to
Public Vertical As Boolean
Public InFrame As Boolean         ' at the edge of its window: its place counts from the window's corner, and the window hears of the scrolling itself

Public Least As Long              ' SCROLLINFO
Public Most As Long
Public Page As LongLong
Public Pos As Long
Public TrackPos As Long
Public Off As Long                ' arrows that are off: 1 up or left, 2 down or right; with both the thumb is gone

Public X1 As Long                 ' its place
Public Y1 As Long
Public X2 As Long
Public Y2 As Long
Public Arrow As Long              ' along the bar: the length of an arrow button, where the thumb begins and its length (0: none)
Public Thumb As Long
Public ThumbSize As Long

' What the mouse holds: 0 nothing, 1 the first arrow, 2 the way before the thumb, 3 the thumb, 4 the way after it, 5 the last arrow
Public Part As Long
Public Inside As Boolean          ' the mouse is over it
Public MouseX As Long             ' where the mouse was last
Public MouseY As Long
Public Grab As Long               ' where in the thumb the mouse took it
Public StartAt As Long            ' where the thumb was then
Public Blink As Boolean           ' the thumb of the bar with the focus is dark just now
