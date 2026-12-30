# RightToLeft

`RightToLeft.ube` (Windows; run it in a virtual machine) has a form without the property and one with it on everything, looks at the styles of the windows, turns the first
one by code and back, and uses a scroll bar and a list with check boxes in each state. It writes `expected.txt`. With the argument `show` the forms are on the screen for 14 seconds, `Turned` alone in the second half:
look at them. What VB6 does on a Hebrew Windows is the measure (compiler/DESIGN.md "RightToLeft").

- Lists and combo boxes: texts and columns from the right, bar, button and check boxes on the other side.
- Text box and label: their Alignment stays; the text reads from the right, so a full stop at its end stands at the left. The bar of the text box is at the left.
- Check box and option button: the box stays, the text is at the right edge; with Alignment 1 beside the box. Frame: the caption is at the right.
- HScrollBar: Min is at the right. The form: the menus begin at the right.
- PictureBox, VScrollBar and what Print writes are as they were.
