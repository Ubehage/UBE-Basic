# RightToLeft

`RightToLeft.ube` (Windows; run it in a virtual machine) has a form without the property and one with it on everything, looks at the styles of the windows, turns the first
one by code and back, and uses a scroll bar and a list with check boxes in each state. It writes `expected.txt`. With the argument `show` the forms are on the screen for 14 seconds, `Turned` alone in the second half:
look at them. What VB6 does on a Hebrew Windows is the measure (compiler/DESIGN.md "RightToLeft").

- Lists and combo boxes: texts and columns from the right, bar, button and check boxes on the other side.
- Text box and label: their Alignment stays; the text reads from the right, so a full stop at its end stands at the left. The bar of the text box is at the left.
- Check box and option button: the box stays, the text is at the right edge; with Alignment 1 beside the box. Frame: the caption is at the right.
- HScrollBar: Min is at the right. The form: the menus begin at the right.
- PictureBox, VScrollBar and what Print writes are as they were.

`texts/Texts.ube` (both systems) has Hebrew, Arabic and Latin texts in the controls, presses keys and clicks, and writes where the caret and the choice are:
`expected.txt` is what Windows gives. With `show` the form stays for 12 seconds. `menus/Menus.ube` (both systems) goes through the menus of a form with
RightToLeft by keys (`Menus a70,40,40,39`; the codes are explained in `M.frm`); compare the pictures of both systems.

On Linux `RightToLeft` and `Texts` belong to `tests/step9/linux` (its `build.sh` and `run.sh`).

`linux/` compares the text engine of `std-lib/lin-lib`, compiled for Windows, with Windows itself. `bash tests/step9/righttoleft/linux/lib.sh` builds the
programs into `temp/rtl`; run them in the virtual machine "UBE Build W11".

| Program | Compares |
|-----|-----|
| `Order 6` | the order of the characters, for every text of up to six (`order.txt`: 151 lines, all with single or adjoining brackets) |
| `Bidi`, `Tabs` | random texts as pictures; the places in lines with tabs |
| `RE show`, `RE fuzz seed n` | text boxes: caret, clicks, keys, pictures |
| `Wo` | where words and lines break |
| `Fuzz file rtl_l.txt` (`rtl_c.txt`, `rtl_s.txt`) | lists, combo boxes, lists with tabs (see `tests/step9/linux/lists`): only dragging out of a turned list with columns differs, tab stops with WS_EX_RIGHT alone, and in combo boxes the free line of one pixel beside the button: Windows leaves it as the new window is (white on the screen), ours paints it |
