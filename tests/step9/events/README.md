# Window events beyond VB6's (`vb6-lang/26-system-events.md`)

Both programs press keys and move the mouse from a thread of their own and take the focus: run them in the virtual machines only.
The same source runs on Windows and Linux.

| Project | Tests | Output |
|---|---|---|
| `Events.ube` | a form with controls: MouseHover, MouseCancel, side buttons, ContextMenu, Help, WindowMessage, Cut, Copy, Paste, Undo, Scroll, MenuOpen, MenuClose, Highlight, Move, SizeMoveBegin, SizeMoveEnd, Sizing | `expected.txt` |
| `EventsMdi.ube` | an MDI form, its child, a control array: ContextMenu and Help stop at the child, the child's menus in the frame, `WhatsThisMode` on a text box, a label and the child, limits while a child is moved and sized | `mdi-expected.txt` |
| `Extras.ube` | hot keys, AppCommand, SendData and DataReceived | `extras-expected.txt` |
| `Touch.ube` | fingers, a pen, two fingers that zoom and turn; what the program does not take becomes the mouse; on Linux also a touchpad | `touch-expected.txt` |
| `Compose.ube` | an input method; the keys come from outside | `compose-expected.txt` |

**Touch on Linux:** `linux/touch.py` plays the devices; run it first as root: `python3 touch.py 1280 800` with the screen's size.
Windows needs nothing: the program uses Windows' own injection of touches and pens.

**Compose** needs a Korean input method in its Hangul mode. On Windows: `ko-KR` in the list of languages, Win+Space, the right Alt key. On Linux: `ibus` and
`ibus-hangul`, `XMODIFIERS=@im=ibus`, `ibus engine hangul`. Then type (Danish or US keyboard): `gksrmf`, space, Tab, `gks`, Tab, `gksrmf`, space, Tab,
`gks`, space, Escape. By hand also: Backspace until the text is gone; F5 (the focus goes on soon after) and F6 (Text1 gets another text) while a
text is in the making.


May differ from run to run, and between the systems:

- MouseHover comes 400 ms (the system's time) after the last movement or click, whatever else happens then. Measured with a VB6 text box whose program
  asks Windows for WM_MOUSEHOVER: a menu key within 400 ms after the click gives WM_CONTEXTMENU first, from 410 ms on the hover is first. VB6 itself has
  neither event. The steps of `Events.ube` therefore wait until the hover has come; on a very slow machine it can still land in the next step.
- How many times Sizing, Move and Resize come while the user drags; on Linux a last Move and Resize come when the button is let go, because only
  then the limits of Sizing take effect.
- Touch: Windows zooms and turns after a first movement only (3.5 and 39 degrees in all, Linux 4.6 and 45); places differ by one pixel
  (15 twips) by the window's frame; on Linux the pen's places lag a little, as libinput smooths them.
- Compose: the Cursor is 0 with Windows' Korean input method and 1 with IBus's.

F1 with a real help file was tried by hand: on Windows `cmdlg98.chm` opens at the topic of HelpContextID, the next topic comes in the same
window; on Linux the file opens in the desktop's own program for it (which gets no topic).
