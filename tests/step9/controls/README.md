# Controls with a real mouse and real keys (step 9.4)

Both show windows and take the focus and the mouse: run them in the virtual machine "UBE Build W11", never on a desktop in use.

- `vb6-lang/measure/m147-seen-controls` compiled by UBE: `expected.txt` here is UBE's output, `results.txt` there VB6's. To get a file and
  not the console, take `Report.bas` without its `UBE` branch.
- `vb6-lang/measure/m148-access-keys` compiled by UBE: Alt with the letter of a caption. Its README tells the one difference.
- `access/Access.ube`: controls in a disabled or hidden frame do not take Alt with their letter, the menu gets it. Its caption ends as
  "good: Plain One Two".

What differs from VB6 on purpose in `expected.txt`:

- VB6 raises Validate of a check box that is clicked while it has the focus; the focus does not leave, so UBE does not.
- A graphical OptionButton gives Click when the mouse button comes up, as every other button.
- ItemCheck comes before Click also for the space bar (VB6 turns the order round there).
- A wheel turn that scrolls a list gives Scroll. Over a closed combo box it gives no KeyDown, which nobody pressed.
- A second press on nothing in a list gives MouseDown again.
- KeyUp comes also after Esc and Enter that close an open list, and KeyDown also when the ComboBox is Locked.
- A click on an item of a Locked, open ComboBox closes the list; nothing is chosen, as in VB6 (which leaves it open). The lines after it
  that open and close it by turns are therefore the other way round.
- Drive's Change comes at once when the arrow keys change the drive.

In the pictures: UBE has its own drive and folder icons; a disabled drive or folder list is gray; hatched fills are tied to the window
(VB6: to the screen); a tool tip stands right under the mouse pointer.
