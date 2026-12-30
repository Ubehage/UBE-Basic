# Several OptionButtons with Value = True in the .frm

`Options.vbp` is built by VB6 and by UBE (Windows and Linux) from the same source and writes `results.txt` next to itself: `expected.txt`, the same for all three.
Run it in a virtual machine. With the argument `show` the form stays for six seconds.

The groups: the form itself, a Frame, a PictureBox with a graphical button, a control array that is not in the order of its indexes, one button on, and one hidden and
one disabled. Of a group the last one in the order of the .frm file is on, whatever its Index, TabIndex, Visible or Enabled; Form_Load already sees it so. No Click comes
while the form is loaded, nor from `Load` of an array element that copies one that is on.
