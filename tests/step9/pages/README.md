# Property pages

`Dial.ctl` is a control with a page of its own (`DialPage.pag`) and the standard pages for font, color and picture; `Bare.ctl` has none. The
programs send keys and move the mouse, so they belong on a test machine: leave its mouse and keyboard alone, and let no other window be in front.

    ubec Pages.vbp Pages.exe
    ubec UbeDials.vbp UbeDials.ocx
    ubec Hosted.vbp Hosted.exe
    ubec FarPages.vbp FarPages.exe
    ubec HelpPages.vbp HelpPages.exe
    csc -platform:x64 -r:System.Windows.Forms.dll -r:System.Drawing.dll PageUse.cs

`Hosted` is compiled with `UbeDials.ocx` in this folder, and runs with it beside the program. On Linux: `-target linux`, with `UbeDials.so`.
`PageUse` needs the control registered: `regsvr32 /n /i:user UbeDials.ocx`. `Pages` needs `Dial.bmp` beside it. Each program writes what it
found to a text file with its name; with `slow` after the name, `Pages`, `Hosted` and `PageUse` leave time to look.

| Program | What it does | Expected |
|---|---|---|
| `Pages` | the control inside the program: `ShowPropertyPages`, Apply, OK, Cancel, changing tabs, all standard pages, loading a picture, a control without pages (error 438) | 9 good, 0 wrong, on both systems |
| `InParts` | the same inside a component: `PagesDll.vbp` made as `Pages.dll` or `PagesExe.vbp` as `Pages.exe` (after `/regserver`), on Linux `Pages.so`, beside it | 9 good, 0 wrong in `InParts.txt` |
| `Hosted` | the control from `UbeDials` on a form, with the mouse: tabs, a color, Cancel, and that the form waits meanwhile | 6 good, 0 wrong, on both systems |
| `PageUse` | Windows only: the pages used by .NET through IPropertyPage2, ISpecifyPropertyPages and IPerPropertyBrowsing, the "Properties" verb, and Windows' own dialog (OleCreatePropertyFrame), and the help a page names | 27 good, 0 wrong |
| `HelpPages <help file>` | the Help button of the dialog and F1, with keys. Windows: `C:\Windows\Help\CMDLG98.CHM` has the page's topic, 200000. Linux: any file | the help comes up twice, and `HelpPages.txt` ends with "closed: True" |
| `FarPages` | Windows only: the pages that belong to Media Player | 2 good, 0 wrong |

The last tab of `Dial.ctl`, StandardDataFormat, has an empty list, as the control has no property for a data format; that page is tested in
`../formats`.

Look at the screen as well: the tabs, the lists and the sample of the font page, the colors, and the picture in its preview.
