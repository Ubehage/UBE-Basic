# The form designer

`../ide/Drive.ube` works the windows; see [`../ide/README.md`](../ide/README.md) for it and for how the scripts are written.

## Without windows

Console programs, for either system; run them in the repository's root.

    ubec tests/step11/designer/Changes.ube Changes.com
    ubec tests/step11/designer/Heads.ube Heads.com
    ubec tests/step11/designer/Every.ube Every.com
    ubec tests/step11/designer/Menus.ube Menus.com
    ubec tests/step11/designer/Parts.ube Parts.com
    ubec tests/step11/designer/Own.ube Own.com
    ubec tests/step11/designer/Notes.ube Notes.com
    ubec tests/step11/designer/Hues.ube Hues.com

| Program | What it does | Expected |
|-----|-----|-----|
| `Changes [folder]` | draws, moves, copies, renames, deletes, undoes ... and compares the text of the form after each step. With a folder it leaves `Made.vbp` there | 87 good, 0 wrong; VB6 and UBE build `Made.vbp` |
| `Heads <folder>` | reads every form below the folder and writes it again, once from its lines and once from the values alone | 0 wrong; "not written by VB6's rules" are forms that were written by hand |
| `Every <folder> <bitmap> <icon>` | writes forms with every property of every class, each with another value than its default: `Every.vbp`, `EveryOcx.vbp`, `EveryDll.vbp` | VB6 builds all three and leaves no `.log` file beside a form; UBE checks `Every` and `EveryOcx` without a message (they need a `Sub Main` first) |
| `Menus [folder]` | the menu editor without its window: insert, delete, move, shift, names, what VB6 refuses, and the form that comes of it. With a folder it leaves `Menus.vbp` there | 48 good, 0 wrong; VB6 and UBE build `Menus.vbp` |
| `Parts [folder]` | the designers of UserControls, property pages and user documents: what a new one has, its properties, `PropertyPages`, the toolbox bitmap, the size in the head, which controls may stand on it. With a folder it leaves `Parts.vbp` there, a control project | 39 good, 0 wrong; VB6 and UBE build `Parts.vbp` |
| `Own` | the properties that only a control knows: which ones the code has, their lines in the form, what a live control is asked and answers (a class plays the control), fonts, undo; and the lines of `DataFormat` | 53 good, 0 wrong |
| `Notes` | Procedure Attributes: reading, writing and removing the `Attribute` lines of members in a text, and undo | 17 good, 0 wrong |

`Hues` (Windows) compares the colours of "Define Color" with Windows' own functions: `367589 good, 0 wrong`.

`../texts/check.sh` tests the compiler's `-texts` with a `.frx` that is not saved; `../texts/Letters.ube` tests the letters of a `.frx` ("6 good, 0 wrong"; it needs a screen).

## The windows

`windows.txt` (Windows 11, 1024 x 768, the light theme) and `linux.txt` (Linux Mint, 1280 x 800, the dark theme) work the IDE with `orders/Orders.ube` open, its window and panes where they stand
the first time. Click into the IDE first if it is not in front. A picture is taken after each part and must be looked at:

| Picture | What it must show |
|-----|-----|
| `move` | "Take the order" further to the left, selected; its place at the right of the toolbar |
| `draw` | a button `Command1` at the lower left, selected |
| `rubber` | the three buttons selected, `Command1` with the darker handles; Properties shows what they share |
| `format` | the menu Format with Make Same Size and its Width, Height, Both |
| `question` | the three buttons with one width; "You already have a control named 'Command1'. Do you want to create a control array?" |
| `array` | `Command1(1)` in the upper left corner |
| `colour` | the list `Goods` selected, its properties below |
| `palette` | the system colours, Window Background marked |
| `caption` | "Order now" in the form's caption while it is typed |
| `back` | the form as it was at the start; no dot on its tab, because nothing is changed any more |
| `event` | the code, with a new `TakeIt_Click` |
| `run` | the program's form, looking as the designer showed it |

`menus-windows.txt` and `menus-linux.txt` do the same for the menu editor, with `orders/Orders.ube` freshly opened:

| Picture | What it must show |
|-----|-----|
| `open` | the menu editor with File, New (Ctrl+N), Exit and Help |
| `lines` | below them Tools with Options... (Ctrl+T), a separator and Grid, whose name is `mnuToolsGrid` |
| `refused` | "Can't put check mark here", because Grid is a menu of the bar for the moment |
| `form` | the menu Tools open on the form: Options... with Ctrl+T, a line, Grid with a check mark |
| `shortcut` | `mnuToolsOptions` in Properties, the list of Shortcut open at Ctrl+T; the form's code has a tab |
| `run` | the running program with the same menu open |

`parts-windows.txt` and `parts-linux.txt` do it for UserControls, property pages and user documents, with `meters/Meters.ube` freshly opened. That project is a program with two
UserControls (`Pair` has two of `Meter` on it), a property page, a user document and a form that shows them:

| Picture | What it must show |
|-----|-----|
| `meter` | the project with its folders User Controls, Property Pages and User Documents |
| `form` | `FMeters` with a box for each control; at the end of the toolbox the project's own controls, `Meter` with its bitmap |
| `page` | a new `PropertyPage1` with a control drawn on it; OLE is grey in the toolbox |
| `document` | a new `UserDocument1`, its properties at the right |
| `pages` | a new `UserControl1`; "Connect Property Pages" with two pages checked, the second one moved up |
| `taken` | the two names at `PropertyPages` in Properties |
| `make` | Project Properties, the page Make, with "Ube's Works" as the Company Name |
| `run` | the program: Fuel 65 %, high 80 %, low 20 % |
| `opened` | the user document in a window of its own: 60 % |

`live-windows.txt` and `live-linux.txt` do it for the controls that live in the designer, with `meters/Meters.ube` freshly opened. The first picture needs a wait: the program with the controls is compiled.

| Picture | What it must show |
|-----|-----|
| `live` | `FMeters` with the real controls: Fuel 65 %, high 80 %, low 20 %, each with the red spot that `Ambient.UserMode = False` gives |
| `sized` | Meter1 smaller, its bar drawn for the new size |
| `undone` | as `live` |
| `refused` | "Invalid property value"; the value in Properties is 65 again |
| `pages` | "Property Pages" of Meter1 in front of the IDE: General, Color, Font |
| `applied` | the bar on the form at 90 %, the dialog still open |
| `error` | the control stopped with error 13: Meter1 is a box, the other two are alive; the status line names Meter1 and "Type mismatch" |
| `hang` | an endless loop in the control: Meter1 is a box, the others are alive, "The control Meter1 does not answer" |

`extras-windows.txt` and `extras-linux.txt` do it for DataFormat and Procedure Attributes:

| Picture | What it must show |
|-----|-----|
| `format` | "Property Pages" with DataFormat, General chosen |
| `number` | Number, two decimal places, the sample 1234.50 |
| `taken` | `DataFormat` in Properties is "(Custom)" |
| `notes` | Procedure Attributes for `Value`, with the part that Advanced opens |
| `written` | the code without a line of `Attribute` |
| `again` | Procedure Attributes opened once more: the new description |
| `undone` | and after Undo: the old one |
