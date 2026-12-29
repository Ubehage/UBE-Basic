# The form designer

`../ide/Drive.ube` works the windows; see [`../ide/README.md`](../ide/README.md) for it and for how the scripts are written.

## Without windows

Console programs, for either system; run them in the repository's root.

    ube tests/step11/designer/Changes.ube Changes.com
    ube tests/step11/designer/Heads.ube Heads.com
    ube tests/step11/designer/Every.ube Every.com
    ube tests/step11/designer/Menus.ube Menus.com

| Program | What it does | Expected |
|-----|-----|-----|
| `Changes [folder]` | draws, moves, copies, renames, deletes, undoes ... and compares the text of the form after each step. With a folder it leaves `Made.vbp` there | 87 good, 0 wrong; VB6 and UBE build `Made.vbp` |
| `Heads <folder>` | reads every form below the folder and writes it again, once from its lines and once from the values alone | 0 wrong; "not written by VB6's rules" are forms that were written by hand |
| `Every <folder> <bitmap> <icon>` | writes forms with every property of every class, each with another value than its default: `Every.vbp`, `EveryOcx.vbp`, `EveryDll.vbp` | VB6 builds all three and leaves no `.log` file beside a form; UBE checks `Every` and `EveryOcx` without a message (they need a `Sub Main` first) |
| `Menus [folder]` | the menu editor without its window: insert, delete, move, shift, names, what VB6 refuses, and the form that comes of it. With a folder it leaves `Menus.vbp` there | 48 good, 0 wrong; VB6 and UBE build `Menus.vbp` |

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
