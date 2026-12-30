# Data formats

`FormatForm.frm` has controls bound to a UserControl with records of the program's own (`../data/Giver.ctl`), with data formats set in the
`.frm`; `Plate.ctl` is a control with a property for a data format and the page StandardDataFormat. No database is needed.

    ubec Formats.vbp Formats.exe          (on Linux: -target linux, Formats)

The program sends keys to the property page, so it belongs on a test machine, with no other window in front. It writes what it found to
`Formats.txt`. With `slow` after the name it leaves time to look, with `stay` the form stays open.

Expected on both systems: `44 good, 0 wrong`:

- formats of the `.frm`, also in DataBindings and for a UserControl's own DataField;
- numbers, dates, Yes/No and Null, shown and typed, as the user's system writes them; texts that do not fit;
- the events Format, UnFormat and Changed, one format for two controls, the errors, StdDataFormats;
- the property page: Number with groups and negative numbers, Date, Boolean, Custom, Apply, OK and Cancel.

Look at the page as well: its lists, the sample, and that only the fields of the chosen type are there.
