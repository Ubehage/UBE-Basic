# ActiveX controls (OCX)

`UbeKnobs.vbp` is a control project: `Knob.ctl` (properties, events, a text box and a button on it), `Quiet.ctl` (InvisibleAtRuntime, with a bitmap for
a toolbox), `Pair.ctl` (a Knob on another control) and `KnobLog.cls`, whose `Take()` tells which events came since the last call. The other files
are containers made by others. Everything that runs it belongs on a test machine: registering writes to the registry.

    ubec UbeKnobs.vbp UbeKnobs.ocx
    regsvr32 /n /i:user UbeKnobs.ocx        (for the user; without /n /i:user for the PC, as administrator)
    csc -platform:x64 -r:System.Windows.Forms.dll -r:System.Drawing.dll AxUse.cs
    csc -platform:x64 -r:System.Windows.Forms.dll -r:System.Drawing.dll -r:System.Design.dll Direct.cs
    ubec late/Late.vbp Late.exe

| Program | What it does | Expected |
|---|---|---|
| `AxUse.exe` | a WinForms form: start and end, ambient properties, events, Tab, letters, Enter, mouse, size, saving, a picture of it. It sends keys: leave the mouse and keyboard alone | 40 good, 0 wrong |
| `Direct.exe x` | stream, storage, property bag, fonts and pictures in and out, IPropertyNotifySink, IQuickActivate; then the control in .NET's form designer (UserMode False) for 4 seconds | 30 good, 0 wrong |
| `mshta Page.hta` | a page with `<param>`, script events and Tab. Click on the page within 3 seconds, as it sends keys | 15 good, 0 wrong, in `Page.hta.txt` too |
| `Late.exe` | CreateObject without a container | 8 good, 0 wrong |

Look at the screen as well: the controls must be painted, with the bar, the text box and the button.

On Linux only `Late` applies: `UbeKnobs.so` lies beside it, and nothing is registered.

`AxUse.cs` has the GUID of the events interface `__Knob`; it changes when an event of the Knob does.
