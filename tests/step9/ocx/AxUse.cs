// The controls of UbeKnobs.ocx on a form of .NET (WinForms' AxHost). It prints what is wrong and how many checks went well.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows.Forms;

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIDispatch), Guid("8447D836-EB73-3086-9F5B-C77CBF9813D4")]
public interface KnobEvents
{
    [DispId(-600)] void Click();
    [DispId(2)] void Changed(int OldValue, ref int NewValue);
}

[ClassInterface(ClassInterfaceType.None)]
public class Sink : KnobEvents
{
    public int Clicks, Changes, Old;
    public void Click() { Clicks++; }
    public void Changed(int OldValue, ref int NewValue) { Changes++; Old = OldValue; if (NewValue > 100) NewValue = 100; }
}

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("0000010d-0000-0000-C000-000000000046")]
public interface IViewObject
{
    [PreserveSig] int Draw(int aspect, int index, IntPtr a, IntPtr device, IntPtr target, IntPtr dc, ref Rect place, IntPtr w, IntPtr goes, IntPtr b);
}

[StructLayout(LayoutKind.Sequential)] public struct Rect { public int L, T, R, B; }
[StructLayout(LayoutKind.Sequential)] public struct ControlInfo { public int Size; public IntPtr Accel; public short Count; public int Flags; }

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("B196B288-BAB4-101A-B69C-00AA00341D07")]
public interface IOleControl
{
    [PreserveSig] int GetControlInfo(ref ControlInfo i);
    [PreserveSig] int OnMnemonic(IntPtr m);
    [PreserveSig] int OnAmbientPropertyChange(int id);
    [PreserveSig] int FreezeEvents(int on);
}

public class Ax : AxHost
{
    public Sink Events = new Sink();
    ConnectionPointCookie cookie;
    public bool Silent;
    public Ax(string id) : base(id.Contains(".") ? Type.GetTypeFromProgID(id).GUID.ToString() : id) { }
    protected override void CreateSink() { if (Silent) return; try { cookie = new ConnectionPointCookie(GetOcx(), Events, typeof(KnobEvents)); } catch (Exception e) { AxUse.Say("CreateSink: " + e.Message); } }
    protected override void DetachSink() { if (cookie != null) cookie.Disconnect(); cookie = null; }
    public object Do(string name, BindingFlags how, params object[] a) { object o = GetOcx(); return o.GetType().InvokeMember(name, how, null, o, a); }
    public object Get(string name) { return Do(name, BindingFlags.GetProperty); }
    public void Let(string name, object v) { Do(name, BindingFlags.SetProperty, v); }
    public object Call(string name, params object[] a) { return Do(name, BindingFlags.InvokeMethod, a); }
}

public class AxUse
{
    [DllImport("user32")] static extern IntPtr GetFocus();
    [DllImport("user32")] static extern bool IsChild(IntPtr a, IntPtr b);
    [DllImport("user32")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32", CharSet = CharSet.Unicode)] static extern int GetClassNameW(IntPtr h, System.Text.StringBuilder s, int n);
    [DllImport("user32")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32")] static extern void mouse_event(int f, int x, int y, int d, IntPtr e);
    static void ClickAt(Control c, int x, int y) { Cursor.Position = c.PointToScreen(new Point(x, y)); Wait(60); mouse_event(2, 0, 0, 0, IntPtr.Zero); mouse_event(4, 0, 0, 0, IntPtr.Zero); Wait(150); }
    static int good, bad;
    static dynamic log;
    public static void Say(string s) { bad++; Console.WriteLine("WRONG " + s); }
    static void Is(string what, object got, object want)
    {
        if (Convert.ToString(got) == Convert.ToString(want)) good++; else Say(what + ": [" + got + "] instead of [" + want + "]");
    }
    static void Wait(int ms) { DateTime t = DateTime.Now.AddMilliseconds(ms); while (DateTime.Now < t) { Application.DoEvents(); System.Threading.Thread.Sleep(5); } }
    static string Notes() { return (string)log.Take(); }
    static void Keys_(string k) { SendKeys.SendWait(k); Wait(150); }

    [STAThread]
    static void Main(string[] args)
    {
        const string KNOB = "48438645-DA80-3404-B1B0-7107C8402CBD", QUIET = "D4A7B373-C2AA-388B-8D84-ED0046E195A7";
        try { log = Activator.CreateInstance(Type.GetTypeFromProgID("UbeKnobs.KnobLog")); } catch (Exception e) { Say("no library: " + e.Message); return; }
        Form f = new Form(); f.Text = "AxUse"; f.StartPosition = FormStartPosition.Manual; f.Location = new Point(40, 40); f.ClientSize = new Size(560, 330);
        f.BackColor = Color.FromArgb(200, 220, 240);
        f.Font = new Font("Tahoma", 10);
        TextBox a = new TextBox(); a.SetBounds(20, 15, 150, 25); a.Text = "before"; a.TabIndex = 0;
        Ax k = new Ax(KNOB); k.Name = "axKnob"; k.SetBounds(20, 60, 240, 120); k.TabIndex = 1;
        TextBox b = new TextBox(); b.SetBounds(20, 200, 150, 25); b.Text = "after"; b.TabIndex = 2;
        Button ok = new Button(); ok.SetBounds(200, 200, 90, 28); ok.Text = "OK"; ok.TabIndex = 3; int oks = 0; ok.Click += delegate { oks++; };
        f.AcceptButton = ok;
        ((System.ComponentModel.ISupportInitialize)k).BeginInit();
        f.Controls.Add(a); f.Controls.Add(k); f.Controls.Add(b); f.Controls.Add(ok);
        ((System.ComponentModel.ISupportInitialize)k).EndInit();
        f.TopMost = true; f.Show(); Wait(500);
        // (the second Resize: the form's size is not that of the .ctl)
        Is("start", Notes(), "Initialize InitProperties Resize Resize Show");
        ClickAt(f, 400, 20);
        if (GetForegroundWindow() != f.Handle) { Say("the form is not in front: no keys are sent"); return; }
        Console.WriteLine("around: " + k.Call("Around"));
        Is("around", ((string)k.Call("Around")).Contains("mode=True back=F0DCC8 font=Tahoma size=10"), true);
        Console.WriteLine("outer name: " + k.Call("OuterName"));
        Is("size", k.Call("Size"), "240x120");
        k.Let("Value", 40);
        Is("value", k.Get("Value"), 40);
        Is("changed", k.Events.Changes + "/" + k.Events.Old, "1/0");
        k.Let("Value", 500);
        Is("changed by the handler", k.Get("Value") + "/" + k.Events.Old, "100/40");
        k.Let("Value", 40);
        k.Let("Caption", "Steam");
        k.Let("BackColor", 0x80FFFF);
        Is("color", k.Get("BackColor"), 0x80FFFF);
        Wait(300);
        // focus
        Notes(); a.Focus(); Wait(100);
        Keys_("{TAB}"); Is("tab in", Notes().Replace("Ambient:DisplayAsDefault ", ""), "Enter Text1+");
        Is("focus is inside", IsChild(k.Handle, GetFocus()) , true);
        Keys_("abc"); Is("typed", k.Get("Text"), "abctext");
        Keys_("{LEFT}x"); Is("arrow", k.Get("Text"), "abxctext");
        Keys_("{TAB}"); Is("tab inside", Notes(), "Text1- Command1+");
        Keys_(" "); Is("space on the button", Notes() + k.Get("Value"), "More41");
        Keys_("{TAB}"); Is("tab out", Notes() + b.Focused, "Command1- ExitTrue");
        Keys_("+{TAB}"); Is("back in", Notes(), "Enter Command1+");
        Keys_("+{TAB}"); Is("back inside", Notes(), "Command1- Text1+");
        Keys_("+{TAB}"); Is("back out", Notes() + a.Focused, "Text1- ExitTrue");
        a.Focus(); Keys_("%m"); Is("access key", Notes().Contains("More"), true);
        Is("access key counted", k.Get("Value"), 42);
        Notes();
        // Enter: the control has DefaultCancel, so its text box gives it to the control
        k.Focus(); Wait(100); Console.WriteLine("focus by code: " + Notes());
        a.Focus(); Wait(100); Notes(); Keys_("{ENTER}"); Is("enter elsewhere", oks, 1);
        // the mouse
        Notes(); ClickAt(k, 20, 10); Is("click", k.Events.Clicks + " " + Notes(), "1 Enter Text1+ Click");
        ClickAt(k, 160, 72); Is("click on the button", Notes(), "Text1- Command1+ More");
        ClickAt(b, 5, 5); Is("click outside", Notes(), "Command1- Exit");
        // its size
        k.Call("Grow", 300, 130); Wait(100); Is("grown", k.Width + "x" + k.Height + " " + k.Call("Size"), "300x130 300x130");
        k.Size = new Size(260, 120); Wait(100); Is("resized", k.Call("Size"), "260x120");
        Notes();
        // the surroundings change
        f.BackColor = Color.White; Wait(100); Is("ambient", Notes(), "Ambient:BackColor");
        // hidden and shown
        k.Visible = false; Wait(150); Is("hidden", Notes(), "Hide"); k.Visible = true; Wait(200); Is("shown", Notes(), "Show");
        // saved and read again
        k.Let("Caption", "Saved"); k.Let("Value", 77);
        AxHost.State st = k.OcxState; Is("saving", Notes().Contains("WriteProperties"), true);
        Ax k2 = new Ax(KNOB); k2.Name = "axKnob2"; k2.SetBounds(300, 60, 240, 120); k2.TabIndex = 9;
        ((System.ComponentModel.ISupportInitialize)k2).BeginInit(); k2.OcxState = st; f.Controls.Add(k2); ((System.ComponentModel.ISupportInitialize)k2).EndInit();
        Wait(300);
        Is("read again", k2.Get("Caption") + " " + k2.Get("Value") + " " + k2.Get("BackColor"), "Saved 77 " + 0x80FFFF);
        Console.WriteLine("read: " + Notes());
        // one that is not seen
        Ax q = new Ax(QUIET); q.Silent = true; q.SetBounds(300, 200, 40, 40); f.Controls.Add(q); q.CreateControl(); Wait(200);
        Is("quiet", q.Call("Twice", 21), 42);
        // one with another one on it. Enter goes to that, which has DefaultCancel; Default and Cancel of buttons on a UserControl do nothing
        f.Controls.Remove(q); q.Dispose();
        Ax two = new Ax("UbeKnobs.Pair"); two.Silent = true; two.SetBounds(300, 190, 240, 120); f.Controls.Add(two); two.CreateControl(); Wait(200);
        two.Call("Turn", 30); Is("inside another", two.Get("State"), "Inside 30 0 0 20>30");
        ClickAt(two, 22, 72); Notes(); int were = oks; Keys_("{ENTER}"); Is("Enter inside", two.Get("State") + " " + (oks - were) + " " + Notes(), "Inside 30 0 0 20>30 0 Access13");
        Keys_("{ESC}"); Is("Esc inside", two.Get("State"), "Inside 30 0 0 20>30");
        Keys_("%n"); Is("its letter", two.Get("State"), "Inside 30 0 1 20>30");
        // a picture of it
        Bitmap bmp = new Bitmap(260, 120); Graphics g = Graphics.FromImage(bmp); g.Clear(Color.Magenta); IntPtr dc = g.GetHdc();
        Rect r = new Rect(); r.R = 260; r.B = 120;
        Is("Draw", ((IViewObject)k.GetOcx()).Draw(1, -1, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, dc, ref r, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero), 0);
        g.ReleaseHdc(dc); g.Dispose();
        Is("drawn", bmp.GetPixel(250, 20).ToArgb().ToString("X"), "FFFFFF80");
        PictureBox p = new PictureBox(); p.SetBounds(20, 240, 260, 80); p.Image = bmp; f.Controls.Add(p);
        ControlInfo ci = new ControlInfo(); ci.Size = 24; ((IOleControl)k.GetOcx()).GetControlInfo(ref ci); Is("letters", ci.Count + " " + ci.Flags, "1 3");
        Wait(args.Length > 0 ? 6000 : 300);
        // the end
        Notes();
        f.Controls.Remove(k2); k2.Dispose(); Wait(100); GC.Collect(); GC.WaitForPendingFinalizers(); Wait(100);
        Is("end of one", Notes(), "Hide Terminate");
        f.Close(); f.Dispose(); Wait(100); GC.Collect(); GC.WaitForPendingFinalizers(); Wait(100);
        Is("end of the form", Notes(), "Hide Terminate Hide Terminate");
        Console.WriteLine(good + " good, " + bad + " wrong");
    }
}
