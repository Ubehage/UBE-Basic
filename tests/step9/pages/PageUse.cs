// The property pages of UbeDials.ocx as .NET and Windows use them. It prints what is wrong and how many checks went well.
//   PageUse        the page objects called directly, then Windows' own dialog (OleCreatePropertyFrame) over a form of .NET
//   PageUse slow   the same with time to look
using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

[StructLayout(LayoutKind.Sequential)] public struct Rect { public int L, T, R, B; }
[StructLayout(LayoutKind.Sequential)] public struct PageInfo { public int Size; public IntPtr Title; public int W, H; public IntPtr Doc, Help; public int Topic; }
[StructLayout(LayoutKind.Sequential)] public struct Ids { public int Count; public IntPtr List; }
[StructLayout(LayoutKind.Sequential)] public struct Verb { public int Number; [MarshalAs(UnmanagedType.LPWStr)] public string Name; public int Flags, Attributes; }

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("B196B28C-BAB4-101A-B69C-00AA00341D07")]
public interface IPropertyPageSite
{
    [PreserveSig] int OnStatusChange(int flags);
    [PreserveSig] int GetLocaleID(out int lcid);
    [PreserveSig] int GetPageContainer(out IntPtr p);
    [PreserveSig] int TranslateAccelerator(IntPtr msg);
}

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("01E44665-24AC-101B-84ED-08002B2EC713")]
public interface IPropertyPage2
{
    [PreserveSig] int SetPageSite(IPropertyPageSite s);
    [PreserveSig] int Activate(IntPtr window, ref Rect r, int modal);
    [PreserveSig] int Deactivate();
    [PreserveSig] int GetPageInfo(ref PageInfo i);
    [PreserveSig] int SetObjects(int n, [MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.IUnknown)] object[] list);
    [PreserveSig] int Show(int how);
    [PreserveSig] int Move(ref Rect r);
    [PreserveSig] int IsPageDirty();
    [PreserveSig] int Apply();
    [PreserveSig] int Help(IntPtr s);
    [PreserveSig] int TranslateAccelerator(IntPtr msg);
    [PreserveSig] int EditProperty(int id);
}

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("B196B28D-BAB4-101A-B69C-00AA00341D07")]
public interface IPropertyPage { }

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("B196B28B-BAB4-101A-B69C-00AA00341D07")]
public interface ISpecifyPropertyPages { [PreserveSig] int GetPages(out Ids ids); }

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("376BD3AA-3845-101B-84ED-08002B2EC713")]
public interface IPerPropertyBrowsing
{
    [PreserveSig] int GetDisplayString(int id, out IntPtr s);
    [PreserveSig] int MapPropertyToPage(int id, out Guid page);
}

public class Site : IPropertyPageSite
{
    public string Told = "";
    public int OnStatusChange(int flags) { Told += flags + " "; return 0; }
    public int GetLocaleID(out int lcid) { lcid = 1033; return 0; }
    public int GetPageContainer(out IntPtr p) { p = IntPtr.Zero; return unchecked((int)0x80004001); }
    public int TranslateAccelerator(IntPtr msg) { return 1; }
}

public class Ax : AxHost
{
    public Ax(string id) : base(Type.GetTypeFromProgID(id).GUID.ToString()) { }
    public object Do(string name, BindingFlags how, params object[] a) { object o = GetOcx(); return o.GetType().InvokeMember(name, how, null, o, a); }
    public object Get(string name) { return Do(name, BindingFlags.GetProperty); }
    public void Let(string name, object v) { Do(name, BindingFlags.SetProperty, v); }
    public string Notes() { return (string)Do("Notes", BindingFlags.InvokeMethod); }
}

public class PageUse
{
    [DllImport("user32")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, System.Text.StringBuilder s, int n);
    [DllImport("user32")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32", CharSet = CharSet.Unicode)] static extern IntPtr FindWindow(string cls, string title);
    [DllImport("oleaut32")] static extern int OleCreatePropertyFrame(IntPtr owner, int x, int y, [MarshalAs(UnmanagedType.LPWStr)] string caption, int n,
        [MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.IUnknown)] object[] list, int pages, IntPtr ids, int lcid, int r1, IntPtr r2);
    [DllImport("ole32")] static extern int OleRegEnumVerbs(ref Guid id, out IntPtr list);

    static StreamWriter log;
    static int good, wrong;
    static bool slow;
    static void Say(string s) { log.WriteLine(s); log.Flush(); }
    static void Check(string what, object got, object want)
    {
        if (Equals(got.ToString(), want.ToString())) { good++; Say("ok    " + what); } else { wrong++; Say("WRONG " + what + ": " + got + " instead of " + want); }
    }
    static void Wait(int ms) { DateTime t = DateTime.Now.AddMilliseconds(ms); while (DateTime.Now < t) { Application.DoEvents(); Thread.Sleep(5); } }

    static object Make(string id) { return Activator.CreateInstance(Type.GetTypeFromProgID(id, true)); }
    static object Prop(object o, string n) { return o.GetType().InvokeMember(n, BindingFlags.GetProperty, null, o, null); }
    static void Put(object o, string n, object v) { o.GetType().InvokeMember(n, BindingFlags.SetProperty, null, o, new object[] { v }); }
    static string Notes(object o) { return (string)o.GetType().InvokeMember("Notes", BindingFlags.InvokeMethod, null, o, null); }

    static void Directly(Form f)
    {
        object dial = Make("UbeDials.Dial"), dial2 = Make("UbeDials.Dial");
        Put(dial, "Caption", "one"); Put(dial, "Value", 3);
        Ids ids; string names = "";
        Check("GetPages", ((ISpecifyPropertyPages)dial).GetPages(out ids), 0);
        for (int i = 0; i < ids.Count; i++)
            names += Type.GetTypeFromCLSID((Guid)Marshal.PtrToStructure(new IntPtr(ids.List.ToInt64() + 16 * i), typeof(Guid))).GUID == Type.GetTypeFromProgID("UbeDials." + new[] { "DialPage", "StandardFont", "StandardColor", "StandardPicture" }[i]).GUID ? "+" : "-";
        Check("the pages of the control", ids.Count + names, "4++++");
        Guid g;
        int valueId = (int)IdOf(dial, "Value"), captionId = (int)IdOf(dial, "Caption");
        Check("the page of a property", ((IPerPropertyBrowsing)dial).MapPropertyToPage(valueId, out g) + " " + (g == Type.GetTypeFromProgID("UbeDials.DialPage").GUID), "0 True");
        Check("a property without one", ((IPerPropertyBrowsing)dial).MapPropertyToPage(captionId, out g).ToString("X"), "80040204");
        Notes(dial);
        object o = Make("UbeDials.DialPage");
        Check("it is an IPropertyPage", o is IPropertyPage, true);
        IPropertyPage2 p = (IPropertyPage2)o;
        Check("Initialize", Notes(dial), "Initialize");
        Site s = new Site();
        PageInfo info = new PageInfo(); info.Size = Marshal.SizeOf(info);
        Check("SetPageSite, GetPageInfo", p.SetPageSite(s) + " " + p.GetPageInfo(ref info), "0 0");
        Check("title and size", Marshal.PtrToStringUni(info.Title) + " " + info.W + "x" + info.H, "Dial 300x120");
        Check("its help", Marshal.PtrToStringUni(info.Help) + " " + info.Topic, "Dial.chm 200000");
        Check("SetObjects", p.SetObjects(1, new[] { dial }) + " " + Notes(dial) + " " + p.IsPageDirty() + " " + s.Told, "0 Selection1 1 ");
        Rect r = new Rect(); r.L = 10; r.T = 60; r.R = 310; r.B = 180;
        Check("Activate, Show", p.Activate(f.Handle, ref r, 0) + " " + p.Show(5), "0 0");
        f.Activate(); Wait(300);
        Check("EditProperty", p.EditProperty(valueId) + " " + Notes(dial), "0 Edit:Value");
        Wait(200);
        SendKeys.SendWait("5"); Wait(200);
        Check("a key", p.IsPageDirty() + " " + s.Told + Prop(dial, "Value"), "0 1 3");
        if (slow) Wait(2000);
        Check("Apply", p.Apply() + " " + p.IsPageDirty() + " " + Notes(dial) + " " + Prop(dial, "Value"), "0 1 Apply:True 53");
        r.L = 40; r.R = 340;
        Check("Move", p.Move(ref r), 0);
        Check("two controls", p.SetObjects(2, new[] { dial, dial2 }) + " " + Notes(dial) + " " + p.Apply() + " " + Notes(dial) + " " + Prop(dial2, "Value") + Prop(dial2, "Caption"), "0 Selection2 0 Apply:False 53one");
        Check("the end", p.Show(0) + " " + p.Deactivate() + " " + p.SetObjects(0, null) + " " + p.SetPageSite(null), "0 0 0 0");
        Marshal.FinalReleaseComObject(o);
        Check("Terminate", Notes(dial), "Terminate");
        Marshal.FinalReleaseComObject(dial); Marshal.FinalReleaseComObject(dial2);
        IntPtr verbs; g = Type.GetTypeFromProgID("UbeDials.Dial").GUID; string menu = "";
        if (OleRegEnumVerbs(ref g, out verbs) >= 0)
        {
            dynamic list = null; IEnumOLEVERB e = (IEnumOLEVERB)Marshal.GetObjectForIUnknown(verbs); Verb[] v = new Verb[1]; int n; list = null;
            while (e.Next(1, v, out n) == 0 && n == 1) menu += v[0].Number + ":" + v[0].Name + ";";
        }
        Check("the verb in its menu", menu, "1:&Properties...;");
    }

    [ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("00000104-0000-0000-C000-000000000046")]
    interface IEnumOLEVERB { [PreserveSig] int Next(int n, [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] Verb[] v, out int got); }

    [ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("00020400-0000-0000-C000-000000000046")]
    interface IDispatch
    {
        [PreserveSig] int A(out int n); [PreserveSig] int B(int i, int lcid, out IntPtr t);
        [PreserveSig] int GetIDsOfNames(ref Guid g, [MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.LPWStr)] string[] names, int n, int lcid, out int id);
    }
    static object IdOf(object o, string name) { int id; Guid g = Guid.Empty; ((IDispatch)o).GetIDsOfNames(ref g, new[] { name }, 1, 1033, out id); return id; }

    static string Front() { var s = new System.Text.StringBuilder(100); GetWindowText(GetForegroundWindow(), s, 100); return s.ToString(); }

    [DllImport("user32")] static extern void keybd_event(byte key, byte scan, int flags, IntPtr extra);

    // Keys as SendKeys writes them, but nobody handles messages here meanwhile: Windows' dialog has its own loop, and that has to see them.
    static void Type1(string k)
    {
        for (int i = 0; i < k.Length; i++)
        {
            byte held = 0, held2 = 0;
            while ("^%+".IndexOf(k[i]) >= 0) { byte h = (byte)(k[i] == '^' ? 17 : k[i] == '%' ? 18 : 16); if (held == 0) held = h; else held2 = h; i++; }
            byte key; int ext = 0;
            if (k[i] == '{')
            {
                int e = k.IndexOf('}', i); string n = k.Substring(i + 1, e - i - 1); i = e;
                key = (byte)(n == "TAB" ? 9 : n == "HOME" ? 36 : n == "END" ? 35 : n == "ENTER" ? 13 : 27);
                if (n == "HOME" || n == "END") ext = 1;
            }
            else key = (byte)char.ToUpper(k[i]);
            if (held != 0) keybd_event(held, 0, 0, IntPtr.Zero);
            if (held2 != 0) keybd_event(held2, 0, 0, IntPtr.Zero);
            keybd_event(key, 0, ext, IntPtr.Zero); keybd_event(key, 0, ext | 2, IntPtr.Zero);
            if (held2 != 0) keybd_event(held2, 0, 2, IntPtr.Zero);
            if (held != 0) keybd_event(held, 0, 2, IntPtr.Zero);
            Thread.Sleep(30);
        }
        Thread.Sleep(slow ? 1500 : 400);
    }

    // Windows' dialog is modal: another thread types and looks meanwhile.
    static void InFrame(Form f, Ax ax)
    {
        Ids ids; ((ISpecifyPropertyPages)ax.GetOcx()).GetPages(out ids);
        Action<MethodInvoker> See = delegate(MethodInvoker m) { f.Invoke(m); };
        ax.Notes();
        Thread t = new Thread(delegate()
        {
            Thread.Sleep(slow ? 2000 : 1200);
            See(delegate { Say("      the dialog: " + Front()); Check("the first page", ax.Notes(), "Initialize Selection1"); });
            Type1("{TAB}"); Type1("{HOME}+{END}net");
            See(delegate { Check("Tab goes into the page, nothing is applied yet", ax.Get("Caption") + ax.Notes(), "ax"); });
            Type1("^{TAB}");
            See(delegate { Check("another tab applies", ax.Notes() + " " + ax.Get("Caption"), "Apply:True net"); });
            Type1("^+{TAB}"); Type1("%v{HOME}+{END}21");
            See(delegate { Check("a letter of the page", ax.Get("Value") + ax.Notes(), "0"); });
            Type1("^{TAB}");
            See(delegate { Check("the next tab applies too", ax.Notes() + " " + ax.Get("Value"), "Apply:True 21"); });
            Type1("%s{HOME}+{END}18"); Type1("%u"); Type1("^{TAB}"); Type1("%g{HOME}+{END}0"); Type1("{ENTER}");
        });
        t.Start();
        int hr = OleCreatePropertyFrame(f.Handle, 0, 0, "Dial1", 1, new[] { ax.GetOcx() }, ids.Count, ids.List, 1033, 0, IntPtr.Zero);
        Check("Windows' dialog", hr.ToString("X"), 0);
        Wait(500);
        Say("      the end: " + ax.Notes());
        // when is a page made and told of the control that nobody has looked at yet?
        byte[] two = new byte[32]; IntPtr turned = Marshal.AllocCoTaskMem(32);
        Marshal.Copy(ids.List, two, 16, 16); Marshal.Copy(new IntPtr(ids.List.ToInt64() + 16), two, 0, 16); Marshal.Copy(two, 0, turned, 32);
        t = new Thread(delegate()
        {
            Thread.Sleep(slow ? 2000 : 1200);
            See(delegate { Say("      a page behind another: " + ax.Notes()); });
            Type1("^{TAB}");
            See(delegate { Say("      once it is seen: " + ax.Notes()); });
            Type1("%v{HOME}+{END}33");
            Type1("{ESC}");
        });
        t.Start();
        OleCreatePropertyFrame(f.Handle, 0, 0, "Dial2", 1, new[] { ax.GetOcx() }, 2, turned, 1033, 0, IntPtr.Zero);
        Wait(500);
        Check("Cancel", ax.Notes(), "Terminate");
        Check("the values", ax.Get("Value") + "," + ax.Font2() + "," + ((uint)Convert.ToInt32(ax.Get("BackColor"))).ToString("X"), "21,18 True,C000FF");
    }

    [STAThread]
    public static void Main(string[] a)
    {
        slow = a.Length > 0;
        log = new StreamWriter("PageUse.txt");
        try
        {
            Form f = new Form(); f.Text = "PageUse"; f.StartPosition = FormStartPosition.Manual; f.Location = new Point(20, 20); f.ClientSize = new Size(420, 320);
            Ax ax = new Ax("UbeDials.Dial"); ((System.ComponentModel.ISupportInitialize)ax).BeginInit(); ax.Location = new Point(20, 200); ax.Size = new Size(200, 90);
            f.Controls.Add(ax); ((System.ComponentModel.ISupportInitialize)ax).EndInit();
            f.Show(); ax.Let("Caption", "ax"); Wait(500);
            Directly(f);
            InFrame(f, ax);
            if (slow) Wait(2000);
            f.Close();
        }
        catch (Exception e) { Say("WRONG " + e); wrong++; }
        Say(good + " good, " + wrong + " wrong");
        log.Close();
    }
}

public static class More
{
    public static string Font2(this Ax ax)
    {
        object f = ax.Get("Font"); Type t = f.GetType();
        return Math.Round(Convert.ToDouble(t.InvokeMember("Size", BindingFlags.GetProperty, null, f, null))) + " " + t.InvokeMember("Underline", BindingFlags.GetProperty, null, f, null);
    }
}
