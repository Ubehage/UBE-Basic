// Calls the interfaces of the control in UbeKnobs.ocx that WinForms and a page do not use, and has it in a designer (UserMode is False there).
using System;
using System.Collections.Generic;
using System.ComponentModel.Design;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows.Forms;

[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("55272A00-42CB-11CE-8135-00AA004BB851")]
public interface IPropertyBag
{
    [PreserveSig] int Read([MarshalAs(UnmanagedType.LPWStr)] string name, ref object v, IntPtr log);
    [PreserveSig] int Write([MarshalAs(UnmanagedType.LPWStr)] string name, ref object v);
}
public class Bag : IPropertyBag
{
    public Dictionary<string, object> All = new Dictionary<string, object>();
    public int Read(string name, ref object v, IntPtr log) { object o; if (!All.TryGetValue(name, out o)) return unchecked((int)0x80070057); v = o; return 0; }
    public int Write(string name, ref object v) { All[name] = v; return 0; }
}
[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("37D84F60-42CB-11CE-8135-00AA004BB851")]
public interface IPersistPropertyBag { void GetClassID(out Guid g); [PreserveSig] int InitNew(); [PreserveSig] int Load(IPropertyBag b, IntPtr log); [PreserveSig] int Save(IPropertyBag b, bool clean, bool all); }
[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("7FD52380-4E07-101B-AE2D-08002B2EC713")]
public interface IPersistStreamInit { void GetClassID(out Guid g); [PreserveSig] int IsDirty(); [PreserveSig] int Load(IStream s); [PreserveSig] int Save(IStream s, bool clean); [PreserveSig] int GetSizeMax(out long n); [PreserveSig] int InitNew(); }
[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("0000010a-0000-0000-C000-000000000046")]
public interface IPersistStorage { void GetClassID(out Guid g); [PreserveSig] int IsDirty(); [PreserveSig] int InitNew(IntPtr s); [PreserveSig] int Load(IntPtr s); [PreserveSig] int Save(IntPtr s, bool same); [PreserveSig] int SaveCompleted(IntPtr s); [PreserveSig] int HandsOffStorage(); }
[StructLayout(LayoutKind.Sequential)] public struct Extent { public int X, Y; }
[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("CF51ED10-62FE-11CF-BF86-00A0C9034836")]
public interface IQuickActivate { [PreserveSig] int QuickActivate(IntPtr given, IntPtr got); [PreserveSig] int SetContentExtent(ref Extent e); [PreserveSig] int GetContentExtent(out Extent e); }
[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("9BFBBC02-EFF1-101A-84ED-00AA00341D07")]
public interface IPropertyNotifySink { [PreserveSig] int OnChanged(int id); [PreserveSig] int OnRequestEdit(int id); }
public class Heard : IPropertyNotifySink { public string All = ""; public int OnChanged(int id) { All += id + " "; return 0; } public int OnRequestEdit(int id) { return 0; } }

public class AxKnob : AxHost
{
    public AxKnob() : base("48438645-DA80-3404-B1B0-7107C8402CBD") { }
    public static object FontOut(Font f) { return GetIFontFromFont(f); }
    public static object FontDispOut(Font f) { return GetIFontDispFromFont(f); }
    public static Font FontIn(object o) { return GetFontFromIFont(o); }
    public static Font FontDispIn(object o) { return GetFontFromIFontDisp(o); }
    public static object ImageOut(Image i) { return GetIPictureDispFromPicture(i); }
    public static Image ImageIn(object o) { return GetPictureFromIPicture(o); }
}

public class Direct
{
    [DllImport("ole32")] static extern int CreateStreamOnHGlobal(IntPtr h, bool d, out IStream s);
    [DllImport("ole32")] static extern int CreateILockBytesOnHGlobal(IntPtr h, bool d, out IntPtr l);
    [DllImport("ole32")] static extern int StgCreateDocfileOnILockBytes(IntPtr l, int mode, int r, out IntPtr s);
    static int good, bad;
    static void Say(string s) { bad++; Console.WriteLine("WRONG " + s); }
    static void Is(string what, object got, object want) { if (Convert.ToString(got) == Convert.ToString(want)) good++; else Say(what + ": [" + got + "] instead of [" + want + "]"); }
    static void Wait(int ms) { DateTime t = DateTime.Now.AddMilliseconds(ms); while (DateTime.Now < t) { Application.DoEvents(); System.Threading.Thread.Sleep(5); } }
    static object New() { return Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid("48438645-DA80-3404-B1B0-7107C8402CBD"))); }
    static string Show(object o) { dynamic d = o; return d.Caption + " " + d.Value + " " + d.Size(); }
    static object Changed_() { dynamic d = New(); ((IPersistStreamInit)(object)d).InitNew(); d.Value = 12; d.Caption = "stored"; d.Grow(150, 70); return d; }

    [STAThread]
    static void Main(string[] args)
    {
        dynamic log = Activator.CreateInstance(Type.GetTypeFromProgID("UbeKnobs.KnobLog"));
        try
        {
            // a stream
            object a = Changed_(); IPersistStreamInit ps = (IPersistStreamInit)a; Guid g; ps.GetClassID(out g);
            Is("class", g, new Guid("48438645-DA80-3404-B1B0-7107C8402CBD"));
            Is("dirty", ps.IsDirty(), 0);
            IStream s; CreateStreamOnHGlobal(IntPtr.Zero, true, out s);
            Is("save", ps.Save(s, true), 0); Is("clean", ps.IsDirty(), 1);
            s.Seek(0, 0, IntPtr.Zero); object b = New(); Is("load", ((IPersistStreamInit)b).Load(s), 0); Is("stream", Show(b), "stored 12 150x70");
            s.Seek(0, 0, IntPtr.Zero); Is("load twice", ((IPersistStreamInit)b).Load(s) < 0, true);
            CreateStreamOnHGlobal(IntPtr.Zero, true, out s); Is("an empty stream", ((IPersistStreamInit)New()).Load(s) < 0, true);
            // a storage
            IntPtr l, st; CreateILockBytesOnHGlobal(IntPtr.Zero, true, out l); StgCreateDocfileOnILockBytes(l, 0x1012, 0, out st);
            Is("storage save", ((IPersistStorage)a).Save(st, false), 0); b = New(); Is("storage load", ((IPersistStorage)b).Load(st), 0); Is("storage", Show(b), "stored 12 150x70");
            // a bag, with the font
            dynamic da = a; Bag bag = new Bag(); da.Font.Name = "Arial"; da.Font.Size = 14; da.Font.Bold = true;
            Is("bag save", ((IPersistPropertyBag)a).Save(bag, true, false), 0);
            Is("bag names", string.Join(" ", new List<string>(bag.All.Keys)), "_ExtentX _ExtentY Value Caption Font Picture");
            b = New(); Is("bag load", ((IPersistPropertyBag)b).Load(bag, IntPtr.Zero), 0); Is("bag", Show(b) + " " + ((dynamic)b).Font.Bold + " " + (int)((dynamic)b).Font.Size, "stored 12 150x70 True 14");
            // fonts and pictures of others
            dynamic fk = Changed_(); fk.Font = AxKnob.FontOut(new Font("Courier New", 12, FontStyle.Italic | FontStyle.Underline));
            Is("font in", fk.Font.Name + " " + (int)fk.Font.Size + " " + fk.Font.Italic + " " + fk.Font.Underline + " " + fk.Font.Bold, "Courier New 12 True True False");
            fk.Font = AxKnob.FontDispOut(new Font("Arial", 9, FontStyle.Bold)); Font af = AxKnob.FontIn(fk.Font); Is("font out", af.Name + " " + (int)af.Size + " " + af.Bold, "Arial 9 True");
            af = AxKnob.FontDispIn(fk.Font); Is("font out by name", af.Name + " " + (int)af.Size + " " + af.Bold, "Arial 9 True");
            dynamic fo = fk.Font; fo.Name = "Verdana"; Is("the same font", fk.Font.Name, "Verdana");
            dynamic f2 = Changed_(); f2.Font = fk.Font; fo.Size = 20; Is("shared", (int)f2.Font.Size, 20);
            try { fo.Size = -1; Say("a size of -1"); } catch (Exception x) { Is("a wrong size", (x.HResult & 65535), 380); }
            Is("no picture", fk.Picture == null || fk.Picture.Handle == 0, true);
            Bitmap bm = new Bitmap(20, 10); using (Graphics gr = Graphics.FromImage(bm)) gr.Clear(Color.FromArgb(10, 200, 30));
            fk.Picture = AxKnob.ImageOut(bm); Bitmap back = (Bitmap)AxKnob.ImageIn(fk.Picture); Is("picture", back.Size + " " + back.GetPixel(5, 5).ToArgb().ToString("X"), "{Width=20, Height=10} FF0AC81E");
            // told of changes
            Heard h = new Heard(); Guid n = typeof(IPropertyNotifySink).GUID; IConnectionPoint cp; int cookie;
            ((IConnectionPointContainer)a).FindConnectionPoint(ref n, out cp); cp.Advise(h, out cookie); da.Value = 3; da.Caption = "x"; da.BackColor = 255; Is("told", h.All, "0 -518 -501 ");
            cp.Unadvise(cookie); da.Value = 4; Is("not any more", h.All, "0 -518 -501 ");
            // all at once
            IntPtr give = Marshal.AllocCoTaskMem(112), got = Marshal.AllocCoTaskMem(24); for (int i = 0; i < 112; i++) Marshal.WriteByte(give, i, 0); Marshal.WriteInt32(give, 112); Marshal.WriteInt32(got, 24);
            Marshal.WriteIntPtr(give, 24, Marshal.GetComInterfaceForObject(h, typeof(IPropertyNotifySink)));
            b = New(); Is("quick", ((IQuickActivate)b).QuickActivate(give, got), 0); Is("misc", Marshal.ReadInt32(got, 4).ToString("X"), "21191"); Is("cookies", Marshal.ReadInt32(got, 12) + " " + Marshal.ReadInt32(got, 16), "0 1");
            Extent e; e.X = 5292; e.Y = 2646; ((IQuickActivate)b).SetContentExtent(ref e); Is("extent", ((dynamic)b).Size(), "200x100");
        }
        catch (Exception e) { Say(e.ToString()); }
        log.Take();
        // in a designer
        DesignSurface ds = new DesignSurface(typeof(Form)); IDesignerHost host = (IDesignerHost)ds.GetService(typeof(IDesignerHost));
        Form f = new Form(); f.Text = "Designer"; f.TopMost = true; f.ClientSize = new Size(480, 320); f.StartPosition = FormStartPosition.Manual; f.Location = new Point(60, 60);
        Control view = (Control)ds.View; view.Dock = DockStyle.Fill; f.Controls.Add(view); f.Show();
        AxKnob k = (AxKnob)host.CreateComponent(typeof(AxKnob), "Designed"); k.Location = new Point(10, 10); k.Size = new Size(220, 110); ((Form)host.RootComponent).Controls.Add(k); Wait(500);
        Is("designer", ((string)((dynamic)k.GetOcx()).Around()).StartsWith("name=Designed mode=False"), true);
        Console.WriteLine(((dynamic)k.GetOcx()).Around() + " | " + log.Take());
        Wait(args.Length > 0 ? 4000 : 200);
        f.Close(); ds.Dispose(); Wait(100);
        GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect(); Wait(100);
        Console.WriteLine("end: " + log.Take());
        Console.WriteLine(good + " good, " + bad + " wrong");
    }
}
