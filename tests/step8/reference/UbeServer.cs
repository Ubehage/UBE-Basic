// A COM server with every kind of argument, events and callbacks, for Server.ube. compiled by the .NET Framework's csc (see README.md).
// Server.exe export: writes UbeServer.tlb and register.reg beside the DLL.
using System;
using System.Collections;
using System.Reflection;
using System.Runtime.InteropServices;

[assembly: AssemblyVersion("1.0.0.0")]
[assembly: Guid("6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0001")]
[assembly: ComVisible(true)]

namespace UbeServer
{
    public enum Color { Red = 1, Green = 2, Blue = 40 }

    [StructLayout(LayoutKind.Sequential)]
    public struct Spot { public int X; public int Y; }
    [StructLayout(LayoutKind.Sequential)]
    public struct Area { public short A; public double W; public Spot Corner; public byte Last; }

    // what the program implements
    [Guid("6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0010"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICallback
    {
        [DispId(1)] int Count(int n, ref int total);
        [DispId(2)] string Say(string text, ref string more);
        [DispId(3)] string Name { get; set; }
        [DispId(4)] void Numbers(short a, byte b, float c, double d, bool e, long f, [MarshalAs(UnmanagedType.Currency)] decimal g, DateTime h);
        [DispId(5)] object Echo(object v, ref object w);
        [DispId(6)] int[] Twice([MarshalAs(UnmanagedType.SafeArray)] ref int[] a);
        [DispId(7)] Thing Make(IThing old, out Thing other);
        [DispId(8)] Spot Move(Spot p, ref Area a);
        [DispId(9)] void Fail(int number);
        [DispId(10)] object Tag { get; set; }
        [DispId(11)] IThing Friend { get; [param: MarshalAs(UnmanagedType.Interface)] set; }
        [DispId(12)] Color Shade(Color c);
    }

    [Guid("6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0011"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPlain
    {
        int Add(int a, int b);
        void Text([MarshalAs(UnmanagedType.LPWStr)] string wide, [MarshalAs(UnmanagedType.LPStr)] string narrow, [MarshalAs(UnmanagedType.BStr)] out string both);
    }

    // the same interface as ICallback for one that calls by number
    [ComImport, Guid("6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0010"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch), ComVisible(false)]
    interface ICallbackById
    {
        [DispId(1)] int Count(int n, ref int total);
        [DispId(2)] string Say(string text, ref string more);
        [DispId(3)] string Name { get; set; }
    }

    [Guid("6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0012"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IThingEvents
    {
        [DispId(1)] void Ticked(int n, ref int answer);
        [DispId(2)] void Spoke(ref string text);
        [DispId(3)] void Given(object v, ref object w);
        [DispId(4)] void Asked(bool b, ref bool cancel);
        [DispId(5)] void Listed(string[] a);
        [DispId(6)] void Born(IThing t);
        [DispId(7)] void Nothing();
        [DispId(8)] void Mixed(short a, byte b, float c, double d, DateTime e, long f, Color g);
        [DispId(9)] void Unhandled(int n);
    }

    [Guid("6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0013"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IThing : IEnumerable
    {
        [DispId(0)] string this[int i] { get; set; }
        [DispId(-4)] new IEnumerator GetEnumerator();
        [DispId(1)] string Name { get; set; }
        [DispId(2)] void Swap(ref string a, ref string b);
        [DispId(3)] void Twice(ref int a, ref short b, ref double c, ref bool d, ref byte e, ref DateTime f, [MarshalAs(UnmanagedType.Currency)] ref decimal g, ref long h, ref float i, ref decimal j);
        [DispId(4)] int Sum([MarshalAs(UnmanagedType.SafeArray)] ref int[] a);
        [DispId(5)] string[] Words(string s);
        [DispId(6)] void Grow([MarshalAs(UnmanagedType.SafeArray)] ref string[] a);
        [DispId(7)] object Echo(object v);
        [DispId(8)] void Change(ref object v);
        [DispId(9)] string Defaults([Optional, DefaultParameterValue(7)] int a, [Optional, DefaultParameterValue("x")] string b, [Optional] object c);
        [DispId(10)] void MoveSpot(ref Spot p, int dx);
        [DispId(11)] Area MakeArea(Spot p);
        [DispId(12)] Color Next(Color c);
        [DispId(13)] void Fail(int number, string text);
        [DispId(14)] Thing Child(string name);
        [DispId(15)] uint Big(uint x);
        [DispId(16)] ulong Huge(ulong x);
        [DispId(17)] sbyte Small(sbyte x);
        [DispId(18)] void Fire();
        [DispId(19)] string Call(ICallback c);
        [DispId(20)] string CallPlain(IPlain p);
        [DispId(21)] string CallById([MarshalAs(UnmanagedType.IUnknown)] object c);
        [DispId(22)] void Give(out IThing t, out string s, out object v);
        [DispId(23)] object Kept { get; set; }
        [DispId(24)] int Living { get; }
        [DispId(25)] void Collect();
        [DispId(26)] string Rest(string first, params object[] more);
    }

    [Guid("6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0014"), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IThing)), ComSourceInterfaces(typeof(IThingEvents))]
    public class Thing : IThing
    {
        static int living;
        string[] items = { "zero", "one", "two" };
        public delegate void TickedH(int n, ref int answer);
        public delegate void SpokeH(ref string text);
        public delegate void GivenH(object v, ref object w);
        public delegate void AskedH(bool b, ref bool cancel);
        public delegate void ListedH(string[] a);
        public delegate void BornH(IThing t);
        public delegate void NothingH();
        public delegate void MixedH(short a, byte b, float c, double d, DateTime e, long f, Color g);
        public delegate void UnhandledH(int n);
        public event TickedH Ticked;
        public event SpokeH Spoke;
        public event GivenH Given;
        public event AskedH Asked;
        public event ListedH Listed;
        public event BornH Born;
        public event NothingH Nothing;
        public event MixedH Mixed;
        public event UnhandledH Unhandled;

        public Thing() { System.Threading.Interlocked.Increment(ref living); Name = "thing"; }
        ~Thing() { System.Threading.Interlocked.Decrement(ref living); }
        public string this[int i] { get { return items[i]; } set { items[i] = value; } }
        public IEnumerator GetEnumerator() { return items.GetEnumerator(); }
        public string Name { get; set; }
        public void Swap(ref string a, ref string b) { string c = a; a = b; b = c; }
        public void Twice(ref int a, ref short b, ref double c, ref bool d, ref byte e, ref DateTime f, ref decimal g, ref long h, ref float i, ref decimal j)
        { a *= 2; b *= 2; c *= 2; d = !d; e *= 2; f = f.AddDays(1); g *= 2; h *= 2; i *= 2; j *= 2; }
        public int Sum(ref int[] a) { int s = 0; foreach (int x in a) s += x; a[0] = s; return s; }
        public string[] Words(string s) { return s.Split(' '); }
        public void Grow(ref string[] a) { Array.Resize(ref a, a.Length + 1); a[a.Length - 1] = "new"; }
        public object Echo(object v) { return v; }
        public void Change(ref object v) { v = v == null ? "was empty" : v.GetType().Name; }
        public string Defaults(int a, string b, object c) { return a + "/" + b + "/" + (c == null ? "null" : c == Type.Missing ? "missing" : c.ToString()); }
        public void MoveSpot(ref Spot p, int dx) { p.X += dx; p.Y -= dx; }
        public Area MakeArea(Spot p) { Area a; a.A = 5; a.W = 2.5; a.Corner = p; a.Last = 200; return a; }
        public Color Next(Color c) { return c == Color.Red ? Color.Green : Color.Blue; }
        public void Fail(int number, string text) { throw new COMException(text, unchecked((int)0x800A0000) + number); }
        public Thing Child(string name) { Thing t = new Thing(); t.Name = name; return t; }
        public uint Big(uint x) { return x + 1; }
        public ulong Huge(ulong x) { return x + 1; }
        public sbyte Small(sbyte x) { return (sbyte)-x; }
        public void Fire()
        {
            int n = 1;
            if (Ticked != null) Ticked(5, ref n);
            string s = "text " + n;
            if (Spoke != null) Spoke(ref s);
            object w = s;
            if (Given != null) Given(12.5, ref w);
            bool c = false;
            if (Asked != null) Asked(true, ref c);
            if (Listed != null) Listed(new string[] { "a", "b", w == null ? "null" : w.ToString(), c.ToString() });
            if (Born != null) Born(Child("born"));
            if (Nothing != null) Nothing();
            if (Mixed != null) Mixed(-3, 200, 1.5f, 2.25, new DateTime(2001, 2, 3), 5000000000, Color.Blue);
            if (Unhandled != null) Unhandled(1);
        }
        static string Try(Action a) { try { a(); return "none"; } catch (Exception e) { return e.HResult.ToString("X") + " " + e.Message + " [" + e.Source + "]"; } }
        public string Call(ICallback c)
        {
            int total = 10; string more = "more"; string r = "";
            r += c.Count(3, ref total) + " " + total + "|";
            r += c.Say("hello", ref more) + " " + more + "|";
            c.Name = c.Name + "!"; r += c.Name + "|";
            c.Numbers(-7, 250, 1.5f, -2.25, true, 5000000000, 12.5m, new DateTime(1999, 12, 31));
            object w = 7; object v = c.Echo("var", ref w); r += v + " " + w + " " + w.GetType().Name + "|";
            int[] a = { 1, 2, 3 }; int[] b = c.Twice(ref a); r += b.Length + " " + b[2] + " " + a.Length + " " + a[0] + "|";
            Thing other; Thing t = c.Make(this, out other); r += t.Name + " " + (other == this) + "|";
            Area ar = MakeArea(new Spot()); Spot p; p.X = 1; p.Y = 2; p = c.Move(p, ref ar); r += p.X + " " + p.Y + " " + ar.W + " " + ar.Corner.Y + " " + ar.Last + "|";
            r += Try(delegate { c.Fail(9); }) + "|" + Try(delegate { c.Fail(1234); }) + "|";
            c.Tag = 5; r += c.Tag + " "; c.Tag = "s"; r += c.Tag + "|";
            c.Friend = this; r += (c.Friend == this) + "|" + c.Shade(Color.Red) + "|";
            r += (c is IPlain) + " " + (c is IThing);
            return r;
        }
        public string CallPlain(IPlain p) { string s; p.Text("wide \u0416", "narrow", out s); return p.Add(40, 2) + " " + s; }
        public string CallById(object o)
        {
            ICallbackById c = (ICallbackById)o;
            int total = 1; string more = "m";
            string r = c.Count(2, ref total) + " " + total + " " + c.Say("by id", ref more) + " " + more;
            c.Name = "id"; return r + " " + c.Name;
        }
        public void Give(out IThing t, out string s, out object v) { t = Child("given"); s = "gave"; v = new int[] { 7, 8 }; }
        public object Kept { get; set; }
        public int Living { get { return living; } }
        public void Collect() { GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect(); }
        public string Rest(string first, params object[] more) { return first + ":" + more.Length + (more.Length > 0 ? " " + more[more.Length - 1] : ""); }
    }

    public static class Tool
    {
        class Sink : ITypeLibExporterNotifySink
        {
            public void ReportEvent(ExporterEventKind kind, int code, string msg) { if (kind == ExporterEventKind.ERROR_REFTOINVALIDASSEMBLY) Console.WriteLine(msg); }
            public object ResolveRef(Assembly a) { return null; }
        }
        [ComImport, Guid("00020406-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface ICreateTypeLib { void a(); void b(); void c(); void d(); void e(); void f(); void g(); void h(); void i(); void SaveAllChanges(); }
        [STAThread]
        public static void Main(string[] args)
        {
            string dir = System.IO.Path.GetDirectoryName(typeof(Tool).Assembly.Location), dll = System.IO.Path.Combine(dir, "UbeServer.dll"), at = args[0];
            Assembly asm = Assembly.LoadFrom(dll);
            object lib = new TypeLibConverter().ConvertAssemblyToTypeLib(asm, System.IO.Path.Combine(dir, "UbeServer.tlb"), TypeLibExporterFlags.None, new Sink());
            ((ICreateTypeLib)lib).SaveAllChanges();
            Type t = asm.GetType("UbeServer.Thing");
            string id = "{" + t.GUID.ToString().ToUpper() + "}", key = "[HKEY_CURRENT_USER\\Software\\Classes\\";
            string s = "Windows Registry Editor Version 5.00\r\n\r\n" + key + "CLSID\\" + id + "\\InprocServer32]\r\n@=\"mscoree.dll\"\r\n\"ThreadingModel\"=\"Both\"\r\n\"Class\"=\"UbeServer.Thing\"\r\n" +
                "\"Assembly\"=\"" + asm.FullName + "\"\r\n\"RuntimeVersion\"=\"v4.0.30319\"\r\n\"CodeBase\"=\"file:///" + at.Replace('\\', '/') + "/UbeServer.dll\"\r\n\r\n" +
                key + "TypeLib\\{6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0001}\\1.0]\r\n@=\"UbeServer\"\r\n\r\n" +
                key + "TypeLib\\{6A1D3C10-52B7-4E0B-9B57-3B7A0C5E0001}\\1.0\\0\\win64]\r\n@=\"" + (at + "\\UbeServer.tlb").Replace("\\", "\\\\") + "\"\r\n";
            System.IO.File.WriteAllText(System.IO.Path.Combine(dir, "register.reg"), s, System.Text.Encoding.Unicode);
        }
    }
}
