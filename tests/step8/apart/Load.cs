// Another maker's host for UbeCells.dll and UbeQuiet.dll (README.md): loads each, uses it on many threads and takes it out of memory again; then, once
// they are registered ("registered"), through COM, from threads with an apartment of their own and from others.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;

// Names by IDispatch alone. (C#'s own `dynamic` asks for the ITypeInfo too and shares one wrapper of it between all threads: with six apartments at once it fails now and then,
// "System.__ComObject cannot be converted to ITypeInfo", and the object is never let go.)
class Late : System.Dynamic.DynamicObject
{
    readonly object o;
    public Late(object o) { this.o = o; }
    object Do(string name, System.Reflection.BindingFlags how, object[] a) { return o.GetType().InvokeMember(name, how, null, o, a); }
    public object Call(string name) { return Do(name, System.Reflection.BindingFlags.InvokeMethod, null); }
    public override bool TryInvokeMember(System.Dynamic.InvokeMemberBinder b, object[] a, out object r) { r = Do(b.Name, System.Reflection.BindingFlags.InvokeMethod, a); return true; }
    public override bool TryGetMember(System.Dynamic.GetMemberBinder b, out object r) { r = Do(b.Name, System.Reflection.BindingFlags.GetProperty, null); return true; }
    public override bool TrySetMember(System.Dynamic.SetMemberBinder b, object v) { Do(b.Name, System.Reflection.BindingFlags.SetProperty, new object[] { v }); return true; }
}

static class Load
{
    [DllImport("kernel32", CharSet = CharSet.Unicode)] static extern IntPtr LoadLibraryW(string name);
    [DllImport("kernel32", CharSet = CharSet.Unicode)] static extern IntPtr GetModuleHandleW(string name);
    [DllImport("kernel32")] static extern bool FreeLibrary(IntPtr h);
    [DllImport("kernel32")] static extern IntPtr GetProcAddress(IntPtr h, string name);
    [DllImport("kernel32")] static extern int GetCurrentThreadId();
    [DllImport("ole32")] static extern int CoInitializeEx(IntPtr r, int f);
    [DllImport("ole32")] static extern void CoUninitialize();
    [DllImport("ole32")] static extern int CoGetApartmentType(out int kind, out int how);
    [DllImport("user32")] static extern int GetGuiResources(IntPtr p, int what);
    [DllImport("user32")] static extern bool PeekMessageW(IntPtr m, IntPtr w, int a, int b, int remove);
    [DllImport("user32")] static extern IntPtr DispatchMessageW(IntPtr m);
    delegate int GetClass(ref Guid clsid, ref Guid iid, out IntPtr o);
    delegate int ClassId([MarshalAs(UnmanagedType.LPWStr)] string name, out Guid clsid);
    delegate int CanUnload();
    delegate int Make(IntPtr me, IntPtr outer, ref Guid iid, out IntPtr o);
    delegate uint StdThread(IntPtr p);
    [DllImport("kernel32")] static extern IntPtr CreateThread(IntPtr a, IntPtr b, StdThread f, IntPtr p, int c, IntPtr id);
    [DllImport("kernel32")] static extern int WaitForSingleObject(IntPtr h, int ms);

    static GetClass get; static ClassId ids; static CanUnload can;
    static int bad, good;

    static void Expect(string what, object got, object wanted)
    {
        if (Convert.ToString(got) == Convert.ToString(wanted)) { Interlocked.Increment(ref good); return; }
        Interlocked.Increment(ref bad); Console.WriteLine("WRONG " + what + ": <" + got + ">, not <" + wanted + ">");
    }

    static T At<T>(IntPtr h, string n) { return (T)(object)Marshal.GetDelegateForFunctionPointer(GetProcAddress(h, n), typeof(T)); }

    static object New(string name)
    {
        Guid c, f = new Guid("00000001-0000-0000-C000-000000000046"), d = new Guid("00020400-0000-0000-C000-000000000046"); IntPtr p, o;
        if (ids(name, out c) != 0) throw new Exception("no class " + name);
        int hr = get(ref c, ref f, out p); if (hr != 0) throw new COMException("factory", hr);
        IntPtr t = Marshal.ReadIntPtr(p);
        hr = ((Make)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(t, 24), typeof(Make)))(p, IntPtr.Zero, ref d, out o);
        Marshal.Release(p);
        if (hr != 0) throw new COMException("object", hr);
        object r = Marshal.GetObjectForIUnknown(o); Marshal.Release(o);
        return r;
    }

    // What one thread does; the record tells later that its variables were freed on it.
    // Without forms on a thread that did not enter COM: a window needs an apartment of its own, so the library makes one, and .NET then has the calls done elsewhere.
    static void Use(object o, int k, IntPtr told, bool leaves, int own, bool forms = true)
    {
        dynamic c = new Late(o); IntPtr room = Marshal.AllocHGlobal(64);
        for (int i = 0; i < k + 1; i++) c.Bump();
        Expect("text " + k, c.Text, "main,two");
        c.Text = "t" + k;
        c.Keep(told.ToInt64());
        if (forms) c.OpenPlate("plate " + k);
        for (int i = 0; i < 5; i++) { while (PeekMessageW(room, IntPtr.Zero, 0, 0, 1)) DispatchMessageW(room); Thread.Sleep(5); }
        Expect("own copy " + k, c.Bump() + "/" + c.Counts() + "/" + c.Mains + "/" + (forms ? c.PlateSays : "") + "/" + c.Text, (k + 2) + "/1/1/" + (forms ? "plate " + k + ",plate " + k + ",1,1" : "") + "/t" + k + ",t" + k + "2");
        Expect("thread " + k, (int)c.MainThread == own && (int)c.Thread == own, true);
        if (forms && !leaves) c.ClosePlate();
    }

    // .NET enters COM on the thread too, so once is not enough.
    static void LeaveCom()
    {
        int kind, how;
        for (int i = 0; i < 9 && CoGetApartmentType(out kind, out how) == 0 && (kind == 0 || kind == 3); i++) CoUninitialize();
    }

    static IntPtr Record() { IntPtr p = Marshal.AllocHGlobal(32); for (int i = 0; i < 8; i++) Marshal.WriteInt32(p, 4 * i, 0); return p; }

    static void Ended(string what, IntPtr p, int k, int id, bool forms = true)
    {
        Expect(what + " ended " + k, Marshal.ReadInt32(p, 0) == id, true);
        Expect(what + " once " + k, Marshal.ReadInt32(p, 4) + "/" + Marshal.ReadInt32(p, 8) + "/" + Marshal.ReadInt32(p, 12), "1/" + (k + 2) + "/5");
        Expect(what + " its form " + k, Marshal.ReadInt32(p, 16) == (forms ? id : 0), true);
    }

    static void Direct(string lib)
    {
        IntPtr h = IntPtr.Zero;
        for (int round = 0; round < 10; round++)
        {
            h = LoadLibraryW(lib + ".dll");
            get = At<GetClass>(h, "DllGetClassObject"); ids = At<ClassId>(h, "UbeClassId"); can = At<CanUnload>(h, "DllCanUnloadNow");
            Expect("fresh", can(), 0);
            // threads of the system's kind (no .NET thread), each in an apartment of its own (even) or not in COM at all but for .NET's (odd)
            var told = new IntPtr[6]; var id = new int[6]; var ths = new IntPtr[6]; var fs = new StdThread[6];
            for (int n = 0; n < 6; n++)
            {
                int k = n; told[k] = Record();
                fs[k] = p =>
                {
                    try
                    {
                        if (k % 2 == 0) CoInitializeEx(IntPtr.Zero, 2);
                        id[k] = GetCurrentThreadId();
                        object o = New(lib + ".Cell");
                        Use(o, k, told[k], k == 4, id[k], k % 2 == 0);
                        if (k == 0) Expect("in use", can(), 1);
                        Marshal.FinalReleaseComObject(o);
                        if (k % 2 == 0)
                        {
                            LeaveCom();
                            Ended("apartment", told[k], k, id[k]);
                            // it comes back: all is new
                            CoInitializeEx(IntPtr.Zero, 2);
                            o = New(lib + ".Cell"); dynamic c = new Late(o);
                            Expect("again " + k, c.Bump() + "/" + c.Counts() + "/" + c.Mains + "/" + c.Text, "1/1/1/main,two");
                            if (lib == "UbeCells")
                            {
                                // (a thread of the library uses the form that this one has now)
                                c.OpenPlate("again");
                                var w = Stopwatch.StartNew();
                                Expect("used by another thread " + k, c.WorkOn(), "mine+other,0");
                                Expect("at once " + k, w.ElapsedMilliseconds < 900, true);
                                c.ClosePlate();
                            }
                            Marshal.FinalReleaseComObject(o);
                            LeaveCom();
                        }
                    }
                    catch (Exception e) { Interlocked.Increment(ref bad); Console.WriteLine("WRONG " + k + " " + e.Message); }
                    return 0;
                };
                ths[k] = CreateThread(IntPtr.Zero, IntPtr.Zero, fs[k], IntPtr.Zero, 0, IntPtr.Zero);
            }
            for (int k = 0; k < 6; k++) { Expect("came to its end", WaitForSingleObject(ths[k], 20000), 0); if (k % 2 == 1) Ended("thread", told[k], k, id[k], false); }
            GC.KeepAlive(fs);
            // the host's first thread
            object m = New(lib + ".Cell"); IntPtr mine = Record(); Use(m, 9, mine, false, GetCurrentThreadId());
            Marshal.FinalReleaseComObject(m);
            GC.Collect(); GC.WaitForPendingFinalizers();
            if (round % 5 == 4) Console.WriteLine(lib + " " + (round + 1) + ": " + (GetGuiResources(Process.GetCurrentProcess().Handle, 0) + GetGuiResources(Process.GetCurrentProcess().Handle, 1)) + " handles");
            // (its module variables hold objects, so it stays in memory; Free lets that go)
            Expect("held", can(), 1);
            new Late(m = New(lib + ".Cell")).Call("Free"); Marshal.FinalReleaseComObject(m);
            GC.Collect(); GC.WaitForPendingFinalizers();
            Expect("can unload", can(), 0);
            if (can() != 0) return;
            FreeLibrary(h);
            Expect("gone", GetModuleHandleW(lib + ".dll"), IntPtr.Zero);
        }
    }

    static void Registered(string lib)
    {
        var list = new List<Thread>(); var told = new IntPtr[6]; var id = new int[6]; int mta = 0;
        for (int n = 0; n < 6; n++)
        {
            int k = n; told[k] = Record();
            var t = new Thread(() =>
            {
                try
                {
                    id[k] = GetCurrentThreadId();
                    object o = Activator.CreateInstance(Type.GetTypeFromProgID(lib + ".Cell", true));
                    if (k < 4) Use(o, k, told[k], k == 2, id[k]);
                    else { dynamic c = new Late(o); Expect("not the caller's thread", (int)c.Thread != id[k], true); Expect("Main there", (int)c.MainThread == (int)c.Thread, true); Interlocked.Add(ref mta, (int)c.Bump()); }
                    Marshal.FinalReleaseComObject(o);
                }
                catch (Exception e) { Interlocked.Increment(ref bad); Console.WriteLine("WRONG " + k + " " + e.Message); }
            });
            t.SetApartmentState(k < 4 ? ApartmentState.STA : ApartmentState.MTA);
            list.Add(t); t.Start();
        }
        foreach (var t in list) Expect("came to its end", t.Join(20000), true);
        for (int k = 0; k < 4; k++) Ended("registered", told[k], k, id[k]);
        Expect("two on COM's thread", mta, 3);
    }

    [STAThread]
    static int Main(string[] args)
    {
        foreach (string lib in new[] { "UbeCells", "UbeQuiet" }) if (args.Length > 0) Registered(lib); else Direct(lib);
        Console.WriteLine(good + " good, " + bad + " wrong");
        return bad;
    }
}
