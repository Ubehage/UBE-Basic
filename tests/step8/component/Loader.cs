// Loads UbeParts.dll, uses it and takes it out of memory again, over and over; then uses it on many threads at once.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;

static class Loader
{
    [DllImport("kernel32", CharSet = CharSet.Unicode)] static extern IntPtr LoadLibraryW(string name);
    [DllImport("kernel32", CharSet = CharSet.Unicode)] static extern IntPtr GetModuleHandleW(string name);
    [DllImport("kernel32")] static extern bool FreeLibrary(IntPtr h);
    [DllImport("kernel32")] static extern IntPtr GetProcAddress(IntPtr h, string name);
    delegate int GetClass(ref Guid clsid, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object o);
    delegate int ClassId([MarshalAs(UnmanagedType.LPWStr)] string name, out Guid clsid);
    delegate int CanUnload();

    [ComImport, Guid("00000001-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IFactory { [PreserveSig] int CreateInstance(IntPtr outer, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object o); void Lock(bool on); }

    static GetClass get; static ClassId ids; static CanUnload can;
    static int bad;

    static void Load(out IntPtr h)
    {
        h = LoadLibraryW("UbeParts.dll");
        get = (GetClass)Marshal.GetDelegateForFunctionPointer(GetProcAddress(h, "DllGetClassObject"), typeof(GetClass));
        ids = (ClassId)Marshal.GetDelegateForFunctionPointer(GetProcAddress(h, "UbeClassId"), typeof(ClassId));
        can = (CanUnload)Marshal.GetDelegateForFunctionPointer(GetProcAddress(h, "DllCanUnloadNow"), typeof(CanUnload));
    }

    static object Make(string name)
    {
        Guid c, f = typeof(IFactory).GUID, u = new Guid("00000000-0000-0000-C000-000000000046"); object o, p;
        if (ids(name, out c) != 0) throw new Exception("no class " + name);
        int hr = get(ref c, ref f, out o); if (hr != 0) throw new COMException("factory", hr);
        hr = ((IFactory)o).CreateInstance(IntPtr.Zero, ref u, out p); if (hr != 0) throw new COMException("object", hr);
        Marshal.FinalReleaseComObject(o);
        return p;
    }

    static void Expect(string what, object got, object wanted)
    {
        if (Convert.ToString(got) != Convert.ToString(wanted)) { Interlocked.Increment(ref bad); Console.WriteLine("WRONG " + what + ": got <" + got + ">, wanted <" + wanted + ">"); }
    }

    static void UseOne(int k, bool form)
    {
        object o = Make("UbeParts.Gauge"); dynamic g = o;
        g.Label = "n" + k; g.Value = k;
        Expect("Label", g.Label, "n" + k);
        object t = g.Twin(); Expect("Twin", ((dynamic)t).Value, 2 * k);
        try { g.Fail(5); Expect("Fail", "none", ""); } catch (Exception e) { Expect("Fail", e.Message, "Failed with 5"); }
        Marshal.FinalReleaseComObject(t);
        if (form) { object d = Make("UbeParts.Dialogs"); Expect("Ask", ((dynamic)d).Ask(), "typed True"); Marshal.FinalReleaseComObject(d); }
        if (k == 1) Expect("in use", can(), 1);
        Marshal.FinalReleaseComObject(o);
    }

    [STAThread]
    static int Main(string[] args)
    {
        IntPtr h; long first = 0; int Rounds = args.Length > 0 ? int.Parse(args[0]) : 30; bool Forms = args.Length < 2;
        for (int i = 1; i <= Rounds; i++)
        {
            Load(out h);
            Expect("fresh", can(), 0);
            if (args.Length < 3) UseOne(i, Forms && i % 10 == 0);
            GC.Collect(); GC.WaitForPendingFinalizers();
            Expect("can unload " + i, can(), 0);
            FreeLibrary(h);
            Expect("gone " + i, GetModuleHandleW("UbeParts.dll"), IntPtr.Zero);
            Process p = Process.GetCurrentProcess(); p.Refresh();
            if (i % 5 == 0) Console.WriteLine(i + ": " + p.PrivateMemorySize64 / 1024 + " KB " + p.HandleCount); if (i == 10) first = p.PrivateMemorySize64;
            if (i == Rounds) Console.WriteLine("grew " + (p.PrivateMemorySize64 - first) / 1024 + " KB in 20 rounds, " + p.HandleCount + " handles, " + p.Threads.Count + " threads");
        }
        Load(out h);
        var list = new List<Thread>();
        // The threads end together: .NET shares the type description of a class between them, and lets go of it when the thread that got it ends.
        var last = new Barrier(8);
        for (int n = 0; n < 8; n++)
        {
            int me = n;
            var t = new Thread(() => { try { for (int k = 2; k < 300; k++) UseOne(me * 1000 + k, false); } catch (Exception e) { Interlocked.Increment(ref bad); Console.WriteLine("WRONG " + e.Message); } last.SignalAndWait(); });
            t.SetApartmentState(n < 4 ? ApartmentState.STA : ApartmentState.MTA);
            list.Add(t); t.Start();
        }
        foreach (var t in list) t.Join();
        GC.Collect(); GC.WaitForPendingFinalizers();
        object tools = Make("UbeParts.Tools");
        Expect("Gauges", ((dynamic)tools).Gauges, 0);
        Expect("Started", ((dynamic)tools).Started, 1);
        Marshal.FinalReleaseComObject(tools);
        Expect("can unload at last", can(), 0);
        FreeLibrary(h);
        Expect("gone at last", GetModuleHandleW("UbeParts.dll"), IntPtr.Zero);
        Console.WriteLine("Loader: " + bad + " wrong");
        return bad;
    }
}
