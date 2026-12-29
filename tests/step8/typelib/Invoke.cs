// Calls an object through a type library made by the compiler's writer: Invoke.exe invoke.tlb (the spec "invoke" of specs.pl).
// The object has the table of functions that the library describes; ITypeInfo::Invoke finds functions, converts arguments and fills in
// default values by what the library says. Nothing is registered.
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public enum Colour { Red = 5 }

[ComVisible(true), InterfaceType(ComInterfaceType.InterfaceIsDual), Guid("71C71A58-03E8-2222-3333-00000078D598")]
public interface ICalls
{
    int Add(int a, int b);
    [return: MarshalAs(UnmanagedType.Struct)] object GetValue(int index);
    void PutValue(int index, [MarshalAs(UnmanagedType.Struct)] object v);
    [return: MarshalAs(UnmanagedType.BStr)] string Texts([MarshalAs(UnmanagedType.BStr)] ref string t, [MarshalAs(UnmanagedType.BStr)] ref string u, double d, [MarshalAs(UnmanagedType.Currency)] decimal c, [MarshalAs(UnmanagedType.VariantBool)] bool f, float s, long q, byte y, short i, DateTime when, Colour e);
    [return: MarshalAs(UnmanagedType.Interface)] ICalls Me1([MarshalAs(UnmanagedType.Interface)] ICalls o);
    int Sum([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_I4)] ref int[] l, [MarshalAs(UnmanagedType.Struct)] object v);
    int Every(int first, IntPtr args);
}

[ComVisible(true), ClassInterface(ClassInterfaceType.None)]
public class Calls : ICalls
{
    public object Held = "none"; public static string Seen;
    public int Add(int a, int b) { return a + b; }
    public object GetValue(int index) { return index + ":" + Held; }
    public void PutValue(int index, object v) { Held = index + "=" + v; }
    public string Texts(ref string t, ref string u, double d, decimal c, bool f, float s, long q, byte y, short i, DateTime when, Colour e)
    {
        string r = string.Format(System.Globalization.CultureInfo.InvariantCulture, "{0}|{1}|{2}|{3}|{4}|{5}|{6}|{7}|{8}|{9}|{10}", t, u, d, c, f, s, q, y, i, when.ToOADate(), (int)e);
        t = "changed"; return r;
    }
    public ICalls Me1(ICalls o) { return o; }
    public int Sum(ref int[] l, object v) { int n = 0; foreach (int x in l) n += x; Seen = v == null ? "null" : v.GetType().Name; return n; }
    public int Every(int first, IntPtr args) { return first; }
}

static class Program
{
    [DllImport("oleaut32", CharSet = CharSet.Unicode)] static extern int LoadTypeLibEx(string f, int kind, out ITypeLib lib);
    [DllImport("oleaut32")] static extern int VariantClear(IntPtr v);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int InvokeFn(IntPtr self, IntPtr obj, int id, short flags, IntPtr disp, IntPtr result, IntPtr excep, out int arg);

    static ITypeInfo info; static IntPtr self; static InvokeFn invoke; static int failed, done;

    // args as a caller gives them; a ref argument comes back in args. The name -3 is that of a value to be set.
    static object Call(string name, int kind, params object[] args)
    {
        var ids = new int[1]; info.GetIDsOfNames(new[] { name }, 1, ids);
        int n = args.Length; IntPtr v = Marshal.AllocHGlobal(24 * n + 24), dp = Marshal.AllocHGlobal(24), named = Marshal.AllocHGlobal(4), res = Marshal.AllocHGlobal(24);
        for (int i = 0; i < 24 * n + 24; i++) Marshal.WriteByte(v, i, 0);
        for (int i = 0; i < 24; i++) Marshal.WriteByte(res, i, 0);
        for (int i = 0; i < n; i++) Marshal.GetNativeVariantForObject(args[i], new IntPtr(v.ToInt64() + 24 * (n - 1 - i)));
        Marshal.WriteInt32(named, -3); Marshal.WriteIntPtr(dp, v); Marshal.WriteIntPtr(dp, 8, kind > 3 ? named : IntPtr.Zero); Marshal.WriteInt32(dp, 16, n); Marshal.WriteInt32(dp, 20, kind > 3 ? 1 : 0);
        IntPtr pi = Marshal.GetComInterfaceForObject(info, typeof(ITypeInfo)); int bad;
        if (invoke == null) invoke = (InvokeFn)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(Marshal.ReadIntPtr(pi), 11 * 8), typeof(InvokeFn));
        int hr = invoke(pi, self, ids[0], (short)kind, dp, kind > 3 ? IntPtr.Zero : res, IntPtr.Zero, out bad);
        Marshal.Release(pi);
        if (hr != 0) return "error " + hr.ToString("X8") + " argument " + bad;
        object r = Marshal.GetObjectForNativeVariant(res); VariantClear(res); return r;
    }

    static void Is(object got, object want, string what) { done++; if (Equals(got, want)) return; failed++; Console.WriteLine("  wrong: " + what + " gives " + (got ?? "nothing") + ", not " + want); }

    static int Main(string[] a)
    {
        try
        {
            ITypeLib lib; Marshal.ThrowExceptionForHR(LoadTypeLibEx(System.IO.Path.GetFullPath(a[0]), 2, out lib));
            var g = typeof(ICalls).GUID; lib.GetTypeInfoOfGuid(ref g, out info);
            var o = new Calls(); self = Marshal.GetComInterfaceForObject(o, typeof(ICalls));
            Is(Call("add", 1, 3, 4), 7, "Add(3, 4)"); Is(Call("ADD", 1, "12"), 5, "Add(\"12\") with the default -7"); Is(Call("Value", 2, 9), "9:none", "Value(9)");
            Is(Call("Value", 4, 2, "new"), null, "Value(2) = new"); Is(o.Held, "2=new", "what was put"); Is(Call("vAlUe", 3, 1), "1:2=new", "Value(1)");
            Is(Call("Texts", 1, "x"), "x|abc|-2.5|-1.5|True|0.5|10000000000|200|-3|2.5|5", "Texts with all defaults");
            Is(Call("Texts", 1, "x", "y", 1, 2, 0, 4, 5L, 6, 7, 8.0, 9), "x|y|1|2|False|4|5|6|7|8|9", "Texts with all arguments");
            Is(ReferenceEquals(Call("Me1", 1, o), o), true, "an object there and back"); Is(Call("Sum", 1, new[] { 1, 2, 3 }), 6, "Sum of an array"); Is(Calls.Seen, "Missing", "an optional Variant that is not given");
            Is((Call("Add", 1, "abc", 1) + "").StartsWith("error 80020005"), true, "a text that is no number"); Is((Call("Me1", 1) + "").StartsWith("error"), true, "a missing argument");
        }
        catch (Exception e) { failed++; Console.WriteLine(e.Message); }
        Console.WriteLine("calls: " + done + " checked, " + failed + " wrong"); return failed == 0 ? 0 : 1;
    }
}
