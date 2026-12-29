// Windows as the judge of the compiler's writer of type libraries (compiler/TypeLibWriter.cls).
// Oracle.exe make spec.txt out.tlb   makes the library that a spec (see Write.bas) describes with Windows' own CreateTypeLib2
// Oracle.exe makeall from to      the same for each .txt in a folder
// Oracle.exe check a.tlb ...         looks up every name and GUID of the libraries, in several cases of letters
// Oracle.exe hash                    says what Windows' hash of names does with each character (code page 1252)
// Nothing is registered and nothing is shown: only files are read and written.
using System;
using System.IO;
using System.Text;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using TYPEATTR = System.Runtime.InteropServices.ComTypes.TYPEATTR;
using FUNCDESC = System.Runtime.InteropServices.ComTypes.FUNCDESC;
using VARDESC = System.Runtime.InteropServices.ComTypes.VARDESC;
using BINDPTR = System.Runtime.InteropServices.ComTypes.BINDPTR;
using DESCKIND = System.Runtime.InteropServices.ComTypes.DESCKIND;

[ComImport, Guid("0002040F-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ICreateTypeLib2
{
    void CreateTypeInfo([MarshalAs(UnmanagedType.LPWStr)] string name, int kind, out ICreateTypeInfo ti);
    void SetName([MarshalAs(UnmanagedType.LPWStr)] string s);
    void SetVersion(short major, short minor);
    void SetGuid(ref Guid g);
    void SetDocString([MarshalAs(UnmanagedType.LPWStr)] string s);
    void SetHelpFileName([MarshalAs(UnmanagedType.LPWStr)] string s);
    void SetHelpContext(int c);
    void SetLcid(int l);
    void SetLibFlags(int f);
    void SaveAllChanges();
}

[ComImport, Guid("00020405-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ICreateTypeInfo
{
    void SetGuid(ref Guid g);
    void SetTypeFlags(int f);
    void SetDocString([MarshalAs(UnmanagedType.LPWStr)] string s);
    void SetHelpContext(int c);
    void SetVersion(short major, short minor);
    void AddRefTypeInfo(ITypeInfo ti, out int h);
    void AddFuncDesc(int index, IntPtr f);
    void AddImplType(int index, int h);
    void SetImplTypeFlags(int index, int f);
    void SetAlignment(short a);
    void SetSchema(IntPtr s);
    void AddVarDesc(int index, IntPtr v);
    void SetFuncAndParamNames(int index, [MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.LPWStr)] string[] names, int count);
    void SetVarName(int index, [MarshalAs(UnmanagedType.LPWStr)] string s);
    void SetTypeDescAlias(IntPtr t);
    void DefineFuncAsDllEntry(int index, IntPtr dll, IntPtr entry);
    void SetFuncDocString(int index, [MarshalAs(UnmanagedType.LPWStr)] string s);
    void SetVarDocString(int index, [MarshalAs(UnmanagedType.LPWStr)] string s);
    void SetFuncHelpContext(int index, int c);
    void SetVarHelpContext(int index, int c);
    void SetMops(int index, IntPtr s);
    void SetTypeIdldesc(IntPtr d);
    void LayOut();
}

static class Oracle
{
    [DllImport("oleaut32", CharSet = CharSet.Unicode)] static extern int CreateTypeLib2(int sys, string file, out ICreateTypeLib2 lib);
    [DllImport("oleaut32", CharSet = CharSet.Unicode)] static extern int LoadTypeLibEx(string f, int kind, out ITypeLib lib);
    [DllImport("oleaut32")] static extern int LHashValOfNameSysA(int sys, int lcid, byte[] name);
    [DllImport("oleaut32", CharSet = CharSet.Unicode)] static extern int LHashValOfNameSys(int sys, int lcid, string name);
    [DllImport("oleaut32")] static extern int LoadRegTypeLib(ref Guid g, short major, short minor, int lcid, out ITypeLib lib);

    static IntPtr Zero(int n) { IntPtr p = Marshal.AllocHGlobal(n); for (int i = 0; i < n; i++) Marshal.WriteByte(p, i, 0); return p; }

    // ---- make

    static string Text(string s)
    {
        var o = new StringBuilder();
        for (int i = 0; i < s.Length; i++)
        {
            if (s[i] != '\\') { o.Append(s[i]); continue; }
            i++;
            if (s[i] == 'u') { o.Append((char)Convert.ToInt32(s.Substring(i + 1, 4), 16)); i += 4; }
            else o.Append(s[i] == 'r' ? '\r' : s[i] == 'n' ? '\n' : '\\');
        }
        return o.ToString();
    }

    static List<ITypeLib> libs = new List<ITypeLib>();
    static List<ICreateTypeInfo> types = new List<ICreateTypeInfo>();
    static List<int> kinds = new List<int>();

    static int Ref(ICreateTypeInfo t, string s)
    {
        string[] p = s.Split(':'); ITypeInfo to; int h;
        if (p[0] == "own") to = (ITypeInfo)types[int.Parse(p[1])];
        else { var g = new Guid(p[1]); libs[int.Parse(p[0])].GetTypeInfoOfGuid(ref g, out to); }
        t.AddRefTypeInfo(to, out h);
        return h;
    }

    // Writes the TYPEDESC of a text like *SA(<own:3>) at p.
    static void Desc(ICreateTypeInfo t, string s, IntPtr p)
    {
        if (s[0] == '*' || s.StartsWith("SA("))
        {
            IntPtr q = Zero(16);
            Desc(t, s[0] == '*' ? s.Substring(1) : s.Substring(3, s.Length - 4), q);
            Marshal.WriteIntPtr(p, q); Marshal.WriteInt16(p, 8, (short)(s[0] == '*' ? 26 : 27));
        }
        else if (s.StartsWith("CA("))
        {
            int cut = 3, depth = 0; while (depth > 0 || s[cut] != ',') { if (s[cut] == '(') depth++; if (s[cut] == ')') depth--; cut++; }
            string[] a = ("," + s.Substring(cut + 1, s.Length - cut - 2)).Split(','); a[0] = s.Substring(3, cut - 3);
            IntPtr q = Zero(20 + 8 * a.Length);
            Desc(t, a[0], q); Marshal.WriteInt16(q, 16, (short)(a.Length - 1));
            for (int i = 1; i < a.Length; i++) { string[] b = a[i].Split(':'); Marshal.WriteInt32(q, 12 + 8 * i, int.Parse(b[0])); Marshal.WriteInt32(q, 16 + 8 * i, int.Parse(b[1])); }
            Marshal.WriteIntPtr(p, q); Marshal.WriteInt16(p, 8, 28);
        }
        else if (s[0] == '<') { Marshal.WriteInt32(p, Ref(t, s.Substring(1, s.Length - 2))); Marshal.WriteInt16(p, 8, 29); }
        else Marshal.WriteInt16(p, 8, short.Parse(s));
    }

    static void Val(string s, IntPtr v)
    {
        int k = s.IndexOf(':'), vt = int.Parse(s.Substring(0, k)); s = s.Substring(k + 1);
        Marshal.WriteInt16(v, (short)vt);
        if (vt == 8) { Marshal.WriteIntPtr(v, 8, Marshal.StringToBSTR(Text(s))); return; }
        var inv = CultureInfo.InvariantCulture;
        if (vt == 4) Marshal.WriteInt32(v, 8, BitConverter.ToInt32(BitConverter.GetBytes(float.Parse(s, inv)), 0));
        else if (vt == 5 || vt == 7) Marshal.WriteInt64(v, 8, BitConverter.DoubleToInt64Bits(double.Parse(s, inv)));
        else if (vt == 6) Marshal.WriteInt64(v, 8, (long)(decimal.Parse(s, inv) * 10000));
        else if (vt == 20) Marshal.WriteInt64(v, 8, long.Parse(s, inv));
        else if (vt == 21) Marshal.WriteInt64(v, 8, (long)ulong.Parse(s, inv));
        else if (vt == 9 || vt == 13) { }
        else if (vt == 3 || vt == 10 || vt == 19 || vt == 22 || vt == 23) Marshal.WriteInt32(v, 8, int.Parse(s, inv));
        else if (vt == 2 || vt == 11) Marshal.WriteInt16(v, 8, short.Parse(s, inv));
        else if (vt == 18) Marshal.WriteInt16(v, 8, (short)ushort.Parse(s, inv));
        else if (vt == 17) Marshal.WriteByte(v, 8, byte.Parse(s, inv));
        else if (vt == 16) Marshal.WriteByte(v, 8, (byte)sbyte.Parse(s, inv));
    }

    class Member { public int Id, Inv, Flags, Ctx, ParamArray; public string Name, Ret, Help; public List<string[]> Params = new List<string[]>(); }

    static void Make(string spec, string to)
    {
        libs.Clear(); types.Clear(); kinds.Clear();
        ICreateTypeLib2 lib = null; ITypeLib std; ITypeInfo disp, unk;
        Guid gStd = new Guid("00020430-0000-0000-C000-000000000046"), gDisp = new Guid("00020400-0000-0000-C000-000000000046"), gUnk = new Guid("00000000-0000-0000-C000-000000000046");
        Marshal.ThrowExceptionForHR(LoadRegTypeLib(ref gStd, 2, 0, 0, out std)); libs.Add(std);
        std.GetTypeInfoOfGuid(ref gDisp, out disp); std.GetTypeInfoOfGuid(ref gUnk, out unk);
        var members = new List<List<Member>>(); var vars = new List<List<string[]>>(); var nVars = new int[10000]; var links = new List<List<string[]>>(); var flags = new List<int>();
        foreach (string line in File.ReadAllLines(spec))
        {
            string[] f = line.Split('\t'); Guid g;
            switch (f[0])
            {
                case "lib":
                    Marshal.ThrowExceptionForHR(CreateTypeLib2(3, to, out lib));
                    lib.SetName(Text(f[1])); g = new Guid(f[2]); lib.SetGuid(ref g); lib.SetVersion((short)ushort.Parse(f[3]), (short)ushort.Parse(f[4])); lib.SetLcid(0);
                    if (f[5] != "") lib.SetDocString(Text(f[5]));
                    if (f[6] != "") lib.SetHelpFileName(Text(f[6]));
                    if (f[7] != "0") lib.SetHelpContext(int.Parse(f[7]));
                    break;
                case "import":
                    ITypeLib l; Marshal.ThrowExceptionForHR(LoadTypeLibEx(Environment.ExpandEnvironmentVariables(f[5]), 2, out l)); libs.Add(l);
                    break;
                case "type":
                    ICreateTypeInfo t; int k = int.Parse(f[1]), fl = Convert.ToInt32(f[4], 16);
                    lib.CreateTypeInfo(Text(f[2]), k == 4 && (fl & 0x40) != 0 ? 3 : k, out t);
                    g = new Guid(f[3]); t.SetGuid(ref g); t.SetTypeFlags(fl); t.SetVersion(1, 0); if (k == 1) t.SetAlignment(8);
                    if (f[5] != "") t.SetDocString(Text(f[5]));
                    types.Add(t); kinds.Add(k); members.Add(new List<Member>()); vars.Add(new List<string[]>()); links.Add(new List<string[]>()); flags.Add(fl);
                    if (k == 4 || k == 3) { int h; t.AddRefTypeInfo(k == 3 ? unk : disp, out h); t.AddImplType(0, h); }
                    break;
                case "const":
                case "field":
                    vars[int.Parse(f[1])].Add(f);
                    break;
                case "alias": case "impl":
                    links[int.Parse(f[1])].Add(f);
                    break;
                case "member":
                    var m = new Member(); m.Name = Text(f[2]); m.Id = Convert.ToInt32(f[3], 16); m.Inv = int.Parse(f[4]); m.Flags = Convert.ToInt32(f[5], 16); m.Ret = f[6]; m.Help = Text(f[7]); m.Ctx = int.Parse(f[8]);
                    members[int.Parse(f[1])].Add(m);
                    break;
                case "param":
                    members[int.Parse(f[1])][int.Parse(f[2])].Params.Add(f);
                    break;
                case "paramarray":
                    members[int.Parse(f[1])][int.Parse(f[2])].ParamArray = 1;
                    break;
            }
        }
        for (int i = 0; i < types.Count; i++)
        {
            int slot = kinds[i] == 3 ? 3 : 7, count = 0; bool vtable = kinds[i] == 3 || (flags[i] & 0x40) != 0;
            int impls = 0;
            foreach (string[] f in links[i])
            {
                if (f[0] == "alias") { IntPtr d = Zero(16); Desc(types[i], f[2], d); types[i].SetTypeDescAlias(d); continue; }
                types[i].AddImplType(impls, Ref(types[i], "own:" + f[2]));
                if (f[3] != "0") types[i].SetImplTypeFlags(impls, int.Parse(f[3]));
                impls++;
            }
            foreach (string[] f in vars[i])
            {
                int n = nVars[i]++; IntPtr v = Zero(64);
                if (f[0] == "const")
                {
                    IntPtr w = Zero(24); Val(f[3], w);
                    Marshal.WriteInt32(v, 0x40000000 + n); Marshal.WriteIntPtr(v, 16, w); Marshal.WriteInt32(v, 60, 2);
                    int vt = Marshal.ReadInt16(w); Marshal.WriteInt16(v, 32, (short)(vt == 3 ? 22 : vt));
                }
                else { Marshal.WriteInt32(v, 0x40000000 + n); Desc(types[i], f[3], new IntPtr(v.ToInt64() + 24)); }
                types[i].AddVarDesc(n, v); types[i].SetVarName(n, Text(f[2]));
                if (f[4] != "") types[i].SetVarDocString(n, Text(f[4]));
            }
            foreach (Member m in members[i])
            {
                IntPtr u = Zero(88), pp = Zero(32 * (m.Params.Count + 1)); var names = new List<string>(); names.Add(m.Name);
                Marshal.WriteInt32(u, m.Id); Marshal.WriteIntPtr(u, 16, pp);
                Marshal.WriteInt32(u, 24, vtable ? 1 : 4); Marshal.WriteInt32(u, 28, m.Inv); Marshal.WriteInt32(u, 32, 4);
                Marshal.WriteInt16(u, 36, (short)m.Params.Count); Marshal.WriteInt16(u, 38, (short)-m.ParamArray);
                Marshal.WriteInt16(u, 40, (short)(vtable ? slot * 8 : 0)); slot++;
                Desc(types[i], m.Ret, new IntPtr(u.ToInt64() + 48)); Marshal.WriteInt16(u, 80, (short)m.Flags);
                for (int k = 0; k < m.Params.Count; k++)
                {
                    string[] f = m.Params[k]; IntPtr e = new IntPtr(pp.ToInt64() + 32 * k); int fl = Convert.ToInt32(f[5], 16);
                    Desc(types[i], f[4], e);
                    if (f[6] != "") { fl |= 0x20; IntPtr x = Zero(32); Marshal.WriteInt32(x, 32); Val(f[6], new IntPtr(x.ToInt64() + 8)); Marshal.WriteIntPtr(e, 16, x); }
                    Marshal.WriteInt16(e, 24, (short)fl); names.Add(Text(f[3]));
                }
                try { types[i].AddFuncDesc(count, u); } catch (Exception e) { throw new Exception("function " + m.Name + " of type " + i + ": " + e.Message); }
                // the value parameter of a property to be set has no name of its own to Windows
                if ((m.Inv & 12) != 0) names.RemoveAt(names.Count - 1);
                types[i].SetFuncAndParamNames(count, names.ToArray(), names.Count);
                if (m.Help != "") types[i].SetFuncDocString(count, m.Help);
                if (m.Ctx != 0) types[i].SetFuncHelpContext(count, m.Ctx);
                count++;
            }
        }
        foreach (ICreateTypeInfo t in types) t.LayOut();
        lib.SaveAllChanges();
    }

    // ---- check

    static int looked, bad;
    // The same name in two enums, or for an enum's member and a type, has no one meaning in the library.
    static bool Ambiguous(Exception e) { return Marshal.GetHRForException(e) == unchecked((int)0x8002802C); }
    static void Is(bool ok, string what) { looked++; if (!ok && bad++ < 20) Console.WriteLine("  wrong: " + what); }

    delegate int FindNameFn(IntPtr self, IntPtr name, int hash, [Out] IntPtr[] infos, [Out] int[] ids, ref short count);
    delegate int IsNameFn(IntPtr self, IntPtr name, int hash, out int yes);

    static string[] Cases(string s) { return new[] { s, s.ToUpperInvariant(), s.ToLowerInvariant() }; }

    static void Check(string file)
    {
        looked = 0; bad = 0;
        ITypeLib lib; int hr = LoadTypeLibEx(Path.GetFullPath(file), 2, out lib);
        if (hr != 0) { Console.WriteLine(file + ": not loaded, " + hr.ToString("X8")); return; }
        IntPtr pl = Marshal.GetComInterfaceForObject(lib, typeof(ITypeLib)), vt = Marshal.ReadIntPtr(pl);
        var isName = (IsNameFn)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(vt, 10 * 8), typeof(IsNameFn));
        var findName = (FindNameFn)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(vt, 11 * 8), typeof(FindNameFn));
        ITypeComp libComp; lib.GetTypeComp(out libComp);
        for (int i = 0; i < lib.GetTypeInfoCount(); i++)
        {
            ITypeInfo ti, back; lib.GetTypeInfo(i, out ti); IntPtr pa; ti.GetTypeAttr(out pa);
            var a = (TYPEATTR)Marshal.PtrToStructure(pa, typeof(TYPEATTR)); ti.ReleaseTypeAttr(pa);
            string name, d, hf; int c; ti.GetDocumentation(-1, out name, out d, out c, out hf);
            if (a.guid != Guid.Empty)
            {
                try { lib.GetTypeInfoOfGuid(ref a.guid, out back); ITypeLib l2; int ix; back.GetContainingTypeLib(out l2, out ix); Is(ix == i, "GUID of " + name + " gives type " + ix); }
                catch (Exception e) { Is(false, "GUID of " + name + ": " + e.Message); }
            }
            var all = new List<string>(); all.Add(name);
            foreach (string s in Cases(name))
                try { ITypeInfo x; ITypeComp y; libComp.BindType(s, LHashValOfNameSys(3, 0, s), out x, out y); Is((int)a.typekind == 5 || x != null, "BindType " + s); if (x != null) { ITypeLib l2; int ix; x.GetContainingTypeLib(out l2, out ix); Is(ix == i || (int)a.typekind == 6, "BindType " + s + " gives type " + ix); } }
                catch (Exception e) { Is(false, "BindType " + s + ": " + e.Message); }
            ITypeComp comp; ti.GetTypeComp(out comp);
            for (int k = 0; k < a.cFuncs; k++)
            {
                IntPtr pf; ti.GetFuncDesc(k, out pf); var u = (FUNCDESC)Marshal.PtrToStructure(pf, typeof(FUNCDESC));
                bool result = u.cParams > 0 && (Marshal.ReadInt16(u.lprgelemdescParam, 32 * u.cParams - 8) & 8) != 0 || ((int)u.invkind & 12) != 0; ti.ReleaseFuncDesc(pf);
                var nm = new string[u.cParams + 1]; int got; ti.GetNames(u.memid, nm, nm.Length, out got);
                if ((u.memid & 0x7FFF0000) == 0x60000000 || (u.memid & 0x7FFF0000) == 0x60010000) continue;      // IUnknown and IDispatch
                all.Add(nm[0]);       // (to IsName and FindName the name of a parameter is no name)
                foreach (string s in Cases(nm[0]))
                {
                    var ids = new int[1]; try { ti.GetIDsOfNames(new[] { s }, 1, ids); Is(ids[0] == u.memid, "GetIDsOfNames " + name + "." + s + " " + ids[0].ToString("X")); } catch (Exception e) { Is(false, "GetIDsOfNames " + name + "." + s + ": " + e.Message); }
                    ITypeInfo x; DESCKIND dk; BINDPTR bp; comp.Bind(s, LHashValOfNameSys(3, 0, s), (short)u.invkind, out x, out dk, out bp); Is(dk == DESCKIND.DESCKIND_FUNCDESC, "Bind " + name + "." + s + " " + dk);
                    if (dk == DESCKIND.DESCKIND_FUNCDESC) { Is(Marshal.ReadInt32(bp.lpfuncdesc) == u.memid && Marshal.ReadInt32(bp.lpfuncdesc, 28) == (int)u.invkind, "Bind " + name + "." + s + " finds another"); x.ReleaseFuncDesc(bp.lpfuncdesc); }
                }
                if (result && got == u.cParams + 1) got--;       // (to GetIDsOfNames a result or a value to be set is no parameter)
                if (got > 1)
                {
                    var ids = new int[got]; var up = new string[got]; bool whole = true;
                    for (int q = 0; q < got; q++) { up[q] = (nm[q] ?? "").ToUpperInvariant(); if (up[q] == "") whole = false; }
                    if (whole) try { ti.GetIDsOfNames(up, got, ids); bool ok = ids[0] == u.memid; for (int q = 1; q < got; q++) ok &= ids[q] == q - 1; Is(ok, "parameters of " + name + "." + nm[0]); } catch (Exception e) { Is(false, "parameters of " + name + "." + string.Join(" ", nm) + ": " + e.Message); }
                }
            }
            for (int k = 0; k < a.cVars; k++)
            {
                IntPtr pv; ti.GetVarDesc(k, out pv); var v = (VARDESC)Marshal.PtrToStructure(pv, typeof(VARDESC)); ti.ReleaseVarDesc(pv);
                var nm = new string[1]; int got; ti.GetNames(v.memid, nm, 1, out got); all.Add(nm[0]);
                foreach (string s in Cases(nm[0]))
                {
                    ITypeInfo x; DESCKIND dk; BINDPTR bp; comp.Bind(s, LHashValOfNameSys(3, 0, s), 0, out x, out dk, out bp); Is(dk == DESCKIND.DESCKIND_VARDESC, "Bind " + name + "." + s + " " + dk);
                    if (dk == DESCKIND.DESCKIND_VARDESC) x.ReleaseVarDesc(bp.lpvardesc);
                    if ((int)a.typekind == 0) try { libComp.Bind(s, LHashValOfNameSys(3, 0, s), 0, out x, out dk, out bp); Is(dk == DESCKIND.DESCKIND_VARDESC || dk == DESCKIND.DESCKIND_TYPECOMP, "Bind " + s + " in the library " + dk); } catch (Exception e) { if (!Ambiguous(e)) throw; }
                }
            }
            foreach (string n in all) foreach (string s in Cases(n))
            {
                IntPtr p = Marshal.AllocHGlobal(1024); Marshal.Copy((s + "\0").ToCharArray(), 0, p, s.Length + 1);
                int yes; hr = isName(pl, p, 0, out yes); string t = Marshal.PtrToStringUni(p);
                Is(hr == 0 && yes != 0 && string.Equals(t, s, StringComparison.OrdinalIgnoreCase), "IsName " + s + " " + hr.ToString("X") + " " + yes + " " + t);
                Marshal.Copy((s + "\0").ToCharArray(), 0, p, s.Length + 1);
                var infos = new IntPtr[50]; var ids = new int[50]; short cnt = 50; hr = findName(pl, p, 0, infos, ids, ref cnt);
                bool member = false; for (int q = 0; q < cnt && hr == 0; q++) if (infos[q] != IntPtr.Zero) { member = true; Marshal.Release(infos[q]); }
                Is(hr == 0, "FindName " + s + " " + hr.ToString("X")); found += member ? 1 : 0;
                Marshal.FreeHGlobal(p);
            }
        }
        for (int k = 0; k < 200; k++) { IntPtr p = Marshal.StringToHGlobalUni("NoSuchName" + k); int yes; isName(pl, p, 0, out yes); Is(yes == 0, "a name that is not there is found"); Marshal.FreeHGlobal(p); }
        Console.WriteLine(file + ": " + looked + " lookups, " + bad + " wrong, " + found + " names found with FindName"); found = 0;
    }
    static int found;

    static int Main(string[] args)
    {
        try { Run(args); return 0; }
        catch (Exception e) { Console.WriteLine(e.Message); return 1; }      // (an error must not open a window)
    }

    static void Run(string[] args)
    {
        CultureInfo.DefaultThreadCurrentCulture = CultureInfo.InvariantCulture; System.Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.InvariantCulture;
        if (args[0] == "make") { Make(args[1], Path.GetFullPath(args[2])); Console.WriteLine("made " + args[2]); }
        else if (args[0] == "makeall") foreach (string s in Directory.GetFiles(args[1], "*.txt")) try { Make(s, Path.GetFullPath(Path.Combine(args[2], Path.GetFileNameWithoutExtension(s) + ".tlb"))); } catch (Exception e) { Console.WriteLine(s + ": " + e.Message); }
        else if (args[0] == "check") for (int i = 1; i < args.Length; i++) try { Check(args[i]); } catch (Exception e) { Console.WriteLine(args[i] + ": " + e.Message); }
        else if (args[0] == "hash")
        {
            foreach (string s in new[] { "", "a", "A", "b", "B", "ab", "AB", "MouseEnter", "MouseClientButton" }) Console.WriteLine("\"" + s + "\" " + LHashValOfNameSysA(3, 0, Encoding.ASCII.GetBytes(s + "\0")).ToString("X8") + " " + LHashValOfNameSysA(1, 0, Encoding.ASCII.GetBytes(s + "\0")).ToString("X8") + " " + LHashValOfNameSysA(3, 0x409, Encoding.ASCII.GetBytes(s + "\0")).ToString("X8"));
            for (int c = 1; c < 256; c++) Console.Write(c + "=" + (LHashValOfNameSysA(3, 0, new byte[] { (byte)c, 0 }) & 0xFFFF).ToString("X4") + (c % 16 == 15 ? "\n" : " "));
            Console.WriteLine();
            foreach (int l in new[] { 0x409, 0x406, 0x407, 0x41D, 0x415, 0x419, 0x411, 0x800, 0x400 })
            {
                Console.Write("lcid " + l.ToString("X") + " differs:");
                for (int c = 1; c < 256; c++) if ((LHashValOfNameSysA(3, l, new byte[] { (byte)c, 0 }) & 0xFFFF) != (LHashValOfNameSysA(3, 0, new byte[] { (byte)c, 0 }) & 0xFFFF)) Console.Write(" " + c);
                Console.WriteLine();
            }
        }
    }
}
