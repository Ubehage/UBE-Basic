// Writes what Windows says about type libraries as text, for comparing with the compiler's own reader (compiler/TypeLibrary.cls).
// Dump.exe list list.txt     writes a line "name|path" for each registered library of this PC
// Dump.exe list.txt folder  folder gets name.tlb (the bytes) and name.txt for each line
using System;
using System.IO;
using System.Text;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Collections.Generic;
using Microsoft.Win32;
using TYPEDESC = System.Runtime.InteropServices.ComTypes.TYPEDESC;
using ELEMDESC = System.Runtime.InteropServices.ComTypes.ELEMDESC;
using FUNCDESC = System.Runtime.InteropServices.ComTypes.FUNCDESC;
using VARDESC = System.Runtime.InteropServices.ComTypes.VARDESC;
using TYPEATTR = System.Runtime.InteropServices.ComTypes.TYPEATTR;
using TYPELIBATTR = System.Runtime.InteropServices.ComTypes.TYPELIBATTR;
using IMPLTYPEFLAGS = System.Runtime.InteropServices.ComTypes.IMPLTYPEFLAGS;

static class Dump
{
    [DllImport("oleaut32", CharSet = CharSet.Unicode)] static extern int LoadTypeLibEx(string f, int kind, out ITypeLib lib);
    [DllImport("oleaut32")] static extern int VariantClear(IntPtr v);
    [DllImport("kernel32", CharSet = CharSet.Unicode)] static extern IntPtr LoadLibraryEx(string f, IntPtr h, int flags);
    [DllImport("kernel32", CharSet = CharSet.Unicode)] static extern IntPtr FindResource(IntPtr m, IntPtr name, string type);
    [DllImport("kernel32")] static extern IntPtr LoadResource(IntPtr m, IntPtr r);
    [DllImport("kernel32")] static extern IntPtr LockResource(IntPtr r);
    [DllImport("kernel32")] static extern int SizeofResource(IntPtr m, IntPtr r);
    [DllImport("kernel32")] static extern bool FreeLibrary(IntPtr m);

    static StringBuilder o;
    static Guid own;

    static string Bstr(IntPtr p) { return p == IntPtr.Zero ? "" : Marshal.PtrToStringBSTR(p); }
    static string Q(string s) { return s == null ? "-" : "\"" + s.Replace("\\", "\\\\").Replace("\r", "\\r").Replace("\n", "\\n") + "\""; }

    static string RefName(ITypeInfo ti, int h)
    {
        try
        {
            ITypeInfo r; ti.GetRefTypeInfo(h, out r);
            ITypeLib l; int ix; r.GetContainingTypeLib(out l, out ix);
            IntPtr pl; l.GetLibAttr(out pl); Guid g = ((TYPELIBATTR)Marshal.PtrToStructure(pl, typeof(TYPELIBATTR))).guid; l.ReleaseTLibAttr(pl);
            if (g == own) return "own:" + ix;
            r.GetTypeAttr(out pl); Guid tg = ((TYPEATTR)Marshal.PtrToStructure(pl, typeof(TYPEATTR))).guid; r.ReleaseTypeAttr(pl);
            return g.ToString("D").ToUpper() + ":i" + ix + ":g" + tg.ToString("D").ToUpper();
        }
        catch (Exception) { return "?"; }
    }

    static string Type(ITypeInfo ti, TYPEDESC t)
    {
        int vt = (ushort)t.vt;
        if (vt == 26) return "*" + Type(ti, (TYPEDESC)Marshal.PtrToStructure(t.lpValue, typeof(TYPEDESC)));
        if (vt == 27) return "SA(" + Type(ti, (TYPEDESC)Marshal.PtrToStructure(t.lpValue, typeof(TYPEDESC))) + ")";
        if (vt == 28)
        {
            var e = (TYPEDESC)Marshal.PtrToStructure(t.lpValue, typeof(TYPEDESC));
            int n = Marshal.ReadInt16(t.lpValue, Marshal.SizeOf(typeof(TYPEDESC)));
            string s = "CA(" + Type(ti, e);
            for (int i = 0; i < n; i++)
                s += "," + Marshal.ReadInt32(t.lpValue, Marshal.SizeOf(typeof(TYPEDESC)) + 4 + 8 * i) + ":" + Marshal.ReadInt32(t.lpValue, Marshal.SizeOf(typeof(TYPEDESC)) + 8 + 8 * i);
            return s + ")";
        }
        if (vt == 29) return "<" + RefName(ti, (int)t.lpValue.ToInt64()) + ">";
        return vt.ToString();
    }

    static string Value(IntPtr v)
    {
        int vt = (ushort)Marshal.ReadInt16(v);
        switch (vt)
        {
            case 0: case 1: return vt + ":";
            case 8: return "8:" + Q(Bstr(Marshal.ReadIntPtr(v, 8)) ?? "");
            case 2: case 11: case 18: return vt + ":" + ((ushort)Marshal.ReadInt16(v, 8)).ToString("X4");
            case 16: case 17: return vt + ":" + Marshal.ReadByte(v, 8).ToString("X2");
            case 3: case 4: case 10: case 19: case 22: case 23: case 25: return vt + ":" + Marshal.ReadInt32(v, 8).ToString("X8");
            case 9: case 13: return vt + ":" + (Marshal.ReadIntPtr(v, 8) == IntPtr.Zero ? "0" : "x");
            default: return vt + ":" + Marshal.ReadInt64(v, 8).ToString("X16");
        }
    }

    static string Doc(ITypeInfo ti, int id)
    {
        string n, d, f; int c;
        try { ti.GetDocumentation(id, out n, out d, out c, out f); } catch (Exception) { return "?"; }
        return " help " + c.ToString("X") + " " + Q(d);
    }

    static void One(ITypeInfo ti, int index)
    {
        IntPtr pa; ti.GetTypeAttr(out pa);
        var a = (TYPEATTR)Marshal.PtrToStructure(pa, typeof(TYPEATTR));
        string n, d, f; int c; ti.GetDocumentation(-1, out n, out d, out c, out f);
        o.Append("type " + index + " " + n + " kind " + (int)a.typekind + " guid " + a.guid.ToString("D").ToUpper() + " flags " + ((int)(ushort)a.wTypeFlags).ToString("X") +
            " version " + (ushort)a.wMajorVerNum + "." + (ushort)a.wMinorVerNum + " size " + a.cbSizeInstance + " align " + a.cbAlignment + " vft " + a.cbSizeVft +
            " funcs " + a.cFuncs + " vars " + a.cVars + " impls " + a.cImplTypes + " help " + c.ToString("X") + " " + Q(d) + "\n");
        if ((int)a.typekind == 6) o.Append("  alias " + Type(ti, a.tdescAlias) + "\n");
        for (int i = 0; i < a.cImplTypes; i++)
        {
            try
            {
                int h; ti.GetRefTypeOfImplType(i, out h); IMPLTYPEFLAGS fl; ti.GetImplTypeFlags(i, out fl);
                o.Append("  impl " + RefName(ti, h) + " flags " + (int)fl + "\n");
            }
            catch (Exception) { o.Append("  impl ?\n"); }
        }
        for (int i = 0; i < a.cVars; i++)
        {
            IntPtr pv; ti.GetVarDesc(i, out pv);
            var v = (VARDESC)Marshal.PtrToStructure(pv, typeof(VARDESC));
            var nm = new string[1]; int got; ti.GetNames(v.memid, nm, 1, out got);
            o.Append("  var " + (got > 0 ? nm[0] : "-") + " id " + v.memid.ToString("X8") + " kind " + (int)v.varkind + " flags " + v.wVarFlags.ToString("X") + " type " + Type(ti, v.elemdescVar.tdesc) +
                (v.varkind == VARKIND.VAR_CONST ? " = " + Value(v.desc.lpvarValue) : " at " + v.desc.oInst) + Doc(ti, v.memid) + "\n");
            ti.ReleaseVarDesc(pv);
        }
        for (int i = 0; i < a.cFuncs; i++)
        {
            IntPtr pf; ti.GetFuncDesc(i, out pf);
            var u = (FUNCDESC)Marshal.PtrToStructure(pf, typeof(FUNCDESC));
            var nm = new string[u.cParams + 2]; int got; ti.GetNames(u.memid, nm, u.cParams + 2, out got);
            o.Append("  func " + (got > 0 ? nm[0] : "-") + " id " + u.memid.ToString("X8") + " kind " + (int)u.funckind + " invoke " + (int)u.invkind + " call " + (int)u.callconv + " flags " + u.wFuncFlags.ToString("X") +
                " vft " + u.oVft + " opt " + u.cParamsOpt + " returns " + Type(ti, u.elemdescFunc.tdesc));
            if ((int)a.typekind == 2)
            {
                IntPtr dll = Marshal.AllocHGlobal(8), en = Marshal.AllocHGlobal(8), or = Marshal.AllocHGlobal(8);
                try
                {
                    Marshal.WriteInt64(dll, 0); Marshal.WriteInt64(en, 0); Marshal.WriteInt64(or, 0);
                    ti.GetDllEntry(u.memid, u.invkind, dll, en, or);
                    o.Append(" dll " + Q(Bstr(Marshal.ReadIntPtr(dll)) ?? "") + " entry " + (Marshal.ReadIntPtr(en) == IntPtr.Zero ? "#" + (ushort)Marshal.ReadInt16(or) : Q(Bstr(Marshal.ReadIntPtr(en)))));
                }
                catch (Exception) { o.Append(" dll ?"); }
            }
            o.Append(Doc(ti, u.memid) + "\n");
            for (int k = 0; k < u.cParams; k++)
            {
                IntPtr pe = new IntPtr(u.lprgelemdescParam.ToInt64() + k * Marshal.SizeOf(typeof(ELEMDESC)));
                var e = (ELEMDESC)Marshal.PtrToStructure(pe, typeof(ELEMDESC));
                int fl = (int)(ushort)e.desc.paramdesc.wParamFlags;
                o.Append("    param " + (k + 1 < got ? nm[k + 1] : "-") + " " + Type(ti, e.tdesc) + " flags " + fl.ToString("X"));
                if ((fl & 0x20) != 0 && e.desc.paramdesc.lpVarValue != IntPtr.Zero) o.Append(" = " + Value(new IntPtr(e.desc.paramdesc.lpVarValue.ToInt64() + 8)));
                o.Append("\n");
            }
            ti.ReleaseFuncDesc(pf);
        }
        ti.ReleaseTypeAttr(pa);
    }

    static byte[] Bytes(string path)
    {
        string file = path; int id = 1;
        if (!File.Exists(file)) { int p = path.LastIndexOf('\\'); id = int.Parse(path.Substring(p + 1)); file = path.Substring(0, p); }
        byte[] b = File.ReadAllBytes(file);
        if (b.Length > 4 && b[0] == 'M' && b[1] == 'S' && b[2] == 'F' && b[3] == 'T' || b.Length > 4 && b[0] == 'S' && b[1] == 'L' && b[2] == 'T' && b[3] == 'G') return b;
        IntPtr m = LoadLibraryEx(file, IntPtr.Zero, 0x22), r = FindResource(m, new IntPtr(id), "TYPELIB");
        if (r == IntPtr.Zero) return null;
        b = new byte[SizeofResource(m, r)]; Marshal.Copy(LockResource(LoadResource(m, r)), b, 0, b.Length); FreeLibrary(m);
        return b;
    }

    static void List(string to)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase); var lines = new List<string>();
        using (var root = Registry.ClassesRoot.OpenSubKey("TypeLib"))
            foreach (string g in root.GetSubKeyNames()) using (var kg = root.OpenSubKey(g))
                foreach (string v in kg.GetSubKeyNames()) using (var kv = kg.OpenSubKey(v))
                    foreach (string l in kv.GetSubKeyNames())
                        foreach (string s in new[] { "win64", "win32" })
                            using (var k = kv.OpenSubKey(l + "\\" + s))
                            {
                                if (k == null) continue;
                                string p = Environment.ExpandEnvironmentVariables(k.GetValue("") as string ?? "").Trim('"'), file = p;
                                if (p == "" || !seen.Add(p)) continue;
                                try { if (!File.Exists(file)) file = Path.GetDirectoryName(p); if (!File.Exists(file)) continue; } catch (Exception) { continue; }
                                string n = lines.Count.ToString("d3") + "_";
                                foreach (char c in Path.GetFileName(file)) n += char.IsLetterOrDigit(c) && c < 128 ? c : '_';
                                lines.Add(n + "|" + p);
                            }
        File.WriteAllLines(to, lines); Console.WriteLine(lines.Count + " libraries");
    }

    static void Main(string[] args)
    {
        if (args[0] == "list") { List(args[1]); return; }
        foreach (string line in File.ReadAllLines(args[0]))
        {
            string[] p = line.Split('|');
            try
            {
                byte[] b = Bytes(p[1]);
                if (b == null) { Console.WriteLine(p[0] + ": no library in " + p[1]); continue; }
                string tlb = Path.Combine(args[1], p[0] + ".tlb");
                File.WriteAllBytes(tlb, b);
                ITypeLib lib; int hr = LoadTypeLibEx(tlb, 2, out lib);
                if (hr != 0) { Console.WriteLine(p[0] + ": " + hr.ToString("X8")); File.Delete(tlb); continue; }
                o = new StringBuilder();
                IntPtr pa; lib.GetLibAttr(out pa); var a = (TYPELIBATTR)Marshal.PtrToStructure(pa, typeof(TYPELIBATTR));
                own = a.guid;
                string n, d, f; int c; lib.GetDocumentation(-1, out n, out d, out c, out f);
                o.Append("library " + n + " guid " + a.guid.ToString("D").ToUpper() + " version " + (ushort)a.wMajorVerNum + "." + (ushort)a.wMinorVerNum + " lcid " + a.lcid.ToString("X") + " sys " + (int)a.syskind +
                    " flags " + ((int)(ushort)a.wLibFlags).ToString("X") + " help " + c.ToString("X") + " " + Q(d) + " " + Q(f == null ? null : f.Substring(f.LastIndexOf((char)92) + 1)) + "\n");
                int k = lib.GetTypeInfoCount();
                for (int i = 0; i < k; i++) { ITypeInfo ti; lib.GetTypeInfo(i, out ti); One(ti, i); }
                File.WriteAllText(Path.Combine(args[1], p[0] + ".txt"), o.ToString(), new UTF8Encoding(false));
                Console.WriteLine(p[0] + ": " + (char)b[0] + (char)b[1] + (char)b[2] + (char)b[3] + " " + b.Length + " bytes, " + k + " types");
            }
            catch (Exception e) { Console.WriteLine(p[0] + ": " + e.Message); }
        }
    }
}
