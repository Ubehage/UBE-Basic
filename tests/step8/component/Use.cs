// (compiled with -d:FAR it uses UbeFar.exe, the same classes in an ActiveX EXE)
// Uses UbeParts.dll through its type library (early bound) and by name. Written for tlbimp-less use: the interfaces are declared here.
using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

static class Use
{
    static int bad, count;
    static void Check(string what, object got, object wanted)
    {
        count++;
        if (Convert.ToString(got) != Convert.ToString(wanted)) { bad++; Console.WriteLine("WRONG " + what + ": got <" + got + ">, wanted <" + wanted + ">"); }
    }

    [DllImport("oleaut32", CharSet = CharSet.Unicode, PreserveSig = false)] static extern void LoadTypeLibEx(string file, int kind, out ITypeLib lib);

    // What the type library tells about Type: its own text, that of Member with its help number, whether Member is hidden, and how many interfaces.
    static string Described(string type, string member)
    {
        ITypeLib lib; LoadTypeLibEx(File, 2, out lib);
        string name, text, file, about = ""; int number; IntPtr p;
        for (int i = 0; i < lib.GetTypeInfoCount(); i++)
        {
            lib.GetDocumentation(i, out name, out text, out number, out file);
            if (name != type && name != "_" + type) continue;
            ITypeInfo t; lib.GetTypeInfo(i, out t); t.GetTypeAttr(out p);
            var a = (System.Runtime.InteropServices.ComTypes.TYPEATTR)Marshal.PtrToStructure(p, typeof(System.Runtime.InteropServices.ComTypes.TYPEATTR));
            t.ReleaseTypeAttr(p);
            if (name == type) { about += "[" + text + " " + a.cImplTypes + "]"; continue; }
            for (int k = 0; k < a.cFuncs; k++)
            {
                t.GetFuncDesc(k, out p);
                var f = (System.Runtime.InteropServices.ComTypes.FUNCDESC)Marshal.PtrToStructure(p, typeof(System.Runtime.InteropServices.ComTypes.FUNCDESC));
                t.ReleaseFuncDesc(p);
                t.GetDocumentation(f.memid, out name, out text, out number, out file);
                if (name == member) { about += "(" + text + " " + number + " " + f.wFuncFlags + ")"; break; }
            }
        }
        return about;
    }

#if FAR
    const string Part = "UbeFar", File = "UbeFar.exe", EventsId = "19A28874-8251-3FAD-B7CA-18EC9C5729FD";
#else
    const string Part = "UbeParts", File = "UbeParts.dll", EventsId = "AECD91AF-7772-3151-8F32-38877A56DAAB";
#endif
    [ComImport, Guid(EventsId), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IEvents
    {
        [DispId(1)] void Changed(int oldValue, int newValue);
        [DispId(2)] void Asking(string question, ref bool cancel);
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public class Sink : IEvents
    {
        public string Notes = "";
        public bool Refuse;
        public void Changed(int o, int n) { Notes += "[changed " + o + " " + n + "]"; }
        public void Asking(string q, ref bool cancel) { Notes += "[asking " + q + "]"; if (Refuse) cancel = true; }
    }

    [STAThread]
    static int Main()
    {
        Check("Greet described", Described("Gauge", "Greet"), "(Greets, several times when wanted. 77 0)[A gauge with a \"needle\" 2]");
        Check("Label described", Described("Gauge", "Label"), "(What stands on it. 0 64)[A gauge with a \"needle\" 2]");
        Check("Box described", Described("Box", ""), "[ 2]");
        Type t = Type.GetTypeFromProgID(Part + ".Gauge");
        dynamic g = Activator.CreateInstance(t);
        g.Label = "Oil"; Check("Label", g.Label, "Oil");
        g.Value = 12; Check("Value", g.Value, 12);
        int a = 1, b = 2;
        g.Swap(ref a, ref b); Check("Swap", a + " " + b, "2 1");
        string s = "abc"; g.Upper(ref s); Check("Upper", s, "ABC");
        Check("BigOne", g.BigOne(5000000000L), "10000000000");
        Check("Greet", g.Greet(Times: 2), "Hello world.Hello world.");
        Check("Sum", g.Sum(1, 2.5), 3.5);
        try { g.Fail(5); Check("Fail", "none", ""); } catch (Exception e) { Check("Fail", e.Message + " " + e.Source, "Failed with 5 Gauge"); }
        var sink = new Sink();
        Guid id = typeof(IEvents).GUID;
        IConnectionPoint cp; int cookie;
        ((IConnectionPointContainer)(object)g).FindConnectionPoint(ref id, out cp);
        cp.Advise(sink, out cookie);
        g.Value = 5; sink.Refuse = true; g.Value = 6; Check("refused", g.Value, 5);
        cp.Unadvise(cookie);
        g.Value = 7;
        Check("events", sink.Notes, "[asking to 5][changed 12 5][asking to 6]");
        // an own thread of another apartment
        object box = g; string far = "";
        var th = new System.Threading.Thread(() => { try { dynamic q = box; far = q.Label; } catch (Exception e) { far = e.GetType().Name + " " + e.Message; } });
        th.SetApartmentState(System.Threading.ApartmentState.MTA);
        th.Start(); while (!th.Join(10)) System.Windows.Forms.Application.DoEvents();
        Check("other apartment", far, "Oil");
        Marshal.FinalReleaseComObject((object)g);
        Console.WriteLine("C#: " + count + " checks, " + bad + " wrong");
        return bad;
    }
}
