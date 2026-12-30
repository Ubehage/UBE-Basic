// The controls of UbeBare.ocx on a form of .NET (WinForms' AxHost), which wants each to have a window. It prints what is wrong.
using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

public class Ax : AxHost
{
    public Ax(string name) : base(Type.GetTypeFromProgID(name).GUID.ToString()) { }
    public object Do(string name, BindingFlags how, params object[] a) { object o = GetOcx(); return o.GetType().InvokeMember(name, how, null, o, a); }
    public object Get(string name) { return Do(name, BindingFlags.GetProperty); }
}

public class BareAx : Form
{
    [DllImport("user32")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32")] static extern IntPtr WindowFromPoint(Point p);
    [DllImport("user32")] static extern IntPtr GetAncestor(IntPtr h, int f);
    [DllImport("user32")] static extern void mouse_event(int f, int x, int y, int d, IntPtr e);
    static int good, bad;
    static void Check(string what, object got, object want)
    {
        if (got.ToString() == want.ToString()) { good++; Console.WriteLine("ok " + what); }
        else { bad++; Console.WriteLine("WRONG " + what + ": " + got + " instead of " + want); }
    }
    static int clicks;
    static Color[] Pixels(Control k, params Point[] p)
    {
        Color[] c = new Color[p.Length]; Bitmap b = new Bitmap(k.Width, k.Height);
        using (Graphics g = Graphics.FromImage(b)) g.CopyFromScreen(k.PointToScreen(Point.Empty), Point.Empty, b.Size);
        for (int i = 0; i < p.Length; i++) c[i] = b.GetPixel(p[i].X, p[i].Y);
        return c;
    }
    static void Wait(double seconds) { DateTime t = DateTime.Now.AddSeconds(seconds); while (DateTime.Now < t) Application.DoEvents(); }

    [STAThread] public static void Main()
    {
        Form f = new Form { Text = "AxHost", BackColor = Color.PaleGreen, ClientSize = new Size(420, 240), StartPosition = FormStartPosition.Manual, Location = new Point(40, 40), TopMost = true };
        TextBox box = new TextBox { Left = 240, Top = 10 };
        Ax disc = new Ax("UbeBare.Disc") { Left = 10, Top = 10, Width = 100, Height = 100 }, pad = new Ax("UbeBare.Pad") { Left = 200, Top = 50, Width = 180, Height = 60 }, glass = new Ax("UbeBare.Glass") { Left = 10, Top = 120, Width = 200, Height = 100 };
        f.Controls.Add(box); f.Controls.Add(disc); f.Controls.Add(pad); f.Controls.Add(glass);
        f.Click += delegate { clicks++; };
        f.Paint += delegate(object o, PaintEventArgs e) { for (int i = 12; i < 420; i += 12) e.Graphics.DrawLine(Pens.Gray, 0, i, i, 0); };
        f.Show(); f.Activate();
        Wait(1);
        Check("a window", disc.Get("Handle").ToString() != "0", true);
        Check("shown", pad.Do("Notes", BindingFlags.InvokeMethod).ToString().Contains("show"), true);
        Point at = pad.PointToScreen(new Point(90, 30));
        if (GetAncestor(WindowFromPoint(at), 2) != f.Handle) { Console.WriteLine("the form is not in front"); return; }
        Cursor.Position = at; Wait(0.1); mouse_event(2, 0, 0, 0, IntPtr.Zero); mouse_event(4, 0, 0, 0, IntPtr.Zero); Wait(0.3);
        if (GetForegroundWindow() != f.Handle) { Console.WriteLine("the form is not active: no keys are sent"); return; }
        SendKeys.SendWait("xy"); Wait(0.5);
        Check("typing", pad.Get("Text"), "xy");
        // BackStyle 0 without Windowless: the form's lines show where nothing is drawn
        Check("hWnd in Paint", glass.Get("Handle"), "same");
        Check("a constituent with a window", glass.Do("AddBox", BindingFlags.InvokeMethod), "added"); Wait(0.5);
        Color[] c = Pixels(glass, new Point(50, 50), new Point(5, 5), new Point(150, 5), new Point(120, 70));
        Check("the glass", c[0].ToArgb().ToString("X"), "FF0000FF");
        Check("behind it", c[1].ToArgb().ToString("X") + " " + c[2].ToArgb().ToString("X"), "FF98FB98 FF98FB98");
        Check("the box on it", c[3].ToArgb() != Color.PaleGreen.ToArgb(), true);
        glass.Do("Color", BindingFlags.SetProperty, 0xFFFF); Wait(0.5);
        Check("another color", Pixels(glass, new Point(50, 50))[0].ToArgb().ToString("X"), "FFFFFF00");
        clicks = 0; Cursor.Position = glass.PointToScreen(new Point(150, 5)); Wait(0.1);
        mouse_event(2, 0, 0, 0, IntPtr.Zero); mouse_event(4, 0, 0, 0, IntPtr.Zero); Wait(0.3);
        Check("a click beside it is the form's", clicks, 1);
        Bitmap b = new Bitmap(100, 100);
        using (Graphics g = Graphics.FromImage(b)) g.CopyFromScreen(disc.PointToScreen(Point.Empty), Point.Empty, b.Size);
        Check("the disc", b.GetPixel(50, 90).ToArgb().ToString("X"), "FFFF0000");
        Wait(3);
        f.Close();
        Console.WriteLine(good + " good, " + bad + " wrong");
    }
}
