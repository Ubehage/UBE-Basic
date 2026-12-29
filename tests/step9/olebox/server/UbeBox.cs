// An OLE server for the test of UBE's OLE container: a colour with a text. In the program's own process, active in place, with a menu of
// its own. It is only for the test machine: see ../README.md.
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using CT = System.Runtime.InteropServices.ComTypes;

namespace UbeBox
{
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [StructLayout(LayoutKind.Sequential)] public struct SIZE { public int X, Y; }
    [StructLayout(LayoutKind.Sequential)] public struct FRAMEINFO { public int cb, mdi; public IntPtr frame, accel; public int n; }
    [StructLayout(LayoutKind.Sequential)] public struct MSG { public IntPtr h; public int m; public IntPtr w, l; public int t, x, y; }

    [ComImport, Guid("00000118-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleClientSite
    {
        [PreserveSig] int SaveObject();
        [PreserveSig] int GetMoniker(int a, int w, out IntPtr mk);
        [PreserveSig] int GetContainer(out IntPtr c);
        [PreserveSig] int ShowObject();
        [PreserveSig] int OnShowWindow(int show);
        [PreserveSig] int RequestNewObjectLayout();
    }

    [ComImport, Guid("0000010f-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IAdviseSink
    {
        [PreserveSig] void OnDataChange(IntPtr f, IntPtr m);
        [PreserveSig] void OnViewChange(int aspect, int index);
        [PreserveSig] void OnRename(IntPtr mk);
        [PreserveSig] void OnSave();
        [PreserveSig] void OnClose();
    }

    [ComImport, Guid("00000119-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleInPlaceSite
    {
        [PreserveSig] int GetWindow(out IntPtr h);
        [PreserveSig] int ContextSensitiveHelp(int on);
        [PreserveSig] int CanInPlaceActivate();
        [PreserveSig] int OnInPlaceActivate();
        [PreserveSig] int OnUIActivate();
        [PreserveSig] int GetWindowContext(out IOleInPlaceFrame frame, out IntPtr doc, out RECT pos, out RECT clip, ref FRAMEINFO info);
        [PreserveSig] int Scroll(SIZE s);
        [PreserveSig] int OnUIDeactivate(int undo);
        [PreserveSig] int OnInPlaceDeactivate();
        [PreserveSig] int DiscardUndoState();
        [PreserveSig] int DeactivateAndUndo();
        [PreserveSig] int OnPosRectChange(ref RECT r);
    }

    [ComImport, Guid("00000116-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleInPlaceFrame
    {
        [PreserveSig] int GetWindow(out IntPtr h);
        [PreserveSig] int ContextSensitiveHelp(int on);
        [PreserveSig] int GetBorder(out RECT r);
        [PreserveSig] int RequestBorderSpace(IntPtr r);
        [PreserveSig] int SetBorderSpace(IntPtr r);
        [PreserveSig] int SetActiveObject(IOleInPlaceActiveObject o, [MarshalAs(UnmanagedType.LPWStr)] string name);
        [PreserveSig] int InsertMenus(IntPtr menu, [In, Out, MarshalAs(UnmanagedType.LPArray, SizeConst = 6)] int[] widths);
        [PreserveSig] int SetMenu(IntPtr menu, IntPtr ole, IntPtr h);
        [PreserveSig] int RemoveMenus(IntPtr menu);
        [PreserveSig] int SetStatusText([MarshalAs(UnmanagedType.LPWStr)] string s);
        [PreserveSig] int EnableModeless(int on);
        [PreserveSig] int TranslateAccelerator(IntPtr m, short id);
    }

    [ComImport, Guid("00000117-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown), ComVisible(true)]
    public interface IOleInPlaceActiveObject
    {
        [PreserveSig] int GetWindow(out IntPtr h);
        [PreserveSig] int ContextSensitiveHelp(int on);
        [PreserveSig] int TranslateAccelerator(ref MSG m);
        [PreserveSig] int OnFrameWindowActivate(int on);
        [PreserveSig] int OnDocWindowActivate(int on);
        [PreserveSig] int ResizeBorder(IntPtr r, IntPtr w, int frame);
        [PreserveSig] int EnableModeless(int on);
    }

    [ComImport, Guid("00000113-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown), ComVisible(true)]
    public interface IOleInPlaceObject
    {
        [PreserveSig] int GetWindow(out IntPtr h);
        [PreserveSig] int ContextSensitiveHelp(int on);
        [PreserveSig] int InPlaceDeactivate();
        [PreserveSig] int UIDeactivate();
        [PreserveSig] int SetObjectRects(ref RECT pos, ref RECT clip);
        [PreserveSig] int ReactivateAndUndo();
    }

    [ComImport, Guid("00000112-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown), ComVisible(true)]
    public interface IOleObject
    {
        [PreserveSig] int SetClientSite(IOleClientSite s);
        [PreserveSig] int GetClientSite(out IOleClientSite s);
        [PreserveSig] int SetHostNames([MarshalAs(UnmanagedType.LPWStr)] string app, [MarshalAs(UnmanagedType.LPWStr)] string doc);
        [PreserveSig] int Close(int save);
        [PreserveSig] int SetMoniker(int w, IntPtr mk);
        [PreserveSig] int GetMoniker(int a, int w, out IntPtr mk);
        [PreserveSig] int InitFromData(IntPtr d, int creation, int r);
        [PreserveSig] int GetClipboardData(int r, out IntPtr d);
        [PreserveSig] int DoVerb(int verb, IntPtr msg, IOleClientSite s, int index, IntPtr parent, ref RECT r);
        [PreserveSig] int EnumVerbs(out IntPtr e);
        [PreserveSig] int Update();
        [PreserveSig] int IsUpToDate();
        [PreserveSig] int GetUserClassID(out Guid id);
        [PreserveSig] int GetUserType(int form, out IntPtr name);
        [PreserveSig] int SetExtent(int aspect, ref SIZE s);
        [PreserveSig] int GetExtent(int aspect, out SIZE s);
        [PreserveSig] int Advise(IAdviseSink k, out int id);
        [PreserveSig] int Unadvise(int id);
        [PreserveSig] int EnumAdvise(out IntPtr e);
        [PreserveSig] int GetMiscStatus(int aspect, out int st);
        [PreserveSig] int SetColorScheme(IntPtr p);
    }

    [ComImport, Guid("00000127-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown), ComVisible(true)]
    public interface IViewObject2
    {
        [PreserveSig] int Draw(int aspect, int index, IntPtr a, IntPtr td, IntPtr target, IntPtr dc, ref RECT r, IntPtr w, IntPtr go, IntPtr arg);
        [PreserveSig] int GetColorSet(int aspect, int index, IntPtr a, IntPtr td, IntPtr target, out IntPtr set);
        [PreserveSig] int Freeze(int aspect, int index, IntPtr a, out int f);
        [PreserveSig] int Unfreeze(int f);
        [PreserveSig] int SetAdvise(int aspect, int how, IAdviseSink k);
        [PreserveSig] int GetAdvise(IntPtr aspect, IntPtr how, out IAdviseSink k);
        [PreserveSig] int GetExtent(int aspect, int index, IntPtr td, out SIZE s);
    }

    // (what a program asks for that wants only the old one)
    [ComImport, Guid("0000010d-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown), ComVisible(true)]
    public interface IViewObject
    {
        [PreserveSig] int Draw(int aspect, int index, IntPtr a, IntPtr td, IntPtr target, IntPtr dc, ref RECT r, IntPtr w, IntPtr go, IntPtr arg);
        [PreserveSig] int GetColorSet(int aspect, int index, IntPtr a, IntPtr td, IntPtr target, out IntPtr set);
        [PreserveSig] int Freeze(int aspect, int index, IntPtr a, out int f);
        [PreserveSig] int Unfreeze(int f);
        [PreserveSig] int SetAdvise(int aspect, int how, IAdviseSink k);
        [PreserveSig] int GetAdvise(IntPtr aspect, IntPtr how, out IAdviseSink k);
    }

    [ComImport, Guid("0000000b-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IStorage
    {
        CT.IStream CreateStream([MarshalAs(UnmanagedType.LPWStr)] string name, int mode, int r1, int r2);
        CT.IStream OpenStream([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr r1, int mode, int r2);
    }

    [ComImport, Guid("0000010a-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown), ComVisible(true)]
    public interface IPersistStorage
    {
        [PreserveSig] int GetClassID(out Guid id);
        [PreserveSig] int IsDirty();
        [PreserveSig] int InitNew(IStorage s);
        [PreserveSig] int Load(IStorage s);
        [PreserveSig] int Save(IStorage s, int same);
        [PreserveSig] int SaveCompleted(IStorage s);
        [PreserveSig] int HandsOffStorage();
    }

    [InterfaceType(ComInterfaceType.InterfaceIsDual), ComVisible(true), Guid("7B1F3A10-5C1D-4E55-9A41-0D5B0C0E9001")]
    public interface IBox
    {
        string Text { get; set; }
        string Heard { get; }
        void Tell(int code);
        void Move(int l, int t, int w, int h);
        void Grow(int w, int h);
    }

    public class Face : Control
    {
        public Box Owner;
        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(System.Drawing.Color.Gold);
            e.Graphics.DrawString("in place: " + Owner.Text, Font, System.Drawing.Brushes.Black, 4, 4);
        }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x111) { Owner.Command((int)((long)m.WParam & 65535)); return; }
            if (m.Msg == 0x201) Focus();
            base.WndProc(ref m);
        }
        protected override void OnKeyPress(KeyPressEventArgs e) { Owner.Text += e.KeyChar; Invalidate(); }
    }

    [ComVisible(true), Guid("7B1F3A10-5C1D-4E55-9A41-0D5B0C0E9002"), ProgId("UbeTest.Box"), ClassInterface(ClassInterfaceType.None),
     ComDefaultInterface(typeof(IBox))]
    public class Box : IBox, IOleObject, CT.IDataObject, IPersistStorage, IViewObject2, IViewObject, IOleInPlaceObject, IOleInPlaceActiveObject
    {
        [DllImport("ole32")] static extern int CreateOleAdviseHolder(out IntPtr p);
        [DllImport("ole32")] static extern IntPtr OleCreateMenuDescriptor(IntPtr m, int[] widths);
        [DllImport("ole32")] static extern int OleDestroyMenuDescriptor(IntPtr m);
        [DllImport("shell32")] static extern int SHCreateStdEnumFmtEtc(int n, CT.FORMATETC[] f, out CT.IEnumFORMATETC e);
        [DllImport("user32")] static extern IntPtr CreateMenu();
        [DllImport("user32")] static extern IntPtr CreatePopupMenu();
        [DllImport("user32")] static extern bool DestroyMenu(IntPtr m);
        [DllImport("user32")] static extern bool RemoveMenu(IntPtr m, int at, int how);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern bool InsertMenu(IntPtr m, int at, int how, IntPtr id, string s);
        [DllImport("user32", CharSet = CharSet.Unicode)] static extern bool AppendMenu(IntPtr m, int how, IntPtr id, string s);
        [DllImport("user32")] static extern IntPtr SetParent(IntPtr h, IntPtr p);
        [DllImport("user32")] static extern bool MoveWindow(IntPtr h, int x, int y, int w, int hh, bool r);
        [DllImport("user32")] static extern bool FillRect(IntPtr dc, ref RECT r, IntPtr b);
        [DllImport("gdi32")] static extern IntPtr CreateSolidBrush(int c);
        [DllImport("gdi32")] static extern bool DeleteObject(IntPtr o);
        [DllImport("gdi32")] static extern int SetBkMode(IntPtr dc, int m);
        [DllImport("gdi32", CharSet = CharSet.Unicode)] static extern bool ExtTextOut(IntPtr dc, int x, int y, int o, IntPtr r, string s, int n, IntPtr d);

        string text = "box", heard = "";
        IOleClientSite site; IAdviseSink sink, view;
        IOleInPlaceSite place; IOleInPlaceFrame frame; Face face; IntPtr menu, hole; bool ui;
        SIZE size = new SIZE { X = 4000, Y = 2000 };
        RECT at;

        void Hear(string s) { heard += s + " "; }
        public string Text { get { return text; } set { text = value; if (view != null) view.OnViewChange(1, -1); } }
        public string Heard { get { string s = heard.Trim(); heard = ""; return s; } }
        public void Tell(int code)
        {
            if (code == 0) { if (view != null) view.OnViewChange(1, -1); return; }
            if (sink == null) return;
            if (code == 1) sink.OnSave(); else if (code == 2) sink.OnClose(); else sink.OnRename(IntPtr.Zero);
        }
        public void Grow(int w, int h) { size.X = w; size.Y = h; if (view != null) view.OnViewChange(1, -1); }
        public void Move(int l, int t, int w, int h)
        {
            RECT r = new RECT { L = l, T = t, R = l + w, B = t + h };
            if (place != null) place.OnPosRectChange(ref r);
        }
        public void Command(int id)
        {
            Hear("menu" + id);
            if (id == 1001) Text = "chosen"; else InPlaceDeactivate();
            if (face != null) face.Invalidate();
        }

        // ---- in place
        int Start(bool wantsUi)
        {
            if (place == null)
            {
                IOleInPlaceSite p = site as IOleInPlaceSite;
                if (p == null || p.CanInPlaceActivate() != 0) return unchecked((int)0x80004005);
                RECT clip; IntPtr doc, h; FRAMEINFO info = new FRAMEINFO(); info.cb = Marshal.SizeOf(info);
                p.GetWindow(out h);
                p.OnInPlaceActivate();
                p.GetWindowContext(out frame, out doc, out at, out clip, ref info);
                if (doc != IntPtr.Zero) Marshal.Release(doc);
                place = p;
                face = new Face(); face.Owner = this;
                SetParent(face.Handle, h);
                MoveWindow(face.Handle, at.L, at.T, at.R - at.L, at.B - at.T, true);
                face.Visible = true;
            }
            if (wantsUi && !ui)
            {
                ui = true;
                place.OnUIActivate();
                frame.SetActiveObject(this, "Box");
                face.Focus();
                int[] w = new int[6];
                menu = CreateMenu();
                if (frame.InsertMenus(menu, w) == 0)
                {
                    IntPtr sub = CreatePopupMenu();
                    AppendMenu(sub, 0, (IntPtr)1001, "&Choose");
                    AppendMenu(sub, 0, (IntPtr)1002, "&Leave");
                    InsertMenu(menu, w[0], 0x400 | 0x10, sub, "&Box");
                    w[1] = 1;
                    hole = OleCreateMenuDescriptor(menu, w);
                    Hear("menus" + w[0] + "," + w[2] + "," + w[4]);
                    frame.SetMenu(menu, hole, face.Handle);
                    own = w[0];
                }
            }
            return 0;
        }
        int own;
        public int UIDeactivate()
        {
            if (!ui) return 0;
            ui = false;
            frame.SetMenu(IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
            if (hole != IntPtr.Zero) { OleDestroyMenuDescriptor(hole); hole = IntPtr.Zero; RemoveMenu(menu, own, 0x400); frame.RemoveMenus(menu); }
            DestroyMenu(menu); menu = IntPtr.Zero;
            frame.SetActiveObject(null, null);
            place.OnUIDeactivate(0);
            return 0;
        }
        public int InPlaceDeactivate()
        {
            if (place == null) return 0;
            UIDeactivate();
            IOleInPlaceSite p = place; place = null; frame = null;
            face.Dispose(); face = null;
            p.OnInPlaceDeactivate();
            return 0;
        }
        public int SetObjectRects(ref RECT pos, ref RECT clip)
        {
            Hear("rects" + pos.L + "," + pos.T + "," + (pos.R - pos.L) + "x" + (pos.B - pos.T));
            at = pos;
            if (face != null) MoveWindow(face.Handle, pos.L, pos.T, pos.R - pos.L, pos.B - pos.T, true);
            return 0;
        }
        public int ReactivateAndUndo() { return 0; }
        public int GetWindow(out IntPtr h) { h = face == null ? IntPtr.Zero : face.Handle; return h == IntPtr.Zero ? unchecked((int)0x80004005) : 0; }
        public int ContextSensitiveHelp(int on) { return 0; }
        public int TranslateAccelerator(ref MSG m)
        {
            if (m.m == 0x100 && (int)m.w == 0x74) { Hear("F5"); return 0; }
            return 1;
        }
        public int OnFrameWindowActivate(int on) { return 0; }
        public int OnDocWindowActivate(int on) { return 0; }
        public int ResizeBorder(IntPtr r, IntPtr w, int f) { return 0; }
        public int EnableModeless(int on) { return 0; }

        // ---- IOleObject
        public int SetClientSite(IOleClientSite s) { site = s; return 0; }
        public int GetClientSite(out IOleClientSite s) { s = site; return 0; }
        public int SetHostNames(string app, string doc) { Hear("host" + app + "/" + doc); return 0; }
        public int Close(int save) { InPlaceDeactivate(); if (save == 0 && site != null) { site.SaveObject(); if (sink != null) sink.OnSave(); } if (sink != null) sink.OnClose(); return 0; }
        public int SetMoniker(int w, IntPtr mk) { return 0; }
        public int GetMoniker(int a, int w, out IntPtr mk) { mk = IntPtr.Zero; return unchecked((int)0x80004001); }
        public int InitFromData(IntPtr d, int c, int r) { return 1; }
        public int GetClipboardData(int r, out IntPtr d) { d = IntPtr.Zero; return unchecked((int)0x80004001); }
        public int DoVerb(int verb, IntPtr msg, IOleClientSite s, int index, IntPtr parent, ref RECT r)
        {
            Hear("verb" + verb + (msg == IntPtr.Zero ? "" : "m" + Marshal.ReadInt32(msg, 8).ToString("X")));
            switch (verb)
            {
                case 0: case -1: case -4: return Start(true);
                case -5: return Start(false);
                case 1: Text = "verb one"; return 0;
                case -3: InPlaceDeactivate(); return 0;
                default: return unchecked((int)0x80004001);
            }
        }
        public int EnumVerbs(out IntPtr e) { e = IntPtr.Zero; return 0x40000; }
        public int Update() { Hear("update"); return 0; }
        public int IsUpToDate() { return 0; }
        public int GetUserClassID(out Guid id) { id = GetType().GUID; return 0; }
        public int GetUserType(int form, out IntPtr name) { name = Marshal.StringToCoTaskMemUni("Box"); return 0; }
        public int SetExtent(int aspect, ref SIZE s) { return 0; }
        public int GetExtent(int aspect, out SIZE s) { s = size; return 0; }
        public int GetExtent(int aspect, int index, IntPtr td, out SIZE s) { s = size; return 0; }
        public int Advise(IAdviseSink k, out int id) { sink = k; id = 1; return 0; }
        public int Unadvise(int id) { sink = null; return 0; }
        public int EnumAdvise(out IntPtr e) { e = IntPtr.Zero; return unchecked((int)0x80004001); }
        public int GetMiscStatus(int aspect, out int st) { st = 0; return 0; }
        public int SetColorScheme(IntPtr p) { return 0; }

        // ---- its looks
        public int Draw(int aspect, int index, IntPtr a, IntPtr td, IntPtr target, IntPtr dc, ref RECT r, IntPtr w, IntPtr go, IntPtr arg)
        {
            IntPtr b = CreateSolidBrush(0xFFE0A0);
            FillRect(dc, ref r, b); DeleteObject(b);
            SetBkMode(dc, 1);
            ExtTextOut(dc, r.L + 4, r.T + 4, 0, IntPtr.Zero, text, text.Length, IntPtr.Zero);
            return 0;
        }
        public int GetColorSet(int aspect, int index, IntPtr a, IntPtr td, IntPtr target, out IntPtr set) { set = IntPtr.Zero; return 1; }
        public int Freeze(int aspect, int index, IntPtr a, out int f) { f = 0; return unchecked((int)0x80004001); }
        public int Unfreeze(int f) { return 0; }
        public int SetAdvise(int aspect, int how, IAdviseSink k) { view = k; return 0; }
        public int GetAdvise(IntPtr aspect, IntPtr how, out IAdviseSink k) { k = view; return 0; }

        // ---- IPersistStorage
        public int GetClassID(out Guid id) { id = GetType().GUID; return 0; }
        public int IsDirty() { return 0; }
        public int InitNew(IStorage s) { return 0; }
        public int Load(IStorage s)
        {
            CT.IStream t = s.OpenStream("text", IntPtr.Zero, 0x10, 0);
            byte[] b = new byte[200]; IntPtr n = Marshal.AllocCoTaskMem(4);
            t.Read(b, 200, n);
            text = System.Text.Encoding.Unicode.GetString(b, 0, Marshal.ReadInt32(n));
            Marshal.FreeCoTaskMem(n); Marshal.ReleaseComObject(t);
            return 0;
        }
        public int Save(IStorage s, int same)
        {
            CT.IStream t = s.CreateStream("text", 0x1011, 0, 0);
            byte[] b = System.Text.Encoding.Unicode.GetBytes(text);
            t.Write(b, b.Length, IntPtr.Zero); Marshal.ReleaseComObject(t);
            return 0;
        }
        public int SaveCompleted(IStorage s) { return 0; }
        public int HandsOffStorage() { return 0; }

        // ---- IDataObject: its text, as CF_TEXT and CF_UNICODETEXT
        static CT.FORMATETC F(short cf) { return new CT.FORMATETC { cfFormat = cf, dwAspect = CT.DVASPECT.DVASPECT_CONTENT, lindex = -1, tymed = CT.TYMED.TYMED_HGLOBAL }; }
        public void GetData(ref CT.FORMATETC f, out CT.STGMEDIUM m)
        {
            m = new CT.STGMEDIUM();
            if (QueryGetData(ref f) != 0) Marshal.ThrowExceptionForHR(unchecked((int)0x80040064));
            m.tymed = CT.TYMED.TYMED_HGLOBAL;
            m.unionmember = f.cfFormat == 1 ? Marshal.StringToHGlobalAnsi(text) : Marshal.StringToHGlobalUni(text);
        }
        public void GetDataHere(ref CT.FORMATETC f, ref CT.STGMEDIUM m) { Marshal.ThrowExceptionForHR(unchecked((int)0x80004001)); }
        public int QueryGetData(ref CT.FORMATETC f) { return f.cfFormat == 1 || f.cfFormat == 13 ? 0 : unchecked((int)0x80040064); }
        public int GetCanonicalFormatEtc(ref CT.FORMATETC f, out CT.FORMATETC g) { g = f; return 0x40130; }
        [DllImport("kernel32")] static extern IntPtr GlobalLock(IntPtr h);
        [DllImport("kernel32")] static extern bool GlobalUnlock(IntPtr h);
        [DllImport("ole32")] static extern void ReleaseStgMedium(ref CT.STGMEDIUM m);
        public void SetData(ref CT.FORMATETC f, ref CT.STGMEDIUM m, bool release)
        {
            if (f.cfFormat != 13) Marshal.ThrowExceptionForHR(unchecked((int)0x80040064));
            IntPtr p = GlobalLock(m.unionmember);
            string s = Marshal.PtrToStringUni(p);
            GlobalUnlock(m.unionmember);
            if (release) ReleaseStgMedium(ref m);
            Text = s;
        }
        public CT.IEnumFORMATETC EnumFormatEtc(CT.DATADIR d)
        {
            CT.IEnumFORMATETC e;
            CT.FORMATETC[] a = d == CT.DATADIR.DATADIR_GET ? new[] { F(1), F(13) } : new[] { F(13) };
            SHCreateStdEnumFmtEtc(a.Length, a, out e);
            return e;
        }
        public int DAdvise(ref CT.FORMATETC f, CT.ADVF how, CT.IAdviseSink k, out int id) { id = 0; return unchecked((int)0x80040003); }
        public void DUnadvise(int id) { Marshal.ThrowExceptionForHR(unchecked((int)0x80040003)); }
        public int EnumDAdvise(out CT.IEnumSTATDATA e) { e = null; return unchecked((int)0x80040003); }
    }
}
