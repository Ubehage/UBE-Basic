# make-locale-names.ps1: writes std-lib/lin-lib/LocaleNames.bas, the table that gives UBE's Linux library the
# Linux (glibc) locale name for each Windows locale ID (LCID) a text comparison (StrComp, InStr, Replace, Split with
# a compare value above 1) may name. It asks this PC's Windows:
# - which IDs are valid: CompareStringW(ID, 3, "", -1, "", -1) = 2 (as VB6 and UBE's Windows library check it),
#   for every ID from 0 to &H7FFFFFFF (about 6 minutes on a 16-thread PC; all valid IDs were below &H60000 in 2026);
# - the culture of each valid ID: LCIDToLocaleName (with neutral names), a neutral one made specific by .NET's
#   CultureInfo.CreateSpecificCulture, a sort variant ("de-DE_phoneb") read as its culture ("de-DE").
# Then it turns each culture into glibc's name by the rules in GlibcName below (function LocaleLinuxName).
# The same module gets Windows' width and kana fold (function LocaleFoldUnit): what CompareStringW(&H409,
# NORM_IGNORECASE | NORM_IGNOREKANATYPE | NORM_IGNOREWIDTH = &H30001) treats as equal beyond case, for a unit already
# in lower case (LCMapStringW LCMAP_LOWERCASE, the same in every locale). It is measured from sort keys
# (LCMapStringW LCMAP_SORTKEY): units whose key with &H30001 is the same while their keys with NORM_IGNORECASE alone
# differ form a group, and each lower-case unit of a group folds to the group's lowest lower-case unit. A voiced or
# semi-voiced kana folds to its base (folded) and the combining mark U+3099 or U+309A, when Windows calls the two
# equal; the marks U+309B, U+FF9E and U+309C, U+FF9F fold to U+3099 and U+309A when Windows calls them equal. A unit
# whose sort key alone is empty (an iteration mark, the half-width prolonged sound mark) folds to its width form or its
# hiragana when Windows calls the two equal with those flags but not by case alone. Every
# entry is checked with CompareStringW before it is written.
# And the module gets Windows' expansions (functions LocaleExpansionSet, LocaleNameExpansionSet, LocaleExpansion): the
# units each locale's CompareStringW spells out as two or more letters (U+00DF as "ss", U+00E6 as "ae" but not in
# Danish), measured from sort keys for every valid ID (Expansions below), so the Linux library compares them as Windows
# does. A culture glibc has no locale for, or whose same-name locale orders its letters unlike Windows, gets a stand-in
# chosen by measurement (StandIns below): the glibc locale (one of glibc 2.39's sources, GlibcSources) whose order of the
# culture's everyday letters (CLDR's exemplar characters, from Windows' own ICU), measured in glibc as UBE's Linux
# library uses it, differs least from the culture's order in Windows. That takes two runs, with a run on Linux between them:
#   powershell -NoProfile -File tools/make-locale-names.ps1 -WriteItems <folder>
#     (writes items.tsv and locales.txt into the folder; copy it to a Linux with glibc 2.39's locale sources)
#   bash tools/glibc-orders.sh <folder>     (on Linux: glibc's order of the items in each locale; about 4 minutes)
#   powershell -NoProfile -File tools/make-locale-names.ps1 -GlibcOrders <folder>
#     (with the folder copied back: chooses the stand-ins and writes the module)
# Run it on Windows from the repository's root. Nobody needs it to build UBE: its output is in the repository. The
# module it writes is plain ASCII with CR LF.

# -Highest: the highest ID swept (for a quick trial run; the module is written only from a full sweep).
# -WriteItems: the folder for tools/glibc-orders.sh's input (then the script ends). -GlibcOrders: the folder it filled.
param([long]$Highest = 2147483647, [string]$WriteItems = '', [string]$GlibcOrders = '')
$ErrorActionPreference = 'Stop'
$out ='std-lib/lin-lib/LocaleNames.bas'
if (-not (Test-Path 'std-lib/lin-lib')) { throw "Run from the repository's root (std-lib/lin-lib not found)." }

Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
public static class LocaleSweep {
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
  static extern int CompareStringW(uint lcid, uint flags, string a, int na, string b, int nb);
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
  static extern int LCIDToLocaleName(uint lcid, StringBuilder name, int size, uint flags);
  public static List<long> Valid(long from, long to) {
    int parts = Environment.ProcessorCount * 4;
    var lists = new List<long>[parts];
    long span = (to - from + parts) / parts;
    Parallel.For(0, parts, p => {
      var found = new List<long>();
      long first = from + p * span;
      long last = Math.Min(to, first + span - 1);
      for (long id = first; id <= last; id++) {
        if (CompareStringW((uint)id, 3, "", -1, "", -1) == 2) found.Add(id);
      }
      lists[p] = found;
    });
    var all = new List<long>();
    foreach (var found in lists) all.AddRange(found);
    all.Sort();
    return all;
  }
  public static string Name(long id) {
    var name = new StringBuilder(100);
    // LOCALE_ALLOW_NEUTRAL_NAMES
    if (LCIDToLocaleName((uint)id, name, 100, 0x08000000) <= 0) return null;
    return name.ToString();
  }
}
public static class WidthFold {
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
  static extern int CompareStringW(uint lcid, uint flags, string a, int na, string b, int nb);
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode, EntryPoint = "LCMapStringW")]
  static extern int MapKey(uint lcid, uint flags, string src, int n, byte[] dst, int nd);
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode, EntryPoint = "LCMapStringW")]
  static extern int MapText(uint lcid, uint flags, string src, int n, char[] dst, int nd);
  const uint Locale = 0x409;
  const uint Ignore = 0x30001;
  static string Key(uint flags, string s) {
    var b = new byte[512];
    // LCMAP_SORTKEY
    int r = MapKey(Locale, 0x400 | flags, s, s.Length, b, 512);
    return BitConverter.ToString(b, 0, r);
  }
  static bool Equal(string a, string b) { return CompareStringW(Locale, Ignore, a, a.Length, b, b.Length) == 2; }
  static bool EqualByCase(string a, string b) { return CompareStringW(Locale, 1, a, a.Length, b, b.Length) == 2; }
  static bool IsLower(int u) {
    var d = new char[4];
    // LCMAP_LOWERCASE
    int r = MapText(Locale, 0x100, ((char)u).ToString(), 1, d, 4);
    return (r == 1) && (d[0] == (char)u);
  }
  // Returns the fold: unit -> its folded units (1 or 2), only for units that change.
  public static SortedDictionary<int, string> Build() {
    var fold = new SortedDictionary<int, string>();
    string empty = Key(Ignore, "");
    // The key of a unit Windows weighs by the character before it (U+30FC alone).
    string contextual = Key(Ignore, "\u30FC");
    var groups = new Dictionary<string, List<int>>();
    var caseKey = new string[65536];
    var alone = new List<int>();
    for (int u = 0; u < 65536; u++) {
      if ((u >= 0xD800) && (u <= 0xDFFF)) continue;
      string s = ((char)u).ToString();
      string k = Key(Ignore, s);
      if ((k == empty) || (k == contextual)) { alone.Add(u); continue; }
      caseKey[u] = Key(1, s);
      List<int> l;
      if (!groups.TryGetValue(k, out l)) { l = new List<int>(); groups[k] = l; }
      l.Add(u);
    }
    foreach (var l in groups.Values) {
      if (l.Count < 2) continue;
      var keys = new HashSet<string>();
      foreach (int u in l) keys.Add(caseKey[u]);
      if (keys.Count < 2) continue;
      var lower = new List<int>();
      foreach (int u in l) if (IsLower(u)) lower.Add(u);
      if (lower.Count < 2) continue;
      lower.Sort();
      for (int i = 1; i < lower.Count; i++) fold[lower[i]] = ((char)lower[0]).ToString();
    }
    foreach (int m in new int[] { 0x309B, 0xFF9E }) if (Equal(((char)m).ToString(), "\u3099")) fold[m] = "\u3099";
    foreach (int m in new int[] { 0x309C, 0xFF9F }) if (Equal(((char)m).ToString(), "\u309A")) fold[m] = "\u309A";
    for (int u = 0x3040; u <= 0x30FF; u++) {
      string s = ((char)u).ToString();
      string d = s.Normalize(NormalizationForm.FormD);
      if ((d.Length != 2) || ((d[1] != '\u3099') && (d[1] != '\u309A'))) continue;
      if (!Equal(s, d)) continue;
      string b;
      if (!fold.TryGetValue(d[0], out b)) b = d[0].ToString();
      fold[u] = b + d[1];
    }
    // A unit whose sort key alone is empty or only a mark (Windows weighs it by the character before it: the
    // prolonged sound marks U+30FC and U+FF70, the iteration marks) is in no group above. It folds to its width form
    // (NFKC) or its hiragana when Windows calls the two equal with the flags but different by case alone, each after
    // a kana (U+304B), as they are meant to stand. (The iteration marks U+30FD and U+309D are equal even by case
    // alone: Windows reads them as the character before them, which no fold of one unit can give.)
    foreach (int u in alone) {
      if (fold.ContainsKey(u) || !IsLower(u)) continue;
      string s = ((char)u).ToString();
      var others = new List<int>();
      string n = s.Normalize(NormalizationForm.FormKC);
      if ((n.Length == 1) && (n[0] != (char)u)) others.Add(n[0]);
      if ((u >= 0x30A1) && (u <= 0x30FE)) others.Add(u - 0x60);
      foreach (int o in others) {
        string t = ((char)o).ToString();
        if (!Equal("\u304B" + s, "\u304B" + t) || EqualByCase("\u304B" + s, "\u304B" + t)) continue;
        string f;
        if (!fold.TryGetValue(o, out f)) f = t;
        if (f != s) fold[u] = f;
        break;
      }
    }
    foreach (var e in fold) {
      if (!Equal(((char)e.Key).ToString(), e.Value)) throw new Exception("not equal: U+" + e.Key.ToString("X4"));
    }
    return fold;
  }
}
public static class Expansions {
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
  static extern int CompareStringW(uint lcid, uint flags, string a, int na, string b, int nb);
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode, EntryPoint = "LCMapStringW")]
  static extern int MapKey(uint lcid, uint flags, string src, int n, byte[] dst, int nd);
  const uint Ignore = 0x30001;
  // The primary weights of a text's sort key (LCMAP_SORTKEY with the flags, up to the first 01), as hexadecimal.
  static string Primary(uint lcid, string s) {
    var b = new byte[256];
    int n = MapKey(lcid, 0x400 | Ignore, s, s.Length, b, 256);
    if (n <= 0) return null;
    var t = new StringBuilder();
    for (int i = 0; (i < n) && (b[i] != 1); i++) t.Append(b[i].ToString("X2"));
    return t.ToString();
  }
  public static bool Equal(uint lcid, string a, string b) { return CompareStringW(lcid, Ignore, a, a.Length, b, b.Length) == 2; }
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode, EntryPoint = "LCMapStringW")]
  static extern int MapText(uint lcid, uint flags, string src, int n, char[] dst, int nd);
  // A text in lower case as LCMapStringW's LCMAP_LOWERCASE makes it (the same in every locale, 2026-12-22).
  public static string Lower(string s) {
    var d = new char[s.Length * 2 + 4];
    int r = MapText(0x409, 0x100, s, s.Length, d, d.Length);
    return new string(d, 0, r);
  }
  // Returns the units a locale's text comparison spells out as two or more letters (unit -> the letters, each letter the
  // lowest unit with its primary weight): a unit whose primary weights split into the weights of two units it is equal
  // to (CompareStringW), each of those spelled out again where it is such a unit itself.
  public static SortedDictionary<int, string> Build(uint lcid) {
    var single = new Dictionary<string, char>();
    var primary = new string[65536];
    for (int u = 1; u < 65536; u++) {
      if ((u >= 0xD800) && (u <= 0xDFFF)) continue;
      string p = Primary(lcid, ((char)u).ToString());
      primary[u] = p;
      if ((p != null) && (p.Length > 0) && !single.ContainsKey(p)) single[p] = (char)u;
    }
    var spelled = new SortedDictionary<int, string>();
    for (int u = 1; u < 65536; u++) {
      string p = primary[u];
      if ((p == null) || (p.Length < 8)) continue;
      for (int s = 4; s < p.Length; s += 2) {
        string a = p.Substring(0, s), b = p.Substring(s);
        if (!single.ContainsKey(a) || !single.ContainsKey(b)) continue;
        string two = single[a].ToString() + single[b].ToString();
        if (Equal(lcid, ((char)u).ToString(), two)) { spelled[u] = two; break; }
      }
    }
    bool again = true;
    while (again) {
      again = false;
      foreach (int u in new List<int>(spelled.Keys)) {
        var t = new StringBuilder();
        bool changed = false;
        foreach (char c in spelled[u]) {
          string inner;
          if ((c != (char)u) && spelled.TryGetValue(c, out inner)) { t.Append(inner); changed = true; } else t.Append(c);
        }
        if (changed && (t.Length <= 8)) { spelled[u] = t.ToString(); again = true; }
      }
    }
    return spelled;
  }
}
public static class StandIns {
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
  static extern int CompareStringEx(string loc, uint flags, string a, int na, string b, int nb, IntPtr v, IntPtr r, IntPtr p);
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode, EntryPoint = "LCMapStringEx")]
  static extern int MapKey(string loc, uint flags, string src, int n, byte[] dst, int nd, IntPtr v, IntPtr r, IntPtr p);
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode, EntryPoint = "LCMapStringW")]
  static extern int MapText(uint lcid, uint flags, string src, int n, char[] dst, int nd);
  // StrComp's text comparison on Windows: NORM_IGNORECASE | NORM_IGNOREKANATYPE | NORM_IGNOREWIDTH.
  const uint Ignore = 0x30001;
  // The items measured (Items): every unit from U+0020 to U+2FFF (the alphabets, punctuation and symbols); the kana
  // (U+3040 to U+30FF) and the half-width kana (U+FF61 to U+FF9F); the Hangul letters (U+3131 to U+318E; the Hangul
  // Jamo U+1100 to U+11FF are above) and every 16th Hangul syllable from U+AC00; every 64th CJK ideograph from U+4E00
  // (where Chinese cultures differ: pinyin or strokes); Extras, the cultures' everyday letters not among those
  // (Exemplars below: letters such as Yi's or Vai's, with every 8th of a culture's own ideographs); and the texts in
  // Probes, letters that some languages sort as one (Spanish "ll", Czech "ch", Danish "aa", Hungarian "cs") with their
  // neighbours. Each item once, in that order.
  public static string[] Items(string[] probes, string[] extras) {
    var items = new List<string>();
    var seen = new HashSet<string>();
    Action<string> add = s => { if (seen.Add(s)) items.Add(s); };
    for (int u = 0x20; u <= 0x2FFF; u++) add(((char)u).ToString());
    for (int u = 0x3040; u <= 0x30FF; u++) add(((char)u).ToString());
    for (int u = 0xFF61; u <= 0xFF9F; u++) add(((char)u).ToString());
    for (int u = 0x3131; u <= 0x318E; u++) add(((char)u).ToString());
    for (int u = 0xAC00; u <= 0xD7A3; u += 16) add(((char)u).ToString());
    for (int u = 0x4E00; u <= 0x9FFF; u += 64) add(((char)u).ToString());
    foreach (string e in extras) add(e);
    foreach (string p in probes) add(p);
    return items.ToArray();
  }
  // Shows an item: U+XXXX for one unit, else the text in quotes.
  public static string Show(string item) {
    if (item.Length == 1) return "U+" + ((int)item[0]).ToString("X4");
    return "\"" + item + "\"";
  }
  // What UBE's Linux library gives wcscoll_l for an item (std-lib/lin-lib/Platform.bas, PlatformTextWide and
  // PlatformTextTableMake): each unit a Windows expansion of the set (Expansions, already lower case and folded) when it
  // has one, else in lower case (LCMAP_LOWERCASE, as the library's own copy of Windows' table) and folded (Fold).
  public static string Transform(string item, IDictionary<int, string> expansions, IDictionary<int, string> fold) {
    var t = new StringBuilder();
    var d = new char[4];
    foreach (char c in item) {
      int u = c;
      if (u < 128) { if ((u >= 65) && (u <= 90)) u += 32; if (u != 0) t.Append((char)u); continue; }
      string e;
      if (expansions.TryGetValue(u, out e) && (e.Length > 0)) { t.Append(e); continue; }
      int r = MapText(0x409, 0x100, c.ToString(), 1, d, 4);
      int l = (r == 1) ? d[0] : u;
      string f;
      if (fold.TryGetValue(l, out f)) t.Append(f); else t.Append((char)l);
    }
    return t.ToString();
  }
  // An order of the items: Units, the numbers of the items in order (the ones ignored left out), and each item's place
  // (Rank; items called equal share one; -1 for an ignored item, which sorts before every other).
  public class Order { public int[] Units; public int[] Rank; }
  static int CompareKeys(byte[] a, byte[] b) {
    int n = Math.Min(a.Length, b.Length);
    for (int i = 0; i < n; i++) if (a[i] != b[i]) return (a[i] < b[i]) ? -1 : 1;
    return a.Length.CompareTo(b.Length);
  }
  // Measures a Windows culture's order of the items from their sort keys (LCMapStringEx LCMAP_SORTKEY with StrComp's
  // flags, which order as CompareStringEx does); an item CompareStringEx calls equal to "" is ignored.
  public static Order Measure(string culture, string[] items) {
    int count = items.Length;
    var keys = new byte[count][];
    var rank = new int[count];
    var units = new List<int>();
    for (int i = 0; i < count; i++) {
      string s = items[i];
      int c = CompareStringEx(culture, Ignore, s, s.Length, "", 0, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
      if (c == 0) throw new Exception("CompareStringEx fails for the culture " + culture);
      if (c == 2) { rank[i] = -1; continue; }
      var b = new byte[1024];
      int r = MapKey(culture, 0x400 | Ignore, s, s.Length, b, 1024, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
      if (r <= 0) throw new Exception("LCMapStringEx fails for the culture " + culture);
      Array.Resize(ref b, r);
      keys[i] = b;
      units.Add(i);
    }
    units.Sort((x, y) => { int k = CompareKeys(keys[x], keys[y]); return (k != 0) ? k : x.CompareTo(y); });
    int place = 0;
    for (int i = 0; i < units.Count; i++) {
      if ((i > 0) && (CompareKeys(keys[units[i - 1]], keys[units[i]]) != 0)) place++;
      rank[units[i]] = place;
    }
    return new Order { Units = units.ToArray(), Rank = rank };
  }
  // The items a Windows culture weighs only when all else is equal (sixth fix round of 0.0.296): an item that is not
  // ignored, yet put before "c" sorts after "b" and put before "a" sorts before "b": the item itself does not count at
  // the first level (a letter "a" makes "ac" sort before "b", a letter "z" makes "za" sort after it). U+02BC, the apostrophe and the hyphen are such items: StrComp gives
  // U+02BC before "a", but U+02BC "b" after "a" and "b" U+02BC "a" between "ba" and "bb" (measured 2026-12-22 with
  // &H409, &H422, &H474 and &H47C). Their order alone, as one item against another, says nothing of how texts with them
  // sort, so the counts leave them out.
  public static bool[] FirstLevelIgnored(string culture, string[] items) {
    var ignored = new bool[items.Length];
    Parallel.For(0, items.Length, i => {
      string s = items[i];
      if (CompareStringEx(culture, Ignore, s, s.Length, "", 0, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero) == 2) return;
      string c = s + "c", a = s + "a";
      bool afterB = (CompareStringEx(culture, Ignore, c, c.Length, "b", 1, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero) == 3);
      bool beforeB = (CompareStringEx(culture, Ignore, a, a.Length, "b", 1, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero) == 1);
      ignored[i] = (afterB && beforeB);
    });
    return ignored;
  }
  // Measures several cultures at once.
  public static Order[] MeasureAll(string[] cultures, string[] items) {
    var orders = new Order[cultures.Length];
    Parallel.For(0, cultures.Length, i => { orders[i] = Measure(cultures[i], items); });
    return orders;
  }
  // Reads glibc's order of the transformed items (tools/glibc-orders.sh: their numbers in order, one a line, "=" before
  // one glibc calls equal to the one before it) as each transformed item's place; the items glibc calls equal to item 0
  // (the empty text) get -1, as ignored.
  public static int[] ReadGlibc(string path, int count) {
    var rank = new int[count];
    for (int i = 0; i < count; i++) rank[i] = int.MinValue;
    int place = -1;
    int emptyPlace = int.MinValue;
    foreach (string line in System.IO.File.ReadAllLines(path)) {
      if (line.Length == 0) continue;
      bool equal = (line[0] == '=');
      int n = int.Parse(equal ? line.Substring(1) : line);
      if (!equal) place++;
      rank[n] = place;
      if (n == 0) emptyPlace = place;
    }
    for (int i = 0; i < count; i++) {
      if (rank[i] == int.MinValue) throw new Exception(path + " lacks the item " + i);
      if (rank[i] == emptyPlace) rank[i] = -1;
    }
    return rank;
  }
  // glibc's order of the items for a Windows culture's expansions: Map gives each item's number among the transformed
  // items (Transform with that culture's set).
  public static Order GlibcOrder(int[] glibcRank, int[] map) {
    var rank = new int[map.Length];
    for (int i = 0; i < map.Length; i++) rank[i] = glibcRank[map[i]];
    return new Order { Units = null, Rank = rank };
  }
  // The scripts a culture writes in (GetLocaleInfoEx LOCALE_SSCRIPTS: "Latn" for en-US, "Hani;Hira;Jpan;Kana" for ja-JP).
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
  static extern int GetLocaleInfoEx(string loc, uint type, StringBuilder data, int size);
  public static string[] Scripts(string culture) {
    var b = new StringBuilder(256);
    if (GetLocaleInfoEx(culture, 0x6C, b, 256) <= 0) throw new Exception("GetLocaleInfoEx fails for the culture " + culture);
    return b.ToString().Split(new char[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
  }
  // The items of a's order (Windows') that Keep allows, in that order.
  static List<int> Kept(Order a, bool[] keep) {
    var kept = new List<int>();
    foreach (int u in a.Units) if (keep[u]) kept.Add(u);
    return kept;
  }
  // The number of items of a's order that Keep allows.
  public static int KeptCount(Order a, bool[] keep) { return Kept(a, keep).Count; }
  // Counts the neighbours in a's order (Windows': each item and the next, of the items Keep allows) that b (glibc's)
  // orders otherwise (before, equal or after).
  public static int Differences(Order a, Order b, bool[] keep) {
    int bad = 0;
    var units = Kept(a, keep);
    for (int i = 1; i < units.Count; i++) {
      int p = units[i - 1], q = units[i];
      if (Math.Sign(a.Rank[p] - a.Rank[q]) != Math.Sign(b.Rank[p] - b.Rank[q])) bad++;
    }
    return bad;
  }
  // Counts the pairs of items (any two that Keep allows, of those a does not ignore) that b orders otherwise than a
  // (before, equal or after). Unlike the neighbours, this sees a letter moved far: Swedish "a-ring" after "z" differs
  // from English in about as many pairs as there are items between, but only in the two neighbours at each end. All
  // pairs less those both call equal, less those both order the same way (counted with a Fenwick tree over b's places,
  // walking a's order a group of equal items at a time).
  public static long PairDifferences(Order a, Order b, bool[] keep) {
    var units = Kept(a, keep);
    long n = units.Count;
    int top = 0;
    foreach (int u in units) if (b.Rank[u] > top) top = b.Rank[u];
    var tree = new int[top + 3];
    long same = 0, equal = 0;
    var groupCounts = new Dictionary<long, int>();
    int start = 0;
    while (start < units.Count) {
      int end = start;
      while ((end < units.Count) && (a.Rank[units[end]] == a.Rank[units[start]])) end++;
      // Pairs with an item of an earlier group that b also puts before this one.
      for (int i = start; i < end; i++) {
        for (int k = b.Rank[units[i]] + 1; k > 0; k -= k & -k) same += tree[k];
      }
      // Pairs inside the group that b calls equal too.
      var inGroup = new Dictionary<int, int>();
      for (int i = start; i < end; i++) {
        int r = b.Rank[units[i]];
        int c; inGroup.TryGetValue(r, out c); equal += c; inGroup[r] = c + 1;
      }
      for (int i = start; i < end; i++) {
        for (int k = b.Rank[units[i]] + 2; k < tree.Length; k += k & -k) tree[k]++;
      }
      start = end;
    }
    return (n * (n - 1) / 2) - same - equal;
  }
  // Counts PairDifferences for each of several glibc orders (glibcRanks with Map, as GlibcOrder) at once.
  public static long[] PairDifferencesAll(Order a, int[][] glibcRanks, int[] map, bool[] keep) {
    var counts = new long[glibcRanks.Length];
    Parallel.For(0, glibcRanks.Length, i => { counts[i] = PairDifferences(a, GlibcOrder(glibcRanks[i], map), keep); });
    return counts;
  }
  // Shows the first differing neighbours, for the script's report.
  public static string Example(Order a, Order b, bool[] keep, string[] items) {
    var t = new StringBuilder();
    var units = Kept(a, keep);
    for (int i = 1; (i < units.Count) && (t.Length < 60); i++) {
      int p = units[i - 1], q = units[i];
      if (Math.Sign(a.Rank[p] - a.Rank[q]) != Math.Sign(b.Rank[p] - b.Rank[q])) t.AppendFormat(" {0}/{1}", Show(items[p]), Show(items[q]));
    }
    return t.ToString();
  }
}
// A culture's everyday letters, from Windows' own copy of ICU (icu.dll, Windows 10 1903 and later) and its CLDR data:
// the standard exemplar characters (ulocdata_getExemplarSet, ULOCDATA_ES_STANDARD), the letters a language is written
// with every day, accented ones and letters of more than one character included (de: a to z, a-umlaut, o-umlaut,
// u-umlaut, sharp s; cs: "ch"; se: a-acute, c-caron, d-stroke, eng, s-caron, t-stroke, z-caron), in lower case.
public static class Exemplars {
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl, CharSet = CharSet.Ansi)]
  static extern IntPtr ulocdata_open(string locale, ref int status);
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl)]
  static extern void ulocdata_close(IntPtr d);
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl)]
  static extern IntPtr ulocdata_getExemplarSet(IntPtr d, IntPtr fillIn, uint options, int extype, ref int status);
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl)]
  static extern int uset_getItemCount(IntPtr set);
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl)]
  static extern int uset_getItem(IntPtr set, int i, out int start, out int end, char[] str, int cap, ref int status);
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl)]
  static extern void uset_close(IntPtr set);
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl)]
  static extern int uloc_countAvailable();
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl)]
  static extern IntPtr uloc_getAvailable(int i);
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl, CharSet = CharSet.Ansi)]
  static extern int uloc_addLikelySubtags(string id, StringBuilder max, int cap, ref int status);
  [DllImport("icu.dll", CallingConvention = CallingConvention.Cdecl)]
  static extern void ulocdata_getCLDRVersion(byte[] v, ref int status);
  static HashSet<string> available;
  // The CLDR version of Windows' ICU data ("42.0").
  public static string CldrVersion() {
    var v = new byte[4];
    int st = 0;
    ulocdata_getCLDRVersion(v, ref st);
    return v[0] + "." + v[1];
  }
  // ICU's name of a Windows culture ("de_DE"); Windows' ku-Arab (Central Kurdish) is ICU's ckb, as glibc's.
  public static string IcuName(string culture) {
    string id = culture.Replace('-', '_');
    if (id.StartsWith("ku_Arab")) id = "ckb" + id.Substring(7);
    return id;
  }
  // Tells whether ICU has data of the culture's own language and script (its locale, or its language with its script,
  // or its language alone when that is written in the same script): otherwise ICU would answer with the root locale's
  // or another script's letters.
  public static bool Has(string culture) {
    if (available == null) {
      available = new HashSet<string>();
      int n = uloc_countAvailable();
      for (int i = 0; i < n; i++) available.Add(Marshal.PtrToStringAnsi(uloc_getAvailable(i)));
    }
    string id = IcuName(culture);
    string max = Maximize(id);
    if (max == null) return false;
    string[] p = max.Split('_');
    if (p.Length < 2) return false;
    if (available.Contains(id) || available.Contains(max)) return true;
    if (p.Length >= 3 && available.Contains(p[0] + "_" + p[2]) && (Maximize(p[0] + "_" + p[2]) == p[0] + "_" + p[1] + "_" + p[2])) return true;
    if (available.Contains(p[0] + "_" + p[1])) return true;
    if (available.Contains(p[0])) { string lm = Maximize(p[0]); return (lm != null) && (lm.Split('_').Length > 1) && (lm.Split('_')[1] == p[1]); }
    return false;
  }
  static string Maximize(string id) {
    var b = new StringBuilder(200);
    int st = 0;
    uloc_addLikelySubtags(id, b, 200, ref st);
    return (st > 0) ? null : b.ToString();
  }
  // The culture's everyday letters: the standard exemplar characters (each a unit, a surrogate pair or a text of more
  // than one), each in lower case as ICU gives it and in upper case (and with only its first letter in upper case, for
  // a text of more than one), by the culture's own casing (TextInfo).
  public static List<string> Letters(string culture) {
    var r = new List<string>();
    int st = 0;
    IntPtr d = ulocdata_open(IcuName(culture), ref st);
    if (st > 0) throw new Exception("ulocdata_open fails for " + culture + ": " + st);
    int s2 = 0;
    IntPtr set = ulocdata_getExemplarSet(d, IntPtr.Zero, 0, 0, ref s2);
    if (s2 > 0) { ulocdata_close(d); throw new Exception("ulocdata_getExemplarSet fails for " + culture + ": " + s2); }
    var found = new List<string>();
    int n = uset_getItemCount(set);
    var buffer = new char[256];
    for (int i = 0; i < n; i++) {
      int a, b, s3 = 0;
      int length = uset_getItem(set, i, out a, out b, buffer, 256, ref s3);
      if (s3 > 0) throw new Exception("uset_getItem fails for " + culture + ": " + s3);
      if (length > 0) { found.Add(new string(buffer, 0, length)); continue; }
      for (int c = a; c <= b; c++) found.Add(Char.ConvertFromUtf32(c));
    }
    uset_close(set);
    ulocdata_close(d);
    System.Globalization.TextInfo text;
    try { text = System.Globalization.CultureInfo.GetCultureInfo(culture).TextInfo; } catch { text = System.Globalization.CultureInfo.InvariantCulture.TextInfo; }
    var seen = new HashSet<string>();
    foreach (string s in found) {
      if (seen.Add(s)) r.Add(s);
      string upper = text.ToUpper(s);
      if (seen.Add(upper)) r.Add(upper);
      if (s.Length > 1 && !Char.IsSurrogate(s[0])) {
        string first = text.ToUpper(s.Substring(0, 1)) + s.Substring(1);
        if (seen.Add(first)) r.Add(first);
      }
    }
    return r;
  }
}
"@

# glibc's name for a Windows culture name (specific, without a sort variant). Rules:
# - the invariant culture ("", x-IV) is C.UTF-8;
# - language_REGION.UTF-8, with "@modifier" where glibc marks a script or variant;
# - the script is dropped where glibc's locale of that language uses it, else it becomes a modifier:
#   sr-Latn @latin (glibc's sr_RS is Cyrillic) but sr-Latn-ME none (glibc's sr_ME is Latin), sr-Cyrl-ME @cyrillic;
#   uz-Cyrl @cyrillic (glibc's uz_UZ is Latin); ks-Deva and sd-Deva @devanagari (glibc's ks_IN, sd_IN are Arabic);
#   scripts glibc has no locale for keep their name so that newlocale fails rather than sort by another script:
#   az-Cyrl @cyrillic, bs-Cyrl @cyrillic, iu-Latn @latin, mn-Mong @mongolian, tzm-Tfng @tifinagh, tzm-Arab @arabic;
# - the variant valencia (ca-ES-valencia) is @valencia; other variants and private-use parts (qps-ploc, x-...) go;
# - ku-Arab (Windows' Central Kurdish) is glibc's ckb;
# - the region CS (Serbia and Montenegro, Windows' old sr-*-CS) is RS;
# - numeric regions (029, 419, 001) stay as they are here, and get a stand-in below (glibc has none of them).
function GlibcName([string]$Culture, [switch]$Own) {
  if (($Culture -eq '') -or ($Culture -like 'x-IV*')) { return 'C.UTF-8' }
  $parts = $Culture.Split('-')
  $lang = $parts[0].ToLowerInvariant()
  $script = ''
  $region = ''
  $variant = ''
  for ($i = 1; $i -lt $parts.Length; $i++) {
    $p = $parts[$i]
    if ($p.Length -eq 1) { break }
    if ($p -match '^[A-Za-z]{4}$') {
      $script = $p.Substring(0, 1).ToUpperInvariant() + $p.Substring(1).ToLowerInvariant()
    } elseif (($p -match '^[A-Za-z]{2}$') -or ($p -match '^[0-9]{3}$')) {
      $region = $p.ToUpperInvariant()
    } else {
      $variant = $p.ToLowerInvariant()
    }
  }
  if (($lang -eq 'ku') -and ($script -eq 'Arab')) { $lang = 'ckb'; $script = '' }
  if ($region -eq 'CS') { $region = 'RS' }
  $modifier = ''
  switch ("$lang-$script") {
    'sr-Latn' { if ($region -ne 'ME') { $modifier = 'latin' } }
    'sr-Cyrl' { if ($region -eq 'ME') { $modifier = 'cyrillic' } }
    'uz-Cyrl' { $modifier = 'cyrillic' }
    'ks-Deva' { $modifier = 'devanagari' }
    'sd-Deva' { $modifier = 'devanagari' }
    'az-Cyrl' { $modifier = 'cyrillic' }
    'bs-Cyrl' { $modifier = 'cyrillic' }
    'iu-Latn' { $modifier = 'latin' }
    'mn-Mong' { $modifier = 'mongolian' }
    'tzm-Tfng' { $modifier = 'tifinagh' }
    'tzm-Arab' { $modifier = 'arabic' }
  }
  if ($variant -eq 'valencia') { $modifier = 'valencia' }
  $name = $lang
  if ($region -ne '') { $name += '_' + $region }
  $name += '.UTF-8'
  if ($modifier -ne '') { $name += '@' + $modifier }
  # -Own: the culture's own name, without its stand-in.
  if ($GlibcStandIns.Contains($name) -and -not $Own) { $name = $GlibcStandIns[$name] }
  return $name
}

# The stand-ins: for each name above that glibc has no locale for (not among GlibcSources), the glibc locale it sorts by
# instead (chosen below from glibc's orders). Empty until then, so GlibcName gives own names.
$GlibcStandIns = @{}
# For each name: the neighbours glibc's order of its locale (or stand-in) has otherwise than Windows' (below): name -> count.
$StandInCounts = @{}
# glibc 2.39's locale sources (the names every stand-in and every other name must come from): a name the script
# makes that is not among them gets a stand-in, so no Windows culture is ever sorted by a missing locale.
$GlibcSources = @('aa_DJ','aa_ER','aa_ET','ab_GE','af_ZA','agr_PE','ak_GH','am_ET','an_ES','anp_IN','ar_AE','ar_BH','ar_DZ',
  'ar_EG','ar_IN','ar_IQ','ar_JO','ar_KW','ar_LB','ar_LY','ar_MA','ar_OM','ar_QA','ar_SA','ar_SD','ar_SS','ar_SY','ar_TN','ar_YE',
  'as_IN','ast_ES','ayc_PE','az_AZ','az_IR','be_BY','be_BY@latin','bem_ZM','ber_DZ','ber_MA','bg_BG','bhb_IN','bho_IN','bho_NP',
  'bi_VU','bn_BD','bn_IN','bo_CN','bo_IN','br_FR','brx_IN','bs_BA','byn_ER','ca_AD','ca_ES','ca_ES@valencia','ca_FR','ca_IT',
  'ce_RU','chr_US','ckb_IQ','cmn_TW','crh_RU','crh_UA','csb_PL','cs_CZ','cv_RU','cy_GB','da_DK','de_AT','de_BE','de_CH','de_DE',
  'de_IT','de_LI','de_LU','doi_IN','dsb_DE','dv_MV','dz_BT','el_CY','el_GR','en_AG','en_AU','en_BW','en_CA','en_DK','en_GB',
  'en_HK','en_IE','en_IL','en_IN','en_NG','en_NZ','en_PH','en_SC','en_SG','en_US','en_ZA','en_ZM','en_ZW','eo','eo_US','es_AR',
  'es_BO','es_CL','es_CO','es_CR','es_CU','es_DO','es_EC','es_ES','es_GT','es_HN','es_MX','es_NI','es_PA','es_PE','es_PR',
  'es_PY','es_SV','es_US','es_UY','es_VE','et_EE','eu_ES','eu_FR','fa_IR','ff_SN','fi_FI','fil_PH','fo_FO','fr_BE','fr_CA',
  'fr_CH','fr_FR','fr_LU','fur_IT','fy_DE','fy_NL','ga_IE','gbm_IN','gd_GB','gez_ER','gez_ET','gl_ES','gu_IN','gv_GB','hak_TW',
  'ha_NG','he_IL','hif_FJ','hi_IN','hne_IN','hr_HR','hsb_DE','ht_HT','hu_HU','hy_AM','ia_FR','id_ID','ig_NG','ik_CA','is_IS',
  'it_CH','it_IT','iu_CA','ja_JP','kab_DZ','ka_GE','kk_KZ','kl_GL','km_KH','kn_IN','kok_IN','ko_KR','ks_IN','ks_IN@devanagari',
  'ku_TR','kv_RU','kw_GB','ky_KG','lb_LU','lg_UG','li_BE','lij_IT','li_NL','ln_CD','lo_LA','lt_LT','lv_LV','lzh_TW','mag_IN',
  'mai_IN','mai_NP','mfe_MU','mg_MG','mhr_RU','mi_NZ','miq_NI','mjw_IN','mk_MK','ml_IN','mni_IN','mn_MN','mnw_MM','mr_IN',
  'ms_MY','mt_MT','my_MM','nan_TW','nan_TW@latin','nb_NO','nds_DE','nds_NL','ne_NP','nhn_MX','niu_NU','niu_NZ','nl_AW','nl_BE',
  'nl_NL','nn_NO','nr_ZA','nso_ZA','oc_FR','om_ET','om_KE','or_IN','os_RU','pa_IN','pap_AW','pap_CW','pa_PK','pl_PL','ps_AF',
  'pt_BR','pt_PT','quz_PE','raj_IN','rif_MA','ro_RO','ru_RU','ru_UA','rw_RW','sah_RU','sa_IN','sat_IN','sc_IT','sd_IN',
  'sd_IN@devanagari','sd_PK','se_NO','sgs_LT','shn_MM','shs_CA','sid_ET','si_LK','sk_SK','sl_SI','sm_WS','so_DJ','so_ET','so_KE',
  'so_SO','sq_AL','sq_MK','sr_ME','sr_RS','sr_RS@latin','ssy_ER','ss_ZA','st_ZA','su_ID','sv_FI','sv_SE','sw_KE','sw_TZ','syr','szl_PL','ta_IN',
  'ta_LK','tcy_IN','te_IN','tg_TJ','the_NP','th_TH','ti_ER','ti_ET','tig_ER','tk_TM','tl_PH','tn_ZA','tok','to_TO','tpi_PG',
  'tr_CY','tr_TR','ts_ZA','tt_RU','tt_RU@iqtelif','ug_CN','ug_CN@latin','uk_UA','unm_US','ur_IN','ur_PK','uz_UZ','uz_UZ@cyrillic',
  've_ZA','vi_VN','wa_BE','wae_CH','wal_ET','wo_SN','xh_ZA','yi_US','yo_NG','yue_HK','yuw_PG','zgh_MA','zh_CN','zh_HK','zh_SG',
  'zh_TW','zu_ZA')
# Tells whether a glibc locale name (as GlibcName makes it) has a source in glibc; C.UTF-8 is built in.
function HasGlibcSource([string]$Name) {
  if ($Name -eq 'C.UTF-8') { return $true }
  return ($GlibcSources -contains ($Name -replace '\.UTF-8', ''))
}

$clock = [Diagnostics.Stopwatch]::StartNew()
$valid = [LocaleSweep]::Valid(0, $Highest)
Write-Host ("{0} valid IDs, highest &H{1:X}, swept in {2:N0} s" -f $valid.Count, $valid[$valid.Count - 1], $clock.Elapsed.TotalSeconds)

# The user's own locale: an ID whose language part is 0 (LANG_NEUTRAL: 0, &H400 LOCALE_USER_DEFAULT, &H800
# LOCALE_SYSTEM_DEFAULT, &HC00, &H1400, ...) that Windows reads as the user's locale is "*", whatever that is.
$user = [LocaleSweep]::Name(0x400)

# The culture an ID's text comparison sorts by: its own (a sort variant's, "de-DE_phoneb", read as "de-DE"), a neutral
# one made specific; "*" for the user's own locale.
function CultureOf([long]$Id) {
  $windows = [LocaleSweep]::Name($Id)
  if ($windows -eq $null) { throw ("LCIDToLocaleName fails for valid ID &H{0:X}" -f $Id) }
  if ((($Id -band 0x3FF) -eq 0) -and ($windows -eq $user)) { return '*' }
  $culture = $windows -replace '_.*$', ''
  if (($culture -ne '') -and ($culture -notlike 'x-IV*')) {
    try { $culture = [Globalization.CultureInfo]::CreateSpecificCulture($culture).Name } catch { }
  }
  return $culture
}

# The culture of each own name (glibc's name for a culture, without its stand-in): that of the first ID that has it.
$cultureOfName = [ordered]@{}
$firstIdOfName = @{}
foreach ($id in $valid) {
  $culture = CultureOf $id
  if ($culture -eq '*') { continue }
  $own = GlibcName $culture -Own
  if (-not $cultureOfName.Contains($own)) { $cultureOfName[$own] = $culture; $firstIdOfName[$own] = $id }
}

# The width and kana fold (WidthFold above).
$fold = [WidthFold]::Build()

# Windows' expansions (Expansions above) for every ID that is not the user's own locale: each unit with its letters in
# lower case and folded (LocaleFoldUnit's fold), kept only when CompareStringW of that ID calls the unit and the letters
# equal and they are 2 to 4 units. The expansions of &H409 are the default; an ID whose expansions differ gets a set of
# its own (IDs with the same differences share one).
function FoldLower([string]$Text) {
  $t = ''
  foreach ($c in ([Expansions]::Lower($Text)).ToCharArray()) {
    if ($fold.ContainsKey([int]$c)) { $t += $fold[[int]$c] } else { $t += $c }
  }
  return $t
}
function ExpansionsOf([long]$Id) {
  $found = [Expansions]::Build([uint32]$Id)
  $kept = New-Object 'System.Collections.Generic.SortedDictionary[int,string]'
  foreach ($u in $found.Keys) {
    if ($u -lt 128) { throw ("ID &H{0:X}: U+{1:X4} is spelled out; the Linux library's fast path for ASCII would miss it" -f $Id, $u) }
    $letters = FoldLower $found[$u]
    if (($letters.Length -lt 2) -or ($letters.Length -gt 4) -or ($letters.IndexOf([char]0) -ge 0)) { continue }
    if (-not [Expansions]::Equal([uint32]$Id, ([string][char]$u), $letters)) { continue }
    $kept[$u] = $letters
  }
  return $kept
}
$clock = [Diagnostics.Stopwatch]::StartNew()
$default = ExpansionsOf 0x409
$setOfDiff = [ordered]@{}
$idSets = @{}
# Each set's whole table of expansions (0 the default), for StandIns.Transform.
$setTables = @{ 0 = $default }
foreach ($id in $valid) {
  if ((CultureOf $id) -eq '*') { continue }
  $own = ExpansionsOf $id
  $diff = New-Object System.Collections.Generic.List[string]
  foreach ($u in $default.Keys) { if (-not $own.ContainsKey($u)) { $diff.Add(('{0}=' -f $u)) } elseif ($own[$u] -cne $default[$u]) { $diff.Add(('{0}={1}' -f $u, $own[$u])) } }
  foreach ($u in $own.Keys) { if (-not $default.ContainsKey($u)) { $diff.Add(('{0}={1}' -f $u, $own[$u])) } }
  if ($diff.Count -eq 0) { continue }
  $key = $diff -join ';'
  if (-not $setOfDiff.Contains($key)) { $setOfDiff[$key] = $setOfDiff.Count + 1; $setTables[$setOfDiff[$key]] = $own }
  $idSets[$id] = $setOfDiff[$key]
}
Write-Host ("{0} default expansions, {1} sets of differences, in {2:N0} s" -f $default.Count, $setOfDiff.Count, $clock.Elapsed.TotalSeconds)

# Chooses the stand-ins from glibc's own order (agent's decision, 2026-12-22, fourth fix round of 0.0.296; until then
# they were chosen by comparing Windows' order of the culture with Windows' order of the candidate's culture, which is
# not what UBE does on Linux: az-Cyrl-AZ went to az_AZ, a Latin locale). The items (StandIns.Items: U+0020 to U+2FFF,
# the kana, the Hangul letters and a sample of the Hangul syllables and the ideographs, every culture's everyday
# letters, and the probes below) are ordered by each Windows culture (CompareStringEx with StrComp's flags) and by glibc
# in each of its locales, as UBE's Linux library gives them to wcscoll_l (StandIns.Transform, with the expansions of the
# culture's first ID). A count of a culture and a glibc locale is the number of pairs of items (any two) that glibc
# orders otherwise than the culture's Windows order (before, equal or after), over a set of the culture's items. The
# count that decides is over its everyday letters (EverydayOf below); the count over its script letters (the items
# written in its own scripts, GetLocaleInfoEx LOCALE_SSCRIPTS, "Latn" for en-US; KeepOf below) breaks ties. 0 means
# StrComp by that locale orders every two of those letters as Windows does.
# Earlier tries, measured 2026-12-22, chose badly. Counting neighbours (each item and the next in Windows' order) over
# all items gave bo_CN to en-JM and rm-CH: every locale shares about 1900 differences of glibc's common table, and
# Tibetan decided the few left. Over the culture's scripts and the common characters (digits, punctuation, symbols),
# neighbours gave sv_SE to en-JM: a letter moved far (Swedish a-ring after z) differs in only the two neighbours at each
# end. Pairs over the same items gave uk_UA to en-JM: about 1.8 million of 8.2 million pairs differ in every locale,
# mostly symbols, and uk_UA's place for Latin among them decided. Over the script letters alone, uk_UA still beat en_US
# for en-JM by 72 of 644680 pairs (it ignores the apostrophe of U+0149's spelling "'n", as Windows does), mt_MT beat
# en_US for co-FR by 28 (glibc's Maltese sorts c-dot, g-dot, h-bar and z-dot as letters of their own), and fa_IR won
# fa-AF although it orders 115 of the 1128 pairs of the Persian alphabet otherwise, ps_AF 49: the rare letters
# decided. So the language comes first, then Windows' own likeness, and the everyday letters decide within each step.
# The choice, in steps: 0, a locale of the culture's own language (en-JM one of English; zh-MO one of Chinese, where
# glibc's cmn_TW counts as Chinese); 1, one of another language written in one of its scripts whose Windows culture
# orders the culture's everyday letters exactly as the culture does (co-FR and en-US); 2, one of another language
# written in one of its scripts; 3, one of another script. The script of a locale is what Windows says for the
# locale's own culture. The count decides within each step; of steps 0 to 2 an earlier step wins while its best counts
# at most the margin more than the best of the three (below: fa-AF takes ps_AF, as fa_IR counts 99 of 903 pairs and
# ps_AF 40), and in step 1 en_US first while it counts at most that much more (co-FR, la-VA: en_US). Step 3 replaces
# that choice only when its best counts more than the margin fewer and its whole picture (below, with the digits and
# punctuation and all the culture's script letters) is smaller, and is taken when no locale is of the culture's
# language or script (until the sixth fix round only then). A culture glibc has a locale of the same name for chooses
# within its language, and keeps that locale while it counts at most the margin more than the best of its language
# (until the fifth fix round it kept it always, and zh-TW sorted by zh_TW, to which glibc gives its plain table).
# Among equal counts of everyday letters: en_US first in step 1, then the fewest pairs of script letters, then a locale
# of the same language and script, then of the same language, then en_US.UTF-8 (glibc's plain table, iso14651_t1), then
# the one whose Windows culture has the lowest ID, then the first by name. C.UTF-8 (by code point) is no candidate.
$Probes = @('aa', 'ae', 'ch', 'cs', 'dz', 'dzs', 'gy', 'lj', 'll', 'ly', 'nj', 'ny', 'oe', 'rr', 'ss', 'sz', 'ty', 'zs', 'th',
  'ng', 'ij', 'kh', 'gh', 'ph', 'sh', 'zh', 'ts', 'ab', 'az', 'ca', 'cz', 'da', 'dy', 'ga', 'gz', 'hz', 'ia', 'iz', 'la', 'lz',
  'na', 'nz', 'oa', 'oz', 'ra', 'rz', 'sa', 'st', 'ta', 'tz', 'za', 'zz')
# Each culture's everyday letters (Exemplars above; $null where ICU has no data of its language and script), and the
# items they add: every letter not already measured, but of the ideographs (which Chinese and Japanese have thousands
# of) every 8th of each culture's own, in code point order, and of the Hangul syllables only the every 16th above.
function IsIdeograph([string]$Letter) {
  $u = [int]$Letter[0]
  return ((($u -ge 0x3400) -and ($u -le 0x9FFF)) -or (($u -ge 0xF900) -and ($u -le 0xFAFF)) -or (($u -ge 0xD840) -and ($u -le 0xD87F)))
}
$lettersOfName = @{}
$extras = New-Object System.Collections.Generic.List[string]
foreach ($name in $cultureOfName.Keys) {
  if ($name -eq 'C.UTF-8') { continue }
  $culture = $cultureOfName[$name]
  if (-not [Exemplars]::Has($culture)) { $lettersOfName[$name] = $null; continue }
  $letters = [Exemplars]::Letters($culture)
  $lettersOfName[$name] = $letters
  $ideographs = @($letters | Where-Object { IsIdeograph $_ } | Sort-Object { [int]$_[0] }, { $_ })
  for ($k = 0; $k -lt $ideographs.Count; $k += 8) { $extras.Add($ideographs[$k]) }
  foreach ($l in $letters) {
    if (IsIdeograph $l) { continue }
    if (($l.Length -eq 1) -and ([int]$l[0] -ge 0xAC00) -and ([int]$l[0] -le 0xD7A3)) { continue }
    $extras.Add($l)
  }
}
$items = [StandIns]::Items([string[]]$Probes, [string[]]$extras)
# The transformed items (each text once; 0 is the empty text, which glibc's ignored items equal), and for each set of
# expansions a culture uses, each item's number among them.
$setOfName = @{}
foreach ($name in $cultureOfName.Keys) {
  $set = 0
  if ($idSets.ContainsKey($firstIdOfName[$name])) { $set = $idSets[$firstIdOfName[$name]] }
  $setOfName[$name] = $set
}
$union = New-Object System.Collections.Generic.List[string]
$unionIndex = New-Object 'System.Collections.Generic.Dictionary[string,int]'
$union.Add('')
$unionIndex[''] = 0
$mapOfSet = @{}
foreach ($set in @($setOfName.Values | Sort-Object -Unique)) {
  $map = New-Object int[] $items.Length
  for ($i = 0; $i -lt $items.Length; $i++) {
    $t = [StandIns]::Transform($items[$i], $setTables[$set], $fold)
    if (-not $unionIndex.ContainsKey($t)) { $unionIndex[$t] = $union.Count; $union.Add($t) }
    $map[$i] = $unionIndex[$t]
  }
  $mapOfSet[$set] = $map
}
# glibc's name of each locale source ("sr_RS@latin" is sr_RS.UTF-8@latin, "eo" eo.UTF-8).
function NameOfSource([string]$Source) {
  if ($Source -match '^([^@]+)@(.+)$') { return ($Matches[1] + '.UTF-8@' + $Matches[2]) }
  return ($Source + '.UTF-8')
}
# items.tsv for tools/glibc-orders.sh on Linux: each transformed item and its number, UTF-8, LF.
$tsv = New-Object System.Text.StringBuilder
for ($i = 0; $i -lt $union.Count; $i++) {
  if (($union[$i].IndexOf("`t") -ge 0) -or ($union[$i].IndexOf("`n") -ge 0)) { throw ("item {0} holds a tab or a line feed" -f $i) }
  [void]$tsv.Append($union[$i]).Append("`t").Append($i).Append("`n")
}
$utf8 = New-Object System.Text.UTF8Encoding($false)
$tsvBytes = $utf8.GetBytes($tsv.ToString())
$tsvMd5 = (([Security.Cryptography.MD5]::Create().ComputeHash($tsvBytes)) | ForEach-Object { $_.ToString('x2') }) -join ''
if ($WriteItems -ne '') {
  # items.tsv and locales.txt (glibc's locale sources).
  if (-not (Test-Path $WriteItems)) { New-Item -ItemType Directory -Path $WriteItems | Out-Null }
  [IO.File]::WriteAllBytes((Join-Path $WriteItems 'items.tsv'), $tsvBytes)
  [IO.File]::WriteAllText((Join-Path $WriteItems 'locales.txt'), (($GlibcSources -join "`n") + "`n"), $utf8)
  Write-Host ("{0}: {1} items ({2} transformed, MD5 {4}), {3} locales; now run tools/glibc-orders.sh there on Linux" -f $WriteItems, $items.Length, $union.Count, $GlibcSources.Count, $tsvMd5)
  exit 0
}
if ($GlibcOrders -eq '') { throw 'Give -GlibcOrders <folder> (made by tools/glibc-orders.sh on Linux from what -WriteItems wrote).' }
# The orders must be of these items: glibc-orders.sh writes the MD5 of the items.tsv it sorted (orders/items.md5).
$md5File = Join-Path $GlibcOrders 'orders/items.md5'
if (-not (Test-Path -LiteralPath $md5File)) { throw "$md5File is missing: run tools/glibc-orders.sh again on the items -WriteItems writes now." }
$sortedMd5 = ([IO.File]::ReadAllText($md5File)).Trim().Split(' ')[0]
if ($sortedMd5 -ne $tsvMd5) { throw "glibc's orders are of other items (MD5 $sortedMd5, the items now $tsvMd5): run -WriteItems and tools/glibc-orders.sh again." }
# glibc's orders: orders/<name>.txt, or the file same.txt names for it (identical orders are stored once).
$glibcRank = @{}
$sameAs = @{}
$sameFile = Join-Path $GlibcOrders 'orders/same.txt'
if (Test-Path $sameFile) {
  foreach ($line in [IO.File]::ReadAllLines($sameFile)) { $p = $line.Split(' '); if ($p.Count -eq 2) { $sameAs[$p[0]] = $p[1] } }
}
$notBuilt = @()
foreach ($source in $GlibcSources) {
  $name = NameOfSource $source
  $file = $name
  if ($sameAs.ContainsKey($name)) { $file = $sameAs[$name] }
  $path = Join-Path $GlibcOrders ('orders/' + $file + '.txt')
  if (-not (Test-Path -LiteralPath $path)) { $notBuilt += $name; continue }
  if ($sameAs.ContainsKey($name) -and $glibcRank.ContainsKey($file)) { $glibcRank[$name] = $glibcRank[$file]; continue }
  $glibcRank[$name] = [StandIns]::ReadGlibc($path, $union.Count)
}
if ($notBuilt.Count -gt 0) { Write-Host ("No glibc order for {0} locales (localedef failed there): {1}" -f $notBuilt.Count, ($notBuilt -join ', ')) }
$clock = [Diagnostics.Stopwatch]::StartNew()
$measured = @($cultureOfName.Keys | Where-Object { $_ -ne 'C.UTF-8' })
$orders = [StandIns]::MeasureAll([string[]]@($measured | ForEach-Object { $cultureOfName[$_] }), $items)
$orderOf = @{}
for ($k = 0; $k -lt $measured.Count; $k++) { $orderOf[$measured[$k]] = $orders[$k] }
# The language of a glibc name; glibc's cmn (Mandarin, cmn_TW) is the language Windows calls zh.
function LanguageOf([string]$Name) {
  $language = ($Name -replace '[_.@].*$', '')
  if ($language -eq 'cmn') { $language = 'zh' }
  return $language
}
# The script of a glibc name: that in the name of its Windows culture ("Cyrl" for sr-Cyrl-BA), else its modifier's.
function ScriptOf([string]$Name) {
  if ($cultureOfName.Contains($Name)) { if ($cultureOfName[$Name] -cmatch '-([A-Z][a-z]{3})(-|$)') { return $Matches[1] } else { return '' } }
  switch -regex ($Name) { '@latin$' { return 'Latn' } '@cyrillic$' { return 'Cyrl' } '@devanagari$' { return 'Deva' } }
  return ''
}
$candidates = @($GlibcSources | ForEach-Object { NameOfSource $_ } | Where-Object { $glibcRank.ContainsKey($_) })
# The Unicode script of each unit of the items (Script property, ISO 15924 codes as Windows gives them), from the Perl of
# Git for Windows (its Unicode tables, as tools/make-unicode-tables.pl). Codes Perl does not know as a script (Windows'
# Hans, Hant, Jpan, Kore, which name a mix of others) are left out.
$scriptsOfCulture = @{}
$allScripts = @{}
foreach ($name in $measured) {
  $scriptsOfCulture[$name] = [StandIns]::Scripts($cultureOfName[$name])
  foreach ($s in $scriptsOfCulture[$name]) { $allScripts[$s] = 1 }
}
$perl = Get-Command perl -ErrorAction SilentlyContinue
if ($perl -eq $null) { $perl = Join-Path $env:ProgramFiles 'Git\usr\bin\perl.exe' } else { $perl = $perl.Source }
if (-not (Test-Path -LiteralPath $perl)) { throw 'Perl (from Git for Windows) is needed for the scripts of the characters.' }
$perlFile = [IO.Path]::Combine([IO.Path]::GetTempPath(), ('make-locale-names-{0}.pl' -f $PID))
[IO.File]::WriteAllText($perlFile, (@(
  'my @codes = grep { eval { qr/\p{sc=$_}/; 1 } } @ARGV;',
  'my %re = map { $_ => qr/\p{sc=$_}/ } @codes;',
  'for my $u (0x20 .. 0xFFFF) { next if ($u >= 0xD800 && $u <= 0xDFFF); my $c = chr($u); my @m = grep { $c =~ $re{$_} } @codes; printf("%X %s\n", $u, join(" ", @m)); }'
) -join "`n"))
$scriptLines = & $perl $perlFile @($allScripts.Keys | Sort-Object)
$perlExit = $LASTEXITCODE
Remove-Item -LiteralPath $perlFile -ErrorAction SilentlyContinue
if ($perlExit -ne 0) { throw ('Perl failed ({0}) on the scripts of the characters.' -f $perlExit) }
$scriptsOfUnit = @{}
foreach ($line in $scriptLines) {
  $p = $line.Split(' ')
  $scriptsOfUnit[[Convert]::ToInt32($p[0], 16)] = @($p | Select-Object -Skip 1 | Where-Object { $_ -ne '' })
}
if ($scriptsOfUnit.Count -ne (0xFFFF - 0x1F - 0x800)) { throw ('Perl gave the scripts of {0} characters, not {1}.' -f $scriptsOfUnit.Count, (0xFFFF - 0x1F - 0x800)) }
# The count that breaks ties takes a culture's script letters: the items whose every unit is of a script the culture
# writes in. Digits, punctuation, symbols (Zyyy) and lone combining marks (Zinh) are left out: glibc orders them
# otherwise than Windows in the same way in every locale, and they drowned the differences between the locales. So are
# the CJK and Kangxi radicals (U+2E80 to U+2FDF): of the script Han, but no letters (until the fifth fix round of 0.0.296
# about half of the letters counted for ja-JP and ko-KR were radicals).
$keepOfScripts = @{}
function KeepOf([string]$Name) {
  $own = @($scriptsOfCulture[$Name])
  $key = (($own | Sort-Object -Unique) -join ';')
  if (-not $keepOfScripts.ContainsKey($key)) {
    $keep = New-Object bool[] $items.Length
    for ($i = 0; $i -lt $items.Length; $i++) {
      $ok = $true
      foreach ($ch in $items[$i].ToCharArray()) {
        if (([int]$ch -ge 0x2E80) -and ([int]$ch -le 0x2FDF)) { $ok = $false; break }
        $match = $false
        foreach ($s in $scriptsOfUnit[[int]$ch]) { if ($own -contains $s) { $match = $true; break } }
        if (-not $match) { $ok = $false; break }
      }
      $keep[$i] = $ok
    }
    $keepOfScripts[$key] = $keep
  }
  return ,$keepOfScripts[$key]
}
# The count that decides takes a culture's everyday letters (lead's decision, fifth fix round of 0.0.296; until then the
# script letters decided, and the choices for Latin cultures were made by a few dozen of 644680 pairs, all of rare
# letters such as U+01C0 to U+01C3 and Roman numerals): its letters, upper and lower case, with their accented forms, as
# Windows' own ICU data lists them (CLDR's standard exemplar characters, Exemplars above; agent's choice of source: they
# list every language's everyday letters, while glibc's LC_COLLATE sources mostly say only `copy "iso14651_t1"` and
# list just the letters a language sorts otherwise), as far as they are among the items. A culture whose language and
# script ICU has no data for, or whose exemplar characters of its own scripts Windows weighs fewer than two of (ICU on Windows has la and
# pap without exemplar characters; Windows ignores chr's lower-case Cherokee, which .NET does not change to upper case),
# takes its script's basic letters: for Latin, A to Z and the letters of U+00C0 to U+024F, and the items of two or three
# of them (the probes, such as "ll" and "ch", and other languages' everyday letters of more than one, so that a locale
# that sorts "ll" as a letter of its own, as Welsh does, counts it); for another script, its script letters (KeepOf). EverydaySource says which.
$everydaySource = @{}
function EverydayOf([string]$Name, $WindowsOrder) {
  $letters = $lettersOfName[$Name]
  $keep = New-Object bool[] $items.Length
  $weighed = 0
  if ($null -ne $letters) {
    $set = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($l in $letters) { [void]$set.Add($l) }
    $own = @($scriptsOfCulture[$Name])
    for ($i = 0; $i -lt $items.Length; $i++) {
      if (-not $set.Contains($items[$i])) { continue }
      # A letter of another script is left out: ICU on Windows has tzm_Tfng_MA and tzm_Arab_MA with the Latin
      # letters of tzm. A letter of no script Windows names (U+02BC, a combining mark) stays.
      $scripts = @()
      if ($scriptsOfUnit.ContainsKey([int]$items[$i][0])) { $scripts = @($scriptsOfUnit[[int]$items[$i][0]]) }
      $ok = ($scripts.Count -eq 0)
      foreach ($s in $scripts) { if ($own -contains $s) { $ok = $true; break } }
      $keep[$i] = $ok
    }
    $weighed = [StandIns]::KeptCount($WindowsOrder, $keep)
  }
  if ($weighed -ge 2) {
    $everydaySource[$Name] = 'CLDR'
  } elseif (@($scriptsOfCulture[$Name]) -contains 'Latn') {
    $keep = New-Object bool[] $items.Length
    for ($i = 0; $i -lt $items.Length; $i++) {
      $s = $items[$i]
      if ($s.Length -gt 3) { continue }
      $ok = $true
      foreach ($ch in $s.ToCharArray()) {
        $u = [int]$ch
        if (-not ((($u -ge 0x41) -and ($u -le 0x5A)) -or (($u -ge 0x61) -and ($u -le 0x7A)) -or (($u -ge 0xC0) -and ($u -le 0x24F) -and [char]::IsLetter($ch)))) { $ok = $false; break }
      }
      $keep[$i] = $ok
    }
    $everydaySource[$Name] = 'Latin basics'
  } else {
    $keep = (KeepOf $Name).Clone()
    $everydaySource[$Name] = 'script letters'
  }
  return ,$keep
}
$keepAll = New-Object bool[] $items.Length
for ($i = 0; $i -lt $items.Length; $i++) { $keepAll[$i] = $true }
# A line of the report: a culture, its stand-in (if any) and the counts (everyday letters, given; script letters, given;
# neighbours of the everyday letters; pairs over all items).
function ReportLine([string]$Name, [string]$StandIn, [long]$Daily, [long]$Script, $WindowsOrder, $GlibcOrder, $Everyday, $Keep) {
  $kept = [long]([StandIns]::KeptCount($WindowsOrder, $Everyday))
  $scriptKept = [long]([StandIns]::KeptCount($WindowsOrder, $Keep))
  $neighbours = [StandIns]::Differences($WindowsOrder, $GlibcOrder, $Everyday)
  $all = [StandIns]::PairDifferences($WindowsOrder, $GlibcOrder, $keepAll)
  $example = ''
  if ($neighbours -gt 0) { $example = [StandIns]::Example($WindowsOrder, $GlibcOrder, $Everyday, $items) }
  $to = ''
  if ($StandIn -ne '') { $to = ' -> ' + $StandIn }
  return ("  {0,-22} {1,-12} {2,-10}{3} everyday ({4}) {5} of {6}, script {7} of {8}, neighbours {9} of {10}, all items {11}:{12}" -f `
    $Name, $cultureOfName[$Name], ($scriptsOfCulture[$Name] -join ';'), $to, $everydaySource[$Name], $Daily, ($kept * ($kept - 1) / 2), `
    $Script, ($scriptKept * ($scriptKept - 1) / 2), $neighbours, [Math]::Max(0, ($kept - 1)), $all, $example)
}
# The margin (agent's decision, fifth fix round of 0.0.296; its reason measured in the sixth): 1 % of the pairs of the
# culture's everyday letters, at least one. An earlier step of the choice (a locale of the culture's language before one
# of another language; one whose Windows culture orders the letters as the culture does, en_US first, before any other),
# and the locale of the culture's own name, win while they count at most that much more; a locale of another script
# wins only when it counts more than that much less (and its whole picture is smaller, below). Measured without it
# (sixth fix round, the same orders): la-VA, qps-ploc, quz-BO, quz-EC and pap-029 took ha_NG instead of en_US, quz_PE
# and pap_AW, as ha_NG orders 3 of their 125751 pairs of Latin basics fewer otherwise, rare letters such as
# U+0253 (b with hook), which none of these languages writes; and tzm-Arab-MA took ps_AF instead of ar_SA (whose
# Windows culture orders its letters as it does), 120 of 29646 pairs of Arabic letters fewer, but 77 pairs of digits
# and punctuation more. These cultures have no everyday letters in ICU on Windows and
# count over a script's basic or whole letters, so a few letters they never write decided. The margin keeps such
# differences from moving a culture away from its language or from Windows' likeness; no culture with everyday letters
# of its own (CLDR) changes with it today. A culture with a locale of its own name keeps it while it counts at most the
# margin more than the best of its language: a programmer who writes the culture's ID (zh-TW's &H404) wants Windows'
# order, which a locale's name does not prove.
# The whole picture (agent's decision, sixth fix round of 0.0.296, after the lead decided that a locale of another
# script is a candidate too, as a programmer who writes &H417 wants Windows' order): the share of pairs a locale orders
# otherwise than Windows, summed over three sets of the culture's items: its everyday letters, every letter of its
# scripts (KeepOf), and the digits and common punctuation ($commonKeep below). A locale of another script replaces the
# choice of its language and scripts only when it orders the everyday letters better by more than the margin and its
# whole picture is smaller. rm-CH: ja_JP orders 16 of the 2016 everyday pairs otherwise, is_IS 412, but ja_JP 354176 of
# the 643545 pairs of Latin letters (is_IS 70208) and 4518 of the 9730 pairs of digits and punctuation (is_IS 2805):
# is_IS stays. ba-RU takes tk_TM (0 against bg_BG's 152, whole picture 0.4230 against 0.4745).
# Every count leaves out the items the culture weighs only when all else is equal (FirstLevelIgnored, sixth fix round):
# U+02BC, the apostrophe, the hyphen, lone combining marks. Counted as single items they made gn-PY and moh-CA take
# uk_UA, which orders U+02BC alone before "a" as Windows does (all 50 and 40 pairs en_US orders otherwise were U+02BC
# against each other letter), but sorts it as a letter before "a" in texts, where Windows ignores it unless all else is
# equal: StrComp(ChrW$(&H2BC) & "a", "a", &H474) is 1 on Windows and was -1 by uk_UA on Mint. Without them they keep
# en_US (0), which sorts U+02BC as a letter after "z".
$OwnMarginPercent = 1
# Digits and common punctuation: the items of one unit from U+0020 to U+007E that are no letter, U+00A0 to U+00BF,
# U+00D7, U+00F7 and U+2010 to U+205E.
$commonKeep = New-Object bool[] $items.Length
for ($i = 0; $i -lt $items.Length; $i++) {
  if ($items[$i].Length -ne 1) { continue }
  $u = [int]$items[$i][0]
  $commonKeep[$i] = ((($u -ge 0x20) -and ($u -le 0x7E) -and (-not [char]::IsLetter($items[$i][0]))) -or (($u -ge 0xA0) -and ($u -le 0xBF)) -or ($u -eq 0xD7) -or ($u -eq 0xF7) -or (($u -ge 0x2010) -and ($u -le 0x205E)))
}
# The share of the pairs of the items Keep allows (in Windows' order) that Count is; 0 when there are fewer than two.
function ShareOf([long]$Count, $WindowsOrder, $Keep) {
  $k = [long]([StandIns]::KeptCount($WindowsOrder, $Keep))
  if ($k -lt 2) { return 0.0 }
  return ([double]$Count / ($k * ($k - 1) / 2))
}
$ranks = [int[][]]@($candidates | ForEach-Object { ,$glibcRank[$_] })
$report = New-Object System.Collections.Generic.List[string]
$ownReport = New-Object System.Collections.Generic.List[string]
$replacedReport = New-Object System.Collections.Generic.List[string]
$ignoredReport = New-Object System.Collections.Generic.List[string]
foreach ($name in $measured) {
  $windowsOrder = $orderOf[$name]
  $map = $mapOfSet[$setOfName[$name]]
  $keep = (KeepOf $name).Clone()
  $everyday = EverydayOf $name $windowsOrder
  # The items the culture weighs only when all else is equal are left out of every count (FirstLevelIgnored).
  $ignored = [StandIns]::FirstLevelIgnored($cultureOfName[$name], $items)
  $commonOwn = $commonKeep.Clone()
  $ignoredCount = 0
  for ($i = 0; $i -lt $items.Length; $i++) {
    if ($ignored[$i]) {
      if ($everyday[$i]) { $ignoredCount++ }
      $everyday[$i] = $false; $keep[$i] = $false; $commonOwn[$i] = $false
    }
  }
  if ($ignoredCount -gt 0) {
    $shown = @(0..($items.Length - 1) | Where-Object { $ignored[$_] -and ($lettersOfName[$name] -contains $items[$_]) } | ForEach-Object { [StandIns]::Show($items[$_]) })
    $ignoredReport.Add(('  {0,-22} {1} of the everyday items: {2}' -f $name, $ignoredCount, ($shown -join ' ')))
  }
  $best = $null
  $bestKey = $null
  $daily = @{}
  $bestOfStep = @{}
  $stepOf = @{}
  $script = @{}
  $dailyCounts = [StandIns]::PairDifferencesAll($windowsOrder, $ranks, $map, $everyday)
  $scriptCounts = [StandIns]::PairDifferencesAll($windowsOrder, $ranks, $map, $keep)
  $commonCounts = [StandIns]::PairDifferencesAll($windowsOrder, $ranks, $map, $commonOwn)
  $common = @{}
  for ($ci = 0; $ci -lt $candidates.Count; $ci++) {
    $c = $candidates[$ci]
    $daily[$c] = $dailyCounts[$ci]
    $script[$c] = $scriptCounts[$ci]
    $common[$c] = $commonCounts[$ci]
    # The step: 0, a locale of the same language; 1, of another language written in one of the culture's scripts (as
    # Windows says for the locale's own culture), whose Windows culture orders the culture's everyday letters exactly as
    # the culture does (co-FR and en-US); 2, of another language written in one of its scripts; 3, any other (also a
    # locale without a Windows culture, whose script Windows cannot say: it answers "Latn" for any name it does not
    # know).
    $shares = $false
    if ($scriptsOfCulture.ContainsKey($c)) {
      foreach ($s in $scriptsOfCulture[$c]) { if ($scriptsOfCulture[$name] -contains $s) { $shares = $true } }
    }
    $group = 3
    if ((LanguageOf $c) -eq (LanguageOf $name)) {
      $group = 0
    } elseif ($shares) {
      $group = 2
      if ([StandIns]::PairDifferences($windowsOrder, $orderOf[$c], $everyday) -eq 0) { $group = 1 }
    }
    # Among equal counts of everyday letters: in step 1, en_US.UTF-8 first (Windows orders the culture's letters as
    # English); then the fewest pairs of script letters; then 0, the same language and script; 1, the same language;
    # 2, en_US.UTF-8; 3, any other; then the one whose Windows culture has the lowest ID, then the first by name.
    # C.UTF-8 (by code point) is no candidate.
    $english = 1
    if (($group -eq 1) -and ($c -eq 'en_US.UTF-8')) { $english = 0 }
    $kind = 3
    if ((LanguageOf $c) -eq (LanguageOf $name)) {
      $kind = 1
      if ((ScriptOf $c) -eq (ScriptOf $name)) { $kind = 0 }
    } elseif ($c -eq 'en_US.UTF-8') {
      $kind = 2
    }
    $firstId = 2147483647
    if ($firstIdOfName.ContainsKey($c)) { $firstId = $firstIdOfName[$c] }
    # The best of each step.
    $stepOf[$c] = $group
    $key = @($daily[$c], $english, $script[$c], $kind, $firstId, $c)
    $better = (-not $bestOfStep.ContainsKey($group))
    if (-not $better) {
      $other = $bestOfStep[$group]
      for ($k = 0; $k -lt $key.Count; $k++) {
        if ($key[$k] -lt $other[$k]) { $better = $true; break }
        if ($key[$k] -gt $other[$k]) { break }
      }
    }
    if ($better) { $bestOfStep[$group] = $key }
  }
  $pairs = [long]([StandIns]::KeptCount($windowsOrder, $everyday))
  $pairs = ($pairs * ($pairs - 1) / 2)
  $margin = [Math]::Max(1, [Math]::Floor($pairs * $OwnMarginPercent / 100))
  # The step: the first of 0 to 2 whose best is within the margin of the best of 0 to 2 (fa-AF: fa_IR, of its
  # language, orders 99 of the 903 pairs of its everyday letters otherwise, ps_AF 40: ps_AF); 3 when no locale is of
  # its language or script. A culture with a locale of its own name chooses within its language (step 0).
  $step = 3
  $fewest = $null
  foreach ($g in 0..2) { if ($bestOfStep.ContainsKey($g) -and (($fewest -eq $null) -or ($bestOfStep[$g][0] -lt $fewest))) { $fewest = $bestOfStep[$g][0] } }
  if ($fewest -ne $null) {
    foreach ($g in 2..0) { if ($bestOfStep.ContainsKey($g) -and ($bestOfStep[$g][0] -le ($fewest + $margin))) { $step = $g } }
  }
  if ($glibcRank.ContainsKey($name)) { $step = 0 }
  $best = $bestOfStep[$step][5]
  # In step 1, en_US.UTF-8 first while it counts at most the margin more (la-VA, whose everyday letters ICU on Windows
  # lacks: ha_NG counted 3 of 125751 pairs of Latin basics fewer, all rare letters such as U+0253).
  if (($step -eq 1) -and ($daily.ContainsKey('en_US.UTF-8')) -and ($best -ne 'en_US.UTF-8')) {
    if ($stepOf['en_US.UTF-8'] -eq 1 -and ($daily['en_US.UTF-8'] -le ($daily[$best] + $margin))) { $best = 'en_US.UTF-8' }
  }
  # A locale of another script (step 3) instead, when it orders the everyday letters better by more than the margin and
  # its whole picture is smaller (above); not for a culture with a locale of its own name.
  $otherScript = ''
  if (($step -ne 3) -and (-not $glibcRank.ContainsKey($name)) -and $bestOfStep.ContainsKey(3)) {
    $x = $bestOfStep[3][5]
    $wholeX = (ShareOf $daily[$x] $windowsOrder $everyday) + (ShareOf $script[$x] $windowsOrder $keep) + (ShareOf $common[$x] $windowsOrder $commonOwn)
    $wholeBest = (ShareOf $daily[$best] $windowsOrder $everyday) + (ShareOf $script[$best] $windowsOrder $keep) + (ShareOf $common[$best] $windowsOrder $commonOwn)
    $commonKept = [long]([StandIns]::KeptCount($windowsOrder, $commonOwn))
    $otherScript = (' (best of another script: {0} {1}, script {2}, common {3} of {4}, whole picture {5:F4}; {6}: common {7}, whole picture {8:F4})' -f `
      $x, $daily[$x], $script[$x], $common[$x], ($commonKept * ($commonKept - 1) / 2), $wholeX, $best, $common[$best], $wholeBest)
    if (($daily[$x] + $margin -lt $daily[$best]) -and ($wholeX -lt $wholeBest)) { $best = $x; $otherScript = ' (another script, by the whole picture)' + $otherScript }
  }
  $next = @($daily.Keys | Where-Object { $_ -ne $best } | Sort-Object { $daily[$_] }, { $script[$_] }, { $_ } | Select-Object -First 3 | ForEach-Object { '{0} {1}' -f $_, $daily[$_] }) -join ', '
  if ($glibcRank.ContainsKey($name)) {
    # glibc has a locale of this name: kept when its count is within the margin of the best of its language.
    if (($best -eq $name) -or ($daily[$name] -le ($daily[$best] + $margin))) {
      $StandInCounts[$name] = $daily[$name]
      $note = ''
      if ($daily[$name] -gt $daily[$best]) { $note = (' (within the margin of {0}: {1} {2})' -f $margin, $best, $daily[$best]) }
      $ownReport.Add((ReportLine $name '' $daily[$name] $script[$name] $windowsOrder ([StandIns]::GlibcOrder($glibcRank[$name], $map)) $everyday $keep) + $note)
      continue
    }
    $GlibcStandIns[$name] = $best
    $StandInCounts[$name] = $daily[$best]
    $replacedReport.Add((ReportLine $name $best $daily[$best] $script[$best] $windowsOrder ([StandIns]::GlibcOrder($glibcRank[$best], $map)) $everyday $keep) + `
      (' (own: {0} {1}, script {2}; margin {3})' -f $name, $daily[$name], $script[$name], $margin))
    continue
  }
  $GlibcStandIns[$name] = $best
  $StandInCounts[$name] = $daily[$best]
  $report.Add((ReportLine $name $best $daily[$best] $script[$best] $windowsOrder ([StandIns]::GlibcOrder($glibcRank[$best], $map)) $everyday $keep) + (' (next: {0})' -f $next) + $otherScript)
}
Write-Host ("{0} Windows cultures against {1} glibc locales in {2:N0} s; {3} items, {4} neighbours in en-US's order; CLDR {5}." -f `
  $measured.Count, $candidates.Count, $clock.Elapsed.TotalSeconds, $items.Length, ($orderOf['en_US.UTF-8'].Units.Length - 1), [Exemplars]::CldrVersion())
Write-Host ('Columns: name, culture, its scripts, [stand-in,] pairs of its everyday letters (and where they come from) that ' + `
  'glibc orders otherwise than Windows, of how many pairs; pairs of its script letters so; neighbours of its everyday letters so; pairs over all items; the first differing neighbours.')
Write-Host 'Stand-ins:'
$report | ForEach-Object { Write-Host $_ }
Write-Host 'Cultures whose own glibc locale orders their everyday letters worse than another of their language, past the margin:'
$replacedReport | ForEach-Object { Write-Host $_ }
Write-Host 'Cultures that keep the glibc locale of their own name:'
$ownReport | ForEach-Object { Write-Host $_ }
Write-Host 'Everyday letters left out, as Windows weighs them only when all else is equal:'
$ignoredReport | ForEach-Object { Write-Host $_ }

$groups = [ordered]@{}
# For each glibc name, the first ID whose own culture has that name (en_US.UTF-8: &H409, not en-JM's &H2009), and the
# name of every ID.
$ownIds = @{}
$idNames = @{}
$unmapped = @()
foreach ($id in $valid) {
  $windows = [LocaleSweep]::Name($id)
  if ($windows -eq $null) { throw ("LCIDToLocaleName fails for valid ID &H{0:X}" -f $id) }
  if ((($id -band 0x3FF) -eq 0) -and ($windows -eq $user)) {
    $name = '*'
  } else {
    $culture = $windows -replace '_.*$', ''
    if (($culture -ne '') -and ($culture -notlike 'x-IV*')) {
      try { $culture = [Globalization.CultureInfo]::CreateSpecificCulture($culture).Name } catch { }
    }
    $name = GlibcName $culture
    if (-not (HasGlibcSource $name)) { $unmapped += ("{0} (ID &H{1:X}, culture {2})" -f $name, $id, $culture) }
    if (-not $ownIds.Contains($name) -and ((GlibcName ($windows -replace '_.*$', '') -Own) -eq $name) -and ($windows -notmatch '_')) { $ownIds[$name] = $id }
  }
  if (-not $groups.Contains($name)) { $groups[$name] = New-Object System.Collections.Generic.List[string] }
  $groups[$name].Add(('&H{0:X}&' -f $id))
  $idNames[$id] = $name
}
if ($unmapped.Count -gt 0) { throw ("glibc has no locale for these, and no stand-in was chosen:`r`n" + (($unmapped | Sort-Object -Unique) -join "`r`n")) }

# The width and kana fold (WidthFold above), as Case clauses: runs of units with one offset as a range, other
# units grouped by what they fold to.
$clauses = New-Object System.Collections.Generic.List[object]
$byValue = @{}
$codes = @($fold.Keys)
$i = 0
while ($i -lt $codes.Count) {
  $first = $codes[$i]
  $value = $fold[$first]
  $j = $i
  if ($value.Length -eq 1) {
    $offset = ([int][char]$value) - $first
    while ((($j + 1) -lt $codes.Count) -and ($codes[$j + 1] -eq ($codes[$j] + 1)) -and ($fold[$codes[$j + 1]].Length -eq 1) -and `
      ((([int][char]$fold[$codes[$j + 1]]) - $codes[$j + 1]) -eq $offset)) { $j++ }
  }
  if ($j -gt $i) {
    if ($offset -lt 0) { $statement = ('(Code - &H{0:X}&)' -f (-$offset)) } else { $statement = ('(Code + &H{0:X}&)' -f $offset) }
    $clauses.Add(@{ First = $first; Items = @(('&H{0:X}& To &H{1:X}&' -f $first, $codes[$j])); Statement = $statement })
  } else {
    if ($value.Length -eq 1) {
      $statement = ('&H{0:X}&' -f ([int][char]$value))
    } else {
      $statement = ('(&H{0:X}& + (&H{1:X}& * 65536))' -f ([int][char]$value[0]), ([int][char]$value[1]))
    }
    if (-not $byValue.ContainsKey($statement)) {
      $clause = @{ First = $first; Items = (New-Object System.Collections.Generic.List[string]); Statement = $statement }
      $byValue[$statement] = $clause
      $clauses.Add($clause)
    }
    $byValue[$statement].Items.Add(('&H{0:X}&' -f $first))
  }
  $i = $j + 1
}
$clauses = @($clauses | Sort-Object { $_.First })


# The letters of an expansion as VB text: ChrW$ of each unit.
function LettersText([string]$Letters) {
  return (($Letters.ToCharArray() | ForEach-Object { 'ChrW$(&H{0:X}&)' -f [int]$_ }) -join ' & ')
}
# Case clauses for a table of expansions (code -> letters, "" for none), grouped by their letters.
function ExpansionClauses($Table, [string]$After) {
  $byLetters = [ordered]@{}
  foreach ($u in $Table.Keys) {
    $l = $Table[$u]
    if (-not $byLetters.Contains($l)) { $byLetters[$l] = New-Object System.Collections.Generic.List[string] }
    $byLetters[$l].Add(('&H{0:X}&' -f $u))
  }
  $result = @()
  foreach ($l in $byLetters.Keys) {
    if ($l -eq '') { $statement = 'Exit Function' } else { $statement = 'LocaleExpansion = ' + (LettersText $l) + $After }
    $result += @{ Items = $byLetters[$l]; Statement = $statement }
  }
  return $result
}

$lines = New-Object System.Collections.Generic.List[string]

# Adds one Case clause: the items (continued with " _" to keep lines short) and its statement.
function AddCase($Items, [string]$Statement) {
  $line = '    Case '
  for ($i = 0; $i -lt $Items.Count; $i++) {
    $item = $Items[$i]
    if ($i -lt ($Items.Count - 1)) { $item += ',' }
    if (($line.Length + 1 + $item.Length + 2) -gt 116) {
      $lines.Add($line + ' _')
      $line = '      ' + $item
    } elseif ($i -eq 0) {
      $line += $item
    } else {
      $line += ' ' + $item
    }
  }
  $lines.Add($line)
  $lines.Add('      ' + $Statement)
}

$lines.Add('Attribute VB_Name = "LocaleNames"')
$lines.Add("'Windows' text comparison as data for UBE's Linux library: the Linux (glibc) locale name of each Windows locale")
$lines.Add("'ID (a compare value above 1 sorts by that ID's locale in glibc), and Windows' width and kana fold (StrComp")
$lines.Add("'treats full and half width, katakana and hiragana as equal) and expansions (it reads U+00DF as ""ss"", U+FB01 as")
$lines.Add("'""fi""). A Windows culture glibc has no locale for, or whose same-name locale glibc orders unlike Windows, has a")
$lines.Add("'stand-in: the glibc locale whose order of the culture's everyday letters, measured in glibc, differs least from")
$lines.Add("'the culture's order in Windows, one of its language first. Generated by")
$lines.Add("'tools/make-locale-names.ps1 from Windows' own answers and glibc's orders (tools/glibc-orders.sh): do not edit")
$lines.Add("'it by hand, run the script again.")
$lines.Add('Option Explicit')
$lines.Add('')
$lines.Add("'Returns the Linux (glibc) locale name for a Windows locale ID (LCID) as Windows reads it in a text comparison:")
$lines.Add("'"""" for an ID Windows does not accept (error 5), ""*"" for an ID that means the user's own locale (&H400")
$lines.Add("'LOCALE_USER_DEFAULT and the other IDs of language 0 Windows reads so), ""C.UTF-8"" for the invariant locale,")
$lines.Add("'otherwise the name of the ID's culture (a neutral ID's specific culture, a sort variant's own culture), or")
$lines.Add("'of its stand-in (the glibc locale whose order differs least from the culture's Windows order, one of its language")
$lines.Add("'first) where glibc has no locale for the culture or orders its letters unlike Windows (zh-TW: cmn_TW); it may")
$lines.Add("'not be installed (newlocale fails then).")
$lines.Add('Public Function LocaleLinuxName(ByVal Locale As Long) As String')
$lines.Add('  Select Case Locale')
foreach ($name in $groups.Keys) { AddCase $groups[$name] ('LocaleLinuxName = "' + $name + '"') }
$lines.Add('  End Select')
$lines.Add('End Function')
$lines.Add('')
$lines.Add("'Returns a UTF-16 unit (Code, 0 to 65535, not a surrogate, already in lower case as LCMapStringW's")
$lines.Add("'LCMAP_LOWERCASE gives it) folded as Windows' NORM_IGNOREWIDTH | NORM_IGNOREKANATYPE compares it for LCID &H409,")
$lines.Add("'measured from sort keys by tools/make-locale-names.ps1: full and half width forms, katakana and hiragana,")
$lines.Add("'superscripts and the like give one unit; a voiced kana gives two, its base and the mark U+3099 or U+309A, as")
$lines.Add("'the first plus the second times 65536. Code itself when nothing changes.")
$lines.Add('Public Function LocaleFoldUnit(ByVal Code As Long) As Long')
$lines.Add('  Select Case Code')
foreach ($clause in $clauses) { AddCase $clause.Items ('LocaleFoldUnit = ' + $clause.Statement) }
$lines.Add('    Case Else')
$lines.Add('      LocaleFoldUnit = Code')
$lines.Add('  End Select')
$lines.Add('End Function')
$lines.Add('')
$lines.Add("'Returns which set of expansions (LocaleExpansion) a Windows locale ID's text comparison uses: 0, the default (that")
$lines.Add("'of &H409), for most; another number for an ID whose expansions differ (Danish keeps U+00E6 a letter of its own).")
$lines.Add('Public Function LocaleExpansionSet(ByVal Locale As Long) As Long')
$lines.Add('  Select Case Locale')
foreach ($set in 1..([Math]::Max(1, $setOfDiff.Count))) {
  $ids = New-Object System.Collections.Generic.List[string]
  foreach ($id in $valid) { if ($idSets.ContainsKey($id) -and ($idSets[$id] -eq $set)) { $ids.Add(('&H{0:X}&' -f $id)) } }
  if ($ids.Count -gt 0) { AddCase $ids ('LocaleExpansionSet = ' + $set) }
}
$lines.Add('  End Select')
$lines.Add('End Function')
$lines.Add('')
$lines.Add("'Returns the set of expansions (LocaleExpansionSet) of a glibc locale name without its character set (""da_DK"",")
$lines.Add("'""sr_RS@latin""): the set of the first Windows locale ID whose own culture has that name; 0 for any other name.")
$lines.Add('Public Function LocaleNameExpansionSet(ByVal Name As String) As Long')
$lines.Add('  Select Case Name')
$names = [ordered]@{}
foreach ($n in ($ownIds.Keys | Sort-Object)) {
  $id = $ownIds[$n]
  if ($idSets.ContainsKey($id)) {
    $set = $idSets[$id]
    if (-not $names.Contains([string]$set)) { $names[[string]$set] = New-Object System.Collections.Generic.List[string] }
    $names[[string]$set].Add('"' + ($n -replace '\.UTF-8', '') + '"')
  }
}
foreach ($set in $names.Keys) { AddCase $names[$set] ('LocaleNameExpansionSet = ' + $set) }
$lines.Add('  End Select')
$lines.Add('End Function')
$lines.Add('')
$lines.Add("'Returns the letters Windows' text comparison (CompareStringW with NORM_IGNORECASE | NORM_IGNOREKANATYPE |")
$lines.Add("'NORM_IGNOREWIDTH) spells a UTF-16 unit (Code, 128 to 65535, not a surrogate) out as, in a set of expansions")
$lines.Add("'(LocaleExpansionSet): 2 to 4 units, in lower case and folded as LocaleFoldUnit folds them (U+00DF ""ss"", U+00E6")
$lines.Add("'""ae"" except in Danish, Norwegian and Icelandic, U+FB01 ""fi"", U+3384 ""ka""); """" for a unit Windows does not spell")
$lines.Add("'out. Measured by tools/make-locale-names.ps1: a unit whose sort key's primary weights are those of two units that")
$lines.Add("'CompareStringW of that locale calls equal to it.")
$lines.Add('Public Function LocaleExpansion(ByVal Code As Long, ByVal ExpansionSet As Long) As String')
if ($setOfDiff.Count -gt 0) {
  $lines.Add('  Select Case ExpansionSet')
  foreach ($key in $setOfDiff.Keys) {
    $lines.Add('    Case ' + $setOfDiff[$key])
    $table = New-Object 'System.Collections.Generic.SortedDictionary[int,string]'
    foreach ($entry in $key.Split(';')) {
      $p = $entry.IndexOf('=')
      $table[[int]$entry.Substring(0, $p)] = $entry.Substring($p + 1)
    }
    $lines.Add('      Select Case Code')
    $start = $lines.Count
    foreach ($clause in (ExpansionClauses $table "`r`n          Exit Function")) { AddCase $clause.Items $clause.Statement }
    # Indent the inner clauses by four more spaces.
    for ($k = $start; $k -lt $lines.Count; $k++) { $lines[$k] = '    ' + $lines[$k] }
    $lines.Add('      End Select')
  }
  $lines.Add('  End Select')
}
$lines.Add('  Select Case Code')
foreach ($clause in (ExpansionClauses $default '')) { AddCase $clause.Items $clause.Statement }
$lines.Add('  End Select')
$lines.Add('End Function')
$text = [string]::Join("`r`n", $lines) + "`r`n"
if ($Highest -lt 2147483647) { $out = Join-Path ([IO.Path]::GetTempPath()) 'LocaleNames.trial.bas' } else { $out = Join-Path (Get-Location) $out }
[IO.File]::WriteAllText($out, $text, (New-Object System.Text.ASCIIEncoding))
Write-Host ("{0}: {1} names, {2} fold entries in {3} clauses, {4} lines" -f $out, $groups.Count, $fold.Count, $clauses.Count, $lines.Count)
