var bad = 0, count = 0, part = WScript.Arguments.length ? WScript.Arguments(0) : "UbeParts";
function check(what, got, wanted) { count++; if (String(got) != String(wanted)) { bad++; WScript.Echo("WRONG " + what + ": got <" + got + ">, wanted <" + wanted + ">"); } }
var g = new ActiveXObject(part + ".Gauge");
g.Label = "Oil"; check("Label", g.Label, "Oil");
g.Value = 12; check("Value", g.Value, 12);
check("Sum", g.Sum(1, 2.5, 3), 6.5);
check("Greet", g.Greet("Ube", 2), "Hello Ube.Hello Ube.");
check("Twin", g.Twin().Value, 24);
check("Item", (g.Item(3) = 1.5, g.Item(3)), 1.5);
try { g.Fail(5); check("Fail", "none", ""); } catch (e) { check("Fail", (e.number & 0xFFFF) + " " + e.description, "5 Failed with 5"); }
var s = new ActiveXObject(part + ".Shelf");
s.Add(5); s.Add("six", "k"); s.Add(g);
var t = "";
for (var i = new Enumerator(s); !i.atEnd(); i.moveNext()) t += (typeof i.item() == "object" ? i.item().Label : i.item()) + ",";
check("Enumerator", t, "5,six,Oil,");
WScript.Echo("JScript: " + count + " checks, " + bad + " wrong");
