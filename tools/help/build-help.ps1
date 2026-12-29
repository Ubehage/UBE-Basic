# Puts the frame around the pages of help/, and makes the menu, the contents page, the A-Z index and the
# word links from help/contents.txt. The rules are in help/AUTHORING.md.
#   build-help.ps1                      everything
#   build-help.ps1 -Page reference/x*   only these pages (menu and index stay as they are)
#   build-help.ps1 -Check               writes nothing, only checks
param([string[]]$Page, [switch]$Check)
$ErrorActionPreference = 'Stop'
$help = (Resolve-Path (Join-Path $PSScriptRoot '..\..\help')).Path
$utf8 = New-Object Text.UTF8Encoding $false
$problems = New-Object Collections.Generic.List[string]
function Esc([string]$s) { $s.Replace('&','&amp;').Replace('<','&lt;').Replace('>','&gt;').Replace('"','&quot;') }
function ReadText([string]$p) { [IO.File]::ReadAllText($p, $utf8).Replace("`r`n", "`n") }
function WriteText([string]$p, [string]$t) {
  if ($Check) { return }
  $dir = Split-Path $p; if (!(Test-Path $dir)) { [void](New-Item -ItemType Directory -Force $dir) }
  if ((Test-Path $p) -and (ReadText $p) -ceq $t) { return }
  [IO.File]::WriteAllText($p, $t, $utf8)
}
$kinds = 'Guide','Overview','Statement','Function','Operator','Data type','Object','Method','Property','Event','Directive','Keyword','Constants','Control','Table','Tool'

# ---- contents.txt
$root = [pscustomobject]@{ Title=''; Path=''; Kind=''; Status=''; Aliases=@(); Summary=''; Children=(New-Object Collections.ArrayList); Parent=$null; Level=-1 }
$byPath = @{}; $pages = New-Object Collections.ArrayList; $last = $root; $n = 0
foreach ($line in (ReadText "$help\contents.txt").Split("`n")) {
  $n++
  if ($line.Trim() -eq '' -or $line.StartsWith('#')) { continue }
  $level = ($line.Length - $line.TrimStart(' ').Length) / 2
  $f = @($line.Split('|') | ForEach-Object { $_.Trim() })
  if ($f.Count -ne 1 -and $f.Count -ne 6) { $problems.Add("contents.txt($n): $($f.Count) fields"); continue }
  $node = [pscustomobject]@{ Title=$f[0]; Path=''; Kind=''; Status=''; Aliases=@(); Summary=''; Children=(New-Object Collections.ArrayList); Parent=$null; Level=$level }
  if ($f.Count -eq 6) {
    $node.Path=$f[1]; $node.Kind=$f[2]; $node.Status=$f[3]; $node.Summary=$f[5]
    $node.Aliases=@($f[4] -split ',\s+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($node.Path -cnotmatch '^[a-z0-9-]+(/[a-z0-9-]+)*\.html$') { $problems.Add("contents.txt($n): path $($node.Path)") }
    if ($kinds -cnotcontains $node.Kind) { $problems.Add("contents.txt($n): kind '$($node.Kind)'") }
    if ('ok','partial','planned' -cnotcontains $node.Status) { $problems.Add("contents.txt($n): status '$($node.Status)'") }
    if ($byPath.ContainsKey($node.Path)) { $problems.Add("contents.txt($n): $($node.Path) is there twice") }
    $byPath[$node.Path] = $node; [void]$pages.Add($node)
  }
  $p = $last; while ($p.Level -ge $level) { $p = $p.Parent }
  if ($level -ne $p.Level + 1) { $problems.Add("contents.txt($n): indented too far") }
  $node.Parent = $p; [void]$p.Children.Add($node); $last = $node
}
$made = 'about/contents.html','reference/index.html'
$known = @{}; foreach ($k in $byPath.Keys) { $known[$k] = 1 }; foreach ($k in $made) { $known[$k] = 1 }; $known['index.html'] = 1

function Up([string]$path) { '../' * ($path.Split('/').Count - 1) }
function RootPath([string]$from, [string]$href) {   # a relative link as a path from the root of the help
  if ($href.StartsWith('/')) { return $href.Substring(1) }
  $parts = New-Object Collections.Generic.List[string]
  $s = $from.Split('/'); for ($i = 0; $i -lt $s.Count - 1; $i++) { $parts.Add($s[$i]) }
  foreach ($x in $href.Split('/')) { if ($x -eq '..') { if ($parts.Count) { $parts.RemoveAt($parts.Count-1) } } elseif ($x -ne '.') { $parts.Add($x) } }
  $parts -join '/'
}
$language = 'Statement','Keyword','Data type','Operator','Directive'                              # purple, as in code
$library = 'Function','Object','Control','Constants','Method','Property','Event'                  # blue, as in code
function KindClass($node) { if ($language -contains $node.Kind) { 'language' } elseif ($library -contains $node.Kind) { 'library' } }
function StatusDot($node) {
  if ($node.Status -eq 'planned') { '<span class="dot planned" role="img" aria-label="Not yet implemented" title="Not yet implemented"></span>' }
  elseif ($node.Status -eq 'partial') { '<span class="dot partial" role="img" aria-label="Partly implemented" title="Partly implemented"></span>' }
}
function StatusBadge($node) {
  if ($node.Status -eq 'planned') { '<span class="badge planned">Not yet implemented</span>' }
  elseif ($node.Status -eq 'partial') { '<span class="badge partial">Partly implemented</span>' }
  elseif (KindClass $node) { '<span class="badge done">Implemented</span>' }
}
function FirstPage($node) { if ($node.Path) { return $node.Path }; foreach ($c in $node.Children) { $r = FirstPage $c; if ($r) { return $r } } }
function PagesUnder($node) { foreach ($c in $node.Children) { if ($c.Path) { $c }; if ($c.Children.Count) { PagesUnder $c } } }
# The pages below a page. With groups: one row per group, the summaries as tooltips. Without: two columns with summaries.
function CardList($node, [string]$up) {
  $sb = New-Object Text.StringBuilder
  $groups = @($node.Children | Where-Object { !$_.Path }); $loose = @($node.Children | Where-Object { $_.Path })
  if ($loose.Count) {
    [void]$sb.Append("<ul class=""topic-list"">`n")
    foreach ($c in $loose) { [void]$sb.Append("<li><a href=""$up$($c.Path)"">$(Esc $c.Title)</a>$(StatusDot $c)<small>$(Esc $c.Summary)</small></li>`n") }
    [void]$sb.Append("</ul>`n")
  }
  if ($groups.Count) {
    [void]$sb.Append("<dl class=""topic-rows"">`n")
    foreach ($g in $groups) {
      [void]$sb.Append("<div><dt>$(Esc $g.Title)</dt><dd><ul>`n")
      foreach ($c in @(PagesUnder $g)) { [void]$sb.Append("<li><a href=""$up$($c.Path)"" title=""$(Esc $c.Summary)"">$(Esc $c.Title)</a>$(StatusDot $c)</li>`n") }
      [void]$sb.Append("</ul></dd></div>`n")
    }
    [void]$sb.Append("</dl>`n")
  }
  $states = @($(if ($groups.Count) { PagesUnder $node } else { $loose }) | ForEach-Object { $_.Status })
  $legend = ''
  if ($states -contains 'partial') { $legend += '<i class="dot partial"></i><span>Partly implemented</span>' }
  if ($states -contains 'planned') { $legend += '<i class="dot planned"></i><span>Not yet implemented</span>' }
  if ($legend) { [void]$sb.Append("<p class=""legend"">$legend</p>`n") }
  $sb.ToString()
}
function Frame([string]$path, [string]$title, [string]$class, [string[]]$sections, [string]$main) {
  $up = Up $path
  $names = @{ overview='Overview'; details='Details'; example='Example' }
  $links = foreach ($s in 'overview','details','example') { if ($sections -contains $s) { "<a href=""#$s""$(if ($s -eq 'overview') { ' aria-current="location"' })>$($names[$s])</a>" } }
@"
<!doctype html>
<html lang="en" data-doc-path="$path" data-doc-root="$up">
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>$(Esc $title) - UBE help</title><link rel="stylesheet" href="${up}assets/css/help.css"><script src="${up}assets/js/words.js" defer></script><script src="${up}assets/js/article.js" defer></script></head>
<body><a class="skip-link" href="#content">Skip to content</a>
<nav class="page-nav" aria-label="Help navigation">$($links -join '')<a href="${up}about/contents.html" class="global">Contents</a><a href="${up}reference/index.html">Index</a><a href="${up}index.html#$path" target="_top" class="search-link">Search</a></nav>
<main id="content" class="$class">
$main
<footer class="article-footer">UBE help</footer>
</main></body></html>
"@.Replace("`r`n", "`n") + "`n"
}

# ---- the pages
$anchors = @{}; $links = New-Object Collections.ArrayList; $count = 0; $missing = 0; $have = 0
for ($i = 0; $i -lt $pages.Count; $i++) {
  $node = $pages[$i]; $path = $node.Path; $file = Join-Path $help $path.Replace('/','\')
  $wanted = !$Page -or @($Page | Where-Object { $path -like $_ }).Count
  $body = $null
  if (Test-Path $file) {
    $text = ReadText $file; $have++
    $m = [regex]::Match($text, '(?s)<!-- body -->\n?(.*?)\n?<!-- /body -->')
    if ($m.Success) { $body = $m.Groups[1].Value } else { if ($wanted) { $problems.Add("${path}: no <!-- body --> marks") }; continue }
  } elseif ($node.Children.Count) { $body = "<section id=""overview"">`n<!-- children --><!-- /children -->`n</section>" }
  else { $missing++; if ($wanted) { $problems.Add("${path}: missing") }; continue }
  $up = Up $path
  $body = [regex]::Replace($body, '(?s)<!-- children -->.*?<!-- /children -->', { "<!-- children -->`n" + (CardList $node $up) + '<!-- /children -->' })
  $body = [regex]::Replace($body, '(<a\b[^>]*?\bhref=")([^"#]*)(#[^"]*)?"', {
    param($m) $h = $m.Groups[2].Value; $a = $m.Groups[3].Value
    if ($h -match '^[a-z]+:') { return $m.Value }
    if ($h -eq '') { [void]$links.Add(@($path, $path, $a)); return $m.Value }
    $t = RootPath $path $h; [void]$links.Add(@($path, $t, $a)); $m.Groups[1].Value + $up + $t + $a + '"' })
  $ids = @([regex]::Matches($body, '\bid="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
  foreach ($g in ($ids | Group-Object | Where-Object Count -gt 1)) { $problems.Add("${path}: id $($g.Name) twice") }
  $anchors[$path] = $ids
  if (!$wanted) { continue }
  $count++
  if ($ids -notcontains 'overview') { $problems.Add("${path}: no section 'overview'") }
  foreach ($tag in 'section','pre','code','dl','table','ul','ol','aside','p','div') {
    $o = [regex]::Matches($body, "<$tag[\s>]").Count; $c = [regex]::Matches($body, "</$tag>").Count
    if ($o -ne $c) { $problems.Add("${path}: $o <$tag> but $c </$tag>") }
  }
  if ($body -match '<h1|<script|<style|\bsrc="(https?:)?//') { $problems.Add("${path}: h1, script, style or an outside file in the body") }
  $plain = [regex]::Replace($body, '(?s)<(pre|code)[^>]*>.*?</\1>', '')
  foreach ($m in [regex]::Matches($plain, '\[\[[^\n]{0,40}|\]\]|\*\*\w[^\n]{0,30}|``?\w[^\n]{0,30}|TODO|XXX')) { $problems.Add("${path}: raw markup '$($m.Value)'") }
  if ($node.Status -eq 'planned' -and $body -notmatch 'callout planned') { $problems.Add("${path}: planned, but the note is missing") }
  if ($node.Status -ne 'planned' -and $body -match 'callout planned') { $problems.Add("${path}: has the planned note, but its status is $($node.Status)") }
  foreach ($m in [regex]::Matches($body, '(?s)<pre[^>]*><code>(.*?)</code></pre>')) {
    foreach ($l in [Net.WebUtility]::HtmlDecode($m.Groups[1].Value).Split("`n")) { if ($l.Length -gt 90) { $problems.Add("${path}: code line of $($l.Length) characters"); break } } }
  $crumbs = @(); $a = $node.Parent; while ($a.Parent) { $crumbs = ,$(if ($a.Path) { "<a href=""$up$($a.Path)"">$(Esc $a.Title)</a>" } else { Esc $a.Title }) + $crumbs; $a = $a.Parent }
  $crumbs = ,"<a href=""${up}about/contents.html"">Contents</a>" + $crumbs
  $prev = if ($i) { $pages[$i-1] }; $next = if ($i -lt $pages.Count-1) { $pages[$i+1] }
  $main = "<p class=""breadcrumbs"">$($crumbs -join ' / ')</p>`n<header class=""page-head""><h1>$(Esc $node.Title)</h1><div class=""metadata""><span class=""badge $(KindClass $node)"">$(Esc $node.Kind)</span>$(StatusBadge $node)</div></header>`n<p class=""lede"">$(Esc $node.Summary)</p>`n<!-- body -->`n$body`n<!-- /body -->`n<nav class=""article-nav"" aria-label=""Previous and next page"">"
  if ($prev) { $main += "<a href=""$up$($prev.Path)"">&larr; $(Esc $prev.Title)</a>" }
  if ($next) { $main += "<a class=""next"" href=""$up$($next.Path)"">$(Esc $next.Title) &rarr;</a>" }
  $main += '</nav>'
  WriteText $file (Frame $path $node.Title 'article' $ids $main)
}
foreach ($l in $links) {
  if ($Page -and !@($Page | Where-Object { $l[0] -like $_ }).Count) { continue }
  if (!$known.ContainsKey($l[1])) { $problems.Add("$($l[0]): link to $($l[1]), which is not in contents.txt") }
  elseif ($l[2].Length -gt 1 -and $anchors.ContainsKey($l[1]) -and $anchors[$l[1]] -cnotcontains $l[2].Substring(1)) { $problems.Add("$($l[0]): no $($l[2]) in $($l[1])") }
}

if (!$Page) {
  # ---- the menu
  $sb = New-Object Text.StringBuilder
  function Menu($node, [string]$group) {
    foreach ($c in $node.Children) {
      $search = Esc (("$($c.Title) $($c.Aliases -join ' ') $group").ToLowerInvariant())
      $names = Esc ((@($c.Title -replace ' (function|statement|operator|object|data type)$','') + $c.Aliases -join '|').ToLowerInvariant())
      $marker = '<span class="tree-marker" aria-hidden="true">&rsaquo;</span>'
      $cls = if ($c.Status -eq 'planned') { ' class="planned"' }
      $link = if ($c.Path) { "<a$cls href=""../$($c.Path)"" data-path=""$($c.Path)"" target=""article"">" }
      if ($c.Children.Count) {
        $label = if ($c.Path) { "$link$(Esc $c.Title)</a>" } else { "<span>$(Esc $c.Title)</span>" }
        $extra = if ($c.Path) { " data-search=""$search"" data-names=""$names""" }
        [void]$sb.Append("<li class=""branch""$extra><details><summary>$marker$label</summary><ul class=""group-list"">`n")
        Menu $c "$group $($c.Title)"
        [void]$sb.Append("</ul></details></li>`n")
      } else { [void]$sb.Append("<li data-search=""$search"" data-names=""$names"">$link<span class=""tree-marker"" aria-hidden=""true""></span><span>$(Esc $c.Title)</span></a></li>`n") }
    }
  }
  Menu $root ''
  WriteText "$help\navigation\index.html" ((@"
<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Topics - UBE help</title><link rel="stylesheet" href="../assets/css/help.css"><script src="../assets/js/help-navigation.js" defer></script></head>
<body class="search-page"><main><div class="search-header"><label for="topic-filter">Find a word or topic</label><div class="search-field"><input id="topic-filter" type="search" placeholder="For example: Mid$" autocomplete="off" spellcheck="false" aria-controls="topic-tree"><button id="clear-filter" type="button" aria-label="Clear" hidden>&times;</button></div><p id="filter-status" class="count" role="status" aria-live="polite"></p><div class="home-links"><a href="../about/contents.html" data-path="about/contents.html" target="article">Contents</a><a href="../reference/index.html" data-path="reference/index.html" target="article">Index</a></div></div>
<noscript><p>Open a group to browse. Searching needs JavaScript.</p></noscript>
<nav id="topic-tree" class="tree" aria-label="Topics"><ul class="group-list">
"@).Replace("`r`n","`n") + "`n$sb</ul></nav></main></body></html>`n")

  # ---- the contents page
  $columns = @(
    @('Getting started', 'learn/index.html', 'examples/index.html', 'migrate/index.html', 'about/index.html'),
    @('Language and library', 'language/index.html', 'library/index.html', 'objects/index.html', 'threads/index.html', 'tables/index.html'),
    @('Programs and systems', 'forms/index.html', 'compiler/index.html', 'platforms/index.html', 'system/index.html'))
  $quick = 'learn/install.html','learn/first-program.html','compiler/command-line.html','tables/error-numbers.html','about/status.html','about/glossary.html'
  foreach ($t in $root.Children) { if (!@($columns | Where-Object { $_ -contains $t.Path }).Count) { $problems.Add("front page: '$($t.Title)' is in no column") } }
  $c = "<header class=""page-head""><h1>UBE help</h1></header>`n<p class=""lede"">Choose a subject, or type a word in the search box.</p>`n<section id=""overview"">`n<div class=""home"">`n"
  foreach ($col in $columns) {
    $c += "<div><h2>$($col[0])</h2><ul>`n"
    foreach ($p in $col[1..($col.Count-1)]) { $t = $byPath[$p]; if (!$t) { $problems.Add("front page: no $p"); continue }
      $c += "<li><a href=""../$p""><strong>$(Esc $t.Title)</strong>$(Esc $t.Summary)</a></li>`n" }
    $c += "</ul></div>`n"
  }
  $c += "</div>`n<p class=""related quick-links""><strong>Often used</strong>"
  foreach ($p in $quick) { $t = $byPath[$p]; if (!$t) { $problems.Add("front page: no $p"); continue }; $c += "<a href=""../$p"">$(Esc $t.Title)</a>" }
  WriteText "$help\about\contents.html" (Frame 'about/contents.html' 'Contents' 'article' @('overview') "$c</p>`n</section>")

  # ---- the A-Z index
  $entries = New-Object Collections.ArrayList; $seen = @{}
  foreach ($p in $pages) { foreach ($w in @($p.Title) + $p.Aliases) {
    $key = "$($w.ToLowerInvariant())|$($p.Path)"; if ($seen[$key]) { continue }; $seen[$key] = 1
    $sort = ($w -replace '^[^A-Za-z0-9]+','').ToLowerInvariant()
    $letter = if ($sort -match '^[a-z]') { $sort.Substring(0,1).ToUpperInvariant() } else { 'Symbols' }
    if (!$sort) { $sort = $w }
    [void]$entries.Add([pscustomobject]@{ Word=$w; Sort=$sort; Letter=$letter; Node=$p }) } }
  $letters = @('Symbols') + (65..90 | ForEach-Object { [string][char]$_ })
  $x = "<p class=""breadcrumbs""><a href=""../about/contents.html"">Contents</a> / Index</p>`n<header class=""page-head""><h1>Index A-Z</h1></header>`n<p class=""lede"">Every word and topic. Choose a letter here or press it on the keyboard.</p>`n<section id=""overview"">`n<nav class=""letter-list"" aria-label=""Letters"">" + (($letters | ForEach-Object { "<a href=""#letter-$($_.ToLowerInvariant())"">$_</a>" }) -join '') + "</nav>`n" + "<p class=""legend""><span class=""language"">Language</span> &middot; <span class=""library"">Library, forms and controls</span> &middot; Guides and tables <i class=""dot partial"" style=""margin-left:14px""></i>Partly implemented <i class=""dot planned"" style=""margin-left:14px""></i>Not yet implemented</p>`n" + "</section>`n"
  $groups = @{}; foreach ($g in ($entries | Group-Object Letter)) { $groups[$g.Name] = $g.Group }
  foreach ($l in $letters) {
    $x += "<section id=""letter-$($l.ToLowerInvariant())""><h2>$l</h2><ul class=""word-list"">`n"
    foreach ($e in @($groups[$l] | Where-Object { $_ } | Sort-Object Sort, Word)) {
      $note = if ($e.Word -ne $e.Node.Title) { "$($e.Node.Title)" } else { $e.Node.Kind }
      $k = KindClass $e.Node; $cls = if ($k) { " class=""$k""" }
      $x += "<li><a$cls href=""../$($e.Node.Path)"" title=""$(Esc $e.Node.Summary)"">$(Esc $e.Word)</a><span class=""word-kind"">$(Esc $note)</span>$(StatusDot $e.Node)</li>`n" }
    $x += "</ul></section>`n" }
  WriteText "$help\reference\index.html" (Frame 'reference/index.html' 'Index' 'article' @('overview') $x)

  # ---- the words in code that are links
  $order = 'Statement','Keyword','Data type','Operator','Directive','Function','Object','Control','Constants'
  $words = New-Object Collections.Hashtable ([StringComparer]::Ordinal)
  foreach ($k in $order) { foreach ($p in $pages) { if ($p.Kind -ne $k) { continue }
    $title = $p.Title -replace ' (function|statement|operator|object|data type|keyword|control)$',''
    $own = if ($k -eq 'Object' -or $k -eq 'Control') { @() } else { $p.Aliases }   # members are no words of their own
    foreach ($w in @($title -split ' and |, ') + $own) { if ($w -cmatch '^#?[A-Z][A-Za-z0-9_]*\$?( [A-Z][a-z]+)?$') {
      $key = $w.TrimEnd('$'); $kw = [int]('Statement','Keyword','Data type','Operator','Directive' -contains $k)
      $use = if ($k -eq 'Data type') { 'T' } elseif ($kw) { 'S' } else { 'F' }
      if (!$words.ContainsKey($key)) { $words[$key] = New-Object Collections.ArrayList }
      if (!@($words[$key] | Where-Object { $_[1] -eq $use }).Count) { [void]$words[$key].Add(@($p.Path, $use)) } } } } }
  # S: a statement or keyword, T: a data type, F: a function, object or constant. article.js chooses by the word's place
  $js = ($words.Keys | Sort-Object | ForEach-Object { """$_"":[$(@($words[$_] | ForEach-Object { '["' + $_[0] + '","' + $_[1] + '"]' }) -join ',')]" }) -join ",`n"
  WriteText "$help\assets\js\words.js" "window.UBE_WORDS = {`n$js`n};`n"
  WriteText "$help\assets\js\pages.js" ("window.UBE_PAGES = [`n" + ((@($made) + @($pages | ForEach-Object { $_.Path }) | ForEach-Object { """$_""" }) -join ",`n") + "`n];`n")
  foreach ($f in Get-ChildItem $help -Recurse -Filter *.html) {
    $r = $f.FullName.Substring($help.Length + 1).Replace('\','/')
    if (!$known.ContainsKey($r) -and $r -ne 'navigation/index.html' -and $r -ne 'about/not-found.html') { $problems.Add("${r}: not in contents.txt") } }
}
$problems | ForEach-Object { $_ }
"$count pages done; $($pages.Count) in contents.txt, $missing missing; $($problems.Count) problems"
if ($problems.Count) { exit 1 }
