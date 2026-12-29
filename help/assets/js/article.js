"use strict";
(() => {
  const root = document.documentElement;
  const path = root.dataset.docPath;
  const docRoot = new URL(root.dataset.docRoot || "./", window.location.href);
  const framed = window.parent !== window;
  const nav = document.querySelector(".page-nav");
  const sectionLinks = [...document.querySelectorAll('.page-nav a[href^="#"]')];
  function updateHeight() {
    if (nav) root.style.setProperty("--page-nav-height", nav.getBoundingClientRect().height + "px");
  }
  updateHeight();
  if (nav && typeof ResizeObserver !== "undefined") new ResizeObserver(updateHeight).observe(nav);
  else window.addEventListener("resize", updateHeight);
  function announce() {
    if (framed && path) window.parent.postMessage({ type: "ube-docs:page", path: path + window.location.hash }, "*");
  }
  function markSection() {
    let selected = "#overview";
    const top = (nav?.getBoundingClientRect().height || 0) + 30;
    for (const link of sectionLinks) {
      const target = document.getElementById(link.hash.slice(1));
      if (target && target.getBoundingClientRect().top <= top) selected = link.hash;
    }
    // A final section can be too short to reach the sticky navigation offset.
    // At the bottom of a scrolled page, it is still the current section.
    if (window.scrollY > 0 && Math.ceil(window.scrollY + window.innerHeight) >= root.scrollHeight - 2 && sectionLinks.length) {
      selected = sectionLinks[sectionLinks.length - 1].hash;
    }
    for (const link of sectionLinks) {
      if (link.hash === selected) link.setAttribute("aria-current", "location");
      else link.removeAttribute("aria-current");
    }
  }
  let pending = false;
  window.addEventListener("scroll", () => {
    if (pending) return;
    pending = true;
    window.requestAnimationFrame(() => { pending = false; markSection(); });
  }, { passive: true });
  window.addEventListener("hashchange", () => { announce(); markSection(); });
  window.addEventListener("message", event => {
    if (!framed || event.source !== window.parent || event.data?.type !== "ube-docs:load") return;
    const route = event.data.path;
    if (typeof route !== "string" || !/^[a-z0-9/-]+\.html(?:#[A-Za-z][\w:.-]*)?$/.test(route) || route.includes("..")) return;
    const destination = new URL(route, docRoot);
    if (destination.href !== window.location.href) window.location.replace(destination.href);
    else if (destination.hash && path !== "reference/index.html") document.getElementById(destination.hash.slice(1))?.scrollIntoView();
    else window.scrollTo(0, 0);
  });
  document.addEventListener("click", event => {
    const link = event.target.closest("a[href]");
    if (!link || !framed || event.defaultPrevented || event.button !== 0 || event.ctrlKey || event.metaKey || event.altKey || event.shiftKey || link.hasAttribute("download") || link.target === "_blank" || link.target === "_top") return;
    const url = new URL(link.href, window.location.href);
    if (!url.href.startsWith(docRoot.href) || !url.pathname.endsWith(".html")) return;
    if (url.pathname === window.location.pathname) return;
    event.preventDefault();
    window.parent.postMessage({ type: "ube-docs:navigate", path: url.href.slice(docRoot.href.length) }, "*");
  });
  // Colors in code. A word of the language leads to its page, as F1 did in QuickBASIC.
  const words = window.UBE_WORDS || {};
  const token = /("(?:[^"\n]|"")*"?)|('[^\n]*|\bRem\b[^\n]*)|(#?[A-Za-z_][A-Za-z0-9_]*)([$%&!@#^]?)|(\d[\w.]*)/g;
  // A word may have several pages: Date is a type after As, a statement first on a line, else a function.
  function pageOf(word, before) {
    const pages = Object.hasOwn(words, word) ? words[word] : null;
    if (!pages) return null;
    const use = /\b(As|New)\s+$/.test(before) ? "T" : /(^|\n|:|\b(Then|Else))[ \t]*$/.test(before) ? "S" : "F";
    return pages.find(entry => entry[0] === path) || pages.find(entry => entry[1] === use) || pages[0];
  }
  function colorCode(code) {
    const text = code.textContent;
    const result = document.createDocumentFragment();
    let last = 0;
    token.lastIndex = 0;
    for (let match; (match = token.exec(text));) {
      let [all, string, comment, word] = match;
      if (!all) { token.lastIndex++; continue; }
      // Two words that belong together: End Sub, On Error, Property Get.
      const second = word && /^ +([A-Z][a-z]+)\b/.exec(text.slice(match.index + all.length));
      if (second && Object.hasOwn(words, word + " " + second[1])) {
        word += " " + second[1]; all += second[0];
        token.lastIndex = match.index + all.length;
      }
      let part = null;
      if (string || comment) {
        part = document.createElement("span");
        part.className = string ? "code-string" : "code-comment";
      } else if (word) {
        const known = pageOf(word, text.slice(Math.max(0, match.index - 80), match.index));
        if (!known || text[match.index - 1] === "." || text.startsWith(":=", match.index + all.length)) continue;
        const own = known[0] === path;
        part = document.createElement(own ? "span" : "a");
        if (!own) part.href = new URL(known[0], docRoot).href;
        part.className = (known[1] !== "F" ? "code-keyword" : "code-name") + (own ? " code-own" : "");
      } else continue;
      part.textContent = all;
      result.append(text.slice(last, match.index), part);
      last = match.index + all.length;
    }
    result.append(text.slice(last));
    code.replaceChildren(result);
  }
  for (const code of document.querySelectorAll("pre:not(.output):not(.plain) > code")) colorCode(code);
  // The index shows one letter at a time, chosen by a click or a key. Without scripts it shows them all.
  if (path === "reference/index.html") {
    const letters = document.querySelector(".letter-list");
    const all = document.createElement("a");
    all.href = "#letter-all"; all.textContent = "All";
    letters.append(all);
    const showLetter = () => {
      const wanted = window.location.hash;
      const chosen = [...letters.children].find(link => link.hash === wanted) || [...letters.children].find(link => link.hash === "#letter-a");
      for (const link of letters.children) {
        if (link === chosen) link.setAttribute("aria-current", "true");
        else link.removeAttribute("aria-current");
      }
      for (const section of document.querySelectorAll('section[id^="letter-"]')) section.hidden = chosen !== all && "#" + section.id !== chosen.hash;
      window.scrollTo(0, 0);
    };
    showLetter();
    window.addEventListener("hashchange", showLetter);
    window.addEventListener("load", () => window.scrollTo(0, 0));
    document.addEventListener("keydown", event => {
      if (event.ctrlKey || event.metaKey || event.altKey || !/^[a-z]$/i.test(event.key)) return;
      window.location.hash = "letter-" + event.key.toLowerCase();
    });
  }
  for (const code of document.querySelectorAll("pre:not(.syntax):not(.output) > code")) {
    const pre = code.parentElement;
    const wrapper = document.createElement("div");
    wrapper.className = "code-block";
    pre.before(wrapper); wrapper.append(pre);
    const button = document.createElement("button");
    button.type = "button"; button.className = "copy-code";
    button.textContent = "Copy"; button.setAttribute("aria-label", "Copy code");
    button.setAttribute("aria-live", "polite"); wrapper.prepend(button);
    button.addEventListener("click", async () => {
      try {
        await navigator.clipboard.writeText(code.textContent);
        button.textContent = "Copied";
      } catch {
        const selection = window.getSelection();
        if (selection) {
          const range = document.createRange(); range.selectNodeContents(code);
          selection.removeAllRanges(); selection.addRange(range);
        }
        button.textContent = "Selected — press Ctrl+C";
      }
    });
  }
  markSection();
  // Wait until the shell's initial-load handler can send a bookmarked route.
  window.addEventListener("load", announce, { once: true });
})();
