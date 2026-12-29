"use strict";
(() => {
  const filter = document.querySelector("#topic-filter");
  const clear = document.querySelector("#clear-filter");
  const status = document.querySelector("#filter-status");
  const tree = document.querySelector("#topic-tree");
  const entries = [...tree.querySelectorAll("li[data-search]")];
  const branches = [...tree.querySelectorAll("details")];
  let snapshot = null;
  // "error 13" and "Run-time error '13'" lead to the table of error numbers.
  const queryText = () => filter.value.trim().toLowerCase().replace(/^(run-?time )?error '?\d+'?.*$/, "error numbers");
  function applyFilter() {
    const query = queryText();
    if (query && !snapshot) snapshot = { open: branches.map(branch => branch.open), scroll: window.scrollY };
    let count = 0;
    for (const entry of entries) {
      entry.hidden = !entry.dataset.search.includes(query);
      if (!entry.hidden) count++;
    }
    for (const branch of [...branches].reverse()) {
      const own = branch.closest("li.branch");
      const matches = (own.hasAttribute("data-search") && !own.hidden) || [...branch.querySelectorAll("li[data-search]")].some(entry => !entry.hidden);
      own.hidden = !matches;
      if (query && matches) branch.open = true;
    }
    if (!query && snapshot) {
      branches.forEach((branch, index) => { branch.open = snapshot.open[index]; });
      window.scrollTo(0, snapshot.scroll);
      snapshot = null;
    }
    clear.hidden = !query;
    status.textContent = query ? count ? `${count} matching ${count === 1 ? "topic" : "topics"}` : "No matching topics. Clear the filter to see all topics." : "";
  }
  filter.addEventListener("input", applyFilter);
  // Enter opens the word itself if there is one, else the first match.
  filter.addEventListener("keydown", event => {
    if (event.key === "Escape") { filter.value = ""; applyFilter(); return; }
    const query = queryText();
    if (event.key !== "Enter" || !query) return;
    const shown = entries.filter(entry => !entry.hidden);
    const names = entry => (entry.dataset.names || "").split("|");
    const best = shown.find(entry => names(entry).includes(query)) || shown.find(entry => names(entry).some(name => name.startsWith(query))) || shown[0];
    best?.querySelector("a[data-path]")?.click();
  });
  clear.addEventListener("click", () => { filter.value = ""; applyFilter(); filter.focus(); });
  function select(path) {
    for (const link of tree.querySelectorAll("a[data-path]")) {
      const current = link.dataset.path === path;
      if (current) {
        link.setAttribute("aria-current", "page");
        let ancestor = link.parentElement;
        while (ancestor && ancestor !== tree) {
          if (ancestor.tagName === "DETAILS") ancestor.open = true;
          ancestor = ancestor.parentElement;
        }
      } else link.removeAttribute("aria-current");
    }
  }
  window.addEventListener("message", event => {
    if (event.source === window.parent && event.data?.type === "ube-docs:selection" && typeof event.data.path === "string") select(event.data.path);
  });
  document.addEventListener("click", event => {
    const link = event.target.closest("a[data-path]");
    if (!link || window.parent === window || event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return;
    event.preventDefault();
    window.parent.postMessage({ type: "ube-docs:navigate", path: link.dataset.path }, "*");
  });
  applyFilter();
})();
