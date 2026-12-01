"use strict";

// All file text is placed with textContent and <mark> elements built here.
// Nothing from a user's files ever goes through innerHTML.

const HIT_OPEN = "\u0002";
const HIT_CLOSE = "\u0003";
const $ = (id) => document.getElementById(id);

const state = {
  overview: null,
  tree: [],
  scope: null,          // {id, name, path: [subfolder names]} or null for everything
  expanded: new Set(),  // open branches in the class and folder picker
  results: [],
  words: [],
  selected: -1,
  query: "",
  searchSeq: 0,
  view: "search", // "search" | "library"
  polling: null,
  previewCache: new Map(),
};

let api = null;

function el(tag, props = {}, ...children) {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k === "class") node.className = v;
    else if (k === "text") node.textContent = v;
    else if (k.startsWith("on")) node.addEventListener(k.slice(2), v);
    else if (v !== false && v != null) node.setAttribute(k, v === true ? "" : v);
  }
  for (const c of children.flat()) {
    if (c == null || c === false) continue;
    node.append(c instanceof Node ? c : document.createTextNode(String(c)));
  }
  return node;
}

function icon(name) {
  const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("class", "icon");
  const use = document.createElementNS("http://www.w3.org/2000/svg", "use");
  use.setAttribute("href", "#i-" + name);
  svg.append(use);
  return svg;
}

function plural(n, one, many) {
  return `${n.toLocaleString()} ${n === 1 ? one : many}`;
}

let toastTimer = null;
function toast(text, ms = 5000) {
  const t = $("toast");
  t.textContent = text;
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.hidden = true), ms);
}

// ---- highlighting

// The search snippet from the index: split on the hit markers.
function snippetNodes(snippet) {
  const out = [];
  let rest = snippet;
  while (rest.length) {
    const a = rest.indexOf(HIT_OPEN);
    if (a < 0) { out.push(document.createTextNode(rest)); break; }
    if (a > 0) out.push(document.createTextNode(rest.slice(0, a)));
    const b = rest.indexOf(HIT_CLOSE, a);
    const end = b < 0 ? rest.length : b;
    out.push(el("mark", { text: rest.slice(a + 1, end) }));
    rest = b < 0 ? "" : rest.slice(b + 1);
  }
  return out;
}

function escapeRegex(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

// Highlight the searched words (and longer words that start with them) in plain text.
function highlightNodes(text, words) {
  if (!words.length || !text) return [document.createTextNode(text || "")];
  const parts = words
    .map((w) => w.split(/\s+/).map(escapeRegex).join("\\W+"))
    .sort((a, b) => b.length - a.length);
  const re = new RegExp(`(?<![\\p{L}\\p{N}])(?:${parts.join("|")})[\\p{L}\\p{N}]*`, "giu");
  const out = [];
  let last = 0;
  for (const m of text.matchAll(re)) {
    if (m.index > last) out.push(document.createTextNode(text.slice(last, m.index)));
    out.push(el("mark", { text: m[0] }));
    last = m.index + m[0].length;
  }
  if (last < text.length) out.push(document.createTextNode(text.slice(last)));
  return out;
}

// ---- views

function show(id) {
  for (const s of ["welcome", "ready", "results", "library", "help"]) $(s).hidden = s !== id;
}

function render() {
  const ov = state.overview;
  if (!ov) return;
  if (state.view === "library") { renderLibrary(); show("library"); return; }
  if (state.view === "help") { renderHelp(); show("help"); return; }
  if (!ov.folders.length) { show("welcome"); return; }
  if (!state.query.trim()) {
    const s = ov.stats;
    $("readyTitle").textContent = s.parts
      ? `Search ${plural(s.parts, "slide and page", "slides and pages")}`
      : "Getting your files ready";
    $("readyText").textContent = s.parts
      ? `From ${plural(s.files, "file", "files")} in ${plural(s.folders, "folder", "folders")}. Type a topic in the box above.`
      : "Study Buddy is reading your files. You can start searching in a moment.";
    show("ready");
    return;
  }
  show("results");
}

// ---- class and subfolder picker

const SEP = " › ";
const KIND_NAME = { slides: "PowerPoint", pdf: "PDF", word: "Word", text: "Notes" };
const nodeKey = (id, path) => [id, ...path].join("\u0001");

function scopeLabel(s, full = false) {
  if (!s) return "All classes and folders";
  const names = [s.name, ...s.path];
  // The button is narrow, so show the end of a deep path; the tooltip has all of it.
  return full || names.length <= 2 ? names.join(SEP) : "…" + SEP + names.slice(-2).join(SEP);
}

// Called whenever the library changes: reload the tree and keep the current
// choice if that folder still exists.
async function renderFolderFilter() {
  state.tree = await api.folder_tree();
  const s = state.scope;
  if (s) {
    const f = state.tree.find((t) => t.id === s.id);
    const ok = f && (!s.path.length || f.dirs.some((d) => nodeKey(0, d.path) === nodeKey(0, s.path)));
    state.scope = ok ? { ...s, name: f.name } : null;
  }
  $("scopeLabel").textContent = scopeLabel(state.scope);
  $("scopeBtn").title = scopeLabel(state.scope, true);
  if (!$("scopeMenu").hidden) buildScopeMenu();
}

function pickScope(scope) {
  state.scope = scope;
  $("scopeLabel").textContent = scopeLabel(scope);
  $("scopeBtn").title = scopeLabel(scope, true);
  closeScopeMenu(true);
  if (state.query.trim()) runSearch();
}

function buildScopeMenu() {
  const menu = $("scopeMenu");
  menu.replaceChildren();
  const current = state.scope ? nodeKey(state.scope.id, state.scope.path) : "";
  const item = (depth, label, count, key, onPick, kids) => {
    const open = state.expanded.has(key);
    const li = el("li", { role: "treeitem", "aria-expanded": kids ? String(open) : null });
    const row = el("div", { class: "scope-row" },
      kids
        ? el("button", {
            class: "scope-toggle", type: "button", "aria-label": `${open ? "Hide" : "Show"} folders in ${label}`,
            onclick: (e) => { e.stopPropagation(); open ? state.expanded.delete(key) : state.expanded.add(key); buildScopeMenu(); },
          }, svgIcon(open ? "i-down" : "i-right"))
        : el("span", { class: "scope-toggle-space" }),
      el("button", {
        class: "scope-pick", type: "button", "aria-current": key === current ? "true" : null, onclick: onPick,
      }, el("span", { class: "scope-name", text: label }),
        count != null ? el("span", { class: "scope-count", text: plural(count, "file", "files") }) : null));
    row.style.paddingLeft = `${depth * 18 + 4}px`; // CSSOM, which the page's CSP allows
    li.append(row);
    if (kids && open) li.append(kids);
    return li;
  };
  const root = el("ul", { role: "tree", "aria-label": "Search in" });
  root.append(item(0, "All classes and folders", null, "", () => pickScope(null), null));
  for (const f of state.tree) {
    // Turn the flat list of subfolder paths into nested lists.
    const lists = new Map();
    const childList = (path) => {
      const k = nodeKey(f.id, path);
      if (!lists.has(k)) lists.set(k, el("ul", { role: "group" }));
      return lists.get(k);
    };
    const hasKids = new Set(f.dirs.filter((d) => d.path.length > 1).map((d) => nodeKey(f.id, d.path.slice(0, -1))));
    const total = state.overview?.folders.find((o) => o.id === f.id)?.files ?? null;
    for (const d of f.dirs) {
      const key = nodeKey(f.id, d.path);
      const name = d.path[d.path.length - 1];
      childList(d.path.slice(0, -1)).append(item(d.path.length, name, d.files, key,
        () => pickScope({ id: f.id, name: f.name, path: d.path }),
        hasKids.has(key) ? childList(d.path) : null));
    }
    const top = f.dirs.length ? childList([]) : null;
    root.append(item(0, f.name, total, nodeKey(f.id, []), () => pickScope({ id: f.id, name: f.name, path: [] }), top));
  }
  menu.append(root);
}

function svgIcon(id) {
  const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("class", "icon");
  const use = document.createElementNS("http://www.w3.org/2000/svg", "use");
  use.setAttribute("href", `#${id}`);
  svg.append(use);
  return svg;
}

function openScopeMenu() {
  // Open the branch that holds the current choice, so it's visible.
  if (state.scope) {
    for (let i = 0; i <= state.scope.path.length; i++) state.expanded.add(nodeKey(state.scope.id, state.scope.path.slice(0, i)));
  }
  buildScopeMenu();
  $("scopeMenu").hidden = false;
  $("scopeBtn").setAttribute("aria-expanded", "true");
  ($("scopeMenu").querySelector('[aria-current="true"]') || $("scopeMenu").querySelector(".scope-pick"))?.focus();
}

function closeScopeMenu(focusButton) {
  if ($("scopeMenu").hidden) return;
  $("scopeMenu").hidden = true;
  $("scopeBtn").setAttribute("aria-expanded", "false");
  if (focusButton) $("scopeBtn").focus();
}

// ---- searching

let searchTimer = null;
function scheduleSearch() {
  clearTimeout(searchTimer);
  searchTimer = setTimeout(runSearch, 180);
}

async function runSearch() {
  state.query = $("q").value;
  if (state.view === "library" || state.view === "help") state.view = "search";
  if (!state.query.trim()) { state.results = []; render(); return; }
  const seq = ++state.searchSeq;
  const res = await api.search(state.query, state.scope?.id ?? null, $("kindFilter").value || null, state.scope?.path ?? null);
  if (seq !== state.searchSeq) return; // a newer search already started
  state.results = res.results;
  state.words = res.words;
  state.previewCache.clear();
  renderResults(res);
  render();
}

function kindWord(kind) {
  return { slides: "slides", pdf: "pages", word: "sections", text: "sections" }[kind] || "places";
}

function renderResults(res) {
  const list = $("list");
  list.replaceChildren();
  const count = $("count");
  count.replaceChildren();
  syncFoldAll();

  if (!res.results.length) {
    const box = el("div", { class: "no-results" },
      el("p", { text: `Nothing in your files mentions “${state.query.trim()}”.` }));
    if (res.suggestion) {
      box.append(el("p", {}, "Did you mean ",
        el("button", { class: "btn small ghost", type: "button", onclick: () => { $("q").value = res.suggestion; runSearch(); } }, res.suggestion),
        " ?"));
    } else {
      box.append(el("p", { text: "Check the spelling, try a shorter word, or add more files under My files." }));
    }
    list.append(box);
    $("preview").replaceChildren();
    state.selected = -1;
    return;
  }

  const filtered = state.scope || $("kindFilter").value;
  count.textContent = filtered
    ? `${plural(res.results.length, "match", "matches")} with these filters`
    : `Found on ${plural(res.total, "slide or page", "slides and pages")} in ${plural(res.files, "file", "files")}`;
  if (res.results.length < res.total && !filtered) count.textContent += `. Showing the best ${res.results.length}.`;

  // Results arrive grouped by file, in page or slide order within each file.
  const perFile = new Map();
  res.results.forEach((r) => perFile.set(r.file_id, (perFile.get(r.file_id) || 0) + 1));
  let groupList = null;
  res.results.forEach((r, i) => {
    if (i === 0 || r.file_id !== res.results[i - 1].file_id) {
      const n = perFile.get(r.file_id);
      const unit = { slides: ["slide", "slides"], pdf: ["page", "pages"] }[r.kind] || ["section", "sections"];
      const rowsId = `group-${r.file_id}`;
      groupList = el("ul", { class: "group-rows", id: rowsId });
      const rowsOfGroup = groupList;
      // The whole header is the button: click the file's name to fold its pages away.
      const head = el("button", {
        class: `group-head kind-${r.kind}`, type: "button",
        "aria-expanded": "true", "aria-controls": rowsId,
        title: `${r.file}
Click to hide or show these ${unit[1]}`,
        onclick: () => toggleGroup(head, rowsOfGroup),
      },
        el("span", { class: "group-title" },
          el("span", { class: "group-kind", text: KIND_NAME[r.kind] || "File" }),
          el("span", { class: "group-file", text: r.file }),
          svgIcon("i-down")),
        el("span", { class: "group-meta", text: `${[r.folder, ...r.subdir].join(SEP)} · ${plural(n, ...unit)}` }));
      const group = el("li", { class: "group" }, head, groupList);
      if (list.children.length < 12) group.style.animationDelay = `${list.children.length * 40}ms`;
      list.append(group);
    }
    const btn = el("button", {
      class: "row", type: "button", role: "option", "aria-selected": "false",
      onclick: () => select(i),
    },
      el("div", { class: "row-where", text: r.label }),
      el("div", { class: "row-snip" },
        r.where === "notes" ? el("span", { class: "tag", text: "Speaker notes: " }) : null,
        r.where === "ocr" ? el("span", { class: "tag", text: r.kind === "pdf" && r.scanned ? "Scanned: " : "In a picture: " }) : null,
        snippetNodes(r.snippet || r.title || "")));
    groupList.append(el("li", {}, btn));
  });
  syncFoldAll();
  select(0);
}

function toggleGroup(head, rows) {
  const open = rows.hidden;
  rows.hidden = !open;
  head.setAttribute("aria-expanded", String(open));
  head.closest(".group").classList.toggle("collapsed", !open);
  syncFoldAll();
}

// One button folds every file, or unfolds them all once everything is folded.
function syncFoldAll() {
  const groups = $("list").querySelectorAll(".group");
  const btn = $("foldAll");
  btn.hidden = groups.length < 2;
  const anyOpen = [...groups].some((g) => !g.classList.contains("collapsed"));
  btn.textContent = anyOpen ? "Collapse all" : "Expand all";
}

function foldAll() {
  const groups = [...$("list").querySelectorAll(".group")];
  const collapse = groups.some((g) => !g.classList.contains("collapsed"));
  for (const g of groups) {
    if (g.classList.contains("collapsed") !== collapse) toggleGroup(g.querySelector(".group-head"), g.querySelector(".group-rows"));
  }
}

function rowHidden(i) {
  return !!$("list").querySelectorAll(".row")[i]?.closest(".group-rows")?.hidden;
}

// Arrow keys step over the pages of folded files.
function step(dir) {
  let i = state.selected + dir;
  while (i >= 0 && i < state.results.length && rowHidden(i)) i += dir;
  select(i);
}

async function select(i) {
  if (i < 0 || i >= state.results.length) return;
  state.selected = i;
  const rows = $("list").querySelectorAll(".row");
  rows.forEach((r, j) => r.setAttribute("aria-selected", String(j === i)));
  rows[i]?.scrollIntoView({ block: "nearest" });
  const r = state.results[i];
  let p = state.previewCache.get(r.id);
  if (!p) {
    $("preview").replaceChildren(el("p", { class: "muted", text: "Loading preview…" }));
    p = await api.preview(r.id, state.words);
    state.previewCache.set(r.id, p);
  }
  if (state.selected !== i) return;
  renderPreview(p);
}

function openLabel(p) {
  if (p.kind === "slides") return p.slide_jump ? `Open slide ${p.num}` : "Open slides";
  if (p.kind === "pdf") return `Open page ${p.num}`;
  return "Open file";
}

async function openFile(p) {
  toast(p.slide_jump ? `Opening PowerPoint at slide ${p.num}…` : "Opening…");
  const r = await api.open_file(p.file_id, p.kind === "slides" || p.kind === "pdf" ? p.num : null);
  if (!r.ok) toast(r.message);
  else if (r.note) toast(r.note, 9000);
  else if (p.slide_jump) $("toast").hidden = true;
}

// A picture or page with the matched words outlined. Box positions are
// fractions of the image, so they stay put at any size.
function boxedImage(cls, src, boxes, alt) {
  const frame = el("div", { class: cls }, el("img", { src, alt }));
  for (const [x, y, w, h] of boxes) {
    const b = el("div", { class: "box" });
    b.style.left = `${x * 100}%`; b.style.top = `${y * 100}%`;
    b.style.width = `${w * 100}%`; b.style.height = `${h * 100}%`;
    frame.append(b);
  }
  return frame;
}

function renderPreview(p) {
  const pane = $("preview");
  if (!p) { pane.replaceChildren(el("p", { class: "muted", text: "This file is no longer in your library." })); return; }
  const head = el("div", { class: "preview-head" },
    el("div", { class: "titles" },
      el("h2", { text: p.file }),
      el("p", { text: `${p.label} · ${[p.folder, ...(p.subdir || [])].join(SEP)}` })),
    el("div", { class: "preview-actions" },
      el("button", { class: "btn primary", type: "button", onclick: () => openFile(p) }, icon("open"), openLabel(p)),
      el("button", { class: "btn ghost icon-only", type: "button", title: "Show in folder", "aria-label": "Show in folder",
        onclick: () => api.show_in_folder(p.file_id) }, icon("folder"))));

  let body;
  if (p.image) {
    body = boxedImage("page", p.image, p.boxes, `${p.label} of ${p.file}`);
  } else if (p.kind === "slides") {
    const lines = (p.body || "").split("\n").filter(Boolean);
    body = el("div", { class: "slide" },
      p.title ? el("h3", {}, highlightNodes(p.title, state.words)) : null,
      lines.length ? el("ul", {}, lines.map((l) => el("li", {}, highlightNodes(l, state.words)))) : null,
      !p.title && !lines.length
        ? el("p", { class: "muted", text: p.ocr ? "This slide's text is inside its pictures." : "This slide has no text on it." })
        : null);
  } else {
    body = el("div", { class: "doc" },
      p.title ? el("h3", {}, highlightNodes(p.title, state.words)) : null,
      (p.body || "").split("\n").filter(Boolean).map((l) => el("p", {}, highlightNodes(l, state.words))));
  }

  const extra = [];
  if (p.kind === "slides") {
    extra.push(el("p", { class: "preview-note", text: "This shows the slide's text. Open the slide to see its layout." }));
  }
  if (p.pictures?.length) {
    extra.push(el("div", { class: "notes" },
      el("h4", { text: `${p.pictures.length === 1 ? "Picture" : "Pictures"} ${p.kind === "slides" ? "on this slide" : "in this section"}` }),
      el("div", { class: "pictures" }, p.pictures.map((pic, i) =>
        boxedImage("picture", pic.image, pic.boxes, `Picture ${i + 1} on ${p.label}`)))));
  }
  if (p.ocr && !(p.kind === "pdf" && !p.body)) {
    extra.push(el("div", { class: "notes" },
      el("h4", { text: p.kind === "pdf" ? "Text read from figures on this page" : "Text read from pictures" }),
      el("p", {}, highlightNodes(p.ocr, state.words))));
  }
  if (p.notes) {
    extra.push(el("div", { class: "notes" }, el("h4", { text: "Speaker notes" }), el("p", {}, highlightNodes(p.notes, state.words))));
  }
  const wrap = el("div", { class: "fade" }, head, body, extra);
  pane.replaceChildren(wrap);
  pane.scrollTop = 0;
  if ((p.image && p.boxes.length) || p.pictures?.length) {
    // Bring the first highlight into view on tall pages.
    requestAnimationFrame(() => {
      const first = pane.querySelector(".box");
      if (first && first.getBoundingClientRect().top > pane.clientHeight * 0.7) first.scrollIntoView({ block: "center" });
    });
  }
}

// ---- library

function renderLibrary() {
  const ov = state.overview;
  const s = ov.stats;
  $("libSummary").textContent = ov.folders.length
    ? `${plural(s.files, "file", "files")} and ${plural(s.parts, "slide or page", "slides and pages")} you can search.`
    : "Nothing added yet. Add the folders where you keep your class materials.";
  $("ocrNotice").hidden = ov.ocr !== false;
  const ul = $("folders");
  ul.replaceChildren();
  for (const f of ov.folders) {
    const name = el("input", {
      class: "folder-name", value: f.name, "aria-label": "Folder name", title: "Click to rename",
      onkeydown: (e) => { if (e.key === "Enter") e.target.blur(); if (e.key === "Escape") { e.target.value = f.name; e.target.blur(); } },
      onchange: async (e) => { state.overview = await api.rename_folder(f.id, e.target.value); renderFolderFilter(); },
    });
    ul.append(el("li", { class: "folder" },
      icon("folder"),
      el("div", { class: "folder-text" },
        name,
        el("div", { class: "folder-path", title: f.path, text: f.path }),
        f.missing ? el("div", { class: "folder-missing", text: "Can't find this folder right now. If it's on a USB drive, plug it in." }) : null),
      el("span", { class: "folder-count", text: `${plural(f.files, "file", "files")}` }),
      el("button", {
        class: "btn ghost icon-only", type: "button", title: "Remove from Study Buddy", "aria-label": `Remove ${f.name}`,
        onclick: async () => {
          if (!confirm(`Remove “${f.name}” from Study Buddy?\n\nThe files themselves stay on your computer.`)) return;
          state.overview = await api.remove_folder(f.id);
          state.previewCache.clear();
          renderFolderFilter();
          render();
          if (state.query) runSearch();
        },
      }, icon("x"))));
  }
  loadProblems();
}

async function loadProblems() {
  const list = await api.problems();
  const all = list;
  $("problemsWrap").hidden = !all.length;
  $("problems").replaceChildren(...all.map((p) =>
    el("li", {}, el("div", { text: p.name }), el("div", { class: "why", text: p.why }))));
}

// ---- indexing progress

function renderProgress(pr) {
  const bar = $("indexing");
  if (!pr.running) { bar.hidden = true; return; }
  bar.hidden = false;
  const pct = pr.total ? Math.round((pr.done / pr.total) * 100) : 0;
  $("meterFill").style.width = `${pct}%`;
  $("indexingText").textContent = pr.total
    ? `Reading ${pr.current} (${Math.min(pr.done + 1, pr.total)} of ${pr.total})`
    : pr.current || "Looking for files…";
}

function startPolling() {
  if (state.polling) return;
  let wasRunning = true;
  state.polling = setInterval(async () => {
    const pr = await api.progress();
    renderProgress(pr);
    if (!pr.running && wasRunning) {
      clearInterval(state.polling);
      state.polling = null;
      await refresh();
      if (state.query.trim()) runSearch();
    }
    wasRunning = pr.running;
  }, 500);
}

async function refresh() {
  state.overview = await api.overview();
  renderFolderFilter();
  renderProgress(state.overview.progress);
  render();
  if (state.overview.progress.running) startPolling();
}

// ---- adding files

function afterAdd(r) {
  if (r.messages?.length) toast(r.messages.join(" "));
  if (r.added) { refresh(); startPolling(); }
}
window.onDropped = afterAdd;

async function addFolder() { afterAdd(await api.pick_folder()); }
async function addFiles() { afterAdd(await api.pick_files()); }

// ---- help

let guideLoaded = false;
async function renderHelp() {
  if (guideLoaded) return;
  guideLoaded = true;
  // The same file is the download website, which has a few parts of its own.
  const doc = new DOMParser().parseFromString(await api.guide(), "text/html");
  doc.querySelectorAll('[data-only="web"]').forEach((n) => n.remove());
  doc.querySelectorAll('[data-fill="version"]').forEach((n) => (n.textContent = state.overview?.version || ""));
  const guide = $("guide");
  guide.replaceChildren(...doc.body.childNodes);
  guide.querySelectorAll("[data-link]").forEach((b) => b.addEventListener("click", () => api.open_link(b.dataset.link)));
  const toc = $("guideToc");
  guide.querySelectorAll("section").forEach((s) => {
    const h = s.querySelector("h2");
    toc.append(el("button", { class: "link", type: "button", text: h.textContent,
      onclick: () => { s.scrollIntoView({ block: "start" }); h.setAttribute("tabindex", "-1"); h.focus({ preventScroll: true }); } }));
  });
}

function openHelp() {
  state.view = "help";
  render();
  $("help").scrollTop = 0;
}

// ---- install prompt

function setupInstall(info) {
  if (!info?.ask) return;
  if (info.elsewhere) {
    $("installTitle").textContent = "Update the installed Study Buddy?";
    $("doInstall").textContent = "Update";
  }
  $("installOverlay").hidden = false;
  $("doInstall").focus();
  $("doInstall").onclick = async () => {
    $("doInstall").disabled = true;
    $("doInstall").textContent = "Installing…";
    const r = await api.install($("desktopCheck").checked);
    if (!r.ok) {
      $("installError").textContent = r.message;
      $("installError").hidden = false;
      $("doInstall").disabled = false;
      $("doInstall").textContent = "Try again";
    }
  };
  $("skipInstall").onclick = async () => { await api.skip_install(); $("installOverlay").hidden = true; $("q").focus(); };
}

// ---- wiring

function wire() {
  $("q").addEventListener("input", scheduleSearch);
  $("foldAll").addEventListener("click", foldAll);
  $("q").addEventListener("keydown", (e) => {
    if (e.key === "ArrowDown") { e.preventDefault(); step(1); }
    if (e.key === "ArrowUp") { e.preventDefault(); step(-1); }
    if (e.key === "Enter") {
      e.preventDefault();
      const r = state.results[state.selected];
      const p = r && state.previewCache.get(r.id);
      if (p) openFile(p); else runSearch();
    }
  });
  $("scopeBtn").addEventListener("click", () => ($("scopeMenu").hidden ? openScopeMenu() : closeScopeMenu(false)));
  document.addEventListener("click", (e) => { if (!$("scope").contains(e.target)) closeScopeMenu(false); });
  $("scope").addEventListener("keydown", (e) => { if (e.key === "Escape") { e.stopPropagation(); closeScopeMenu(true); } });
  $("kindFilter").addEventListener("change", runSearch);
  $("libraryBtn").addEventListener("click", () => { state.view = "library"; render(); });
  $("helpBtn").addEventListener("click", openHelp);
  $("welcomeHelp").addEventListener("click", openHelp);
  $("helpBack").addEventListener("click", () => { state.view = "search"; render(); $("q").focus(); });
  $("backBtn").addEventListener("click", () => { state.view = "search"; render(); $("q").focus(); });
  $("addFolderBig").addEventListener("click", addFolder);
  $("addFilesBig").addEventListener("click", addFiles);
  $("addFolder").addEventListener("click", addFolder);
  $("addFiles").addEventListener("click", addFiles);
  $("ocrInstall").addEventListener("click", async () => {
    const btn = $("ocrInstall");
    btn.disabled = true;
    btn.textContent = "Installing…";
    $("ocrError").hidden = true;
    const r = await api.install_ocr();
    btn.disabled = false;
    btn.textContent = "Turn on text reading";
    if (!r.ok || r.restart) {
      $("ocrError").textContent = r.message;
      $("ocrError").hidden = false;
      return;
    }
    toast("Text reading is on. Study Buddy is reading the pictures in your files now.");
    await refresh();
    startPolling();
  });
  $("rescan").addEventListener("click", async () => { await api.rescan(); setTimeout(startPolling, 150); toast("Checking your folders for new and changed files…"); });
  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey && e.key.toLowerCase() === "f") || (e.key === "/" && document.activeElement !== $("q"))) {
      e.preventDefault(); $("q").focus(); $("q").select();
    }
  });
}

window.addEventListener("pywebviewready", async () => {
  api = window.pywebview.api;
  wire();
  await refresh();
  setupInstall(state.overview.install);
  setTimeout(startPolling, 300); // the app checks folders on every start
  $("q").focus();
});
