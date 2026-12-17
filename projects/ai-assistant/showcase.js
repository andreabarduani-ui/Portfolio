/* ============================================================
   Script showcase — showcase.js
   CodePen-embed-style viewer for the automation tools: tool tabs,
   dark editor pane (real code excerpt + sample input) and a Result
   pane with the recorded console output of an offline sandbox run.

   Data comes from showcase-data.js (inline, generated from the real
   projects/* sources and demo-data/*.json). No fetch, no backend,
   no keys: the page also works opened from disk (file://).
   ============================================================ */
(function () {
  "use strict";

  var DATA = window.__showcaseData || { order: [], tools: {} };
  var MAX_LOCAL_BYTES = 500 * 1024;

  function $(id) {
    return document.getElementById(id);
  }

  function esc(s) {
    return String(s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
  }

  /* ---------- tiny syntax highlighter (python / javascript) ----------
     Tokenizes the whole snippet, then renders one <span class="cl"> per
     line so CSS counters can number them. No external library. */
  var PY_KEYWORDS = {
    def: 1, return: 1, if: 1, elif: 1, else: 1, for: 1, while: 1, in: 1,
    not: 1, and: 1, or: 1, is: 1, import: 1, from: 1, as: 1, class: 1,
    try: 1, except: 1, finally: 1, with: 1, raise: 1, lambda: 1, pass: 1,
    break: 1, continue: 1, global: 1, nonlocal: 1, assert: 1, yield: 1,
    del: 1, True: 1, False: 1, None: 1, self: 1, print: 1, len: 1,
    str: 1, int: 1, float: 1, list: 1, dict: 1, set: 1, tuple: 1, range: 1,
    type: 1, open: 1, enumerate: 1, zip: 1, sorted: 1, sum: 1, min: 1,
    max: 1, any: 1, all: 1, isinstance: 1, super: 1, re: 0,
  };
  var JS_KEYWORDS = {
    const: 1, let: 1, var: 1, function: 1, return: 1, if: 1, else: 1,
    for: 1, while: 1, do: 1, switch: 1, case: 1, break: 1, continue: 1,
    new: 1, delete: 1, typeof: 1, instanceof: 1, in: 1, of: 1, class: 1,
    extends: 1, try: 1, catch: 1, finally: 1, throw: 1, async: 1,
    await: 1, import: 1, export: 1, from: 1, default: 1, null: 1,
    undefined: 1, true: 1, false: 1, this: 1,
  };

  function tokenize(code, lang) {
    var tokens = [];
    var re;
    if (lang === "javascript") {
      re = /(\/\/[^\n]*|\/\*[\s\S]*?\*\/)|(`(?:\\.|[\s\S])*?`|"(?:\\.|[^"\\\n])*"|'(?:\\.|[^'\\\n])*')|(\b\d[\d_]*(?:\.\d+)?\b)|([A-Za-z_$][\w$]*)|(\s+)|(.)/g;
    } else {
      re = /(#[^\n]*)|("""[\s\S]*?"""|'''[\s\S]*?'''|"(?:\\.|[^"\\\n])*"|'(?:\\.|[^'\\\n])*')|(\b\d[\d_]*(?:\.\d+)?\b)|(@[A-Za-z_]\w*)|([A-Za-z_]\w*)|(\s+)|(.)/g;
    }
    var m;
    while ((m = re.exec(code)) !== null) {
      if (m[1]) tokens.push({ t: "com", v: m[1] });
      else if (m[2]) tokens.push({ t: "str", v: m[2] });
      else if (m[3]) tokens.push({ t: "num", v: m[3] });
      else if (m[4]) tokens.push({ t: "dec", v: m[4] });
      else if (m[5]) tokens.push({ t: "id", v: m[5] });
      else if (m[6]) tokens.push({ t: "ws", v: m[6] });
      else tokens.push({ t: "pu", v: m[7] });
    }
    // mark identifiers followed by "(" as function names
    for (var i = 0; i < tokens.length; i++) {
      var tk = tokens[i];
      if (tk.t !== "id") continue;
      var kw = lang === "javascript" ? JS_KEYWORDS : PY_KEYWORDS;
      if (kw[tk.v]) {
        tk.t = "kw";
        continue;
      }
      for (var j = i + 1; j < tokens.length; j++) {
        if (tokens[j].t === "ws") continue;
        if (tokens[j].t === "pu" && tokens[j].v === "(") tk.t = "fn";
        break;
      }
    }
    return tokens;
  }

  function renderCode(code, lang) {
    var tokens = tokenize(code, lang);
    var cls = {
      kw: "tok-kw", str: "tok-str", com: "tok-com", num: "tok-num",
      fn: "tok-fn", dec: "tok-dec", pu: "tok-punc",
    };
    var lines = [""];
    for (var i = 0; i < tokens.length; i++) {
      var tk = tokens[i];
      var parts = tk.v.split("\n");
      for (var p = 0; p < parts.length; p++) {
        if (p > 0) lines.push("");
        var html = esc(parts[p]);
        if (tk.t !== "ws" && tk.t !== "id" && parts[p] !== "") {
          html = '<span class="' + cls[tk.t] + '">' + html + "</span>";
        } else if (tk.t === "id" && parts[p] !== "") {
          html = esc(parts[p]);
        }
        lines[lines.length - 1] += html;
      }
    }
    var out = [];
    for (var k = 0; k < lines.length; k++) {
      out.push('<span class="cl">' + (lines[k] === "" ? "" : lines[k]) + "</span>");
    }
    return out.join("\n");
  }

  function renderPlain(lines) {
    var out = [];
    for (var i = 0; i < lines.length; i++) {
      out.push('<span class="cl">' + esc(lines[i]) + "</span>");
    }
    return out.join("\n");
  }

  /* ---------- console replay (recorded output, typed line by line) ---------- */
  var replayTimer = null;

  function consoleLineClass(text) {
    if (/DEMO OK|EXIT: 0|OK\b/i.test(text)) return "cl ok";
    if (/^#/.test(text) || /^>>/.test(text)) return "cl dim";
    return "cl";
  }

  function replayConsole(entry) {
    if (replayTimer) {
      clearInterval(replayTimer);
      replayTimer = null;
    }
    var con = $("pen-console");
    if (!con) return;
    con.innerHTML = "";
    var lines = (entry.console || []).slice();
    var head = document.createElement("span");
    head.className = "cl dim";
    head.textContent = "$ " + (entry.cmd || "run") + "   # recorded offline run (fictional data)";
    con.appendChild(head);
    var i = 0;
    replayTimer = setInterval(function () {
      if (!con.isConnected || i >= lines.length) {
        if (replayTimer) clearInterval(replayTimer);
        replayTimer = null;
        return;
      }
      var span = document.createElement("span");
      span.className = consoleLineClass(lines[i]);
      span.textContent = lines[i];
      con.appendChild(span);
      con.appendChild(document.createTextNode("\n"));
      con.scrollTop = con.scrollHeight;
      i++;
    }, 110);
  }

  /* ---------- local file preview (nothing is uploaded) ---------- */
  function hasEvidentPii(text) {
    var t = String(text || "");
    var email = /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i.test(t);
    var phone = /(?:\+39\s?)?(?:0\d[\s.]?\d{2,4}[\s.]?\d{3,4}[\s.]?\d{3,4}|3\d{2}[\s.]?\d{3}[\s.]?\d{4})/.test(t);
    var cf = /\b[A-Z]{6}\d{2}[A-Z]\d{2}[A-Z]\d{3}[A-Z]\b/i.test(t);
    var iban = /\bIT\d{2}\s?[A-Z]\d{3}\s?\d{4}\s?\d{4}\s?\d{4}\s?\d{4}\s?\d{3}\b/i.test(t);
    return email || phone || cf || iban;
  }

  function previewLocalFile(file, previewEl, warnEl) {
    if (!file) return;
    var name = file.name || "file";
    var size = file.size || 0;
    if (size > MAX_LOCAL_BYTES) {
      previewEl.textContent =
        name + " — " + size + " bytes (over the 500KB limit, not read).";
      warnEl.hidden = false;
      warnEl.textContent =
        "File over 500KB: choose a smaller excerpt. Nothing was uploaded.";
      return;
    }
    try {
      var reader = new FileReader();
      reader.onload = function () {
        var text = String(reader.result || "");
        var rows = text === "" ? 0 : text.split(/\r\n|\r|\n/).length;
        previewEl.textContent =
          name + " — " + rows + " rows, " + text.length + " characters (local preview).";
        if (hasEvidentPii(text)) {
          warnEl.hidden = false;
          warnEl.textContent =
            "Possible personal data detected (email, phone, tax ID or IBAN). Do not share this file; the preview stays in this page and nothing was uploaded.";
        } else {
          warnEl.hidden = true;
          warnEl.textContent = "";
        }
      };
      reader.onerror = function () {
        previewEl.textContent = name + " — could not be read in this browser.";
      };
      reader.readAsText(file.slice(0, MAX_LOCAL_BYTES));
    } catch (e) {
      previewEl.textContent = name + " — preview not available.";
    }
  }

  /* ---------- showcase state ---------- */
  var currentId = null;
  var pane = "code";

  function entry() {
    return (currentId && DATA.tools[currentId]) || null;
  }

  function link(href, label, download) {
    return (
      '<a href="' + esc(href) + '"' +
      (download ? ' download' : ' target="_blank" rel="noopener"') +
      ">" + esc(label) + " &rarr;</a>"
    );
  }

  function select(id) {
    if (!DATA.tools[id]) return;
    currentId = id;
    var e = DATA.tools[id];

    var tabs = document.querySelectorAll(".pen-tab");
    Array.prototype.forEach.call(tabs, function (b) {
      b.setAttribute("aria-selected", String(b.getAttribute("data-tool") === id));
    });

    var title = $("pen-title");
    if (title) {
      title.innerHTML = "<b>" + esc(e.title) + "</b> — " + esc(e.file);
    }
    var gh = $("pen-gh");
    if (gh && e.project) gh.setAttribute("href", e.project);

    var tabCode = $("tab-code");
    if (tabCode) tabCode.textContent = e.file;

    var code = (e.code || []).join("\n").replace(/\s+$/, "");
    var codeEl = $("pen-code");
    if (codeEl) codeEl.innerHTML = renderCode(code, e.lang || "python");
    var inputEl = $("pen-input");
    if (inputEl) inputEl.innerHTML = renderPlain(e.input || []);
    showPane(pane);

    var cmd = $("pen-cmd");
    if (cmd) cmd.textContent = "$ " + (e.cmd || "");
    var blurb = $("pen-blurb");
    if (blurb) blurb.textContent = e.blurb || "";
    var out = $("pen-output");
    if (out) out.textContent = e.output || "";

    var links = $("pen-links");
    if (links) {
      var html = "";
      if (e.project) html += link(e.project, "Source on GitHub");
      if (e.transcript) html += link(e.transcript, "Full transcript");
      if (e.fixture) html += link(e.fixture, "Sample input file", true);
      if (e.outputFile) html += link(e.outputFile, "Sample output", true);
      links.innerHTML = html;
    }
    var src = $("pen-src");
    if (src) src.textContent = "Source: " + (e.sourceRef || e.file);

    replayConsole(e);
  }

  function showPane(p) {
    pane = p;
    var codeTab = $("tab-code");
    var inputTab = $("tab-input");
    if (codeTab) codeTab.setAttribute("aria-selected", String(p === "code"));
    if (inputTab) inputTab.setAttribute("aria-selected", String(p === "input"));
    var preCode = $("pre-code");
    var preInput = $("pre-input");
    if (preCode) preCode.hidden = p !== "code";
    if (preInput) preInput.hidden = p !== "input";
  }

  function init() {
    if (!DATA.order || !DATA.order.length) return;

    var tabsEl = $("pen-tabs");
    if (tabsEl) {
      DATA.order.forEach(function (id) {
        var e = DATA.tools[id];
        if (!e) return;
        var b = document.createElement("button");
        b.type = "button";
        b.className = "pen-tab";
        b.setAttribute("role", "tab");
        b.setAttribute("data-tool", id);
        b.setAttribute("aria-selected", "false");
        b.textContent = e.file;
        b.title = e.title;
        b.addEventListener("click", function () {
          select(id);
        });
        tabsEl.appendChild(b);
      });
    }

    Array.prototype.forEach.call(
      document.querySelectorAll(".pen-ed-tab"),
      function (b) {
        b.addEventListener("click", function () {
          showPane(b.getAttribute("data-pane") === "input" ? "input" : "code");
        });
      },
    );

    var runBtn = $("pen-run");
    if (runBtn) {
      runBtn.addEventListener("click", function () {
        var e = entry();
        if (e) replayConsole(e);
      });
    }

    /* local file preview (drag & drop / picker) */
    var dropzone = $("ai-dropzone");
    var fileInput = $("ai-file");
    var previewEl = $("ai-drop-preview");
    var warnEl = $("ai-drop-warn");

    function handleFiles(files) {
      if (!files || !files.length) return;
      previewLocalFile(files[0], previewEl, warnEl);
    }
    if (dropzone) {
      ["dragenter", "dragover"].forEach(function (ev) {
        dropzone.addEventListener(ev, function (e) {
          if (e && e.preventDefault) e.preventDefault();
          dropzone.classList.add("dragover");
        });
      });
      ["dragleave", "drop"].forEach(function (ev) {
        dropzone.addEventListener(ev, function (e) {
          if (e && e.preventDefault) e.preventDefault();
          dropzone.classList.remove("dragover");
        });
      });
      dropzone.addEventListener("drop", function (e) {
        var dt = e && e.dataTransfer;
        handleFiles(dt && dt.files);
      });
      dropzone.addEventListener("click", function (e) {
        if (e && e.target && e.target.id === "ai-file") return;
        if (fileInput) fileInput.click();
      });
      dropzone.addEventListener("keydown", function (e) {
        if (e && (e.key === "Enter" || e.key === " ")) {
          if (e.preventDefault) e.preventDefault();
          if (fileInput) fileInput.click();
        }
      });
    }
    if (fileInput) {
      fileInput.addEventListener("change", function () {
        handleFiles(fileInput.files);
      });
    }

    select(DATA.order[0]);
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }

  /* exposed for smoke tests (no backend involved) */
  window.__showcase = {
    select: select,
    current: function () {
      return currentId;
    },
    tools: function () {
      return (DATA.order || []).slice();
    },
  };
})();
