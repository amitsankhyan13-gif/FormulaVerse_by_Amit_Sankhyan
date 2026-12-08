(function () {
  const KEY = "tablixio.done.v2";
  let done = {};
  try { done = JSON.parse(localStorage.getItem(KEY) || "{}"); } catch (e) { done = {}; }
  const save = () => { try { localStorage.setItem(KEY, JSON.stringify(done)); } catch (e) {} };
  EXERCISES.forEach((ex, i) => { ex.id = i; });

  let current = "1", query = "", showAll = false, activeId = 0, grid = [];
  const $ = (s) => document.querySelector(s);
  const esc = (s) => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const COLS = "ABCDEFGHIJK".split("");
  const ANS = { r: 3, c: 10 };            // answer cell K4

  /* ---------- datasets: the sheet changes with the question ---------- */
  const toDMY = (iso) => { const p = iso.split("-"); return p[2] + "/" + p[1] + "/" + p[0]; };
  function baseGrid() {
    const g = [SAMPLE_HEADERS.map(h => h.split(" · ")[1]).concat(["", "Department"])];
    SAMPLE_DATA.forEach(r => { const row = r.slice(); row[6] = toDMY(row[6]); g.push(row.concat(["", ""])); });
    g[1][10] = "Sales";
    g[2][10] = "Answer ▾";
    return g;
  }
  function blankGrid() {
    const g = [];
    for (let r = 0; r < 8; r++) g.push(COLS.map(() => ""));
    g[2][10] = "Answer ▾";
    return g;
  }
  const SCRATCH = new Set(["INT","TRUNC","TRUE / FALSE","TODAY","NOW","DATE","CHOOSE","CHAR / CODE","UNICHAR / UNICODE","REPT","TIME","TIMEVALUE","SEQUENCE","RANDARRAY","LAMBDA","MAKEARRAY","ISOMITTED","LAMBDA call","CONVERT","DEC2BIN","HEX2DEC","COMPLEX / IMSUM","PMT","ADDRESS","NORM.DIST","MOD","SQRT"]);
  const OVERRIDES = {
    "TRIM": { A2: "  Aarav    Sharma  " },
    "CLEAN": { A2: "Aarav\u0007 Sharma" },
    "VALUE": { A2: "1250 " },
    "SUBSTITUTE": { A2: "Old Stock" },
    "REPLACE": { A2: "OldStock" },
    "EXACT": { A2: "Tablixio", B2: "tablixio" },
    "TEXTSPLIT": { A2: "Delhi,Mumbai,Chennai" },
    "REGEXTEST": { A2: "Room 42" },
    "Blank name check": { A2: "   " },
    "Text cleaning": { A2: " aarav-sharma\u0007 " },
    "Clean names": { A2: "  aarav   SHARMA " },
    "HOUR / MINUTE / SECOND": { G2: "10:30" }
  };
  const NOTE_SCRATCH = "Blank scratch sheet: this question uses values written in the question itself. Click the Answer cell (K4) and type your whole formula.";
  const NOTE_DATA = "Pink cells are the data this question uses. Click the Answer cell (K4), type = and then click or drag cells to add them to your formula.";
  function setCell(g, ref, val) {
    const c = COLS.indexOf(ref[0]), r = parseInt(ref.slice(1), 10) - 1;
    if (g[r]) g[r][c] = val;
  }
  function buildGrid(ex) {
    if (SCRATCH.has(ex.topic)) return { g: blankGrid(), scratch: true };
    const g = baseGrid(), ov = OVERRIDES[ex.topic];
    if (ov) Object.keys(ov).forEach(k => setCell(g, k, ov[k]));
    return { g, scratch: false };
  }
  const addr = (r, c) => COLS[c] + (r + 1);

  function usedCells(ex, rows) {
    const set = new Set();
    const f = ex.formula.replace(/"[^"]*"/g, "").replace(/[A-Z][A-Z0-9.]*\(/g, "(");
    let m;
    const re = /\$?([A-K])\$?(\d+)(?::\$?([A-K])\$?(\d+))?/g;
    while ((m = re.exec(f))) {
      const c1 = COLS.indexOf(m[1]), r1 = +m[2] - 1, c2 = m[3] ? COLS.indexOf(m[3]) : c1, r2 = m[4] ? Math.min(+m[4] - 1, rows - 1) : r1;
      for (let r = r1; r <= r2; r++) for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) set.add(r + "," + c);
    }
    const reC = /(?:^|[^A-Z0-9$])\$?([A-K]):\$?([A-K])(?![A-Z0-9])/g;
    while ((m = reC.exec(f))) for (let r = 0; r < rows; r++) for (let c = COLS.indexOf(m[1]); c <= COLS.indexOf(m[2]); c++) set.add(r + "," + c);
    return set;
  }

  /* ---------- calculation engine (needs internet) ---------- */
  let hf = null;
  function initEngine() {
    if (typeof HyperFormula === "undefined") return;
    try { hf = HyperFormula.buildFromArray(grid.map(r => r.slice()), { licenseKey: "gpl-v3", dateFormats: ["DD/MM/YYYY", "MM/DD/YYYY"] }); }
    catch (e) { hf = null; }
  }
  function resetEngine() { if (!hf) return; try { hf.setSheetContent(0, grid.map(r => r.slice())); } catch (e) { initEngine(); } }
  const fmt = (v) => {
    if (v === null || v === undefined || v === "") return "";
    if (typeof v === "number") return Number.isInteger(v) ? String(v) : String(Math.round(v * 1e6) / 1e6);
    return String(v);
  };
  const engineValue = (v) => (v && typeof v === "object" && "value" in v) ? { ok: false, err: String(v.value) } : { ok: true, v };
  function evalFormula(f) {
    if (!hf) return { ok: false, err: "no-engine" };
    f = String(f).trim(); if (!f) return { ok: false, err: "empty" };
    if (f[0] !== "=") f = "=" + f;
    try {
      hf.setCellContents({ sheet: 0, row: 0, col: 12 }, f);
      const out = engineValue(hf.getCellValue({ sheet: 0, row: 0, col: 12 }));
      hf.setCellContents({ sheet: 0, row: 0, col: 12 }, null);
      return out;
    } catch (e) { return { ok: false, err: "#ERROR" }; }
  }

  /* ---------- TABLIXIO-like sheet ---------- */
  const bar = $("#pInput"), nameBox = $("#nameBox"), gridEl = $("#grid");
  let sel = { r: ANS.r, c: ANS.c }, hl = new Set(), lastFormulaCell = null;
  let pt = null, dragging = false, anchor = null, lastIns = null;

  function shownValue(r, c) {
    const raw = grid[r][c] === undefined ? "" : grid[r][c];
    if (typeof raw === "string" && raw[0] === "=") {
      if (hf) { try { const e = engineValue(hf.getCellValue({ sheet: 0, row: r, col: c })); return e.ok ? fmt(e.v) : e.err; } catch (e) {} }
      return raw;
    }
    return raw;
  }
  function renderGrid() {
    let h = "<table class='grid'><thead><tr><th class='rn'></th>" + COLS.map((c, i) => `<th${i === 9 ? " class='sp'" : ""}>${c}</th>`).join("") + "</tr></thead><tbody>";
    for (let r = 0; r < grid.length; r++) {
      h += `<tr><th class='rn'>${r + 1}</th>`;
      for (let c = 0; c < COLS.length; c++) {
        const raw = grid[r][c] === undefined ? "" : grid[r][c];
        const cls = ["cell"];
        if (typeof raw === "number") cls.push("num");
        if (r === 0 && c < 9 && grid[0][0] === "Name") cls.push("hd");
        if (c === 9) cls.push("sp");
        if (r === ANS.r && c === ANS.c) cls.push("ans");
        if (r === ANS.r - 1 && c === ANS.c) cls.push("anslbl");
        if (hl.has(r + "," + c)) cls.push("hl");
        h += `<td class="${cls.join(" ")}" data-r="${r}" data-c="${c}">${esc(shownValue(r, c))}</td>`;
      }
      h += "</tr>";
    }
    gridEl.innerHTML = h + "</tbody></table>";
    paint();
  }
  function cellEl(r, c) { return gridEl.querySelector(`.cell[data-r="${r}"][data-c="${c}"]`); }
  function paint() {
    gridEl.querySelectorAll(".sel,.pt").forEach(e => e.classList.remove("sel", "pt"));
    const s = cellEl(sel.r, sel.c); if (s) s.classList.add("sel");
    if (pt) for (let r = pt.r1; r <= pt.r2; r++) for (let c = pt.c1; c <= pt.c2; c++) { const e = cellEl(r, c); if (e) e.classList.add("pt"); }
  }
  function select(r, c) {
    sel = { r, c };
    nameBox.textContent = addr(r, c);
    const raw = grid[r][c];
    bar.value = raw === undefined || raw === null ? "" : String(raw);
    paint();
  }
  const rangeText = (p) => (p.r1 === p.r2 && p.c1 === p.c2) ? addr(p.r1, p.c1) : addr(p.r1, p.c1) + ":" + addr(p.r2, p.c2);
  const mkRange = (a, b) => ({ r1: Math.min(a.r, b.r), r2: Math.max(a.r, b.r), c1: Math.min(a.c, b.c), c2: Math.max(a.c, b.c) });
  const cellOf = (el) => { const td = el && el.closest ? el.closest(".cell") : null; return td ? { r: +td.dataset.r, c: +td.dataset.c } : null; };

  function pointing() {
    if (document.activeElement !== bar || bar.value[0] !== "=") return false;
    const pos = bar.selectionStart, ch = bar.value[pos - 1] || "";
    if (lastIns && pos === lastIns.end) return true;
    return "=(,+-*/&<>^;:".includes(ch);
  }
  function insertRef(text) {
    let v = bar.value, pos = bar.selectionStart;
    if (lastIns && pos === lastIns.end) { v = v.slice(0, lastIns.start) + text + v.slice(lastIns.end); pos = lastIns.start + text.length; lastIns = { start: lastIns.start, end: pos }; }
    else { v = v.slice(0, pos) + text + v.slice(pos); lastIns = { start: pos, end: pos + text.length }; pos = lastIns.end; }
    bar.value = v; bar.focus(); bar.setSelectionRange(pos, pos);
  }
  gridEl.addEventListener("mousedown", (e) => {
    const c = cellOf(e.target); if (!c) return;
    if (pointing()) { e.preventDefault(); dragging = true; anchor = c; pt = mkRange(c, c); paint(); }
    else { pt = null; lastIns = null; select(c.r, c.c); gridEl.focus({ preventScroll: true }); }
  });
  gridEl.addEventListener("mouseover", (e) => {
    if (!dragging) return;
    const c = cellOf(e.target); if (!c) return;
    pt = mkRange(anchor, c); paint();
  });
  document.addEventListener("mouseup", () => {
    if (!dragging) return;
    dragging = false;
    if (pt) { insertRef(rangeText(pt)); }
  });
  gridEl.addEventListener("keydown", (e) => {
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    const maxR = grid.length - 1, maxC = COLS.length - 1;
    const mv = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
    if (mv) { e.preventDefault(); select(Math.max(0, Math.min(maxR, sel.r + mv[0])), Math.max(0, Math.min(maxC, sel.c + mv[1]))); return; }
    if (e.key === "F2" || e.key === "Enter") { e.preventDefault(); bar.focus(); bar.setSelectionRange(bar.value.length, bar.value.length); return; }
    if (e.key === "Delete" || e.key === "Backspace") { e.preventDefault(); commit(""); return; }
    if (e.key.length === 1) { e.preventDefault(); bar.value = e.key; lastIns = null; bar.focus(); bar.setSelectionRange(1, 1); }
  });
  bar.addEventListener("input", () => { lastIns = null; });
  bar.addEventListener("click", () => { lastIns = null; });
  bar.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); commit(bar.value); gridEl.focus({ preventScroll: true }); }
    if (e.key === "Escape") { e.preventDefault(); pt = null; select(sel.r, sel.c); gridEl.focus({ preventScroll: true }); }
  });
  bar.addEventListener("keyup", (e) => { if (e.key !== "Enter") { /* keep pointing highlight */ } });
  function commit(text) {
    const t = String(text);
    let val = t;
    if (t.trim() !== "" && t.trim()[0] !== "=" && !isNaN(t)) val = Number(t);
    grid[sel.r][sel.c] = val;
    if (hf) { try { hf.setCellContents({ sheet: 0, row: sel.r, col: sel.c }, val === "" ? null : val); } catch (er) {} }
    if (typeof val === "string" && val[0] === "=") lastFormulaCell = { r: sel.r, c: sel.c }; else if (lastFormulaCell && lastFormulaCell.r === sel.r && lastFormulaCell.c === sel.c) lastFormulaCell = null;
    pt = null; lastIns = null;
    renderGrid();
    bar.value = typeof val === "string" ? val : String(val);
    if (typeof val === "string" && val[0] === "=") {
      const out = $("#pOut"); out.className = "pout";
      out.innerHTML = hf ? `Cell ${addr(sel.r, sel.c)} shows <b>${esc(shownValue(sel.r, sel.c))}</b>. Press <b>Check my formula</b> when ready.` : "Formula entered. Press <b>Check my formula</b>.";
    }
  }

  /* ---------- list helpers ---------- */
  function getList() {
    const q = query.trim().toLowerCase();
    if (q) return EXERCISES.filter(e => (e.topic + " " + e.q + " " + e.formula).toLowerCase().includes(q));
    return EXERCISES.filter(e => current === "all" || String(e.level) === current);
  }
  const levelCount = (l) => EXERCISES.filter(e => String(e.level) === l).length;
  const levelDone = (l) => EXERCISES.filter(e => String(e.level) === l && done[e.id]).length;

  /* ---------- player ---------- */
  function showTab(name) {
    document.querySelectorAll(".ptab").forEach(b => b.classList.toggle("active", b.dataset.tab === name));
    document.querySelectorAll(".pane").forEach(p => p.classList.toggle("hidden", p.dataset.pane !== name));
  }
  document.querySelectorAll(".ptab").forEach(b => b.addEventListener("click", () => showTab(b.dataset.tab)));

  function updateNav() {
    const list = getList(), idx = list.findIndex(e => e.id === activeId);
    $("#pCount").textContent = idx >= 0 ? `Question ${idx + 1} of ${list.length}` : "Question";
    const solved = !!done[activeId], nb = $("#pNext");
    nb.textContent = solved ? "Next question ▸" : "Skip ▸";
    nb.className = solved ? "primary" : "";
    $("#pPrev").disabled = idx <= 0;
  }
  function loadExercise(id) {
    activeId = id;
    const ex = EXERCISES[id], b = buildGrid(ex);
    grid = b.g; resetEngine();
    lastFormulaCell = null; pt = null; lastIns = null;
    $("#pTopic").textContent = LEVELS[ex.level].name + " · " + ex.topic;
    $("#pQ").textContent = ex.q;
    $("#sheetNote").textContent = b.scratch ? NOTE_SCRATCH : NOTE_DATA;
    $("#pOut").className = "pout"; $("#pOut").innerHTML = "";
    $("#pHint").textContent = ex.hint;
    hl = b.scratch ? new Set() : usedCells(ex, grid.length);
    renderGrid();
    select(ANS.r, ANS.c);
    renderAnswerPane(ex);
    showTab("question");
    updateNav();
    document.querySelectorAll("#list tr").forEach(tr => tr.classList.toggle("current", +tr.dataset.id === id));
  }
  function renderAnswerPane(ex) {
    const res = evalFormula(ex.formula);
    const live = res.ok ? `<p class="live">Result on this sheet: <b>${esc(fmt(res.v))}</b></p>` : "";
    $("#pAnswer").innerHTML = `
      <p class="lbl">Correct formula</p>
      <code>${esc(ex.formula)}</code>
      ${live}
      <p class="lbl">How to apply it</p>
      <ol class="steps">
        <li>Click the Answer cell <b>K4</b> on the Question tab.</li>
        <li>Type <b>=</b>, then the function name, then click or drag the cells it needs.</li>
        <li>Press <b>Enter</b> to see the result.</li>
      </ol>
      <p class="lbl">Why it works</p>
      <p>${esc(ex.why)}</p>
      <button id="pCopy">Copy formula</button> <button id="pFill">Put it in the Answer cell</button>`;
    $("#pCopy").onclick = (e) => { if (navigator.clipboard) navigator.clipboard.writeText(ex.formula).catch(() => {}); e.target.textContent = "Copied ✓"; };
    $("#pFill").onclick = () => { showTab("question"); select(ANS.r, ANS.c); commit(ex.formula); };
  }

  /* ---------- checking ---------- */
  const funcs = (f) => (String(f).toUpperCase().match(/[A-Z][A-Z0-9.]*(?=\()/g) || []);
  const norm = (f) => String(f).toUpperCase().replace(/\s+/g, "").replace(/^=/, "").replace(/\$/g, "")
    .replace(/([A-Z])(\d+)/g, (m, c, n) => c + (+n >= 11 ? "100" : n));
  const sameVal = (a, b) => (typeof a === "number" && typeof b === "number") ? Math.abs(a - b) < 1e-9 : String(a).trim() === String(b).trim();

  function currentFormula() {
    const b = bar.value.trim();
    if (b[0] === "=" && sel.r === ANS.r && sel.c === ANS.c) return b;
    if (lastFormulaCell) { const g = grid[lastFormulaCell.r][lastFormulaCell.c]; if (typeof g === "string" && g[0] === "=") return g; }
    return b[0] === "=" ? b : "";
  }
  function check() {
    const f = currentFormula(), ex = EXERCISES[activeId], out = $("#pOut");
    if (!f) { out.className = "pout"; out.innerHTML = `Click the Answer cell <b>K4</b> and type your formula, starting with <b>=</b>.`; return; }
    const need = [...new Set(funcs(ex.formula))], have = funcs(f);
    const missing = need.filter(n => !have.includes(n));
    const mine = evalFormula(f), ans = evalFormula(ex.formula);
    let ok = false, msg = "";
    if (missing.length) msg = `Not yet. This question needs <b>${esc(missing.join(", "))}</b>. Open the <b>Hint</b> tab.`;
    else if (mine.ok && ans.ok) {
      ok = sameVal(mine.v, ans.v);
      msg = ok ? `Correct! Your result <b>${esc(fmt(mine.v))}</b> matches.` : `Right function, but your result <b>${esc(fmt(mine.v))}</b> is not what is expected. Check your ranges and arguments.`;
    } else {
      ok = norm(f) === norm(ex.formula);
      msg = ok ? "Correct! Your formula matches the answer." : "Your formula uses the right function(s), but it is not the same as the answer. Look at the <b>Answer</b> tab and compare the arguments.";
    }
    out.className = "pout " + (ok ? "good" : "bad");
    out.innerHTML = msg;
    if (ok) {
      done[ex.id] = 1; save(); renderStats(); renderTabs();
      const tr = document.querySelector(`#list tr[data-id="${ex.id}"]`); if (tr) tr.classList.add("done");
      updateNav();
    }
  }
  function move(delta) {
    const list = getList(); if (!list.length) return;
    let idx = list.findIndex(e => e.id === activeId);
    idx = idx < 0 ? 0 : Math.max(0, Math.min(list.length - 1, idx + delta));
    if (delta > 0 && list[idx].id === activeId) { $("#pOut").className = "pout good"; $("#pOut").innerHTML = "That was the last question in this category. Pick another category on the left."; return; }
    loadExercise(list[idx].id);
  }
  $("#pCheck").addEventListener("click", check);
  $("#pNext").addEventListener("click", () => move(1));
  $("#pPrev").addEventListener("click", () => move(-1));

  /* ---------- sidebar, stats, table ---------- */
  function renderTabs() {
    let html = "";
    Object.keys(LEVELS).forEach(l => { html += `<button class="tab ${current === l ? "active" : ""}" data-level="${l}"><span>${esc(LEVELS[l].name)}</span><small>${levelDone(l)}/${levelCount(l)}</small></button>`; });
    html += `<button class="tab ${current === "all" ? "active" : ""}" data-level="all"><span>All exercises</span><small>${Object.keys(done).length}/${EXERCISES.length}</small></button>`;
    $("#tabs").innerHTML = html;
    $("#tabs").querySelectorAll(".tab").forEach(b => b.addEventListener("click", () => {
      current = b.dataset.level; query = ""; $("#search").value = "";
      renderTabs(); renderList();
      const l = getList(); if (l.length) loadExercise(l[0].id);
    }));
  }
  function renderStats() {
    const d = Object.keys(done).length, t = EXERCISES.length;
    $("#statDone").textContent = d; $("#statTotal").textContent = t;
    $("#statPct").textContent = Math.round(d / t * 100) + "%";
    $("#barFill").style.width = (d / t * 100) + "%";
  }
  function renderList() {
    const list = getList(), q = query.trim();
    const title = q ? `Search results for “${esc(q)}”` : (current === "all" ? "All exercises" : LEVELS[current].name);
    const sub = q ? `${list.length} match(es)` : (current === "all" ? `${EXERCISES.length} exercises` : `${LEVELS[current].tag} · ${list.length} exercises`);
    let html = `<h2 class="level-title">${title}</h2><p class="level-sub">${sub}</p>`;
    if (!list.length) { $("#list").innerHTML = html + `<div class="empty">No exercises found.</div>`; return; }
    html += `<div class="table-scroll"><table class="qt"><thead><tr><th>#</th><th>Question</th><th>Hint</th><th>Answer · how to use</th></tr></thead><tbody>`;
    list.forEach((e, n) => {
      html += `<tr data-id="${e.id}" class="${done[e.id] ? "done" : ""} ${e.id === activeId ? "current" : ""}">
        <td class="n">${n + 1}</td>
        <td><span class="badge">${esc(e.topic)}</span><div class="qtxt">${esc(e.q)}</div><button class="try" data-act="try">Practise ▸</button></td>
        <td class="ht">${esc(e.hint)}</td>
        <td class="at"><button class="primary" data-act="ans">${showAll ? "Hide" : "Show"} answer</button>
          <div class="ans ${showAll ? "" : "hidden"}"><code>${esc(e.formula)}</code><div>${esc(e.why)}</div><button data-act="copy">Copy</button></div></td></tr>`;
    });
    $("#list").innerHTML = html + "</tbody></table></div>";
  }
  $("#list").addEventListener("click", (ev) => {
    const btn = ev.target.closest("button[data-act]"); if (!btn) return;
    const tr = btn.closest("tr"), ex = EXERCISES[+tr.dataset.id], act = btn.dataset.act;
    if (act === "try") { loadExercise(ex.id); $("#practice").scrollIntoView({ behavior: "smooth", block: "start" }); }
    if (act === "ans") { const a = tr.querySelector(".ans"); a.classList.toggle("hidden"); btn.textContent = (a.classList.contains("hidden") ? "Show" : "Hide") + " answer"; }
    if (act === "copy") { if (navigator.clipboard) navigator.clipboard.writeText(ex.formula).catch(() => {}); btn.textContent = "Copied ✓"; setTimeout(() => btn.textContent = "Copy", 1200); }
  });
  $("#search").addEventListener("input", (e) => { query = e.target.value; renderList(); updateNav(); });
  $("#showAll").addEventListener("change", (e) => { showAll = e.target.checked; renderList(); });
  $("#reset").addEventListener("click", () => { if (confirm("Clear all your progress?")) { done = {}; save(); renderStats(); renderTabs(); renderList(); updateNav(); } });

  grid = buildGrid(EXERCISES[0]).g;
  initEngine();
  $("#engineNote").textContent = hf ? "Live calculation: ON" : "Live calculation: offline (needs internet), formulas are compared with the answer.";
  renderStats(); renderTabs(); renderList(); loadExercise(0);
})();
