"use strict";

// ── State ─────────────────────────────────────────────────────
let cachedContent = null;
let activeTab = "algorithm";

// ── Section toggle ────────────────────────────────────────────
function togSec(label) {
  const cb = label.querySelector("input[type=checkbox]");
  cb.checked = !cb.checked;
  label.classList.toggle("on", cb.checked);
  // Update icon color
  const icon = label.querySelector(".material-symbols-outlined");
  if (icon) {
    icon.style.color = cb.checked ? "#256af4" : "#3d5a80";
  }
}

// ── Collect form data ─────────────────────────────────────────
function getData() {
  const v = id => (document.getElementById(id)?.value?.trim() || "");
  const sections = [...document.querySelectorAll("#secOpts input[type=checkbox]:checked")]
    .map(cb => cb.value);
  return {
    school: v("school"), campus: v("campus"),
    academic_year: v("academic_year"),
    subject_name: v("subject_name"), subject_code: v("subject_code"),
    semester: v("semester"), program: v("program"),
    branch: v("branch"), specialization: v("specialization"),
    date: v("date"), experiment_name: v("experiment_name"),
    experiment_no: v("experiment_no"), experiment_topic: v("experiment_topic"),
    sections,
  };
}

// ── Validation ────────────────────────────────────────────────
function validate(d) {
  if (!d.school) {
    flash("Please enter School / Institution name.", true);
    highlight("school"); return false;
  }
  if (!d.experiment_topic) {
    flash("Please enter an Experiment Topic.", true);
    highlight("experiment_topic"); return false;
  }
  if (!d.sections.length) {
    flash("Select at least one section.", true); return false;
  }
  return true;
}

function highlight(id) {
  const el = document.getElementById(id);
  if (!el) return;
  el.focus();
  el.style.borderColor = "#ef4444";
  el.style.boxShadow = "0 0 0 3px rgba(239,68,68,0.2)";
  setTimeout(() => { el.style.borderColor = ""; el.style.boxShadow = ""; }, 2500);
}

// ── Topic chips ───────────────────────────────────────────────
function setTopic(t) {
  const el = document.getElementById("experiment_topic");
  el.value = t;
  el.style.borderColor = "#256af4";
  el.style.boxShadow = "0 0 0 3px rgba(37,106,244,0.22)";
  setTimeout(() => { el.style.borderColor = ""; el.style.boxShadow = ""; }, 500);
}

function quickDemo(t) {
  setTopic(t);
  setTimeout(preview, 200);
}

// ── Progress bar ──────────────────────────────────────────────
const PG_STEPS = [
  "Parsing topic…", "Generating algorithm…", "Building Python code…",
  "Rendering flowchart…", "Creating diagram…", "Collecting errors…",
  "Writing viva Q&A…", "Assembling document…", "Packaging file…",
];

function showPg() {
  const wrap = document.getElementById("pgWrap");
  const bar  = document.getElementById("pgBar");
  const lbl  = document.getElementById("pgLbl");
  const pct  = document.getElementById("pgPct");
  wrap.style.display = "block";
  bar.style.width = "3%";
  let i = 0;
  const iv = setInterval(() => {
    i++;
    const p = Math.min(7 + i * 10, 88);
    bar.style.width = p + "%";
    pct.textContent = p + "%";
    lbl.textContent = PG_STEPS[Math.min(i - 1, PG_STEPS.length - 1)];
    if (i >= PG_STEPS.length) clearInterval(iv);
  }, 340);
  return {
    done() {
      clearInterval(iv);
      bar.style.width = "100%";
      pct.textContent = "100%";
      lbl.textContent = "Complete ✓";
      setTimeout(() => { wrap.style.display = "none"; bar.style.width = "0%"; }, 1200);
    }
  };
}

// ── Step bar ──────────────────────────────────────────────────
function animSteps(active) {
  [1,2,3,4].forEach(n => {
    const c  = document.getElementById(`sc${n}`);
    const l  = document.getElementById(`sl${n}`);
    const g  = document.getElementById(`sg${n}`);
    if (!c) return;
    if (n < active) {
      c.className = "step-c done";
      l.className = "step-lbl active"; l.style.color = "#4ade80";
      if (g) g.style.opacity = "1";
    } else if (n === active) {
      c.className = "step-c active";
      l.className = "step-lbl active"; l.style.color = "#256af4";
      if (g) g.style.opacity = "1";
    } else {
      c.className = "step-c idle";
      l.className = "step-lbl idle"; l.style.color = "";
      if (g) g.style.opacity = "0.45";
    }
  });
  // Lines
  const lines = {12: 2, 23: 3, 34: 4};
  for (const [key, step] of Object.entries(lines)) {
    const ln = document.getElementById(`ln${key}`);
    if (ln) ln.className = "step-line " + (active > step - 1 ? "done" : "idle");
  }
}

// ── Preview ───────────────────────────────────────────────────
async function preview() {
  const d = getData();
  if (!d.experiment_topic) {
    flash("Enter an Experiment Topic first.", true);
    highlight("experiment_topic"); return;
  }
  const btn = document.getElementById("btnPrev");
  btn.disabled = true;
  btn.innerHTML = '<span class="material-symbols-outlined spin" style="font-size:20px;">refresh</span>';

  try {
    const res = await fetch("/preview", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(d),
    });
    if (!res.ok) throw new Error(`Server error ${res.status}`);
    const json = await res.json();
    cachedContent = json.content;
    renderContent(json.content, json.topic);
    animSteps(3);
    switchTab("algorithm");
    flash(`Preview ready: "${json.topic}"`);
  } catch (err) {
    flash("Preview failed: " + err.message, true);
  } finally {
    btn.disabled = false;
    btn.innerHTML = '<span class="material-symbols-outlined" style="font-size:20px;">visibility</span>';
  }
}

// ── Render preview content ────────────────────────────────────
function renderContent(c, topic) {
  document.getElementById("emptyState").style.display = "none";

  // Algorithm
  document.getElementById("algoTitle").textContent = cap(topic) + " Algorithm";
  document.getElementById("algoAim").textContent   = c.aim;
  document.getElementById("algoBody").innerHTML = c.algorithm.map(([lbl, desc]) =>
    `<div style="display:flex;gap:10px;margin-bottom:7px;">
       <span style="color:#256af4;font-weight:700;min-width:65px;">${esc(lbl)}:</span>
       <span style="color:#cbd5e1;">${esc(desc)}</span>
     </div>`
  ).join("");
  document.getElementById("algoComp").innerHTML = esc(c.complexity).replace(/\n/g, "<br/>");

  // Code
  document.getElementById("codeBody").textContent = c.code;

  // Output
  document.getElementById("outputBody").textContent = c.output;

  // Errors
  document.getElementById("errorsBody").innerHTML = c.errors.map(([type, cause, fix]) =>
    `<div class="error-grid">
       <div><div class="err-head">Error Type</div><div class="err-type">${esc(type)}</div></div>
       <div><div class="err-head">Cause</div><div style="color:#cbd5e1;">${esc(cause)}</div></div>
       <div><div class="err-head">Fix</div><div class="err-fix">${esc(fix)}</div></div>
     </div>`
  ).join("");

  // Viva
  document.getElementById("vivaBody").innerHTML = c.viva.map(([q, a], i) =>
    `<div class="viva-card">
       <div class="viva-q"><span style="color:#256af4;font-family:'Courier New';font-size:13px;margin-right:6px;">Q${i+1}.</span>${esc(q)}</div>
       <div class="viva-a">${esc(a)}</div>
     </div>`
  ).join("");

  // Show active pane
  switchTab(activeTab === "algorithm" ? "algorithm" : activeTab);
}

// ── Tab switching ─────────────────────────────────────────────
function switchTab(name) {
  activeTab = name;
  document.querySelectorAll(".tab").forEach(btn => {
    btn.classList.toggle("on", btn.dataset.t === name);
  });
  document.querySelectorAll(".pane").forEach(p => p.classList.remove("show"));
  const pane = document.getElementById(`pane-${name}`);
  if (pane) pane.classList.add("show");
}

// ── Generate + Download ───────────────────────────────────────
async function generate() {
  const d = getData();
  if (!validate(d)) return;

  const btn = document.getElementById("btnGen");
  const pg  = showPg();
  btn.disabled = true;
  btn.innerHTML = '<span class="material-symbols-outlined spin" style="font-size:20px;">refresh</span> Generating…';

  try {
    const res = await fetch("/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(d),
    });
    if (!res.ok) {
      const txt = await res.text();
      throw new Error(txt || `Server ${res.status}`);
    }

    const blob = await res.blob();
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement("a");
    const safe = (d.experiment_topic || "lab_record").replace(/[^\w\- ]/g,"").trim().replace(/ /g,"_");
    a.href = url; a.download = `${safe}_lab_record.docx`;
    document.body.appendChild(a); a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);

    pg.done();
    animSteps(4);
    flash(`✅ "${a.download}" downloaded!`);

    // auto-preview if not already shown
    if (!cachedContent) preview();

  } catch (err) {
    pg.done();
    flash("Generation failed: " + err.message, true);
    console.error(err);
  } finally {
    btn.disabled = false;
    btn.innerHTML = '<span class="material-symbols-outlined" style="font-size:20px;">rocket_launch</span> Generate';
  }
}

// ── Copy helper ───────────────────────────────────────────────
async function copyEl(id) {
  const el = document.getElementById(id);
  if (!el) return;
  try {
    await navigator.clipboard.writeText(el.innerText || el.textContent);
    flash("Copied to clipboard!");
  } catch {
    flash("Copy failed.", true);
  }
}

// ── Toast ─────────────────────────────────────────────────────
let toastTmr;
function flash(msg, err = false) {
  document.getElementById("tOk").style.display  = "none";
  document.getElementById("tErr").style.display = "none";
  if (err) {
    document.getElementById("tErrMsg").textContent = msg;
    document.getElementById("tErr").style.display = "flex";
  } else {
    document.getElementById("tOkMsg").textContent = msg;
    document.getElementById("tOk").style.display = "flex";
  }
  if (toastTmr) clearTimeout(toastTmr);
  toastTmr = setTimeout(() => {
    document.getElementById("tOk").style.display  = "none";
    document.getElementById("tErr").style.display = "none";
  }, 3800);
}

// ── Helpers ───────────────────────────────────────────────────
function esc(s) {
  return String(s ?? "")
    .replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
}
function cap(s) {
  return s.replace(/\b\w/g, c => c.toUpperCase());
}

// ── Keyboard shortcuts ────────────────────────────────────────
document.addEventListener("keydown", e => {
  if (e.ctrlKey && e.key === "Enter") { e.preventDefault(); generate(); }
  if (e.ctrlKey && e.key === "p")     { e.preventDefault(); preview();  }
});

// ── Init ─────────────────────────────────────────────────────
(function() {
  const d = document.getElementById("date");
  if (d && !d.value) d.value = new Date().toISOString().split("T")[0];
  console.log("%c[LabRecordAI] Ready. Ctrl+Enter=Generate | Ctrl+P=Preview",
    "color:#256af4;font-size:12px;font-family:monospace");
})();
