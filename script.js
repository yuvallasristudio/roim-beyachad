// ===== settings =====
// APPS_SCRIPT_URL: the Google Apps Script web-app URL (see apps-script/SETUP.md).
// When set, forms are saved to the Google Sheet inventory (+ email alert).
// When empty, forms are emailed via FormSubmit (first use sends an activation email).
const APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbyGarXJ-HAufYfuebC5qzRftfs7ljlBhFZQaIIFirxrsRzVIG81Ziiqh7WguMAOiL0/exec";
const PROJECT_EMAIL = "roimbeyachad@gmail.com";
const FORMSUBMIT_URL = `https://formsubmit.co/ajax/${PROJECT_EMAIL}`;

const PAGE_LOADED_AT = Date.now();

// ===== mobile nav =====
const toggle = document.querySelector(".nav-toggle");
const nav = document.querySelector(".nav");
toggle.addEventListener("click", () => {
  const open = nav.classList.toggle("open");
  toggle.setAttribute("aria-expanded", open);
});
nav.addEventListener("click", (e) => { if (e.target.tagName === "A") nav.classList.remove("open"); });

// ===== prescription value lists =====
function range(from, to, step) {
  const out = [];
  const n = Math.round((to - from) / step);
  for (let i = 0; i <= n; i++) out.push(from + i * step);
  return out;
}
const fmt = (v) => (v > 0 ? "+" : v < 0 ? "−" : "") + Math.abs(v).toFixed(2);
const RANGES = {
  sph: range(8, -16, -0.25),
  cyl: range(0, -6, -0.25),
  add: range(0.75, 3.5, 0.25),
  reading: range(1, 4, 0.25),
};
function fillRanges(root) {
  root.querySelectorAll("select[data-range]").forEach((sel) => {
    const blank = new Option("—", "");
    sel.add(blank);
    RANGES[sel.dataset.range].forEach((v) => {
      const label = v === 0 ? "0.00" : fmt(v);
      sel.add(new Option(label, label.replace("−", "-")));
    });
    if (sel.dataset.range === "reading") sel.value = "+1.50";
  });
}

// ===== donation items =====
const itemsBox = document.getElementById("items");
const tplItem = document.getElementById("tpl-item");

function renderBody(item) {
  const type = item.querySelector(".item-type").value;
  const body = item.querySelector(".item-body");
  body.replaceChildren(document.getElementById(`tpl-${type}`).content.cloneNode(true));
  fillRanges(body);
  // table cells have no visible <label>, so give each control an accessible name
  body.querySelectorAll("table [data-label]").forEach((el) => {
    el.setAttribute("aria-label", el.dataset.label.replace(/^(ימין|שמאל) /, "עין $1, "));
  });
  const known = body.querySelector(".rx-known");
  if (known) {
    const rx = body.querySelector(".rx");
    known.addEventListener("change", () => rx.classList.toggle("hidden", known.value === "no"));
  }
}

function renumber() {
  const items = itemsBox.querySelectorAll(".item");
  items.forEach((it, i) => {
    it.querySelector(".item-title").textContent = `פריט ${i + 1}`;
    const rm = it.querySelector(".item-remove");
    rm.hidden = items.length === 1;
    rm.setAttribute("aria-label", `הסרת פריט ${i + 1}`);
  });
}

function addItem() {
  const node = tplItem.content.firstElementChild.cloneNode(true);
  node.querySelector(".item-type").addEventListener("change", () => renderBody(node));
  node.querySelector(".item-remove").addEventListener("click", () => { node.remove(); renumber(); });
  itemsBox.appendChild(node);
  renderBody(node);
  renumber();
}
document.getElementById("add-item").addEventListener("click", addItem);
addItem();

// ===== serialisation =====
function fieldValue(el) {
  if (el.type === "checkbox") return el.checked ? (el.value || "כן") : "";
  if (el.tagName === "SELECT") return el.value ? el.options[el.selectedIndex].text : "";
  return el.value.trim();
}

function collectItems() {
  const data = {};
  itemsBox.querySelectorAll(".item").forEach((item, i) => {
    const prefix = `פריט ${i + 1}`;
    const rxHidden = item.querySelector(".rx.hidden");
    item.querySelectorAll("[data-label]").forEach((el) => {
      if (rxHidden && rxHidden.contains(el)) return;
      const v = fieldValue(el);
      if (v) data[`${prefix} · ${el.dataset.label}`] = v;
    });
  });
  return data;
}

function collectItemsStructured() {
  return [...itemsBox.querySelectorAll(".item")].map((item) => {
    const typeSel = item.querySelector(".item-type");
    const rxHidden = item.querySelector(".rx.hidden");
    const fields = [];
    item.querySelectorAll(".item-body [data-label]").forEach((el) => {
      if (rxHidden && rxHidden.contains(el)) return;
      const v = fieldValue(el);
      if (v) fields.push([el.dataset.label, v]);
    });
    return { type: fieldValue(typeSel), fields };
  });
}

function collectNamed(form) {
  const data = {};
  form.querySelectorAll("[name]").forEach((el) => {
    if (el.name === "_honey") return;
    const v = fieldValue(el);
    if (!v) return;
    // several ticked checkboxes with the same name → one comma-separated value
    data[el.name] = el.type === "checkbox" && data[el.name] ? `${data[el.name]}, ${v}` : v;
  });
  return data;
}

// Returns the list of missing fields (empty = valid). Marks them, focuses and scrolls to the first one.
function validate(form) {
  const missing = [];
  let first = null;
  const nameOf = (el) => {
    if (el.name === "הסכמה") return "תיבת האישור";
    if (el.getAttribute("aria-label")) return el.getAttribute("aria-label");
    const label = el.closest("label");
    return label ? label.firstChild.textContent.replace("*", "").trim() : (el.dataset.label || el.name);
  };
  form.querySelectorAll("input, textarea, select").forEach((el) => {
    if (el.closest(".hp") || el.closest("fieldset.choices")) return;
    const empty = el.type === "checkbox" ? !el.checked : !el.value.trim();
    const bad = (el.required && empty) || (!empty && !el.checkValidity());
    if (!bad && !el.classList.contains("invalid")) return;
    el.classList.toggle("invalid", bad);
    el.setAttribute("aria-invalid", bad);
    if (bad) { missing.push(nameOf(el)); first = first || el; }
  });
  // checkbox groups (fieldset.choices): at least one must be ticked
  form.querySelectorAll("fieldset.choices").forEach((fs) => {
    const boxes = fs.querySelectorAll("input[type=checkbox]");
    const bad = ![...boxes].some((b) => b.checked);
    fs.classList.toggle("invalid", bad);
    boxes.forEach((b) => b.setAttribute("aria-invalid", bad));
    if (bad) { missing.push(fs.querySelector("legend").textContent.replace("*", "").trim()); first = first || boxes[0]; }
  });
  if (first) {
    first.scrollIntoView({ behavior: "smooth", block: "center" });
    first.focus({ preventScroll: true });
  }
  return missing;
}

function mailtoFallback(subject, data) {
  const body = Object.entries(data).map(([k, v]) => `${k}: ${v}`).join("\n");
  return `mailto:${PROJECT_EMAIL}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body).slice(0, 1800)}`;
}

async function send(subject, data, structured) {
  if (APPS_SCRIPT_URL) {
    // text/plain body avoids a CORS preflight, which Apps Script can't answer
    const res = await fetch(APPS_SCRIPT_URL, { method: "POST", body: JSON.stringify(structured) });
    const json = await res.json();
    if (!json.ok) { const e = new Error(json.error || "save failed"); e.server = json; throw e; }
    return;
  }
  const res = await fetch(FORMSUBMIT_URL, {
    method: "POST",
    headers: { "Content-Type": "application/json", Accept: "application/json" },
    body: JSON.stringify({ _subject: subject, _template: "table", _captcha: "false", ...data }),
  });
  const json = await res.json().catch(() => ({}));
  if (!res.ok || String(json.success) !== "true") throw new Error(json.message || res.status);
}

async function submit(form, subject, data, structured) {
  const status = form.querySelector(".form-status");
  const btn = form.querySelector("button[type=submit]");
  status.className = "form-status";
  if (form.querySelector(".hp input").value) return; // bot
  const missing = validate(form);
  if (missing.length) {
    status.textContent = `כדי לשלוח, צריך להשלים: ${missing.join(", ")}`;
    status.classList.add("err");
    return;
  }

  btn.disabled = true;
  status.textContent = "שולח…";
  try {
    await send(subject, data, structured);
    status.textContent = "תודה! הטופס התקבל ונחזור אליך בהקדם 💙";
    status.classList.add("ok");
    form.reset();
    if (form.id === "donate-form") { itemsBox.replaceChildren(); addItem(); }
  } catch (err) {
    console.warn("form submit failed:", err);
    if (err.server && err.server.error === "invalid") {
      status.textContent = `חלק מהפרטים לא תקינים${err.server.field ? ` (${err.server.field})` : ""}. נא לבדוק ולנסות שוב.`;
      status.classList.add("err");
      return;
    }
    if (err.server && err.server.error === "busy") {
      status.textContent = "יש עומס רגעי. נסו שוב בעוד כמה דקות, או כתבו לנו במייל.";
      status.classList.add("err");
      return;
    }
    status.innerHTML = `לא הצלחנו לשלוח כרגע. אפשר <a href="${mailtoFallback(subject, data)}">לשלוח את הפרטים במייל</a> במקום.`;
    status.classList.add("err");
  } finally {
    btn.disabled = false;
  }
}

document.getElementById("donate-form").addEventListener("submit", (e) => {
  e.preventDefault();
  const form = e.currentTarget;
  const donor = collectNamed(form);
  const data = { ...donor, ...collectItems() };
  const structured = { form: "donation", honey: form.querySelector(".hp input").value, elapsed: Date.now() - PAGE_LOADED_AT, donor, items: collectItemsStructured() };
  submit(form, `תרומה חדשה – ${data["שם"] || ""} (${data["עיר"] || ""})`, data, structured);
});

document.getElementById("need-form").addEventListener("submit", (e) => {
  e.preventDefault();
  const form = e.currentTarget;
  const data = collectNamed(form);
  const structured = { form: "request", honey: form.querySelector(".hp input").value, elapsed: Date.now() - PAGE_LOADED_AT, fields: data };
  submit(form, `בקשת משקפיים – ${data["שם"] || ""}`, data, structured);
});

document.getElementById("volunteer-form").addEventListener("submit", (e) => {
  e.preventDefault();
  const form = e.currentTarget;
  const data = collectNamed(form);
  const structured = { form: "volunteer", honey: form.querySelector(".hp input").value, elapsed: Date.now() - PAGE_LOADED_AT, fields: data };
  submit(form, `מתנדב/ת חדש/ה – ${data["שם"] || ""}`, data, structured);
});
document.querySelectorAll("fieldset.choices input").forEach((b) => b.addEventListener("change", () => {
  const fs = b.closest("fieldset");
  fs.classList.remove("invalid");
  fs.querySelectorAll("input").forEach((x) => x.removeAttribute("aria-invalid"));
}));

// clear the red error state as soon as the user fixes a field (works for dynamically added items too)
["input", "change"].forEach((evt) => document.addEventListener(evt, (e) => {
  const el = e.target;
  if (!el.classList || !el.classList.contains("invalid")) return;
  const empty = el.type === "checkbox" ? !el.checked : !el.value.trim();
  if ((el.required && empty) || (!empty && !el.checkValidity())) return;
  el.classList.remove("invalid");
  el.removeAttribute("aria-invalid");
}));

// ===== share buttons =====
const pageUrl = location.protocol.startsWith("http") ? location.href.split("#")[0] : "https://www.facebook.com/profile.php?id=100080477893807";
const shareText = "רואים ביחד – יש לכם משקפיים או ציוד ראייה שאתם כבר לא צריכים? תרמו אותם למי שצריך 👓💙";
document.getElementById("share-wa").href = `https://wa.me/?text=${encodeURIComponent(shareText + "\n" + pageUrl)}`;
document.getElementById("share-fb").href = `https://www.facebook.com/sharer/sharer.php?u=${encodeURIComponent(pageUrl)}`;
document.getElementById("share-copy").addEventListener("click", async (e) => {
  try { await navigator.clipboard.writeText(pageUrl); e.target.textContent = "הקישור הועתק ✓"; }
  catch { prompt("העתיקו את הקישור:", pageUrl); }
});
