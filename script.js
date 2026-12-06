// ===== settings =====
// Forms are delivered by FormSubmit (free, no account, no server).
// The first submission sends a one-time activation email to this address.
const PROJECT_EMAIL = "roimbeyachad@gmail.com";
const ENDPOINT = `https://formsubmit.co/ajax/${PROJECT_EMAIL}`;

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
    it.querySelector(".item-remove").hidden = items.length === 1;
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

function collectNamed(form) {
  const data = {};
  form.querySelectorAll("[name]").forEach((el) => {
    if (el.name === "_honey") return;
    const v = fieldValue(el);
    if (v) data[el.name] = v;
  });
  return data;
}

function validate(form) {
  let ok = true;
  form.querySelectorAll("[required]").forEach((el) => {
    const bad = el.type === "checkbox" ? !el.checked : !el.value.trim();
    el.classList.toggle("invalid", bad);
    if (bad && ok) { el.focus(); ok = false; }
  });
  return ok;
}

function mailtoFallback(subject, data) {
  const body = Object.entries(data).map(([k, v]) => `${k}: ${v}`).join("\n");
  return `mailto:${PROJECT_EMAIL}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body).slice(0, 1800)}`;
}

async function submit(form, subject, data) {
  const status = form.querySelector(".form-status");
  const btn = form.querySelector("button[type=submit]");
  status.className = "form-status";
  if (form.querySelector(".hp").value) return; // bot
  if (!validate(form)) { status.textContent = "נא למלא את שדות החובה המסומנים."; status.classList.add("err"); return; }

  btn.disabled = true;
  status.textContent = "שולח…";
  try {
    const res = await fetch(ENDPOINT, {
      method: "POST",
      headers: { "Content-Type": "application/json", Accept: "application/json" },
      body: JSON.stringify({ _subject: subject, _template: "table", _captcha: "false", ...data }),
    });
    const json = await res.json().catch(() => ({}));
    if (!res.ok || String(json.success) !== "true") throw new Error(json.message || res.status);
    status.textContent = "תודה! הטופס התקבל ונחזור אליך בהקדם 💙";
    status.classList.add("ok");
    form.reset();
    if (form.id === "donate-form") { itemsBox.replaceChildren(); addItem(); }
  } catch (err) {
    console.warn("form submit failed:", err);
    status.innerHTML = `לא הצלחנו לשלוח כרגע. אפשר <a href="${mailtoFallback(subject, data)}">לשלוח את הפרטים במייל</a> במקום.`;
    status.classList.add("err");
  } finally {
    btn.disabled = false;
  }
}

document.getElementById("donate-form").addEventListener("submit", (e) => {
  e.preventDefault();
  const form = e.currentTarget;
  const data = { ...collectNamed(form), ...collectItems() };
  submit(form, `תרומה חדשה – ${data["שם"] || ""} (${data["עיר"] || ""})`, data);
});

document.getElementById("need-form").addEventListener("submit", (e) => {
  e.preventDefault();
  const form = e.currentTarget;
  const data = collectNamed(form);
  submit(form, `בקשת משקפיים – ${data["שם"] || ""}`, data);
});

document.querySelectorAll("[required]").forEach((el) =>
  el.addEventListener("input", () => el.classList.remove("invalid")));

// ===== share buttons =====
const pageUrl = location.protocol.startsWith("http") ? location.href.split("#")[0] : "https://www.facebook.com/profile.php?id=100080477893807";
const shareText = "רואים ביחד – יש לכם משקפיים או ציוד ראייה שאתם כבר לא צריכים? תרמו אותם למי שצריך 👓💙";
document.getElementById("share-wa").href = `https://wa.me/?text=${encodeURIComponent(shareText + "\n" + pageUrl)}`;
document.getElementById("share-fb").href = `https://www.facebook.com/sharer/sharer.php?u=${encodeURIComponent(pageUrl)}`;
document.getElementById("share-copy").addEventListener("click", async (e) => {
  try { await navigator.clipboard.writeText(pageUrl); e.target.textContent = "הקישור הועתק ✓"; }
  catch { prompt("העתיקו את הקישור:", pageUrl); }
});
