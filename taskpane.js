/* Wortziele – Word-Add-in
 * Zählt, wie viele Wörter du schreibst (Zuwachs der Wortzahl im Dokument),
 * und speichert die Summen pro Tag lokal auf deinem Rechner.
 */
(function () {
  "use strict";

  const STORE_KEY = "wortziele:v1";
  const POLL_MS = 2000;
  const MONTHS = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"];
  const WEEKDAYS = ["So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"];
  const nf = new Intl.NumberFormat("de-DE");

  let inOffice = false;
  let docId = null;
  let view = "days";
  let metric = "words";
  let detailsTouched = false;

  /* ---------- Speicher ---------- */
  function defaults() {
    return {
      goals: { day: 500, week: 2500, month: 10000, timeDay: 60, timeWeek: 300, timeMonth: 1200 }, // Zeitziele in Minuten
      settings: { subtractDeletes: true, jumpLimit: 400 },
      days: {},   // "2026-12-14": 157
      docs: {},   // docId: { last: 1234 }
      active: {}, // "2026-12-14": Sekunden aktiver Zeit
    };
  }
  function load() {
    try {
      const raw = localStorage.getItem(STORE_KEY);
      if (raw) {
        const s = JSON.parse(raw), d = defaults();
        return {
          goals: Object.assign(d.goals, s.goals),
          settings: Object.assign(d.settings, s.settings),
          days: s.days || {},
          docs: s.docs || {},
          active: s.active || {},
        };
      }
    } catch (e) { /* ignorieren */ }
    return defaults();
  }
  function save(state) {
    try { localStorage.setItem(STORE_KEY, JSON.stringify(state)); } catch (e) { /* ignorieren */ }
  }
  let state = load();

  /* ---------- Datum ---------- */
  const pad = (n) => String(n).padStart(2, "0");
  const dayKey = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
  const startOfDay = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const startOfWeek = (d) => { const x = startOfDay(d); const wd = (x.getDay() + 6) % 7; return addDays(x, -wd); }; // Montag
  function isoWeek(d) {
    const x = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
    const day = x.getUTCDay() || 7;
    x.setUTCDate(x.getUTCDate() + 4 - day);
    const y0 = new Date(Date.UTC(x.getUTCFullYear(), 0, 1));
    return Math.ceil(((x - y0) / 86400000 + 1) / 7);
  }
  function sumRange(from, toExcl) {
    let s = 0;
    for (let d = new Date(from); d < toExcl; d = addDays(d, 1)) s += state.days[dayKey(d)] || 0;
    return s;
  }
  function sumActive(from, toExcl) {
    let s = 0;
    for (let d = new Date(from); d < toExcl; d = addDays(d, 1)) s += state.active[dayKey(d)] || 0;
    return s;
  }
  function fmtTime(sec, short) {
    const min = Math.floor(sec / 60);
    if (min < 60) return `${min} min`;
    const h = Math.floor(min / 60), m = min % 60;
    if (m === 0) return `${h} h`;
    return short ? `${h}:${pad(m)} h` : `${h} h ${pad(m)} min`;
  }

  /* ---------- Aktive Zeit ----------
   * Alle 15 Sekunden wird geprüft, ob es in diesen 15 Sekunden eine Aktivität gab
   * (Tippen, Löschen, Klicken/Markieren/Cursor bewegen im Dokument).
   * Wenn ja, zählen die 15 Sekunden als aktive Zeit. */
  const ACTIVE_WINDOW_MS = 15000;
  let lastActivity = 0;
  function markActive() { lastActivity = Date.now(); }
  function activeTick() {
    if (Date.now() - lastActivity > ACTIVE_WINDOW_MS) return;
    state = load();
    const k = dayKey(new Date());
    state.active[k] = (state.active[k] || 0) + ACTIVE_WINDOW_MS / 1000;
    save(state);
    render();
  }

  function totals() {
    const now = new Date(), today = startOfDay(now);
    const ws = startOfWeek(now);
    const ms = new Date(now.getFullYear(), now.getMonth(), 1);
    return {
      day: state.days[dayKey(today)] || 0,
      week: sumRange(ws, addDays(today, 1)),
      month: sumRange(ms, addDays(today, 1)),
    };
  }

  /* ---------- Wörter zählen ---------- */
  function countWords(text) {
    const m = text.match(/[\p{L}\p{N}]+(?:['’\-–.][\p{L}\p{N}]+)*/gu);
    return m ? m.length : 0;
  }

  function onCount(id, count) {
    state = load(); // frisch lesen, falls mehrere Word-Fenster offen sind
    const doc = state.docs[id];
    if (!doc) { // erstes Mal: nur Ausgangswert merken
      state.docs[id] = { last: count };
      save(state);
      return;
    }
    const delta = count - doc.last;
    doc.last = count;
    if (delta === 0) return;
    markActive();

    const lim = Number(state.settings.jumpLimit) || 0;
    if (lim > 0 && Math.abs(delta) > lim) {
      save(state);
      toast(`${delta > 0 ? "Einfügung" : "Löschung"} von ${nf.format(Math.abs(delta))} Wörtern nicht gezählt`);
      return;
    }
    if (delta < 0 && !state.settings.subtractDeletes) { save(state); return; }

    const k = dayKey(new Date());
    state.days[k] = Math.max(0, (state.days[k] || 0) + delta);
    save(state);
    render();
  }

  /* ---------- Word-Anbindung ---------- */
  function uuid() {
    return (crypto.randomUUID && crypto.randomUUID()) ||
      "id-" + Date.now().toString(36) + Math.random().toString(36).slice(2);
  }
  function getDocId() {
    const s = Office.context.document.settings;
    let id = s.get("wortziele.docId");
    if (!id) {
      id = uuid();
      s.set("wortziele.docId", id);
      s.saveAsync(() => {});
    }
    return id;
  }
  async function poll() {
    try {
      await Word.run(async (ctx) => {
        const body = ctx.document.body;
        body.load("text");
        await ctx.sync();
        onCount(docId, countWords(body.text));
      });
      setStatus("live", "Zählt mit");
    } catch (e) {
      setStatus("err", "Fehler beim Lesen: " + (e && e.message));
    }
  }
  function setStatus(cls, title) {
    const el = document.getElementById("status");
    el.className = "status " + cls;
    el.title = title;
  }

  /* ---------- Ringe ---------- */
  function ring(el, value, goal, label, big) {
    const size = 120, sw = big ? 11 : 10, r = (size - sw) / 2 - 1, c = 2 * Math.PI * r;
    const p = goal > 0 ? Math.min(value / goal, 1) : 0;
    const done = goal > 0 && value >= goal;
    el.classList.add("ring");
    el.classList.toggle("done", done);
    el.innerHTML = `
      <svg viewBox="0 0 ${size} ${size}" role="img" aria-label="${label}: ${value} von ${goal} Wörtern${done ? ", Ziel erreicht" : ""}">
        <circle class="track" cx="60" cy="60" r="${r}" fill="none" stroke-width="${sw}"/>
        <circle class="bar" cx="60" cy="60" r="${r}" fill="none" stroke-width="${sw}" stroke-linecap="round"
          stroke-dasharray="${c}" stroke-dashoffset="${c * (1 - p)}" transform="rotate(-90 60 60)"
          ${p === 0 ? 'stroke-opacity="0"' : ""}/>
        <text class="lbl" x="60" y="${big ? 38 : 40}" text-anchor="middle" font-size="${big ? 10 : 11}">${done ? "✓ " : ""}${label}</text>
        <text class="num" x="60" y="${big ? 66 : 68}" text-anchor="middle" font-size="${big ? 24 : 20}">${nf.format(value)}</text>
        <text class="goal" x="60" y="${big ? 84 : 86}" text-anchor="middle" font-size="${big ? 11 : 12}">/ ${nf.format(goal)}</text>
      </svg>`;
  }

  /* ---------- Verlauf ---------- */
  function seriesFor(v) {
    const now = new Date(), today = startOfDay(now), out = [];
    if (v === "days") {
      for (let i = 13; i >= 0; i--) {
        const d = addDays(today, -i);
        const name = i === 0 ? "Heute" : i === 1 ? "Gestern" : i === 2 ? "Vorgestern" : `${WEEKDAYS[d.getDay()]} ${d.getDate()}.`;
        out.push({ label: name, short: i === 0 ? "Heute" : `${d.getDate()}.`, value: state.days[dayKey(d)] || 0, goal: state.goals.day, current: i === 0 });
      }
    } else if (v === "weeks") {
      const ws = startOfWeek(now);
      for (let i = 7; i >= 0; i--) {
        const s = addDays(ws, -7 * i), e = addDays(s, 7);
        const name = i === 0 ? "Diese Woche" : i === 1 ? "Letzte Woche" : `KW ${isoWeek(s)}`;
        out.push({ label: `${name} (${s.getDate()}.${s.getMonth() + 1}.–${addDays(e, -1).getDate()}.${addDays(e, -1).getMonth() + 1}.)`,
          short: `KW ${isoWeek(s)}`, value: sumRange(s, e), goal: state.goals.week, current: i === 0 });
      }
    } else {
      for (let i = 5; i >= 0; i--) {
        const s = new Date(now.getFullYear(), now.getMonth() - i, 1);
        const e = new Date(s.getFullYear(), s.getMonth() + 1, 1);
        out.push({ label: `${MONTHS[s.getMonth()]} ${s.getFullYear()}`, short: MONTHS[s.getMonth()],
          value: sumRange(s, e), goal: state.goals.month, current: i === 0 });
      }
    }
    return out;
  }

  function niceMax(v) {
    if (v <= 0) return 100;
    const p = Math.pow(10, Math.floor(Math.log10(v))), n = v / p;
    return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p;
  }

  function timeSeriesFor(v) {
    // gleiche Zeiträume wie bei den Wörtern, aber aktive Minuten, ohne Ziel
    const now = new Date(), today = startOfDay(now);
    const ranges = [];
    if (v === "days") for (let i = 13; i >= 0; i--) { const d = addDays(today, -i); ranges.push([d, addDays(d, 1)]); }
    else if (v === "weeks") { const ws = startOfWeek(now); for (let i = 7; i >= 0; i--) { const s = addDays(ws, -7 * i); ranges.push([s, addDays(s, 7)]); } }
    else for (let i = 5; i >= 0; i--) { const s = new Date(now.getFullYear(), now.getMonth() - i, 1); ranges.push([s, new Date(s.getFullYear(), s.getMonth() + 1, 1)]); }
    const g = v === "days" ? state.goals.timeDay : v === "weeks" ? state.goals.timeWeek : state.goals.timeMonth;
    return seriesFor(v).map((d, i) => Object.assign({}, d, { value: Math.round(sumActive(ranges[i][0], ranges[i][1]) / 60), goal: g || 0 }));
  }

  function renderChart() {
    const el = document.getElementById("chart");
    const isTime = metric === "time";
    const unit = isTime ? "min aktiv" : "Wörter";
    const data = isTime ? timeSeriesFor(view) : seriesFor(view);
    const W = Math.max(el.clientWidth || 260, 200), H = Math.round(Math.min(Math.max(W * 0.55, 150), 240));
    const m = { t: 16, r: 8, b: 22, l: 36 };
    const iw = W - m.l - m.r, ih = H - m.t - m.b;
    const goal = data[0].goal;
    const yMax = niceMax(Math.max(goal, ...data.map((d) => d.value)) * 1.05);
    const y = (v) => m.t + ih - (v / yMax) * ih;
    const slot = iw / data.length, gap = Math.max(2, slot * 0.25), bw = slot - gap;
    const ticks = [0, yMax / 2, yMax];
    const showEvery = slot < 26 ? 2 : 1;

    let s = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Geschriebene Wörter">`;
    ticks.forEach((t) => {
      s += `<line class="gridline" x1="${m.l}" x2="${W - m.r}" y1="${y(t)}" y2="${y(t)}"/>`;
      s += `<text class="axis-label" x="${m.l - 6}" y="${y(t) + 3}" text-anchor="end">${nf.format(t)}</text>`;
    });
    data.forEach((d, i) => {
      const x = m.l + i * slot + gap / 2, top = y(d.value), h = m.t + ih - top;
      const done = d.goal > 0 && d.value >= d.goal;
      const rr = Math.min(4, bw / 2, h);
      const path = h <= 0 ? "" :
        `M${x},${m.t + ih} V${top + rr} Q${x},${top} ${x + rr},${top} H${x + bw - rr} Q${x + bw},${top} ${x + bw},${top + rr} V${m.t + ih} Z`;
      s += `<g data-i="${i}">`;
      s += `<path class="bar-rect${done ? " done" : ""}" d="${path}"/>`;
      s += `<rect class="hit" x="${m.l + i * slot}" y="${m.t}" width="${slot}" height="${ih + m.b}"/>`;
      s += `</g>`;
      if (d.current && d.value > 0) s += `<text class="val" x="${x + bw / 2}" y="${top - 4}" text-anchor="middle">${nf.format(d.value)}</text>`;
      if ((data.length - 1 - i) % showEvery === 0)
        s += `<text class="axis-label" x="${x + bw / 2}" y="${H - 6}" text-anchor="middle"${d.current ? ' font-weight="600"' : ""}>${d.short}</text>`;
    });
    if (goal > 0) {
      s += `<line class="goal-line" x1="${m.l}" x2="${W - m.r}" y1="${y(goal)}" y2="${y(goal)}"/>`;
      s += `<text class="goal-label" x="${m.l + 2}" y="${y(goal) - 4}" text-anchor="start">Ziel ${isTime ? fmtTime(goal * 60) : nf.format(goal)}</text>`;
    }
    s += `</svg><div class="legend">${isTime ? "<span>Aktive Minuten</span>" : ""}<span><i style="background:var(--progress)"></i>unter Ziel</span><span><i style="background:var(--good)"></i>✓ Ziel erreicht</span></div>`;
    el.innerHTML = s;

    // Tooltip
    const tip = document.getElementById("tooltip");
    el.querySelectorAll("g[data-i]").forEach((g) => {
      const d = data[+g.dataset.i];
      g.addEventListener("mousemove", (ev) => {
        const pct = d.goal > 0 ? Math.round((d.value / d.goal) * 100) : 0;
        tip.innerHTML = isTime ? `<b>${d.label}</b><br>${fmtTime(d.value * 60)} aktiv${d.goal > 0 ? ` · ${pct} % vom Ziel` : ""}`
          : `<b>${d.label}</b><br>${nf.format(d.value)} Wörter · ${pct} % vom Ziel`;
        tip.hidden = false;
        const tw = tip.offsetWidth;
        tip.style.left = Math.min(ev.clientX + 10, window.innerWidth - tw - 6) + "px";
        tip.style.top = ev.clientY - 42 + "px";
      });
      g.addEventListener("mouseleave", () => { tip.hidden = true; });
    });

    // Tabelle
    document.getElementById("table").innerHTML =
      (isTime ? `<tr><th>Zeitraum</th><th class="n">Aktive Zeit</th><th class="n">Ziel</th></tr>` +
        data.slice().reverse().map((d) => `<tr><td>${d.label}</td><td class="n">${fmtTime(d.value * 60)}</td><td class="n">${d.goal > 0 && d.value >= d.goal ? "✓" : fmtTime(d.goal * 60)}</td></tr>`).join("")
      : `<tr><th>Zeitraum</th><th class="n">Wörter</th><th class="n">Ziel</th></tr>` +
        data.slice().reverse().map((d) =>
          `<tr><td>${d.label}</td><td class="n">${nf.format(d.value)}</td><td class="n">${d.goal > 0 && d.value >= d.goal ? "✓" : nf.format(d.goal)}</td></tr>`).join(""));
  }

  function render() {
    const t = totals();
    ring(document.getElementById("ring-day"), t.day, state.goals.day, "Heute", true);
    ring(document.getElementById("ring-week"), t.week, state.goals.week, "Woche", false);
    ring(document.getElementById("ring-month"), t.month, state.goals.month, "Monat", false);
    const now = new Date(), today = startOfDay(now), tomorrow = addDays(today, 1);
    timeTile("time-day", "Heute", state.active[dayKey(today)] || 0, state.goals.timeDay);
    timeTile("time-week", "Woche", sumActive(startOfWeek(now), tomorrow), state.goals.timeWeek);
    timeTile("time-month", "Monat", sumActive(new Date(now.getFullYear(), now.getMonth(), 1), tomorrow), state.goals.timeMonth);
    if (document.getElementById("details").open) renderChart();
  }

  function timeTile(id, label, sec, goalMin) {
    const el = document.getElementById(id);
    const goalSec = (goalMin || 0) * 60;
    const done = goalSec > 0 && sec >= goalSec;
    const p = goalSec > 0 ? Math.min(sec / goalSec, 1) : 0;
    el.className = "tile" + (done ? " done" : "");
    el.innerHTML = `<span>${done ? "✓ " : ""}${label}</span><b>${fmtTime(sec, true)}</b>` +
      (goalSec > 0 ? `<small>/ ${fmtTime(goalSec, true)}</small><div class="mini"><i style="width:${p * 100}%"></i></div>` : "");
  }

  let toastTimer;
  function toast(msg) {
    const el = document.getElementById("toast");
    el.textContent = msg; el.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { el.hidden = true; }, 4000);
  }

  /* ---------- Einstellungen ---------- */
  function fillForm() {
    const f = document.getElementById("goals-form");
    f.day.value = state.goals.day; f.week.value = state.goals.week; f.month.value = state.goals.month;
    f.timeDay.value = state.goals.timeDay; f.timeWeek.value = state.goals.timeWeek; f.timeMonth.value = state.goals.timeMonth;
    f.subtractDeletes.checked = !!state.settings.subtractDeletes;
    f.jumpLimit.value = state.settings.jumpLimit;
    if (inOffice) f.autostart.checked = !!Office.context.document.settings.get("Office.AutoShowTaskpaneWithDocument");
    document.getElementById("fix-today").value = state.days[dayKey(new Date())] || 0;
  }

  function wireUI() {
    const f = document.getElementById("goals-form");
    f.addEventListener("submit", (e) => {
      e.preventDefault();
      state = load();
      state.goals = { day: +f.day.value || 0, week: +f.week.value || 0, month: +f.month.value || 0,
        timeDay: +f.timeDay.value || 0, timeWeek: +f.timeWeek.value || 0, timeMonth: +f.timeMonth.value || 0 };
      state.settings.subtractDeletes = f.subtractDeletes.checked;
      state.settings.jumpLimit = +f.jumpLimit.value || 0;
      save(state);
      if (inOffice) {
        const s = Office.context.document.settings;
        s.set("Office.AutoShowTaskpaneWithDocument", f.autostart.checked);
        s.saveAsync(() => {});
      }
      toast("Gespeichert");
      render();
    });

    document.getElementById("fix-today-btn").addEventListener("click", () => {
      state = load();
      state.days[dayKey(new Date())] = Math.max(0, +document.getElementById("fix-today").value || 0);
      save(state); render(); toast("Heutiger Wert angepasst");
    });

    document.getElementById("export-btn").addEventListener("click", () => {
      const blob = new Blob([JSON.stringify(load(), null, 2)], { type: "application/json" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = `wortziele-${dayKey(new Date())}.json`;
      a.click();
    });
    document.getElementById("import-file").addEventListener("change", async (e) => {
      const file = e.target.files[0]; if (!file) return;
      try {
        const data = JSON.parse(await file.text());
        if (!data.days) throw new Error("kein Wortziele-Backup");
        state = load();
        Object.assign(state.goals, data.goals || {});
        Object.assign(state.settings, data.settings || {});
        for (const [k, v] of Object.entries(data.days)) state.days[k] = Math.max(state.days[k] || 0, v);
        for (const [k, v] of Object.entries(data.active || {})) state.active[k] = Math.max(state.active[k] || 0, v);
        save(state); fillForm(); render(); toast("Sicherung geladen");
      } catch (err) { toast("Datei konnte nicht gelesen werden"); }
    });

    document.querySelectorAll(".tabs.view button").forEach((b) =>
      b.addEventListener("click", () => {
        view = b.dataset.view;
        document.querySelectorAll(".tabs.view button").forEach((x) => x.setAttribute("aria-selected", x === b));
        renderChart();
      }));
    document.querySelectorAll(".tabs.metric button").forEach((b) =>
      b.addEventListener("click", () => {
        metric = b.dataset.metric;
        document.querySelectorAll(".tabs.metric button").forEach((x) => x.setAttribute("aria-selected", x === b));
        renderChart();
      }));
    setInterval(activeTick, ACTIVE_WINDOW_MS);

    const details = document.getElementById("details");
    details.addEventListener("toggle", () => { if (details.open) renderChart(); });
    details.querySelector("summary").addEventListener("click", () => { detailsTouched = true; });

    // Breiterer Seitenbereich -> Verlauf automatisch aufklappen
    const onResize = () => {
      if (!detailsTouched) details.open = window.innerWidth >= 520;
      if (details.open) renderChart();
    };
    window.addEventListener("resize", onResize);
    onResize();

    // Andere Word-Fenster haben gespeichert
    window.addEventListener("storage", (e) => { if (e.key === STORE_KEY) { state = load(); render(); } });
    // Tageswechsel um Mitternacht
    setInterval(render, 60000);
  }

  /* ---------- Testmodus im Browser ---------- */
  function startDemo() {
    document.getElementById("demo").hidden = false;
    document.getElementById("autostart-row").hidden = true;
    setStatus("", "Testmodus – nicht in Word");
    const ta = document.getElementById("demo-text");
    onCount("demo", countWords(ta.value));
    ta.addEventListener("input", () => onCount("demo", countWords(ta.value)));
    ["keyup", "click", "select", "scroll"].forEach((ev) => ta.addEventListener(ev, markActive));
  }

  /* ---------- Start ---------- */
  function start(info) {
    inOffice = !!(info && info.host === Office.HostType.Word);
    wireUI();
    fillForm();
    render();
    if (inOffice) {
      docId = getDocId();
      // Klicken, Markieren und Cursorbewegungen im Dokument zählen als Aktivität
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, markActive);
      poll();
      setInterval(poll, POLL_MS);
    } else {
      startDemo();
    }
  }

  if (window.Office && Office.onReady) Office.onReady(start);
  else document.addEventListener("DOMContentLoaded", () => start(null));
})();
