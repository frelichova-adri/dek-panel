/* DEK Panel – okno nastavení (otevírá ho panel přes Office Dialog API).
   Vlevo náhled panelu (sekce → řádky → tlačítka) s přesouváním, vpravo editor vybrané sekce / tlačítka.
   Okno samo do Outlooku neukládá (dialog nemá přístup k nastavení doplňku) – pošle konfiguraci panelu
   a ten ji uloží. Otevřené mimo Outlook (?standalone=1) ukládá do prohlížeče. */

(function () {
  "use strict";

  const $ = id => document.getElementById(id);
  const esc = s => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const chars = s => [...String(s || "")].length;

  let cfg = null;
  let sel = null;            // { kind: "section" | "button", sid, rid, bid }
  let dirty = false, showErrors = false, closeArmed = false;
  let undoSnap = null;
  let standalone = new URLSearchParams(location.search).get("standalone") === "1";
  let toParent = null;
  let categories = null;     // kategorie uživatele z Outlooku [{ name, color }], null = nejsou k dispozici

  /* ================================================================ start */

  function start() {
    if (standalone || !window.Office || !Office.context || !Office.context.ui || !Office.context.ui.messageParent) {
      standalone = true;
      init({ config: loadConfig() });
      return;
    }
    toParent = s => Office.context.ui.messageParent(s);
    const receive = msgReceiver((type, payload) => {
      if (type === "init") init(payload);
      else if (type === "saved") onSaved(payload);
    });
    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, arg => receive(arg.message));
    sendMsg(toParent, "ready", {});
  }

  if (window.Office && Office.onReady) Office.onReady(start); else start();
  setTimeout(() => {   // pojistka, kdyby panel neodpověděl
    if (!cfg) $("loading").textContent = "Panel neodpovídá. Zavřete toto okno a otevřete Nastavení v panelu znovu.";
  }, 8000);

  function init(state) {
    if (cfg) return;
    cfg = withIds(state.config);
    categories = Array.isArray(state.categories) && state.categories.length ? state.categories : null;
    $("loading").hidden = true;
    initTabs();
    initBackup();
    $("addSection").onclick = () => {
      const s = { id: newId("s"), title: "Nová sekce", open: true, rows: [{ id: newId("r"), buttons: [emptyButton(), emptyButton()] }] };
      cfg.sections.push(s);
      select({ kind: "section", sid: s.id });
      markDirty();
    };
    $("btnSave").onclick = save;
    $("btnClose").onclick = close;
    showTab("panel");
    const first = cfg.sections[0];
    if (first && first.rows[0]) select({ kind: "button", sid: first.id, rid: first.rows[0].id, bid: first.rows[0].buttons[0].id });
    else renderAll();
    updateSize();
  }

  /* ================================================================ záložky */

  function initTabs() {
    document.querySelectorAll(".tab").forEach(t => { t.onclick = () => showTab(t.dataset.tab); });
  }
  function showTab(name) {
    document.querySelectorAll(".tab").forEach(t => t.classList.toggle("active", t.dataset.tab === name));
    ["panel", "zaloha"].forEach(n => { $("tab-" + n).hidden = n !== name; });
    if (name === "zaloha") updateSize();
  }

  /* ================================================================ hledání v konfiguraci */

  function findSection(sid) { return cfg.sections.find(s => s.id === sid); }
  function findRow(rid) {
    for (const s of cfg.sections) { const r = s.rows.find(x => x.id === rid); if (r) return { s, r }; }
    return null;
  }
  function findButton(bid) {
    for (const s of cfg.sections) for (const r of s.rows) { const b = r.buttons.find(x => x.id === bid); if (b) return { s, r, b }; }
    return null;
  }

  function select(s) { sel = s; renderAll(); }

  function markDirty() {
    dirty = true; closeArmed = false;
    setState("Neuloženo", "");
    updateSize();
  }

  function setState(text, cls, undo) {
    const el = $("state");
    el.className = "state " + (cls || "");
    el.textContent = text;
    if (undo) {
      const a = document.createElement("button");
      a.className = "linkbtn";
      a.textContent = "Vrátit zpět";
      a.onclick = () => {
        if (!undoSnap) return;
        cfg = undoSnap.cfg; sel = undoSnap.sel; undoSnap = null;
        renderAll(); markDirty();
      };
      el.append(" ", a);
    }
  }

  /* Snímek pro „Vrátit zpět“ před mazáním. */
  function snapshot() { undoSnap = { cfg: JSON.parse(JSON.stringify(cfg)), sel: sel && Object.assign({}, sel) }; }

  /* ================================================================ levá část – náhled panelu */

  function renderAll() { renderTree(); renderEditor(); }

  function renderTree() {
    const tree = $("tree");
    tree.innerHTML = "";
    if (!cfg.sections.length) tree.innerHTML = '<p class="muted pad">Panel je prázdný – přidejte sekci.</p>';
    cfg.sections.forEach((s, si) => {
      const sec = document.createElement("div");
      sec.className = "tsec" + (sel && sel.kind === "section" && sel.sid === s.id ? " sel" : "");

      const head = document.createElement("div");
      head.className = "tsec-head";
      const title = document.createElement("button");
      title.className = "tsec-title";
      title.innerHTML = '<span class="chev">›</span>' + esc(s.title || "(bez názvu)");
      title.title = "Upravit sekci";
      title.onclick = () => select({ kind: "section", sid: s.id });
      head.appendChild(title);
      head.appendChild(tools([
        ["↑", "Sekci nahoru", si === 0, () => { move(cfg.sections, si, -1); markDirty(); renderAll(); }],
        ["↓", "Sekci dolů", si === cfg.sections.length - 1, () => { move(cfg.sections, si, 1); markDirty(); renderAll(); }],
        ["✕", "Smazat sekci", false, () => {
          snapshot();
          cfg.sections.splice(si, 1);
          if (sel && sel.sid === s.id) sel = null;
          markDirty(); renderAll();
          setState("Sekce „" + s.title + "“ smazána.", "", true);
        }],
      ]));
      sec.appendChild(head);

      s.rows.forEach((r, ri) => sec.appendChild(renderRow(s, si, r, ri)));

      const add = document.createElement("button");
      add.className = "addrow linkbtn";
      add.textContent = "+ Přidat řádek";
      add.onclick = () => addRow(s);
      sec.appendChild(add);
      tree.appendChild(sec);
    });
  }

  function renderRow(s, si, r, ri) {
    const row = document.createElement("div");
    row.className = "trow";
    const grid = document.createElement("div");
    grid.className = "brow cols" + r.buttons.length;
    r.buttons.forEach(b => {
      const el = document.createElement("button");
      const errs = buttonErrors(b, r.buttons.length);
      el.className = "pbtn" + labelClasses(b) +
        (sel && sel.bid === b.id ? " selb" : "") + (showErrors && errs.length ? " errb" : "") +
        (!b.actions.length && !b.label.text && !b.label.icon ? " emptyb" : "");
      if (b.label.mode === "icon" && b.label.icon) el.innerHTML = iconSvg(b.label.icon);
      else el.textContent = b.label.mode === "text" && b.label.text ? b.label.text : "＋";
      el.title = b.tip || "Upravit tlačítko";
      el.onclick = () => select({ kind: "button", sid: s.id, rid: r.id, bid: b.id });
      grid.appendChild(el);
    });
    row.appendChild(grid);

    const t = document.createElement("div");
    t.className = "trow-tools";
    const colsSel = document.createElement("select");
    colsSel.title = "Počet tlačítek v řádku";
    for (let n = 1; n <= MAX_COLS; n++) colsSel.add(new Option(n + "×", n));
    colsSel.value = r.buttons.length;
    colsSel.onchange = () => setCols(r, Number(colsSel.value));
    t.appendChild(colsSel);
    const lastSec = si === cfg.sections.length - 1;
    t.appendChild(tools([
      ["↑", "Řádek nahoru (z prvního řádku do předchozí sekce)", si === 0 && ri === 0, () => moveRow(s, si, ri, -1)],
      ["↓", "Řádek dolů (z posledního řádku do další sekce)", lastSec && ri === s.rows.length - 1, () => moveRow(s, si, ri, 1)],
      ["✕", "Smazat řádek", false, () => {
        snapshot();
        s.rows.splice(ri, 1);
        if (sel && sel.rid === r.id) sel = { kind: "section", sid: s.id };
        markDirty(); renderAll();
        setState("Řádek smazán.", "", true);
      }],
    ]));
    row.appendChild(t);
    return row;
  }

  function tools(list) {
    const w = document.createElement("span");
    w.className = "tools";
    for (const [txt, title, disabled, fn] of list) {
      const b = document.createElement("button");
      b.className = "tool"; b.textContent = txt; b.title = title; b.setAttribute("aria-label", title);
      b.disabled = !!disabled;
      b.onclick = e => { e.stopPropagation(); fn(); };
      w.appendChild(b);
    }
    return w;
  }

  function move(arr, i, d) { const j = i + d; if (j < 0 || j >= arr.length) return; [arr[i], arr[j]] = [arr[j], arr[i]]; }

  function moveRow(s, si, ri, d) {
    const r = s.rows[ri];
    const j = ri + d;
    if (j >= 0 && j < s.rows.length) move(s.rows, ri, d);
    else {
      const other = cfg.sections[si + d];
      if (!other) return;
      s.rows.splice(ri, 1);
      if (d < 0) other.rows.push(r); else other.rows.unshift(r);
      other.open = true;
      if (sel && sel.rid === r.id) sel.sid = other.id;
    }
    markDirty(); renderAll();
  }

  function addRow(s) {
    const r = { id: newId("r"), buttons: [emptyButton(), emptyButton(), emptyButton()] };
    s.rows.push(r);
    select({ kind: "button", sid: s.id, rid: r.id, bid: r.buttons[0].id });
    markDirty();
  }

  function setCols(r, n) {
    if (n === r.buttons.length) return;
    if (n > r.buttons.length) { while (r.buttons.length < n) r.buttons.push(emptyButton()); markDirty(); renderAll(); return; }
    const removed = r.buttons.slice(n);
    const lost = removed.filter(b => b.actions.length || b.label.text || b.label.icon);
    if (lost.length) snapshot();
    r.buttons = r.buttons.slice(0, n);
    if (sel && removed.some(b => b.id === sel.bid)) sel.bid = r.buttons[r.buttons.length - 1].id;
    markDirty(); renderAll();
    if (lost.length) setState("Odebráno tlačítek s obsahem: " + lost.length + ".", "", true);
  }

  /* ================================================================ pravá část – editor */

  function renderEditor() {
    const ed = $("editor");
    ed.innerHTML = "";
    if (!sel) { ed.innerHTML = '<div class="hintbox"><p>Vyberte vlevo tlačítko nebo název sekce.</p><p class="muted">Nový řádek přidáte odkazem <b>+ Přidat řádek</b> pod sekcí, počet tlačítek v řádku změníte výběrem <b>1× – 5×</b>.</p></div>'; return; }
    if (sel.kind === "section") return renderSectionEditor(ed);
    const f = findButton(sel.bid);
    if (!f) { sel = null; return renderEditor(); }
    renderButtonEditor(ed, f.s, f.r, f.b);
  }

  function renderSectionEditor(ed) {
    const s = findSection(sel.sid);
    if (!s) { sel = null; return renderEditor(); }
    ed.innerHTML = `
      <h2>Sekce</h2>
      <label class="flabel" for="secTitle">Název sekce</label>
      <input id="secTitle" type="text" maxlength="40" value="${esc(s.title)}">
      <label class="chk big"><input id="secOpen" type="checkbox" ${s.open ? "checked" : ""}> Ve výchozím stavu rozbalená</label>
      <p class="muted small">Řádků: ${s.rows.length}, tlačítek: ${s.rows.reduce((n, r) => n + r.buttons.length, 0)}</p>
      <div class="btns"><button id="secAddRow" class="primary">+ Přidat řádek</button></div>`;
    $("secTitle").oninput = e => { s.title = e.target.value; markDirty(); renderTree(); };
    $("secOpen").onchange = e => { s.open = e.target.checked; markDirty(); };
    $("secAddRow").onclick = () => addRow(s);
    $("secTitle").focus();
  }

  function renderButtonEditor(ed, s, r, b) {
    const cols = r.buttons.length;
    const bi = r.buttons.indexOf(b);
    const max = LABEL_MAX[cols];
    const mode = buttonMode(b);
    const errs = showErrors ? buttonErrors(b, cols) : [];

    ed.innerHTML = `
      <div class="ehead">
        <h2>Tlačítko ${bi + 1} z ${cols} <span class="muted small">· ${esc(s.title)}</span></h2>
        <span class="tools" id="btnTools"></span>
      </div>
      ${errs.length ? '<div class="errlist">' + errs.map(e => "<div>• " + esc(e) + "</div>").join("") + "</div>" : ""}

      <div class="step"><span class="num">1</span><div class="stepbody">
        <div class="steptitle">Popisek tlačítka</div>
        <div class="seg">
          <label><input type="radio" name="lmode" value="text" ${b.label.mode === "text" ? "checked" : ""}> Text</label>
          <label><input type="radio" name="lmode" value="icon" ${b.label.mode === "icon" ? "checked" : ""}> Ikona</label>
        </div>
        <div id="labelText" ${b.label.mode === "text" ? "" : "hidden"}>
          <div class="counted"><input id="lText" type="text" maxlength="${max}" value="${esc(b.label.text)}" placeholder="Text na tlačítku">
          <span id="lCount" class="count"></span></div>
          <p class="muted small">Maximum se řídí šířkou tlačítka: v řádku s ${cols} tlačítky se vejde ${max} znaků.</p>
        </div>
        <div id="labelIcon" class="icongrid" ${b.label.mode === "icon" ? "" : "hidden"}></div>
        <div class="row2 lstyle">
          <label class="chk"><input id="lBold" type="checkbox" ${b.bold ? "checked" : ""}> <b>Tučně</b></label>
          <label class="chk"><input id="lItalic" type="checkbox" ${b.italic ? "checked" : ""}> <i>Kurzíva</i></label>
          <label class="chk"><input id="lUnder" type="checkbox" ${b.underline ? "checked" : ""}> <u>Podtržení</u></label>
          <label class="chk">Barva textu
            <select id="lColor">
              <option value="">výchozí</option><option value="green">zelená</option>
              <option value="red">červená</option><option value="accent">barva Atelieru</option>
            </select></label>
        </div>
        <label class="flabel" for="lTip">Popis po najetí myší <span class="muted">(nepovinné)</span></label>
        <input id="lTip" type="text" maxlength="120" value="${esc(b.tip)}" placeholder="Např. Přepošle e-mail na fakturace@…">
      </div></div>

      <div class="step"><span class="num">2</span><div class="stepbody">
        <div class="steptitle">Akce <span class="mode ${mode}">${mode === "both" ? "funguje i při čtení zprávy" : mode === "compose" ? "jen v rozepsané zprávě" : ""}</span></div>
        <div id="actions"></div>
        <button id="addAction" class="linkbtn">Přidat další akci</button>
        <p class="muted small">Akce se provedou postupně shora dolů. Kombinujete-li mazání řádků s vložením textu, dejte <b>Vložit text</b> jako první.</p>
      </div></div>`;

    /* nástroje tlačítka */
    $("btnTools").appendChild(tools([
      ["←", "Posunout doleva", bi === 0, () => { move(r.buttons, bi, -1); markDirty(); renderAll(); }],
      ["→", "Posunout doprava", bi === cols - 1, () => { move(r.buttons, bi, 1); markDirty(); renderAll(); }],
      ["✕", "Odebrat tlačítko (řádek se zúží)", false, () => {
        snapshot();
        r.buttons.splice(bi, 1);
        if (!r.buttons.length) { s.rows.splice(s.rows.indexOf(r), 1); sel = { kind: "section", sid: s.id }; }
        else sel.bid = r.buttons[Math.min(bi, r.buttons.length - 1)].id;
        markDirty(); renderAll();
        setState("Tlačítko odebráno.", "", true);
      }],
    ]));

    /* popisek */
    document.querySelectorAll('input[name="lmode"]').forEach(x => {
      x.onchange = () => { b.label.mode = x.value; markDirty(); renderAll(); };
    });
    const lt = $("lText");
    const updCount = () => {
      const n = chars(lt.value);
      $("lCount").textContent = n + " z " + max;
      $("lCount").className = "count" + (n >= max ? " full" : "");
    };
    lt.oninput = () => {
      if (chars(lt.value) > max) lt.value = [...lt.value].slice(0, max).join("");
      b.label.text = lt.value; updCount(); markDirty(); renderTree();
    };
    updCount();
    const grid = $("labelIcon");
    for (const [name, ic] of Object.entries(ICONS)) {
      const ib = document.createElement("button");
      ib.className = "iconpick" + (b.label.icon === name ? " on" : "");
      ib.title = ic.t;
      ib.innerHTML = iconSvg(name);
      ib.onclick = () => { b.label.icon = name; if (!b.tip) b.tip = ""; markDirty(); renderAll(); };
      grid.appendChild(ib);
    }
    $("lBold").onchange = e => { b.bold = e.target.checked; markDirty(); renderTree(); };
    $("lItalic").onchange = e => { b.italic = e.target.checked; markDirty(); renderTree(); };
    $("lUnder").onchange = e => { b.underline = e.target.checked; markDirty(); renderTree(); };
    $("lColor").value = b.color;
    $("lColor").onchange = e => { b.color = e.target.value; markDirty(); renderTree(); };
    $("lTip").oninput = e => { b.tip = e.target.value; markDirty(); };

    /* akce */
    const list = $("actions");
    if (!b.actions.length) list.appendChild(actionRow(b, null, -1));
    b.actions.forEach((a, i) => list.appendChild(actionRow(b, a, i)));
    $("addAction").onclick = () => {
      list.appendChild(actionRow(b, null, -1));
      list.lastElementChild.querySelector(".type").focus();
    };
  }

  /* Jeden řádek akce: výběr typu + pole. a = null → zatím nevybraná (neukládá se). */
  function actionRow(b, a, i) {
    const row = document.createElement("div");
    row.className = "arow";
    const sel1 = document.createElement("select");
    sel1.className = "type";
    sel1.add(new Option("Vyberte akci…", ""));
    for (const g of ACTION_GROUPS) {
      const og = document.createElement("optgroup");
      og.label = g;
      for (const [k, d] of Object.entries(ACTIONS)) if (d.group === g) og.appendChild(new Option(d.title + (d.mode === "both" ? "" : ""), k));
      sel1.appendChild(og);
    }
    sel1.value = a ? a.type : "";
    sel1.onchange = () => {
      const t = sel1.value;
      if (!t) return;
      const na = { type: t };
      for (const f of ACTIONS[t].fields) if (f.def !== undefined) na[f.k] = f.def;
      if (a) b.actions[i] = na; else b.actions.push(na);
      markDirty(); renderAll();
    };
    const left = document.createElement("div");
    left.className = "aleft";
    left.appendChild(sel1);
    row.appendChild(left);

    const fields = document.createElement("div");
    fields.className = "afields";
    if (a) {
      const def = ACTIONS[a.type];
      if (def.note) { const n = document.createElement("div"); n.className = "anote"; n.textContent = def.note; fields.appendChild(n); }
      for (const f of def.fields) fields.appendChild(fieldEl(a, f, row));
    }
    row.appendChild(fields);

    const t = document.createElement("div");
    t.className = "atools";
    if (a) {
      t.appendChild(tools([
        ["↑", "Akci výš", i === 0, () => { move(b.actions, i, -1); markDirty(); renderAll(); }],
        ["↓", "Akci níž", i === b.actions.length - 1, () => { move(b.actions, i, 1); markDirty(); renderAll(); }],
        ["✕", "Smazat akci", false, () => { b.actions.splice(i, 1); markDirty(); renderAll(); }],
      ]));
    } else {
      t.appendChild(tools([["✕", "Zrušit", false, () => { row.remove(); }]]));
    }
    row.appendChild(t);
    return row;
  }

  /* Editor formátovaného textu: označte slova a změňte písmo, velikost, barvu, tučně / kurzívu / podtržení. */
  function richEl(a, f) {
    const wrap = document.createElement("div");
    wrap.className = "f f-rich wide";
    const bar = document.createElement("div");
    bar.className = "fmtbar";
    const ed = document.createElement("div");
    ed.className = "rich-editor";
    ed.contentEditable = "true";
    ed.spellcheck = true;
    ed.dataset.placeholder = f.ph || "";
    ed.innerHTML = a.html || "";
    const err = document.createElement("div");
    err.className = "ferr";

    let saved = null;                     // poslední výběr v editoru (klik do lišty ho jinak ztratí)
    const inEd = n => n && (n === ed || ed.contains(n));
    const remember = () => {
      const sel = window.getSelection();
      if (sel.rangeCount && inEd(sel.anchorNode)) saved = sel.getRangeAt(0).cloneRange();
      refreshState();
    };
    const restore = () => {
      ed.focus();
      if (!saved) return false;
      const sel = window.getSelection();
      sel.removeAllRanges(); sel.addRange(saved);
      return !saved.collapsed;
    };
    const sync = () => {
      a.html = sanitizeRich(ed.innerHTML);
      a.text = richToText(a.html);
      const e = showErrors ? fieldError(a, f) : "";
      err.textContent = e; wrap.classList.toggle("bad", !!e);
      markDirty();
    };
    const needSel = () => { setState("Nejdřív v textu označte slova, která chcete změnit.", ""); };

    /* Obalí výběr do <span style="prop: value">; z vnořených prvků tu vlastnost odstraní. value "" = vrátit formát zprávy. */
    function wrapStyle(prop, value) {
      if (!restore()) return needSel();
      const sel = window.getSelection();
      const range = sel.getRangeAt(0);
      const frag = range.extractContents();
      frag.querySelectorAll("[style]").forEach(el => el.style.removeProperty(prop));
      const span = document.createElement("span");
      if (value) span.style.setProperty(prop, value);
      span.appendChild(frag);
      range.insertNode(span);
      if (!value) span.replaceWith(...span.childNodes);
      sel.removeAllRanges();
      const r = document.createRange();
      if (span.isConnected) r.selectNodeContents(span);
      sel.addRange(r);
      saved = r.cloneRange();
      sync();
    }
    function exec(cmd, value) {
      if (!restore()) return needSel();
      document.execCommand("styleWithCSS", false, true);
      document.execCommand(cmd, false, value);
      remember(); sync();
    }

    const font = document.createElement("select");
    font.title = "Písmo označeného textu";
    font.add(new Option("Písmo…", "-"));
    for (const [v, t] of FONT_OPTIONS) font.add(new Option(t, v));
    font.onchange = () => { if (font.value !== "-") wrapStyle("font-family", font.value); font.value = "-"; };

    const size = document.createElement("select");
    size.title = "Velikost označeného textu";
    size.add(new Option("Velikost…", "-"));
    size.add(new Option("velikost zprávy", ""));
    for (const n of FONT_SIZES) size.add(new Option(n + " pt", n + "pt"));
    size.onchange = () => { if (size.value !== "-") wrapStyle("font-size", size.value); size.value = "-"; };

    const color = document.createElement("select");
    color.title = "Barva označeného textu";
    color.add(new Option("Barva…", "-"));
    for (const [v, t] of COLOR_OPTIONS) if (v !== "custom") color.add(new Option(t, v));
    const picker = document.createElement("input");
    picker.type = "color"; picker.title = "Vlastní barva označeného textu (klikněte)"; picker.value = "#0C882A";
    color.onchange = () => {
      const v = color.value; color.value = "-";
      if (v === "-") return;
      wrapStyle("color", v);
    };
    picker.onchange = () => wrapStyle("color", picker.value);

    const biu = document.createElement("span");
    biu.className = "biu";
    const toggles = {};
    for (const [cmd, txt, title] of [["bold", "B", "Tučně (Ctrl+B)"], ["italic", "I", "Kurzíva (Ctrl+I)"], ["underline", "U", "Podtržení (Ctrl+U)"]]) {
      const t = document.createElement("button");
      t.type = "button"; t.className = "biu-" + cmd; t.textContent = txt; t.title = title;
      t.onmousedown = e => e.preventDefault();     // nezrušit výběr v editoru
      t.onclick = () => exec(cmd);
      toggles[cmd] = t;
      biu.appendChild(t);
    }
    const clear = document.createElement("button");
    clear.type = "button"; clear.className = "clearfmt"; clear.textContent = "Bez formátu"; clear.title = "Odstraní formát z označeného textu";
    clear.onmousedown = e => e.preventDefault();
    clear.onclick = () => {
      if (!restore()) return needSel();
      const range = window.getSelection().getRangeAt(0);
      const text = richToText(new XMLSerializer().serializeToString(range.cloneContents()).replace(/ xmlns="[^"]*"/g, ""));
      range.deleteContents();
      const parts = text.split("\n");
      const frag = document.createDocumentFragment();
      parts.forEach((p, i) => { if (i) frag.appendChild(document.createElement("br")); frag.appendChild(document.createTextNode(p)); });
      range.insertNode(frag);
      sync();
    };

    function refreshState() {
      if (!saved) return;
      for (const [cmd, t] of Object.entries(toggles)) {
        let on = false;
        try { on = document.activeElement === ed && document.queryCommandState(cmd); } catch (e) {}
        t.classList.toggle("on", on);
      }
    }

    const hint = document.createElement("span");
    hint.className = "muted small"; hint.textContent = "Označte slova a zvolte formát:";
    bar.append(hint, font, size, color, picker, biu, clear);

    ed.addEventListener("input", sync);
    ed.addEventListener("keyup", remember);
    ed.addEventListener("mouseup", remember);
    ed.addEventListener("blur", remember);
    ed.addEventListener("keydown", e => {
      if ((e.ctrlKey || e.metaKey) && ["b", "i", "u"].includes(e.key.toLowerCase())) {
        e.preventDefault();
        document.execCommand("styleWithCSS", false, true);
        document.execCommand({ b: "bold", i: "italic", u: "underline" }[e.key.toLowerCase()]);
        sync(); remember();
      }
    });
    /* Vložení ze schránky: zachová formát, ale vyčistí ho. */
    ed.addEventListener("paste", e => {
      e.preventDefault();
      const cd = e.clipboardData;
      const html = cd.getData("text/html");
      const out = html ? sanitizeRich(html.replace(/^[\s\S]*<body[^>]*>|<\/body>[\s\S]*$/gi, "").replace(/<!--[\s\S]*?-->/g, ""))
                       : richFromText(cd.getData("text/plain"));
      document.execCommand("insertHTML", false, out);
      sync();
    });

    wrap.append(bar, ed, err);
    const e0 = showErrors ? fieldError(a, f) : "";
    err.textContent = e0; wrap.classList.toggle("bad", !!e0);
    return wrap;
  }

  function fieldEl(a, f, row) {
    if (f.type === "rich") return richEl(a, f);
    const wrap = document.createElement("div");
    wrap.className = "f f-" + f.type + (f.wide ? " wide" : "");
    let input;
    if (f.type === "textarea" || f.type === "code") {
      input = document.createElement("textarea");
      input.rows = f.type === "code" ? 8 : 5;
      if (f.type === "code") { input.spellcheck = false; input.className = "code"; }
    } else if (f.type === "select") {
      input = document.createElement("select");
      for (const [v, t] of f.options) input.add(new Option(t, v));
    } else if (f.type === "category") {
      /* jen výběr z existujících kategorií Outlooku – nové se zakládají v Outlooku */
      input = document.createElement("select");
      input.add(new Option(categories ? "— vyberte kategorii —" : "— seznam není k dispozici —", ""));
      for (const c of categories || []) input.add(new Option(c.name, c.name));
      const v = String(a[f.k] || "");
      if (v && !(categories || []).some(c => c.name === v)) input.add(new Option(v + (categories ? " (v Outlooku nenalezena)" : ""), v));
      input.disabled = !categories;
    } else {
      input = document.createElement("input");
      input.type = f.type === "number" ? "number" : f.type === "checkbox" ? "checkbox" : "text";
      if (f.min !== undefined) input.min = f.min;
    }
    if (f.ph) input.placeholder = f.ph;
    const val = a[f.k];
    if (f.type === "checkbox") input.checked = val === undefined ? !!f.def : !!val;
    else input.value = val === undefined || val === null ? "" : val;

    const err = document.createElement("div");
    err.className = "ferr";
    const check = () => {
      const e = showErrors ? fieldError(a, f) : "";
      err.textContent = e; wrap.classList.toggle("bad", !!e);
    };
    const upd = () => {
      if (f.type === "checkbox") a[f.k] = input.checked;
      else if (f.type === "number") a[f.k] = input.value === "" ? undefined : Number(input.value);
      else a[f.k] = input.value;
      check(); markDirty();
    };
    input.addEventListener(input.tagName === "SELECT" || f.type === "checkbox" ? "change" : "input", upd);
    let swatch = null;
    if (f.type === "category") {
      swatch = document.createElement("span");
      swatch.className = "swatch cat";
      const paint = () => {
        const c = categories && categories.find(x => x.name === input.value);
        swatch.style.background = c ? (CATEGORY_COLORS[c.color] || "transparent") : "transparent";
        swatch.hidden = !c || !CATEGORY_COLORS[c.color];
      };
      input.addEventListener("change", paint); paint();
    }

    if (f.label) {
      const lab = document.createElement("label");
      if (f.type === "checkbox") { lab.className = "chk"; lab.appendChild(input); lab.append(" " + f.label); }
      else { lab.className = "inline"; lab.append(f.label + " "); lab.appendChild(input); if (swatch) lab.appendChild(swatch); }
      wrap.appendChild(lab);
      if (f.type === "category" && !categories) {
        const h = document.createElement("div");
        h.className = "muted small";
        h.textContent = "Seznam kategorií se načte, když otevřete Nastavení z panelu v Outlooku. Novou kategorii založte v Outlooku.";
        wrap.appendChild(h);
      }
    } else {
      input.setAttribute("aria-label", f.ph || f.k);
      wrap.appendChild(input);
    }
    wrap.appendChild(err);
    check();
    return wrap;
  }

  /* ================================================================ uložení */

  function allErrors() {
    const out = [];
    for (const s of cfg.sections) {
      if (!s.title.trim()) out.push({ s, msg: "Sekce nemá název." });
      for (const r of s.rows) for (const b of r.buttons) {
        const e = buttonErrors(b, r.buttons.length);
        if (e.length) out.push({ s, r, b, msg: e[0] });
      }
    }
    return out;
  }

  function collectState() {
    /* prázdné řádky se neukládají */
    cfg.sections.forEach(s => { s.rows = s.rows.filter(r => r.buttons.length); });
    return { config: cfg };
  }

  function save() {
    const errs = allErrors();
    if (errs.length) {
      showErrors = true;
      const e = errs[0];
      showTab("panel");
      if (e.b) select({ kind: "button", sid: e.s.id, rid: e.r.id, bid: e.b.id });
      else select({ kind: "section", sid: e.s.id });
      setState("Nelze uložit – chyb: " + errs.length + ". První je zobrazená vpravo (" + e.msg + ")", "bad");
      return;
    }
    const state = collectState();
    const size = settingsSize(state);
    if (size > ROAMING_LIMIT) {
      setState("Nastavení je příliš velké (" + size + " B z " + ROAMING_LIMIT + " B). Zkraťte texty nebo vlastní kód.", "bad");
      return;
    }
    showErrors = false;
    $("btnSave").disabled = true;
    setState("Ukládám…", "");
    if (standalone) {
      setSetting(CONFIG_KEY, stripIds(cfg))
        .then(() => onSaved({ ok: true, roaming: false, local: true }));
    } else sendMsg(toParent, "save", state);
  }

  function onSaved(r) {
    $("btnSave").disabled = false;
    if (!r || !r.ok) { setState("Uložení se nepovedlo: " + ((r && r.error) || "neznámá chyba"), "bad"); return; }
    dirty = false;
    renderAll();
    updateSize();
    setState(r.roaming ? "✔ Uloženo – panel je aktualizovaný." :
      r.local ? "✔ Uloženo v tomto prohlížeči (test mimo Outlook)." : "✔ Uloženo jen v tomto počítači (Outlook nastavení nepřijal).", "ok");
  }

  function close() {
    if (dirty && !closeArmed) { closeArmed = true; setState("Máte neuložené změny. Klikněte znovu na Zavřít pro zavření bez uložení.", "bad"); return; }
    if (standalone) { window.close(); setState("Okno můžete zavřít.", ""); return; }
    sendMsg(toParent, "close", {});
  }

  /* ================================================================ záloha, import, export */

  function updateSize() {
    if (!cfg) return;
    const size = settingsSize({ config: cfg });
    const el = $("sizeInfo");
    el.textContent = (size / 1024).toFixed(1) + " KB z " + (ROAMING_LIMIT / 1024).toFixed(0) + " KB";
    el.className = size > ROAMING_LIMIT ? "bad" : "";
  }

  function initBackup() {
    $("btnExport").onclick = () => {
      const json = JSON.stringify(Object.assign({ app: "DEK Panel", exported: new Date().toISOString() }, stripIds(cfg)), null, 2);
      $("jsonBox").value = json;
      try {
        const a = document.createElement("a");
        a.href = URL.createObjectURL(new Blob([json], { type: "application/json" }));
        a.download = "dek-panel.json";
        document.body.appendChild(a); a.click(); a.remove();
        setState("Export hotový (soubor dek-panel.json, text je i v poli níže).", "ok");
      } catch (e) { setState("Soubor nejde stáhnout – zkopírujte text z pole.", ""); }
    };
    $("btnImport").onclick = () => $("importFile").click();
    $("importFile").onchange = async () => {
      const f = $("importFile").files[0];
      if (!f) return;
      importJson(await f.text());
      $("importFile").value = "";
    };
    $("btnImportText").onclick = () => importJson($("jsonBox").value);
    $("btnDefaults").onclick = () => {
      snapshot();
      cfg = defaultConfig(); sel = null;
      markDirty(); renderAll();
      setState("Obnoven výchozí panel – uložte tlačítkem Uložit.", "", true);
    };
  }

  function importJson(text) {
    let data;
    try { data = JSON.parse(text); } catch (e) { setState("Import: text není platný JSON.", "bad"); return; }
    if (!data || !Array.isArray(data.sections)) { setState("Import: soubor neobsahuje panel DEK Panel.", "bad"); return; }
    snapshot();
    const before = JSON.stringify(data.sections).length;
    cfg = withIds(data);
    sel = null; showErrors = true;
    markDirty(); renderAll();
    const dropped = before && JSON.stringify(stripIds(cfg).sections).length < before * 0.5;
    setState("Panel naimportován (" + cfg.sections.length + " sekcí)" + (dropped ? " – některé neznámé akce byly vynechány" : "") + ". Zkontrolujte a uložte.", "ok", true);
    showTab("panel");
  }
})();
