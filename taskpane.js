/* DEK Panel – panel v Outlooku. Vykreslí sekce / řádky / tlačítka podle konfigurace a spouští jejich akce.
   Ukládání do složky je převzaté z Atelier DEK | Zakázky v0.7.2. */

const $ = id => document.getElementById(id);
const log = m => { $("log").textContent += m + "\n"; };
const clearLog = () => { $("log").textContent = ""; };

/* Office.js callback -> Promise */
function call(obj, method, ...args) {
  return new Promise((resolve, reject) => {
    obj[method](...args, r => r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error));
  });
}
const inOutlook = () => !!(window.Office && Office.context && Office.context.mailbox);
const supports = v => inOutlook() && Office.context.requirements.isSetSupported("Mailbox", v);
const errText = e => (e && (e.message || e.name)) || String(e);
const cur = () => inOutlook() ? Office.context.mailbox.item : null;   // vždy aktuální e-mail
const isReadItem = it => it && typeof it.subject === "string";

var config = null;
var busy = false;
/* pomocné boxy, které se zobrazují v sekci kliknutého tlačítka */
var HELPERS = ["pathBox", "forgetBox", "attChooser", "attList"];

Office.onReady(() => {
  $("ver").textContent = "v" + PANEL_VERSION;
  if (inOutlook()) {
    applyOfficeTheme();
    try { Office.context.mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, () => applyOfficeTheme()); } catch (e) {}
    /* Připnutý panel: při přepnutí e-mailu obnovit stav. */
    try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => { clearLog(); refreshUi(); }); } catch (e) {}
  } else {
    $("outsideWarn").hidden = false;
    /* Test v prohlížeči: změna nastavení v druhém okně se hned projeví. */
    window.addEventListener("storage", e => { if (e.key === "set-" + CONFIG_KEY) { config = loadConfig(); renderPanel(); } });
  }
  $("btnSettings").onclick = openSettings;
  $("btnDiag").onclick = onDiag;
  $("logClose").onclick = clearLog;
  initPathBox();
  initAttChooser();
  config = loadConfig();
  renderPanel();
});

/* ======================================================================= vykreslení */

function renderPanel() {
  const root = $("panel");
  /* pomocné boxy zpět na parkoviště, než se obsah přepíše */
  parkHelpers();
  root.innerHTML = "";
  for (const s of config.sections) {
    const d = document.createElement("details");
    d.className = "block";
    d.dataset.key = "sec-" + s.id;
    d.open = s.open;
    const sum = document.createElement("summary");
    sum.textContent = s.title;
    d.appendChild(sum);
    for (const r of s.rows) {
      const row = document.createElement("div");
      row.className = "brow cols" + r.buttons.length;
      for (const b of r.buttons) row.appendChild(makeButton(b, r.buttons.length));
      d.appendChild(row);
    }
    root.appendChild(d);
  }
  if (!config.sections.length) root.innerHTML = '<p class="muted">Panel je prázdný. Tlačítka přidáte v Nastavení.</p>';
  initBlocks();
  refreshUi();
}

function makeButton(b, cols) {
  const el = document.createElement("button");
  el.className = "pbtn" + labelClasses(b);
  el.dataset.mode = buttonMode(b);
  el.title = b.tip || (b.label.mode === "text" ? b.label.text : "");
  if (b.label.mode === "icon") { el.innerHTML = iconSvg(b.label.icon); el.setAttribute("aria-label", b.tip || b.label.icon); }
  else el.textContent = b.label.text;
  el.onclick = () => runButton(b, el);
  return el;
}

function refreshUi() {
  const it = cur();
  const read = isReadItem(it);
  $("fromWarn").innerHTML = "";
  document.querySelectorAll("#panel .pbtn").forEach(btn => {
    const m = btn.dataset.mode;
    btn.disabled = m === "none" || (inOutlook() && (!it || (read && m !== "both")));
  });
  hidePathBox();
  $("attWarn").hidden = true;
  $("attList").hidden = true;
  $("attChooser").hidden = true;
  $("forgetBox").hidden = true;
  if (it && !read) checkFrom(it);
}

/* Pomocné boxy (cesta, výběr příloh, zapamatovaná cesta) se zobrazují v sekci kliknutého tlačítka. */
var helperHost = null;  // var: Office.onReady může běžet dřív, než se sem skript dostane
function placeHelpers(btn) {
  const sec = btn && btn.closest("details.block");
  if (!sec || sec === helperHost) return;
  helperHost = sec;
  HELPERS.forEach(id => sec.appendChild($(id)));
}
function parkHelpers() {
  helperHost = null;
  HELPERS.forEach(id => $("parking").appendChild($(id)));
}

/* ======================================================================= spuštění tlačítka */

async function runButton(b, el) {
  if (busy) return;
  clearLog();
  if (!inOutlook()) { log("Panel běží mimo Outlook – akce se tu nespouštějí."); return; }
  const it = cur();
  if (!it) { log("Otevři nějaký e-mail."); return; }
  busy = true;
  el.classList.add("active");
  placeHelpers(el);
  try {
    for (const a of b.actions) {
      const goOn = await runAction(a, it, el);
      if (goOn === false) break;        // uživatel zrušil (Esc)
      if (cur() !== it) { log("Mezitím jsi přepnul(a) e-mail – zbylé akce jsem nespustil."); break; }
    }
  } catch (e) {
    log("CHYBA: " + errText(e));
  } finally {
    busy = false;
    el.classList.remove("active");
  }
}

const RULE_TYPES = new Set(["subject.prepend", "subject.append", "subject.remove", "subject.removePrefixes",
  "body.insertText", "body.insertTextAtLine", "body.removeFirstLines"]);

/* Vrací false = přerušit zbytek akcí tlačítka. */
async function runAction(a, it, el) {
  const def = ACTIONS[a.type];
  if (!def) return true;
  if (def.mode === "compose" && isReadItem(it)) { log("„" + def.title + "“ jde jen v rozepsané zprávě."); return false; }

  if (RULE_TYPES.has(a.type)) {
    try { await DekRunner.runRules({ actions: [a] }); }
    catch (e) {
      log("CHYBA: " + errText(e) + (a.type === "body.insertText" ? "\n(Klikni nejdřív do textu e-mailu na místo, kam se má text vložit.)" : ""));
      return false;
    }
    return true;
  }
  switch (a.type) {
    case "subject.keepFirstPrefix": return setSubject(keepFirstPrefix);
    case "subject.clean": return setSubject(cleanSubject);
    case "subject.status": return setStatus(a.status);
    case "mail.replyTo": return sendTo(a, it, false);
    case "mail.forwardTo": return sendTo(a, it, true);
    case "atelier.save": return saveAction(a);
    case "item.category": return addCategory(a, it);
    case "code.run": {
      const { errors } = await DekRunner.runScript(String(a.code || ""));
      if (errors.length) { log("CHYBA ve vlastním kódu:\n• " + errors.map(errText).join("\n• ")); return false; }
      return true;
    }
  }
  return true;
}

/* ======================================================================= kategorie */

/* Seznam kategorií uživatele (Outlook → Kategorie). null = nejde načíst. */
async function masterCategories() {
  if (!supports("1.8") || !Office.context.mailbox.masterCategories) return null;
  try { return await call(Office.context.mailbox.masterCategories, "getAsync"); } catch (e) { return null; }
}

async function addCategory(a, it) {
  const name = String(a.name || "").trim();
  if (!name) { log("V akci chybí kategorie – doplň ji v Nastavení."); return false; }
  if (!supports("1.8") || !it.categories) { log("Kategorie tu Outlook nepodporuje."); return false; }
  const master = await masterCategories();
  let use = name;
  if (master) {
    const m = master.find(c => c.displayName.toLowerCase() === name.toLowerCase());
    if (!m) { log("Kategorie „" + name + "“ v Outlooku neexistuje. Vytvoř ji v Outlooku nebo vyber jinou v Nastavení."); return false; }
    use = m.displayName;
  }
  const has = (await call(it.categories, "getAsync")) || [];
  if (has.some(c => c.displayName.toLowerCase() === use.toLowerCase())) { log("Kategorie „" + use + "“ už u zprávy je."); return true; }
  await call(it.categories, "addAsync", [use]);
  log("✔ Přidána kategorie „" + use + "“.");
  return true;
}

/* ======================================================================= předmět */

async function setSubject(fn) {
  const it = cur();
  const before = await call(it.subject, "getAsync");
  const after = fn(before);
  if (after !== before) await call(it.subject, "setAsync", after);
  return true;
}

async function setStatus(status) {
  const it = cur();
  const before = await call(it.subject, "getAsync");
  const p = parseSubject(before);
  if (status === "URGENT") {
    if (p.urgent) { log("URGENT už v předmětu je."); return true; }
    p.urgent = true;
  } else {
    if (p.status === status) { log("„" + status + "“ už v předmětu je."); return true; }
    p.status = status;
  }
  const after = buildSubject(p);
  if (after !== before) await call(it.subject, "setAsync", after);
  return true;
}

/* ======================================================================= odpověď / přeposlání na adresu */

function textToHtml(text, fontStyle) {
  const st = fontStyle ? ' style="' + fontStyle.replace(/"/g, "'") + '"' : "";
  return String(text || "").split(/\r?\n/).map(l => "<div" + st + ">" + (l.trim() ? escHtml(l).replace(/ {2}/g, " &nbsp;") : "<br>") + "</div>").join("");
}

async function sendTo(a, it, fwd) {
  const to = splitEmails(a.to).filter(x => EMAIL_RE.test(x));
  const cc = splitEmails(a.cc).filter(x => EMAIL_RE.test(x));
  if (!to.length) { log("V akci chybí adresa Komu – doplň ji v Nastavení."); return false; }
  const rcp = list => list.map(e => ({ displayName: e, emailAddress: e }));
  const text = String(a.text || "");

  /* --- Rozepsaná zpráva (nová / odpověď / přeposlání): doplnit adresy a text, odeslat ručně. */
  if (!isReadItem(it)) {
    await call(it.to, "setAsync", rcp(to));
    if (cc.length) await call(it.cc, "setAsync", rcp(cc));
    if (text.trim()) {
      const type = await call(it.body, "getTypeAsync");
      if (type === Office.CoercionType.Html) {
        const html = await call(it.body, "getAsync", Office.CoercionType.Html);
        await call(it.body, "prependAsync", textToHtml(text, detectFontStyle(html)) + "<div><br></div>", { coercionType: Office.CoercionType.Html });
      } else await call(it.body, "prependAsync", text + "\n\n", { coercionType: Office.CoercionType.Text });
    }
    log("✔ Adresa" + (text.trim() ? " a text doplněny" : " doplněna") + ".");
    if (fwd && a.pickAtt !== false) {
      const atts = (await call(it, "getAttachmentsAsync")).filter(x => !x.isInline);
      if (atts.length) { showAttChooser(atts); log("Vyber přílohy k přeposlání a pak zprávu odešli."); return true; }
      log("Zpráva nemá přílohy. (Při Odpovědět se přílohy nepřenášejí – použij Přeposlat.)");
    }
    log("Zkontroluj zprávu a odešli ji.");
    return true;
  }

  /* --- Přijatá zpráva: otevře novou zprávu s adresou, předmětem RE:/FW:, textem a citací. */
  const subject = (fwd ? "FW: " : "RE: ") + removeAllPrefixes(it.subject || "");
  let orig = "";
  try { orig = await call(it.body, "getAsync", Office.CoercionType.Html); } catch (e) {}
  const from = it.from ? (it.from.displayName ? it.from.displayName + " <" + it.from.emailAddress + ">" : it.from.emailAddress) : "";
  const toList = (it.to || []).map(r => r.displayName || r.emailAddress).join("; ");
  const date = it.dateTimeCreated ? new Date(it.dateTimeCreated).toLocaleString("cs-CZ") : "";
  const header = '<hr><div><b>Od:</b> ' + escHtml(from) + '<br><b>Odesláno:</b> ' + escHtml(date) +
    '<br><b>Komu:</b> ' + escHtml(toList) + '<br><b>Předmět:</b> ' + escHtml(it.subject || "") + "</div><br>";
  const htmlBody = textToHtml(text, "") + "<div><br></div>" + header + (orig.replace(/^[\s\S]*<body[^>]*>|<\/body>[\s\S]*$/gi, "") || "");

  const opts = { toRecipients: to, ccRecipients: cc, subject, htmlBody };
  /* Při přeposlání přiložit původní e-mail (i s jeho přílohami). */
  const hasAtt = (it.attachments || []).some(x => !x.isInline);
  if (fwd && hasAtt && it.itemId) opts.attachments = [{ type: "item", itemId: it.itemId, name: it.subject || "e-mail" }];

  const open = o => new Promise((res, rej) => {
    const mb = Office.context.mailbox;
    if (mb.displayNewMessageFormAsync) mb.displayNewMessageFormAsync(o, r => r.status === Office.AsyncResultStatus.Succeeded ? res() : rej(r.error));
    else { mb.displayNewMessageForm(o); res(); }
  });
  try { await open(opts); }
  catch (e) {
    if (!opts.attachments) throw e;
    delete opts.attachments;
    await open(opts);
    log("⚠ Původní e-mail se nepodařilo přiložit (" + errText(e) + ") – přílohy přidej ručně.");
  }
  log("✔ Otevřel jsem novou zprávu pro " + to.join(", ") + ". Zkontroluj ji a odešli.");
  if (fwd && hasAtt && opts.attachments) log("Výběr jednotlivých příloh: klikni v Outlooku na Přeposlat a použij tlačítko v okně přeposlání.");
  return true;
}

/* ======================================================================= Uložit do složky – pole pro cestu */

var pathResolve = null;  // var: Office.onReady může běžet dřív, než se sem skript dostane

function initPathBox() {
  const inp = $("pathInput");
  inp.oninput = updatePathFound;
  $("alwaysChk").onchange = updatePathFound;
  inp.onkeydown = e => {
    if (e.key === "Enter") { e.preventDefault(); finishPath("ok"); }
    else if (e.key === "Escape") { e.preventDefault(); finishPath("cancel"); }
  };
  $("pathOk").onclick = () => finishPath("ok");
  $("pathAlt").onclick = () => finishPath("cancel");
  /* „Vždy uložit“ – pruh se zapamatovanou cestou a tlačítkem Změnit */
  const fb = document.createElement("div");
  fb.id = "forgetBox"; fb.className = "note"; fb.hidden = true;
  $("parking").appendChild(fb);
}

/* Zeptá se na cestu. Vrátí { path, always } nebo null (zrušeno). */
function askSavePath(a) {
  if (pathResolve) finishPath("cancel");
  $("pathKeys").textContent = "(Enter = pokračovat, Esc = zrušit)";
  $("pathAlt").textContent = "Zrušit";
  $("alwaysChk").checked = false;
  $("pathInput").value = cleanPath(a.path || "");
  $("pathBox").hidden = false;
  updatePathFound();
  $("pathInput").focus();
  return new Promise(res => { pathResolve = res; });
}

function finishPath(how) {
  const res = pathResolve;
  const v = cleanPath($("pathInput").value);
  if (how === "ok" && !v) { $("pathInput").focus(); return; }
  pathResolve = null;
  $("pathBox").hidden = true;
  if (!res) return;
  if (how !== "ok") return res(null);
  res({ path: v, always: $("alwaysChk").checked });
}

function hidePathBox() { if (pathResolve) finishPath("cancel"); $("pathBox").hidden = true; }

function lastSegment(path) {
  const segs = String(path).split(/[\\/]+/).filter(Boolean);
  return segs.length ? segs[segs.length - 1] : "";
}

function updatePathFound() {
  const el = $("pathFound");
  const v = cleanPath($("pathInput").value);
  const always = $("alwaysChk").checked;
  $("pathOk").textContent = always ? "Uložit" : "Otevřít složku…";
  if (!v) { el.textContent = "Vlož cestu do složky."; el.className = "found none"; return; }
  const last = lastSegment(v);
  el.textContent = (always ? "✔ Uloží rovnou do: " : "Průzkumník se otevře ve: ") + last;
  el.className = "found";
}

/* Akce Uložit do složky. */
async function saveAction(a) {
  const what = a.what || "all";
  const remembered = cleanPath(a.path || "");
  if (a.always && remembered) {
    showForget(a);
    await startSave(what, remembered, false, false);
    return true;
  }
  const r = await askSavePath(a);
  if (!r) return false;
  if (r.always) {
    a.path = r.path; a.always = true; delete a.podklady;
    await persistConfig();
    showForget(a);
  }
  await startSave(what, r.path, false, !r.always);
  return true;
}

function showForget(a) {
  const fb = $("forgetBox");
  fb.innerHTML = "";
  fb.append("Ukládá se vždy do: ", Object.assign(document.createElement("b"), { textContent: lastSegment(a.path) }), " ");
  const btn = document.createElement("button");
  btn.className = "ghost-btn"; btn.textContent = "Změnit";
  btn.onclick = async () => {
    a.always = false;
    await persistConfig();
    fb.hidden = true;
    clearLog(); log("Příště se zeptám na cestu.");
  };
  fb.appendChild(btn);
  fb.hidden = false;
}

/* Uloží aktuální konfiguraci (po změně z panelu, např. zapamatovaná cesta). */
async function persistConfig() {
  try { await setSetting(CONFIG_KEY, stripIds(config)); } catch (e) { log("Nastavení se nepodařilo uložit: " + errText(e)); }
}

/* ======================================================================= uložení do složky (okno ulozit.html) */

const FMT = () => Office.MailboxEnums.AttachmentContentFormat;

function contentToFile(name, c) {
  if (c.format === FMT().Base64) return { name: safeName(name), b64: c.content };
  if (c.format === FMT().Eml) return { name: safeName(/\.eml$/i.test(name) ? name : name + ".eml"), text: c.content };
  if (c.format === FMT().ICalendar) return { name: safeName(name + ".ics"), text: c.content };
  throw new Error("příloha je jen odkaz do cloudu");
}

async function fetchAttachment(it, a, freshList) {
  try {
    return contentToFile(a.name, await call(it, "getAttachmentContentAsync", a.id));
  } catch (e) {
    if (cur() !== it) throw new Error("mezitím jsi přepnul(a) e-mail");
    const list = await freshList();
    const again = list.find(x => x.name === a.name && x.size === a.size && x.id !== a.id) || list.find(x => x.name === a.name);
    if (!again) throw e;
    await new Promise(r => setTimeout(r, 300));
    return contentToFile(again.name, await call(it, "getAttachmentContentAsync", again.id));
  }
}

async function collectFiles(it, mode = "all") {
  const read = isReadItem(it);
  const wantEmail = mode !== "att", wantAtt = mode !== "email";
  const files = [], errors = [];
  const listAtts = read ? async () => (cur().attachments || []) : async () => await call(it, "getAttachmentsAsync");
  const atts = wantAtt ? (await listAtts()).filter(a => !a.isInline) : [];

  const emailTask = !wantEmail ? null : (async () => {
    if (read) {
      if (!supports("1.14")) throw new Error("uložení e-mailu tu není podporováno");
      return { name: safeName(it.subject || "email") + ".eml", b64: await call(it, "getAsFileAsync") };
    }
    const subject = stripPrefixes(await call(it.subject, "getAsync")) || "email";
    const html = await call(it.body, "getAsync", Office.CoercionType.Html);
    const m = htmlToText(html).match(/(?:^|\n)\s*(?:Od|From)\s*:\s*([^\n]+)/i);
    return { name: safeName(subject) + ".eml", text: buildEml({ subject, html, from: m ? m[1].trim() : "" }) };
  })();

  let active = 0; const queue = [];
  const limit = fn => new Promise((res, rej) => {
    const run = () => { active++; fn().then(res, rej).finally(() => { active--; if (queue.length) queue.shift()(); }); };
    active < 3 ? run() : queue.push(run);
  });
  const attTasks = atts.map(a => limit(() => fetchAttachment(it, a, listAtts)).then(f => ({ ok: f }), e => ({ err: a.name + ": " + errText(e) })));

  if (emailTask) { try { files.push(await emailTask); } catch (e) { errors.push("e-mail: " + errText(e)); } }
  for (const r of await Promise.all(attTasks)) r.ok ? files.push(r.ok) : errors.push(r.err);
  if (wantAtt && !atts.length) errors.push(read ? "e-mail nemá přílohy" : "koncept nemá přílohy (u Odpovědět se nepřenášejí – použij Přeposlat)");
  return { files, errors };
}

/* path = cesta; browse = true → okno otevře Průzkumníka v té složce, false → uloží rovnou. */
async function startSave(mode, path, podklady, browse) {
  clearLog();
  const it = cur();
  if (!Office.context.requirements.isSetSupported("DialogApi", "1.2")) { log("! Okno pro ukládání tu není podporováno."); return; }
  const collecting = collectFiles(it, mode);
  collecting.catch(() => {});

  const url = new URL("ulozit.html", window.location.href);
  url.searchParams.set("t", document.documentElement.dataset.theme || "light");
  url.searchParams.set("podklady", podklady ? "1" : "0");
  if (path) url.searchParams.set("path", path);
  if (path && browse) url.searchParams.set("browse", "1");
  if (!path) {
    const subject = isReadItem(it) ? it.subject : await call(it.subject, "getAsync").catch(() => "");
    const m = String(subject || "").match(/\d{4}-\d{6}/);
    if (m) url.searchParams.set("q", m[0]);
  }
  log(path && !browse ? "Ukládám…" : "Vyber složku v okně…");

  Office.context.ui.displayDialogAsync(url.href, { height: 60, width: 35, displayInIframe: false, promptBeforeOpen: false }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) { log("Okno nejde otevřít: " + res.error.message); return; }
    const dialog = res.value;
    let errors = [];
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, async arg => {
      let msg; try { msg = JSON.parse(arg.message); } catch (e) { return; }
      if (msg.type === "ready") {
        clearLog(); log("Ukládám do: " + msg.dir + " …");
        try {
          const res2 = await collecting;
          errors = res2.errors;
          if (!res2.files.length) throw new Error("nepodařilo se načíst žádný soubor");
          const CH = 100000;
          for (const [fi, f] of res2.files.entries()) {
            const data = f.b64 != null ? f.b64 : f.text;
            const total = Math.max(1, Math.ceil(data.length / CH));
            for (let i = 0; i < total; i++) {
              dialog.messageChild(JSON.stringify({ type: "chunk", fi, name: f.name, kind: f.b64 != null ? "b64" : "text", i, total, data: data.slice(i * CH, (i + 1) * CH) }));
            }
          }
          dialog.messageChild(JSON.stringify({ type: "done", count: res2.files.length, errors }));
        } catch (e) {
          log("CHYBA: " + errText(e));
          dialog.messageChild(JSON.stringify({ type: "abort", message: errText(e) }));
        }
      } else if (msg.type === "finished") {
        if (!errors.length) dialog.close();
        clearLog();
        log("✔ Uloženo " + msg.written.length + " souborů do „" + msg.dir + "“:\n• " + msg.written.join("\n• "));
        if (errors.length) log("\n✖ NEULOŽENO:\n• " + errors.join("\n• ") + "\n\nZkus uložit znovu (okno můžeš zavřít).");
        else if (!isReadItem(it)) log("\nKoncept můžeš zahodit.");
      } else if (msg.type === "manual") {
        clearLog(); log(msg.message + "\n→ Vyber složku v okně.");
      } else if (msg.type === "error") {
        log("CHYBA v okně: " + msg.message);
      }
    });
    dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {});
  });
}

/* ======================================================================= přeposlání – výběr příloh */

var chooserAtts = [], attHandlerFor = null;  // var: Office.onReady může běžet dřív, než se sem skript dostane

function initAttChooser() {
  $("attChooserOk").onclick = () => confirmAttChooser(false);
  $("attChooserAll").onclick = () => confirmAttChooser(true);
  $("attChooser").addEventListener("keydown", e => {
    if (e.key === "Enter") { e.preventDefault(); confirmAttChooser(false); }
    else if (e.key === "Escape") { e.preventDefault(); $("attChooser").hidden = true; }
  });
}

function showAttChooser(atts) {
  chooserAtts = atts;
  $("attPickList").innerHTML = atts.map((a, i) =>
    '<label><input type="checkbox" data-i="' + i + '" checked> ' + escHtml(a.name) + "</label>").join("");
  $("attChooser").hidden = false;
  $("attChooserOk").focus();
}

async function confirmAttChooser(keepAll) {
  const it = cur();
  $("attChooser").hidden = true;
  if (!it || isReadItem(it) || keepAll) { clearLog(); log("✔ Přeposílám všechny přílohy. Zkontroluj zprávu a odešli ji."); return; }
  const remove = [...$("attPickList").querySelectorAll("input:not(:checked)")].map(c => chooserAtts[+c.dataset.i]);
  if (!remove.length) { clearLog(); log("✔ Přeposílám všechny přílohy. Zkontroluj zprávu a odešli ji."); return; }
  const failed = [];
  for (const a of remove) {
    try { await call(it, "removeAttachmentAsync", a.id); } catch (e) { failed.push(a.name); }
  }
  try { await call(it, "saveAsync"); } catch (e) {}
  await new Promise(r => setTimeout(r, 500));
  clearLog();
  try {
    const now = (await call(it, "getAttachmentsAsync")).filter(a => !a.isInline);
    const still = remove.filter(a => now.some(n => n.name === a.name && n.size === a.size));
    if (still.length || failed.length) {
      log("⚠ Tyto přílohy se nepodařilo odebrat – odeber je ručně:\n• " + [...new Set([...failed, ...still.map(a => a.name)])].join("\n• "));
    } else log("✔ Odebráno příloh: " + remove.length + ". Zkontroluj zprávu a odešli ji.");
    renderAttList(now);
  } catch (e) { log("CHYBA: " + errText(e)); }
}

function renderAttList(atts) {
  const box = $("attList");
  box.hidden = false;
  if (!atts.length) { box.innerHTML = '<div class="warn">⚠ Žádné přílohy! ⚠</div>'; return; }
  const rows = atts.map(a => {
    const ext = (String(a.name).match(/\.([a-z0-9]{1,5})$/i) || ["", "?"])[1].toLowerCase();
    return '<div class="row"><span class="ext ' + escHtml(ext) + '">' + escHtml(ext.toUpperCase()) + "</span><span>" + escHtml(a.name) + "</span></div>";
  }).join("");
  box.innerHTML = '<div class="ttl">Přílohy k odeslání (' + atts.length + ")</div>" + rows;
}

/* ======================================================================= upozornění na odesílatele */

async function checkFrom(it) {
  if (!supports("1.7")) return;
  try {
    const from = await call(it.from, "getAsync");
    const addr = (from && from.emailAddress) || "";
    $("fromWarn").innerHTML = /ta\.praha@/i.test(addr) ? '<div class="warn">⚠ Odesíláš z ta.praha! ⚠</div>' : "";
  } catch (e) {}
}

/* ======================================================================= okno nastavení */

var settingsDialog = null;  // var: Office.onReady může běžet dřív, než se sem skript dostane

function currentState() { return { config }; }

async function saveState(state) {
  const cfg = withIds(state.config);
  const size = settingsSize({ config: cfg });
  const r1 = await setSetting(CONFIG_KEY, stripIds(cfg));
  config = cfg;
  renderPanel();
  const roaming = r1 === "ok";
  return { ok: true, roaming, size, limit: ROAMING_LIMIT };
}

function openSettings() {
  const url = new URL("nastaveni.html", window.location.href);
  url.searchParams.set("t", document.documentElement.dataset.theme || "light");
  if (!inOutlook() || !Office.context.requirements.isSetSupported("DialogApi", "1.2")) {
    /* mimo Outlook (test v prohlížeči): okno načte a uloží nastavení samo v tomto prohlížeči */
    url.searchParams.set("standalone", "1");
    window.open(url.href, "dekpanel-nastaveni", "width=1200,height=800");
    return;
  }
  if (settingsDialog) { try { settingsDialog.close(); } catch (e) {} settingsDialog = null; }
  Office.context.ui.displayDialogAsync(url.href, { height: 85, width: 75, displayInIframe: false, promptBeforeOpen: false }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) { clearLog(); log("Okno nastavení nejde otevřít: " + res.error.message); return; }
    const dialog = settingsDialog = res.value;
    const toChild = s => dialog.messageChild(s);
    const receive = msgReceiver(async (type, payload) => {
      if (type === "ready") {
        const cats = await masterCategories();
        sendMsg(toChild, "init", Object.assign(currentState(), { categories: (cats || []).map(c => ({ name: c.displayName, color: c.color })) }));
      }
      else if (type === "save") {
        try { sendMsg(toChild, "saved", await saveState(payload)); }
        catch (e) { sendMsg(toChild, "saved", { ok: false, error: errText(e) }); }
      } else if (type === "close") { try { dialog.close(); } catch (e) {} settingsDialog = null; }
    });
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, arg => receive(arg.message));
    dialog.addEventHandler(Office.EventType.DialogEventReceived, () => { settingsDialog = null; });
  });
}

/* ======================================================================= diagnostika */

function onDiag() {
  clearLog();
  log("DEK Panel v" + PANEL_VERSION);
  if (!inOutlook()) { log("Běží mimo Outlook."); return; }
  const d = Office.context.diagnostics || {};
  log("Aplikace: " + d.host + " | " + d.platform + " | " + d.version);
  log("Účet: " + Office.context.mailbox.userProfile.emailAddress);
  log("Režim: " + (isReadItem(cur()) ? "čtení" : "psaní") + " | motiv: " + document.documentElement.dataset.theme);
  const sets = ["1.8", "1.9", "1.12", "1.13", "1.14", "1.15"].map(v => v + "=" + (supports(v) ? "ano" : "ne"));
  log("Mailbox: " + sets.join(", ") + " | DialogApi 1.2=" + (Office.context.requirements.isSetSupported("DialogApi", "1.2") ? "ano" : "ne"));
  const st = currentState();
  log("Nastavení: " + settingsSize(st) + " B z " + ROAMING_LIMIT + " B (sekcí " + config.sections.length + ")");
  let rs = "?";
  try { rs = Office.context.roamingSettings.get(CONFIG_KEY) ? "v Outlooku" : "výchozí / jen v prohlížeči"; } catch (e) { rs = "nedostupné"; }
  log("Panel uložen: " + rs);
}
