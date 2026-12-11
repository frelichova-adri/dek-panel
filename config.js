/* DEK Panel – konfigurace panelu: katalog akcí, ikony, výchozí rozložení, načtení / uložení.
   Používá panel (taskpane.js) i okno nastavení (nastaveni.js). */

const PANEL_VERSION = "1.2.0";
const CONFIG_KEY = "panel-config";

/* Max. počet znaků textového popisku podle počtu tlačítek v řádku (šířka panelu ~320 px). */
const LABEL_MAX = { 1: 34, 2: 17, 3: 11, 4: 8, 5: 6 };
const MAX_COLS = 5;

/* ---------------------------------------------------------------- akce
   mode: "compose" = jen v rozepsané zprávě, "both" = i při čtení přijaté zprávy.
   fields: k = klíč v akci, type = text | textarea | number | select | checkbox | code */

const STATUS_OPTIONS = [["URGENT", "URGENT"], ["Ke kontrole", "Ke kontrole"], ["Rozpracované", "Rozpracované"], ["Kontrola VO", "Kontrola VO"]];

const ACTIONS = {
  /* --- Předmět --- */
  "subject.prepend": { group: "Předmět", title: "Přidat na začátek předmětu", mode: "compose", fields: [
    { k: "text", type: "text", ph: "Zadejte text, např. URGENT |", required: "Přidejte prosím text." }] },
  "subject.append": { group: "Předmět", title: "Přidat na konec předmětu", mode: "compose", fields: [
    { k: "text", type: "text", ph: "Zadejte text", required: "Přidejte prosím text." }] },
  "subject.remove": { group: "Předmět", title: "Smazat z předmětu text", mode: "compose", fields: [
    { k: "text", type: "text", ph: "Zadejte text, např. Ke kontrole -", required: "Přidejte prosím text." }] },
  "subject.removePrefixes": { group: "Předmět", title: "Smazat všechny předpony (RE:, FW: …)", mode: "compose",
    note: "RE:, FW:, AW:, Odp:, [EXTERN], [SPAM] … ze začátku předmětu", fields: [] },
  "subject.keepFirstPrefix": { group: "Předmět", title: "Nechat jen první předponu", mode: "compose",
    note: "Např. „RE: FW: RE: …“ → „RE: …“", fields: [] },
  "subject.clean": { group: "Předmět", title: "Vyčistit předmět", mode: "compose",
    note: "Smaže předpony i URGENT, Ke kontrole, Rozpracované, Kontrola VO", fields: [] },
  "subject.status": { group: "Předmět", title: "Označit stav zakázky", mode: "compose",
    note: "Vloží na správné místo předmětu (URGENT vždy první, stav jen jeden)", fields: [
    { k: "status", type: "select", label: "Stav", options: STATUS_OPTIONS, def: "URGENT" }] },

  /* --- Text zprávy --- */
  "body.insertText": { group: "Text zprávy", title: "Vložit text (na místo kurzoru)", mode: "compose", fields: [
    { k: "text", type: "rich", ph: "Zadejte text – vloží se na místo, kde je ve zprávě kurzor", required: "Přidejte prosím text.", wide: true }] },
  "body.insertTextAtLine": { group: "Text zprávy", title: "Vložit text na řádek", mode: "compose", fields: [
    { k: "line", type: "number", label: "Na řádek (počítáno shora)", min: 1, def: 1, required: "Zadejte číslo řádku (1 a více)." },
    { k: "text", type: "rich", ph: "Zadejte text – vloží se na zadaný řádek", required: "Přidejte prosím text.", wide: true }] },
  "body.removeFirstLines": { group: "Text zprávy", title: "Smazat prvních N řádků", mode: "compose", fields: [
    { k: "count", type: "number", label: "Počet řádků", min: 1, def: 1, required: "Zadejte počet řádků (1 a více)." }] },

  /* --- Odpověď / přeposlání --- */
  "mail.replyTo": { group: "Odpověď / přeposlání", title: "Odpovědět na adresu", mode: "both",
    note: "V rozepsané zprávě doplní adresu a text. V přijaté zprávě otevře novou zprávu „RE:“ s citací. Odeslat musíte sami.", fields: [
    { k: "to", type: "text", label: "Komu", ph: "adresa@firma.cz; druha@firma.cz", required: "Zadejte aspoň jednu platnou adresu.", validate: "emails" },
    { k: "cc", type: "text", label: "Kopie", ph: "nepovinné", validate: "emailsOptional" },
    { k: "text", type: "textarea", ph: "Text nad citovanou zprávou (nepovinné)", wide: true }] },
  "mail.forwardTo": { group: "Odpověď / přeposlání", title: "Přeposlat na adresu", mode: "both",
    note: "V okně Přeposlat doplní adresu a text a v panelu nabídne, které přílohy poslat. V přijaté zprávě otevře novou zprávu s původním e-mailem v příloze. Odeslat musíte sami.", fields: [
    { k: "to", type: "text", label: "Komu", ph: "adresa@firma.cz; druha@firma.cz", required: "Zadejte aspoň jednu platnou adresu.", validate: "emails" },
    { k: "cc", type: "text", label: "Kopie", ph: "nepovinné", validate: "emailsOptional" },
    { k: "text", type: "textarea", ph: "Text nad přeposílanou zprávou (nepovinné)", wide: true },
    { k: "pickAtt", type: "checkbox", label: "Nabídnout výběr příloh k přeposlání", def: true }] },

  /* --- Zpráva --- */
  "item.category": { group: "Zpráva", title: "Přidat kategorii", mode: "both",
    note: "Přidá zprávě kategorii z vašeho seznamu kategorií v Outlooku. Nové kategorie se zakládají v Outlooku.", fields: [
    { k: "name", type: "category", label: "Kategorie", required: "Vyberte kategorii." }] },

  /* --- Uložení --- */
  "atelier.save": { group: "Uložení", title: "Uložit do složky", mode: "both",
    note: "Po kliknutí se v panelu zadá cesta. Se zaškrtnutým „Vždy uložit sem“ ukládá rovnou, jinak otevře Průzkumníka v zadané složce.", fields: [
    { k: "what", type: "select", label: "Co uložit", options: [["all", "E-mail a přílohy"], ["email", "Jen e-mail"], ["att", "Jen přílohy"]], def: "all" },
    { k: "path", type: "text", label: "Zapamatovaná cesta", ph: "vyplní se v panelu po zaškrtnutí „Vždy uložit sem“" },
    { k: "always", type: "checkbox", label: "Vždy uložit sem (bez dotazu)", def: false }] },

  /* --- Vlastní kód --- */
  "code.run": { group: "Pokročilé", title: "Vlastní kód (JavaScript)", mode: "compose",
    note: "Styl QuickText: this.compose.getComposeDetails() / setComposeDetails({ subject, body })", fields: [
    { k: "code", type: "code", ph: "const d = await this.compose.getComposeDetails();\nawait this.compose.setComposeDetails({ subject: 'X ' + d.subject });", required: "Zadejte kód.", wide: true }] },
};

const ACTION_GROUPS = ["Předmět", "Text zprávy", "Odpověď / přeposlání", "Zpráva", "Uložení", "Pokročilé"];

/* ---------------------------------------------------------------- ikony (obrysové, 24×24) */

const ICONS = {
  fire: { t: "Oheň / urgentní", d: '<path d="M12 22c4 0 7-2.8 7-7 0-3.5-2.3-6.2-4-8-.4 2.2-1.6 3.6-3 4.2C12.6 8 11.5 4.6 9 2c0 4-5 7-5 13 0 4.2 3.6 7 8 7z"/><path d="M12 22c-1.7 0-3-1.3-3-3 0-1.8 1.4-3 2-4.5.6 1.2 1.6 1.8 2.5 2.3.9.6 1.5 1.3 1.5 2.2 0 1.7-1.3 3-3 3z"/>' },
  clipboard: { t: "Ke kontrole", d: '<rect x="5" y="4" width="14" height="18" rx="2"/><path d="M9 4V3h6v1a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1z"/><path d="M9 13.5l2 2 4-4.5"/>' },
  pencil: { t: "Tužka", d: '<path d="M15.5 4.5l4 4L8 20H4v-4L15.5 4.5z"/><path d="M13.5 6.5l4 4"/>' },
  usercheck: { t: "Osoba s fajfkou", d: '<circle cx="9" cy="8" r="4"/><path d="M2 21v-1a6 6 0 0 1 6-6h2"/><path d="M14.5 18l2.5 2.5 5-5"/>' },
  save: { t: "Disketa", d: '<path d="M5 3h11l5 5v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M7 3v5h8V3"/><rect x="7" y="13" width="10" height="8" rx="1"/>' },
  mail: { t: "Obálka", d: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/>' },
  clip: { t: "Příloha", d: '<path d="M20.5 11.5l-8.3 8.3a5 5 0 0 1-7.1-7.1l8.6-8.6a3.3 3.3 0 0 1 4.7 4.7l-8.6 8.6a1.7 1.7 0 0 1-2.4-2.4l7.9-7.9"/>' },
  copy: { t: "Kopie", d: '<rect x="8" y="8" width="13" height="13" rx="2"/><path d="M4 16V5a1 1 0 0 1 1-1h11"/>' },
  eraser: { t: "Guma", d: '<path d="M20 20H9l-5-5a2 2 0 0 1 0-2.8L13.2 3a2 2 0 0 1 2.8 0l4.2 4.2a2 2 0 0 1 0 2.8L11 19"/><path d="M8.5 9.5l6 6"/>' },
  broom: { t: "Koště", d: '<path d="M19 3l-7.5 7.5"/><path d="M9.5 9.5l5 5-2.5 6.5c-3-1-6.5-3.5-8.5-7l6-4.5z"/><path d="M7.5 15.5l2-2"/>' },
  reply: { t: "Odpovědět", d: '<path d="M9 14L4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 6 6v5"/>' },
  forward: { t: "Přeposlat", d: '<path d="M15 14l5-5-5-5"/><path d="M20 9H10a6 6 0 0 0-6 6v5"/>' },
  send: { t: "Odeslat", d: '<path d="M22 2L11 13"/><path d="M22 2l-7 20-4-9-9-4 20-7z"/>' },
  check: { t: "Fajfka", d: '<path d="M4 12.5l5 5L20 6.5"/>' },
  x: { t: "Křížek", d: '<path d="M6 6l12 12M18 6L6 18"/>' },
  flag: { t: "Vlajka", d: '<path d="M5 21V4"/><path d="M5 4h12l-2 4 2 4H5"/>' },
  star: { t: "Hvězda", d: '<path d="M12 3l2.8 5.7 6.2.9-4.5 4.4 1 6.2L12 17.3 6.5 20.2l1-6.2L3 9.6l6.2-.9L12 3z"/>' },
  warn: { t: "Výstraha", d: '<path d="M12 3L2 20h20L12 3z"/><path d="M12 10v4"/><path d="M12 17h.01"/>' },
  folder: { t: "Složka", d: '<path d="M3 6a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V6z"/>' },
  doc: { t: "Dokument", d: '<path d="M6 2h9l5 5v13a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2z"/><path d="M14 2v6h6"/><path d="M8 13h8M8 17h6"/>' },
  text: { t: "Text", d: '<path d="M5 6V4h14v2"/><path d="M12 4v16"/><path d="M9 20h6"/>' },
  clock: { t: "Hodiny", d: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>' },
  calendar: { t: "Kalendář", d: '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>' },
  user: { t: "Osoba", d: '<circle cx="12" cy="8" r="4"/><path d="M4 21v-1a7 7 0 0 1 14 0v1"/>' },
  home: { t: "Dům", d: '<path d="M3 11l9-7 9 7"/><path d="M5 10v10h14V10"/><path d="M10 20v-6h4v6"/>' },
  tag: { t: "Štítek", d: '<path d="M3 3h8l10 10-8 8L3 11V3z"/><circle cx="7.5" cy="7.5" r="1.5"/>' },
  phone: { t: "Telefon", d: '<path d="M5 3h4l2 5-2.5 1.5a11 11 0 0 0 6 6L16 13l5 2v4a2 2 0 0 1-2 2A16 16 0 0 1 3 5a2 2 0 0 1 2-2z"/>' },
  euro: { t: "Peníze", d: '<path d="M17 6a7 7 0 1 0 0 12"/><path d="M4 10h9M4 14h9"/>' },
  thumb: { t: "Palec nahoru", d: '<path d="M7 11v9H4v-9h3z"/><path d="M7 11l4-8a2 2 0 0 1 3 2l-1 5h6a2 2 0 0 1 2 2.3l-1.3 6A2 2 0 0 1 17.7 20H7"/>' },
  bell: { t: "Zvonek", d: '<path d="M6 16V11a6 6 0 0 1 12 0v5l2 2H4l2-2z"/><path d="M10 21h4"/>' },
  radon: { t: "Radiace", d: '<circle cx="12" cy="12" r="2"/><path d="M12 10L8 3a9 9 0 0 0-5 8h7"/><path d="M14 12h7a9 9 0 0 0-5-8l-4 6"/><path d="M11 14l-4 6.5a9 9 0 0 0 10 0L13 14"/>' },
  roof: { t: "Střecha", d: '<path d="M2 13L12 5l10 8"/><path d="M5 11v8h14v-8"/>' },
};

function iconSvg(name, cls) {
  const ic = ICONS[name];
  if (!ic) return "";
  return '<svg class="' + (cls || "ico") + '" viewBox="0 0 24 24" aria-hidden="true">' + ic.d + "</svg>";
}

/* ---------------------------------------------------------------- formát vkládaného textu */

const FONT_OPTIONS = [["", "písmo zprávy"], ["Aptos, Calibri, sans-serif", "Aptos"], ["Calibri, sans-serif", "Calibri"],
  ["Arial, sans-serif", "Arial"], ["'Segoe UI', sans-serif", "Segoe UI"], ["Verdana, sans-serif", "Verdana"],
  ["'Times New Roman', serif", "Times New Roman"], ["Consolas, 'Courier New', monospace", "Consolas"]];
const COLOR_OPTIONS = [["", "barva zprávy"], ["#000000", "černá"], ["#0C882A", "zelená"], ["#C82613", "červená"],
  ["#1F5FBF", "modrá"], ["#E07B00", "oranžová"], ["#7F7F7F", "šedá"], ["custom", "vlastní…"]];

function normFmt(f) {
  f = f && typeof f === "object" ? f : {};
  const o = {};
  if (f.font) o.font = String(f.font);
  const size = Number(f.size);
  if (size >= 6 && size <= 72) o.size = size;
  if (/^#[0-9a-f]{6}$/i.test(f.color || "")) o.color = f.color;
  if (f.bold) o.bold = true;
  if (f.italic) o.italic = true;
  if (f.underline) o.underline = true;
  return o;
}

/* CSS styl pro vkládaný text (prázdný = vložit bez formátu). */
function fmtStyle(f) {
  f = normFmt(f);
  const st = [];
  if (f.font) st.push("font-family:" + f.font);
  if (f.size) st.push("font-size:" + f.size + "pt");
  if (f.color) st.push("color:" + f.color);
  if (f.bold) st.push("font-weight:bold");
  if (f.italic) st.push("font-style:italic");
  if (f.underline) st.push("text-decoration:underline");
  return st.join(";");
}

/* Barvy kategorií Outlooku (Office.MailboxEnums.CategoryColor Preset0–24). */
const CATEGORY_COLORS = {
  Preset0: "#e7484f", Preset1: "#f68d38", Preset2: "#ab7b05", Preset3: "#fff100", Preset4: "#5fbe7d",
  Preset5: "#33baab", Preset6: "#a5b734", Preset7: "#2e6fbf", Preset8: "#9a6bce", Preset9: "#e6587b",
  Preset10: "#8b9bab", Preset11: "#4f6377", Preset12: "#a6a6a6", Preset13: "#575757", Preset14: "#191919",
  Preset15: "#b0282b", Preset16: "#c66218", Preset17: "#8d6205", Preset18: "#bfb300", Preset19: "#2d8a4e",
  Preset20: "#1f7e73", Preset21: "#73851b", Preset22: "#1e4f8c", Preset23: "#6b3fa0", Preset24: "#a8325a"
};

/* ---------------------------------------------------------------- formátovaný text (editor v Nastavení)
   Akce „Vložit text“ ukládá a.html (formátování jednotlivých slov) a a.text (prostý text pro zprávy bez HTML). */

const RICH_TAGS = new Set(["SPAN", "B", "STRONG", "I", "EM", "U", "BR", "DIV", "P", "FONT"]);
const RICH_STYLES = ["font-family", "font-size", "color", "font-weight", "font-style", "text-decoration", "text-decoration-line"];
const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

/* Ponechá jen bezpečné značky a styly písma (písmo, velikost, barva, B / I / U). */
function sanitizeRich(html) {
  const doc = new DOMParser().parseFromString("<div>" + String(html || "") + "</div>", "text/html");
  const root = doc.body.firstChild;
  (function clean(node) {
    for (const el of [...node.children]) {
      clean(el);
      if (!RICH_TAGS.has(el.tagName)) { el.replaceWith(...el.childNodes); continue; }
      let target = el;
      if (el.tagName === "FONT") {                       // <font color face> → <span style>
        target = doc.createElement("span");
        if (el.getAttribute("color")) target.style.color = el.getAttribute("color");
        if (el.getAttribute("face")) target.style.fontFamily = el.getAttribute("face");
        target.append(...el.childNodes);
        el.replaceWith(target);
      }
      const keep = RICH_STYLES.map(p => [p, target.style.getPropertyValue(p)]).filter(([, v]) => v);
      for (const at of [...target.attributes]) target.removeAttribute(at.name);
      keep.forEach(([p, v]) => target.style.setProperty(p, v));
      if (target.tagName === "SPAN" && !target.getAttribute("style")) target.replaceWith(...target.childNodes);
    }
  })(root);
  return root.innerHTML;
}

/* Prostý text z formátovaného (řádky zachované). */
function richToText(html) {
  const doc = new DOMParser().parseFromString("<div>" + String(html || "") + "</div>", "text/html");
  const root = doc.body.firstChild;
  root.querySelectorAll("br").forEach(e => e.replaceWith("\n"));
  root.querySelectorAll("div,p").forEach((e, i) => { if (e.previousSibling) e.before("\n"); });
  return root.textContent.replace(/\u00a0/g, " ");
}

function escText(s) { return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); }

/* Prostý text (+ starý jednotný formát celé akce) → HTML pro editor. */
function richFromText(text, fmt) {
  const html = escText(text).replace(/ {2}/g, " &nbsp;").replace(/\r?\n/g, "<br>");
  const st = fmtStyle(fmt);
  return st && html ? '<span style="' + st.replace(/"/g, "'") + '">' + html + "</span>" : html;
}

/* Akce s formátovaným textem: doplní html / text a převede starší jednotný formát (a.fmt). */
function normRichAction(a) {
  if (a.html) a.html = sanitizeRich(a.html);
  else a.html = richFromText(a.text, a.fmt);
  delete a.fmt;
  a.text = richToText(a.html);
  return a;
}

/* ---------------------------------------------------------------- výchozí panel
   Tlačítka Atelier panelu a skripty z DEK Skripty, přepsané na běžné akce (dají se upravit v Nastavení). */

const CONFIG_V = 2;
let _idSeq = 0;
function newId(p) { return (p || "x") + Date.now().toString(36) + (++_idSeq).toString(36) + Math.random().toString(36).slice(2, 5); }

function btnT(text, tip, actions, extra) { return Object.assign({ label: { mode: "text", text, icon: "" }, tip: tip || "", actions }, extra || {}); }
function btnI(icon, tip, actions, extra) { return Object.assign({ label: { mode: "icon", text: "", icon }, tip: tip || "", actions }, extra || {}); }

const KONTROLA_EMAILU_CODE = "let details = await this.compose.getComposeDetails();\n\nif (details.isPlainText) {\n  return \"Chyba: E-mail musí být ve formátu HTML.\";\n}\n\nlet body = details.body;\n\n// --- Nejprve odstraní VŠECHNY předchozí bannery (podle data-banner atributu) ---\nbody = body.replace(/<p[^>]*data-qt-banner=\"1\"[^>]*>[\\s\\S]*?<\\/p>/gi, \"\");\n\n// Vytvoří dočasný DOM pro parsování očištěného HTML\nconst parser = new DOMParser();\nconst doc = parser.parseFromString(body, \"text/html\");\nconst text = doc.body.innerText || doc.body.textContent;\n\n// Hledá číslo zakázky z fráze \"na akci XXXX-XXXXXX-XXX\"\nconst akceMatch = text.match(/na akci\\s+([A-Z0-9]+-[A-Z0-9]+-[A-Z0-9]+)/i);\n\n// Hledá číslo zakázky z cesty \"Rozpracované\\XXXX-XXXXXX-XXX\"\nconst slozkaMatch = text.match(/Rozpracovan[ée]\\\\([A-Z0-9]+-[A-Z0-9]+-[A-Z0-9]+)/i);\n\nconst baseStyle = `font-family:monospace;font-size:16px;font-weight:bold;margin:0 0 14px 0;`;\n\nlet banner;\n\nif (!akceMatch && !slozkaMatch) {\n  // Chybí obojí\n  banner = `<p data-qt-banner=\"1\" style=\"${baseStyle}color:orange;\">\n    ████████████████████ CHYBÍ AKCE I CESTA ████████████████████\n  </p>`;\n} else if (!akceMatch) {\n  // Chybí fráze \"na akci\"\n  banner = `<p data-qt-banner=\"1\" style=\"${baseStyle}color:orange;\">\n    ████████████████████ CHYBÍ AKCE ████████████████████\n  </p>`;\n} else if (!slozkaMatch) {\n  // Chybí cesta ke složce\n  banner = `<p data-qt-banner=\"1\" style=\"${baseStyle}color:orange;\">\n    ████████████████████ CHYBÍ CESTA ████████████████████\n  </p>`;\n} else {\n  // Obě čísla nalezena — porovnej je\n  const cisloAkce   = akceMatch[1].toUpperCase();\n  const cisloSlozka = slozkaMatch[1].toUpperCase();\n\n  if (cisloAkce === cisloSlozka) {\n    banner = `<p data-qt-banner=\"1\" style=\"${baseStyle}color:green;\">\n      ███████████████████████ V POŘÁDKU ███████████████████████\n    </p>`;\n  } else {\n    banner = `<p data-qt-banner=\"1\" style=\"${baseStyle}color:red;\">\n      ████████████████████ ROZDÍLNÉ ZAKÁZKY ████████████████████<br>\n      <span style=\"font-size:13px;font-weight:normal;\">\n        Akce: ${cisloAkce} &nbsp;|&nbsp; Složka: ${cisloSlozka}\n      </span>\n    </p>`;\n  }\n}\n\n// Vloží banner na začátek těla\nconst bodyTagMatch = body.match(/<body[^>]*>/i);\nif (bodyTagMatch) {\n  body = body.replace(bodyTagMatch[0], bodyTagMatch[0] + banner);\n} else {\n  body = banner + body;\n}\n\nawait this.compose.setComposeDetails({ body: body });";

function defaultConfig() {
  const sec = (title, rows, open = true) => ({ title, open, rows: rows.map(buttons => ({ buttons })) });
  const save = what => [{ type: "atelier.save", what }];
  const big = color => ({ font: "Aptos, Calibri, sans-serif", size: 14, color, bold: true });
  const script = color => ({ size: 15, color, bold: true });
  /* společný začátek skriptů kontrola / komplet / bez_kontroly */
  const kontrolaBase = [
    { type: "subject.removePrefixes" },
    { type: "subject.remove", text: "Ke kontrole -" },
    { type: "body.removeFirstLines", count: 6 },
  ];
  return withIds({
    v: CONFIG_V,
    sections: [
      sec("Uložit do složky", [[
        btnI("save", "Uložit e-mail i všechny přílohy", save("all")),
        btnI("mail", "Uložit jen e-mail (.eml)", save("email")),
        btnI("clip", "Uložit jen přílohy", save("att")),
      ]]),
      sec("Odevzdání zakázky", [[
        btnI("fire", "URGENT – přidá „URGENT“ na začátek předmětu", [{ type: "subject.status", status: "URGENT" }]),
        btnI("clipboard", "Ke kontrole – přidá „Ke kontrole - “ do předmětu", [{ type: "subject.status", status: "Ke kontrole" }]),
        btnI("pencil", "Rozpracované – přidá „Rozpracované - “ do předmětu", [{ type: "subject.status", status: "Rozpracované" }]),
        btnI("usercheck", "Kontrola VO – přidá „Kontrola VO - “ do předmětu", [{ type: "subject.status", status: "Kontrola VO" }]),
      ]]),
      sec("Kontrola zakázky", [[
        btnT("KONTROLA", "Vloží zelené KONTROLA na místo kurzoru", [{ type: "body.insertText", text: "KONTROLA", fmt: big("#0C882A") }], { bold: true, color: "green" }),
        btnT("BEZ KONTROLY", "Vloží červené BEZ KONTROLY na místo kurzoru", [{ type: "body.insertText", text: "BEZ KONTROLY", fmt: big("#C82613") }], { bold: true, color: "red" }),
      ]]),
      sec("Úpravy předmětu", [[
        btnT("1 prefix", "Nechá jen první prefix (RE:, FW: …) a smaže ostatní", [{ type: "subject.keepFirstPrefix" }]),
        btnT("Bez prefixů", "Smaže všechny prefixy (RE:, FW: …)", [{ type: "subject.removePrefixes" }]),
        btnT("Vyčistit", "Smaže prefixy i URGENT, Ke kontrole, Rozpracované, Kontrola VO", [{ type: "subject.clean" }]),
      ]]),
      sec("Skripty", [
        [
          btnT("bez_kontroly", "Vyčistí předmět, smaže 6 řádků a na 5. řádek vloží červené BEZ KONTROLY",
            [...kontrolaBase, { type: "body.insertTextAtLine", line: 5, text: "BEZ KONTROLY", fmt: script("#C82613") }]),
          btnT("DEL_KEK_URG", "Smaže z předmětu „Ke kontrole -“ a „URGENT |“",
            [{ type: "subject.remove", text: "Ke kontrole -" }, { type: "subject.remove", text: "URGENT |" }]),
        ],
        [
          btnT("komplet", "Vyčistí předmět, smaže 6 řádků a na 5. řádek vloží zelené KONTROLA ŠTĚPÁN",
            [...kontrolaBase, { type: "body.insertTextAtLine", line: 5, text: "KONTROLA ŠTĚPÁN", fmt: script("#008000") }]),
          btnT("kontrola", "Vyčistí předmět, smaže 6 řádků a na 5. řádek vloží zelené KONTROLA ŠTĚPÁN",
            [...kontrolaBase, { type: "body.insertTextAtLine", line: 5, text: "KONTROLA ŠTĚPÁN", fmt: script("#008000") }]),
        ],
        [
          btnT("kontrola_emailu", "Porovná číslo zakázky v textu „na akci …“ a v cestě a nahoru vloží barevný pruh",
            [{ type: "code.run", code: KONTROLA_EMAILU_CODE }]),
          btnT("vycisti", "Smaže z předmětu prefixy a „Ke kontrole -“",
            [{ type: "subject.removePrefixes" }, { type: "subject.remove", text: "Ke kontrole -" }]),
        ],
      ]),
      sec("Moje quicktexty", [[
        btnT("Podklady", "Vloží text s podklady na místo kurzoru", [{ type: "body.insertText", text: "Dobrý den,\n\nv příloze posílám upravené podklady.\n\nS pozdravem" }]),
      ]]),
    ],
  });
}

/* Doplní chybějící id a opraví strukturu (po importu / ze starší verze). */
function withIds(cfg) {
  const c = cfg && typeof cfg === "object" ? cfg : {};
  c.v = CONFIG_V;
  c.sections = (Array.isArray(c.sections) ? c.sections : []).map(s => ({
    id: s.id || newId("s"),
    title: String(s.title || "Sekce"),
    open: s.open !== false,
    rows: (Array.isArray(s.rows) ? s.rows : []).map(r => ({
      id: r.id || newId("r"),
      buttons: (Array.isArray(r.buttons) ? r.buttons : []).slice(0, MAX_COLS).map(normButton),
    })).filter(r => r.buttons.length),
  }));
  return c;
}

function normButton(b) {
  b = b || {};
  const l = b.label || {};
  return {
    id: b.id || newId("b"),
    label: { mode: l.mode === "icon" ? "icon" : "text", text: String(l.text || ""), icon: ICONS[l.icon] ? l.icon : "" },
    tip: String(b.tip || ""),
    bold: !!b.bold,
    italic: !!b.italic,
    underline: !!b.underline,
    color: ["green", "red", "accent"].includes(b.color) ? b.color : "",
    actions: (Array.isArray(b.actions) ? b.actions : []).filter(a => a && ACTIONS[a.type]).map(a => {
      if (a.type === "atelier.save") delete a.podklady;      // volba PODKLADY zrušena
      return ACTIONS[a.type].fields.some(f => f.type === "rich") ? normRichAction(a) : a;
    }),
  };
}

function emptyButton() { return normButton({ label: { mode: "text", text: "" }, actions: [] }); }

/* CSS třídy vzhledu popisku tlačítka. */
function labelClasses(b) {
  return (b.label.mode === "icon" ? " icon-btn" : "") + (b.bold ? " kw-btn" : "") + (b.italic ? " lb-i" : "") + (b.underline ? " lb-u" : "") +
    (b.color === "green" ? " kw-green" : b.color === "red" ? " kw-red" : b.color === "accent" ? " kw-accent" : "");
}

/* Režim tlačítka: "both" jen když všechny jeho akce jdou i při čtení. */
function buttonMode(b) {
  if (!b.actions.length) return "none";
  return b.actions.every(a => ACTIONS[a.type] && ACTIONS[a.type].mode === "both") ? "both" : "compose";
}

/* ---------------------------------------------------------------- validace akcí */

const EMAIL_RE = /^[^\s@<>;,]+@[^\s@<>;,]+\.[^\s@<>;,]+$/;
function splitEmails(s) { return String(s || "").split(/[;,\s]+/).map(x => x.trim()).filter(Boolean); }

/* Vrátí text chyby pole, nebo "". */
function fieldError(a, f) {
  const v = a[f.k];
  if (f.type === "rich") return f.required && !String(a.text || "").trim() ? f.required : "";
  if (f.type === "number") {
    if (f.required && !(Number(v) >= (f.min || 0) && v !== "" && v !== undefined)) return f.required;
    return "";
  }
  if (f.validate === "emails" || f.validate === "emailsOptional") {
    const list = splitEmails(v);
    if (!list.length) return f.validate === "emails" ? f.required : "";
    const bad = list.filter(x => !EMAIL_RE.test(x));
    return bad.length ? "Neplatná adresa: " + bad.join(", ") : "";
  }
  if (f.required && f.type !== "checkbox" && f.type !== "select" && !String(v == null ? "" : v).trim()) return f.required;
  return "";
}

/* Chyby tlačítka – seznam textů (prázdný = v pořádku). */
function buttonErrors(b, cols) {
  const errs = [];
  const max = LABEL_MAX[cols] || LABEL_MAX[MAX_COLS];
  if (b.label.mode === "icon" && !b.label.icon) errs.push("Vyberte ikonu.");
  if (b.label.mode === "text") {
    if (!b.label.text.trim()) errs.push("Zadejte text tlačítka.");
    else if ([...b.label.text].length > max) errs.push("Text tlačítka je delší než " + max + " znaků.");
  }
  if (!b.actions.length) errs.push("Přidejte aspoň jednu akci.");
  b.actions.forEach((a, i) => {
    for (const f of ACTIONS[a.type].fields) { const e = fieldError(a, f); if (e) errs.push("Akce " + (i + 1) + ": " + e); }
  });
  return errs;
}

/* ---------------------------------------------------------------- uložení
   Konfigurace se ukládá do nastavení doplňku v Outlooku (roamingSettings, max. ~32 KB),
   záložně do prohlížeče. Funkce getSetting / setSetting jsou v settings.js. */

function loadConfig() {
  let raw = getSetting(CONFIG_KEY, null);
  if (!raw) return defaultConfig();
  try {
    if (typeof raw === "string") raw = JSON.parse(raw);
    if (raw.v !== CONFIG_V) return defaultConfig();   // starší testovací verze panelu
    return withIds(raw);
  } catch (e) { return defaultConfig(); }
}

/* Konfigurace bez id (pro export a úsporné uložení). */
function stripIds(cfg) {
  return {
    v: CONFIG_V,
    sections: cfg.sections.map(s => ({
      title: s.title, open: s.open,
      rows: s.rows.map(r => ({ buttons: r.buttons.map(b => {
        const o = { label: b.label.mode === "icon" ? { mode: "icon", icon: b.label.icon } : { mode: "text", text: b.label.text }, actions: b.actions };
        if (b.tip) o.tip = b.tip;
        if (b.bold) o.bold = true;
        if (b.italic) o.italic = true;
        if (b.underline) o.underline = true;
        if (b.color) o.color = b.color;
        return o;
      }) })),
    })),
  };
}

/* Odhad velikosti nastavení v Outlooku (bajty JSONu). */
function settingsSize(state) {
  return JSON.stringify(stripIds(state.config)).length + 200;
}
const ROAMING_LIMIT = 31000;
