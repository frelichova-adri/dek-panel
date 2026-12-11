/*
 * Spouštěč skriptů DEK Skripty.
 *
 * 1) Skripty "pravidla" (.json) – vytvořené v okně Upravit skripty:
 *      { "name": "...", "actions": [ { "type": "subject.prepend", "text": "..." }, ... ] }
 *
 * 2) Skripty "vlastní kód" (.txt / .js) ve stylu QuickText / Shared Email Templates.
 *    Kód dostane jako `this`:
 *      this.compose.getComposeDetails()  -> { subject, body, isPlainText, plainTextBody, to, cc, bcc }
 *      this.compose.setComposeDetails({ subject?, body?, plainTextBody? })
 *      this.item, this.Office
 *    Kód běží jako tělo async funkce (funguje top-level await i return). Nečekané
 *    `(async () => { ... })()` jsou podporované – runner počká na všechna volání compose.
 */
(function () {
  "use strict";

  const AsyncFunction = Object.getPrototypeOf(async function () {}).constructor;

  // ------------------------------------------------------------------ Office.js

  function call(fn) {
    return new Promise((resolve, reject) =>
      fn((r) =>
        r.status === Office.AsyncResultStatus.Succeeded
          ? resolve(r.value)
          : reject(new Error(r.error ? r.error.message : "Chyba Office.js"))
      )
    );
  }

  const recipients = async (field) => {
    if (!field || !field.getAsync) return [];
    const list = await call((cb) => field.getAsync(cb));
    return list.map((r) => ({ name: r.displayName, email: r.emailAddress }));
  };

  async function getComposeDetails(item) {
    const C = Office.CoercionType;
    const [subject, bodyType] = await Promise.all([
      call((cb) => item.subject.getAsync(cb)),
      call((cb) => item.body.getTypeAsync(cb)),
    ]);
    const isPlainText = bodyType === C.Text;
    const plainTextBody = await call((cb) => item.body.getAsync(C.Text, cb));
    const body = isPlainText ? plainTextBody : await call((cb) => item.body.getAsync(C.Html, cb));
    const [to, cc, bcc] = await Promise.all([recipients(item.to), recipients(item.cc), recipients(item.bcc)]);
    return { subject, body, isPlainText, plainTextBody, to, cc, bcc };
  }

  async function setComposeDetails(item, details) {
    if (!details) return;
    const C = Office.CoercionType;
    if (typeof details.subject === "string") {
      await call((cb) => item.subject.setAsync(details.subject, cb));
    }
    if (typeof details.body === "string" || typeof details.plainTextBody === "string") {
      const bodyType = await call((cb) => item.body.getTypeAsync(cb));
      if (typeof details.body === "string") {
        const coercionType = bodyType === C.Html ? C.Html : C.Text;
        await call((cb) => item.body.setAsync(details.body, { coercionType }, cb));
      } else {
        await call((cb) => item.body.setAsync(details.plainTextBody, { coercionType: C.Text }, cb));
      }
    }
  }

  function composeItem() {
    const item = Office.context.mailbox && Office.context.mailbox.item;
    if (!item || !item.body || !item.subject || !item.subject.setAsync) {
      throw new Error("Skripty lze spouštět jen v rozepsané zprávě (nová zpráva / odpověď / přeposlání).");
    }
    return item;
  }

  const tick = (ms) => new Promise((r) => setTimeout(r, ms));

  // ------------------------------------------------------------------ vlastní kód

  async function runScript(code) {
    const item = composeItem();
    const pending = new Set();
    const errors = [];
    const track = (p) => {
      pending.add(p);
      p.then(() => pending.delete(p), (e) => { pending.delete(p); errors.push(e); });
      return p;
    };
    const onUnhandled = (ev) => { errors.push(ev.reason); ev.preventDefault(); };
    window.addEventListener("unhandledrejection", onUnhandled);

    let result;
    try {
      let fn;
      try {
        fn = new AsyncFunction(code);
      } catch (e) {
        throw new Error("Syntaktická chyba ve skriptu: " + e.message);
      }
      const ctx = {
        item,
        Office,
        compose: {
          getComposeDetails: () => track(getComposeDetails(item)),
          setComposeDetails: (d) => track(setComposeDetails(item, d)),
        },
      };
      result = await fn.call(ctx);

      // Počkej na "odpojené" operace (async IIFE bez await), dokud se stav neustálí.
      let idleRounds = 0;
      while (idleRounds < 3) {
        if (pending.size) { idleRounds = 0; await Promise.allSettled([...pending]); }
        else idleRounds++;
        await tick(50);
      }
    } finally {
      await tick(50);
      window.removeEventListener("unhandledrejection", onUnhandled);
    }
    return { result, errors: [...new Set(errors)] };
  }

  // ------------------------------------------------------------------ pravidla

  const PREFIXES = [
    /^(re:\s|r:\s|aw:\s|antw:\s|antwort:\s|odp:\s|odp\.:\s)/i,
    /^(fwd:\s|fw:\s|wg:\s|wt:\s|wtrlt:\s|př:\s|pr:\s)/i,
    /^(re-\d+:\s|re\[\d+\]:\s)/i,
    /^(\*\*\*\*spam\*\*\*\*\s|\[spam\]\s|\[spam\?\s?\]\s)/i,
    /^(automatische antwort:\s|automatická odpověď:\s)/i,
    /^(\[extern\]\s-\s|\[extern\]:\s|\[extern\]\s|extern:\s|\[external\]\s)/i,
    /^(\[probable suspicious urls\]\s)/i,
  ];

  function removePrefixes(s) {
    let prev;
    do {
      prev = s;
      for (const re of PREFIXES) s = s.replace(re, "").trim();
    } while (s !== prev);
    return s;
  }

  const escRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const tidy = (s) => s.replace(/\s{2,}/g, " ").trim();

  function applySubject(subject, a) {
    const text = (a.text || "").trim();
    switch (a.type) {
      case "subject.prepend":
        if (!text || subject.toLowerCase().startsWith(text.toLowerCase())) return subject;
        return tidy(text + " " + subject);
      case "subject.append":
        if (!text || subject.toLowerCase().endsWith(text.toLowerCase())) return subject;
        return tidy(subject + " " + text);
      case "subject.remove":
        if (!text) return subject;
        return tidy(subject.replace(new RegExp(escRe(text), "gi"), " ").replace(/^\s*[-–—|:]\s+/, ""));
      case "subject.removePrefixes":
        return removePrefixes(subject);
      default:
        return subject;
    }
  }

  // --- tělo HTML: "řádky" = to, co uživatel vidí jako řádky (bloky div/p/li/… a zalomení <br>)

  const BLOCK = new Set(["DIV", "P", "LI", "H1", "H2", "H3", "H4", "H5", "H6", "TR", "TABLE", "BLOCKQUOTE", "PRE", "UL", "OL", "HR"]);

  /** Vrátí pozice konců řádků v dokumentovém pořadí: [{ node }] – řádek končí ZA uzlem `node`. */
  function lineEnds(root) {
    const ends = [];
    let pending = false; // od posledního konce řádku přibyl viditelný obsah
    (function walk(node) {
      for (let child = node.firstChild; child; child = child.nextSibling) {
        if (child.nodeType === 3) {
          if (/[^\s\u200b]/.test(child.nodeValue.replace(/\u00a0/g, "x"))) pending = true;
        } else if (child.nodeType === 1) {
          const tag = child.tagName;
          if (tag === "BR") { ends.push(child); pending = false; continue; }
          if (tag === "IMG" || tag === "HR") pending = true;
          if (tag === "STYLE" || tag === "SCRIPT" || tag === "HEAD") continue;
          if (BLOCK.has(tag) && pending) {
            // řádek končí těsně před blokem – označíme místo prázdným textovým uzlem
            const mark = child.ownerDocument.createTextNode("");
            node.insertBefore(mark, child);
            ends.push(mark);
            pending = false;
          }
          walk(child);
          if (BLOCK.has(tag) && pending) { ends.push(child); pending = false; }
        }
      }
    })(root);
    if (pending) ends.push(root.lastChild || root);
    return ends;
  }

  /** Pokud je `node` posledním obsahem bloku, posune konec řádku až za ten blok (čistší HTML). */
  function climb(node, root) {
    for (;;) {
      const parent = node.parentNode;
      if (!parent || parent === root || !BLOCK.has(parent.tagName)) return node;
      let next = node.nextSibling;
      while (next && next.nodeType === 3 && !next.nodeValue.trim()) next = next.nextSibling;
      if (next) return node;
      node = parent;
    }
  }

  /** Formátovaný text akce (HTML z editoru v Nastavení, vyčištěný), nebo prostý text převedený na HTML. */
  function actionHtml(a) {
    if (a.html && typeof sanitizeRich === "function") return sanitizeRich(a.html);
    return escHtml(String(a.text || "")).replace(/ {2}/g, " &nbsp;").replace(/\r?\n/g, "<br>");
  }

  function lineElement(doc, a) {
    const div = doc.createElement("div");
    div.innerHTML = actionHtml(a);
    return div;
  }

  function emptyLine(doc) {
    const d = doc.createElement("div");
    d.appendChild(doc.createElement("br"));
    return d;
  }

  function applyBodyHtml(html, actions) {
    const doc = new DOMParser().parseFromString(html, "text/html");
    const body = doc.body;
    for (const a of actions) {
      if (a.type === "body.removeFirstLines") {
        const n = Math.max(0, parseInt(a.count, 10) || 0);
        if (!n) continue;
        const ends = lineEnds(body);
        const range = doc.createRange();
        range.setStart(body, 0);
        if (ends.length <= n) range.setEnd(body, body.childNodes.length);
        else range.setEndAfter(climb(ends[n - 1], body));
        range.deleteContents();
        // odstraň prázdné obaly, které po mazání zůstaly na začátku
        while (body.firstElementChild && body.firstChild === body.firstElementChild &&
               !body.firstElementChild.textContent.trim() && !body.firstElementChild.querySelector("img,br,table") &&
               BLOCK.has(body.firstElementChild.tagName)) {
          body.firstElementChild.remove();
        }
      } else if (a.type === "body.insertTextAtLine") {
        if (!String(a.text || "").length) continue;
        const line = Math.max(1, parseInt(a.line, 10) || 1);
        const el = lineElement(doc, a);
        const ends = lineEnds(body);
        if (line === 1) {
          body.insertBefore(el, body.firstChild);
        } else if (ends.length >= line - 1) {
          const after = climb(ends[line - 2], body);
          if (after === body) body.appendChild(el);
          else after.parentNode.insertBefore(el, after.nextSibling);
        } else {
          for (let i = ends.length; i < line - 1; i++) body.appendChild(emptyLine(doc));
          body.appendChild(el);
        }
      }
    }
    return /<html[\s>]/i.test(html) ? "<!DOCTYPE html>" + doc.documentElement.outerHTML : body.innerHTML;
  }

  function applyBodyText(text, actions) {
    let lines = text.split(/\r?\n/);
    for (const a of actions) {
      if (a.type === "body.removeFirstLines") {
        lines = lines.slice(Math.max(0, parseInt(a.count, 10) || 0));
      } else if (a.type === "body.insertTextAtLine" && String(a.text || "").length) {
        const idx = Math.max(1, parseInt(a.line, 10) || 1) - 1;
        while (lines.length < idx) lines.push("");
        lines.splice(idx, 0, ...String(a.text).split(/\r?\n/));
      }
    }
    return lines.join("\r\n");
  }

  /** Čistá transformace – bez Office.js, kvůli testům a náhledu. */
  function transform(details, rule) {
    const actions = (rule && rule.actions) || [];
    const subjectActions = actions.filter((a) => String(a.type).startsWith("subject."));
    const bodyActions = actions.filter((a) => String(a.type).startsWith("body."));
    const out = {};
    if (subjectActions.length) {
      out.subject = subjectActions.reduce(applySubject, details.subject || "");
    }
    if (bodyActions.length) {
      if (details.isPlainText) out.plainTextBody = applyBodyText(details.plainTextBody || "", bodyActions);
      else out.body = applyBodyHtml(details.body || "", bodyActions);
    }
    return out;
  }

  const escHtml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

  /** Vloží text na místo kurzoru (nebo místo označeného textu) v rozepsané zprávě. */
  async function insertAtCursor(item, a) {
    const C = Office.CoercionType;
    const text = String(a.text || "");
    const bodyType = await call((cb) => item.body.getTypeAsync(cb));
    if (bodyType === C.Html) {
      let html = actionHtml(a);
      // za formátovaný text mezera bez formátu, aby se dál psalo normálně
      if (/style=/i.test(html)) html += "&nbsp;";
      await call((cb) => item.body.setSelectedDataAsync(html, { coercionType: C.Html }, cb));
    } else {
      await call((cb) => item.body.setSelectedDataAsync(text, { coercionType: C.Text }, cb));
    }
  }

  async function runRules(rule) {
    const item = composeItem();
    const actions = (rule && Array.isArray(rule.actions) ? rule.actions : []).filter((a) => a && a.type);
    if (!actions.length) throw new Error("Skript neobsahuje žádné akce.");

    // Předmět – všechny akce najednou.
    const subjectActions = actions.filter((a) => String(a.type).startsWith("subject."));
    if (subjectActions.length) {
      const subject = await call((cb) => item.subject.getAsync(cb));
      await call((cb) => item.subject.setAsync(subjectActions.reduce(applySubject, subject || ""), cb));
    }

    // Tělo – akce v pořadí, v jakém jsou ve skriptu.
    for (const a of actions) {
      if (a.type === "body.insertText") {
        if (String(a.text || "").length) await insertAtCursor(item, a);
      } else if (a.type === "body.removeFirstLines" || a.type === "body.insertTextAtLine") {
        const details = await getComposeDetails(item);
        await setComposeDetails(item, transform(details, { actions: [a] }));
      }
    }
    return { result: undefined, errors: [] };
  }

  /** Spustí skript podle typu souboru. */
  function runAny(path, text) {
    if (/\.json$/i.test(path)) {
      let rule;
      try { rule = JSON.parse(text); } catch (e) { throw new Error("Soubor skriptu je poškozený: " + e.message); }
      return runRules(rule);
    }
    return runScript(text);
  }

  window.DekRunner = { runScript, runRules, runAny, transform };
})();
