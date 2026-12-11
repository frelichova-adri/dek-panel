/* Zprávy mezi panelem a oknem nastavení (Office Dialog API).
   Delší obsah (podpis s formátováním, velký panel) se posílá po částech. */

const MSG_CHUNK = 20000;

/* send = funkce, která odešle jeden řetězec (messageParent / dialog.messageChild). */
function sendMsg(send, type, payload) {
  const data = JSON.stringify(payload === undefined ? null : payload);
  const id = Math.random().toString(36).slice(2);
  const n = Math.max(1, Math.ceil(data.length / MSG_CHUNK));
  for (let i = 0; i < n; i++) send(JSON.stringify({ t: type, id, i, n, d: data.slice(i * MSG_CHUNK, (i + 1) * MSG_CHUNK) }));
}

/* Vrátí funkci pro zpracování příchozích řetězců; po složení celé zprávy zavolá onMessage(type, payload). */
function msgReceiver(onMessage) {
  const parts = {};
  return raw => {
    let m; try { m = JSON.parse(raw); } catch (e) { return; }
    if (!m || !m.t || !m.id) return;
    const p = parts[m.id] || (parts[m.id] = { got: 0, d: [] });
    if (p.d[m.i] == null) { p.d[m.i] = m.d; p.got++; }
    if (p.got === m.n) {
      delete parts[m.id];
      let payload = null;
      try { payload = JSON.parse(p.d.join("")); } catch (e) { return; }
      onMessage(m.t, payload);
    }
  };
}
