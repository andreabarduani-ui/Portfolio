// site/js/chat.js - widget chat minimale, zero dipendenze
// Dev:  window.CHAT_ENDPOINT = "http://localhost:8787/api/chat"
// Prod (Netlify): window.CHAT_ENDPOINT = "/.netlify/functions/chat"
(function () {
  var ENDPOINT = window.CHAT_ENDPOINT || "http://localhost:8787/api/chat";

  var fab = document.createElement("button");
  fab.textContent = "Chat";
  fab.style.cssText = "position:fixed;bottom:20px;right:20px;z-index:9999;padding:12px 18px;border-radius:24px;border:0;cursor:pointer;font:600 14px system-ui;background:#6d28d9;color:#fff;box-shadow:0 4px 16px rgba(0,0,0,.25)";

  var panel = document.createElement("div");
  panel.style.cssText = "position:fixed;bottom:76px;right:20px;width:340px;max-width:90vw;height:440px;display:none;flex-direction:column;background:#fff;border-radius:14px;box-shadow:0 8px 32px rgba(0,0,0,.25);overflow:hidden;z-index:9999;font:14px system-ui";

  var log = document.createElement("div");
  log.style.cssText = "flex:1;overflow-y:auto;padding:12px;display:flex;flex-direction:column;gap:8px";
  var form = document.createElement("form");
  form.style.cssText = "display:flex;border-top:1px solid #eee";
  var input = document.createElement("input");
  input.placeholder = "Chiedi qualcosa sul portfolio...";
  input.style.cssText = "flex:1;border:0;padding:12px;outline:none";
  var send = document.createElement("button");
  send.textContent = "Invia";
  send.style.cssText = "border:0;background:#6d28d9;color:#fff;padding:0 16px;cursor:pointer";
  form.appendChild(input); form.appendChild(send);
  panel.appendChild(log); panel.appendChild(form);
  document.body.appendChild(fab); document.body.appendChild(panel);

  fab.onclick = function () {
    panel.style.display = panel.style.display === "none" ? "flex" : "none";
  };

  function addMsg(text, who) {
    var d = document.createElement("div");
    d.textContent = text;
    d.style.cssText = "max-width:85%;padding:8px 12px;border-radius:12px;" +
      (who === "me" ? "align-self:flex-end;background:#6d28d9;color:#fff" : "align-self:flex-start;background:#f1f0f5;color:#111");
    log.appendChild(d); log.scrollTop = log.scrollHeight;
  }

  form.onsubmit = async function (e) {
    e.preventDefault();
    var msg = input.value.trim();
    if (!msg) return;
    input.value = "";
    addMsg(msg, "me");
    addMsg("...", "bot");
    try {
      var res = await fetch(ENDPOINT, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ message: msg })
      });
      var data = await res.json();
      log.lastChild.textContent = data.reply || "Errore: nessuna risposta.";
    } catch (err) {
      log.lastChild.textContent = "Errore di rete: " + err.message;
    }
  };
})();
