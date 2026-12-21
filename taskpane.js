/* Module Outlook « Rattacher au dossier » — Cabinet Charly AVISSEAU
   Enregistre le courriel (.eml) et ses pièces jointes dans le dossier OneDrive de l'affaire
   (OneDrive > DOSSIERS CABINET > <dossier> > <sous-dossier>) et classe le courriel dans Outlook. */
(function () {
  "use strict";
  var CFG = window.RATTACHEMENT_CONFIG || {};
  var ROOT = CFG.rootFolder || "DOSSIERS CABINET";
  var CATS = CFG.categories || ["1-Correspondances", "2-Procédures", "3-Nos pièces", "4-Pièces adverses", "5-Financier", "6-RPVA", "7-Jurisprudence"];
  var SCOPES = ["User.Read", "Files.ReadWrite"];
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var OWN = /@avisseau-avocat\.com$/i;
  var state = { dossiers: [], chosen: null, items: [], tok: null, tokExp: 0, pca: null, busy: false };

  function $(id) { return document.getElementById(id); }
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
  function norm(s) { return String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase(); }
  function msg(t, err) { var m = $("msg"); if (!t) { m.hidden = true; return; } m.hidden = false; m.className = "msg" + (err ? " err" : ""); m.textContent = t; }
  function size(n) { n = +n || 0; return n > 1048576 ? (n / 1048576).toFixed(1).replace(".", ",") + " Mo" : Math.max(1, Math.round(n / 1024)) + " Ko"; }
  function ymd(d) { d = d ? new Date(d) : new Date(); return d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2); }
  function clean(n) { return String(n || "").replace(/["*:<>?\/\\|\u0000-\u001f]+/g, " - ").replace(/\s+/g, " ").replace(/^[.\s]+|[.\s]+$/g, "").slice(0, 180) || "Document"; }
  function cfgOk() { return CFG.clientId && !/A-COMPLETER/.test(CFG.clientId); }

  /* ---------- connexion Microsoft (NAA, puis fenêtre de connexion en secours) ---------- */
  function msalConf(redirect) {
    return { auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/" + (CFG.tenantId && !/A-COMPLETER/.test(CFG.tenantId) ? CFG.tenantId : "organizations"), redirectUri: redirect }, cache: { cacheLocation: "localStorage" } };
  }
  function base() { return location.origin + location.pathname.replace(/[^\/]*$/, ""); }
  function viaDialog() {
    return new Promise(function (res, rej) {
      Office.context.ui.displayDialogAsync(base() + "auth.html", { height: 60, width: 30 }, function (ar) {
        if (ar.status !== Office.AsyncResultStatus.Succeeded) { rej(new Error("Fenêtre de connexion bloquée : " + (ar.error && ar.error.message))); return; }
        var dlg = ar.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, function (a) {
          dlg.close(); var m = {}; try { m = JSON.parse(a.message); } catch (e) { }
          if (m.token) res({ accessToken: m.token, expiresOn: m.exp ? new Date(m.exp) : new Date(Date.now() + 3000e3) }); else rej(new Error(m.error || "Connexion refusée"));
        });
        dlg.addEventHandler(Office.EventType.DialogEventReceived, function () { rej(new Error("Connexion annulée")); });
      });
    });
  }
  async function token() {
    if (state.tok && Date.now() < state.tokExp - 60000) return state.tok;
    var r = null;
    try {
      if (!state.pca && window.msal && msal.createNestablePublicClientApplication) state.pca = await msal.createNestablePublicClientApplication(msalConf(base() + "taskpane.html"));
      if (state.pca) {
        try { r = await state.pca.acquireTokenSilent({ scopes: SCOPES }); }
        catch (e) { r = await state.pca.acquireTokenPopup({ scopes: SCOPES }); }
      }
    } catch (e) { r = null; }
    if (!r) r = await viaDialog();
    state.tok = r.accessToken; state.tokExp = r.expiresOn ? +new Date(r.expiresOn) : Date.now() + 3000e3;
    return state.tok;
  }
  async function g(path, opt) {
    opt = opt || {};
    var t = await token(), h = { Authorization: "Bearer " + t };
    if (opt.json) h["Content-Type"] = "application/json";
    var r = await fetch(path.indexOf("https://") === 0 ? path : GRAPH + path, { method: opt.method || "GET", headers: Object.assign(h, opt.headers || {}), body: opt.json ? JSON.stringify(opt.json) : opt.body });
    if (!r.ok) { var tx = ""; try { tx = await r.text(); } catch (e) { } var er = new Error("OneDrive (" + r.status + ") : " + tx.slice(0, 240)); er.status = r.status; throw er; }
    if (r.status === 204) return null;
    return (r.headers.get("content-type") || "").indexOf("json") >= 0 ? r.json() : r.text();
  }
  function enc(p) { return p.split("/").map(encodeURIComponent).join("/"); }

  /* ---------- dossiers OneDrive ---------- */
  async function loadDossiers(force) {
    var cache = null; try { cache = JSON.parse(localStorage.getItem("rat.dossiers") || "null"); } catch (e) { }
    if (!force && cache && Date.now() - cache.at < 6 * 3600e3) { state.dossiers = cache.list; return; }
    var out = [], url = "/me/drive/root:/" + enc(ROOT) + ":/children?$select=id,name,folder,webUrl&$top=999";
    while (url) { var j = await g(url); (j.value || []).forEach(function (x) { if (x.folder) out.push({ id: x.id, name: x.name, url: x.webUrl }); }); url = j["@odata.nextLink"] || null; }
    out.sort(function (a, b) { return a.name.localeCompare(b.name, "fr"); });
    state.dossiers = out; try { localStorage.setItem("rat.dossiers", JSON.stringify({ at: Date.now(), list: out })); } catch (e) { }
  }
  async function subfolder(parentId, name) {
    var j = await g("/me/drive/items/" + parentId + "/children?$select=id,name,folder&$top=999");
    var f = (j.value || []).find(function (x) { return x.folder && norm(x.name) === norm(name); });
    if (f) return f.id;
    var c = await g("/me/drive/items/" + parentId + "/children", { method: "POST", json: { name: name, folder: {}, "@microsoft.graph.conflictBehavior": "rename" } });
    return c.id;
  }
  async function upload(parentId, name, bytes) {
    var p = "/me/drive/items/" + parentId + ":/" + encodeURIComponent(name) + ":";
    if (bytes.length <= 4 * 1024 * 1024) return g(p + "/content?@microsoft.graph.conflictBehavior=rename", { method: "PUT", body: bytes, headers: { "Content-Type": "application/octet-stream" } });
    var s = await g(p + "/createUploadSession", { method: "POST", json: { item: { "@microsoft.graph.conflictBehavior": "rename" } } });
    var CH = 10 * 327680, last = null;
    for (var i = 0; i < bytes.length; i += CH) {
      var part = bytes.subarray(i, Math.min(i + CH, bytes.length));
      var r = await fetch(s.uploadUrl, { method: "PUT", headers: { "Content-Range": "bytes " + i + "-" + (i + part.length - 1) + "/" + bytes.length }, body: part });
      if (!r.ok && r.status !== 202) throw new Error("Envoi interrompu (" + r.status + ")");
      if (r.status === 200 || r.status === 201) last = await r.json();
    }
    return last;
  }

  /* ---------- courriel courant ---------- */
  function item() { return Office.context.mailbox.item; }
  function fromOf(it) { var f = it.from || it.sender || {}; return { name: f.displayName || "", email: String(f.emailAddress || "").toLowerCase() }; }
  function b64ToBytes(b64) { var s = atob(b64), a = new Uint8Array(s.length); for (var i = 0; i < s.length; i++) a[i] = s.charCodeAt(i); return a; }
  function utf8(s) { return new TextEncoder().encode(s); }
  function call(fn, ctx, args) { return new Promise(function (res, rej) { fn.apply(ctx, (args || []).concat([function (ar) { ar.status === Office.AsyncResultStatus.Succeeded ? res(ar.value) : rej(ar.error || new Error("Erreur Outlook")); }])); }); }
  function guessCat(name, from) {
    var n = norm(name);
    if (/e-?barreau|rpva|avocat-conseil\.fr|justice\.fr/.test(from.email)) return "6-RPVA";
    if (/conclusion|assignation|jugement|ordonnance|arret|requete|signification|proces-verbal|bordereau|declaration d.appel|notification/.test(n)) return "2-Procédures";
    if (/facture|honoraire|releve|devis|avoir|reglement|virement|sepa/.test(n)) return "5-Financier";
    if (/^piece|^p\.? ?\d|^pce/.test(n)) return OWN.test(from.email) ? "3-Nos pièces" : "4-Pièces adverses";
    return "1-Correspondances";
  }
  async function mailBytes(it) {
    if (it.getAsFileAsync) { try { var b = await call(it.getAsFileAsync, it, [{}]); return b64ToBytes(b); } catch (e) { } }
    /* secours : courriel reconstitué (texte et mise en page, sans les images intégrées) */
    var html = ""; try { html = await call(it.body.getAsync, it.body, [Office.CoercionType.Html]); } catch (e) { }
    function b64u(s) { var bytes = utf8(s), bin = ""; for (var i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]); return btoa(bin); }
    function hdr(s) { return /^[\x20-\x7e]*$/.test(s) ? s : "=?UTF-8?B?" + b64u(s) + "?="; }
    function ad(a) { return a ? (a.displayName ? hdr(a.displayName) + " <" + a.emailAddress + ">" : a.emailAddress) : ""; }
    var lines = ["From: " + ad(it.from), "To: " + (it.to || []).map(ad).join(", ")];
    if ((it.cc || []).length) lines.push("Cc: " + it.cc.map(ad).join(", "));
    lines.push("Subject: " + hdr(it.subject || ""), "Date: " + new Date(it.dateTimeCreated || Date.now()).toUTCString(), "MIME-Version: 1.0", "Content-Type: text/html; charset=\"utf-8\"", "Content-Transfer-Encoding: base64", "", b64u(html || "").replace(/.{1,76}/g, "$&\r\n"));
    return utf8(lines.join("\r\n"));
  }

  function renderItems() {
    var it = item(), f = fromOf(it), box = $("items");
    var atts = (it.attachments || []).filter(function (a) { return !a.isInline; });
    state.items = [{ kind: "mail", name: clean(it.subject || "Courriel") + ".eml", cat: "1-Correspondances", on: true }]
      .concat(atts.map(function (a) { return { kind: "att", id: a.id, name: a.name, size: a.size, type: a.attachmentType, cat: guessCat(a.name, f), on: true }; }));
    function opts(c) { return CATS.map(function (x) { return "<option" + (x === c ? " selected" : "") + ">" + esc(x) + "</option>"; }).join(""); }
    box.innerHTML = state.items.map(function (x, i) {
      return '<div class="el"><input type="checkbox" data-i="' + i + '" checked><div><div class="nm">' + (x.kind === "mail" ? "✉ <b>Le courriel</b> — " : "📎 ") + esc(x.name) + (x.size ? ' <span class="sz">' + size(x.size) + "</span>" : "") +
        '</div><select data-c="' + i + '">' + opts(x.cat) + '</select><div class="st" id="st' + i + '"></div></div></div>';
    }).join("") || '<div class="muted small">Aucun élément.</div>';
    box.querySelectorAll("input[data-i]").forEach(function (c) { c.onchange = function () { state.items[+c.dataset.i].on = c.checked; upd(); }; });
    box.querySelectorAll("select[data-c]").forEach(function (s) { s.onchange = function () { state.items[+s.dataset.c].cat = s.value; }; });
  }

  /* ---------- suggestion du dossier ---------- */
  function memory() { try { return Office.context.roamingSettings.get("senders") || {}; } catch (e) { return {}; } }
  function remember(email, id) {
    if (!email || OWN.test(email)) return;
    try { var m = memory(), k = Object.keys(m); m[email] = { id: id, at: Date.now() }; if (k.length > 300) k.sort(function (a, b) { return m[a].at - m[b].at; }).slice(0, k.length - 300).forEach(function (x) { delete m[x]; });
      Office.context.roamingSettings.set("senders", m); Office.context.roamingSettings.saveAsync(function () { }); } catch (e) { }
  }
  var STOP = /^(les|des|une|pour|avec|dans|votre|notre|sur|par|societe|sarl|sas|sci|scp|selarl|madame|monsieur|maitre|tribunal|cour|appel|paris|dossier|affaire|contre)$/;
  function suggest(text, peers) {
    var t = " " + norm(text).replace(/[^a-z0-9]+/g, " ") + " ", mem = memory(), sc = {};
    state.dossiers.forEach(function (d) {
      var s = 0, why = "";
      var ws = norm(d.name).replace(/\(\d+\)/g, " ").split(/[^a-z0-9]+/).filter(function (w) { return w.length >= 4 && !STOP.test(w); });
      var hit = ws.filter(function (w) { return t.indexOf(" " + w + " ") >= 0; });
      if (hit.length) { s += hit.length >= 2 ? 60 : 30; why = "« " + hit.slice(0, 2).join(", ") + " » dans le courriel"; }
      peers.forEach(function (p) { var m = mem[p]; if (m && m.id === d.id) { s += 50; why = "déjà rattaché pour " + p; } });
      if (s) sc[d.id] = { d: d, s: s, why: why };
    });
    return Object.keys(sc).map(function (k) { return sc[k]; }).sort(function (a, b) { return b.s - a.s; }).slice(0, 3);
  }

  function renderList() {
    var q = norm($("q").value), L = $("list");
    var sug = state.sug || [];
    var rows = q ? state.dossiers.filter(function (d) { return norm(d.name).indexOf(q) >= 0; }).slice(0, 60).map(function (d) { return { d: d }; }) : sug;
    L.innerHTML = rows.map(function (r, i) { return '<div class="it' + (r.why ? " sug" : "") + '" data-k="' + i + '">' + esc(r.d.name) + (r.why ? '<span class="why">Suggestion : ' + esc(r.why) + "</span>" : "") + "</div>"; }).join("");
    L.querySelectorAll(".it").forEach(function (el) { el.onclick = function () { choose(rows[+el.dataset.k].d); }; });
    $("count").textContent = state.dossiers.length + " dossier(s) dans OneDrive";
  }
  function choose(d) {
    state.chosen = d; $("q").value = ""; $("list").innerHTML = "";
    var s = $("selected"); s.hidden = false; s.innerHTML = "<div><b>" + esc(d.name) + '</b></div><a href="#" id="chg">Changer</a>';
    $("chg").onclick = function (e) { e.preventDefault(); state.chosen = null; s.hidden = true; renderList(); upd(); $("q").focus(); };
    upd();
  }
  function upd() { $("go").disabled = state.busy || !state.chosen || !state.items.some(function (x) { return x.on; }); }

  /* ---------- rattachement ---------- */
  async function categorize(name) {
    var mb = Office.context.mailbox;
    if (!mb.masterCategories || !item().categories) return;
    try {
      var list = await call(mb.masterCategories.getAsync, mb.masterCategories);
      if (!(list || []).some(function (c) { return c.displayName === name; })) await call(mb.masterCategories.addAsync, mb.masterCategories, [[{ displayName: name, color: Office.MailboxEnums.CategoryColor.Preset9 }]]);
      await call(item().categories.addAsync, item().categories, [[name]]);
    } catch (e) { }
  }
  async function go() {
    if (state.busy || !state.chosen) return;
    state.busy = true; upd(); msg(""); $("done").hidden = true;
    var it = item(), d = state.chosen, pre = $("optDate").checked ? ymd(it.dateTimeCreated) + " - " : "", ok = 0, ko = 0, folders = {};
    for (var i = 0; i < state.items.length; i++) {
      var x = state.items[i], st = $("st" + i);
      if (!x.on) { st.textContent = ""; continue; }
      st.className = "st"; st.textContent = "Enregistrement…";
      try {
        if (!folders[x.cat]) folders[x.cat] = await subfolder(d.id, x.cat);
        var bytes, name = x.name;
        if (x.kind === "mail") bytes = await mailBytes(it);
        else {
          var c = await call(it.getAttachmentContentAsync, it, [x.id]);
          if (c.format === Office.MailboxEnums.AttachmentContentFormat.Base64) bytes = b64ToBytes(c.content);
          else if (c.format === Office.MailboxEnums.AttachmentContentFormat.Eml) { bytes = utf8(c.content); if (!/\.eml$/i.test(name)) name += ".eml"; }
          else if (c.format === Office.MailboxEnums.AttachmentContentFormat.ICalendar) { bytes = utf8(c.content); if (!/\.ics$/i.test(name)) name += ".ics"; }
          else { bytes = utf8("[InternetShortcut]\r\nURL=" + c.content + "\r\n"); name += ".url"; }
        }
        await upload(folders[x.cat], clean(pre + name), bytes);
        st.className = "st ok"; st.textContent = "✓ Enregistré dans " + x.cat; ok++;
      } catch (e) { st.className = "st ko"; st.textContent = "✕ " + (e.message || e); ko++; }
    }
    if (ok) {
      if ($("optCat").checked) await categorize("Dossier : " + d.name);
      var f = fromOf(it); remember(f.email, d.id); (it.to || []).forEach(function (a) { remember(String(a.emailAddress || "").toLowerCase(), d.id); });
    }
    var dn = $("done"); dn.hidden = false;
    dn.innerHTML = (ok ? "<b>" + ok + " élément(s) rattaché(s)</b> au dossier « " + esc(d.name) + " »." : "") + (ko ? " " + ko + " échec(s) : voir ci-dessus." : "") + (d.url ? '<br><a href="' + esc(d.url) + '" target="_blank" rel="noopener">Ouvrir le dossier dans OneDrive ↗</a>' : "");
    state.busy = false; upd();
  }

  /* ---------- démarrage ---------- */
  async function start() {
    state.chosen = null; $("selected").hidden = true; $("done").hidden = true; msg("");
    var it = item(); if (!it) { msg("Sélectionnez un courriel."); return; }
    renderItems(); upd();
    if (!cfgOk()) { msg("Module non configuré : renseignez l'ID d'application et l'ID de locataire dans config.js.", true); return; }
    try { await loadDossiers(false); }
    catch (e) { msg("Impossible de lire « " + ROOT + " » dans OneDrive : " + (e.message || e), true); return; }
    var f = fromOf(it), peers = [f.email].concat((it.to || []).concat(it.cc || []).map(function (a) { return String(a.emailAddress || "").toLowerCase(); })).filter(function (p) { return p && !OWN.test(p); });
    var body = ""; try { body = (await call(it.body.getAsync, it.body, [Office.CoercionType.Text])).slice(0, 4000); } catch (e) { }
    state.sug = suggest((it.subject || "") + " " + f.name + " " + body, peers);
    renderList();
    if (state.sug[0] && state.sug[0].s >= 50) choose(state.sug[0].d);
  }
  Office.onReady(function () {
    $("q").oninput = renderList;
    $("reload").onclick = function (e) { e.preventDefault(); loadDossiers(true).then(renderList, function (er) { msg(er.message, true); }); };
    $("go").onclick = go;
    $("optDate").checked = CFG.datePrefix !== false;
    try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () { start(); }); } catch (e) { }
    start();
  });
})();
