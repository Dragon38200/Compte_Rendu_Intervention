(() => {
  "use strict";

  const loginScreen = document.getElementById("admin-login-screen");
  const dashboard = document.getElementById("admin-dashboard");
  const loginForm = document.getElementById("admin-login-form");
  const loginError = document.getElementById("admin-login-error");
  const logoutBtn = document.getElementById("admin-logout-btn");
  const statsEl = document.getElementById("admin-stats");
  const usersBody = document.getElementById("admin-users-body");

  async function api(path, options = {}) {
    const resp = await fetch(path, {
      credentials: "same-origin",
      headers: options.body instanceof FormData ? {} : { "Content-Type": "application/json" },
      ...options,
    });
    let data = null;
    try {
      data = await resp.json();
    } catch (e) {
      data = null;
    }
    if (!resp.ok) {
      const message = (data && data.error) || `Erreur serveur (${resp.status})`;
      throw new Error(message);
    }
    return data;
  }

  function showLogin() {
    loginScreen.classList.remove("hidden");
    dashboard.classList.add("hidden");
  }

  function showDashboard() {
    loginScreen.classList.add("hidden");
    dashboard.classList.remove("hidden");
  }

  function formatBytes(bytes) {
    if (!bytes) return "0 o";
    const units = ["o", "Ko", "Mo", "Go"];
    let i = 0;
    let n = bytes;
    while (n >= 1024 && i < units.length - 1) {
      n /= 1024;
      i += 1;
    }
    return `${n.toFixed(i === 0 ? 0 : 1)} ${units[i]}`;
  }

  function formatDate(iso) {
    if (!iso) return "—";
    try {
      const d = new Date(iso);
      return d.toLocaleDateString("fr-FR", { year: "numeric", month: "short", day: "numeric" });
    } catch (e) {
      return iso;
    }
  }

  const STAT_LABELS = {
    users: "Utilisateurs",
    clients: "Clients",
    sites: "Sites",
    techniciens: "Techniciens",
    logos: "Logos",
    rapports: "Rapports générés",
    storage_bytes: "Stockage utilisé",
  };

  function renderStats(stats) {
    statsEl.innerHTML = "";
    Object.keys(STAT_LABELS).forEach((key) => {
      const card = document.createElement("div");
      card.className = "stat-card";
      const value = key === "storage_bytes" ? formatBytes(stats[key] || 0) : (stats[key] ?? 0);
      card.innerHTML = `<div class="value">${value}</div><div class="label">${STAT_LABELS[key]}</div>`;
      statsEl.appendChild(card);
    });
  }

  const ROLES = [
    { id: "admin", label: "admin (tous les onglets)" },
    { id: "mounier", label: "mounier (3 premiers onglets)" },
    { id: "crealis", label: "crealis (onglet Crealis)" },
    { id: "smati", label: "smati (onglet SMATI)" },
    { id: "smati_armoire", label: "smati_armoire (Vérification armoire SMATI seule)" },
  ];

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  }

  // --- Ajout d'un utilisateur ---
  const ucRole = document.getElementById("uc-role");
  ucRole.innerHTML = ROLES.map((r) => `<option value="${r.id}"${r.id === "mounier" ? " selected" : ""}>${r.label}</option>`).join("");
  document.getElementById("user-create-form").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const btn = ev.target.querySelector("button[type=submit]");
    btn.disabled = true;
    try {
      await api("/api/admin/users", { method: "POST", body: JSON.stringify({
        email: document.getElementById("uc-email").value,
        password: document.getElementById("uc-password").value,
        role: ucRole.value,
      }) });
      ev.target.reset();
      ucRole.value = "mounier";
      await loadDashboard();
    } catch (e) {
      window.alert(e.message || "Erreur lors de la création.");
    }
    btn.disabled = false;
  });

  // --- Modification (email / mot de passe) ---
  const umBack = document.getElementById("um-back");
  const umError = document.getElementById("um-error");
  let umId = null, umOriginalEmail = "";
  function openEdit(id, email) {
    umId = id; umOriginalEmail = email;
    document.getElementById("um-email").value = email;
    document.getElementById("um-password").value = "";
    umError.classList.add("hidden");
    umBack.classList.remove("hidden");
  }
  document.getElementById("um-cancel").addEventListener("click", () => umBack.classList.add("hidden"));
  document.getElementById("um-save").addEventListener("click", async () => {
    const email = document.getElementById("um-email").value.trim();
    const password = document.getElementById("um-password").value;
    const body = {};
    if (email && email.toLowerCase() !== umOriginalEmail.toLowerCase()) body.email = email;
    if (password) body.password = password;
    if (!Object.keys(body).length) { umBack.classList.add("hidden"); return; }
    try {
      await api(`/api/admin/users/${umId}`, { method: "PATCH", body: JSON.stringify(body) });
      umBack.classList.add("hidden");
      await loadDashboard();
    } catch (e) {
      umError.textContent = e.message || "Erreur lors de la modification.";
      umError.classList.remove("hidden");
    }
  });

  function renderUsers(users) {
    usersBody.innerHTML = "";
    if (!users.length) {
      const tr = document.createElement("tr");
      tr.innerHTML = `<td colspan="8" class="admin-empty">Aucun utilisateur pour le moment.</td>`;
      usersBody.appendChild(tr);
      return;
    }
    users.forEach((u) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${esc(u.email)}</td>
        <td><select class="role-select" data-role-id="${u.id}">${ROLES.map(r => `<option value="${r.id}"${r.id === u.role ? " selected" : ""}>${r.label}</option>`).join("")}</select></td>
        <td class="muted">${formatDate(u.created_at)}</td>
        <td>${u.clients}</td>
        <td>${u.techniciens}</td>
        <td>${u.logos}</td>
        <td>${u.rapports}</td>
        <td style="white-space:nowrap"><button class="btn btn-ghost btn-sm" data-edit="${u.id}" data-email="${esc(u.email)}">Modifier</button>
        <button class="btn btn-danger-ghost btn-sm" data-id="${u.id}" data-email="${esc(u.email)}">Supprimer</button></td>
      `;
      usersBody.appendChild(tr);
    });

    usersBody.querySelectorAll("select[data-role-id]").forEach((sel) => {
      const previous = sel.value;
      sel.addEventListener("change", async () => {
        sel.disabled = true;
        try {
          await api(`/api/admin/users/${sel.getAttribute("data-role-id")}/role`, {
            method: "PATCH", body: JSON.stringify({ role: sel.value }),
          });
          sel.dataset.prev = sel.value;
        } catch (e) {
          window.alert(e.message || "Erreur lors du changement de rôle.");
          sel.value = sel.dataset.prev || previous;
        }
        sel.disabled = false;
      });
    });

    usersBody.querySelectorAll("button[data-edit]").forEach((btn) => {
      btn.addEventListener("click", () => openEdit(btn.getAttribute("data-edit"), btn.getAttribute("data-email")));
    });

    usersBody.querySelectorAll("button[data-id]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const id = btn.getAttribute("data-id");
        const email = btn.getAttribute("data-email");
        if (!window.confirm(`Supprimer définitivement l'utilisateur "${email}" ainsi que toutes ses données (clients, rapports, logos) ?`)) {
          return;
        }
        btn.disabled = true;
        btn.textContent = "Suppression…";
        try {
          await api(`/api/admin/users/${id}`, { method: "DELETE" });
          await loadDashboard();
        } catch (e) {
          window.alert(e.message || "Erreur lors de la suppression.");
          btn.disabled = false;
          btn.textContent = "Supprimer";
        }
      });
    });
  }

  // --- Stockage (% du quota) ---
  function quotaCard(title, used, quota, source, extra) {
    const pct = used != null && quota ? Math.min(100, used / quota * 100) : null;
    const cls = pct == null ? "" : pct >= 90 ? "crit" : pct >= 70 ? "warn" : "";
    const usedTxt = used == null ? "mesure indisponible" : formatBytes(used);
    return `<div class="quota-card"><h4>${title}</h4>
      <div class="quota-bar ${cls}"><span style="width:${pct == null ? 0 : pct.toFixed(1)}%"></span></div>
      <div class="quota-line"><strong>${usedTxt}${quota ? " / " + formatBytes(quota) : ""}</strong>
        <span>${pct == null ? "" : pct.toFixed(1).replace(".", ",") + " %"}</span></div>
      ${quota && source === "defaut" ? '<div class="quota-note">Limite par défaut (non configurée).</div>' : ""}
      ${extra ? '<div class="quota-note">' + extra + "</div>" : ""}</div>`;
  }
  async function loadStorage() {
    const s = await api("/api/admin/storage");
    const d = s.details;
    document.getElementById("quota-grid").innerHTML =
      quotaCard("📁 Fichiers (photos, logos, rapports) — Vercel Blob", s.blob.bytes, s.blob.quota, s.blob.quota_source,
        (s.blob.measured ? `${s.blob.files} fichier(s) · ` : "Mesure réelle indisponible (jeton Blob absent). ") +
        `dont rapports générés : ${formatBytes(d.rapports.bytes)} (${d.rapports.count})`) +
      quotaCard("🗄️ Base de données", s.db.bytes, s.db.quota, s.db.quota_source,
        `${d.brouillons.count} brouillon(s) : ${formatBytes(d.brouillons.bytes)} de données saisies`);
  }

  // --- Fonds de page ---
  const fondsGrid = document.getElementById("fonds-grid");
  function renderFonds(fonds) {
    const stamp = Date.now();
    fondsGrid.innerHTML = "";
    fonds.forEach((f) => {
      const card = document.createElement("div");
      card.className = "fond-card";
      const custom = f.header || f.footer;
      const part = (key, label) => `
        <div class="fond-part">
          <div class="lbl">${label} — ${f[key] ? "personnalisé" : "Mounier (défaut)"}</div>
          <img src="/api/admin/fonds/${f.template_id}/${key}?t=${stamp}" alt="${label}" loading="lazy">
          <div class="acts">
            <label class="btn btn-ghost btn-sm" style="cursor:pointer">Importer…
              <input type="file" accept="image/*" hidden data-fond-file="${f.template_id}|${key}">
            </label>
            ${f[key] ? `<button class="btn btn-danger-ghost btn-sm" data-fond-reset="${f.template_id}|${key}">Rétablir</button>` : ""}
          </div>
        </div>`;
      card.innerHTML = `<h4>${esc(f.label)}</h4>
        <div class="fond-badge${custom ? " custom" : ""}">${custom ? "Fond personnalisé" : "Fond Mounier par défaut"}</div>
        ${part("header", "En-tête")}${part("footer", "Pied de page")}`;
      fondsGrid.appendChild(card);
    });
    fondsGrid.querySelectorAll("input[data-fond-file]").forEach((inp) => {
      inp.addEventListener("change", async () => {
        const [tid, key] = inp.getAttribute("data-fond-file").split("|");
        if (!inp.files[0]) return;
        const fd = new FormData();
        fd.append(key, inp.files[0]);
        try {
          await api(`/api/admin/fonds/${tid}`, { method: "PUT", body: fd });
          await loadFonds();
        } catch (e) { window.alert(e.message || "Erreur lors de l'import."); }
      });
    });
    fondsGrid.querySelectorAll("button[data-fond-reset]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const [tid, key] = btn.getAttribute("data-fond-reset").split("|");
        if (!window.confirm("Rétablir le fond Mounier par défaut ?")) return;
        try {
          await api(`/api/admin/fonds/${tid}?part=${key}`, { method: "DELETE" });
          await loadFonds();
        } catch (e) { window.alert(e.message || "Erreur."); }
      });
    });
  }
  async function loadFonds() { renderFonds(await api("/api/admin/fonds")); }

  // --- Modèle des e-mails ---
  const emTpl = document.getElementById("em-tpl");
  const emSubject = document.getElementById("em-subject");
  const emBody = document.getElementById("em-body");
  let emData = null;
  const EM_SAMPLE = { document: "Rapport d'intervention", societe: "Mounier SAS", client: "ARCELOR", site: "Valenciennes",
                      date: "26/12/2026", technicien: "J. Dupont", auteur: "technicien@exemple.fr" };
  function emFill(text) {
    return (text || "").split("\n").map((l) => l.replace(/\{(\w+)\}/g, (m, k) => (k in EM_SAMPLE ? EM_SAMPLE[k] : m))).join("\n");
  }
  function emRefreshPreview() {
    document.getElementById("em-preview").textContent = "Objet : " + emFill(emSubject.value) + "\n\n" + emFill(emBody.value);
  }
  function emShow() {
    if (!emData) return;
    const it = emData.items.find((x) => x.template_id === emTpl.value);
    emSubject.value = it.subject || emData.default_subject;
    emBody.value = it.body || emData.default_body;
    const b = document.getElementById("em-badge");
    b.textContent = it.custom ? "Modèle personnalisé" : "Modèle d'origine";
    b.className = "fond-badge" + (it.custom ? " custom" : "");
    emRefreshPreview();
  }
  async function loadEmailModels() {
    const keep = emTpl.value;
    emData = await api("/api/admin/email-modeles");
    emTpl.innerHTML = emData.items.map((i) => `<option value="${i.template_id}">${esc(i.label)}${i.custom ? " ✎" : ""}</option>`).join("");
    if (keep) emTpl.value = keep;
    document.getElementById("em-vars").innerHTML = "Variables : " + emData.variables.map((v) => `<code>{${v}}</code>`).join(" ") +
      " — une ligne dont toutes les variables sont vides est supprimée.";
    emShow();
  }
  emTpl.addEventListener("change", emShow);
  emSubject.addEventListener("input", emRefreshPreview);
  emBody.addEventListener("input", emRefreshPreview);
  document.getElementById("em-save").addEventListener("click", async () => {
    try {
      await api(`/api/admin/email-modeles/${encodeURIComponent(emTpl.value)}`, { method: "PUT",
        body: JSON.stringify({ subject: emSubject.value, body: emBody.value }) });
      await loadEmailModels();
      window.alert("Modèle enregistré.");
    } catch (e) { window.alert(e.message || "Erreur."); }
  });
  document.getElementById("em-reset").addEventListener("click", async () => {
    if (!window.confirm("Rétablir le modèle d'origine pour ce type ?")) return;
    try {
      await api(`/api/admin/email-modeles/${encodeURIComponent(emTpl.value)}`, { method: "DELETE" });
      await loadEmailModels();
    } catch (e) { window.alert(e.message || "Erreur."); }
  });

  async function loadDashboard() {
    const [stats, users] = await Promise.all([
      api("/api/admin/stats"),
      api("/api/admin/users"),
    ]);
    renderStats(stats);
    renderUsers(users);
    loadFonds().catch(() => {});
    loadStorage().catch(() => {});
    loadEmailModels().catch(() => {});
  }

  async function init() {
    try {
      const me = await api("/api/admin/me");
      if (me.authenticated) {
        showDashboard();
        await loadDashboard();
        return;
      }
    } catch (e) {
      // ignore, fall back to login
    }
    showLogin();
  }

  loginForm.addEventListener("submit", async (ev) => {
    ev.preventDefault();
    loginError.classList.add("hidden");
    const username = document.getElementById("admin-username").value.trim();
    const password = document.getElementById("admin-password").value;
    const submitBtn = loginForm.querySelector("button[type=submit]");
    submitBtn.disabled = true;
    try {
      await api("/api/admin/login", { method: "POST", body: JSON.stringify({ username, password }) });
      showDashboard();
      await loadDashboard();
    } catch (e) {
      loginError.textContent = e.message || "Identifiants incorrects.";
      loginError.classList.remove("hidden");
    } finally {
      submitBtn.disabled = false;
    }
  });

  logoutBtn.addEventListener("click", async () => {
    try {
      await api("/api/admin/logout", { method: "POST" });
    } catch (e) {
      // ignore
    }
    try {
      const me = await api("/api/admin/me");
      if (me.authenticated) { window.location.href = "/"; return; }   // compte utilisateur « admin » : retour à l'application
    } catch (e) { /* ignore */ }
    showLogin();
  });

  init();
})();
