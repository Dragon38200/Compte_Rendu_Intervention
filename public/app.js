"use strict";

/* ===================================================================== */
/*  État global                                                          */
/* ===================================================================== */
const state = {
  user: null,
  template: "intervention", // "intervention" | "verif_armoire" | "prep_intervention" | "crealis" | "verif_armoire_crealis"
  clients: [],        // [{id, nom, sites:[{id, site, adresse, contact}]}]
  techniciens: [],     // [{id, nom}]
  chargesAffaire: [],  // [{id, nom, email}]
  editingCaId: null,
  logos: [],           // [{id, nom, url}]
  gallery: [],         // [{type:'photo', file, previewUrl, caption, scale} | {type:'text', text}]
  logoClient: { file: null, url: null, name: "" },
  signatures: {
    technicien: { nom: "", dataUrl: null },
    client: { nom: "", dataUrl: null },
    exterieur: { nom: "", dataUrl: null },
  },
  editingClientId: null,
  editingSiteId: null,
  editingTechId: null,
};

const QUICK_SYMBOLS = ["✅", "❌", "⚠️", "🔴", "🟠", "🟢", "🔵", "⬆️", "⬇️", "➡️", "⬅️", "⚡", "🔧", "📌"];

/* ===================================================================== */
/*  Appels API                                                           */
/* ===================================================================== */
async function api(path, options = {}) {
  const resp = await fetch(path, {
    credentials: "same-origin",
    headers: options.body instanceof FormData ? {} : { "Content-Type": "application/json" },
    ...options,
  });
  let data = null;
  try { data = await resp.json(); } catch (_) { /* pas de corps JSON */ }
  if (!resp.ok) {
    throw new Error((data && data.error) || `Erreur serveur (${resp.status})`);
  }
  return data;
}

/* ===================================================================== */
/*  Authentification                                                     */
/* ===================================================================== */
const authScreen = document.getElementById("authScreen");
const appScreen = document.getElementById("appScreen");
const authError = document.getElementById("authError");

function showAuthError(msg) {
  authError.textContent = msg;
  authError.classList.remove("hidden");
}
function clearAuthError() {
  authError.classList.add("hidden");
}

document.querySelectorAll(".auth-tab").forEach(tab => {
  tab.addEventListener("click", () => {
    document.querySelectorAll(".auth-tab").forEach(t => t.classList.remove("active"));
    tab.classList.add("active");
    clearAuthError();
    const isLogin = tab.dataset.tab === "login";
    document.getElementById("formLogin").classList.toggle("hidden", !isLogin);
    document.getElementById("formRegister").classList.toggle("hidden", isLogin);
  });
});

document.getElementById("formLogin").addEventListener("submit", async (e) => {
  e.preventDefault();
  clearAuthError();
  const identifier = document.getElementById("loginEmail").value.trim();
  const password = document.getElementById("loginPassword").value;

  // Compte admin : identifiant "admin" (pas une adresse email), redirige
  // vers le tableau de bord d'administration plutôt que l'application.
  if (identifier.toLowerCase() === "admin") {
    try {
      await api("/api/admin/login", {
        method: "POST",
        body: JSON.stringify({ username: identifier, password }),
      });
      window.location.href = "/admin.html";
    } catch (err) {
      showAuthError(err.message);
    }
    return;
  }

  try {
    const user = await api("/api/auth/login", {
      method: "POST",
      body: JSON.stringify({
        email: identifier,
        password: password,
      }),
    });
    await enterApp(user);
  } catch (err) {
    showAuthError(err.message);
  }
});

document.getElementById("formRegister").addEventListener("submit", async (e) => {
  e.preventDefault();
  clearAuthError();
  try {
    const user = await api("/api/auth/register", {
      method: "POST",
      body: JSON.stringify({
        email: document.getElementById("registerEmail").value,
        password: document.getElementById("registerPassword").value,
      }),
    });
    await enterApp(user);
  } catch (err) {
    showAuthError(err.message);
  }
});

document.getElementById("btnLogout").addEventListener("click", async () => {
  try { await draftTick(); } catch (_) {}   // dernière sauvegarde du brouillon avant de quitter
  await api("/api/auth/logout", { method: "POST" });
  location.reload();
});

// Rôle : n'affiche que les onglets autorisés et bascule sur le premier.
function applyRoleTabs() {
  const allowed = (state.user && state.user.templates) || ["intervention", "verif_armoire", "prep_intervention"];
  state.allowedTemplates = allowed;
  document.querySelectorAll(".template-tab").forEach(t => {
    t.classList.toggle("hidden", !allowed.includes(t.dataset.template));
  });
  if (!allowed.includes(state.template)) {
    state.template = allowed[0];
  }
  document.querySelectorAll(".template-tab").forEach(t => t.classList.toggle("active", t.dataset.template === state.template));
  applyTemplateVisibility(state.template);
}

async function enterApp(user) {
  state.user = user;
  applyRoleTabs();
  document.getElementById("userEmail").textContent = user.email;
  document.getElementById("btnAdminLink").classList.toggle("hidden", user.role !== "admin");
  authScreen.classList.add("hidden");
  appScreen.classList.remove("hidden");
  await initApp();
  await restoreDraft();
  startDraftAutosave();
}

(async function bootstrap() {
  try {
    const user = await api("/api/auth/me");
    await enterApp(user);
  } catch (_) {
    // Pas connecté : on reste sur l'écran de connexion.
  }
})();

/* ===================================================================== */
/*  Initialisation de l'application une fois connecté                    */
/* ===================================================================== */
async function initApp() {
  setDefaultDateAndFilename();
  buildEmojiBars();
  buildItemsTableEmptyRow();
  wireStaticButtons();
  await Promise.all([loadClients(), loadTechniciens(), loadChargesAffaire(), loadLogos()]);
  document.getElementById("fFolder").addEventListener("input", updateDefaultFilename);
  document.getElementById("fClient").addEventListener("change", onClientFieldChanged);
  document.getElementById("fSite").addEventListener("change", onSiteFieldChanged);
}

function setDefaultDateAndFilename() {
  const now = new Date();
  const dd = String(now.getDate()).padStart(2, "0");
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  document.getElementById("fDate").value = `${dd}/${mm}/${now.getFullYear()}`;
  updateDefaultFilename();
}
function updateDefaultFilename() {
  const folder = document.getElementById("fFolder").value.trim() || "Rapport";
  const now = new Date();
  const stamp = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, "0")}${String(now.getDate()).padStart(2, "0")}`;
  document.getElementById("fFilename").value = `${folder}_${stamp}`;
}

function setStatus(message, kind = "info") {
  const el = document.getElementById("statusLabel");
  el.textContent = message;
  el.className = `status-label status-${kind}`;
  document.querySelectorAll("[data-mirror-status]").forEach(m => {
    m.textContent = message;
    m.className = `status-label status-${kind}`;
  });
}

/* ===================================================================== */
/*  Barre d'emojis réutilisable                                          */
/* ===================================================================== */
function buildEmojiBars() {
  document.querySelectorAll(".emoji-bar").forEach(bar => {
    bar.innerHTML = "";
    QUICK_SYMBOLS.forEach(symbol => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "emoji-btn";
      btn.textContent = symbol;
      btn.addEventListener("click", () => {
        const targetId = bar.dataset.target;
        const el = document.getElementById(targetId) || bar.closest(".gallery-item")?.querySelector("textarea");
        if (el) {
          insertAtCursor(el, symbol);
        }
      });
      bar.appendChild(btn);
    });
  });
}
function insertAtCursor(el, text) {
  const start = el.selectionStart ?? el.value.length;
  const end = el.selectionEnd ?? el.value.length;
  el.value = el.value.slice(0, start) + text + el.value.slice(end);
  el.selectionStart = el.selectionEnd = start + text.length;
  el.focus();
  el.dispatchEvent(new Event("input"));
}

/* ===================================================================== */
/*  Tableau Matériel & Prestations                                       */
/* ===================================================================== */
const itemsBody = document.getElementById("itemsBody");
let selectedRow = null;

function buildItemsTableEmptyRow() {
  addItemRow();
}
function addItemRow() {
  const tr = document.createElement("tr");
  tr.innerHTML = `
    <td><input type="text" class="it-desig" value="Prestation / Élément"></td>
    <td style="width:70px"><input type="number" class="it-qte" value="1" step="1" min="0"></td>
    <td style="width:100px"><input type="number" class="it-pu" value="0.00" step="0.01" min="0"></td>
    <td style="width:10px"></td>
  `;
  tr.addEventListener("click", () => {
    if (selectedRow) selectedRow.classList.remove("selected");
    selectedRow = tr;
    tr.classList.add("selected");
  });
  tr.querySelectorAll("input").forEach(inp => inp.addEventListener("input", updateItemsTotal));
  itemsBody.appendChild(tr);
  updateItemsTotal();
}
function updateItemsTotal() {
  let total = 0;
  itemsBody.querySelectorAll("tr").forEach(tr => {
    const qte = parseFloat(tr.querySelector(".it-qte").value) || 0;
    const pu = parseFloat(tr.querySelector(".it-pu").value) || 0;
    total += qte * pu;
  });
  document.getElementById("itemsTotal").textContent = `${total.toFixed(2)} €`;
}
function getItemsPayload() {
  return Array.from(itemsBody.querySelectorAll("tr")).map(tr => ({
    designation: tr.querySelector(".it-desig").value.trim(),
    qte: parseFloat(tr.querySelector(".it-qte").value) || 0,
    pu: parseFloat(tr.querySelector(".it-pu").value) || 0,
  }));
}

document.getElementById("btnAddRow").addEventListener("click", addItemRow);
document.getElementById("btnDelRow").addEventListener("click", () => {
  if (selectedRow) {
    selectedRow.remove();
    selectedRow = null;
    updateItemsTotal();
  }
});

/* ===================================================================== */
/*  Grille de vérification "Vérification Armoire Électrique"             */
/*  (Fiche de contrôle armoire V2024 — 3 volets repris du document       */
/*   fourni par le client : ASPECT EXTÉRIEUR, ÉQUIPEMENTS INTÉRIEURS,    */
/*   ESSAIS FONCTIONNELS)                                                */
/* ===================================================================== */
const ARMOIRE_CHECKLIST = [
  {
    id: "exterieur",
    icon: "🗄️",
    title: "1. Aspect extérieur – Enveloppe",
    items: [
      { id: "ext_1", reg: false, label: "Vérification du bon état physique du coffret ou de l'armoire (rayures, chocs…)" },
      { id: "ext_2", reg: false, label: "Vérification du bon état du matériel installé" },
      { id: "ext_3", reg: true, label: "Vérification de la bonne fermeture du coffret ou de l'armoire. Si demande spécifique du client, vérifier le type de clé / fermeture." },
      { id: "ext_4", reg: false, label: "Vérification de la fourniture de la clé ou de l'objet de déverrouillage de l'armoire" },
      { id: "ext_5", reg: false, label: "Vérification de l'étanchéité « relative » du coffret ou de l'armoire. Présence de plastron et autres capuchons si nécessaire." },
      { id: "ext_6", reg: false, label: "Vérification présence et bon état des presse-étoupes" },
      { id: "ext_7", reg: true, label: "Présence de la signalisation électrique sur la face avant du coffret" },
      { id: "ext_8", reg: true, label: "Présence et fonctionnement mécanique du sectionneur (si nécessaire)" },
      { id: "ext_9", reg: true, label: "Présence des repères voyants et boutonnerie 22,5 (repère 178 sur Cembre Genius)" },
      { id: "ext_10", reg: true, label: "Si présence d'un arrêt d'urgence, présence de la collerette spécifique" },
    ],
  },
  {
    id: "interieur",
    icon: "🔌",
    title: "2. Équipements intérieurs de l'armoire",
    items: [
      { id: "int_1", reg: false, label: "Vérification du bon état du matériel installé" },
      { id: "int_2", reg: false, label: "Vérification de la présence de tous les capots de goulottes. Bon état et bonne fixation des goulottes." },
      { id: "int_3", reg: false, label: "Vérification de la bonne fixation des rails et des équipements" },
      { id: "int_4", reg: true, label: "Pas de fils volants dans l'armoire !" },
      { id: "int_5", reg: true, label: "Si présence d'équipement ATEX – SI : respect des normes de montage Sécurité Intrinsèque (goulotte bleue + distance de sécurité des équipements « normaux »)" },
      { id: "int_6", reg: false, label: "Présence d'un porte-plans (si nécessaire)" },
      { id: "int_7", reg: true, label: "Présence des schémas électriques dans l'armoire" },
      { id: "int_8", reg: true, label: "Vérification de la mise à la terre des portes si présence d'équipements électriques" },
      { id: "int_9", reg: true, label: "Vérification de la présence et de l'état du barreau de terre. Serrage des connecteurs de terre (vis M5 ou M6)." },
      { id: "int_10", reg: false, label: "Identification de chaque fil câblé (crayon ou stabilo sur plans)" },
      { id: "int_11", reg: false, label: "Serrage efficace des fils et des cosses" },
      { id: "int_12", reg: false, label: "Contrôle du sertissage des embouts de câblage (par prélèvement) — pince et embouts adaptés à la section (cf. couleurs des embouts)" },
      { id: "int_13", reg: false, label: "Contrôle du sertissage des cosses (par prélèvement) — pince et cosses adaptées à la section (cf. couleurs des cosses)" },
      { id: "int_14", reg: false, label: "Un fil par borne (sauf indication du plan)" },
      { id: "int_15", reg: false, label: "Vérification de la couleur des fils, suivant standard client ou à défaut standard Mounier" },
      { id: "int_16", reg: false, label: "Vérification de la nature des fils suivant standard client ou à défaut standard Mounier (attention : CERN = sans halogène)" },
      { id: "int_17", reg: true, label: "Repérage des appareils sur l'appareil ou sur goulotte — repères conformes au plan et lisibles" },
      { id: "int_18", reg: false, label: "Repérage des fils et des câbles (si nécessaire) — repère 503 Cembre dans bague adaptée à la taille du fil, conforme au plan et lisible" },
      { id: "int_19", reg: false, label: "Repérage des borniers et des n° de bornes (bornes Phoenix, repère n°35 Cembre) — conforme au plan et lisible" },
      { id: "int_20", reg: true, label: "Sur les alimentations et les transfos : raccordement du potentiel de référence à la terre + carcasse acier" },
      { id: "int_21", reg: false, label: "Matériel employé estampillé CE" },
      { id: "int_22", reg: false, label: "Vérification de la nomenclature par rapport au cahier des charges" },
      { id: "int_23", reg: false, label: "Si porte-fusible, vérifier la présence des fusibles conformément au schéma électrique" },
      { id: "int_24", reg: false, label: "Autres contrôles spécifiques clients", type: "text" },
    ],
  },
  {
    id: "essais",
    icon: "⚡",
    title: "3. Essais fonctionnels",
    note: "Les essais fonctionnels doivent être réalisés uniquement par du personnel formé et habilité (habilitation électrique). L'identification des tensions de commande et de puissance est nécessaire avant toute mise sous tension de l'armoire.",
    items: [
      { id: "ess_1", reg: false, label: "Vérification des polarités et des tensions par contrôleur universel (avant mise sous tension)" },
      { id: "ess_2", reg: true, label: "Validation du fonctionnement du voyant « sous tension » et/ou tri-LED si présent" },
      { id: "ess_3", reg: true, label: "Validation du déclenchement des inter-différentiels — appui sur les boutons « Test » des équipements concernés (utiliser si besoin l'appareil de déclenchement des différentiels)" },
      { id: "ess_4", reg: false, label: "Validation du fonctionnement des différentes alimentations" },
      { id: "ess_5", reg: false, label: "Vérification des tensions sur les répartiteurs" },
      { id: "ess_6", reg: false, label: "Validation du fonctionnement de la ventilation et du thermostat (si présent) — faire déclencher le ou les thermostats" },
      { id: "ess_7", reg: false, label: "Isolement : validation de l'isolement diélectrique (essais réservés au personnel qualifié — voir fiche d'essais dédiée)" },
    ],
  },
];

function renderArmoireChecklist() {
  const container = document.getElementById("armoireChecklist");
  container.innerHTML = "";
  ARMOIRE_CHECKLIST.forEach(section => {
    const details = document.createElement("details");
    details.className = "armoire-section";
    details.open = true;
    details.dataset.sectionId = section.id;

    const summary = document.createElement("summary");
    summary.className = "armoire-section-header";
    summary.innerHTML = `
      <span class="armoire-section-header-left">
        <span class="armoire-section-chevron">▶</span>
        <span class="armoire-section-icon">${section.icon}</span>
        <span>
          <span class="armoire-section-title">${section.title}</span>
          ${section.note ? `<div class="armoire-section-sub">${section.note}</div>` : ""}
        </span>
      </span>
      <span class="armoire-section-count" data-count-for="${section.id}">0 / ${section.items.filter(it => it.type !== "text").length}</span>
    `;
    details.appendChild(summary);

    const body = document.createElement("div");
    body.className = "armoire-section-body";

    section.items.forEach(item => {
      const row = document.createElement("div");
      row.className = "armoire-item" + (item.type === "text" ? " armoire-item-text" : "");
      row.dataset.itemId = item.id;

      if (item.type === "text") {
        row.innerHTML = `
          <div class="armoire-item-label">${item.label}</div>
        `;
        const wrap = document.createElement("div");
        wrap.style.width = "100%";
        const input = document.createElement("input");
        input.type = "text";
        input.className = "armoire-comment armoire-comment-full";
        input.placeholder = "Préciser si nécessaire…";
        row.appendChild(input);
      } else {
        const regBadge = item.reg ? `<span class="armoire-reg-badge">Réglementaire</span>` : "";
        row.innerHTML = `
          <div class="armoire-item-label">${item.label}${regBadge}</div>
        `;
        const controls = document.createElement("div");
        controls.className = "armoire-item-controls";
        const seg = document.createElement("div");
        seg.className = "seg-control";
        seg.innerHTML = `
          <button type="button" class="seg-btn seg-ok" data-value="OK">OK</button>
          <button type="button" class="seg-btn seg-nok" data-value="NOK">NOK</button>
          <button type="button" class="seg-btn seg-so" data-value="SO">NC</button>
        `;
        seg.querySelectorAll(".seg-btn").forEach(btn => {
          btn.addEventListener("click", () => {
            const already = btn.classList.contains("active");
            seg.querySelectorAll(".seg-btn").forEach(b => b.classList.remove("active"));
            if (!already) btn.classList.add("active");
            row.classList.toggle("has-nok", !already && btn.dataset.value === "NOK");
            updateArmoireSectionCount(section.id);
            updateArmoireNotation();
          });
        });
        const comment = document.createElement("input");
        comment.type = "text";
        comment.className = "armoire-comment";
        comment.placeholder = "Modification / problème constaté…";

        controls.appendChild(seg);
        controls.appendChild(comment);
        row.appendChild(controls);
      }
      body.appendChild(row);
    });

    details.appendChild(body);
    container.appendChild(details);
  });
}

function updateArmoireSectionCount(sectionId) {
  const section = ARMOIRE_CHECKLIST.find(s => s.id === sectionId);
  const details = document.querySelector(`.armoire-section[data-section-id="${sectionId}"]`);
  if (!section || !details) return;
  const checkableItems = section.items.filter(it => it.type !== "text");
  let answered = 0, hasNok = false;
  checkableItems.forEach(item => {
    const row = details.querySelector(`.armoire-item[data-item-id="${item.id}"]`);
    const activeBtn = row?.querySelector(".seg-btn.active");
    if (activeBtn) {
      answered++;
      if (activeBtn.dataset.value === "NOK") hasNok = true;
    }
  });
  const badge = details.querySelector(`.armoire-section-count`);
  badge.textContent = `${answered} / ${checkableItems.length}`;
  badge.classList.toggle("has-nok", hasNok);
  badge.classList.toggle("complete", answered === checkableItems.length);
}

/* ===================================================================== */
/*  Notation automatique : % de points conformes (OK) par rapport au     */
/*  nombre total de points évalués, les points "NC" (non concerné)       */
/*  étant exclus du calcul. Barème :                                     */
/*    100 % de OK  -> Conforme                                           */
/*    >= 80 % de OK -> Admis sous réserves                                */
/*    <  80 % de OK -> Contrôle qualité refusé                           */
/* ===================================================================== */
const ARMOIRE_VERDICT_META = {
  CONFORME: { label: "✓ Conforme", className: "verdict-ok" },
  ADMIS_SOUS_RESERVES: { label: "⚠ Admis sous réserves", className: "verdict-warn" },
  REFUSE: { label: "✕ Contrôle qualité refusé", className: "verdict-refuse" },
};

function computeArmoireNotation() {
  let ok = 0, nok = 0, nc = 0;
  document.querySelectorAll(".armoire-item:not(.armoire-item-text)").forEach(row => {
    const activeBtn = row.querySelector(".seg-btn.active");
    if (!activeBtn) return;
    const value = activeBtn.dataset.value;
    if (value === "OK") ok++;
    else if (value === "NOK") nok++;
    else if (value === "SO") nc++;
  });
  const considered = ok + nok;
  const pct = considered ? (ok / considered) * 100 : null;
  let verdict = null;
  if (pct !== null) {
    if (pct >= 100) verdict = "CONFORME";
    else if (pct >= 80) verdict = "ADMIS_SOUS_RESERVES";
    else verdict = "REFUSE";
  }
  return { ok, nok, nc, considered, pct, verdict };
}

function updateArmoireNotation() {
  const pctLabel = document.getElementById("armoireNotationPct");
  const detailLabel = document.getElementById("armoireNotationDetail");
  const badge = document.getElementById("armoireNotationBadge");
  if (!pctLabel || !detailLabel || !badge) return;

  const { ok, considered, pct, verdict } = computeArmoireNotation();
  pctLabel.textContent = pct === null ? "—" : `${Math.round(pct)} %`;
  detailLabel.textContent =
    `${ok} point${ok > 1 ? "s" : ""} conforme${ok > 1 ? "s" : ""} sur ${considered} évalué${considered > 1 ? "s" : ""} (NC exclus)`;

  badge.classList.remove("verdict-pending", "verdict-ok", "verdict-warn", "verdict-refuse");
  if (!verdict) {
    badge.textContent = "En attente de saisie";
    badge.classList.add("verdict-pending");
  } else {
    badge.textContent = ARMOIRE_VERDICT_META[verdict].label;
    badge.classList.add(ARMOIRE_VERDICT_META[verdict].className);
  }
}

function getArmoirePayload() {
  const sections = ARMOIRE_CHECKLIST.map(section => ({
    id: section.id,
    title: section.title,
    note: section.note || "",
    items: section.items.map(item => {
      const row = document.querySelector(`.armoire-item[data-item-id="${item.id}"]`);
      if (item.type === "text") {
        return {
          id: item.id, label: item.label, type: "text", reg: false,
          comment: row?.querySelector(".armoire-comment")?.value.trim() || "",
        };
      }
      const activeBtn = row?.querySelector(".seg-btn.active");
      return {
        id: item.id, label: item.label, type: "check", reg: !!item.reg,
        value: activeBtn ? activeBtn.dataset.value : "",
        comment: row?.querySelector(".armoire-comment")?.value.trim() || "",
      };
    }),
  }));
  return {
    affaire: document.getElementById("aAffaire").value.trim(),
    identification: document.getElementById("aIdentification").value.trim(),
    plan: document.getElementById("aPlan").value.trim(),
    indice: document.getElementById("aIndice").value.trim(),
    cableur: document.getElementById("aCableur").value.trim(),
    controleur: document.getElementById("aControleur").value.trim(),
    reglementaire: document.getElementById("aReglementaire").checked,
    sections,
  };
}

// Réapplique un état d'armoire sauvegardé (brouillon) : champs d'en-tête, OK/NOK/NC et commentaires.
function setArmoirePayload(ar) {
  if (!ar) return;
  const set = (id, v) => { document.getElementById(id).value = v || ""; };
  set("aAffaire", ar.affaire); set("aIdentification", ar.identification); set("aPlan", ar.plan);
  set("aIndice", ar.indice); set("aCableur", ar.cableur); set("aControleur", ar.controleur);
  document.getElementById("aReglementaire").checked = ar.reglementaire !== false;
  (ar.sections || []).forEach(sec => (sec.items || []).forEach(it => {
    const row = document.querySelector(`.armoire-item[data-item-id="${it.id}"]`);
    if (!row) return;
    const c = row.querySelector(".armoire-comment"); if (c) c.value = it.comment || "";
    row.querySelectorAll(".seg-btn").forEach(b => b.classList.toggle("active", !!it.value && b.dataset.value === it.value));
    row.classList.toggle("has-nok", it.value === "NOK");
  }));
  ARMOIRE_CHECKLIST.forEach(section => updateArmoireSectionCount(section.id));
  updateArmoireNotation();
}

function resetArmoireChecklist() {
  ["aAffaire", "aIdentification", "aPlan", "aIndice", "aCableur", "aControleur"].forEach(id => {
    document.getElementById(id).value = "";
  });
  document.getElementById("aReglementaire").checked = true;
  document.querySelectorAll(".armoire-item .seg-btn.active").forEach(b => b.classList.remove("active"));
  document.querySelectorAll(".armoire-item").forEach(r => r.classList.remove("has-nok"));
  document.querySelectorAll(".armoire-comment").forEach(i => { i.value = ""; });
  ARMOIRE_CHECKLIST.forEach(section => updateArmoireSectionCount(section.id));
  updateArmoireNotation();
}

renderArmoireChecklist();
updateArmoireNotation();

/* ===================================================================== */
/*  Bibliothèque clients (client + sites)                                */
/* ===================================================================== */
async function loadClients() {
  state.clients = await api("/api/clients");
  const dl = document.getElementById("dlClients");
  dl.innerHTML = "";
  state.clients.forEach(c => {
    const opt = document.createElement("option");
    opt.value = c.nom;
    dl.appendChild(opt);
  });
}

function findClientByName(nom) {
  return state.clients.find(c => c.nom.toLowerCase() === (nom || "").trim().toLowerCase());
}

function onClientFieldChanged() {
  const client = findClientByName(document.getElementById("fClient").value);
  const dlSites = document.getElementById("dlSites");
  dlSites.innerHTML = "";
  if (!client) return;
  client.sites.forEach(s => {
    const opt = document.createElement("option");
    opt.value = s.site || "";
    dlSites.appendChild(opt);
  });
  if (client.sites.length === 1) {
    document.getElementById("fSite").value = client.sites[0].site || "";
    document.getElementById("fAdresse").value = client.sites[0].adresse || "";
    document.getElementById("fContact").value = client.sites[0].contact || "";
  }
}
function onSiteFieldChanged() {
  const client = findClientByName(document.getElementById("fClient").value);
  if (!client) return;
  const site = client.sites.find(s => (s.site || "") === document.getElementById("fSite").value);
  if (site) {
    document.getElementById("fAdresse").value = site.adresse || "";
    document.getElementById("fContact").value = site.contact || "";
  }
}

function renderClientsList() {
  const list = document.getElementById("clientsList");
  list.innerHTML = "";
  state.clients.forEach(c => {
    const sites = c.sites.length ? c.sites : [{ id: null, site: "", adresse: "", contact: "" }];
    sites.forEach(s => {
      const row = document.createElement("div");
      row.className = "modal-list-item";
      row.innerHTML = `${c.nom}${s.site ? " — " + s.site : ""}<div class="modal-list-sub">${s.adresse || ""}</div>`;
      row.addEventListener("click", () => {
        list.querySelectorAll(".modal-list-item").forEach(el => el.classList.remove("selected"));
        row.classList.add("selected");
        state.editingClientId = c.id;
        state.editingSiteId = s.id;
        document.getElementById("ceNom").value = c.nom;
        document.getElementById("ceSite").value = s.site || "";
        document.getElementById("ceAdresse").value = s.adresse || "";
        document.getElementById("ceContact").value = s.contact || "";
      });
      row.addEventListener("dblclick", () => applyClientToForm(c, s));
      list.appendChild(row);
    });
  });
}

document.getElementById("btnClientLibrary").addEventListener("click", () => {
  renderClientsList();
  clientFormNew();
  openModal("modalClients");
});
function clientFormNew() {
  state.editingClientId = null;
  state.editingSiteId = null;
  document.getElementById("formClientEdit").reset();
  document.getElementById("ceNom").focus();
}
document.getElementById("btnClientNew").addEventListener("click", clientFormNew);

/* Charge un client (+ site) de la bibliothèque dans le formulaire principal
   du rapport — c'est ce qui manquait : la bibliothèque ne faisait jusque-là
   que gérer les fiches (créer/modifier/supprimer), sans jamais les
   réinjecter dans le rapport en cours. */
function applyClientToForm(client, site) {
  document.getElementById("fClient").value = client.nom || "";
  document.getElementById("fSite").value = site?.site || "";
  document.getElementById("fAdresse").value = site?.adresse || "";
  document.getElementById("fContact").value = site?.contact || "";
  onClientFieldChanged();
  closeAllModals();
  setStatus(`Client « ${client.nom} » chargé dans le rapport`, "success");
}
document.getElementById("btnClientUse").addEventListener("click", () => {
  const nom = document.getElementById("ceNom").value.trim();
  if (!nom) {
    alert("Sélectionne d'abord un client dans la liste à gauche.");
    return;
  }
  const client = state.editingClientId
    ? state.clients.find(c => c.id === state.editingClientId)
    : { nom };
  const site = {
    site: document.getElementById("ceSite").value.trim(),
    adresse: document.getElementById("ceAdresse").value.trim(),
    contact: document.getElementById("ceContact").value.trim(),
  };
  applyClientToForm(client, site);
});

document.getElementById("formClientEdit").addEventListener("submit", async (e) => {
  e.preventDefault();
  const nom = document.getElementById("ceNom").value.trim();
  const site = document.getElementById("ceSite").value.trim();
  const adresse = document.getElementById("ceAdresse").value.trim();
  const contact = document.getElementById("ceContact").value.trim();
  if (!nom) return;
  try {
    if (state.editingClientId) {
      await api(`/api/clients/${state.editingClientId}`, { method: "PUT", body: JSON.stringify({ nom }) });
      if (state.editingSiteId) {
        await api(`/api/sites/${state.editingSiteId}`, { method: "PUT", body: JSON.stringify({ site, adresse, contact }) });
      } else if (site || adresse || contact) {
        await api(`/api/clients/${state.editingClientId}/sites`, { method: "POST", body: JSON.stringify({ site, adresse, contact }) });
      }
    } else {
      await api("/api/clients", { method: "POST", body: JSON.stringify({ nom, site, adresse, contact }) });
    }
    await loadClients();
    renderClientsList();
    clientFormNew();
    setStatus("Bibliothèque clients mise à jour", "success");
  } catch (err) {
    alert(err.message);
  }
});

document.getElementById("btnClientDelete").addEventListener("click", async () => {
  if (!state.editingClientId) return;
  const ok = await confirmDialog("Supprimer ce client ?", "Le client et tous ses sites seront définitivement supprimés.");
  if (!ok) return;
  await api(`/api/clients/${state.editingClientId}`, { method: "DELETE" });
  await loadClients();
  renderClientsList();
  clientFormNew();
});

/* ===================================================================== */
/*  Chargés d'affaire (facultatif) : liste déroulante + e-mail           */
/* ===================================================================== */
async function loadChargesAffaire() {
  state.chargesAffaire = await api("/api/charges-affaire");
  const sel = document.getElementById("fChargeAffaire");
  const current = sel.value;
  sel.innerHTML = '<option value="">— Aucun —</option>';
  state.chargesAffaire.forEach(c => {
    const opt = document.createElement("option");
    opt.value = c.nom; opt.textContent = c.nom;
    sel.appendChild(opt);
  });
  // Valeur reprise d'un brouillon mais absente de la liste : on la garde quand même.
  if (current && !state.chargesAffaire.some(c => c.nom === current)) {
    const opt = document.createElement("option"); opt.value = current; opt.textContent = current; sel.appendChild(opt);
  }
  sel.value = current;
}
function chargeAffaireEmail() {
  const nom = document.getElementById("fChargeAffaire").value;
  const c = state.chargesAffaire.find(x => x.nom === nom);
  return (c && c.email) || "";
}
function renderCaList() {
  const list = document.getElementById("caList");
  list.innerHTML = "";
  state.chargesAffaire.forEach(c => {
    const row = document.createElement("div");
    row.className = "modal-list-item";
    row.textContent = c.nom + (c.email ? " — " + c.email : "");
    row.addEventListener("click", () => {
      list.querySelectorAll(".modal-list-item").forEach(el => el.classList.remove("selected"));
      row.classList.add("selected");
      state.editingCaId = c.id;
      document.getElementById("caNom").value = c.nom;
      document.getElementById("caEmail").value = c.email || "";
    });
    list.appendChild(row);
  });
}
function caFormNew() {
  state.editingCaId = null;
  document.getElementById("formCaEdit").reset();
}
document.getElementById("btnCaLibrary").addEventListener("click", () => { renderCaList(); caFormNew(); openModal("modalCa"); });
document.getElementById("btnCaNew").addEventListener("click", caFormNew);
document.getElementById("formCaEdit").addEventListener("submit", async (e) => {
  e.preventDefault();
  const nom = document.getElementById("caNom").value.trim();
  const email = document.getElementById("caEmail").value.trim();
  if (!nom) return;
  try {
    const body = JSON.stringify({ nom, email });
    if (state.editingCaId) await api(`/api/charges-affaire/${state.editingCaId}`, { method: "PUT", body });
    else await api("/api/charges-affaire", { method: "POST", body });
    await loadChargesAffaire();
    renderCaList(); caFormNew();
    setStatus("Liste des chargés d'affaire mise à jour", "success");
  } catch (err) { alert(err.message || "Erreur lors de l'enregistrement."); }
});
document.getElementById("btnCaDelete").addEventListener("click", async () => {
  if (!state.editingCaId) return;
  const ok = await confirmDialog("Supprimer ce chargé d'affaire ?", "Cette action est irréversible.");
  if (!ok) return;
  await api(`/api/charges-affaire/${state.editingCaId}`, { method: "DELETE" });
  await loadChargesAffaire();
  renderCaList(); caFormNew();
});
document.getElementById("btnCaUse").addEventListener("click", () => {
  const nom = document.getElementById("caNom").value.trim();
  if (!nom || !state.chargesAffaire.some(c => c.nom === nom)) { alert("Sélectionnez d'abord un chargé d'affaire dans la liste de gauche."); return; }
  const sel = document.getElementById("fChargeAffaire");
  sel.value = nom;
  sel.dispatchEvent(new Event("change", { bubbles: true }));
  closeAllModals();
});

/* ===================================================================== */
/*  Bibliothèque techniciens                                             */
/* ===================================================================== */
async function loadTechniciens() {
  state.techniciens = await api("/api/techniciens");
  const dl = document.getElementById("dlTechniciens");
  dl.innerHTML = "";
  state.techniciens.forEach(t => {
    const opt = document.createElement("option");
    opt.value = t.nom;
    dl.appendChild(opt);
  });
}
function renderTechList() {
  const list = document.getElementById("techList");
  list.innerHTML = "";
  state.techniciens.forEach(t => {
    const row = document.createElement("div");
    row.className = "modal-list-item";
    row.textContent = t.nom;
    row.addEventListener("click", () => {
      list.querySelectorAll(".modal-list-item").forEach(el => el.classList.remove("selected"));
      row.classList.add("selected");
      state.editingTechId = t.id;
      document.getElementById("teNom").value = t.nom;
    });
    list.appendChild(row);
  });
}
document.getElementById("btnTechLibrary").addEventListener("click", () => {
  renderTechList();
  techFormNew();
  openModal("modalTechniciens");
});
function techFormNew() {
  state.editingTechId = null;
  document.getElementById("formTechEdit").reset();
  document.getElementById("teNom").focus();
}
document.getElementById("btnTechNew").addEventListener("click", techFormNew);

document.getElementById("formTechEdit").addEventListener("submit", async (e) => {
  e.preventDefault();
  const nom = document.getElementById("teNom").value.trim();
  if (!nom) return;
  try {
    if (state.editingTechId) {
      await api(`/api/techniciens/${state.editingTechId}`, { method: "PUT", body: JSON.stringify({ nom }) });
    } else {
      await api("/api/techniciens", { method: "POST", body: JSON.stringify({ nom }) });
    }
    await loadTechniciens();
    renderTechList();
    techFormNew();
    setStatus("Bibliothèque techniciens mise à jour", "success");
  } catch (err) {
    alert(err.message);
  }
});
document.getElementById("btnTechDelete").addEventListener("click", async () => {
  if (!state.editingTechId) return;
  const ok = await confirmDialog("Supprimer ce technicien ?", "Cette action est irréversible.");
  if (!ok) return;
  await api(`/api/techniciens/${state.editingTechId}`, { method: "DELETE" });
  await loadTechniciens();
  renderTechList();
  techFormNew();
});

document.getElementById("btnTechUse").addEventListener("click", () => {
  const nom = document.getElementById("teNom").value.trim();
  if (!nom) {
    alert("Sélectionne d'abord un technicien dans la liste à gauche.");
    return;
  }
  const field = document.getElementById("fTechnicien");
  field.value = nom;
  field.dispatchEvent(new Event("input", { bubbles: true }));
  closeAllModals();
  setStatus(`Technicien « ${nom} » chargé dans le rapport`, "success");
});

/* ===================================================================== */
/*  Logo client                                                          */
/* ===================================================================== */
const logoZone = document.getElementById("logoZone");
const logoFileInput = document.getElementById("logoFileInput");

async function loadLogos() {
  state.logos = await api("/api/logos");
  const sel = document.getElementById("logoLibrarySelect");
  sel.innerHTML = '<option value="">— Bibliothèque de logos —</option>';
  state.logos.forEach(l => {
    const opt = document.createElement("option");
    opt.value = l.id;
    opt.textContent = l.nom;
    sel.appendChild(opt);
  });
}

/* ---------------------------------------------------------------------
   Compression des images côté navigateur avant envoi au serveur.
   Nécessaire car Vercel plafonne une requête de fonction serverless à
   4,5 Mo (limite fixe de la plateforme, non configurable) : une photo de
   téléphone (souvent 3 à 8 Mo) la dépasse à elle seule, d'où l'erreur
   "413" dès que plusieurs photos sont jointes à un rapport. On redimen-
   sionne et recompresse donc chaque image avant de l'ajouter à l'état,
   sans perte visible pour un rapport (1600px de large suffit largement).
   --------------------------------------------------------------------- */
function compressImageFile(file, { maxDim = 1600, quality = 0.82 } = {}) {
  return new Promise((resolve) => {
    // On ne retouche pas ce qui est déjà léger (ex: logo déjà petit) ou
    // les formats qu'un <canvas> ne saurait pas réencoder proprement.
    if (!file.type.startsWith("image/") || file.type === "image/svg+xml" || file.size < 300 * 1024) {
      resolve(file);
      return;
    }
    const img = new Image();
    const objectUrl = URL.createObjectURL(file);
    img.onload = () => {
      const ratio = Math.min(1, maxDim / Math.max(img.width, img.height));
      const w = Math.max(1, Math.round(img.width * ratio));
      const h = Math.max(1, Math.round(img.height * ratio));
      const canvas = document.createElement("canvas");
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext("2d");
      ctx.drawImage(img, 0, 0, w, h);
      URL.revokeObjectURL(objectUrl);
      canvas.toBlob((blob) => {
        if (!blob || blob.size >= file.size) {
          resolve(file); // la compression n'a rien gagné : on garde l'original
          return;
        }
        const newName = file.name.replace(/\.[^.]+$/, "") + ".jpg";
        resolve(new File([blob], newName, { type: "image/jpeg", lastModified: Date.now() }));
      }, "image/jpeg", quality);
    };
    img.onerror = () => { URL.revokeObjectURL(objectUrl); resolve(file); };
    img.src = objectUrl;
  });
}

async function setLogoClientFromFile(file) {
  const compressed = await compressImageFile(file, { maxDim: 1000, quality: 0.85 });
  state.logoClient = { file: compressed, url: null, name: compressed.name };
  showLogoFilled(URL.createObjectURL(compressed), compressed.name);
}
function setLogoClientFromLibrary(logo) {
  state.logoClient = { file: null, url: logo.url, name: logo.nom };
  showLogoFilled(logo.url, logo.nom);
}
function showLogoFilled(src, name) {
  document.getElementById("logoEmpty").classList.add("hidden");
  const filled = document.getElementById("logoFilled");
  filled.classList.remove("hidden");
  document.getElementById("logoThumb").src = src;
  document.getElementById("logoName").textContent = name;
}
function clearLogoClient() {
  state.logoClient = { file: null, url: null, name: "" };
  document.getElementById("logoEmpty").classList.remove("hidden");
  document.getElementById("logoFilled").classList.add("hidden");
  document.getElementById("logoLibrarySelect").value = "";
}

logoZone.addEventListener("click", (e) => {
  if (e.target.closest(".logo-filled")) return;
  logoFileInput.click();
});
logoZone.addEventListener("dragover", (e) => { e.preventDefault(); logoZone.style.borderColor = "#38BDF8"; });
logoZone.addEventListener("dragleave", () => { logoZone.style.borderColor = ""; });
logoZone.addEventListener("drop", async (e) => {
  e.preventDefault();
  logoZone.style.borderColor = "";
  const file = e.dataTransfer.files[0];
  if (file) await setLogoClientFromFile(file);
});
logoFileInput.addEventListener("change", async () => {
  if (logoFileInput.files[0]) await setLogoClientFromFile(logoFileInput.files[0]);
  logoFileInput.value = "";
});
document.getElementById("btnLogoChange").addEventListener("click", (e) => { e.stopPropagation(); logoFileInput.click(); });
document.getElementById("btnLogoRemove").addEventListener("click", (e) => { e.stopPropagation(); clearLogoClient(); });

document.getElementById("logoLibrarySelect").addEventListener("change", (e) => {
  const id = e.target.value;
  if (!id) return;
  const logo = state.logos.find(l => String(l.id) === id);
  if (logo) setLogoClientFromLibrary(logo);
});

document.getElementById("btnLogoSaveLibrary").addEventListener("click", async () => {
  if (!state.logoClient.file && !state.logoClient.url) {
    alert("Dépose d'abord un logo dans la zone « Logo Client » avant de l'ajouter à la bibliothèque.");
    return;
  }
  const suggested = document.getElementById("fClient").value.trim() || "Logo";
  const nom = prompt("Nom à associer à ce logo dans la bibliothèque :", suggested);
  if (!nom) return;
  try {
    let blob;
    if (state.logoClient.file) {
      blob = state.logoClient.file;
    } else {
      blob = await (await fetch(state.logoClient.url)).blob();
    }
    const fd = new FormData();
    fd.append("nom", nom);
    fd.append("fichier", blob, state.logoClient.name || "logo.png");
    await api("/api/logos", { method: "POST", body: fd });
    await loadLogos();
    setStatus("Logo ajouté à la bibliothèque", "success");
  } catch (err) {
    alert(err.message);
  }
});

/* ===================================================================== */
/*  Galerie mixte photos / blocs de texte                                */
/* ===================================================================== */
const gallery = document.getElementById("gallery");
const photoFileInput = document.getElementById("photoFileInput");
const photoCameraInput = document.getElementById("photoCameraInput");
const photoZone = document.getElementById("photoZone");

async function addPhotoFiles(fileList) {
  const files = Array.from(fileList).filter(f => f.type.startsWith("image/"));
  if (!files.length) return;
  setStatus(`Compression de ${files.length > 1 ? `${files.length} photos` : "la photo"}…`, "info");
  const compressed = await Promise.all(files.map(f => compressImageFile(f)));
  compressed.forEach(file => {
    state.gallery.push({ type: "photo", file, previewUrl: URL.createObjectURL(file), caption: file.name.replace(/\.[^.]+$/, ""), scale: 1.0 });
  });
  renderGallery();
  setStatus("Prêt", "info");
}

photoZone.addEventListener("click", () => photoFileInput.click());
photoZone.addEventListener("dragover", (e) => { e.preventDefault(); photoZone.classList.add("dragover"); });
photoZone.addEventListener("dragleave", () => photoZone.classList.remove("dragover"));
photoZone.addEventListener("drop", async (e) => {
  e.preventDefault();
  photoZone.classList.remove("dragover");
  await addPhotoFiles(e.dataTransfer.files);
});
photoFileInput.addEventListener("change", async () => {
  await addPhotoFiles(photoFileInput.files);
  photoFileInput.value = "";
});
// "capture=environment" fait ouvrir directement l'appareil photo sur un
// smartphone (au lieu du sélecteur de fichiers classique) ; sur un
// ordinateur sans webcam adaptée, le navigateur retombe simplement sur un
// sélecteur de fichiers normal — aucune dégradation à gérer explicitement.
document.getElementById("btnTakePhoto").addEventListener("click", () => photoCameraInput.click());
photoCameraInput.addEventListener("change", async () => {
  await addPhotoFiles(photoCameraInput.files);
  photoCameraInput.value = "";
});
document.getElementById("btnAddText").addEventListener("click", () => {
  state.gallery.push({ type: "text", text: "" });
  renderGallery();
});
function updatePhotoCount() {
  const n = state.gallery.filter(it => it.type === "photo").length;
  document.getElementById("photoCount").textContent = `${n} photo${n > 1 ? "s" : ""}`;
}

function renderGallery() {
  gallery.innerHTML = "";

  const addInsertRow = (index) => {
    const row = document.createElement("div");
    row.className = "gallery-insert";
    const btn = document.createElement("button");
    btn.type = "button";
    btn.textContent = "+ Texte ici";
    btn.addEventListener("click", () => {
      state.gallery.splice(index, 0, { type: "text", text: "" });
      renderGallery();
    });
    row.appendChild(btn);
    gallery.appendChild(row);
  };

  addInsertRow(0);
  state.gallery.forEach((item, idx) => {
    gallery.appendChild(buildGalleryItemEl(item, idx));
    addInsertRow(idx + 1);
  });
  updatePhotoCount();
}

function buildGalleryItemEl(item, idx) {
  const el = document.createElement("div");
  el.className = `gallery-item ${item.type}`;

  if (item.type === "photo") {
    const thumb = document.createElement("img");
    thumb.className = "gallery-thumb";
    thumb.src = item.previewUrl;
    thumb.addEventListener("click", () => openImagePreview(item.previewUrl));
    el.appendChild(thumb);

    const main = document.createElement("div");
    main.className = "gallery-main";
    main.innerHTML = `<div class="cap-label">Légende :</div>`;
    const input = document.createElement("input");
    input.type = "text";
    input.value = item.caption;
    input.addEventListener("input", () => { item.caption = input.value; });
    main.appendChild(input);
    el.appendChild(main);
  } else {
    const main = document.createElement("div");
    main.className = "gallery-main";
    main.innerHTML = `<div class="text-block-title">📝 Texte libre</div>`;
    const textarea = document.createElement("textarea");
    textarea.rows = 2;
    textarea.value = item.text;
    textarea.id = `txt-${idx}-${Date.now()}`;
    textarea.addEventListener("input", () => { item.text = textarea.value; });
    main.appendChild(textarea);
    const emojiBar = document.createElement("div");
    emojiBar.className = "emoji-bar";
    main.appendChild(emojiBar);
    el.appendChild(main);
    // Barre d'emoji spécifique à ce bloc (insère dans son propre textarea)
    QUICK_SYMBOLS.forEach(symbol => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "emoji-btn";
      btn.textContent = symbol;
      btn.addEventListener("click", () => insertAtCursor(textarea, symbol));
      emojiBar.appendChild(btn);
    });
  }

  const controls = document.createElement("div");
  controls.className = "gallery-controls";

  const btnUp = document.createElement("button");
  btnUp.className = "ctrl-btn";
  btnUp.textContent = "▲";
  btnUp.title = "Remonter";
  btnUp.addEventListener("click", () => moveGalleryItem(idx, -1));
  controls.appendChild(btnUp);

  const btnDown = document.createElement("button");
  btnDown.className = "ctrl-btn";
  btnDown.textContent = "▼";
  btnDown.title = "Descendre";
  btnDown.addEventListener("click", () => moveGalleryItem(idx, 1));
  controls.appendChild(btnDown);

  if (item.type === "photo") {
    const btnResize = document.createElement("button");
    btnResize.className = "ctrl-btn";
    btnResize.textContent = "⤢";
    btnResize.title = `Redimensionner (${Math.round(item.scale * 100)}%)`;
    btnResize.addEventListener("click", () => {
      const value = prompt(
        "Taille de l'image dans le rapport, en % de la taille par défaut :\n(100% = taille automatique habituelle)",
        String(Math.round(item.scale * 100))
      );
      if (value === null) return;
      const n = parseInt(value, 10);
      if (!isNaN(n) && n >= 25 && n <= 300) {
        item.scale = n / 100;
        renderGallery();
      }
    });
    controls.appendChild(btnResize);
  }

  const btnDel = document.createElement("button");
  btnDel.className = "ctrl-btn danger";
  btnDel.textContent = "✕";
  btnDel.title = "Supprimer";
  btnDel.addEventListener("click", () => {
    state.gallery.splice(idx, 1);
    renderGallery();
  });
  controls.appendChild(btnDel);

  el.appendChild(controls);
  return el;
}

function moveGalleryItem(idx, direction) {
  const newIdx = idx + direction;
  if (newIdx < 0 || newIdx >= state.gallery.length) return;
  const tmp = state.gallery[idx];
  state.gallery[idx] = state.gallery[newIdx];
  state.gallery[newIdx] = tmp;
  renderGallery();
}

function openImagePreview(src) {
  document.getElementById("previewImageFull").src = src;
  openModal("modalImagePreview");
}

/* ===================================================================== */
/*  Signatures (canvas tactile / souris / stylet)                        */
/* ===================================================================== */
const SIG_KEYS = [
  { key: "technicien", label: "SIGNATURE TECHNICIEN", sourceField: "fTechnicien" },
  { key: "client", label: "SIGNATURE CLIENT", sourceField: "fClient" },
  { key: "exterieur", label: "SIGNATURE INTERVENANT EXTÉRIEUR", sourceField: null },
];

function buildSignatureBlocks() {
  const container = document.getElementById("sigBlocks");
  container.innerHTML = "";
  SIG_KEYS.forEach(({ key, label }) => {
    const block = document.createElement("div");
    block.className = "sig-block";
    block.innerHTML = `
      <label>${label}</label>
      <input type="text" id="sigName-${key}" value="${state.signatures[key].nom || ""}">
      <div class="sig-canvas-wrap">
        <canvas class="sig-canvas" id="sigCanvas-${key}" width="380" height="130"></canvas>
      </div>
      <button type="button" class="sig-clear" data-sig-clear="${key}">Effacer la signature</button>
    `;
    container.appendChild(block);
  });

  SIG_KEYS.forEach(({ key }) => setupSignatureCanvas(key));
  container.querySelectorAll("[data-sig-clear]").forEach(btn => {
    btn.addEventListener("click", () => clearSignatureCanvas(btn.dataset.sigClear));
  });
}

const sigCanvasCtx = {};
function setupSignatureCanvas(key) {
  const canvas = document.getElementById(`sigCanvas-${key}`);
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  if (state.signatures[key].dataUrl) {
    const img = new Image();
    img.onload = () => ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
    img.src = state.signatures[key].dataUrl;
  }
  sigCanvasCtx[key] = { canvas, ctx, drawing: false, hasInk: !!state.signatures[key].dataUrl, lastX: 0, lastY: 0 };

  const getPos = (evt) => {
    const rect = canvas.getBoundingClientRect();
    const scaleX = canvas.width / rect.width;
    const scaleY = canvas.height / rect.height;
    const point = evt.touches ? evt.touches[0] : evt;
    return { x: (point.clientX - rect.left) * scaleX, y: (point.clientY - rect.top) * scaleY };
  };

  const start = (evt) => {
    evt.preventDefault();
    const st = sigCanvasCtx[key];
    st.drawing = true;
    const pos = getPos(evt);
    st.lastX = pos.x; st.lastY = pos.y;
  };
  const move = (evt) => {
    const st = sigCanvasCtx[key];
    if (!st.drawing) return;
    evt.preventDefault();
    const pos = getPos(evt);
    st.ctx.strokeStyle = "#0B0F19";
    st.ctx.lineWidth = 2.4;
    st.ctx.lineCap = "round";
    st.ctx.lineJoin = "round";
    st.ctx.beginPath();
    st.ctx.moveTo(st.lastX, st.lastY);
    st.ctx.lineTo(pos.x, pos.y);
    st.ctx.stroke();
    st.lastX = pos.x; st.lastY = pos.y;
    st.hasInk = true;
  };
  const end = () => { sigCanvasCtx[key].drawing = false; };

  canvas.addEventListener("mousedown", start);
  canvas.addEventListener("mousemove", move);
  window.addEventListener("mouseup", end);
  canvas.addEventListener("touchstart", start, { passive: false });
  canvas.addEventListener("touchmove", move, { passive: false });
  canvas.addEventListener("touchend", end);
}
function clearSignatureCanvas(key) {
  const st = sigCanvasCtx[key];
  st.ctx.fillStyle = "#FFFFFF";
  st.ctx.fillRect(0, 0, st.canvas.width, st.canvas.height);
  st.hasInk = false;
}

document.getElementById("btnSignatures").addEventListener("click", () => {
  buildSignatureBlocks();
  // Pré-remplissage : technicien/client du rapport en cours si pas déjà défini.
  if (!state.signatures.technicien.nom) {
    document.getElementById("sigName-technicien").value = document.getElementById("fTechnicien").value;
  }
  if (!state.signatures.client.nom) {
    document.getElementById("sigName-client").value = document.getElementById("fClient").value;
  }
  openModal("modalSignatures");
});

document.getElementById("btnSigValidate").addEventListener("click", () => {
  SIG_KEYS.forEach(({ key }) => {
    const nom = document.getElementById(`sigName-${key}`).value.trim();
    const st = sigCanvasCtx[key];
    state.signatures[key] = {
      nom,
      dataUrl: st.hasInk ? st.canvas.toDataURL("image/png") : null,
    };
  });
  closeAllModals();
  setStatus("Signatures enregistrées", "success");
});

/* ===================================================================== */
/*  Génération du rapport (.docx ou .pdf — même contenu, deux formats)   */
/* ===================================================================== */
async function buildGenerateFormData() {
  const content = [];
  const photoFiles = [];
  for (const item of state.gallery) {
    if (item.type === "photo") {
      if (!item.file && item.remoteUrl) {   // photo reprise d'un brouillon : on la récupère depuis le stockage
        const blob = await (await fetch(item.remoteUrl)).blob();
        item.file = new File([blob], "photo.jpg", { type: blob.type || "image/jpeg" });
      }
      const idx = photoFiles.length;
      photoFiles.push(item.file);
      content.push({ type: "photo", photo_index: idx, caption: item.caption, scale: item.scale });
    } else {
      if (item.text.trim()) content.push({ type: "text", text: item.text });
    }
  }

  const payload = {
    template: state.template,
    folder: document.getElementById("fFolder").value.trim(),
    date: document.getElementById("fDate").value.trim(),
    technicien: document.getElementById("fTechnicien").value.trim(),
    charge_affaire: document.getElementById("fChargeAffaire").value.trim(),
    client: document.getElementById("fClient").value.trim(),
    site: document.getElementById("fSite").value.trim(),
    adresse: document.getElementById("fAdresse").value.trim(),
    include_map: document.getElementById("fIncludeMap").checked,
    contact: document.getElementById("fContact").value.trim(),
    equipement: document.getElementById("fEquipement").value.trim(),
    serie: document.getElementById("fSerie").value.trim(),
    observations: document.getElementById("fObservations").value.trim(),
    filename: (state.template === "demande_materiel_smati" ? document.getElementById("dmFilename").value.trim()
      : state.template === "planning_smati" ? document.getElementById("plFilename").value.trim()
      : document.getElementById("fFilename").value.trim()) || "rapport",
    items: (isArmoireTemplate(state.template) || isStandaloneTemplate(state.template)) ? [] : getItemsPayload(),
    demande: state.template === "demande_materiel_smati" ? getDemandePayload() : null,
    planning: state.template === "planning_smati" ? getPlanningPayload() : null,
    armoire: isArmoireTemplate(state.template) ? getArmoirePayload() : null,
    content,
    signatures: {
      technicien: { nom: state.signatures.technicien.nom || document.getElementById("fTechnicien").value.trim(), image: state.signatures.technicien.dataUrl },
      client: { nom: state.signatures.client.nom || document.getElementById("fClient").value.trim(), image: state.signatures.client.dataUrl },
      exterieur: { nom: state.signatures.exterieur.nom, image: state.signatures.exterieur.dataUrl },
    },
  };

  const fd = new FormData();
  fd.append("payload", JSON.stringify(payload));
  photoFiles.forEach((file, i) => fd.append(`photo_${i}`, file));
  if (state.logoClient.file) {
    fd.append("logo", state.logoClient.file);
  } else if (state.logoClient.url) {
    const blob = await (await fetch(state.logoClient.url)).blob();
    fd.append("logo", blob, "logo.png");
  }

  // Estimation de la taille totale envoyée (photos + logo + signatures en
  // base64 dans le payload JSON) : Vercel plafonne une requête de fonction
  // serverless à 4,5 Mo, limite fixe de la plateforme. On prévient donc
  // clairement plutôt que de laisser échouer avec un 413 cryptique.
  let estimatedBytes = JSON.stringify(payload).length;
  for (const file of photoFiles) estimatedBytes += file.size;
  if (state.logoClient.file) estimatedBytes += state.logoClient.file.size;

  return { fd, filename: payload.filename, estimatedBytes };
}

async function generateReportFile({ endpoint, extension, statusVerb }) {
  setStatus(`${statusVerb} en cours…`, "info");
  try {
    const { fd, filename, estimatedBytes } = await buildGenerateFormData();

    const MAX_BYTES = 4.3 * 1024 * 1024; // marge sous la limite Vercel (4,5 Mo)
    if (estimatedBytes > MAX_BYTES) {
      throw new Error(
        `Le rapport est trop volumineux pour être envoyé (≈${(estimatedBytes / 1024 / 1024).toFixed(1)} Mo, `
        + `limite 4,5 Mo). Retirez quelques photos ou générez le rapport en plusieurs fois.`
      );
    }

    const resp = await fetch(endpoint, { method: "POST", credentials: "same-origin", body: fd });
    if (!resp.ok) {
      let msg = `Erreur serveur (${resp.status})`;
      if (resp.status === 413) {
        msg = "Le rapport est trop volumineux pour être envoyé (limite 4,5 Mo). Retirez quelques photos ou générez le rapport en plusieurs fois.";
      } else {
        try { const j = await resp.json(); msg = j.error || msg; } catch (_) {}
      }
      throw new Error(msg);
    }
    // Avertissement best-effort remonté par le serveur si le rapport n'a
    // pas pu être enregistré dans "Tous les rapports" (Blob/DB), même si
    // le fichier généré ci-dessous est bien valide et téléchargé.
    const rawSaveWarning = resp.headers.get("X-Report-Save-Warning");
    const saveWarning = rawSaveWarning ? decodeURIComponent(rawSaveWarning) : null;

    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename.toLowerCase().endsWith(`.${extension}`) ? filename : `${filename}.${extension}`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);

    if (saveWarning) {
      setStatus(`Rapport ${extension.toUpperCase()} généré, mais pas enregistré dans "Tous les rapports" : ${saveWarning}`, "error");
    } else {
      setStatus(`Rapport ${extension.toUpperCase()} généré avec succès`, "success");
    }
    markDraftGenerated();
  } catch (err) {
    setStatus(`Échec : ${err.message}`, "error");
  }
}

document.getElementById("btnGenerate").addEventListener("click", () => {
  generateReportFile({ endpoint: "/api/generate", extension: "docx", statusVerb: "Génération du rapport Word" });
});
document.getElementById("btnGeneratePdf").addEventListener("click", () => {
  generateReportFile({ endpoint: "/api/generate-pdf", extension: "pdf", statusVerb: "Génération du rapport PDF" });
});

/* ===================================================================== */
/*  Envoi du rapport par email                                           */
/* ===================================================================== */
document.getElementById("btnEmailReport").addEventListener("click", () => {
  document.getElementById("emailError").classList.add("hidden");
  const emailToInput = document.getElementById("emailTo");
  if (!emailToInput.value) {
    emailToInput.value = state.user?.email || "";
  }
  // Chargé d'affaire (facultatif) : son adresse est préchargée dans « autres destinataires ».
  const caMail = chargeAffaireEmail();
  const more = document.getElementById("emailToMore");
  if (caMail && !more.value.toLowerCase().includes(caMail.toLowerCase())) {
    more.value = (more.value.trim() ? more.value.trim() + "; " : "") + caMail;
  }
  openModal("modalEmail");
});

document.getElementById("btnEmailSend").addEventListener("click", async () => {
  const emailError = document.getElementById("emailError");
  emailError.classList.add("hidden");

  const emailTo = document.getElementById("emailTo").value.trim();
  const emailToMore = document.getElementById("emailToMore").value.trim();
  const mailRe = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;
  const all = (emailTo + ";" + emailToMore).split(/[,;\s]+/).map(x => x.trim()).filter(Boolean);
  const bad = all.find(x => !mailRe.test(x));
  if (!emailTo || !all.length || bad) {
    emailError.textContent = bad ? `Adresse email invalide : ${bad}` : "Merci de saisir une adresse email valide.";
    emailError.classList.remove("hidden");
    return;
  }

  const btn = document.getElementById("btnEmailSend");
  btn.disabled = true;
  btn.textContent = "Envoi en cours…";
  try {
    const { fd, estimatedBytes } = await buildGenerateFormData();

    const MAX_BYTES = 4.3 * 1024 * 1024;
    if (estimatedBytes > MAX_BYTES) {
      throw new Error(
        `Le rapport est trop volumineux pour être envoyé (≈${(estimatedBytes / 1024 / 1024).toFixed(1)} Mo, `
        + `limite 4,5 Mo). Retirez quelques photos ou générez le rapport en plusieurs fois.`
      );
    }

    fd.append("email_to", emailTo);
    fd.append("email_to_more", emailToMore);
    fd.append("email_format", document.getElementById("emailFormat").value);

    const resp = await fetch("/api/send-report-email", { method: "POST", credentials: "same-origin", body: fd });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      throw new Error(data.error || `Erreur serveur (${resp.status})`);
    }

    closeAllModals();
    markDraftGenerated();
    if (data.save_warning) {
      setStatus(`Rapport envoyé à ${data.sent_to}, mais pas enregistré dans "Tous les rapports" : ${data.save_warning}`, "error");
    } else {
      setStatus(`Rapport envoyé par email à ${data.sent_to}${data.cc && data.cc.length ? " (copie : " + data.cc.join(", ") + ")" : ""}`, "success");
    }
  } catch (err) {
    emailError.textContent = err.message;
    emailError.classList.remove("hidden");
  } finally {
    btn.disabled = false;
    btn.textContent = "Envoyer";
  }
});

/* ===================================================================== */
/*  Réinitialisation du formulaire                                       */
/* ===================================================================== */
document.getElementById("btnReset").addEventListener("click", async () => {
  const ok = await confirmDialog(
    "Réinitialiser le rapport ?",
    "Tous les champs, photos, textes, le logo client et les signatures en cours seront effacés. Cette action est irréversible."
  );
  if (!ok) return;
  resetReportForm();
  await discardDraft();
  setStatus("Formulaire réinitialisé", "info");
});

// Remet le formulaire du rapport à zéro (sans toucher aux brouillons enregistrés).
function resetReportForm() {
  ["fFolder", "fTechnicien", "fChargeAffaire", "fClient", "fSite", "fAdresse", "fContact", "fEquipement", "fSerie", "fObservations"]
    .forEach(id => { document.getElementById(id).value = ""; });
  document.getElementById("fIncludeMap").checked = false;
  state.template = (state.allowedTemplates && state.allowedTemplates[0]) || "intervention";
  document.querySelectorAll(".template-tab").forEach(t => t.classList.toggle("active", t.dataset.template === state.template));
  setDefaultDateAndFilename();

  itemsBody.innerHTML = "";
  selectedRow = null;
  buildItemsTableEmptyRow();

  resetArmoireChecklist();
  applyTemplateVisibility(state.template);

  state.gallery = [];
  renderGallery();

  clearLogoClient();

  state.signatures = {
    technicien: { nom: "", dataUrl: null },
    client: { nom: "", dataUrl: null },
    exterieur: { nom: "", dataUrl: null },
  };
}

/* ===================================================================== */
/*  Modales génériques                                                   */
/* ===================================================================== */
function openModal(id) {
  document.getElementById("modalBackdrop").classList.remove("hidden");
  document.getElementById(id).classList.remove("hidden");
}
function closeAllModals() {
  document.getElementById("modalBackdrop").classList.add("hidden");
  document.querySelectorAll(".modal").forEach(m => m.classList.add("hidden"));
}
function wireStaticButtons() {
  document.getElementById("modalBackdrop").addEventListener("click", closeAllModals);
  document.querySelectorAll("[data-close]").forEach(btn => btn.addEventListener("click", closeAllModals));
}

/* ===================================================================== */
/*  Sélecteur de template de rapport                                     */
/* ===================================================================== */
const isArmoireTemplate = t => t === "verif_armoire" || t === "verif_armoire_crealis";
const isSmatiTemplate = t => t === "verif_armoire_crealis" || t === "demande_materiel_smati" || t === "planning_smati";
// Le thème clair commun (base Crealis) sert aussi aux onglets SMATI, qui le surchargent en rouge/orange.
const isCrealisTemplate = t => t === "crealis" || isSmatiTemplate(t);
const isStandaloneTemplate = t => t === "demande_materiel_smati" || t === "planning_smati";

function applyTemplateVisibility(template) {
  document.querySelectorAll(".tpl-panel").forEach(panel => {
    panel.classList.toggle("hidden", !panel.classList.contains(`tpl-${template}`));
  });
  // Thème clair bleu/vert propre à l'onglet Crealis.
  document.documentElement.classList.toggle("theme-crealis", isCrealisTemplate(template));
  applyBrandForTemplate(template);
  // Onglet SMATI : palette rouge/orange + fond animé 3D (uniquement ici).
  document.documentElement.classList.toggle("theme-smati", isSmatiTemplate(template));
  // Les onglets "Demande de matériel" / "Planning" occupent toute la page : pas de panneaux partagés.
  document.documentElement.classList.toggle("standalone-tpl", isStandaloneTemplate(template));
  if (window.SmatiBg) { template === "verif_armoire_crealis" ? window.SmatiBg.start() : window.SmatiBg.stop(); }
  if (template === "demande_materiel_smati") initDemandeMateriel();
  if (template === "planning_smati") initPlanning();
}

// Bandeau du haut : logo + titre spécifiques à l'onglet Crealis (Climalife),
// valeurs Mounier d'origine pour tous les autres onglets.
const BRAND_DEFAULT = {
  icon: "assets/logo-mounier.png",
  title: "Logiciel de compte rendus d'interventions Mounier SAS",
  alt: "Mounier SAS",
};
const BRAND_CREALIS = {
  icon: "assets/logo-climalife.png",
  title: "Compte Rendu Intervention SERVICES Climalife",
  alt: "Climalife",
};
const BRAND_SMATI_DM = { icon: "assets/logo-smati.png", title: "Demande de Matériel SMATI", alt: "SMATI" };
const BRAND_SMATI_PL = { icon: "assets/logo-smati.png", title: "Planning de Réalisation SMATI", alt: "SMATI" };
const BRAND_SMATI = {
  icon: "assets/logo-smati.png",
  title: "Vérification Armoire Electrique SMATI",
  alt: "SMATI",
};
function applyBrandForTemplate(template) {
  const brand = template === "verif_armoire_crealis" ? BRAND_SMATI
    : template === "demande_materiel_smati" ? BRAND_SMATI_DM
    : template === "planning_smati" ? BRAND_SMATI_PL
    : template === "crealis" ? BRAND_CREALIS : BRAND_DEFAULT;
  const icon = document.getElementById("brandIcon");
  const title = document.getElementById("brandTitle");
  const box = document.getElementById("topbarBrand");
  if (!icon || !title || !box) return;
  icon.src = brand.icon;
  icon.alt = brand.alt;
  title.textContent = brand.title;
  box.title = brand.title;
}


/* ===================================================================== */
/*  SMATI : Demande de matériel + Planning de réalisation (Gantt)        */
/* ===================================================================== */
const $id = id => document.getElementById(id);
const todayISO = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
};
const stampOf = () => todayISO().replace(/-/g, "");

document.querySelectorAll("[data-proxy]").forEach(btn => {
  btn.addEventListener("click", () => $id(btn.dataset.proxy).click());
});

/* ---- Demande de matériel ---- */
function addDmRow(values = {}) {
  const tr = document.createElement("tr");
  tr.innerHTML = `
    <td><input type="text" class="dm-ref" placeholder="Réf."></td>
    <td><input type="text" class="dm-des" placeholder="Désignation du matériel"></td>
    <td><input type="number" class="dm-qte" min="0" step="any" value="1"></td>
    <td><input type="text" class="dm-uni" placeholder="u" list="dmUnits"></td>
    <td><input type="text" class="dm-obs" placeholder="Précision…"></td>
    <td><input type="number" class="dm-rec" min="0" step="any" placeholder="0"></td>
    <td><button type="button" class="btn-icon dm-del" title="Supprimer la ligne">✕</button></td>`;
  tr.querySelector(".dm-ref").value = values.ref || "";
  tr.querySelector(".dm-des").value = values.designation || "";
  if (values.qte !== undefined) tr.querySelector(".dm-qte").value = values.qte;
  tr.querySelector(".dm-uni").value = values.unite || "";
  tr.querySelector(".dm-obs").value = values.observations || "";
  tr.querySelector(".dm-rec").value = values.recue || "";
  tr.querySelectorAll(".dm-qte, .dm-rec").forEach(i => i.addEventListener("input", updateDmReception));
  tr.querySelector(".dm-del").addEventListener("click", () => { tr.remove(); updateDmCount(); });
  $id("dmBody").appendChild(tr);
  updateDmCount();
  return tr;
}
function updateDmCount() { $id("dmCount").textContent = $id("dmBody").children.length; updateDmReception(); }
function updateDmReception() {
  let total = 0, recu = 0;
  [...$id("dmBody").children].forEach(tr => {
    const q = parseFloat(tr.querySelector(".dm-qte").value) || 0;
    const r = parseFloat(tr.querySelector(".dm-rec").value) || 0;
    total += q; recu += Math.min(r, q);
  });
  const pct = total > 0 ? Math.round(100 * recu / total) : 0;
  $id("dmRecBar").style.width = pct + "%";
  $id("dmRecTxt").textContent = pct + " %";
}

let dmReady = false;
function initDemandeMateriel() {
  if (!dmReady) {
    dmReady = true;
    const dl = document.createElement("datalist");
    dl.id = "dmUnits";
    ["u", "m", "ml", "kg", "lot", "boîte", "rouleau"].forEach(v => { const o = document.createElement("option"); o.value = v; dl.appendChild(o); });
    document.body.appendChild(dl);
    $id("dmAddRow").addEventListener("click", () => addDmRow().querySelector(".dm-ref").focus());
    $id("dmDate").value = todayISO();
    addDmRow();
    wireDemandeStorage();
    setupDraft(draftKey("demande"), ".tpl-demande_materiel_smati", getDemandePayload, dmSetForm, () => dmCurrentId);
  }
  if (!$id("dmFilename").value) $id("dmFilename").value = `Demande_Materiel_${stampOf()}`;
}
function getDemandePayload() {
  const lignes = [...$id("dmBody").children].map(tr => ({
    ref: tr.querySelector(".dm-ref").value.trim(),
    designation: tr.querySelector(".dm-des").value.trim(),
    qte: tr.querySelector(".dm-qte").value,
    unite: tr.querySelector(".dm-uni").value.trim(),
    observations: tr.querySelector(".dm-obs").value.trim(),
    recue: tr.querySelector(".dm-rec").value,
  })).filter(l => l.ref || l.designation);
  const v = id => $id(id).value.trim();
  return {
    affaire: v("dmAffaire"), date: v("dmDate"), demandeur: v("dmDemandeur"), client: v("dmClient"),
    site: v("dmSite"), fournisseur: v("dmFournisseur"), livraison: v("dmLivraison"), lieu: v("dmLieu"),
    urgence: $id("dmUrgence").value, observations: v("dmObservations"), lignes,
    statut: $id("dmStatut").value,
    suivi: { commande_num: v("dmCmdNum"), commande_date: $id("dmCmdDate").value, livraison_reelle: $id("dmLivReelle").value, commentaire: v("dmSuiviCom") },
  };
}

/* ---- Brouillon du rapport en cours : sauvegardé sur le serveur ---- */
// Le rapport d'un technicien est enregistré automatiquement (champs, tableau, contrôle d'armoire, photos,
// signatures, logo) : il le retrouve tel quel plusieurs heures plus tard, même depuis un autre appareil.
const DRAFT_TEXT_FIELDS = ["fFolder", "fTechnicien", "fChargeAffaire", "fClient", "fSite", "fAdresse", "fContact", "fEquipement", "fSerie", "fObservations"];
const DRAFT_FIELDS = [...DRAFT_TEXT_FIELDS, "fDate", "fFilename"];
let draftLastJson = "", draftBusy = false, draftTimerStarted = false, draftId = null;

function draftSetIndicator(text, kind) {
  const el = document.getElementById("draftIndicator");
  if (!el) return;
  el.textContent = text; el.className = "draft-indicator" + (kind ? " " + kind : "");
}
const draftClock = () => new Date().toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" });

function draftHasContent() {
  if (DRAFT_TEXT_FIELDS.some(id => document.getElementById(id).value.trim())) return true;
  if (state.gallery.length || state.logoClient.file || state.logoClient.url) return true;
  if (Object.values(state.signatures).some(s => s.nom || s.dataUrl)) return true;
  const it = getItemsPayload();
  if (it.length > 1 || (it[0] && (it[0].designation !== "Prestation / Élément" || it[0].qte !== 1 || it[0].pu !== 0))) return true;
  const ar = getArmoirePayload();
  if (["affaire", "identification", "plan", "indice", "cableur", "controleur"].some(k => ar[k])) return true;
  return ar.sections.some(sec => sec.items.some(i => i.value || i.comment));
}

// Envoie vers le stockage les photos / le logo qui n'y sont pas encore (sinon ils seraient perdus à la fermeture).
async function draftUploadFile(file) {
  const fd = new FormData(); fd.append("fichier", file, file.name || "photo.jpg");
  return (await api("/api/draft/photo", { method: "POST", body: fd })).url;
}
async function draftSyncUploads() {
  for (const item of state.gallery) {
    if (item.type === "photo" && !item.remoteUrl && item.file) {
      try { item.remoteUrl = await draftUploadFile(item.file); } catch (_) { /* réessayé au prochain passage */ }
    }
  }
  const lg = state.logoClient;
  if (lg.file && !lg.remoteUrl) { try { lg.remoteUrl = await draftUploadFile(lg.file); } catch (_) {} }
}

function serializeDraft() {
  const fields = Object.fromEntries(DRAFT_FIELDS.map(id => [id, document.getElementById(id).value]));
  return {
    v: 1,
    template: state.template,
    fields, include_map: document.getElementById("fIncludeMap").checked,
    items: getItemsPayload(),
    armoire: getArmoirePayload(),
    gallery: state.gallery.map(it => it.type === "photo"
      ? (it.remoteUrl ? { type: "photo", url: it.remoteUrl, caption: it.caption, scale: it.scale } : null)
      : { type: "text", text: it.text }).filter(Boolean),
    logo: (state.logoClient.remoteUrl || state.logoClient.url) ? { url: state.logoClient.remoteUrl || state.logoClient.url, name: state.logoClient.name } : null,
    signatures: state.signatures,
  };
}

async function draftTick() {
  if (draftBusy || !state.user || isStandaloneTemplate(state.template)) return;   // demande/planning : enregistrement dédié
  draftBusy = true;
  try {
    if (!draftHasContent()) {
      if (draftLastJson && draftId) { await api(`/api/drafts/${draftId}`, { method: "DELETE" }); }
      if (draftLastJson) { draftLastJson = ""; draftId = null; draftSetIndicator("", ""); refreshDraftCount(); }
      return;
    }
    await draftSyncUploads();
    const json = JSON.stringify(serializeDraft());
    if (json === draftLastJson) return;
    draftSetIndicator("⏳ Enregistrement du brouillon…", "");
    if (draftId) {
      await api(`/api/drafts/${draftId}`, { method: "PUT", body: JSON.stringify({ draft: JSON.parse(json) }) });
    } else {
      const r = await api("/api/drafts", { method: "POST", body: JSON.stringify({ draft: JSON.parse(json) }) });
      draftId = r.id;
      setDraftCount(r.pending);
      if (r.alert_sent) setStatus("Vous avez plus de 5 rapports non générés : un e-mail de rappel vous a été envoyé.", "info");
    }
    draftLastJson = json;
    draftSetIndicator(`💾 Brouillon enregistré à ${draftClock()}`, "ok");
  } catch (e) {
    draftSetIndicator("⚠️ Brouillon non enregistré", "warn");
    if (/Limite de/.test(e.message || "")) setStatus(e.message, "error");
  } finally { draftBusy = false; }
}

function startDraftAutosave() {
  if (draftTimerStarted) return;
  draftTimerStarted = true;
  setInterval(draftTick, 8000);
  document.addEventListener("visibilitychange", () => { if (document.visibilityState === "hidden") draftTick(); });
  window.addEventListener("pagehide", draftTick);
}

async function discardDraft() {
  const id = draftId;
  draftLastJson = ""; draftId = null;
  draftSetIndicator("", "");
  if (id) { try { await api(`/api/drafts/${id}`, { method: "DELETE" }); } catch (_) {} }
  refreshDraftCount();
}

// Le rapport vient d'être généré / envoyé : son brouillon ne compte plus comme « non généré ».
async function markDraftGenerated() {
  if (!draftId) return;
  try { const r = await api(`/api/drafts/${draftId}/generated`, { method: "POST" }); setDraftCount(r.pending); } catch (_) {}
}

function setDraftCount(n) {
  const b = document.getElementById("btnDrafts");
  if (b) b.textContent = `📝 Mes brouillons${n ? " (" + n + ")" : ""}`;
}
async function refreshDraftCount() {
  try { const r = await api("/api/drafts"); setDraftCount(r.pending); return r; } catch (_) { return null; }
}

function applyDraft(d) {
  const f = d.fields || {};
  if (f.fChargeAffaire) {   // valeur absente de la liste : on l'ajoute pour ne pas la perdre
    const sel = document.getElementById("fChargeAffaire");
    if (![...sel.options].some(o => o.value === f.fChargeAffaire)) {
      const o = document.createElement("option"); o.value = o.textContent = f.fChargeAffaire; sel.appendChild(o);
    }
  }
  DRAFT_FIELDS.forEach(id => { if (f[id] !== undefined) document.getElementById(id).value = f[id]; });
  document.getElementById("fIncludeMap").checked = !!d.include_map;
  const allowed = state.allowedTemplates || ["intervention"];
  state.template = allowed.includes(d.template) && !isStandaloneTemplate(d.template) ? d.template : (allowed.find(t => !isStandaloneTemplate(t)) || allowed[0]);
  document.querySelectorAll(".template-tab").forEach(t => t.classList.toggle("active", t.dataset.template === state.template));
  applyTemplateVisibility(state.template);

  itemsBody.innerHTML = ""; selectedRow = null;
  (d.items && d.items.length ? d.items : [null]).forEach(it => {
    addItemRow();
    if (!it) return;
    const tr = itemsBody.lastElementChild;
    tr.querySelector(".it-desig").value = it.designation; tr.querySelector(".it-qte").value = it.qte; tr.querySelector(".it-pu").value = it.pu;
  });
  updateItemsTotal();
  setArmoirePayload(d.armoire);

  state.gallery = (d.gallery || []).map(it => it.type === "photo"
    ? { type: "photo", file: null, remoteUrl: it.url, previewUrl: it.url, caption: it.caption || "", scale: it.scale || 1.0 }
    : { type: "text", text: it.text || "" });
  renderGallery();
  state.signatures = { technicien: { nom: "", dataUrl: null }, client: { nom: "", dataUrl: null }, exterieur: { nom: "", dataUrl: null }, ...(d.signatures || {}) };
  if (d.logo && d.logo.url) {
    state.logoClient = { file: null, url: d.logo.url, remoteUrl: d.logo.url, name: d.logo.name || "logo" };
    showLogoFilled(d.logo.url, state.logoClient.name);
  }
}

async function restoreDraft() {
  try {
    const list = await api("/api/drafts");
    setDraftCount(list.pending);
    const last = list.items.find(i => !i.genere);
    if (!last) return;
    const r = await api(`/api/drafts/${last.id}`);
    if (!r.draft) return;
    applyDraft(r.draft);
    draftId = last.id;
    draftLastJson = JSON.stringify(serializeDraft());
    const when = r.updated_at ? formatRapportDate(r.updated_at) : "";
    draftSetIndicator(`📝 Brouillon repris${when ? " (enregistré le " + when + ")" : ""}`, "ok");
    setStatus("Votre rapport en cours a été repris là où vous l'aviez laissé.", "success");
  } catch (_) { /* pas de brouillon exploitable : formulaire vierge */ }
}

/* ---- Brouillons locaux : le travail en cours survit à un rechargement de page ---- */
const draftKey = n => `smati_draft_${n}_${state.user ? state.user.id : "0"}`;   // un brouillon par compte
function setupDraft(key, panelSel, getPayload, applyPayload, getId) {
  const save = () => {
    try { localStorage.setItem(key, JSON.stringify({ id: getId(), data: getPayload() })); } catch (_) {}
  };
  let t = null;
  const panel = document.querySelector(panelSel);
  ["input", "change", "click"].forEach(ev => panel.addEventListener(ev, () => { clearTimeout(t); t = setTimeout(save, 400); }));
  try {
    const raw = localStorage.getItem(key);
    if (raw) { const d = JSON.parse(raw); if (d && d.data) { applyPayload(d.data, d.id || null); return true; } }
  } catch (_) {}
  return false;
}
const clearDraft = key => { try { localStorage.removeItem(key); } catch (_) {} };

/* ---- Demandes de matériel : stockage, suivi, export Excel ---- */
let dmCurrentId = null;

function dmSetForm(d, id) {
  dmCurrentId = id || null;
  const set = (el, v) => { $id(el).value = v || ""; };
  set("dmAffaire", d.affaire); set("dmDate", d.date); set("dmDemandeur", d.demandeur); set("dmClient", d.client);
  set("dmSite", d.site); set("dmFournisseur", d.fournisseur); set("dmLivraison", d.livraison); set("dmLieu", d.lieu);
  $id("dmUrgence").value = d.urgence || "Normale";
  set("dmObservations", d.observations);
  $id("dmStatut").value = d.statut || "Brouillon";
  const s = d.suivi || {};
  set("dmCmdNum", s.commande_num); set("dmCmdDate", s.commande_date); set("dmLivReelle", s.livraison_reelle); set("dmSuiviCom", s.commentaire);
  $id("dmBody").innerHTML = "";
  (d.lignes && d.lignes.length ? d.lignes : [{}]).forEach(l => addDmRow(l));
  updateDmCount();
  const hist = d.historique || [];
  $id("dmHistoryBox").hidden = !hist.length;
  $id("dmHistory").innerHTML = hist.slice().reverse().map(h => `<li>${escHtml(h.date)} — <b>${escHtml(h.statut)}</b>${h.par ? " (" + escHtml(h.par) + ")" : ""}</li>`).join("");
  $id("dmSave").textContent = id ? "💾 Mettre à jour" : "💾 Enregistrer";
}
const escHtml = t => String(t ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

async function dmSave() {
  try {
    const body = JSON.stringify({ demande: getDemandePayload() });
    if (dmCurrentId) {   // demande supprimée entre-temps par quelqu'un d'autre : on la recrée
      try { await api(`/api/demandes-materiel/${dmCurrentId}`); } catch (e) { if (/introuvable/i.test(e.message)) dmCurrentId = null; }
    }
    const saved = dmCurrentId
      ? await api(`/api/demandes-materiel/${dmCurrentId}`, { method: "PUT", body })
      : await api("/api/demandes-materiel", { method: "POST", body });
    dmSetForm(saved.demande, saved.id);
    setStatus(`Demande enregistrée (n° ${saved.id}) — statut : ${saved.statut}`, "success");
  } catch (e) { setStatus(`Échec de l'enregistrement : ${e.message}`, "error"); }
}

async function dmRefreshList() {
  const box = $id("dmListBody");
  const qs = new URLSearchParams({ q: $id("dmListQ").value.trim(), statut: $id("dmListStatut").value });
  try {
    const rows = await api(`/api/demandes-materiel?${qs}`);
    if (!rows.length) { box.innerHTML = `<div class="dm-empty">Aucune demande enregistrée.</div>`; return; }
    box.innerHTML = rows.map(r => `
      <div class="dm-item" data-id="${r.id}">
        <div class="t">${escHtml(r.affaire || "Sans n° d'affaire")} — ${escHtml(r.client || "client ?")}</div>
        <div class="a"><button type="button" class="btn btn-ghost btn-sm" data-act="open">Ouvrir</button><button type="button" class="btn btn-danger-ghost btn-sm" data-act="del">Supprimer</button></div>
        <div class="s"><span class="dm-badge st-${escHtml(r.statut.split(" ")[0].toLowerCase())}">${escHtml(r.statut)}</span>
          · ${r.nb_lignes} ligne(s) · reçu ${r.reception_pct} %${r.livraison ? " · livraison " + escHtml(r.livraison.split("-").reverse().join("/")) : ""}
          ${r.demandeur ? "· " + escHtml(r.demandeur) : ""} · maj ${escHtml(r.updated_at.slice(0, 16))}</div>
      </div>`).join("");
  } catch (e) { box.innerHTML = `<div class="dm-empty">${escHtml(e.message)}</div>`; }
}

function wireDemandeStorage() {
  $id("dmSave").addEventListener("click", dmSave);
  $id("dmNew").addEventListener("click", () => {
    dmSetForm({ date: todayISO(), urgence: "Normale", statut: "Brouillon" }, null);
    clearDraft(draftKey("demande"));
    $id("dmFilename").value = `Demande_Materiel_${stampOf()}`;
    setStatus("Nouvelle demande", "info");
  });
  $id("dmOpenList").addEventListener("click", () => { openModal("modalDemandes"); dmRefreshList(); });
  let t = null;
  $id("dmListQ").addEventListener("input", () => { clearTimeout(t); t = setTimeout(dmRefreshList, 250); });
  $id("dmListStatut").addEventListener("change", dmRefreshList);
  $id("dmListBody").addEventListener("click", async ev => {
    const btn = ev.target.closest("button[data-act]");
    if (!btn) return;
    const id = btn.closest(".dm-item").dataset.id;
    try {
      if (btn.dataset.act === "open") {
        const r = await api(`/api/demandes-materiel/${id}`);
        dmSetForm(r.demande, r.id);
        closeAllModals();
        setStatus(`Demande n° ${r.id} chargée`, "success");
      } else {
        const ok = await confirmDialog("Supprimer la demande", "Supprimer définitivement cette demande de matériel ?");
        if (ok) {
          await api(`/api/demandes-materiel/${id}`, { method: "DELETE" });
          if (String(dmCurrentId) === String(id)) dmSetForm({ date: todayISO() }, null);
        }
        openModal("modalDemandes");
        dmRefreshList();
      }
    } catch (e) { setStatus(e.message, "error"); }
  });
  $id("dmXlsx").addEventListener("click", async () => {
    try {
      const resp = await fetch("/api/export-materiel-xlsx", {
        method: "POST", credentials: "same-origin", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ demande: getDemandePayload() }),
      });
      if (!resp.ok) { let m = `Erreur serveur (${resp.status})`; try { m = (await resp.json()).error || m; } catch (_) {} throw new Error(m); }
      const url = URL.createObjectURL(await resp.blob());
      const a = document.createElement("a");
      a.href = url; a.download = `${$id("dmFilename").value.trim() || "Liste_materiel"}_liste.xlsx`;
      document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url);
      setStatus("Liste de matériel exportée en Excel", "success");
    } catch (e) { setStatus(`Échec de l'export Excel : ${e.message}`, "error"); }
  });
}

/* ---- Planning / Gantt ---- */
const DAY_MS = 86400000;
const parseISO = s => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ""); return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) : null; };
const fmtFR = ms => { const d = new Date(ms); return `${String(d.getUTCDate()).padStart(2, "0")}/${String(d.getUTCMonth() + 1).padStart(2, "0")}/${d.getUTCFullYear()}`; };
const MONTHS_FR = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."];
function isoWeek(ms) {
  const d = new Date(ms); const day = (d.getUTCDay() + 6) % 7;      // lundi = 0
  const thursday = ms - day * DAY_MS + 3 * DAY_MS;
  const y = new Date(thursday).getUTCFullYear();
  const jan4 = Date.UTC(y, 0, 4);
  return Math.floor((thursday - (jan4 - ((new Date(jan4).getUTCDay() + 6) % 7) * DAY_MS)) / (7 * DAY_MS)) + 1;
}

// Même règle côté serveur (index.py, _gantt_layout) : ≤ 45 jours → colonnes "jour", sinon "semaine".
function ganttLayout(tasks) {
  const valid = tasks.filter(t => parseISO(t.debut) !== null && parseISO(t.fin) !== null && parseISO(t.fin) >= parseISO(t.debut));
  if (!valid.length) return null;
  const min = Math.min(...valid.map(t => parseISO(t.debut)));
  const max = Math.max(...valid.map(t => parseISO(t.fin)));
  const mode = (max - min) / DAY_MS + 1 <= 45 ? "day" : "week";
  const step = mode === "day" ? 1 : 7;
  let cursor = mode === "day" ? min : min - ((new Date(min).getUTCDay() + 6) % 7) * DAY_MS;
  const cols = [];
  while (cursor <= max && cols.length < 60) {
    cols.push({ start: cursor, end: cursor + step * DAY_MS - DAY_MS });
    cursor += step * DAY_MS;
  }
  const rows = tasks.map(t => {
    const a = parseISO(t.debut), b = parseISO(t.fin);
    if (a === null || b === null || b < a) return { task: t, from: -1, to: -1, done: 0 };
    const idx = cols.map((c, i) => (a <= c.end && b >= c.start) ? i : -1).filter(i => i >= 0);
    if (!idx.length) return { task: t, from: -1, to: -1, done: 0 };
    const pct = Math.max(0, Math.min(100, parseFloat(t.avancement) || 0));
    return { task: t, from: idx[0], to: idx[idx.length - 1], done: Math.round(idx.length * pct / 100) };
  });
  return { mode, cols, rows };
}

// Jalons à cocher par tâche : la cellule passe au vert dès que c'est validé.
const PL_CHECKS = [
  { k: "schema", label: "Schéma" }, { k: "materiel", label: "Matériel" }, { k: "realisation", label: "Réalisation" },
  { k: "controle", label: "Contrôle Qualité" }, { k: "livraison", label: "Livraison" },
];
function refreshPlChecks(tr) {
  let all = true;
  tr.querySelectorAll(".pl-ck").forEach(cb => { cb.parentElement.classList.toggle("ok", cb.checked); if (!cb.checked) all = false; });
  tr.classList.toggle("pl-all-ok", all);
}

function addPlRow(values = {}) {
  const tr = document.createElement("tr");
  tr.innerHTML = `
    <td><input type="text" class="pl-nom" placeholder="Nom de la tâche"></td>
    <td><input type="text" class="pl-resp" placeholder="Responsable"></td>
    <td><input type="date" class="pl-debut"></td>
    <td><input type="date" class="pl-fin"></td>
    <td><input type="number" class="pl-pct" min="0" max="100" step="5" value="0"></td>
    ${PL_CHECKS.map(c => `<td class="pl-chk"><input type="checkbox" class="pl-ck" data-k="${c.k}" title="${c.label}"></td>`).join("")}
    <td class="pl-actions"><button type="button" class="btn-icon pl-info" title="Détail de l'affaire et documents PDF">📎<span class="pl-doc-count"></span></button><button type="button" class="btn-icon pl-del" title="Supprimer la tâche">✕</button></td>`;
  tr.querySelector(".pl-nom").value = values.nom || "";
  tr.querySelector(".pl-resp").value = values.responsable || "";
  tr.querySelector(".pl-debut").value = values.debut || "";
  tr.querySelector(".pl-fin").value = values.fin || "";
  if (values.avancement !== undefined) tr.querySelector(".pl-pct").value = values.avancement;
  tr._extra = { notes: values.notes || "", docs: Array.isArray(values.docs) ? values.docs.map(d => ({ nom: d.nom, url: d.url })) : [] };
  updatePlDocCount(tr);
  tr.querySelector(".pl-info").addEventListener("click", () => openTacheModal(tr));
  PL_CHECKS.forEach(c => { tr.querySelector(`.pl-ck[data-k="${c.k}"]`).checked = !!values[c.k]; });
  tr.querySelectorAll(".pl-ck").forEach(cb => cb.addEventListener("change", () => refreshPlChecks(tr)));
  refreshPlChecks(tr);
  tr.querySelector(".pl-debut").addEventListener("change", () => {
    const f = tr.querySelector(".pl-fin"), d = tr.querySelector(".pl-debut");
    if (d.value && (!f.value || f.value < d.value)) f.value = d.value;   // fin jamais avant début
    renderGantt();
  });
  tr.querySelectorAll("input").forEach(i => i.addEventListener("input", renderGantt));
  tr.querySelector(".pl-del").addEventListener("click", () => { tr.remove(); renderGantt(); });
  $id("plBody").appendChild(tr);
  renderGantt();
  return tr;
}

function plTaskOf(tr) {
  return {
    nom: tr.querySelector(".pl-nom").value.trim(),
    responsable: tr.querySelector(".pl-resp").value.trim(),
    debut: tr.querySelector(".pl-debut").value,
    fin: tr.querySelector(".pl-fin").value,
    avancement: tr.querySelector(".pl-pct").value,
    ...Object.fromEntries(PL_CHECKS.map(c => [c.k, tr.querySelector(`.pl-ck[data-k="${c.k}"]`).checked])),
    notes: (tr._extra && tr._extra.notes) || "",
    docs: (tr._extra && tr._extra.docs) || [],
  };
}
// Lignes réellement utilisées (mêmes critères que le payload) : l'index sert aussi au clic sur le Gantt.
function plRows() { return [...$id("plBody").children].filter(tr => { const t = plTaskOf(tr); return t.nom || t.debut || t.fin; }); }
function getPlanningTasks() { return plRows().map(plTaskOf); }
function updatePlDocCount(tr) {
  const n = (tr._extra && tr._extra.docs.length) || 0;
  tr.querySelector(".pl-doc-count").textContent = n ? String(n) : "";
}

/* ---- Popup « détail de l'affaire » : infos + documents PDF liés ---- */
let tcRow = null, tcDocs = [];
const MAX_PDF_BYTES = 4.3 * 1024 * 1024;   // marge sous la limite Vercel (4,5 Mo)

function tcRenderDocs() {
  const box = $id("tcDocs");
  if (!tcDocs.length) { box.innerHTML = `<div class="tc-doc-empty">Aucun document lié.</div>`; return; }
  box.innerHTML = tcDocs.map((d, i) => `<div class="tc-doc">📄 <a href="${escHtml(d.url)}" target="_blank" rel="noopener noreferrer">${escHtml(d.nom || d.url)}</a><button type="button" class="btn-icon" data-rm="${i}" title="Retirer">✕</button></div>`).join("");
}
function tcRenderMeta() {
  const a = parseISO($id("tcDebut").value), b = parseISO($id("tcFin").value);
  $id("tcMeta").textContent = a !== null && b !== null && b >= a ? `Durée : ${(b - a) / DAY_MS + 1} jour(s) — du ${fmtFR(a)} au ${fmtFR(b)}` : "";
}
function tcSyncChecks() { $id("tcChecks").querySelectorAll(".tc-check").forEach(l => l.classList.toggle("ok", l.querySelector("input").checked)); }

function openTacheModal(tr) {
  tcRow = tr;
  const t = plTaskOf(tr);
  $id("tcTitle").textContent = `Détail de l'affaire${t.nom ? " — " + t.nom : ""}`;
  $id("tcNom").value = t.nom; $id("tcResp").value = t.responsable; $id("tcDebut").value = t.debut; $id("tcFin").value = t.fin;
  $id("tcPct").value = t.avancement; $id("tcNotes").value = t.notes;
  $id("tcChecks").innerHTML = PL_CHECKS.map(c => `<label class="tc-check"><input type="checkbox" data-k="${c.k}"${t[c.k] ? " checked" : ""}> ${c.label}</label>`).join("");
  tcSyncChecks(); tcDocs = t.docs.map(d => ({ ...d })); tcRenderDocs(); tcRenderMeta();
  $id("tcUploadMsg").textContent = ""; $id("tcLinkForm").classList.add("hidden");
  openModal("modalTache");
}

function wireTacheModal() {
  ["tcDebut", "tcFin"].forEach(id => $id(id).addEventListener("change", tcRenderMeta));
  $id("tcChecks").addEventListener("change", tcSyncChecks);
  $id("tcDocs").addEventListener("click", ev => {
    const b = ev.target.closest("[data-rm]"); if (!b) return;
    tcDocs.splice(parseInt(b.dataset.rm, 10), 1); tcRenderDocs();
  });
  $id("tcAddPdf").addEventListener("click", () => $id("tcPdfInput").click());
  $id("tcPdfInput").addEventListener("change", async ev => {
    const files = [...ev.target.files]; ev.target.value = "";
    for (const f of files) {
      if (f.size > MAX_PDF_BYTES) { $id("tcUploadMsg").textContent = `« ${f.name} » dépasse 4,3 Mo (limite d'envoi).`; continue; }
      $id("tcUploadMsg").textContent = `Envoi de ${f.name}…`;
      try {
        const fd = new FormData(); fd.append("fichier", f);
        const r = await api("/api/plannings/upload-pdf", { method: "POST", body: fd });
        tcDocs.push({ nom: r.nom, url: r.url }); tcRenderDocs();
        $id("tcUploadMsg").textContent = "";
      } catch (e) { $id("tcUploadMsg").textContent = `Échec : ${e.message}`; }
    }
  });
  $id("tcAddLink").addEventListener("click", () => $id("tcLinkForm").classList.toggle("hidden"));
  $id("tcLinkOk").addEventListener("click", () => {
    const url = $id("tcLinkUrl").value.trim(), nom = $id("tcLinkName").value.trim();
    if (!/^https?:\/\//i.test(url)) { $id("tcUploadMsg").textContent = "Le lien doit commencer par http:// ou https://"; return; }
    tcDocs.push({ nom: nom || url, url }); tcRenderDocs();
    $id("tcLinkName").value = ""; $id("tcLinkUrl").value = ""; $id("tcLinkForm").classList.add("hidden"); $id("tcUploadMsg").textContent = "";
  });
  $id("tcOk").addEventListener("click", () => {
    const tr = tcRow; if (!tr) return;
    tr.querySelector(".pl-nom").value = $id("tcNom").value; tr.querySelector(".pl-resp").value = $id("tcResp").value;
    tr.querySelector(".pl-debut").value = $id("tcDebut").value; tr.querySelector(".pl-fin").value = $id("tcFin").value;
    tr.querySelector(".pl-pct").value = $id("tcPct").value || 0;
    $id("tcChecks").querySelectorAll("input[data-k]").forEach(cb => { tr.querySelector(`.pl-ck[data-k="${cb.dataset.k}"]`).checked = cb.checked; });
    tr._extra = { notes: $id("tcNotes").value.trim(), docs: tcDocs.map(d => ({ ...d })) };
    refreshPlChecks(tr); updatePlDocCount(tr); renderGantt();
    tr.querySelector(".pl-nom").dispatchEvent(new Event("input", { bubbles: true }));   // déclenche le brouillon local
    closeAllModals();
    setStatus("Affaire mise à jour (pensez à enregistrer le planning)", "info");
  });
}

function renderGantt() {
  const host = $id("plGantt");
  if (!host) return;
  const tasks = getPlanningTasks();
  const L = ganttLayout(tasks);
  const esc = t => String(t).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  if (!L) {
    host.innerHTML = `<div class="gantt-empty">Saisissez au moins une tâche avec une date de début et de fin pour afficher le diagramme.</div>`;
    $id("plSummary").textContent = "";
    return;
  }
  const today = parseISO(todayISO());
  const months = [];
  L.cols.forEach(c => {
    const d = new Date(c.start); const label = `${MONTHS_FR[d.getUTCMonth()]} ${d.getUTCFullYear()}`;
    if (months.length && months[months.length - 1].label === label) months[months.length - 1].span++;
    else months.push({ label, span: 1 });
  });
  const colClass = c => {
    const we = L.mode === "day" ? [0, 6].includes(new Date(c.start).getUTCDay()) : false;
    return `${we ? "g-we " : ""}${today >= c.start && today <= c.end ? "g-today" : ""}`;
  };
  let html = `<table class="gantt-table"><thead>
    <tr><th rowspan="2" class="g-name">Tâche</th><th rowspan="2" class="g-resp">Resp.</th>${months.map(m => `<th colspan="${m.span}" class="g-month">${m.label}</th>`).join("")}</tr>
    <tr>${L.cols.map(c => `<th class="g-col ${colClass(c)}">${L.mode === "day" ? new Date(c.start).getUTCDate() : "S" + isoWeek(c.start)}</th>`).join("")}</tr></thead><tbody>`;
  L.rows.forEach((r, ri) => {
    html += `<tr><td class="g-name g-click" data-i="${ri}" title="Cliquer pour ouvrir le détail de l'affaire">${esc(r.task.nom || "—")}</td><td class="g-resp">${esc(r.task.responsable || "")}</td>`;
    L.cols.forEach((c, i) => {
      const on = r.from >= 0 && i >= r.from && i <= r.to;
      const cls = on ? (i - r.from < r.done ? "g-on g-done" : "g-on g-todo") : "";
      html += `<td class="${cls} ${colClass(c)}"></td>`;
    });
    html += `</tr>`;
  });
  host.innerHTML = html + `</tbody></table>`;
  host.querySelectorAll("td.g-click").forEach(td => td.addEventListener("click", () => { const tr = plRows()[+td.dataset.i]; if (tr) openTacheModal(tr); }));

  const valid = L.rows.filter(r => r.from >= 0);
  const avg = valid.length ? Math.round(valid.reduce((a, r) => a + Math.max(0, Math.min(100, parseFloat(r.task.avancement) || 0)), 0) / valid.length) : 0;
  const min = Math.min(...valid.map(r => parseISO(r.task.debut))), max = Math.max(...valid.map(r => parseISO(r.task.fin)));
  $id("plSummary").textContent = `${valid.length} tâche(s) · du ${fmtFR(min)} au ${fmtFR(max)} · avancement global ${avg} %`;
}

/* ---- Plannings : stockage ---- */
let plCurrentId = null;

function plSetForm(p, id) {
  plCurrentId = id || null;
  $id("plProjet").value = p.projet || ""; $id("plAffaire").value = p.affaire || "";
  $id("plClient").value = p.client || ""; $id("plResponsable").value = p.responsable || "";
  $id("plBody").innerHTML = "";
  (p.taches && p.taches.length ? p.taches : [{}]).forEach(t => addPlRow(t));
  renderGantt();
  $id("plSave").textContent = id ? "💾 Mettre à jour" : "💾 Enregistrer";
}

async function plSave() {
  try {
    if (plCurrentId) {
      try { await api(`/api/plannings/${plCurrentId}`); } catch (e) { if (/introuvable/i.test(e.message)) plCurrentId = null; }
    }
    const body = JSON.stringify({ planning: getPlanningPayload() });
    const saved = plCurrentId
      ? await api(`/api/plannings/${plCurrentId}`, { method: "PUT", body })
      : await api("/api/plannings", { method: "POST", body });
    plSetForm(saved.planning, saved.id);
    try { localStorage.setItem(draftKey("planning"), JSON.stringify({ id: saved.id, data: getPlanningPayload() })); } catch (_) {}
    setStatus(`Planning enregistré (n° ${saved.id}) — avancement ${saved.avancement} %`, "success");
  } catch (e) { setStatus(`Échec de l'enregistrement : ${e.message}`, "error"); }
}

async function plRefreshList() {
  const box = $id("plListBody");
  try {
    const rows = await api(`/api/plannings?${new URLSearchParams({ q: $id("plListQ").value.trim() })}`);
    if (!rows.length) { box.innerHTML = `<div class="dm-empty">Aucun planning enregistré.</div>`; return; }
    box.innerHTML = rows.map(r => `
      <div class="dm-item" data-id="${r.id}">
        <div class="t">${escHtml(r.projet || r.affaire || "Sans titre")}${r.client ? " — " + escHtml(r.client) : ""}</div>
        <div class="a"><button type="button" class="btn btn-ghost btn-sm" data-act="open">Ouvrir</button><button type="button" class="btn btn-danger-ghost btn-sm" data-act="del">Supprimer</button></div>
        <div class="s"><span class="dm-badge">${r.avancement} %</span> · ${r.nb_taches} tâche(s)${r.responsable ? " · " + escHtml(r.responsable) : ""} · maj ${escHtml(r.updated_at.slice(0, 16))}</div>
      </div>`).join("");
  } catch (e) { box.innerHTML = `<div class="dm-empty">${escHtml(e.message)}</div>`; }
}

function wirePlanningStorage() {
  $id("plSave").addEventListener("click", plSave);
  $id("plNew").addEventListener("click", () => {
    plSetForm({}, null);
    $id("plFilename").value = `Planning_${stampOf()}`;
    clearDraft(draftKey("planning"));
    setStatus("Nouveau planning", "info");
  });
  $id("plOpenList").addEventListener("click", () => { openModal("modalPlannings"); plRefreshList(); });
  let t = null;
  $id("plListQ").addEventListener("input", () => { clearTimeout(t); t = setTimeout(plRefreshList, 250); });
  $id("plListBody").addEventListener("click", async ev => {
    const btn = ev.target.closest("button[data-act]");
    if (!btn) return;
    const id = btn.closest(".dm-item").dataset.id;
    try {
      if (btn.dataset.act === "open") {
        const r = await api(`/api/plannings/${id}`);
        plSetForm(r.planning, r.id);
        closeAllModals();
        setStatus(`Planning n° ${r.id} chargé`, "success");
      } else {
        const ok = await confirmDialog("Supprimer le planning", "Supprimer définitivement ce planning ?");
        if (ok) {
          await api(`/api/plannings/${id}`, { method: "DELETE" });
          if (String(plCurrentId) === String(id)) plSetForm({}, null);
        }
        openModal("modalPlannings");
        plRefreshList();
      }
    } catch (e) { setStatus(e.message, "error"); }
  });
}

let plReady = false;
function initPlanning() {
  if (!plReady) {
    plReady = true;
    $id("plAddRow").addEventListener("click", () => addPlRow().querySelector(".pl-nom").focus());
    addPlRow();
    wirePlanningStorage();
    wireTacheModal();
    setupDraft(draftKey("planning"), ".tpl-planning_smati", getPlanningPayload, plSetForm, () => plCurrentId);
  }
  if (!$id("plFilename").value) $id("plFilename").value = `Planning_${stampOf()}`;
  renderGantt();
}
function getPlanningPayload() {
  return {
    projet: $id("plProjet").value.trim(), affaire: $id("plAffaire").value.trim(),
    client: $id("plClient").value.trim(), responsable: $id("plResponsable").value.trim(),
    taches: getPlanningTasks(),
  };
}

document.querySelectorAll(".template-tab").forEach(tab => {
  tab.addEventListener("click", () => {
    document.querySelectorAll(".template-tab").forEach(t => t.classList.remove("active"));
    tab.classList.add("active");
    state.template = tab.dataset.template;
    applyTemplateVisibility(state.template);
  });
});
applyTemplateVisibility(state.template);

let confirmResolver = null;
function confirmDialog(title, message) {
  document.getElementById("confirmTitle").textContent = title;
  document.getElementById("confirmMessage").textContent = message;
  openModal("modalConfirm");
  return new Promise(resolve => { confirmResolver = resolve; });
}
document.getElementById("btnConfirmOk").addEventListener("click", () => {
  closeAllModals();
  if (confirmResolver) { confirmResolver(true); confirmResolver = null; }
});
document.getElementById("modalConfirm").querySelector("[data-close]").addEventListener("click", () => {
  if (confirmResolver) { confirmResolver(false); confirmResolver = null; }
});
document.getElementById("modalBackdrop").addEventListener("click", () => {
  if (confirmResolver) { confirmResolver(false); confirmResolver = null; }
});

/* ===================================================================== */
/*  Carte (adresse client)                                               */
/* ===================================================================== */
/* Recherche d'adresse (loupe) */
document.getElementById("btnSearchAdresse").addEventListener("click", () => {
  const q = document.getElementById("fAdresse").value.trim();
  document.getElementById("addrQuery").value = q;
  document.getElementById("addrResults").innerHTML = "";
  document.getElementById("addrStatus").textContent = "";
  document.getElementById("addrGoogle").style.display = "none";
  openModal("modalAddress");
  setTimeout(() => document.getElementById("addrQuery").focus(), 50);
  if (q.length >= 3) document.getElementById("formAddressSearch").requestSubmit();
});
document.getElementById("formAddressSearch").addEventListener("submit", async (ev) => {
  ev.preventDefault();
  const q = document.getElementById("addrQuery").value.trim();
  const status = document.getElementById("addrStatus");
  const list = document.getElementById("addrResults");
  const go = document.getElementById("btnAddrGo");
  const google = document.getElementById("addrGoogle");
  google.href = "https://www.google.com/maps/search/?api=1&query=" + encodeURIComponent(q);
  google.style.display = "inline-block";
  list.innerHTML = "";
  status.textContent = "Recherche en cours…";
  go.disabled = true;
  try {
    const r = await api("/api/search-address?q=" + encodeURIComponent(q));
    if (!r.results.length) {
      status.textContent = "Aucune adresse trouvée. Précisez la recherche (numéro, rue, ville) ou essayez Google Maps ci-dessous.";
    } else {
      status.textContent = "Cliquez sur l'adresse à utiliser :";
      r.results.forEach((it) => {
        const div = document.createElement("div");
        div.className = "modal-list-item";
        const strong = document.createElement("strong");
        strong.textContent = it.adresse;
        const small = document.createElement("div");
        small.className = "hint";
        small.textContent = it.detail;
        div.append(strong, small);
        div.addEventListener("click", () => {
          const f = document.getElementById("fAdresse");
          f.value = it.adresse;
          f.dispatchEvent(new Event("input", { bubbles: true }));
          closeAllModals();
        });
        list.appendChild(div);
      });
    }
  } catch (e) {
    status.textContent = e.message || "Recherche impossible.";
  }
  go.disabled = false;
});

/* Adresse = position actuelle du smartphone (GPS) */
document.getElementById("btnLocateAdresse").addEventListener("click", () => {
  const btn = document.getElementById("btnLocateAdresse");
  if (!navigator.geolocation) {
    alert("La géolocalisation n'est pas disponible sur cet appareil.");
    return;
  }
  const label = btn.textContent;
  btn.disabled = true;
  btn.textContent = "⏳";
  const done = () => { btn.disabled = false; btn.textContent = label; };
  navigator.geolocation.getCurrentPosition(async (pos) => {
    try {
      const { latitude, longitude } = pos.coords;
      const r = await api(`/api/reverse-geocode?lat=${latitude}&lon=${longitude}`);
      document.getElementById("fAdresse").value = r.adresse;
      document.getElementById("fAdresse").dispatchEvent(new Event("input", { bubbles: true }));
    } catch (e) {
      alert(e.message || "Impossible de déterminer l'adresse.");
    } finally {
      done();
    }
  }, (err) => {
    done();
    alert(err.code === 1
      ? "Autorisation de localisation refusée. Autorise la position pour ce site dans les réglages du navigateur."
      : "Position introuvable. Vérifie que le GPS est activé et réessaie.");
  }, { enableHighAccuracy: true, timeout: 15000, maximumAge: 0 });
});

document.getElementById("btnMapAdresse").addEventListener("click", () => {
  const adresse = document.getElementById("fAdresse").value.trim();
  if (!adresse) {
    alert("Renseigne d'abord l'adresse du client avant de l'afficher sur la carte.");
    return;
  }
  // Inclure le nom du client aide Google Maps à mieux situer une adresse
  // partielle (ex: sans ville) quand ce champ est rempli.
  const client = document.getElementById("fClient").value.trim();
  const query = encodeURIComponent(client ? `${adresse} (${client})` : adresse);

  document.getElementById("mapModalTitle").textContent = `Adresse — ${adresse}`;
  document.getElementById("mapIframe").src = `https://www.google.com/maps?q=${query}&output=embed`;
  document.getElementById("mapOpenExternal").href = `https://www.google.com/maps/search/?api=1&query=${query}`;
  openModal("modalMap");
});
document.getElementById("modalMap").querySelector("[data-close]").addEventListener("click", () => {
  document.getElementById("mapIframe").src = ""; // stoppe le chargement de la carte une fois fermée
});
document.getElementById("modalBackdrop").addEventListener("click", () => {
  const frame = document.getElementById("mapIframe");
  if (frame.src) frame.src = "";
});

/* ===================================================================== */
/*  Mes rapports (historique des rapports Word générés)                  */
/* ===================================================================== */
function formatFileSize(bytes) {
  if (!bytes) return "";
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} Ko`;
  return `${(bytes / 1024 / 1024).toFixed(1)} Mo`;
}
function formatRapportDate(iso) {
  if (!iso) return "";
  const d = new Date(iso.replace(" ", "T") + (iso.includes("Z") ? "" : "Z"));
  if (isNaN(d.getTime())) return iso;
  return d.toLocaleDateString("fr-FR", { day: "2-digit", month: "2-digit", year: "numeric" })
    + " à " + d.toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" });
}

async function renderRapportsStorage() {
  const box = document.getElementById("rapportsStorage");
  if (!box) return;
  try {
    const s = await api("/api/rapports/stats");
    const used = formatStorage(s.total_bytes);
    let html = `<span>💾 <b>${used}</b> utilisés par ${s.count} rapport${s.count > 1 ? "s" : ""}</span>`;
    if (s.quota_bytes) {
      const pct = Math.min(100, Math.round(100 * s.total_bytes / s.quota_bytes));
      html += `<span class="storage-bar"><i style="width:${pct}%" class="${pct >= 90 ? "crit" : pct >= 70 ? "warn" : ""}"></i></span><span>${pct} % de ${formatStorage(s.quota_bytes)}</span>`;
    }
    box.innerHTML = html;
  } catch (_) { box.textContent = ""; }
}
function formatStorage(bytes) {
  if (!bytes) return "0 Ko";
  if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} Ko`;
  if (bytes < 1024 ** 3) return `${(bytes / 1024 / 1024).toFixed(1).replace(".", ",")} Mo`;
  return `${(bytes / 1024 ** 3).toFixed(2).replace(".", ",")} Go`;
}

/* ---- Liste des rapports : colonnes triables + fenêtre de dates ---- */
const rf = { all: [], sortKey: "date", sortDir: "desc", mode: "month", anchor: new Date(), q: "" };

function rapportDate(r) {      // date du rapport (saisie JJ/MM/AAAA ou AAAA-MM-JJ), sinon date de génération
  const s = (r.date_rapport || "").trim();
  let m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  const c = new Date((r.created_at || "").replace(" ", "T") + ((r.created_at || "").includes("Z") ? "" : "Z"));
  return isNaN(c) ? null : new Date(c.getFullYear(), c.getMonth(), c.getDate());
}
function rfWindow() {          // [début, fin[ de la fenêtre courante
  const a = new Date(rf.anchor.getFullYear(), rf.anchor.getMonth(), rf.anchor.getDate());
  if (rf.mode === "day") return [a, new Date(a.getFullYear(), a.getMonth(), a.getDate() + 1)];
  if (rf.mode === "week") {
    const s = new Date(a.getFullYear(), a.getMonth(), a.getDate() - ((a.getDay() + 6) % 7));
    return [s, new Date(s.getFullYear(), s.getMonth(), s.getDate() + 7)];
  }
  if (rf.mode === "month") return [new Date(a.getFullYear(), a.getMonth(), 1), new Date(a.getFullYear(), a.getMonth() + 1, 1)];
  if (rf.mode === "year") return [new Date(a.getFullYear(), 0, 1), new Date(a.getFullYear() + 1, 0, 1)];
  return null;
}
function rfLabelText() {
  const w = rfWindow();
  if (!w) return "Toutes les périodes";
  const f = (d, o) => d.toLocaleDateString("fr-FR", o);
  if (rf.mode === "day") return f(w[0], { weekday: "long", day: "numeric", month: "long", year: "numeric" });
  if (rf.mode === "week") {
    const end = new Date(w[1].getFullYear(), w[1].getMonth(), w[1].getDate() - 1);
    return `Semaine du ${f(w[0], { day: "numeric", month: "short" })} au ${f(end, { day: "numeric", month: "short", year: "numeric" })}`;
  }
  if (rf.mode === "month") { const t = f(w[0], { month: "long", year: "numeric" }); return t.charAt(0).toUpperCase() + t.slice(1); }
  return String(w[0].getFullYear());
}
function rfShift(dir) {
  const a = rf.anchor;
  if (rf.mode === "day") rf.anchor = new Date(a.getFullYear(), a.getMonth(), a.getDate() + dir);
  else if (rf.mode === "week") rf.anchor = new Date(a.getFullYear(), a.getMonth(), a.getDate() + 7 * dir);
  else if (rf.mode === "month") rf.anchor = new Date(a.getFullYear(), a.getMonth() + dir, 1);
  else if (rf.mode === "year") rf.anchor = new Date(a.getFullYear() + dir, 0, 1);
}

function rapportsApplyView() {
  const list = document.getElementById("rapportsList");
  const w = rfWindow();
  const q = rf.q.trim().toLowerCase();
  let rows = rf.all.filter(r => {
    if (w) { const d = rapportDate(r); if (!d || d < w[0] || d >= w[1]) return false; }
    if (q && ![r.nom, r.client, r.technicien, r.date_rapport].some(v => (v || "").toLowerCase().includes(q))) return false;
    return true;
  });
  const val = r => rf.sortKey === "date" ? (rapportDate(r) || new Date(0)).getTime() : (r[rf.sortKey] || "").toLowerCase();
  rows.sort((a, b) => { const x = val(a), y = val(b); const c = x < y ? -1 : x > y ? 1 : (b.id - a.id) * -1; return rf.sortDir === "asc" ? c : -c; });
  document.getElementById("rfLabel").textContent = rfLabelText();
  document.getElementById("rfPrev").disabled = document.getElementById("rfNext").disabled = !w;
  document.getElementById("rfToday").disabled = !w;
  document.querySelectorAll(".rapports-table th[data-sort]").forEach(th => {
    th.querySelector(".sort-ind").textContent = th.dataset.sort === rf.sortKey ? (rf.sortDir === "asc" ? "▲" : "▼") : "";
  });
  document.getElementById("rapportsCount").textContent = `${rows.length} rapport(s) affiché(s) sur ${rf.all.length}`;
  list.innerHTML = "";
  if (!rows.length) {
    list.innerHTML = `<tr><td colspan="5" class="modal-empty">${rf.all.length ? "Aucun rapport pour cette période / cette recherche." : "Aucun rapport enregistré pour l’instant — ils apparaîtront ici après chaque génération (Word, PDF ou envoi par email)."}</td></tr>`;
    return;
  }
  rows.forEach(r => {
    const d = rapportDate(r);
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td class="rt-nom"><div class="rapport-nom">${escHtml(r.nom)}</div><div class="rapport-meta">${escHtml([formatFileSize(r.taille_octets), formatRapportDate(r.created_at)].filter(Boolean).join(" · "))}</div></td>
      <td>${escHtml(r.technicien) || "<span class='rt-none'>—</span>"}</td>
      <td class="rt-date">${d ? d.toLocaleDateString("fr-FR") : escHtml(r.date_rapport)}</td>
      <td>${escHtml(r.client) || "<span class='rt-none'>—</span>"}</td>
      <td class="rapport-actions">
        <a class="btn btn-ghost btn-sm" href="${escHtml(r.url)}" download="${escHtml(r.nom)}" target="_blank" rel="noopener" title="Télécharger">⤓</a>
        <button type="button" class="btn btn-danger-ghost btn-sm" title="Supprimer">🗑</button>
      </td>`;
    tr.querySelector("button").addEventListener("click", async () => {
      const ok = await confirmDialog("Supprimer ce rapport ?", `« ${r.nom} » sera définitivement supprimé pour tout le monde.`);
      if (!ok) return;
      await api(`/api/rapports/${r.id}`, { method: "DELETE" });
      renderRapportsList();
    });
    list.appendChild(tr);
  });
}

async function renderRapportsList() {
  renderRapportsStorage();
  const list = document.getElementById("rapportsList");
  list.innerHTML = '<tr><td colspan="5" class="modal-empty">Chargement…</td></tr>';
  try {
    rf.all = await api("/api/rapports");
    // Anciens rapports : le serveur retrouve le technicien par lots, on relit tant qu'il en reste.
    for (let i = 0; i < 6 && rf.all.some(r => r.technicien == null); i++) {
      rapportsApplyView();
      rf.all = await api("/api/rapports");
    }
  } catch (err) {
    list.innerHTML = `<tr><td colspan="5" class="modal-empty">Impossible de charger la liste : ${escHtml(err.message)}</td></tr>`;
    return;
  }
  rapportsApplyView();
}

document.querySelectorAll(".rapports-table th[data-sort]").forEach(th => th.addEventListener("click", () => {
  const k = th.dataset.sort;
  if (rf.sortKey === k) rf.sortDir = rf.sortDir === "asc" ? "desc" : "asc";
  else { rf.sortKey = k; rf.sortDir = k === "date" ? "desc" : "asc"; }
  rapportsApplyView();
}));
document.getElementById("rfSearch").addEventListener("input", e => { rf.q = e.target.value; rapportsApplyView(); });
document.getElementById("rfMode").addEventListener("change", e => { rf.mode = e.target.value; rapportsApplyView(); });
document.getElementById("rfPrev").addEventListener("click", () => { rfShift(-1); rapportsApplyView(); });
document.getElementById("rfNext").addEventListener("click", () => { rfShift(1); rapportsApplyView(); });
document.getElementById("rfToday").addEventListener("click", () => { rf.anchor = new Date(); rapportsApplyView(); });

document.getElementById("btnMesRapports").addEventListener("click", () => {
  rf.anchor = new Date();
  openModal("modalRapports");
  renderRapportsList();
});

renderGallery();


/* ===================================================================== */
/*  Version du logiciel (public/version.json) + copyright                */
/* ===================================================================== */
(async function showAppVersion() {
  try {
    const r = await fetch("version.json", { cache: "no-store" });
    if (!r.ok) return;
    const v = await r.json();
    const d = v.date ? new Date(v.date + "T12:00:00") : null;
    const dateTxt = d && !isNaN(d) ? d.toLocaleDateString("fr-FR", { day: "2-digit", month: "long", year: "numeric" }) : (v.date || "");
    document.querySelectorAll(".app-version").forEach(el => {
      el.querySelector(".av-version").textContent = `Version ${v.version}`;
      el.querySelector(".av-date").textContent = dateTxt ? `mise à jour du ${dateTxt}` : "";
      if (!dateTxt) el.querySelectorAll(".av-sep").forEach((s, i) => { if (i === 0) s.textContent = ""; });
      if (d && !isNaN(d)) el.querySelector(".av-year").textContent = d.getFullYear();
    });
  } catch (_) { /* hors ligne : on garde l'affichage par défaut */ }
})();


/* ===================================================================== */
/*  Mes brouillons : liste des rapports commencés mais non générés        */
/* ===================================================================== */
const fmtKo = n => n >= 1048576 ? (n / 1048576).toFixed(1) + " Mo" : Math.max(1, Math.round(n / 1024)) + " Ko";

async function switchToDraft(id) {
  await draftTick();                       // enregistre d'abord le rapport en cours
  const r = await api(`/api/drafts/${id}`);
  if (!r.draft) throw new Error("Brouillon vide.");
  resetReportForm();
  applyDraft(r.draft);
  draftId = id;
  draftLastJson = JSON.stringify(serializeDraft());
  draftSetIndicator(`📝 Brouillon ouvert (enregistré le ${formatRapportDate(r.updated_at)})`, "ok");
}

async function renderDraftsModal() {
  const box = document.getElementById("draftsList");
  const info = document.getElementById("draftsInfo");
  box.textContent = "Chargement…";
  let r;
  try { r = await api("/api/drafts"); } catch (e) { box.textContent = e.message; return; }
  setDraftCount(r.pending);
  info.textContent = `${r.pending} rapport(s) non généré(s) sur ${r.max} autorisés. Un e-mail de rappel est envoyé au-delà de ${r.alert_threshold}.`
    + ` Les brouillons inactifs depuis 90 jours sont supprimés.`;
  box.innerHTML = "";
  if (!r.items.length) { box.textContent = "Aucun brouillon. Les rapports que vous commencez sont enregistrés automatiquement ici."; return; }
  r.items.forEach((it) => {
    const row = document.createElement("div");
    row.className = "draft-row" + (it.id === draftId ? " current" : "") + (it.genere ? " done" : "");
    const txt = document.createElement("div");
    txt.className = "draft-row-txt";
    const t = document.createElement("strong"); t.textContent = it.titre;
    const m = document.createElement("div"); m.className = "hint";
    m.textContent = `${formatRapportDate(it.updated_at)} · ${fmtKo(it.taille)}`
      + (it.id === draftId ? " · en cours d'édition" : "") + (it.genere ? " · ✅ généré" : "");
    txt.append(t, m);
    const acts = document.createElement("div"); acts.className = "draft-row-acts";
    const mk = (label, fn, cls = "btn-ghost") => {
      const b = document.createElement("button"); b.type = "button"; b.className = `btn ${cls} btn-sm`; b.textContent = label;
      b.addEventListener("click", async () => { b.disabled = true; try { await fn(); } catch (e) { setStatus(e.message, "error"); } b.disabled = false; });
      return b;
    };
    acts.append(
      mk("Ouvrir", async () => { await switchToDraft(it.id); closeAllModals(); setStatus("Brouillon ouvert.", "success"); }, "btn-primary"),
      mk("Dupliquer", async () => { await draftTick(); const d = await api(`/api/drafts/${it.id}/duplicate`, { method: "POST" }); if (d.alert_sent) setStatus("Plus de 5 rapports non générés : un e-mail de rappel vous a été envoyé.", "info"); await renderDraftsModal(); }),
      mk("Supprimer", async () => {
        if (!(await confirmDialog("Supprimer ce brouillon ?", `« ${it.titre} » sera définitivement supprimé.`))) return;
        if (it.id === draftId) { await discardDraft(); resetReportForm(); } else { await api(`/api/drafts/${it.id}`, { method: "DELETE" }); }
        await renderDraftsModal();
      }, "btn-danger-ghost"),
    );
    row.append(txt, acts);
    box.appendChild(row);
  });
}

document.getElementById("btnDrafts").addEventListener("click", async () => {
  await draftTick();
  openModal("modalDrafts");
  renderDraftsModal();
});
document.getElementById("btnNewDraft").addEventListener("click", async () => {
  await draftTick();
  resetReportForm();
  draftId = null; draftLastJson = "";
  draftSetIndicator("", "");
  closeAllModals();
  setStatus("Nouveau rapport vierge. Le précédent reste dans « Mes brouillons ».", "success");
});


document.getElementById("emailFormat").addEventListener("change", (e) => {
  document.getElementById("emailFormatHint").textContent = e.target.value === "pdf"
    ? "Version optimisée pour l'export : mise en page simplifiée, ce n'est pas la version finale. Pour le document de référence, envoyez le Word."
    : "Le Word est identique à « Générer le rapport », généré automatiquement puis joint à l'e-mail.";
});


/* ===================================================================== */
/*  Accès rapides aux bibliothèques (barre du haut)                       */
/* ===================================================================== */
document.getElementById("btnLibClients").addEventListener("click", () => document.getElementById("btnClientLibrary").click());

async function renderLogosModal() {
  const grid = document.getElementById("logosGrid");
  try { await loadLogos(); } catch (e) { grid.textContent = e.message; return; }
  grid.innerHTML = "";
  if (!state.logos.length) { grid.textContent = "Aucun logo pour l'instant. Ajoutez-en un avec le formulaire ci-dessus."; return; }
  state.logos.forEach((l) => {
    const card = document.createElement("div");
    card.className = "logo-card";
    const img = document.createElement("img"); img.src = l.url; img.alt = l.nom; img.loading = "lazy";
    const name = document.createElement("div"); name.className = "logo-name"; name.textContent = l.nom;
    const acts = document.createElement("div"); acts.className = "logo-acts";
    const mk = (label, fn, cls = "btn-ghost") => {
      const b = document.createElement("button"); b.type = "button"; b.className = `btn ${cls} btn-sm`; b.textContent = label;
      b.addEventListener("click", async () => { b.disabled = true; try { await fn(); } catch (e) { alert(e.message); } b.disabled = false; });
      return b;
    };
    acts.append(
      mk("Utiliser", async () => { await setLogoClientFromLibrary(l); closeAllModals(); setStatus(`Logo « ${l.nom} » appliqué au rapport.`, "success"); }, "btn-primary"),
      mk("Renommer", async () => {
        const nom = prompt("Nouveau nom du logo :", l.nom);
        if (!nom || !nom.trim() || nom.trim() === l.nom) return;
        await api(`/api/logos/${l.id}`, { method: "PATCH", body: JSON.stringify({ nom: nom.trim() }) });
        await renderLogosModal();
      }),
      mk("Supprimer", async () => {
        if (!(await confirmDialog("Supprimer ce logo ?", `« ${l.nom} » sera retiré de la bibliothèque pour tout le monde.`))) return;
        await api(`/api/logos/${l.id}`, { method: "DELETE" });
        await renderLogosModal();
      }, "btn-danger-ghost"),
    );
    card.append(img, name, acts);
    grid.appendChild(card);
  });
}
document.getElementById("btnLibLogos").addEventListener("click", () => {
  document.getElementById("lgStatus").textContent = "";
  openModal("modalLogos");
  renderLogosModal();
});
document.getElementById("lgFile").addEventListener("change", (e) => {
  const f = e.target.files[0];
  document.getElementById("lgFileLabel").firstChild.textContent = f ? f.name.slice(0, 28) + " " : "Choisir l'image… ";
  const nom = document.getElementById("lgNom");
  if (f && !nom.value.trim()) nom.value = f.name.replace(/\.[^.]+$/, "");
});
document.getElementById("formLogoAdd").addEventListener("submit", async (ev) => {
  ev.preventDefault();
  const status = document.getElementById("lgStatus");
  const file = document.getElementById("lgFile").files[0];
  if (!file) { status.textContent = "Choisissez d'abord une image."; return; }
  status.textContent = "Envoi…";
  try {
    const small = await compressImageFile(file, { maxDim: 800, quality: 0.85 });
    const fd = new FormData();
    fd.append("nom", document.getElementById("lgNom").value.trim());
    fd.append("fichier", small, file.name);
    await api("/api/logos", { method: "POST", body: fd });
    ev.target.reset();
    document.getElementById("lgFileLabel").firstChild.textContent = "Choisir l'image… ";
    status.textContent = "Logo ajouté.";
    await renderLogosModal();
  } catch (e) { status.textContent = e.message || "Échec de l'ajout."; }
});
