(function () {
  const SB_URL = "https://" + "rsblrpruzwddwluabbgy" + ".supabase.co";
  const SB_KEY = "sb_publishable_BRktN6TAK_Igz1_cjuzTSg_mlJj8SZ6";
  let sb = null;

  async function initAdmin() {
    if (!window.supabase) return;
    sb = window.supabase.createClient(SB_URL, SB_KEY);

    // 1. Charger les plugins depuis Supabase s'il y en a
    const { data: rows } = await sb.from("plugins").select("*").order("created_at", { ascending: false });
    if (rows && rows.length > 0 && typeof PLUGINS_DATA !== "undefined") {
      PLUGINS_DATA.length = 0;
      rows.forEach((r) => {
        PLUGINS_DATA.push({
          id: r.id,
          name: r.name,
          category: r.category,
          version: r.version || "v1.0",
          pricing: r.badge || "Gratuit",
          isPro: (r.badge || "").toLowerCase() === "pro",
          priceFcfa: r.price_fcfa || 0,
          shortDescription: r.description || "",
          fullDescription: r.description || "",
          tagline: r.category,
          features: Array.isArray(r.features) ? r.features : [],
          requirements: { os: "Windows / macOS", host: "Office / Logiciel hôte" },
          compatibility: "Windows / macOS",
          updatedAt: "2026",
          fileSize: "1,2 Mo",
          downloads: "Nouveau",
          image: "assets/chronoflow.jpg",
          downloadUrl: r.download_url || "",
          downloadFilename: r.download_filename || ""
        });
      });
      if (document.getElementById("reset-filters-btn")) {
        document.getElementById("reset-filters-btn").click();
      }
    }

    // 2. Vérifier si l'administrateur est déjà connecté
    const { data: { session } } = await sb.auth.getSession();
    if (session) showAdminBar(session.user.email);

    // 3. Déclencheurs secrets : ?admin=1, Ctrl+Shift+A, ou 5 clics sur le logo
    if (new URLSearchParams(window.location.search).get("admin") === "1") openAuthOrPanel();
    document.addEventListener("keydown", (e) => {
      if (e.ctrlKey && e.shiftKey && e.key.toUpperCase() === "A") {
        e.preventDefault();
        openAuthOrPanel();
      }
    });
    let clicks = 0;
    const brand = document.querySelector(".brand");
    if (brand) {
      brand.addEventListener("click", () => {
        clicks++;
        setTimeout(() => { clicks = 0; }, 1500);
        if (clicks >= 5) { clicks = 0; openAuthOrPanel(); }
      });
    }
  }

  async function openAuthOrPanel() {
    const { data: { session } } = await sb.auth.getSession();
    if (session) return openDashboard();

    const overlay = createBox(`
      <h3 style="margin:0 0 12px">Connexion Administrateur</h3>
      <input id="adm-email" type="email" placeholder="E-mail admin" style="width:100%;padding:10px;margin-bottom:8px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff">
      <input id="adm-pass" type="password" placeholder="Mot de passe" style="width:100%;padding:10px;margin-bottom:12px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff">
      <p id="adm-err" style="color:#f87171;font-size:13px;margin:0 0 8px"></p>
      <div style="display:flex;gap:8px;justify-content:flex-end">
        <button id="adm-cancel" type="button" style="padding:8px 14px;border-radius:6px;background:#334155;color:#fff;border:0;cursor:pointer">Fermer</button>
        <button id="adm-login" type="button" style="padding:8px 14px;border-radius:6px;background:#3b82f6;color:#fff;border:0;cursor:pointer">Se connecter</button>
      </div>
    `);
    overlay.querySelector("#adm-cancel").onclick = () => overlay.remove();
    overlay.querySelector("#adm-login").onclick = async () => {
      const email = overlay.querySelector("#adm-email").value.trim();
      const password = overlay.querySelector("#adm-pass").value;
      const { data, error } = await sb.auth.signInWithPassword({ email, password });
      if (error) {
        overlay.querySelector("#adm-err").textContent = "Identifiants incorrects.";
      } else {
        overlay.remove();
        showAdminBar(data.user.email);
        openDashboard();
      }
    };
  }

  function showAdminBar(email) {
    if (document.getElementById("modula-admin-bar")) return;
    const bar = document.createElement("div");
    bar.id = "modula-admin-bar";
    bar.style.cssText = "position:fixed;bottom:14px;left:14px;z-index:9999;background:#1e293b;color:#fff;padding:10px 14px;border-radius:10px;border:1px solid #3b82f6;display:flex;gap:10px;align-items:center;font-size:13px;box-shadow:0 8px 24px rgba(0,0,0,.4)";
    bar.innerHTML = `<span>Admin : <b>${email}</b></span>
      <button id="bar-open" style="background:#3b82f6;color:#fff;border:0;padding:5px 10px;border-radius:6px;cursor:pointer">Gérer</button>
      <button id="bar-out" style="background:#ef4444;color:#fff;border:0;padding:5px 10px;border-radius:6px;cursor:pointer">Quitter</button>`;
    document.body.appendChild(bar);
    bar.querySelector("#bar-open").onclick = openDashboard;
    bar.querySelector("#bar-out").onclick = async () => { await sb.auth.signOut(); location.reload(); };
  }

  function openDashboard() {
    const overlay = createBox(`
      <h3 style="margin:0 0 12px">Panneau Administrateur Modula</h3>
      <input id="p-id" placeholder="ID unique (ex: modula-ppt-anim)" style="width:100%;padding:8px;margin-bottom:6px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff">
      <input id="p-name" placeholder="Nom du plugin" style="width:100%;padding:8px;margin-bottom:6px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff">
      <input id="p-cat" placeholder="Catégorie (ex: Génie Civil / BTP)" style="width:100%;padding:8px;margin-bottom:6px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff">
      <div style="display:flex;gap:6px;margin-bottom:6px">
        <select id="p-badge" style="padding:8px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff">
          <option value="Gratuit">Gratuit</option>
          <option value="Pro">Pro (Payant)</option>
        </select>
        <input id="p-price" type="number" placeholder="Prix FCFA (0 si gratuit)" style="flex:1;padding:8px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff">
      </div>
      <input id="p-url" placeholder="Lien fichier (ex: resources/downloads/Modula-Metre-BTP.xlam)" style="width:100%;padding:8px;margin-bottom:6px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff">
      <textarea id="p-desc" rows="3" placeholder="Description du plugin" style="width:100%;padding:8px;margin-bottom:10px;border-radius:6px;border:1px solid #334155;background:#0f172a;color:#fff"></textarea>
      <div style="display:flex;flex-wrap:wrap;gap:8px;justify-content:space-between">
        <button id="p-sync" type="button" style="padding:8px 12px;border-radius:6px;background:#8b5cf6;color:#fff;border:0;cursor:pointer">Importer plugins.js</button>
        <div style="display:flex;gap:8px">
          <button id="p-close" type="button" style="padding:8px 12px;border-radius:6px;background:#334155;color:#fff;border:0;cursor:pointer">Fermer</button>
          <button id="p-save" type="button" style="padding:8px 14px;border-radius:6px;background:#10b981;color:#fff;border:0;cursor:pointer">Enregistrer</button>
        </div>
      </div>
    `);
    overlay.querySelector("#p-close").onclick = () => overlay.remove();
    overlay.querySelector("#p-save").onclick = async () => {
      const payload = {
        id: overlay.querySelector("#p-id").value.trim(),
        name: overlay.querySelector("#p-name").value.trim(),
        category: overlay.querySelector("#p-cat").value.trim() || "Général",
        badge: overlay.querySelector("#p-badge").value,
        price_fcfa: parseInt(overlay.querySelector("#p-price").value || "0", 10),
        download_url: overlay.querySelector("#p-url").value.trim(),
        download_filename: overlay.querySelector("#p-url").value.trim().split("/").pop(),
        description: overlay.querySelector("#p-desc").value.trim()
      };
      if (!payload.id || !payload.name) return alert("ID et Nom obligatoires.");
      const { error } = await sb.from("plugins").upsert(payload);
      if (error) alert("Erreur : " + error.message);
      else { alert("Plugin enregistré dans Supabase !"); location.reload(); }
    };
    overlay.querySelector("#p-sync").onclick = async () => {
      if (typeof PLUGINS_DATA === "undefined") return;
      for (const p of PLUGINS_DATA) {
        await sb.from("plugins").upsert({
          id: p.id, name: p.name, category: p.category, version: p.version,
          badge: p.isPro ? "Pro" : "Gratuit", description: p.shortDescription,
          features: p.features || [], download_url: p.downloadUrl || "",
          download_filename: p.downloadFilename || ""
        });
      }
      alert("Catalogue importé dans Supabase !");
      location.reload();
    };
  }

  function createBox(html) {
    const bg = document.createElement("div");
    bg.style.cssText = "position:fixed;inset:0;background:rgba(0,0,0,.75);z-index:10000;display:flex;align-items:center;justify-content:center;padding:16px";
    bg.innerHTML = `<div style="background:#1e293b;color:#f8fafc;padding:20px;border-radius:12px;width:100%;max-width:440px;border:1px solid #334155">${html}</div>`;
    document.body.appendChild(bg);
    return bg;
  }

  window.addEventListener("DOMContentLoaded", initAdmin);
})();
