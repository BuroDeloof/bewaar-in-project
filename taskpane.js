// Buro Deloof - Bewaar in project (Outlook-invoegtoepassing)
// Bewaart de geopende mail (.eml) + bijlagen in de map van een project, opdracht of interventie.
const CFG = {
  clientId: "b7206ac2-471b-4db1-9c44-f1c000abcd57",
  tenant: "2a3eb282-537e-45df-a20c-3798842f03d3",
  site: "burodeloof.sharepoint.com,cf9e0d48-7e35-4dfc-9af9-977e05593052,a80baec6-3d7d-4b65-8a9c-4263d1c76276",
  lijst: {
    klanten: "1be19662-e1b1-453a-ae06-9ea8e8ebefcb",
    register: "aab98de9-aca4-4f9e-a72e-1471457f2a99",
    opdrachten: "4fd59779-5048-4f70-9b03-4e51cc4861ae",
    werfplanning: "368cff97-9d0f-42c8-b852-89107c88478e",
    documenten: "3fefcfdf-5cbf-4876-8349-73f256107514"
  },
  bibliotheekUrl: "https://burodeloof.sharepoint.com/sites/BuroDeloof/Gedeelde documenten/",
  scopes: ["User.Read", "Mail.ReadWrite", "Sites.ReadWrite.All"],
  actieCategorieen: ["Doen", "Delegeren", "Wachten op"],
  okCategorie: "In projectmap"
};
const G = "https://graph.microsoft.com/v1.0";
const $ = id => document.getElementById(id);
let pca, data = { klanten: [], projecten: [], opdrachten: [], interventies: [] }, driveId;

// ---------- aanmelden ----------
let tokenBezig = null;
async function token() {
  // één aanvraag tegelijk: gelijktijdige oproepen wachten op dezelfde aanmelding
  if (!tokenBezig) tokenBezig = haalToken().finally(() => { tokenBezig = null; });
  return tokenBezig;
}
async function haalToken() {
  const req = { scopes: CFG.scopes };
  try {
    const acc = pca.getActiveAccount() || pca.getAllAccounts()[0];
    return (await pca.acquireTokenSilent({ ...req, account: acc })).accessToken;
  } catch (e) {
    const r = await pca.acquireTokenPopup(req);
    pca.setActiveAccount(r.account);
    return r.accessToken;
  }
}
async function graph(url, opt = {}) {
  const t = await token();
  const r = await fetch(url.startsWith("http") ? url : G + url, {
    ...opt, headers: { Authorization: "Bearer " + t, ...(opt.headers || {}) }
  });
  if (!r.ok) throw new Error(`${r.status} ${(await r.text()).slice(0, 300)}`);
  return r;
}
async function alleItems(lijst, velden) {
  let url = `/sites/${CFG.site}/lists/${lijst}/items?$expand=fields($select=${velden})&$top=999`, uit = [];
  while (url) { const j = await (await graph(url)).json(); uit = uit.concat(j.value.map(i => i.fields)); url = j["@odata.nextLink"]; }
  return uit;
}

// ---------- hulpfuncties ----------
const schoon = s => (s || "").replace(/["*:<>?/\\|#%~&]/g, "_").replace(/\s+/g, " ").trim().replace(/\.+$/, "");
const urlNaarPad = u => { if (!u) return ""; const d = decodeURIComponent(typeof u === "string" ? u : u.Url || ""); const i = d.indexOf("/Gedeelde documenten/"); return i < 0 ? "" : d.slice(i + "/Gedeelde documenten/".length); };
const optie = (sel, waarde, tekst) => { const o = document.createElement("option"); o.value = waarde; o.textContent = tekst; sel.appendChild(o); };
const datum = d => d ? new Date(d).toLocaleDateString("nl-BE", { day: "2-digit", month: "2-digit", year: "numeric" }) : "";
function status(html, cls) { $("status").className = cls || ""; $("status").innerHTML = html; }

// ---------- lijsten vullen ----------
function vulKlanten() {
  const sel = $("klant"); sel.innerHTML = ""; optie(sel, "", "— alle klanten —");
  const metProject = new Set(data.projecten.map(p => String(p.KlantLookupId)));
  data.klanten.filter(k => metProject.has(String(k.id))).sort((a, b) => a.Title.localeCompare(b.Title)).forEach(k => optie(sel, k.id, k.Title));
}
function vulProjecten() {
  const sel = $("project"), klant = $("klant").value, q = $("zoek").value.toLowerCase().trim();
  const vorige = sel.value; sel.innerHTML = ""; optie(sel, "", "— kies een project —");
  data.projecten
    .filter(p => !klant || String(p.KlantLookupId) === klant)
    .filter(p => !q || `${p.ProjectID} ${p.Projectnaam} ${p.Gemeente} ${p.Klantnaam}`.toLowerCase().includes(q))
    .sort((a, b) => (b.ProjectID || "").localeCompare(a.ProjectID || ""))
    .forEach(p => optie(sel, p.id, `${p.ProjectID} – ${p.Projectnaam || ""}`));
  if ([...sel.options].some(o => o.value === vorige)) sel.value = vorige;
  else if (sel.options.length === 2) sel.selectedIndex = 1;
  vulOpdrachten();
}
function vulOpdrachten() {
  const sel = $("opdracht"), pid = $("project").value; sel.innerHTML = ""; optie(sel, "", "— geen (projectmap) —");
  data.opdrachten.filter(o => String(o.ProjectLookupId) === pid && urlNaarPad(o.Opdrachtmap))
    .sort((a, b) => a.Title.localeCompare(b.Title))
    .forEach(o => optie(sel, o.id, `${o.Title} – ${o.TypeOpdracht || ""}`));
  sel.disabled = sel.options.length < 2; vulInterventies();
}
function vulInterventies() {
  const sel = $("interventie"), pid = $("project").value, oid = $("opdracht").value; sel.innerHTML = ""; optie(sel, "", "— geen —");
  data.interventies.filter(i => String(i.ProjectcodeLookupId) === pid && (!oid || String(i.OpdrachtLookupId) === oid) && urlNaarPad(i.Interventiemap) && i.Status !== "Geannuleerd")
    .sort((a, b) => (b.Interventiedatum || "").localeCompare(a.Interventiedatum || ""))
    .forEach(i => optie(sel, i.id, `${datum(i.Interventiedatum)} – ${i.TypeInterventie || ""} ${i.Title ? "(" + i.Title + ")" : ""}`));
  sel.disabled = sel.options.length < 2; toonDoel();
}
function doelMap() {
  const iid = $("interventie").value, oid = $("opdracht").value, pid = $("project").value;
  if (iid) { const i = data.interventies.find(x => String(x.id) === iid); return { pad: urlNaarPad(i.Interventiemap), label: "interventiemap" }; }
  if (oid) { const o = data.opdrachten.find(x => String(x.id) === oid); return { pad: urlNaarPad(o.Opdrachtmap), label: "opdrachtmap" }; }
  if (pid) { const p = data.projecten.find(x => String(x.id) === pid); return { pad: p.ProjectMapRelatief + "/01_Correspondentie", label: "projectmap", code: p.ProjectID }; }
  return null;
}
function toonDoel() {
  const d = doelMap();
  $("doel").textContent = d ? `Wordt bewaard in: ${d.pad}` : "Kies een project.";
  $("bewaar").disabled = !d;
}

// ---------- bewaren ----------
async function upload(pad, naam, blob) {
  const doel = encodeURI(`${pad}/${naam}`).replace(/#/g, "%23");
  if (blob.size < 3.5 * 1024 * 1024) {
    return graph(`/drives/${driveId}/root:/${doel}:/content?@microsoft.graph.conflictBehavior=rename`, { method: "PUT", body: blob });
  }
  const s = await (await graph(`/drives/${driveId}/root:/${doel}:/createUploadSession`, {
    method: "POST", headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "rename" } })
  })).json();
  const stuk = 320 * 1024 * 10;
  for (let start = 0; start < blob.size; start += stuk) {
    const eind = Math.min(start + stuk, blob.size);
    const r = await fetch(s.uploadUrl, { method: "PUT", headers: { "Content-Range": `bytes ${start}-${eind - 1}/${blob.size}` }, body: blob.slice(start, eind) });
    if (!r.ok && r.status !== 202) throw new Error("upload " + r.status);
  }
}
async function bewaar() {
  const d = doelMap(); if (!d) return;
  $("bewaar").disabled = true; status("Bezig met bewaren…");
  try {
    const item = Office.context.mailbox.item;
    const id = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
    const mid = encodeURIComponent(id);
    const ontv = new Date(item.dateTimeCreated);
    const stamp = `${ontv.getFullYear()}-${String(ontv.getMonth() + 1).padStart(2, "0")}-${String(ontv.getDate()).padStart(2, "0")} ${String(ontv.getHours()).padStart(2, "0")}${String(ontv.getMinutes()).padStart(2, "0")}`;
    const naam = `${stamp} ${schoon(item.subject || "geen onderwerp").slice(0, 60).trim()}`;
    const bijl = (await (await graph(`/me/messages/${mid}/attachments?$select=id,name,isInline,size`)).json()).value
      .filter(a => a["@odata.type"] === "#microsoft.graph.fileAttachment" && !a.isInline);
    const map = bijl.length ? `${d.pad}/${naam}` : d.pad;
    const mime = await (await graph(`/me/messages/${mid}/$value`)).blob();
    await upload(map, `${naam}.eml`, mime);
    for (const a of bijl) {
      status(`Bijlage bewaren: ${a.name}…`);
      const b = await (await graph(`/me/messages/${mid}/attachments/${encodeURIComponent(a.id)}/$value`)).blob();
      await upload(map, schoon(a.name) || "bijlage", b);
    }
    // categorie + archiveren
    const cats = (await (await graph(`/me/messages/${mid}?$select=categories`)).json()).categories || [];
    const nieuw = [...new Set(cats.filter(c => c !== "Naar project" && c !== "Project?").concat([CFG.okCategorie]))];
    const patch = { categories: nieuw };
    if ($("archief").checked) patch.flag = { flagStatus: "complete" };
    await graph(`/me/messages/${mid}`, { method: "PATCH", headers: { "Content-Type": "application/json" }, body: JSON.stringify(patch) });
    if ($("archief").checked) await graph(`/me/messages/${mid}/move`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ destinationId: "archive" }) });
    const link = CFG.bibliotheekUrl + map;
    status(`✔ Bewaard in de ${d.label}${bijl.length ? ` (met ${bijl.length} bijlage${bijl.length > 1 ? "n" : ""})` : ""}.<br><a href="${encodeURI(link)}" target="_blank">Map openen</a>${$("archief").checked ? "<br>De mail staat in je Archief." : ""}`, "ok");
  } catch (e) {
    console.error(e);
    status("✖ Bewaren lukte niet: " + e.message, "fout");
    $("bewaar").disabled = false;
  }
}

// ---------- start ----------
async function laden() {
  const item = Office.context.mailbox.item;
  $("onderwerp").textContent = item.subject || "";
  pca = await msal.createNestablePublicClientApplication({ auth: { clientId: CFG.clientId, authority: `https://login.microsoftonline.com/${CFG.tenant}` } });
  const [klanten, projecten, opdrachten, interventies, drive] = await Promise.all([
    alleItems(CFG.lijst.klanten, "id,Title"),
    alleItems(CFG.lijst.register, "id,ProjectID,Projectnaam,Gemeente,Klantnaam,KlantLookupId,Status,ProjectMapRelatief"),
    alleItems(CFG.lijst.opdrachten, "id,Title,TypeOpdracht,ProjectLookupId,Opdrachtmap,StatusOpdracht"),
    alleItems(CFG.lijst.werfplanning, "id,Title,Interventiedatum,TypeInterventie,Status,ProjectcodeLookupId,OpdrachtLookupId,Interventiemap"),
    graph(`/sites/${CFG.site}/lists/${CFG.lijst.documenten}/drive?$select=id`).then(r => r.json())
  ]);
  driveId = drive.id;
  data = { klanten, projecten: projecten.filter(p => p.ProjectID && p.ProjectMapRelatief && p.Status !== "Afgesloten"), opdrachten, interventies };
  vulKlanten(); vulProjecten();
  // voorstel: projectcode of opdrachtcode in onderwerp
  const onderwerp = (item.subject || "").toUpperCase();
  const opd = data.opdrachten.find(o => o.Title && onderwerp.includes(o.Title.toUpperCase()));
  const prj = opd ? data.projecten.find(p => String(p.id) === String(opd.ProjectLookupId)) : data.projecten.find(p => onderwerp.includes((p.ProjectID || "").toUpperCase()));
  if (prj) { $("project").value = prj.id; vulOpdrachten(); if (opd) { $("opdracht").value = opd.id; vulInterventies(); } }
  // archiveren standaard uit bij actiecategorie
  const actie = (item.categories ? await new Promise(res => item.categories.getAsync(r => res(r.status === "succeeded" ? r.value : []))) : []).some(c => CFG.actieCategorieen.includes(c));
  if (actie) { $("archief").checked = false; $("archiefhint").textContent = "Deze mail heeft een actiecategorie (Doen, Delegeren of Wachten op) en blijft daarom in je inbox."; }
  $("laden").style.display = "none"; $("form").style.display = "block";
}
Office.onReady(() => {
  $("zoek").addEventListener("input", vulProjecten);
  $("klant").addEventListener("change", vulProjecten);
  $("project").addEventListener("change", vulOpdrachten);
  $("opdracht").addEventListener("change", vulInterventies);
  $("interventie").addEventListener("change", toonDoel);
  $("bewaar").addEventListener("click", bewaar);
  laden().catch(e => { console.error(e); $("laden").innerHTML = `<span class="fout">Laden lukte niet: ${e.message}</span>`; });
});
