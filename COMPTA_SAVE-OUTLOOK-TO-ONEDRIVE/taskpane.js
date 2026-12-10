// ===== A RENSEIGNER =====
const CLIENT_ID = "c0f443a7-701b-4784-8b85-9c58e5e337f4";   // ID d'application (portail Azure)
const DOSSIER   = "LMNP/00_A_TRAITER/mails";     // dossier OneDrive de destination
// ========================
const EXT_OK = ["pdf", "jpg", "jpeg", "png"];
const SCOPES = ["Files.ReadWrite"];
let pca;

Office.onReady(async () => {
  document.getElementById("btn").onclick = () => lancer(true);
  pca = await msal.createNestablePublicClientApplication({
    auth: { clientId: CLIENT_ID, authority: "https://login.microsoftonline.com/common" }
  });
  lancer(false);
});

function etat(t) { document.getElementById("etat").textContent = t; }

async function jeton(interactif) {
  try {
    return (await pca.acquireTokenSilent({ scopes: SCOPES })).accessToken;
  } catch (e) {
    if (!interactif) throw new Error("CONNEXION");
    return (await pca.acquireTokenPopup({ scopes: SCOPES })).accessToken;
  }
}

function nettoyer(s) { return (s || "").replace(/[\\/:*?"<>|#%]/g, "-").replace(/\s+/g, " ").trim(); }

function contenu(id) {
  return new Promise((ok, ko) => {
    Office.context.mailbox.item.getAttachmentContentAsync(id, r => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) return ko(r.error);
      if (r.value.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) return ko(new Error("format non géré"));
      const bin = atob(r.value.content), octets = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) octets[i] = bin.charCodeAt(i);
      ok(octets);
    });
  });
}

async function lancer(interactif) {
  const btn = document.getElementById("btn"), liste = document.getElementById("liste");
  btn.style.display = "none"; liste.innerHTML = ""; etat("Enregistrement en cours…");
  const item = Office.context.mailbox.item;
  const pj = (item.attachments || []).filter(a => {
    const ext = (a.name.split(".").pop() || "").toLowerCase();
    if (a.attachmentType !== Office.MailboxEnums.AttachmentType.File || !EXT_OK.includes(ext)) return false;
    return ext === "pdf" || a.size > 15000;   // ignore les petits logos de signature
  });
  if (pj.length === 0) { etat("Aucune pièce jointe PDF ou image dans ce mail."); return; }

  let tok;
  try { tok = await jeton(interactif); }
  catch (e) {
    etat(e.message === "CONNEXION" ? "Première utilisation : connecte-toi une fois." : "Connexion impossible : " + e.message);
    btn.style.display = "inline-block"; return;
  }

  const d = new Date(item.dateTimeCreated);
  const date = d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
  const exp = nettoyer(item.from && item.from.displayName);
  let n = 0;
  for (const a of pj) {
    const nom = nettoyer(`${date}_${exp}_${a.name}`);
    const li = document.createElement("li");
    try {
      const chemin = DOSSIER.split("/").concat([nom]).map(encodeURIComponent).join("/");
      const r = await fetch(`https://graph.microsoft.com/v1.0/me/drive/root:/${chemin}:/content?@microsoft.graph.conflictBehavior=fail`, {
        method: "PUT", headers: { Authorization: "Bearer " + tok, "Content-Type": "application/octet-stream" },
        body: await contenu(a.id)
      });
      if (r.status === 409) { li.className = "deja"; li.textContent = nom + " — déjà enregistré"; }
      else if (r.ok) { li.className = "ok"; li.textContent = nom; n++; }
      else { li.className = "ko"; li.textContent = nom + " — erreur " + r.status; }
    } catch (e) { li.className = "ko"; li.textContent = a.name + " — " + (e.message || e); }
    liste.appendChild(li);
  }
  etat(`${n} pièce(s) jointe(s) enregistrée(s) dans OneDrive › ${DOSSIER}`);
}
