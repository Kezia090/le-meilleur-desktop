import { useState, useEffect, useCallback, useRef } from "react";
import * as XLSX from "https://cdn.sheetjs.com/xlsx-0.20.1/package/xlsx.mjs";

// ─── Storage local (fichier JSON sur le PC via localStorage) ─────────────────
const DB_KEY = "lemeilleur-pos-v1";
const saveDB = (d) => { try { localStorage.setItem(DB_KEY, JSON.stringify(d)); } catch {} };
const loadDB = () => { try { const r = localStorage.getItem(DB_KEY); return r ? JSON.parse(r) : null; } catch { return null; } };

const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6).toUpperCase();
const fmt = (n) => `${Number(n || 0).toLocaleString("fr-FR")} FC`;
const nowStr = () => new Date().toLocaleString("fr-FR");

// ─── DONNÉES PAR DÉFAUT ───────────────────────────────────────────────────────
const SEED = {
  boutique: {
    nom: "LE MEILLEUR",
    devise: "FC",
    tauxTVA: 16,
    adresse: "Kinshasa, RDC",
    tel: "",
    slogan: "Le meilleur choix, le meilleur prix !",
  },
  categories: ["Alimentation", "Boissons", "Hygiène & Beauté", "Électronique", "Papeterie", "Divers"],
  produits: [
    { id:"p1",  nom:"Riz 5kg",           prix:4500,  stock:100, categorie:"Alimentation",    code:"RIZ001", rayon:"A1" },
    { id:"p2",  nom:"Huile de Palme 1L", prix:2800,  stock:80,  categorie:"Alimentation",    code:"HUI001", rayon:"A2" },
    { id:"p3",  nom:"Farine de Maïs 2kg",prix:2200,  stock:60,  categorie:"Alimentation",    code:"FAR001", rayon:"A3" },
    { id:"p4",  nom:"Sucre 1kg",         prix:1800,  stock:200, categorie:"Alimentation",    code:"SUC001", rayon:"A4" },
    { id:"p5",  nom:"Sel 500g",          prix:500,   stock:300, categorie:"Alimentation",    code:"SEL001", rayon:"A5" },
    { id:"p6",  nom:"Eau Minérale 1.5L", prix:800,   stock:150, categorie:"Boissons",        code:"EAU001", rayon:"B1" },
    { id:"p7",  nom:"Coca-Cola 33cl",    prix:1200,  stock:96,  categorie:"Boissons",        code:"COC001", rayon:"B2" },
    { id:"p8",  nom:"Jus Tamaris 1L",    prix:2500,  stock:48,  categorie:"Boissons",        code:"JUS001", rayon:"B3" },
    { id:"p9",  nom:"Bière Primus 65cl", prix:1500,  stock:72,  categorie:"Boissons",        code:"BIE001", rayon:"B4" },
    { id:"p10", nom:"Savon Omo 500g",    prix:3200,  stock:40,  categorie:"Hygiène & Beauté",code:"SAV001", rayon:"C1" },
    { id:"p11", nom:"Dentifrice Colgate",prix:1800,  stock:55,  categorie:"Hygiène & Beauté",code:"DEN001", rayon:"C2" },
    { id:"p12", nom:"Shampoing Pantene", prix:4200,  stock:30,  categorie:"Hygiène & Beauté",code:"SHA001", rayon:"C3" },
    { id:"p13", nom:"Cahier 100 pages",  prix:1200,  stock:100, categorie:"Papeterie",       code:"CAH001", rayon:"D1" },
    { id:"p14", nom:"Stylo Bille",       prix:300,   stock:500, categorie:"Papeterie",       code:"STY001", rayon:"D2" },
    { id:"p15", nom:"Pile AA (x4)",      prix:2000,  stock:80,  categorie:"Électronique",    code:"PIL001", rayon:"E1" },
    { id:"p16", nom:"Câble USB",         prix:5000,  stock:20,  categorie:"Électronique",    code:"USB001", rayon:"E2" },
  ],
  bons: [],
  transactions: [],
  postes: [
    { id:"u1", nom:"Réceptionniste",    pin:"1111", poste:"reception" },
    { id:"u2", nom:"Caissier Principal",pin:"2222", poste:"caisse"    },
    { id:"u3", nom:"Magasinier",        pin:"3333", poste:"depot"     },
    { id:"u4", nom:"Administrateur",    pin:"1234", poste:"admin"     },
  ],
};

// ─── IMPRESSION ───────────────────────────────────────────────────────────────
function imprimerDoc(bon, boutique, type) {
  const titre = type === "bon_commande" ? "BON DE COMMANDE"
              : type === "bon_paiement"  ? "BON DE PREPARATION (DEPOT)"
              : "RECU CLIENT";

  const lignes = bon.articles.map(a =>
    `  ${a.code.padEnd(9)}${a.nom.padEnd(20).slice(0,20)}  Rayon:${(a.rayon||"").padEnd(4)}  x${String(a.qte).padStart(2)}  ${fmt(a.prix*a.qte)}`
  ).join("\n");

  const doc = `
╔═══════════════════════════════════════════════╗
║          MAGASIN  ${boutique.nom.padEnd(20)}    ║
║  ${(boutique.adresse||"").padEnd(45)} ║
║  ${(boutique.slogan||"").padEnd(45)} ║
╠═══════════════════════════════════════════════╣
║  ★  ${titre.padEnd(42)} ║
╠═══════════════════════════════════════════════╣
  N° BON    : #${bon.id}
  Date      : ${bon.dateCreation}
  Réception : ${bon.receptionniste}
  ${bon.caissier ? "Caissier  : " + bon.caissier : ""}
─────────────────────────────────────────────────
  CODE      NOM                  RAYON  QTE  TOTAL
─────────────────────────────────────────────────
${lignes}
─────────────────────────────────────────────────
  Sous-total   :  ${fmt(bon.sousTotal)}
  TVA (${boutique.tauxTVA}%)    :  ${fmt(bon.tva)}
  ─────────────────────────────────────────────
  TOTAL        :  ${fmt(bon.total)}
═════════════════════════════════════════════════
${type === "bon_commande" ? `
  ➜ CAISSE  : Encaissez ${fmt(bon.total)}
  ➜ DÉPÔT   : Préparez les articles listés
  [  ] Payé       [  ] Articles préparés
` : type === "bon_paiement" ? `
  ✓ PAYÉ — ${bon.modePaiement}
  ${bon.montantRecu ? "Reçu    : " + fmt(bon.montantRecu) : ""}
  ${bon.monnaie ? "Monnaie : " + fmt(bon.monnaie) : ""}
  ─────────────────────────────────────────────
  ➜ DÉPÔT : Préparez et remettez au client
  [  ] Articles préparés   [  ] Remis au client
` : `
  ✓ PAYÉ — ${bon.modePaiement}
  ✓ Articles remis par le magasinier
  ─────────────────────────────────────────────
     Merci pour votre confiance !
   ${(boutique.slogan||"").padEnd(45)}
`}
═════════════════════════════════════════════════
`;

  const w = window.open("", "_blank", "width=520,height=750");
  if (!w) { alert("Autorisez les popups pour imprimer."); return; }
  w.document.write(`<!DOCTYPE html><html><head><title>${titre}</title>
  <style>
    body { font-family:'Courier New',monospace; font-size:12px; white-space:pre;
           padding:16px; background:#fff; color:#000; }
    @media print { body { font-size:11px; padding:4px; } }
  </style></head><body>${doc}</body></html>`);
  w.document.close();
  setTimeout(() => w.print(), 500);
}

// ─── UI ATOMS ─────────────────────────────────────────────────────────────────
const C = { bg:"#0A0F1E", panel:"#0D1525", card:"#111827", border:"#1E293B",
            gold:"#D4A017", goldLight:"#F5C842", text:"#F8FAFC", muted:"#475569",
            green:"#10B981", blue:"#3B82F6", purple:"#8B5CF6", red:"#EF4444", amber:"#F59E0B" };

function Toast({ msg, type, onClose }) {
  useEffect(() => { const t = setTimeout(onClose, 3500); return () => clearTimeout(t); }, [onClose]);
  const col = { success:C.green, error:C.red, info:C.blue, warning:C.amber };
  return (
    <div style={{ position:"fixed", bottom:20, left:"50%", transform:"translateX(-50%)", background:col[type]||C.green,
      color:"#fff", padding:"12px 28px", borderRadius:16, zIndex:9999, fontSize:13, fontWeight:700,
      boxShadow:"0 8px 32px rgba(0,0,0,0.5)", maxWidth:420, textAlign:"center" }}>
      {type==="success"?"✓ ":type==="error"?"✕ ":"ℹ "}{msg}
    </div>
  );
}

function Modal({ title, children, onClose, width = 520 }) {
  return (
    <div style={{ position:"fixed", inset:0, background:"rgba(0,0,0,0.82)", display:"flex",
      alignItems:"center", justifyContent:"center", zIndex:300, padding:16 }}>
      <div style={{ background:C.card, borderRadius:20, width:"100%", maxWidth:width,
        maxHeight:"92vh", overflow:"auto", border:`1px solid ${C.border}`, boxShadow:"0 24px 80px rgba(0,0,0,0.7)" }}>
        <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between",
          padding:"18px 24px", borderBottom:`1px solid ${C.border}`, position:"sticky",
          top:0, background:C.card, zIndex:10, borderRadius:"20px 20px 0 0" }}>
          <span style={{ color:C.text, fontWeight:800, fontSize:15 }}>{title}</span>
          <button onClick={onClose} style={{ background:"none", border:"none", color:C.muted, fontSize:26, cursor:"pointer" }}>×</button>
        </div>
        <div style={{ padding:24 }}>{children}</div>
      </div>
    </div>
  );
}

function Btn({ children, onClick, color, disabled, full, size="md", icon }) {
  const bg = color || C.green;
  const pad = size==="sm"?"6px 14px":size==="lg"?"14px 28px":"10px 20px";
  const fs = size==="sm"?11:size==="lg"?15:13;
  return (
    <button onClick={onClick} disabled={disabled}
      style={{ background:disabled?C.card:bg, color:disabled?C.muted:"#fff", border:"none",
        borderRadius:10, padding:pad, fontSize:fs, fontWeight:700,
        cursor:disabled?"not-allowed":"pointer", width:full?"100%":undefined,
        opacity:disabled?0.5:1, display:"inline-flex", alignItems:"center", gap:6, transition:"all 0.15s" }}>
      {icon&&<span>{icon}</span>}{children}
    </button>
  );
}

function Inp({ label, value, onChange, placeholder, type="text", required }) {
  return (
    <div style={{ marginBottom:12 }}>
      {label && <div style={{ color:"#94A3B8", fontSize:11, fontWeight:700, textTransform:"uppercase",
        letterSpacing:"0.08em", marginBottom:5 }}>{label}{required&&<span style={{ color:C.red, marginLeft:3 }}>*</span>}</div>}
      <input type={type} value={value} onChange={e=>onChange(e.target.value)} placeholder={placeholder}
        style={{ width:"100%", background:C.bg, border:`1px solid ${C.border}`, borderRadius:10,
          padding:"10px 14px", color:C.text, fontSize:13, outline:"none", boxSizing:"border-box" }}
        onFocus={e=>e.target.style.borderColor=C.gold}
        onBlur={e=>e.target.style.borderColor=C.border} />
    </div>
  );
}

function StatutBadge({ statut }) {
  const M = {
    attente_paiement:{ label:"⏳ Attente caisse", color:C.amber  },
    paye:            { label:"✅ Payé → Dépôt",   color:C.blue   },
    prepare:         { label:"📦 En préparation", color:C.purple  },
    termine:         { label:"🎉 Terminé",         color:C.green  },
    annule:          { label:"✕ Annulé",           color:C.red    },
  };
  const s = M[statut]||{ label:statut, color:C.muted };
  return <span style={{ background:`${s.color}22`, color:s.color, border:`1px solid ${s.color}55`,
    borderRadius:20, padding:"3px 10px", fontSize:11, fontWeight:700 }}>{s.label}</span>;
}

// ─── HEADER COMMUN ────────────────────────────────────────────────────────────
function Header({ poste, user, boutique, onLogout, extra }) {
  const INFO = {
    reception:{ icon:"📋", label:"Poste Réception", color:C.blue   },
    caisse:   { icon:"💰", label:"Poste Caisse",    color:C.green  },
    depot:    { icon:"📦", label:"Poste Dépôt",     color:C.purple },
    admin:    { icon:"👑", label:"Administration",  color:C.goldLight },
  };
  const info = INFO[poste]||{ icon:"👤", label:poste, color:C.muted };
  return (
    <div style={{ background:C.panel, borderBottom:`1px solid ${C.border}`, padding:"0 20px",
      display:"flex", alignItems:"center", gap:14, height:56, flexShrink:0 }}>
      {/* Logo magasin */}
      <div style={{ display:"flex", alignItems:"center", gap:10, borderRight:`1px solid ${C.border}`, paddingRight:14 }}>
        <div style={{ width:36, height:36, borderRadius:10, background:`linear-gradient(135deg,${C.gold},${C.goldLight})`,
          display:"flex", alignItems:"center", justifyContent:"center", fontSize:18 }}>🏪</div>
        <div>
          <div style={{ color:C.goldLight, fontWeight:900, fontSize:13, letterSpacing:1 }}>{boutique.nom}</div>
          <div style={{ color:C.muted, fontSize:10 }}>Kinshasa, RDC</div>
        </div>
      </div>
      {/* Poste */}
      <div style={{ display:"flex", alignItems:"center", gap:8 }}>
        <span style={{ fontSize:18 }}>{info.icon}</span>
        <div>
          <div style={{ color:info.color, fontWeight:700, fontSize:13 }}>{info.label}</div>
          <div style={{ color:C.muted, fontSize:11 }}>👤 {user.nom}</div>
        </div>
      </div>
      <div style={{ flex:1 }}/>
      {extra}
      {/* Heure */}
      <ClockWidget />
      <Btn onClick={onLogout} color={C.border} size="sm">⇠ Changer de poste</Btn>
    </div>
  );
}

function ClockWidget() {
  const [t, setT] = useState(new Date());
  useEffect(() => { const i = setInterval(() => setT(new Date()), 1000); return () => clearInterval(i); }, []);
  return (
    <div style={{ textAlign:"right", borderRight:`1px solid ${C.border}`, paddingRight:14, marginRight:4 }}>
      <div style={{ color:C.goldLight, fontWeight:800, fontSize:14, fontFamily:"monospace" }}>
        {t.toLocaleTimeString("fr-FR")}
      </div>
      <div style={{ color:C.muted, fontSize:10 }}>{t.toLocaleDateString("fr-FR", { weekday:"short", day:"numeric", month:"short" })}</div>
    </div>
  );
}

// ─── LOGIN ────────────────────────────────────────────────────────────────────
function Login({ postes, boutique, onLogin }) {
  const [sel, setSel] = useState(null);
  const [pin, setPin] = useState("");
  const [err, setErr] = useState("");

  const PINFO = {
    reception:{ icon:"📋", color:C.blue,   desc:"Créer les bons de commande" },
    caisse:   { icon:"💰", color:C.green,  desc:"Encaisser les paiements" },
    depot:    { icon:"📦", color:C.purple, desc:"Préparer & remettre les articles" },
    admin:    { icon:"👑", color:C.goldLight, desc:"Gestion & administration" },
  };

  const tryLogin = () => {
    const u = postes.find(p => p.id === sel?.id && p.pin === pin);
    if (u) onLogin(u);
    else { setErr("PIN incorrect. Réessayez."); setPin(""); }
  };

  return (
    <div style={{ height:"100vh", background:C.bg, display:"flex", flexDirection:"column",
      alignItems:"center", justifyContent:"center", fontFamily:"system-ui,sans-serif", gap:32 }}>
      {/* Logo */}
      <div style={{ textAlign:"center" }}>
        <div style={{ width:90, height:90, borderRadius:24, background:`linear-gradient(135deg,${C.gold},${C.goldLight})`,
          display:"flex", alignItems:"center", justifyContent:"center", fontSize:44, margin:"0 auto 16px",
          boxShadow:`0 0 40px ${C.gold}55` }}>🏪</div>
        <div style={{ color:C.goldLight, fontWeight:900, fontSize:32, letterSpacing:2 }}>{boutique.nom}</div>
        <div style={{ color:C.muted, fontSize:14, marginTop:4 }}>{boutique.slogan}</div>
        <div style={{ color:C.muted, fontSize:12, marginTop:2 }}>Application de Caisse — Kinshasa, RDC</div>
      </div>

      {/* Grille postes */}
      <div style={{ display:"flex", gap:16, flexWrap:"wrap", justifyContent:"center", maxWidth:660 }}>
        {postes.map(p => {
          const info = PINFO[p.poste]||{ icon:"👤", color:C.muted, desc:"" };
          const active = sel?.id === p.id;
          return (
            <button key={p.id} onClick={() => { setSel(p); setPin(""); setErr(""); }}
              style={{ background:active?`${info.color}18`:C.card, border:`2px solid ${active?info.color:C.border}`,
                borderRadius:18, padding:"20px 30px", cursor:"pointer", transition:"all 0.15s",
                minWidth:140, textAlign:"center", boxShadow:active?`0 0 20px ${info.color}44`:"none" }}>
              <div style={{ fontSize:38, marginBottom:10 }}>{info.icon}</div>
              <div style={{ color:C.text, fontWeight:700, fontSize:13 }}>{p.nom}</div>
              <div style={{ color:info.color, fontSize:11, fontWeight:600, marginTop:3 }}>{info.desc}</div>
            </button>
          );
        })}
      </div>

      {/* PIN */}
      {sel && (
        <div style={{ background:C.card, borderRadius:20, padding:28, width:320,
          border:`1px solid ${C.border}`, textAlign:"center", boxShadow:"0 16px 48px rgba(0,0,0,0.5)" }}>
          <div style={{ color:"#94A3B8", fontSize:13, marginBottom:12 }}>
            Entrez votre PIN — <strong style={{ color:C.text }}>{sel.nom}</strong>
          </div>
          <input type="password" value={pin} onChange={e => { setPin(e.target.value); setErr(""); }}
            onKeyDown={e => e.key==="Enter" && tryLogin()} placeholder="••••" autoFocus
            style={{ width:"100%", background:C.bg, border:`1px solid ${err?C.red:C.border}`,
              borderRadius:12, padding:14, color:C.goldLight, fontSize:26, textAlign:"center",
              letterSpacing:10, outline:"none", boxSizing:"border-box", marginBottom:8 }} />
          {err && <div style={{ color:C.red, fontSize:12, marginBottom:8 }}>{err}</div>}
          <Btn full onClick={tryLogin} color={C.gold} size="lg">Connexion →</Btn>
          <div style={{ color:"#334155", fontSize:10, marginTop:12 }}>
            PINs démo : 1111 · 2222 · 3333 · Admin: 1234
          </div>
        </div>
      )}
    </div>
  );
}

// ─── POSTE 1 : RÉCEPTION ─────────────────────────────────────────────────────
function PosteReception({ db, onUpdate, user, onLogout, toast$ }) {
  const [panier, setPanier] = useState([]);
  const [search, setSearch] = useState("");
  const [cat, setCat] = useState("Tous");
  const [bonModal, setBonModal] = useState(null);
  const [voirBons, setVoirBons] = useState(false);

  const cats = ["Tous", ...db.categories];
  const prods = db.produits.filter(p =>
    (cat === "Tous" || p.categorie === cat) &&
    (p.nom.toLowerCase().includes(search.toLowerCase()) || p.code.toLowerCase().includes(search.toLowerCase()))
  );

  const sousTotal = panier.reduce((s,i) => s+i.prix*i.qte, 0);
  const tva = Math.round(sousTotal * db.boutique.tauxTVA / 100);
  const total = sousTotal + tva;

  const add = (p) => {
    if (!p.stock) { toast$("Rupture de stock !", "error"); return; }
    setPanier(prev => {
      const ex = prev.find(i => i.id === p.id);
      if (ex) return prev.map(i => i.id===p.id ? {...i, qte:i.qte+1} : i);
      return [...prev, { ...p, qte:1 }];
    });
  };
  const qte = (id, d) => setPanier(prev => prev.map(i => i.id===id ? {...i, qte:Math.max(1,i.qte+d)} : i).filter(i=>i.qte>0));
  const del = (id) => setPanier(prev => prev.filter(i => i.id!==id));

  const creerBon = async () => {
    if (!panier.length) return;
    const bon = {
      id: uid(), dateCreation: nowStr(), receptionniste: user.nom,
      articles: panier.map(a => ({...a})),
      sousTotal, tva, total, tauxTVA: db.boutique.tauxTVA,
      statut: "attente_paiement",
      caissier:null, datePaiement:null, modePaiement:null,
      montantRecu:null, monnaie:null,
      magasinier:null, datePrepare:null, dateTermine:null,
    };
    await onUpdate({ ...db, bons:[bon, ...db.bons] });
    setPanier([]); setSearch(""); setCat("Tous");
    setBonModal(bon);
    toast$(`Bon #${bon.id} créé et envoyé à la caisse !`);
  };

  const mesBons = db.bons.filter(b => b.receptionniste === user.nom).slice(0, 30);

  return (
    <div style={{ height:"100vh", background:C.bg, display:"flex", flexDirection:"column", fontFamily:"system-ui,sans-serif" }}>
      <Header poste="reception" user={user} boutique={db.boutique} onLogout={onLogout}
        extra={<Btn onClick={() => setVoirBons(true)} color={C.border} size="sm" icon="📄">
          Mes bons ({mesBons.filter(b=>b.statut!=="termine"&&b.statut!=="annule").length})
        </Btn>} />

      {/* Bandeau étape */}
      <div style={{ background:`${C.blue}18`, borderBottom:`1px solid ${C.blue}33`, padding:"8px 20px", flexShrink:0 }}>
        <span style={{ color:"#93C5FD", fontSize:12 }}>
          <strong style={{ color:C.blue }}>ÉTAPE 1</strong> — Sélectionnez les articles du client → Créez le bon → Le bon part à la caisse automatiquement
        </span>
      </div>

      <div style={{ flex:1, display:"flex", overflow:"hidden" }}>
        {/* Catalogue */}
        <div style={{ flex:1, display:"flex", flexDirection:"column", borderRight:`1px solid ${C.border}` }}>
          <div style={{ padding:"12px 14px 8px", borderBottom:`1px solid ${C.border}` }}>
            <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="🔍 Rechercher un produit ou code…"
              style={{ width:"100%", background:C.card, border:`1px solid ${C.border}`, borderRadius:10,
                padding:"9px 14px", color:C.text, fontSize:13, outline:"none", boxSizing:"border-box", marginBottom:8 }} />
            <div style={{ display:"flex", gap:5, flexWrap:"wrap" }}>
              {cats.map(c => (
                <button key={c} onClick={() => setCat(c)}
                  style={{ padding:"4px 12px", borderRadius:20, border:"none", fontSize:11, fontWeight:700, cursor:"pointer",
                    background:cat===c?C.blue:C.card, color:cat===c?"#fff":C.muted }}>
                  {c}
                </button>
              ))}
            </div>
          </div>
          <div style={{ flex:1, overflowY:"auto", padding:12, display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(160px,1fr))", gap:8, alignContent:"start" }}>
            {prods.map(p => (
              <button key={p.id} onClick={() => add(p)}
                style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:13,
                  padding:"14px 10px", textAlign:"center", cursor:p.stock?"pointer":"not-allowed",
                  opacity:p.stock?1:0.4, transition:"all 0.12s" }}
                onMouseEnter={e => { if(p.stock) { e.currentTarget.style.borderColor=C.blue; e.currentTarget.style.background="#1a2f42"; }}}
                onMouseLeave={e => { e.currentTarget.style.borderColor=C.border; e.currentTarget.style.background=C.card; }}>
                <div style={{ color:C.text, fontSize:12, fontWeight:600, marginBottom:6, lineHeight:1.3 }}>{p.nom}</div>
                <div style={{ color:C.blue, fontSize:14, fontWeight:800 }}>{fmt(p.prix)}</div>
                <div style={{ color:p.stock<10?C.amber:C.muted, fontSize:10, marginTop:4 }}>
                  {p.stock ? `Stock: ${p.stock}` : "ÉPUISÉ"}
                </div>
                <div style={{ color:"#334155", fontSize:9, marginTop:2 }}>Rayon {p.rayon}</div>
              </button>
            ))}
            {!prods.length && (
              <div style={{ gridColumn:"1/-1", textAlign:"center", padding:40, color:C.muted }}>
                <div style={{ fontSize:40, marginBottom:8 }}>📦</div>Aucun produit trouvé
              </div>
            )}
          </div>
        </div>

        {/* Bon en cours */}
        <div style={{ width:340, display:"flex", flexDirection:"column", background:C.panel }}>
          <div style={{ padding:"14px 16px", borderBottom:`1px solid ${C.border}` }}>
            <div style={{ color:C.text, fontWeight:800, fontSize:14 }}>📋 Bon de commande</div>
            <div style={{ color:C.muted, fontSize:12 }}>{panier.length} article(s) sélectionné(s)</div>
          </div>
          <div style={{ flex:1, overflowY:"auto", padding:12 }}>
            {!panier.length ? (
              <div style={{ textAlign:"center", padding:"50px 20px", color:"#334155" }}>
                <div style={{ fontSize:44, marginBottom:8 }}>📋</div>
                <div style={{ color:C.muted, fontSize:13 }}>Sélectionnez les articles du client</div>
              </div>
            ) : panier.map(item => (
              <div key={item.id} style={{ background:C.card, borderRadius:12, padding:"10px 14px", marginBottom:7, border:`1px solid ${C.border}` }}>
                <div style={{ display:"flex", gap:8, marginBottom:6 }}>
                  <div style={{ flex:1 }}>
                    <div style={{ color:C.text, fontWeight:600, fontSize:12 }}>{item.nom}</div>
                    <div style={{ color:"#334155", fontSize:10 }}>Rayon {item.rayon} · {item.code}</div>
                  </div>
                  <button onClick={() => del(item.id)} style={{ background:`${C.red}22`, border:"none", color:C.red, width:24, height:24, borderRadius:6, cursor:"pointer" }}>✕</button>
                </div>
                <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between" }}>
                  <div style={{ display:"flex", alignItems:"center", gap:6 }}>
                    <button onClick={() => qte(item.id,-1)} style={{ background:C.card, border:`1px solid ${C.border}`, color:C.text, width:26, height:26, borderRadius:7, cursor:"pointer", fontWeight:700 }}>−</button>
                    <span style={{ color:C.text, fontWeight:800, minWidth:22, textAlign:"center" }}>{item.qte}</span>
                    <button onClick={() => qte(item.id,1)} style={{ background:C.blue, border:"none", color:"#fff", width:26, height:26, borderRadius:7, cursor:"pointer", fontWeight:700 }}>+</button>
                  </div>
                  <div style={{ color:C.blue, fontWeight:700 }}>{fmt(item.prix*item.qte)}</div>
                </div>
              </div>
            ))}
          </div>
          <div style={{ padding:14, borderTop:`1px solid ${C.border}` }}>
            {[[`Sous-total`,fmt(sousTotal)],[`TVA (${db.boutique.tauxTVA}%)`,fmt(tva)]].map(([l,v])=>(
              <div key={l} style={{ display:"flex", justifyContent:"space-between", marginBottom:7 }}>
                <span style={{ color:C.muted, fontSize:12 }}>{l}</span>
                <span style={{ color:"#94A3B8", fontSize:12, fontWeight:600 }}>{v}</span>
              </div>
            ))}
            <div style={{ background:`${C.blue}22`, border:`1px solid ${C.blue}66`, borderRadius:12, padding:"10px 14px", margin:"10px 0", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
              <span style={{ color:"#93C5FD", fontWeight:700 }}>TOTAL</span>
              <span style={{ color:C.blue, fontSize:22, fontWeight:900 }}>{fmt(total)}</span>
            </div>
            <Btn full onClick={creerBon} disabled={!panier.length} color={C.blue} size="lg" icon="📋">Créer le bon & Imprimer</Btn>
            {panier.length > 0 && <Btn full onClick={() => setPanier([])} color={C.red} style={{ marginTop:8 }}>✕ Annuler</Btn>}
          </div>
        </div>
      </div>

      {/* Modal bon créé */}
      {bonModal && (
        <Modal title={`✅ Bon #${bonModal.id} créé`} onClose={() => setBonModal(null)}>
          <div style={{ textAlign:"center", marginBottom:20 }}>
            <div style={{ fontSize:52, marginBottom:10 }}>📋</div>
            <div style={{ color:C.blue, fontWeight:800, fontSize:18 }}>Bon de commande envoyé à la caisse !</div>
            <div style={{ background:`${C.blue}22`, borderRadius:12, padding:14, margin:"16px 0" }}>
              <div style={{ color:"#93C5FD", fontSize:12 }}>Montant total à encaisser</div>
              <div style={{ color:C.blue, fontSize:30, fontWeight:900 }}>{fmt(bonModal.total)}</div>
            </div>
          </div>
          <div style={{ display:"flex", gap:10 }}>
            <Btn full onClick={() => setBonModal(null)} color={C.border}>Fermer</Btn>
            <Btn full onClick={() => imprimerDoc(bonModal, db.boutique, "bon_commande")} color={C.blue} icon="🖨️">Imprimer le bon</Btn>
          </div>
        </Modal>
      )}

      {/* Modal mes bons */}
      {voirBons && (
        <Modal title="📄 Mes bons de commande" onClose={() => setVoirBons(false)} width={600}>
          <div style={{ maxHeight:460, overflowY:"auto" }}>
            {!mesBons.length ? (
              <div style={{ textAlign:"center", color:C.muted, padding:40 }}>Aucun bon créé</div>
            ) : mesBons.map(b => (
              <div key={b.id} style={{ background:C.panel, borderRadius:14, padding:"14px 16px", marginBottom:10, border:`1px solid ${C.border}` }}>
                <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:8 }}>
                  <div>
                    <span style={{ color:C.text, fontWeight:700, fontSize:14 }}>Bon #{b.id}</span>
                    <span style={{ color:C.muted, fontSize:11, marginLeft:8 }}>{b.dateCreation}</span>
                  </div>
                  <StatutBadge statut={b.statut} />
                </div>
                <div style={{ color:C.muted, fontSize:12, marginBottom:8 }}>{b.articles.length} article(s) · {fmt(b.total)}</div>
                <Btn onClick={() => imprimerDoc(b, db.boutique, "bon_commande")} color={C.border} size="sm" icon="🖨️">Réimprimer</Btn>
              </div>
            ))}
          </div>
        </Modal>
      )}
    </div>
  );
}

// ─── POSTE 2 : CAISSE ─────────────────────────────────────────────────────────
function PosteCaisse({ db, onUpdate, user, onLogout, toast$ }) {
  const [modal, setModal] = useState(null);
  const [modePai, setModePai] = useState("Espèces");
  const [montantRecu, setMontantRecu] = useState("");

  const bonsAttente = db.bons.filter(b => b.statut === "attente_paiement");
  const bonsTraites = db.bons.filter(b => ["paye","prepare","termine"].includes(b.statut)).slice(0,20);
  const total = modal ? modal.bon.total : 0;
  const monnaie = parseFloat(montantRecu||0) - total;

  const encaisser = async () => {
    if (!modal) return;
    if (modePai==="Espèces" && parseFloat(montantRecu||0) < total) { toast$("Montant insuffisant !", "error"); return; }
    const bonMaj = { ...modal.bon, statut:"paye", caissier:user.nom, modePaiement:modePai,
      montantRecu:parseFloat(montantRecu||total), monnaie:Math.max(0,monnaie), datePaiement:nowStr() };
    await onUpdate({ ...db, bons:db.bons.map(b => b.id===bonMaj.id ? bonMaj : b) });
    toast$(`Bon #${bonMaj.id} encaissé → Dépôt notifié !`);
    imprimerDoc(bonMaj, db.boutique, "bon_paiement");
    setModal(null); setMontantRecu(""); setModePai("Espèces");
  };

  const annuler = async (bon) => {
    await onUpdate({ ...db, bons:db.bons.map(b => b.id===bon.id ? {...b, statut:"annule"} : b) });
    toast$(`Bon #${bon.id} annulé`, "info");
  };

  return (
    <div style={{ height:"100vh", background:C.bg, display:"flex", flexDirection:"column", fontFamily:"system-ui,sans-serif" }}>
      <Header poste="caisse" user={user} boutique={db.boutique} onLogout={onLogout} />
      <div style={{ background:`${C.green}12`, borderBottom:`1px solid ${C.green}33`, padding:"8px 20px", flexShrink:0 }}>
        <span style={{ color:"#6EE7B7", fontSize:12 }}>
          <strong style={{ color:C.green }}>ÉTAPE 2</strong> — Recevez les bons de la réception → Encaissez → Le bon de préparation part au dépôt automatiquement
        </span>
      </div>

      <div style={{ flex:1, display:"flex", overflow:"hidden" }}>
        {/* Bons en attente */}
        <div style={{ flex:1, overflowY:"auto", padding:20, borderRight:`1px solid ${C.border}` }}>
          <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:16 }}>
            <div style={{ color:C.text, fontWeight:800, fontSize:15 }}>⏳ Bons en attente de paiement</div>
            <div style={{ background:`${C.amber}22`, color:C.amber, borderRadius:20, padding:"4px 14px", fontSize:14, fontWeight:800 }}>
              {bonsAttente.length}
            </div>
          </div>
          {!bonsAttente.length ? (
            <div style={{ textAlign:"center", padding:"70px 20px", color:"#334155" }}>
              <div style={{ fontSize:44, marginBottom:10 }}>✅</div>
              <div style={{ color:C.muted, fontSize:14 }}>Aucun bon en attente — Tout est encaissé !</div>
            </div>
          ) : bonsAttente.map(bon => (
            <div key={bon.id} style={{ background:C.card, borderRadius:16, padding:18, marginBottom:14, border:`1px solid ${C.amber}44` }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:10 }}>
                <div>
                  <div style={{ color:C.text, fontWeight:800, fontSize:16 }}>Bon #{bon.id}</div>
                  <div style={{ color:C.muted, fontSize:11, marginTop:2 }}>Par {bon.receptionniste} · {bon.dateCreation}</div>
                </div>
                <StatutBadge statut={bon.statut} />
              </div>
              <div style={{ background:C.bg, borderRadius:10, padding:"10px 14px", marginBottom:12 }}>
                {bon.articles.map(a => (
                  <div key={a.id} style={{ display:"flex", justifyContent:"space-between", fontSize:12, marginBottom:5 }}>
                    <span style={{ color:"#94A3B8" }}>{a.nom} <span style={{ color:"#334155" }}>× {a.qte} (Rayon {a.rayon})</span></span>
                    <span style={{ color:C.text, fontWeight:600 }}>{fmt(a.prix*a.qte)}</span>
                  </div>
                ))}
              </div>
              <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between" }}>
                <div style={{ color:C.green, fontSize:22, fontWeight:900 }}>{fmt(bon.total)}</div>
                <div style={{ display:"flex", gap:8 }}>
                  <Btn onClick={() => annuler(bon)} color={C.red} size="sm">✕ Annuler</Btn>
                  <Btn onClick={() => { setModal({bon}); setMontantRecu(""); setModePai("Espèces"); }} color={C.green} icon="💰">Encaisser</Btn>
                </div>
              </div>
            </div>
          ))}
        </div>

        {/* Historique */}
        <div style={{ width:300, overflowY:"auto", padding:16, background:C.panel }}>
          <div style={{ color:C.text, fontWeight:700, fontSize:13, marginBottom:12 }}>📜 Historique récent</div>
          {bonsTraites.map(bon => (
            <div key={bon.id} style={{ background:C.card, borderRadius:12, padding:"12px 14px", marginBottom:8, border:`1px solid ${C.border}` }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:5 }}>
                <span style={{ color:C.text, fontWeight:700, fontSize:12 }}>#{bon.id}</span>
                <StatutBadge statut={bon.statut} />
              </div>
              <div style={{ color:C.green, fontWeight:700 }}>{fmt(bon.total)}</div>
              <div style={{ color:C.muted, fontSize:10, marginTop:2 }}>{bon.datePaiement}</div>
              <button onClick={() => imprimerDoc(bon, db.boutique, "bon_paiement")}
                style={{ marginTop:8, background:C.panel, border:"none", color:C.muted, padding:"4px 10px", borderRadius:7, cursor:"pointer", fontSize:11 }}>
                🖨️ Réimprimer
              </button>
            </div>
          ))}
          {!bonsTraites.length && <div style={{ color:"#334155", textAlign:"center", padding:30 }}>Aucun historique</div>}
        </div>
      </div>

      {/* Modal encaissement */}
      {modal && (
        <Modal title={`💰 Encaissement — Bon #${modal.bon.id}`} onClose={() => setModal(null)}>
          <div style={{ background:C.bg, borderRadius:12, padding:"12px 16px", marginBottom:16 }}>
            <div style={{ color:"#94A3B8", fontSize:11, fontWeight:700, textTransform:"uppercase", marginBottom:8 }}>Articles</div>
            {modal.bon.articles.map(a => (
              <div key={a.id} style={{ display:"flex", justifyContent:"space-between", fontSize:12, marginBottom:5 }}>
                <span style={{ color:"#94A3B8" }}>{a.nom} × {a.qte}</span>
                <span style={{ color:C.text, fontWeight:600 }}>{fmt(a.prix*a.qte)}</span>
              </div>
            ))}
          </div>
          <div style={{ background:`${C.green}22`, border:`1px solid ${C.green}66`, borderRadius:14, padding:"12px 16px", marginBottom:16, display:"flex", justifyContent:"space-between", alignItems:"center" }}>
            <span style={{ color:"#6EE7B7", fontWeight:700 }}>TOTAL À ENCAISSER</span>
            <span style={{ color:C.green, fontSize:28, fontWeight:900 }}>{fmt(total)}</span>
          </div>
          <div style={{ color:"#94A3B8", fontSize:11, fontWeight:700, textTransform:"uppercase", marginBottom:8 }}>Mode de paiement</div>
          <div style={{ display:"flex", gap:8, marginBottom:16 }}>
            {["Espèces","Mobile","Carte"].map(m => (
              <button key={m} onClick={() => setModePai(m)}
                style={{ flex:1, padding:"9px", borderRadius:10, border:`1px solid ${modePai===m?C.green:C.border}`,
                  background:modePai===m?`${C.green}22`:"transparent", color:modePai===m?C.green:C.muted,
                  fontWeight:700, fontSize:12, cursor:"pointer" }}>
                {m==="Espèces"?"💵":m==="Mobile"?"📱":"💳"}<br/>{m}
              </button>
            ))}
          </div>
          {modePai==="Espèces" && (
            <div style={{ marginBottom:16 }}>
              <div style={{ color:"#94A3B8", fontSize:11, fontWeight:700, textTransform:"uppercase", marginBottom:6 }}>Montant reçu du client</div>
              <input type="number" value={montantRecu} onChange={e => setMontantRecu(e.target.value)} placeholder="0" autoFocus
                style={{ width:"100%", background:C.bg, border:`1px solid ${C.border}`, borderRadius:10, padding:12,
                  color:C.amber, fontSize:24, fontWeight:800, textAlign:"center", outline:"none", boxSizing:"border-box" }} />
              {montantRecu && parseFloat(montantRecu) >= total && (
                <div style={{ background:C.card, borderRadius:10, padding:"10px", marginTop:8, textAlign:"center" }}>
                  <div style={{ color:C.muted, fontSize:11 }}>Monnaie à rendre</div>
                  <div style={{ color:C.green, fontSize:22, fontWeight:800 }}>{fmt(monnaie)}</div>
                </div>
              )}
            </div>
          )}
          <div style={{ display:"flex", gap:10 }}>
            <Btn full onClick={() => setModal(null)} color={C.border}>Annuler</Btn>
            <Btn full onClick={encaisser} color={C.green} icon="✓">Valider & Envoyer au dépôt</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ─── POSTE 3 : DÉPÔT ─────────────────────────────────────────────────────────
function PosteDepot({ db, onUpdate, user, onLogout, toast$ }) {
  const [confirmModal, setConfirmModal] = useState(null);

  const bonsPaies  = db.bons.filter(b => b.statut === "paye");
  const bonsPrep   = db.bons.filter(b => b.statut === "prepare");
  const bonsTermin = db.bons.filter(b => b.statut === "termine").slice(0,15);

  const commencer = async (bon) => {
    await onUpdate({ ...db, bons:db.bons.map(b => b.id===bon.id ? {...b, statut:"prepare", magasinier:user.nom, datePrepare:nowStr()} : b) });
    toast$(`Bon #${bon.id} — préparation commencée`, "info");
  };

  const terminer = async (bon) => {
    const bonFin = { ...bon, statut:"termine", dateTermine:nowStr() };
    const newProduits = db.produits.map(p => {
      const art = bon.articles.find(a => a.id===p.id);
      return art ? { ...p, stock:Math.max(0, p.stock-art.qte) } : p;
    });
    const transaction = {
      id:bon.id, date:new Date().toISOString(), articles:bon.articles,
      sousTotal:bon.sousTotal, tva:bon.tva, total:bon.total,
      modePaiement:bon.modePaiement, caissierNom:bon.caissier,
      receptionniste:bon.receptionniste, magasinier:user.nom,
    };
    await onUpdate({ ...db,
      bons:db.bons.map(b => b.id===bon.id ? bonFin : b),
      produits:newProduits,
      transactions:[transaction, ...db.transactions],
    });
    imprimerDoc(bonFin, db.boutique, "recu_client");
    toast$(`Bon #${bon.id} terminé ! Reçu client imprimé 🎉`);
    setConfirmModal(null);
  };

  const BonCard = ({ bon, actions }) => (
    <div style={{ background:C.card, borderRadius:16, padding:18, marginBottom:12,
      border:`1px solid ${bon.statut==="paye"?`${C.blue}44`:`${C.purple}44`}` }}>
      <div style={{ display:"flex", alignItems:"flex-start", justifyContent:"space-between", marginBottom:10 }}>
        <div>
          <div style={{ color:C.text, fontWeight:800, fontSize:15 }}>Bon #{bon.id}</div>
          <div style={{ color:C.muted, fontSize:11, marginTop:2 }}>Réception: {bon.receptionniste} · Caisse: {bon.caissier}</div>
          <div style={{ color:C.muted, fontSize:11 }}>Payé le {bon.datePaiement} via {bon.modePaiement}</div>
        </div>
        <StatutBadge statut={bon.statut} />
      </div>
      <div style={{ background:C.bg, borderRadius:10, padding:"10px 14px", marginBottom:12 }}>
        <div style={{ color:C.muted, fontSize:10, fontWeight:700, textTransform:"uppercase", marginBottom:8 }}>Articles à préparer dans le dépôt</div>
        {bon.articles.map(a => (
          <div key={a.id} style={{ display:"flex", alignItems:"center", gap:10, marginBottom:8, paddingBottom:8, borderBottom:`1px solid ${C.border}` }}>
            <div style={{ background:`${C.purple}22`, color:"#A78BFA", borderRadius:8, padding:"5px 10px", fontSize:12, fontWeight:700, minWidth:44, textAlign:"center" }}>
              {a.rayon}
            </div>
            <div style={{ flex:1 }}>
              <div style={{ color:C.text, fontSize:13, fontWeight:600 }}>{a.nom}</div>
              <div style={{ color:C.muted, fontSize:10 }}>Code: {a.code}</div>
            </div>
            <div style={{ background:C.card, color:C.text, borderRadius:8, padding:"5px 12px", fontSize:14, fontWeight:800 }}>
              × {a.qte}
            </div>
          </div>
        ))}
      </div>
      <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between" }}>
        <div style={{ color:C.green, fontSize:20, fontWeight:900 }}>{fmt(bon.total)}</div>
        <div style={{ display:"flex", gap:8 }}>{actions}</div>
      </div>
    </div>
  );

  return (
    <div style={{ height:"100vh", background:C.bg, display:"flex", flexDirection:"column", fontFamily:"system-ui,sans-serif" }}>
      <Header poste="depot" user={user} boutique={db.boutique} onLogout={onLogout} />
      <div style={{ background:`${C.purple}12`, borderBottom:`1px solid ${C.purple}33`, padding:"8px 20px", flexShrink:0 }}>
        <span style={{ color:"#C4B5FD", fontSize:12 }}>
          <strong style={{ color:C.purple }}>ÉTAPE 3</strong> — Recevez les bons payés → Préparez les articles dans le dépôt → Remettez au client → Imprimez le reçu
        </span>
      </div>

      <div style={{ flex:1, display:"flex", overflow:"hidden" }}>
        {/* Payés à préparer */}
        <div style={{ flex:1, overflowY:"auto", padding:20, borderRight:`1px solid ${C.border}` }}>
          <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:14 }}>
            <div style={{ color:C.text, fontWeight:800, fontSize:14 }}>✅ Bons payés — À préparer</div>
            <div style={{ background:`${C.blue}22`, color:C.blue, borderRadius:20, padding:"4px 14px", fontWeight:800 }}>{bonsPaies.length}</div>
          </div>
          {!bonsPaies.length ? (
            <div style={{ textAlign:"center", padding:"60px 20px", color:"#334155" }}>
              <div style={{ fontSize:44, marginBottom:8 }}>📭</div>
              <div style={{ color:C.muted }}>Aucun bon payé en attente</div>
            </div>
          ) : bonsPaies.map(bon => (
            <BonCard key={bon.id} bon={bon} actions={
              <>
                <Btn onClick={() => imprimerDoc(bon, db.boutique, "bon_paiement")} color={C.border} size="sm" icon="🖨️">Bon</Btn>
                <Btn onClick={() => commencer(bon)} color={C.purple} icon="📦">Commencer préparation</Btn>
              </>
            } />
          ))}
        </div>

        {/* En préparation */}
        <div style={{ flex:1, overflowY:"auto", padding:20, borderRight:`1px solid ${C.border}` }}>
          <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:14 }}>
            <div style={{ color:C.text, fontWeight:800, fontSize:14 }}>📦 En préparation</div>
            <div style={{ background:`${C.purple}22`, color:C.purple, borderRadius:20, padding:"4px 14px", fontWeight:800 }}>{bonsPrep.length}</div>
          </div>
          {!bonsPrep.length ? (
            <div style={{ textAlign:"center", padding:"60px 20px", color:"#334155" }}>
              <div style={{ fontSize:44, marginBottom:8 }}>🔄</div>
              <div style={{ color:C.muted }}>Aucune préparation en cours</div>
            </div>
          ) : bonsPrep.map(bon => (
            <BonCard key={bon.id} bon={bon} actions={
              <Btn onClick={() => setConfirmModal(bon)} color={C.green} icon="✓">Remettre au client</Btn>
            } />
          ))}
        </div>

        {/* Terminés */}
        <div style={{ width:260, overflowY:"auto", padding:16, background:C.panel }}>
          <div style={{ color:C.text, fontWeight:700, fontSize:13, marginBottom:12 }}>🎉 Terminés</div>
          {bonsTermin.map(bon => (
            <div key={bon.id} style={{ background:C.card, borderRadius:12, padding:"12px 14px", marginBottom:8, border:`1px solid ${C.green}33` }}>
              <div style={{ display:"flex", justifyContent:"space-between", marginBottom:4 }}>
                <span style={{ color:C.text, fontWeight:700, fontSize:12 }}>#{bon.id}</span>
                <span style={{ color:C.green, fontSize:10, fontWeight:700 }}>✓ Remis</span>
              </div>
              <div style={{ color:C.green, fontWeight:700 }}>{fmt(bon.total)}</div>
              <div style={{ color:C.muted, fontSize:10, marginTop:2 }}>{bon.dateTermine}</div>
              <button onClick={() => imprimerDoc(bon, db.boutique, "recu_client")}
                style={{ marginTop:8, background:C.panel, border:"none", color:C.muted, padding:"4px 10px", borderRadius:7, cursor:"pointer", fontSize:11 }}>
                🖨️ Reçu client
              </button>
            </div>
          ))}
          {!bonsTermin.length && <div style={{ color:"#334155", textAlign:"center", padding:30 }}>Aucun bon terminé</div>}
        </div>
      </div>

      {/* Modal confirmation */}
      {confirmModal && (
        <Modal title="✓ Remettre les articles au client" onClose={() => setConfirmModal(null)}>
          <div style={{ textAlign:"center", marginBottom:20 }}>
            <div style={{ fontSize:52, marginBottom:10 }}>🎁</div>
            <div style={{ color:C.green, fontWeight:800, fontSize:17 }}>Confirmer la remise au client ?</div>
            <div style={{ color:C.muted, fontSize:13, marginTop:5 }}>Bon #{confirmModal.id} · {fmt(confirmModal.total)}</div>
          </div>
          <div style={{ background:C.bg, borderRadius:12, padding:"12px 16px", marginBottom:14 }}>
            {confirmModal.articles.map(a => (
              <div key={a.id} style={{ display:"flex", justifyContent:"space-between", fontSize:12, marginBottom:5 }}>
                <span style={{ color:"#94A3B8" }}>{a.nom}</span>
                <span style={{ color:C.text, fontWeight:600 }}>× {a.qte}</span>
              </div>
            ))}
          </div>
          <div style={{ background:`${C.amber}18`, border:`1px solid ${C.amber}55`, borderRadius:12, padding:"10px 14px", marginBottom:16, fontSize:12, color:"#FCD34D" }}>
            ⚠️ Cette action est définitive. Le stock sera mis à jour et le reçu client sera imprimé.
          </div>
          <div style={{ display:"flex", gap:10 }}>
            <Btn full onClick={() => setConfirmModal(null)} color={C.border}>Retour</Btn>
            <Btn full onClick={() => terminer(confirmModal)} color={C.green} icon="✓">Confirmer & Imprimer reçu</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ─── ADMIN ────────────────────────────────────────────────────────────────────
function Admin({ db, onUpdate, user, onLogout, toast$ }) {
  const [tab, setTab] = useState("dashboard");
  const [modal, setModal] = useState(null);
  const [formP, setFormP] = useState({ nom:"", prix:"", stock:"", categorie:"Alimentation", code:"", rayon:"" });
  const fileRef = useRef();

  const bonsActifs = db.bons.filter(b => !["termine","annule"].includes(b.statut));
  const caTotal = db.transactions.reduce((s,t) => s+t.total, 0);
  const FLOW = [
    { statut:"attente_paiement", label:"Attente caisse", color:C.amber, icon:"⏳" },
    { statut:"paye",             label:"Payé → Dépôt",   color:C.blue,  icon:"✅" },
    { statut:"prepare",          label:"En préparation", color:C.purple, icon:"📦" },
    { statut:"termine",          label:"Terminés",       color:C.green,  icon:"🎉" },
  ];

  // Import Excel produits
  const importExcel = (e) => {
    const file = e.target.files[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = async (ev) => {
      try {
        const XLSX = await import("https://cdn.sheetjs.com/xlsx-0.20.1/package/xlsx.mjs");
        const wb = XLSX.read(ev.target.result, { type:"array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws);
        const imported = rows.map(r => ({
          id:"p-"+uid(),
          nom: (r["Nom"]||r["nom"]||r["Produit"]||"").toString().trim(),
          prix: parseFloat(r["Prix"]||r["prix"]||0),
          stock: parseInt(r["Stock"]||r["stock"]||0),
          categorie: (r["Catégorie"]||r["categorie"]||r["Categorie"]||"Divers").toString().trim(),
          code: (r["Code"]||r["code"]||r["Référence"]||uid()).toString().trim(),
          rayon: (r["Rayon"]||r["rayon"]||"Z1").toString().trim(),
        })).filter(p => p.nom);
        const existCodes = db.produits.map(p => p.code);
        const nouveaux = imported.filter(p => !existCodes.includes(p.code));
        await onUpdate({ ...db, produits:[...db.produits, ...nouveaux] });
        toast$(`${nouveaux.length} produit(s) importé(s) sur ${imported.length} dans le fichier !`);
      } catch(err) {
        toast$("Erreur import : vérifiez le format du fichier", "error");
      }
      e.target.value = "";
    };
    reader.readAsArrayBuffer(file);
  };

  // Export Excel produits
  const exportExcel = async () => {
    const XLSX = await import("https://cdn.sheetjs.com/xlsx-0.20.1/package/xlsx.mjs");
    const rows = db.produits.map(p => ({ Nom:p.nom, Prix:p.prix, Stock:p.stock, Catégorie:p.categorie, Code:p.code, Rayon:p.rayon }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Produits");
    XLSX.writeFile(wb, `LeMeilleur_Produits_${new Date().toLocaleDateString("fr-FR").replace(/\//g,"-")}.xlsx`);
    toast$("Fichier Excel téléchargé !");
  };

  const addProd = async () => {
    if (!formP.nom||!formP.prix||!formP.code) { toast$("Nom, prix et code requis","error"); return; }
    if (db.produits.find(p=>p.code===formP.code)) { toast$("Code déjà utilisé","error"); return; }
    await onUpdate({ ...db, produits:[...db.produits,{...formP,id:"p-"+uid(),prix:parseFloat(formP.prix),stock:parseInt(formP.stock||0)}] });
    setFormP({nom:"",prix:"",stock:"",categorie:"Alimentation",code:"",rayon:""});
    toast$("Produit ajouté !"); setModal(null);
  };
  const delProd = async (id) => { await onUpdate({...db,produits:db.produits.filter(p=>p.id!==id)}); toast$("Supprimé","info"); };
  const modStock = async (id,d) => { await onUpdate({...db,produits:db.produits.map(p=>p.id===id?{...p,stock:Math.max(0,p.stock+d)}:p)}); };

  const tabs = [["dashboard","📊 Tableau de bord"],["produits","📦 Produits"],["bons","📋 Bons actifs"],["transactions","🧾 Ventes"],["parametres","⚙️ Paramètres"]];

  return (
    <div style={{ height:"100vh", background:C.bg, display:"flex", flexDirection:"column", fontFamily:"system-ui,sans-serif" }}>
      <Header poste="admin" user={user} boutique={db.boutique} onLogout={onLogout} />
      {/* Tabs */}
      <div style={{ background:C.panel, borderBottom:`1px solid ${C.border}`, padding:"0 20px", display:"flex", gap:4, flexShrink:0 }}>
        {tabs.map(([k,l]) => (
          <button key={k} onClick={() => setTab(k)}
            style={{ padding:"12px 16px", border:"none", background:"transparent", fontSize:12, fontWeight:700, cursor:"pointer",
              color:tab===k?C.goldLight:C.muted, borderBottom:`2px solid ${tab===k?C.gold:"transparent"}` }}>
            {l}
          </button>
        ))}
      </div>

      <div style={{ flex:1, overflowY:"auto", padding:24 }}>

        {/* Dashboard */}
        {tab==="dashboard" && (
          <div>
            <div style={{ background:C.card, borderRadius:18, padding:20, marginBottom:20 }}>
              <div style={{ color:C.text, fontWeight:800, fontSize:15, marginBottom:14 }}>🔄 Flux des bons en temps réel</div>
              <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:12 }}>
                {FLOW.map(({statut,label,color,icon}) => {
                  const n = db.bons.filter(b=>b.statut===statut).length;
                  return (
                    <div key={statut} style={{ background:C.bg, borderRadius:14, padding:18, border:`1px solid ${color}33`, textAlign:"center" }}>
                      <div style={{ fontSize:28, marginBottom:6 }}>{icon}</div>
                      <div style={{ color, fontSize:30, fontWeight:900 }}>{n}</div>
                      <div style={{ color:C.muted, fontSize:11, marginTop:4 }}>{label}</div>
                    </div>
                  );
                })}
              </div>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:12 }}>
              {[
                {l:"CA Total enregistré",v:fmt(caTotal),i:"💰",c:C.green},
                {l:"Bons actifs en cours",v:bonsActifs.length,i:"📋",c:C.amber},
                {l:"Ventes finalisées",v:db.transactions.length,i:"✅",c:C.blue},
              ].map(({l,v,i,c}) => (
                <div key={l} style={{ background:C.card, borderRadius:14, padding:18, border:`1px solid ${c}33` }}>
                  <div style={{ fontSize:26, marginBottom:6 }}>{i}</div>
                  <div style={{ color:c, fontSize:24, fontWeight:900 }}>{v}</div>
                  <div style={{ color:C.muted, fontSize:12, marginTop:3 }}>{l}</div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Produits */}
        {tab==="produits" && (
          <div>
            <div style={{ display:"flex", gap:10, marginBottom:16, flexWrap:"wrap" }}>
              <Btn onClick={() => setModal("prod")} color={C.green} icon="➕">Nouveau produit</Btn>
              <Btn onClick={exportExcel} color={C.blue} icon="⬇️">Exporter Excel</Btn>
              <Btn onClick={() => fileRef.current.click()} color={C.purple} icon="⬆️">Importer Excel</Btn>
              <input ref={fileRef} type="file" accept=".xlsx,.xls" onChange={importExcel} style={{ display:"none" }} />
              <div style={{ marginLeft:"auto", color:C.muted, fontSize:12, alignSelf:"center" }}>{db.produits.length} produit(s)</div>
            </div>
            {/* Modèle import */}
            <div style={{ background:`${C.amber}12`, border:`1px solid ${C.amber}33`, borderRadius:12, padding:"10px 16px", marginBottom:16, fontSize:12, color:"#FCD34D" }}>
              📋 Colonnes attendues pour l'import Excel : <code style={{ background:"#0A0F1E", padding:"1px 6px", borderRadius:4 }}>Nom | Prix | Stock | Catégorie | Code | Rayon</code>
            </div>
            <div style={{ background:C.card, borderRadius:16, overflow:"hidden" }}>
              <table style={{ width:"100%", borderCollapse:"collapse" }}>
                <thead><tr style={{ background:C.bg }}>
                  {["Code","Produit","Catégorie","Prix","Rayon","Stock","Actions"].map(h =>
                    <th key={h} style={{ padding:"11px 14px", textAlign:"left", color:C.muted, fontSize:11, fontWeight:700, textTransform:"uppercase" }}>{h}</th>
                  )}
                </tr></thead>
                <tbody>
                  {db.produits.map(p => (
                    <tr key={p.id} style={{ borderBottom:`1px solid ${C.border}` }}>
                      <td style={{ padding:"10px 14px", color:C.muted, fontSize:12, fontFamily:"monospace" }}>{p.code}</td>
                      <td style={{ padding:"10px 14px", color:C.text, fontWeight:600, fontSize:13 }}>{p.nom}</td>
                      <td style={{ padding:"10px 14px", color:C.muted, fontSize:12 }}>{p.categorie}</td>
                      <td style={{ padding:"10px 14px", color:C.green, fontWeight:700 }}>{fmt(p.prix)}</td>
                      <td style={{ padding:"10px 14px", color:C.purple, fontWeight:700, fontSize:12 }}>{p.rayon}</td>
                      <td style={{ padding:"10px 14px" }}>
                        <div style={{ display:"flex", alignItems:"center", gap:6 }}>
                          <button onClick={() => modStock(p.id,-1)} style={{ background:`${C.red}22`, border:"none", color:C.red, width:24, height:24, borderRadius:6, cursor:"pointer", fontWeight:700 }}>−</button>
                          <span style={{ color:p.stock<10?C.amber:C.text, fontWeight:700, minWidth:30, textAlign:"center" }}>{p.stock}</span>
                          <button onClick={() => modStock(p.id,10)} style={{ background:`${C.green}22`, border:"none", color:C.green, width:24, height:24, borderRadius:6, cursor:"pointer", fontWeight:700 }}>+</button>
                          {p.stock<10 && <span style={{ background:`${C.amber}22`, color:C.amber, fontSize:9, fontWeight:700, padding:"2px 5px", borderRadius:4 }}>BAS</span>}
                        </div>
                      </td>
                      <td style={{ padding:"10px 14px" }}><Btn onClick={() => delProd(p.id)} color={C.red} size="sm">✕</Btn></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* Bons actifs */}
        {tab==="bons" && (
          <div>
            <div style={{ color:C.text, fontWeight:800, fontSize:15, marginBottom:16 }}>📋 Tous les bons actifs ({bonsActifs.length})</div>
            {!bonsActifs.length ? (
              <div style={{ textAlign:"center", padding:48, color:C.muted }}>
                <div style={{ fontSize:40, marginBottom:8 }}>✅</div>Aucun bon actif en ce moment
              </div>
            ) : (
              <div style={{ background:C.card, borderRadius:16, overflow:"hidden" }}>
                <table style={{ width:"100%", borderCollapse:"collapse" }}>
                  <thead><tr style={{ background:C.bg }}>
                    {["Bon #","Créé par","Articles","Total","Caissier","Statut","Doc"].map(h =>
                      <th key={h} style={{ padding:"11px 14px", textAlign:"left", color:C.muted, fontSize:11, fontWeight:700, textTransform:"uppercase" }}>{h}</th>
                    )}
                  </tr></thead>
                  <tbody>
                    {bonsActifs.map(b => (
                      <tr key={b.id} style={{ borderBottom:`1px solid ${C.border}` }}>
                        <td style={{ padding:"10px 14px", color:C.text, fontWeight:700 }}>#{b.id}</td>
                        <td style={{ padding:"10px 14px", fontSize:12, color:"#94A3B8" }}>{b.receptionniste}</td>
                        <td style={{ padding:"10px 14px", fontSize:12 }}>{b.articles.length}</td>
                        <td style={{ padding:"10px 14px", color:C.green, fontWeight:700 }}>{fmt(b.total)}</td>
                        <td style={{ padding:"10px 14px", fontSize:12, color:C.muted }}>{b.caissier||"—"}</td>
                        <td style={{ padding:"10px 14px" }}><StatutBadge statut={b.statut} /></td>
                        <td style={{ padding:"10px 14px" }}>
                          <button onClick={() => imprimerDoc(b, db.boutique, "bon_commande")}
                            style={{ background:C.panel, border:"none", color:C.muted, padding:"4px 10px", borderRadius:7, cursor:"pointer", fontSize:11 }}>
                            🖨️
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}

        {/* Transactions */}
        {tab==="transactions" && (
          <div>
            <div style={{ color:C.text, fontWeight:800, fontSize:15, marginBottom:16 }}>🧾 Historique des ventes ({db.transactions.length})</div>
            <div style={{ background:C.card, borderRadius:16, overflow:"hidden" }}>
              <table style={{ width:"100%", borderCollapse:"collapse" }}>
                <thead><tr style={{ background:C.bg }}>
                  {["#","Réception","Caissier","Magasinier","Articles","Total","Mode","Reçu"].map(h =>
                    <th key={h} style={{ padding:"11px 14px", textAlign:"left", color:C.muted, fontSize:11, fontWeight:700, textTransform:"uppercase" }}>{h}</th>
                  )}
                </tr></thead>
                <tbody>
                  {db.transactions.map(t => (
                    <tr key={t.id} style={{ borderBottom:`1px solid ${C.border}` }}>
                      <td style={{ padding:"10px 14px", color:C.text, fontWeight:700, fontSize:11 }}>#{t.id}</td>
                      <td style={{ padding:"10px 14px", fontSize:11, color:"#94A3B8" }}>{t.receptionniste}</td>
                      <td style={{ padding:"10px 14px", fontSize:11, color:"#94A3B8" }}>{t.caissierNom}</td>
                      <td style={{ padding:"10px 14px", fontSize:11, color:"#94A3B8" }}>{t.magasinier}</td>
                      <td style={{ padding:"10px 14px", fontSize:11 }}>{t.articles.length} art.</td>
                      <td style={{ padding:"10px 14px", color:C.green, fontWeight:800 }}>{fmt(t.total)}</td>
                      <td style={{ padding:"10px 14px", fontSize:11 }}>{t.modePaiement}</td>
                      <td style={{ padding:"10px 14px" }}>
                        <button onClick={() => imprimerDoc({...t, dateCreation:new Date(t.date).toLocaleString("fr-FR"), receptionniste:t.receptionniste, caissier:t.caissierNom, tauxTVA:db.boutique.tauxTVA, dateTermine:new Date(t.date).toLocaleString("fr-FR")}, db.boutique, "recu_client")}
                          style={{ background:C.panel, border:"none", color:C.muted, padding:"4px 10px", borderRadius:7, cursor:"pointer", fontSize:11 }}>
                          🖨️ Reçu
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {!db.transactions.length && <div style={{ textAlign:"center", padding:48, color:C.muted }}>Aucune vente finalisée</div>}
            </div>
          </div>
        )}

        {/* Paramètres */}
        {tab==="parametres" && <ParamAdmin db={db} onUpdate={onUpdate} toast$={toast$} />}
      </div>

      {/* Modal produit */}
      {modal==="prod" && (
        <Modal title="Nouveau produit" onClose={() => setModal(null)}>
          <Inp label="Nom du produit *" value={formP.nom} onChange={v=>setFormP(f=>({...f,nom:v}))} required />
          <Inp label="Code / Référence *" value={formP.code} onChange={v=>setFormP(f=>({...f,code:v}))} placeholder="RIZ001" required />
          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
            <Inp label="Prix (FC) *" type="number" value={formP.prix} onChange={v=>setFormP(f=>({...f,prix:v}))} required />
            <Inp label="Stock initial" type="number" value={formP.stock} onChange={v=>setFormP(f=>({...f,stock:v}))} />
          </div>
          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
            <Inp label="Rayon" value={formP.rayon} onChange={v=>setFormP(f=>({...f,rayon:v}))} placeholder="A1" />
            <div>
              <div style={{ color:"#94A3B8", fontSize:11, fontWeight:700, textTransform:"uppercase", marginBottom:5 }}>Catégorie</div>
              <select value={formP.categorie} onChange={e=>setFormP(f=>({...f,categorie:e.target.value}))}
                style={{ width:"100%", background:C.bg, border:`1px solid ${C.border}`, borderRadius:10, padding:"10px 14px", color:C.text, fontSize:13, outline:"none" }}>
                {db.categories.map(c=><option key={c}>{c}</option>)}
              </select>
            </div>
          </div>
          <div style={{ display:"flex", gap:10, marginTop:8 }}>
            <Btn full onClick={() => setModal(null)} color={C.border}>Annuler</Btn>
            <Btn full onClick={addProd} color={C.green}>Ajouter</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

function ParamAdmin({ db, onUpdate, toast$ }) {
  const [nom, setNom] = useState(db.boutique.nom);
  const [adresse, setAdresse] = useState(db.boutique.adresse||"");
  const [tel, setTel] = useState(db.boutique.tel||"");
  const [slogan, setSlogan] = useState(db.boutique.slogan||"");
  const [tva, setTva] = useState(db.boutique.tauxTVA);

  const save = async () => {
    await onUpdate({ ...db, boutique:{ ...db.boutique, nom, adresse, tel, slogan, tauxTVA:parseFloat(tva) } });
    toast$("Paramètres sauvegardés !");
  };

  const resetData = async () => {
    if (window.confirm("⚠️ Réinitialiser TOUTES les données ? Cette action est irréversible.")) {
      localStorage.removeItem(DB_KEY);
      window.location.reload();
    }
  };

  return (
    <div style={{ maxWidth:520 }}>
      <div style={{ background:C.card, borderRadius:16, padding:20, marginBottom:16 }}>
        <div style={{ color:C.text, fontWeight:700, fontSize:14, marginBottom:14 }}>🏪 Informations du magasin</div>
        <Inp label="Nom du magasin" value={nom} onChange={setNom} />
        <Inp label="Slogan" value={slogan} onChange={setSlogan} placeholder="Le meilleur choix…" />
        <Inp label="Adresse" value={adresse} onChange={setAdresse} />
        <Inp label="Téléphone" value={tel} onChange={setTel} />
        <Inp label="Taux TVA (%)" type="number" value={tva} onChange={setTva} />
        <Btn full onClick={save} color={C.gold} style={{ marginTop:4 }}>💾 Enregistrer</Btn>
      </div>
      <div style={{ background:C.card, borderRadius:16, padding:20 }}>
        <div style={{ color:C.red, fontWeight:700, fontSize:14, marginBottom:10 }}>⚠️ Zone de danger</div>
        <p style={{ color:C.muted, fontSize:13, marginBottom:12 }}>Réinitialise toutes les données (produits, ventes, bons). À utiliser uniquement pour repartir à zéro.</p>
        <Btn onClick={resetData} color={C.red}>Réinitialiser toutes les données</Btn>
      </div>
    </div>
  );
}

// ─── ROOT ─────────────────────────────────────────────────────────────────────
export default function App() {
  const [db, setDb] = useState(null);
  const [user, setUser] = useState(null);
  const [toast, setToast] = useState(null);

  useEffect(() => {
    const d = loadDB();
    setDb(d || SEED);
  }, []);

  const updateDb = useCallback((nd) => { setDb(nd); saveDB(nd); }, []);
  const toast$ = (msg, type="success") => setToast({ msg, type });

  if (!db) return (
    <div style={{ height:"100vh", background:C.bg, display:"flex", alignItems:"center", justifyContent:"center" }}>
      <div style={{ textAlign:"center" }}>
        <div style={{ fontSize:52, marginBottom:12 }}>🏪</div>
        <div style={{ color:C.goldLight, fontWeight:900, fontSize:20 }}>LE MEILLEUR</div>
        <div style={{ color:C.muted, fontSize:13, marginTop:6 }}>Chargement…</div>
      </div>
    </div>
  );

  const props = { db, onUpdate:updateDb, user, onLogout:() => setUser(null), toast$ };

  return (
    <>
      {!user && <Login postes={db.postes} boutique={db.boutique} onLogin={setUser} />}
      {user?.poste === "reception" && <PosteReception {...props} />}
      {user?.poste === "caisse"    && <PosteCaisse    {...props} />}
      {user?.poste === "depot"     && <PosteDepot     {...props} />}
      {user?.poste === "admin"     && <Admin          {...props} />}
      {toast && <Toast msg={toast.msg} type={toast.type} onClose={() => setToast(null)} />}
    </>
  );
}
