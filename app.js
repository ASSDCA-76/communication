/* Communication — ASSDCA
   Application web du service communication : données dans un dossier SharePoint (Microsoft Graph) ou,
   sans configuration, en mode démonstration dans le navigateur. */
(function () {
'use strict';

const CFG = window.APP_CONFIG || {};
const DEMO = !CFG.clientId;
const SCOPES = ['User.Read', 'Files.ReadWrite.All'];
const APP_VERSION = 36.5;
const DATA_FILE = 'communication.json';

/* ---------- Référentiels ---------- */
const CANAUX = {
  facebook: ['Facebook', 'f', '#1877F2', 63206],
  instagram: ['Instagram', 'ig', '#C13584', 2200],
  tiktok: ['TikTok', 'tt', '#111111', 2200],
  linkedin: ['LinkedIn', 'in', '#0A66C2', 3000],
  site: ['Site web', 'www', '#1C1C68', 0],
  email: ['E-mail', '@', '#0F766E', 0],
  presse: ['Presse', 'P', '#475467', 0],
  radio: ['Radio', 'R', '#B54708', 0],
  affiche: ['Affiche', 'A', '#6941C6', 0]
};
const PSTAT = {
  idee: ['Idée', '#475467', '#F2F4F7'],
  redac: ['En rédaction', '#1D4ED8', '#E6EEFC'],
  revoir: ['À revoir', '#B42318', '#FDECEA'],
  valid: ['À valider', '#B54708', '#FEF0E1'],
  prog: ['Programmée', '#6941C6', '#F4EBFF'],
  pub: ['Publiée', '#067647', '#E3F4EA']
};
const DSTAT = { nouvelle: ['Nouvelle', '#B42318', '#FDECEA'], encours: ['En cours', '#1D4ED8', '#E6EEFC'], livree: ['Livrée', '#067647', '#E3F4EA'], refusee: ['Refusée', '#475467', '#F2F4F7'] };
const DEPSTAT = { devis: ['Devis', '#475467', '#F2F4F7'], commande: ['Commandé', '#1D4ED8', '#E6EEFC'], facture: ['Facturé', '#B54708', '#FEF0E1'], paye: ['Payé', '#067647', '#E3F4EA'] };
const DROITS = { ok: ['Droits OK', '#067647', '#E3F4EA'], mineurs: ['Mineurs : autorisations à vérifier', '#B54708', '#FEF0E1'], averifier: ['Droits à vérifier', '#B42318', '#FDECEA'] };
const CHECKS = [['charte', 'Charte graphique respectée'], ['infos', 'Adresse, date et horaires indiqués'], ['droits', 'Droit à l\'image vérifié (mineurs compris)'], ['donnees', 'Aucune donnée de bénéficiaire ou de victime'], ['relu', 'Relu par une deuxième personne']];
const NL_SECTIONS = ['Le mot du président', 'Actualités par activité', 'DPS à venir et besoins en renforts', 'Bienvenue aux nouveaux bénévoles', 'Formations', 'Date à retenir', 'Appel à l\'action'];
const TYPES_MEDIA = { photo: 'Photo', video: 'Vidéo', logo: 'Logo', visuel: 'Visuel', document: 'Document' };
const GABARITS = {
  post: ['Publication réseaux sociaux', 'Accroche (une ligne)\n\nCorps : 3 à 5 lignes concrètes.\n\nAppel à l\'action.\n📍 Adresse · horaires\n#Dieppe #ASSDCA'],
  communique: ['Communiqué de presse', 'TITRE\n\nChapô : l\'essentiel en deux phrases.\n\nQui, quoi, où, quand, pourquoi.\n\n« Citation du président. »\n\nÀ propos de l\'ASSDCA : association de sauvetage et de secourisme Dieppe Côte d\'Albâtre, agréée sécurité civile. Secourir, Aider, Protéger.\n\nContact presse :'],
  radio: ['Spot radio 30 s', 'Une seule information principale, environ 75 mots.\n\n…\n\nASSDCA, Secourir, Aider, Protéger. Toutes les infos sur assdca.fr'],
  tiktok: ['Vidéo courte (TikTok)', 'Accroche : …\n\nScript (20 secondes) :\n0-3 s : …\n3-15 s : …\n15-20 s : appel à l\'action']
};
const DEF_POSTES = [['impression', 'Impression', 'affiches, flyers, kakémonos'], ['pub', 'Publicité en ligne', 'publications sponsorisées'], ['outils', 'Outils et abonnements', 'Canva, hébergement du site'], ['photo', 'Photo et vidéo', 'reportages, montage'], ['objets', 'Objets et tenues', 'goodies, polos marqués'], ['presse', 'Presse et annonces', 'annonces payantes'], ['evenements', 'Événements', 'stands, salons, inaugurations']];
const DEF_MARQUES = [
  ['assdca', 'ASSDCA', '#1C1C68', '#E8E8F3', 'Sobre, factuel, valorisant pour les bénévoles et les partenaires.'],
  ['solidaires', 'Les Solidaires', '#0F766E', '#E0F2F1', 'Chaleureux, local, concret : arrivages, prix, horaires, appel à l\'action clair.'],
  ['cadets', 'Les Cadets de l\'ASSDCA', '#B54708', '#FEF0E1', 'Rassurant pour les parents, motivant pour les jeunes. Nom toujours écrit en entier.'],
  ['geosecours', 'Geosecours', '#B42318', '#FDECEA', 'Clair et pratique.']
];
const MOIS = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];
const MOIS_L = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
const JOURS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];

/* ---------- Icônes ---------- */
const ICON = {
  grid: '<rect x="3" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="3" width="7" height="7" rx="1.5"/><rect x="3" y="14" width="7" height="7" rx="1.5"/><rect x="14" y="14" width="7" height="7" rx="1.5"/>',
  check: '<path d="M9 11l3 3 8-8"/><path d="M20 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/>',
  cal: '<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
  users: '<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75"/>',
  file: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h6"/>',
  search: '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3"/>',
  cloud: '<path d="M18 10h-1.26A8 8 0 1 0 9 20h9a5 5 0 0 0 0-10z"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
  storm: '<path d="M19 16.9A5 5 0 0 0 18 7h-1.26a8 8 0 1 0-11.62 9"/><path d="M13 11l-4 6h6l-4 6"/>',
  folder: '<path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  alert: '<circle cx="12" cy="12" r="10"/><path d="M12 8v4M12 16h.01"/>',
  home: '<path d="M3 11l9-8 9 8"/><path d="M5 10v10h14V10"/>',
  present: '<rect x="2" y="3" width="20" height="14" rx="2"/><path d="M8 21h8M12 17v4"/>',
  left: '<path d="M15 18l-6-6 6-6"/>',
  right: '<path d="M9 18l6-6-6-6"/>',
  arrow: '<path d="M5 12h14M13 6l6 6-6 6"/>',
  clock: '<circle cx="12" cy="12" r="10"/><path d="M12 6v6l4 2"/>',
  layers: '<path d="M12 2L2 7l10 5 10-5-10-5z"/><path d="M2 17l10 5 10-5M2 12l10 5 10-5"/>',
  edit: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/>',
  back: '<path d="M15 18l-6-6 6-6"/>',
  upload: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M17 8l-5-5-5 5M12 3v12"/>',
  print: '<path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>',
  settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06A1.65 1.65 0 0 0 4.68 15a1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06A1.65 1.65 0 0 0 9 4.68a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06A1.65 1.65 0 0 0 19.4 9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/>',
  chat: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
  phone: '<path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 19.5 19.5 0 0 1-6-6A19.8 19.8 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1.9.4 1.8.7 2.7a2 2 0 0 1-.5 2.1L8 9.8a16 16 0 0 0 6 6l1.3-1.3a2 2 0 0 1 2.1-.4c.9.3 1.8.6 2.7.7a2 2 0 0 1 1.7 2z"/>',
  mail: '<rect x="2" y="4" width="20" height="16" rx="2"/><path d="M22 6l-10 7L2 6"/>',
  down: '<path d="M12 3v12M7 10l5 5 5-5M5 21h14"/>',
  video: '<path d="M15 10l4.55-2.28A1 1 0 0 1 21 8.62v6.76a1 1 0 0 1-1.45.9L15 14M5 18h8a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2H5a2 2 0 0 0-2-2v8a2 2 0 0 0 2 2z"/>',
  pin: '<path d="M21 10c0 7-9 13-9 13S3 17 3 10a9 9 0 0 1 18 0z"/><circle cx="12" cy="10" r="3"/>',
  chev: '<path d="M6 9l6 6 6-6"/>',
  logout: '<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><path d="M16 17l5-5-5-5M21 12H9"/>',
  refresh: '<path d="M23 4v6h-6M1 20v-6h6"/><path d="M3.5 9a9 9 0 0 1 14.9-3.4L23 10M1 14l4.6 4.4A9 9 0 0 0 20.5 15"/>',
  send: '<path d="M22 2L11 13"/><path d="M22 2l-7 20-4-9-9-4z"/>',
  inbox: '<path d="M22 12h-6l-2 3h-4l-2-3H2"/><path d="M5.45 5.11L2 12v6a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2v-6l-3.45-6.89A2 2 0 0 0 16.76 4H7.24a2 2 0 0 0-1.79 1.11z"/>',
  image: '<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="M21 15l-5-5L5 21"/>',
  flag: '<path d="M4 15s1-1 4-1 5 2 8 2 4-1 4-1V3s-1 1-4 1-5-2-8-2-4 1-4 1z"/><path d="M4 22v-7"/>',
  news: '<path d="M4 22h16a2 2 0 0 0 2-2V4a2 2 0 0 0-2-2H8a2 2 0 0 0-2 2v16a2 2 0 0 1-2 2zm0 0a2 2 0 0 1-2-2v-9c0-1.1.9-2 2-2h2"/><path d="M18 14h-8M15 18h-5M10 6h8v4h-8z"/>',
  chart: '<path d="M18 20V10M12 20V4M6 20v-6"/>',
  euro: '<path d="M18 7a7 7 0 1 0 0 10"/><path d="M4 10h10M4 14h10"/>',
  palette: '<circle cx="13.5" cy="6.5" r="1"/><circle cx="17.5" cy="10.5" r="1"/><circle cx="8.5" cy="7.5" r="1"/><circle cx="6.5" cy="12.5" r="1"/><path d="M12 2a10 10 0 0 0 0 20c.9 0 1.5-.7 1.5-1.5 0-.4-.1-.8-.4-1-.3-.3-.4-.6-.4-1 0-.8.7-1.5 1.5-1.5H16a6 6 0 0 0 6-6c0-5-4.5-9-10-9z"/>',
  radio: '<circle cx="12" cy="12" r="2"/><path d="M16.2 7.8a6 6 0 0 1 0 8.5M7.8 16.2a6 6 0 0 1 0-8.5M19 5a10 10 0 0 1 0 14M5 19A10 10 0 0 1 5 5"/>',
  tag: '<path d="M20.6 13.4l-7.2 7.2a2 2 0 0 1-2.8 0L2 12V2h10l8.6 8.6a2 2 0 0 1 0 2.8z"/><circle cx="7" cy="7" r="1"/>',
  download: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M7 10l5 5 5-5M12 15V3"/>',
  copy: '<rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>',
  link: '<path d="M10 13a5 5 0 0 0 7.5.5l3-3a5 5 0 0 0-7-7l-1.7 1.7"/><path d="M14 11a5 5 0 0 0-7.5-.5l-3 3a5 5 0 0 0 7 7l1.7-1.7"/>',
  spark: '<path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9z"/><path d="M19 15.5l.8 2 .2.2 2 .8-2 .8-.2.2-.8 2-.8-2-.2-.2-2-.8 2-.8.2-.2z"/>',
  eye: '<path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/>'
};
const ic = (n, s = 18, c = 'currentColor') => `<svg class="i" width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="${c}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICON[n]}</svg>`;

/* ---------- Utilitaires ---------- */
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4);
const pad = n => String(n).padStart(2, '0');
const isoDay = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const today = () => isoDay(new Date());
const parseD = s => { if (!s) return null; const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const fmtD = s => { const d = parseD(s); return d ? `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()}` : ''; };
const fmtDs = s => { const d = parseD(s); return d ? `${pad(d.getDate())}/${pad(d.getMonth() + 1)}` : ''; };
const fmtLong = s => { const d = parseD(s); return d ? `${JOURS[d.getDay()]} ${d.getDate() === 1 ? '1er' : d.getDate()} ${MOIS_L[d.getMonth()]} ${d.getFullYear()}` : ''; };
const days = (a, b) => Math.round((parseD(b) - parseD(a)) / 864e5);
const addDays = (s, n) => { const d = parseD(s); d.setDate(d.getDate() + n); return isoDay(d); };
const eur = n => (Number(n) || 0).toLocaleString('fr-FR', { maximumFractionDigits: 0 }) + ' €';
const initials = n => String(n || '?').split(/[\s-]+/).filter(Boolean).slice(0, 2).map(w => w[0].toUpperCase()).join('');
const slug = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^\w\s-]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60);
const clone = o => JSON.parse(JSON.stringify(o));
const byDate = k => (a, b) => (a[k] || '9999').localeCompare(b[k] || '9999');
function toast(msg, err) {
  const t = document.getElementById('toast');
  t.textContent = msg; t.className = 'on' + (err ? ' err' : '');
  clearTimeout(toast._t); toast._t = setTimeout(() => { t.className = ''; }, err ? Math.max(5000, String(msg).length * 70) : 2600);
}

/* ---------- Stockage : mode démonstration ---------- */
const DemoStore = {
  label: 'Mode démonstration',
  KEY: 'assdca_com_demo',
  db() { try { return JSON.parse(localStorage.getItem(this.KEY)) || {}; } catch (e) { return {}; } },
  put(db) { localStorage.setItem(this.KEY, JSON.stringify(db)); },
  async init() { return { nom: 'Utilisateur démo', email: 'demo@assdca.local' }; },
  async getData() { const db = this.db(); return db.data ? { data: db.data, etag: db.etag } : { data: null, etag: null }; },
  async saveData(data, etag) {
    const db = this.db();
    if (db.etag && etag && db.etag !== etag) throw { code: 412 };
    db.data = data; db.etag = 'e' + uid(); this.put(db); return db.etag;
  },
  async upload(sub, file) {
    const url = await new Promise(res => {
      if (!/^image\//.test(file.type)) return res('');
      const r = new FileReader();
      r.onload = () => {
        const img = new Image();
        img.onload = () => { const c = document.createElement('canvas'); const k = Math.min(1, 480 / Math.max(img.width, img.height)); c.width = img.width * k; c.height = img.height * k; c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); res(c.toDataURL('image/jpeg', 0.7)); };
        img.onerror = () => res(''); img.src = r.result;
      };
      r.readAsDataURL(file);
    });
    return { itemId: 'd' + uid(), name: file.name, webUrl: url, thumb: url, size: file.size, mime: file.type };
  },
  async thumb(m) { return m.thumb || ''; },
  async direct(m) { return m.webUrl && m.webUrl.startsWith('data:') ? m.webUrl : ''; },
  async grand(m) { return m.thumb || ''; },
  async listProjets() { return [{ id: 'demo1', nom: '2026-001 Ecole de secourisme' }, { id: 'demo2', nom: '2026-002 Ressourcerie d\'Envermeu' }]; },
  async sendMail(to, subject, html, pj) { DemoStore.sent = (DemoStore.sent || []).concat([to]); if (pj) try { localStorage.setItem('assdca_com_mail', JSON.stringify({ to, subject, html, pj })); } catch (e) { /* trop lourd pour l'essai */ } },
  async blob(m) { if (!m.webUrl || !m.webUrl.startsWith('data:')) return null; return (await fetch(m.webUrl)).blob(); },
  async remove() { /* rien en démonstration */ },
  async listAccess() { const db = this.db(); return db.acc || [{ id: 'own', roles: ['owner'], nom: 'Utilisateur démo', email: 'demo@assdca.local', type: 'user' }]; },
  async grantAccess(email, role) { const db = this.db(); db.acc = (db.acc || [{ id: 'own', roles: ['owner'], nom: 'Utilisateur démo', email: 'demo@assdca.local', type: 'user' }]).filter(a => a.email !== email); db.acc.push({ id: 'a' + uid(), roles: [role], nom: email, email, type: 'user' }); this.put(db); },
  async setRole(id, role) { const db = this.db(); const a = (db.acc || []).find(x => x.id === id); if (a) a.roles = [role]; this.put(db); },
  async revoke(id) { const db = this.db(); db.acc = (db.acc || []).filter(x => x.id !== id); this.put(db); },
  async relay(etag) { const t = localStorage.getItem('assdca_com_relais'); if (!t) return null; const r = JSON.parse(t); return r.date === etag ? { etag } : { etag: r.date, data: r }; },
  async relayAccess() { /* rien en démonstration */ },
  envois() { try { return JSON.parse(localStorage.getItem('assdca_com_envois')) || {}; } catch (e) { return {}; } },
  async relayPut(chemin, corps) { const e = this.envois(); e[chemin] = typeof corps === 'string' ? corps : `image ${corps.type} ${corps.size}`; localStorage.setItem('assdca_com_envois', JSON.stringify(e)); },
  async relayRegles() { const t = this.envois()['regles.json']; return t ? { texte: t, par: S.user.email } : null; },
  async relaySuivi() { const t = localStorage.getItem('assdca_com_suivi'); return t ? { etag: t.length + '', data: JSON.parse(t) } : null; },
  async relayOuvert() { return localStorage.getItem('assdca_com_relaisok') === '1'; },
  async relayOuvrir() { localStorage.setItem('assdca_com_relaisok', '1'); },
  async getPhoto() { return null; },
  async searchUsers(q) { return (S.data ? S.data.personnes : []).filter(p => p.nom.toLowerCase().includes(q.toLowerCase())).map(p => ({ nom: p.nom, email: p.email || '', fonction: '' })); },
  async backup() { return false; },
  login() {}, logout() { localStorage.removeItem(this.KEY); location.reload(); }
};

/* ---------- Stockage : SharePoint via Microsoft Graph ---------- */
const G = 'https://graph.microsoft.com/v1.0';
const GraphStore = {
  label: 'SharePoint',
  app: null, account: null, driveId: null, rootId: null,
  async token(scopes, quiet) {
    const req = { scopes: scopes || SCOPES, account: this.account };
    try { return (await this.app.acquireTokenSilent(req)).accessToken; }
    catch (e) { if (quiet) throw { code: 'consent' }; await this.app.acquireTokenRedirect(req); throw e; }
  },
  async mailToken() {
    const req = { scopes: ['Mail.Send'], account: this.account };
    try { return (await this.app.acquireTokenSilent(req)).accessToken; }
    catch (e) { try { return (await this.app.acquireTokenPopup(req)).accessToken; } catch (e2) { throw { code: 'mailconsent', msg: 'Autorisation d\'envoi d\'e-mails refusée ou fenêtre bloquée.' }; } }
  },
  async sendMail(to, subject, html, pj) {
    const tok = await this.mailToken();
    const r = await fetch(G + '/me/sendMail', { method: 'POST', headers: { Authorization: 'Bearer ' + tok, 'Content-Type': 'application/json' }, body: JSON.stringify({ message: { subject, body: { contentType: 'HTML', content: html }, toRecipients: to.map(a => ({ emailAddress: { address: a } })), ...(pj && pj.length ? { attachments: pj } : {}) }, saveToSentItems: true }) });
    if (!r.ok) { let msg = ''; try { msg = (await r.json()).error.message; } catch (e) { /* vide */ } throw { code: r.status, msg }; }
  },
  async gf(path, opt = {}) {
    const tok = await this.token(opt.scopes, opt.quiet);
    const headers = Object.assign({ Authorization: 'Bearer ' + tok }, opt.headers || {});
    const r = await fetch(path.startsWith('http') ? path : G + path, { method: opt.method || 'GET', headers, body: opt.body });
    if (r.status === 404 && opt.nullOn404) return null;
    if (!r.ok) { let msg = ''; try { msg = (await r.json()).error.message; } catch (e) { /* vide */ } throw { code: r.status, msg }; }
    if (opt.raw) return r;
    if (r.status === 204) return null;
    return r.json();
  },
  async init() {
    this.app = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + (CFG.tenantId || 'organizations'), redirectUri: location.origin + location.pathname.replace(/index\.html$/, '') },
      cache: { cacheLocation: 'sessionStorage' }
    });
    await this.app.initialize();
    const res = await this.app.handleRedirectPromise();
    this.account = (res && res.account) || this.app.getAllAccounts()[0] || null;
    if (!this.account) return null;
    this.app.setActiveAccount(this.account);
    S.step = 'lecture de votre profil Microsoft 365';
    const me = await this.gf('/me?$select=displayName,mail,userPrincipalName');
    S.step = 'recherche du dossier SharePoint';
    await this.resolveFolder();
    return { nom: me.displayName, email: (me.mail || me.userPrincipalName || '').toLowerCase() };
  },
  login() { return this.app.loginRedirect({ scopes: SCOPES }); },
  logout() { try { sessionStorage.removeItem('assdca_com_meta'); localStorage.removeItem('assdca_com_meta'); } catch (e) { /* rien */ } return this.app.logoutRedirect({ account: this.account }); },
  enc(p) { return p.split('/').map(x => encodeURIComponent(x).replace(/'/g, '%27')).join('/'); },
  async resolveFolder() {
    const url = (CFG.dossierUrl || '').trim();
    if (!url) throw { code: 'config', msg: 'L\'adresse du dossier SharePoint (dossierUrl) n\'est pas renseignée dans config.js.' };
    const cacheKey = 'assdca_com_dossier_' + url;
    const cached = localStorage.getItem(cacheKey);
    if (cached) { const c = JSON.parse(cached); this.driveId = c.d; this.rootId = c.r; return; }
    const u = new URL(url);
    const path = u.searchParams.get('id') || (u.pathname.startsWith('/:') ? '' : decodeURIComponent(u.pathname));
    let item;
    if (path) {
      const segs = path.split('/').filter(Boolean);
      const site = await this.gf(`/sites/${u.host}:${this.enc('/' + segs.slice(0, 2).join('/'))}`);
      const drives = (await this.gf(`/sites/${site.id}/drives`)).value;
      const drive = drives.filter(d => d.webUrl).map(d => ({ d, p: decodeURIComponent(new URL(d.webUrl).pathname) })).filter(x => path === x.p || path.startsWith(x.p + '/')).sort((a, b) => b.p.length - a.p.length)[0];
      if (!drive) throw { code: 'config', msg: 'Bibliothèque SharePoint introuvable pour cette adresse.' };
      const rel = path.slice(drive.p.length);
      this.driveId = drive.d.id;
      item = rel ? await this.gf(`/drives/${drive.d.id}/root:${this.enc(rel)}`) : await this.gf(`/drives/${drive.d.id}/root`);
    } else {
      const b64 = btoa(unescape(encodeURIComponent(url))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
      item = await this.gf(`/shares/u!${b64}/driveItem`);
      this.driveId = item.parentReference.driveId;
    }
    this.rootId = item.id;
    localStorage.setItem(cacheKey, JSON.stringify({ d: this.driveId, r: this.rootId }));
  },
  base() { return `/drives/${this.driveId}/items/${this.rootId}:/${DATA_FILE}`; },
  async getData() {
    const meta = await this.gf(this.base(), { nullOn404: true });
    if (!meta) return { data: null, etag: null };
    const dl = meta['@microsoft.graph.downloadUrl'];
    const r = dl ? await fetch(dl, { cache: 'no-store' }) : await this.gf(`/drives/${this.driveId}/items/${meta.id}/content`, { raw: true });
    const txt = await r.text();
    try { return { data: txt ? JSON.parse(txt) : null, etag: meta.eTag }; }
    catch (e) { throw { code: 'json', msg: `Le fichier ${DATA_FILE} est illisible.` }; }
  },
  async saveData(data, etag) {
    const headers = { 'Content-Type': 'application/json' };
    if (etag) headers['If-Match'] = etag;
    const it = await this.gf(this.base() + ':/content', { method: 'PUT', headers, body: JSON.stringify(data, null, 1) });
    return it.eTag;
  },
  async ensurePath(p) {
    let id = this.rootId;
    for (const name of p.split('/').filter(Boolean)) {
      const ex = await this.gf(`/drives/${this.driveId}/items/${id}:/${this.enc(name)}`, { nullOn404: true });
      if (ex) { id = ex.id; continue; }
      try { id = (await this.gf(`/drives/${this.driveId}/items/${id}/children`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }) })).id; }
      catch (e) { if (e.code === 409) id = (await this.gf(`/drives/${this.driveId}/items/${id}:/${this.enc(name)}`)).id; else throw e; }
    }
    return id;
  },
  async upload(sub, file) {
    // Envoi par chemin : SharePoint crée lui-même les dossiers manquants
    const p = sub.split('/').filter(Boolean).concat([file.name]).map(x => this.enc(x)).join('/');
    let it;
    if (file.size < 4e6) it = await this.gf(`/drives/${this.driveId}/items/${this.rootId}:/${p}:/content?@microsoft.graph.conflictBehavior=rename`, { method: 'PUT', body: file });
    else {
      const s = await this.gf(`/drives/${this.driveId}/items/${this.rootId}:/${p}:/createUploadSession`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }) });
      const CH = 327680 * 16;
      for (let i = 0; i < file.size; i += CH) {
        const end = Math.min(i + CH, file.size);
        const r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${i}-${end - 1}/${file.size}` }, body: file.slice(i, end) });
        if (r.status === 200 || r.status === 201) it = await r.json();
        else if (r.status !== 202) throw { code: r.status, msg: 'Envoi interrompu' };
      }
    }
    if (!it || !it.id) throw { msg: 'Le fichier n\'a pas pu être enregistré dans SharePoint.' };
    return { itemId: it.id, name: it.name, webUrl: it.webUrl, size: it.size, mime: file.type };
  },
  async blob(m) {
    if (!m.itemId) return null;
    const dl = await this.direct(m).catch(() => '');
    if (dl) { try { const d = await fetch(dl, { cache: 'no-store' }); if (d.ok) return await d.blob(); } catch (e) { /* autre chemin ci-dessous */ } }
    const r = await this.gf(`/drives/${this.driveId}/items/${m.itemId}/content`, { raw: true });
    return r.blob();
  },
  // Adresse directe et temporaire du fichier d'origine
  async direct(m) { if (!m.itemId) return ''; const it = await this.gf(`/drives/${this.driveId}/items/${m.itemId}`, { nullOn404: true }); return (it && it['@microsoft.graph.downloadUrl']) || ''; },
  async grand(m) { if (!m.itemId) return ''; const t = await this.gf(`/drives/${this.driveId}/items/${m.itemId}/thumbnails/0/large`, { nullOn404: true }); return (t && t.url) || ''; },
  // Projets du suivi des projets (même bibliothèque SharePoint) : un dossier par projet
  async listProjets() { if (!CFG.projetsDossier) return []; const r = await this.gf(`/drives/${this.driveId}/root:/${this.enc(CFG.projetsDossier)}:/children?$select=id,name,folder&$top=999`); return (r.value || []).filter(x => x.folder).map(x => ({ id: x.id, nom: x.name })).sort((a, b) => a.nom.localeCompare(b.nom, 'fr')); },
  async thumb(m) {
    if (!m.itemId) return '';
    const r = await this.gf(`/drives/${this.driveId}/items/${m.itemId}/thumbnails/0/medium`, { nullOn404: true });
    return r && r.url ? r.url : '';
  },
  async remove(itemId) { if (itemId) await this.gf(`/drives/${this.driveId}/items/${itemId}`, { method: 'DELETE' }); },
  async listAccess() {
    const r = await this.gf(`/drives/${this.driveId}/items/${this.rootId}/permissions`);
    return r.value.map(p => {
      const g = p.grantedToV2 || {};
      const u = g.user || g.siteUser || g.group || g.siteGroup || (p.grantedTo && p.grantedTo.user) || {};
      return { id: p.id, roles: p.roles || [], nom: u.displayName || (p.link ? 'Lien de partage' : '—'), email: (u.email || '').toLowerCase(), type: p.link ? 'link' : (g.group || g.siteGroup) ? 'group' : 'user', inherited: !!p.inheritedFrom };
    });
  },
  grantAccess(email, role) {
    return this.gf(`/drives/${this.driveId}/items/${this.rootId}/invite`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ recipients: [{ email }], roles: [role], requireSignIn: true, sendInvitation: false }) });
  },
  setRole(id, role) { return this.gf(`/drives/${this.driveId}/items/${this.rootId}/permissions/${id}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ roles: [role] }) }); },
  revoke(id) { return this.gf(`/drives/${this.driveId}/items/${this.rootId}/permissions/${id}`, { method: 'DELETE' }); },
  // Fichier déposé par le relais Facebook et Instagram ; lecture seule, absent tant que le relais n'est pas installé
  async relay(etag) {
    const base = `/drives/${this.driveId}/items/${this.rootId}:/Relais/relais.json`;
    const it = await this.gf(base, { nullOn404: true, quiet: true });
    if (!it) return null;
    if (it.eTag === etag) return { etag };
    // Comme pour les données de l'application : adresse directe du fichier, que le navigateur a le droit de lire
    const dl = it['@microsoft.graph.downloadUrl'];
    const r = dl ? await fetch(dl, { cache: 'no-store' }) : await this.gf(`/drives/${this.driveId}/items/${it.id}/content`, { raw: true, quiet: true });
    if (!r.ok) throw { code: r.status };
    return { etag: it.eTag, data: await r.json() };
  },
  // Autorise le programme du relais (identifiant fixe de config.js) à écrire dans le seul dossier « Relais »
  async relayDossier() { return this.gf(`/drives/${this.driveId}/items/${this.rootId}:/Relais`, { nullOn404: true }); },
  async relayOuvert(it) {
    it = it || await this.relayDossier(); if (!it) return false;
    return (await this.gf(`/drives/${this.driveId}/items/${it.id}/permissions`)).value.some(p => { const a = [p.grantedToV2].concat(p.grantedToIdentitiesV2 || []).map(g => (g || {}).application).filter(Boolean); return (p.roles || []).includes('write') && a.some(x => String(x.id).toLowerCase() === CFG.relaisAppId); });
  },
  async relayOuvrir() {
    const it = await this.relayDossier(); if (!it || !it.folder) throw { msg: 'Le dossier « Relais » est introuvable dans SharePoint.' };
    if (await this.relayOuvert(it)) return;
    await this.gf(`/drives/${this.driveId}/items/${it.id}/permissions`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ roles: ['write'], grantedToV2: { application: { id: CFG.relaisAppId, displayName: 'Relais Communication' } } }) });
  },
  relayUrl(p) { return `/drives/${this.driveId}/items/${this.rootId}:/Relais/${p.split('/').map(x => this.enc(x)).join('/')}`; },
  relayPut(chemin, corps, type) { return this.gf(this.relayUrl(chemin) + ':/content', { method: 'PUT', headers: { 'Content-Type': type }, body: corps }); },
  async relayLis(chemin, etag) {
    const it = await this.gf(this.relayUrl(chemin), { nullOn404: true, quiet: true }); if (!it) return null; if (etag && it.eTag === etag) return { etag };
    const dl = it['@microsoft.graph.downloadUrl'], r = dl ? await fetch(dl, { cache: 'no-store' }) : await this.gf(`/drives/${this.driveId}/items/${it.id}/content`, { raw: true, quiet: true }); if (!r.ok) throw { code: r.status };
    return { etag: it.eTag, texte: await r.text(), par: String(((it.lastModifiedBy || {}).user || {}).email || '').toLowerCase() };
  },
  relayRegles() { return this.relayLis('regles.json'); },
  async relaySuivi(etag) { const f = await this.relayLis('suivi.json', etag); return f && f.texte ? { etag: f.etag, data: JSON.parse(f.texte) } : f; },
  // Le dossier « Relais » a ses propres droits : on y répercute les arrivées et les départs
  async relayAccess(email, add) {
    const it = await this.gf(`/drives/${this.driveId}/items/${this.rootId}:/Relais`, { nullOn404: true });
    if (!it) return;
    const u = `/drives/${this.driveId}/items/${it.id}`;
    if (add) { await this.gf(u + '/invite', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ recipients: [{ email }], roles: ['write'], requireSignIn: true, sendInvitation: false }) }); return; }
    for (const p of (await this.gf(u + '/permissions')).value) { const g = p.grantedToV2 || {}, x = g.user || g.siteUser || {}; if (!p.inheritedFrom && (x.email || '').toLowerCase() === email.toLowerCase()) await this.gf(`${u}/permissions/${p.id}`, { method: 'DELETE' }); }
  },
  async getPhoto(email) {
    const tok = await this.token(['User.ReadBasic.All'], true);
    const r = await fetch(`${G}/users/${encodeURIComponent(email)}/photos/96x96/$value`, { headers: { Authorization: 'Bearer ' + tok } });
    if (!r.ok) return null;
    return URL.createObjectURL(await r.blob());
  },
  async searchUsers(q) {
    const s = q.replace(/'/g, "''");
    const f = `startswith(displayName,'${s}') or startswith(givenName,'${s}') or startswith(surname,'${s}') or startswith(mail,'${s}')`;
    const r = await this.gf(`/users?$filter=${encodeURIComponent(f)}&$select=displayName,mail,userPrincipalName,jobTitle&$top=8`, { scopes: ['User.ReadBasic.All'] });
    return r.value.map(u => ({ nom: u.displayName, email: (u.mail || u.userPrincipalName || '').toLowerCase(), fonction: u.jobTitle || '' }));
  },
  async backup(snapshot) {
    const dir = await this.ensurePath('Sauvegardes');
    const name = `sauvegarde-${today().slice(0, 7)}.json`;
    if (await this.gf(`/drives/${this.driveId}/items/${dir}:/${name}`, { nullOn404: true })) return false;
    await this.gf(`/drives/${this.driveId}/items/${dir}:/${name}:/content`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(snapshot) });
    return true;
  }
};
const store = DEMO ? DemoStore : GraphStore;

/* ---------- État et données ---------- */
const S = { user: null, data: null, etag: null, route: { name: 'home' }, filt: { marque: '', canal: '', dstat: 'actives', mtype: '', mmarque: '', mdroits: '', annee: String(new Date().getFullYear()) }, cal: null, loaded: false, sel: {} };
const D = () => S.data;
const marque = id => D().reglages.marques.find(m => m.id === id) || { id, nom: id || '—', couleur: '#475467', fond: '#F2F4F7', ton: '' };
const person = id => D().personnes.find(p => p.id === id);
const pname = id => { const p = person(id); return p ? p.nom : ''; };
const me = () => D().personnes.find(p => (p.email || '').toLowerCase() === S.user.email) || null;
const isCom = () => { const m = me(); return DEMO || !!(m && (m.role === 'com' || m.role === 'admin')); };
const isAdmin = () => { const m = me(); return DEMO || !!(m && m.role === 'admin'); };
// Approbation : chaque marque a sa liste d'approbateurs et sa règle (un seul suffit, ou tous)
const approvers = mq => (mq.approbateurs || []).filter(id => person(id));
const approvedBy = p => (p.approbations || []).map(a => a.par);
const pendingApprovers = p => { const mq = marque(p.marque); const ap = approvers(mq); const done = approvedBy(p); return ap.filter(id => !done.includes(id)); };
const approvalDone = p => { const mq = marque(p.marque); const ap = approvers(mq); if (!ap.length) return (p.approbations || []).length > 0; const done = approvedBy(p); return mq.regle === 'tous' ? ap.every(id => done.includes(id)) : ap.some(id => done.includes(id)); };
const canValidate = p => { const m = me(); const ap = approvers(marque(p.marque)); if (approvedBy(p).includes(m ? m.id : 'demo')) return false; if (DEMO) return true; if (!m) return false; return ap.length ? ap.includes(m.id) : m.role === 'admin' || m.role === 'com'; };
const approverNames = mq => { const ap = approvers(mq); return ap.length ? ap.map(pname).join(mq.regle === 'tous' ? ' et ' : ' ou ') : 'le service communication'; };
const pubById = id => D().publications.find(p => p.id === id);

function defCharte() {
  return { couleurs: [{ nom: 'Bleu ASSDCA', hex: '#1C1C68' }, { nom: 'Blanc', hex: '#FFFFFF' }, { nom: 'Gris clair', hex: '#F1F4F4' }], titres: 'Montserrat', textes: 'Open Sans', logos: [], documents: [],
    regles: ['Devise : Secourir, Aider, Protéger.', 'Écrire « Les Cadets de l\'ASSDCA » toujours en entier.', 'Ne plus mentionner l\'antenne de Rouen ni le prêt COVID.', 'Chiffres : uniquement ceux du référentiel SharePoint, jamais inventés.', 'Aucune donnée de victime ou de bénéficiaire identifiable.', 'Photos de mineurs : autorisation des parents obligatoire.', 'Boutiques : toujours l\'adresse et les horaires.'] };
}
// Thèmes des publications : nom et mots-clés servant à estimer le thème des publications non classées
const DEF_THEMES = [
  ['dps', 'Secours et DPS', 'dps, secours, secouriste, poste de secours, dispositif, rallye, trail, festival, concert, course, marathon, mobilisé'],
  ['boutiques', 'Boutiques et arrivages', 'arrivage, boutique, écosse, trouvailles, braderie, vêtement, vente, soldes, horaires, ressourcerie, friperie'],
  ['recrutement', 'Recrutement et bénévolat', 'rejoindre, bénévole, recrute, service civique, engager, candidature, je veux aider'],
  ['cadets', 'Cadets et formation', 'cadets, formation, psc, pse, école, jeunes, inscription'],
  ['evenements', 'Vie associative et événements', 'assemblée générale, réunion, fête, anniversaire, vœux, merci, remerciements, bilan'],
  ['partenaires', 'Partenaires et institutions', 'partenaire, mairie, ville de, département, préfecture, sdis, agglomération, soutien, convention'],
  ['prevention', 'Prévention et conseils', 'prévention, conseil, canicule, chaleur, noyade, gestes qui sauvent, sécurité routière, vigilance']
];
function blank() {
  return {
    version: 1,
    reglages: { marques: DEF_MARQUES.map(([id, nom, couleur, fond, ton]) => ({ id, nom, couleur, fond, ton, approbateurs: [], regle: 'un' })), postes: DEF_POSTES.map(([id, nom, desc]) => ({ id, nom, desc })), budgets: {}, charte: defCharte() },
    personnes: [], demandesAcces: [], publications: [], medias: [], campagnes: [], contacts: [], communiques: [], retombees: [], newsletters: [], depenses: [], historique: []
  };
}
function normalize(d) {
  const b = blank();
  d = d || b;
  Object.keys(b).forEach(k => { if (d[k] == null) d[k] = b[k]; });
  ['marques', 'postes', 'budgets', 'charte'].forEach(k => { if (d.reglages[k] == null) d.reglages[k] = b.reglages[k]; });
  if (!Array.isArray(d.reglages.themes)) d.reglages.themes = DEF_THEMES.map(([id, nom, mots]) => ({ id, nom, mots }));
  ['objectifs', 'resultats', 'notesBilan'].forEach(k => { if (!d.reglages[k] || typeof d.reglages[k] !== 'object') d.reglages[k] = {}; });
  if (!(+d.reglages.cpm > 0)) d.reglages.cpm = 6;
  (d.reglages.marques || []).forEach(m => { m.couleur = GUARD.safeColor(m.couleur, '#1C1C68'); m.fond = GUARD.safeColor(m.fond, '#EEF0F8'); });
  const mt = d.reglages.meta; if (mt && mt.pageId && !mt.pages) { mt.pages = [{ pageId: mt.pageId, pageName: mt.pageName, marque: 'assdca', igId: mt.igId || '', igUser: mt.igUser || '' }]; delete mt.pageId; delete mt.pageName; delete mt.igId; delete mt.igUser; }
  if (!d.reglages.comptes) d.reglages.comptes = [{ id: 'site_assdca', canal: 'site', nom: 'assdca.fr', marque: 'assdca' }, { id: 'site_solidaires', canal: 'site', nom: 'les-solidaires.org', marque: 'solidaires' }, { id: 'site_geosecours', canal: 'site', nom: 'geosecours.fr', marque: 'geosecours' }];
  if (!d.reglages.mscAjoutee) { if (!d.reglages.marques.some(m => m.id === 'msc' || /^msc$/i.test(m.nom))) d.reglages.marques.splice(1, 0, { id: 'msc', nom: 'MSC', couleur: '#6941C6', fond: '#F0EBFC', ton: 'À définir.', approbateurs: [], regle: 'un' }); d.reglages.mscAjoutee = true; }
  const DEFMOD = { assdca: { texte: '', hashtags: '#Dieppe #CôteDAlbâtre #Secourisme #Bénévolat', infos: 'ASSDCA · Secourir, Aider, Protéger · assdca.fr' }, solidaires: { texte: '', hashtags: '#Dieppe #LesSolidaires #SecondeMain #ESS', infos: 'L\'Écosse Solidaire · 8 rue Léon Rogé, Dieppe\nLes Trouvailles de Valentin · 15 rue Valentin Feldman, Dieppe\nHoraires : à compléter' }, cadets: { texte: '', hashtags: '#Dieppe #Secourisme #Jeunesse #LesCadetsDeLASSDCA', infos: 'Les Cadets de l\'ASSDCA · Ensemble aujourd\'hui, s\'engager demain' }, geosecours: { texte: '', hashtags: '#Geosecours #Secourisme', infos: 'geosecours.fr' } };
  d.reglages.marques.forEach(m => { if (!m.modele) m.modele = DEFMOD[m.id] || { texte: '', hashtags: '', infos: '' }; });
  d.reglages.marques.forEach(m => { if (!m.approbateurs) m.approbateurs = m.validateur ? [m.validateur] : []; delete m.validateur; if (!m.regle) m.regle = 'un'; });
  d.personnes.forEach(p => { if (p.role === 'demandeur') p.role = 'approbateur'; });
  const c = d.reglages.charte; ['logos', 'documents', 'couleurs', 'regles'].forEach(k => { if (!c[k]) c[k] = defCharte()[k]; });
  delete d.demandes;
  const seen = new Set();
  // Publication préparée ici et parue sur plusieurs Pages : les copies importées sont réunies, avec leurs résultats
  const prep = d.publications.filter(p => !p.importe && ((p.fb && (p.fb.posts || []).length > 1) || Object.keys((p.env || {}).comptes || {}).length > 1));
  if (prep.length) d.publications = d.publications.filter(q => {
    if (!q.importe || (q.canaux || []).length !== 1) return true;
    const k = q.canaux[0], id = (q.postIds || {})[k], s = (q.stats || {})[k], p = id && prep.find(x => pubPosts(x, k).some(y => memePost(y, String(id)))); if (!p) return true;
    if (s && !((p.parts || {})[k] || {})[s.compte]) { const { format, portee, interactions, maj, compte, ...det } = s; applyStats(p, k, { format, portee, interactions, maj, compte, det, postId: id, lien: (q.liens || {})[k] }); }
    return false;
  });
  // Doublon d'import = même post Facebook ou Instagram. Le même message sur deux Pages reste deux publications
  const vusId = new Set();
  d.publications = d.publications.filter(p => {
    if (!p.importe) return true;
    const ids = Object.values(p.postIds || {}).filter(Boolean), k = [p.date, p.heure, (p.canaux || []).slice().sort().join('+'), Object.values(p.textes || {}).join(' ').replace(/\s+/g, ' ').trim().slice(0, 120)].join('|');
    if (ids.length ? ids.some(x => vusId.has(x)) : seen.has(k)) return false;
    ids.forEach(x => vusId.add(x)); seen.add(k); return true;
  });
  d.publications.forEach(p => { if (!p.manuel && !p.stats && (p.portee || p.interactions)) p.manuel = { portee: p.portee || '', interactions: p.interactions || '', migre: true }; });
  return d;
}
async function loadData() {
  S.step = 'lecture des données';
  const r = await store.getData();
  S.data = normalize(r.data); S.etag = r.etag;
  S.guardIssues = GUARD.scan(S.data);
  if (!r.data) { S.etag = await store.saveData(S.data, null); }
  // Seules les personnes approuvées entrent ; les administrateurs de config.js le sont toujours
  const boot = (CFG.admins || []).map(x => x.toLowerCase()).includes(S.user.email);
  if (!DEMO && boot && (!me() || me().role !== 'admin')) await mutate(d => { const x = d.personnes.find(p => (p.email || '').toLowerCase() === S.user.email); if (x) x.role = 'admin'; else d.personnes.push({ id: uid(), nom: S.user.nom, email: S.user.email, role: 'admin' }); d.demandesAcces = (d.demandesAcces || []).filter(r => r.email !== S.user.email); }, 'administrateur de secours');
  if (!DEMO && !me()) {
    let ok = true;
    if (!(S.data.demandesAcces || []).some(r => r.email === S.user.email)) { try { await mutate(d => { d.demandesAcces = d.demandesAcces || []; d.demandesAcces.push({ email: S.user.email, nom: S.user.nom, le: new Date().toISOString() }); }); } catch (e) { ok = false; } }
    S.data = blank(); S.pending = true; pendingScreen(ok); return;
  }
  S.loaded = true;
}
const bootAdmin = () => !!S.user && (CFG.admins || []).map(x => x.toLowerCase()).includes(S.user.email);
// Garde de sécurité : contrôle ce qui change avant chaque enregistrement
function guardCheck(before, after, opts = {}) {
  const g = GUARD.checkSave(before, after, { lenient: opts.lenient, allowBulk: opts.allowBulk, roles: { list: x => x && x.personnes, key: 'role', canChange: isAdmin() || bootAdmin() } });
  if (g) { if (!DEMO) console.warn('[sécurité]', g); throw { code: 'guard', msg: g }; }
}
async function mutate(fn, action, opts = {}) {
  for (let i = 0; i < 4; i++) {
    const d = clone(S.data);
    const out = fn(d);
    if (action) { d.historique.unshift({ q: new Date().toISOString(), par: S.user.nom, action }); d.historique = d.historique.slice(0, 300); }
    guardCheck(S.data, d, opts);
    try { S.etag = await store.saveData(d, S.etag); S.data = d; return out; }
    catch (e) { if (e.code !== 412) throw e; const r = await store.getData(); S.data = normalize(r.data); S.etag = r.etag; }
  }
  throw { msg: 'Le fichier est très sollicité : réessayez dans un instant.' };
}
async function act(fn, ok) {
  try { await fn(); render(); if (ok) toast(ok); }
  catch (e) { console.error(e); toast(e && e.code === 403 ? 'Vous n\'avez pas le droit de modifier ce dossier SharePoint.' : (e && e.msg) || 'Enregistrement impossible. Réessayez.', true); render(); }
}


/* ---------- Composants ---------- */
const av = (who, s = 28) => {
  const p = typeof who === 'string' ? (person(who) || D().personnes.find(x => x.nom === who)) : null;
  const n = p ? p.nom : (who || '?');
  const em = p && p.email ? p.email : '';
  const ph = em && PHOTOS.get(em);
  return `<span class="av" ${em ? `data-ph="${esc(em)}"` : ''} title="${esc(n)}" style="width:${s}px;height:${s}px;font-size:${Math.round(s * 0.38)}px;${ph ? `background-image:url(${ph});` : ''}">${ph ? '' : esc(initials(n))}</span>`;
};
const mchip = (id, small) => { const m = marque(id); return `<span class="chip${small ? ' sm' : ''}" style="background:${m.fond};color:${m.couleur}"><span class="dot" style="background:${m.couleur}"></span>${esc(m.nom)}</span>`; };
const cchip = (k, s = 22) => { const c = CANAUX[k]; return c ? `<span class="cn" title="${c[0]}" style="width:${s}px;height:${s}px;background:${c[2]};font-size:${Math.round(s * 0.42)}px">${c[1]}</span>` : ''; };
const pill = (x) => `<span class="pill" style="color:${x[1]};background:${x[2]}">${x[0]}</span>`;
const pst = k => pill(PSTAT[k] || PSTAT.idee);
// Approuvée mais rien d'envoyé à Facebook : elle ne paraîtra pas toute seule
const surFb = p => !!(p.fb && p.fb.id) || (!!p.env && !p.env.retrait);
const aLaMain = p => p.statut === 'prog' && !surFb(p);
const MAIN = ['À publier à la main', '#93370D', '#FEF3DC'];
const pstp = p => p.statut === 'prog' && envParue(p) ? pill(['Parue', '#067647', '#E3F4EA']) : p.statut === 'prog' && p.env && !p.env.retrait && ['refus', 'erreur'].includes(p.env.etat) ? pill(['Non partie', '#B42318', '#FDECEA']) : aLaMain(p) ? pill(MAIN) : pst(p.statut);
const empty = t => `<div class="empty">${t}</div>`;
const opts = (list, sel) => list.map(([v, l]) => `<option value="${esc(v)}"${String(v) === String(sel) ? ' selected' : ''}>${esc(l)}</option>`).join('');
const marqueOpts = sel => opts(D().reglages.marques.map(m => [m.id, m.nom]), sel);
const personOpts = (sel, blank = '—') => opts([['', blank], ...D().personnes.slice().sort((a, b) => a.nom.localeCompare(b.nom, 'fr')).map(p => [p.id, p.nom])], sel);
const campOpts = sel => opts([['', 'Aucune'], ...D().campagnes.map(c => [c.id, c.nom])], sel);
const dateBox = (s, red) => { const d = parseD(s); return d ? `<span class="date${red ? ' red' : ''}">${pad(d.getDate())}<small>${MOIS[d.getMonth()].toUpperCase()}</small></span>` : '<span class="date">—</span>'; };
const kpi = (v, l, sub, col = '#1C1C68', subcol = '#067647', acc) => `<div class="kpi2${acc ? ' acc' : ''}"${acc ? ` style="--ac:${acc[0]}"` : ''}>${acc ? `<span class="kic">${ic(acc[1], 18)}</span>` : ''}<b style="color:${acc ? '#101828' : col}">${v}</b><span>${l}</span>${sub ? `<em style="color:${subcol}">${sub}</em>` : ''}</div>`;
const bar = (pct, col = '#1C1C68') => `<div class="bar"><i style="width:${Math.max(0, Math.min(100, pct))}%;background:${col}"></i></div>`;
const hd = (title, n, col, right = '') => `<div class="bhd"><h2 style="${col ? 'color:' + col : ''}">${title}</h2>${n != null ? `<span class="nb" style="background:${col || '#1C1C68'}">${n}</span>` : ''}<span class="r">${right}</span></div>`;
const monthKey = s => (s || '').slice(0, 7);
const pubDate = p => p.date || '';
const late = p => p.date && p.date < today() && !['pub'].includes(p.statut) && ['prog', 'valid'].includes(p.statut);
const thumbs = new Map();
function hydrateThumbs() {
  document.querySelectorAll('[data-th]').forEach(el => {
    const id = el.dataset.th;
    const m = D().medias.find(x => x.id === id) || D().reglages.charte.logos.find(x => x.id === id) || D().reglages.charte.documents.find(x => x.id === id);
    if (!m) return;
    const put = url => { if (url) { el.style.backgroundImage = `url("${url}")`; el.classList.add('has'); } };
    if (thumbs.has(id)) return put(thumbs.get(id));
    thumbs.set(id, '');
    (m.type === 'logo' && !DEMO ? store.blob(m).then(b => b ? URL.createObjectURL(b) : store.thumb(m)) : store.thumb(m)).then(u => { thumbs.set(id, u || ''); document.querySelectorAll(`[data-th="${id}"]`).forEach(x => { if (u) { x.style.backgroundImage = `url("${u}")`; x.classList.add('has'); } }); }).catch(() => {});
  });
}
/* Aperçu d'une publication : image d'origine, entière ; à défaut, grande vignette */
const fulls = new Map();
function hydrateFulls() {
  document.querySelectorAll('[data-full]').forEach(async el => {
    const id = el.dataset.full, m = D().medias.find(x => x.id === id);
    if (!m) return;
    const show = url => new Promise((ok, ko) => {
      const im = new Image();
      im.alt = m.titre || m.name || '';
      im.onload = () => ok(im); im.onerror = ko; im.src = url;
    });
    const c = fulls.get(id);
    if (c) el.style.aspectRatio = c.ratio;
    for (const src of [() => c && Date.now() - c.le < 30 * 60000 ? c.url : '', () => store.direct(m), () => store.grand(m)]) {
      try {
        const url = await src();
        if (!url) continue;
        const im = await show(url);
        fulls.set(id, { url, ratio: im.naturalWidth + ' / ' + im.naturalHeight, le: c && c.url === url ? c.le : Date.now() });
        el.style.aspectRatio = ''; el.classList.add('has'); el.replaceChildren(im);
        return;
      } catch (e) { /* source suivante */ }
    }
    el.style.aspectRatio = ''; el.classList.add('ko'); el.textContent = 'La photo ne peut pas être affichée : vérifiez qu\'elle est toujours dans la médiathèque.';
  });
}
const mfull = m => m.type === 'video' || m.type === 'document' ? mthumb(m, 220, 'flat') : `<div class="mfull" data-full="${m.id}">Chargement de la photo…</div>`;
const mthumb = (m, h = 110, cls = '') => { const mq = marque(m.marque); return `<div class="mth ${cls}" data-th="${m.id}" style="height:${h}px;background-color:${mq.couleur}"><span class="mi">${ic(m.type === 'video' ? 'video' : m.type === 'document' ? 'file' : 'image', 20)}</span><span class="ml">${esc(m.titre || m.name)}</span></div>`; };

/* ---------- Coquille ---------- */
const NAV = [['home', 'Accueil', 'home', '#/', 0], ['calendrier', 'Calendrier', 'cal', '#/calendrier', 0], ['publications', 'Publications', 'send', '#/publications', 0], ['medias', 'Médiathèque', 'image', '#/medias', 0], ['campagnes', 'Campagnes', 'flag', '#/campagnes', 1], ['presse', 'Presse', 'news', '#/presse', 1], ['newsletter', 'Newsletter', 'mail', '#/newsletter', 1], ['stats', 'Statistiques', 'chart', '#/stats', 1], ['budget', 'Budget', 'euro', '#/budget', 1]];
const GROUPS = [['Au quotidien', ['home', 'calendrier', 'publications']], ['Ressources', ['medias', 'campagnes', 'presse', 'newsletter']], ['Pilotage', ['stats', 'budget']]];
const SECT = { bilan: 'stats', publication: 'publications', campagne: 'campagnes', newsletter: 'newsletter', charte: 'charte', parametres: 'parametres' };
// Bandeau de sécurité (administrateurs) : éléments suspects repérés au chargement
const guardBar = () => isAdmin() && !DEMO && (S.guardIssues || []).length ? `<div class="gbar">${ic('alert', 16)}<span><b>${S.guardIssues.length} élément${S.guardIssues.length > 1 ? 's' : ''} suspect${S.guardIssues.length > 1 ? 's' : ''}</b> dans les données. Ils ne sont pas exécutés ; vérifiez-les.</span><button class="btn sm" data-a="guardShow">Voir</button></div>` : '';
function shell(content, crumb) {
  const n = S.route.name, sec = SECT[n] || n;
  const com = isCom();
  const nb = { home: D().publications.filter(p => p.statut === 'valid' && canValidate(p)).length };
  const items = NAV.filter(x => com || !x[4]);
  const item = ([k, l, i, h], s) => `<a href="${h}" class="${sec === k ? 'on' : ''}" title="${l}">${ic(i, s)}<span>${l}</span>${nb[k] ? `<span class="badge">${nb[k]}</span>` : ''}</a>`;
  const mob = items.slice(0, 3);
  return `<div class="shell">
  <aside class="side" aria-label="Navigation principale">
    <a href="#/" class="sbrand" title="Accueil"><img src="logo.png" alt="Logo ASSDCA"><span><b>ASSDCA</b><small>Communication</small></span></a>
    <button class="sadd" data-a="addMenu" title="Créer une publication, une campagne, un média…">${ic('plus', 20)}<span>Créer</span></button>
    <nav>${GROUPS.map(([g, ks]) => { const its = items.filter(x => ks.includes(x[0])); return its.length ? `<span class="sg">${g}</span>${its.map(x => item(x, 19)).join('')}` : ''; }).join('')}</nav>
    <div class="sfoot">
      <a href="#/charte" class="${sec === 'charte' ? 'on' : ''}" title="Charte et modèles">${ic('palette', 19)}<span>Charte</span></a>
      ${isAdmin() ? `<a href="#/parametres" class="${sec === 'parametres' ? 'on' : ''}" title="Paramètres">${ic('settings', 19)}<span>Paramètres</span>${(D().demandesAcces || []).length ? `<span class="badge">${D().demandesAcces.length}</span>` : ''}</a>` : ''}
      <button class="sme" data-a="logout" title="${esc(S.user.nom)} · ${DEMO ? 'effacer la démonstration' : 'se déconnecter'}">${av(S.user.nom, 30)}<span>${esc(S.user.nom)}</span></button>
    </div>
  </aside>
  <div class="main">
    ${DEMO ? '<div class="demo">Mode démonstration : les données sont enregistrées uniquement dans ce navigateur. Renseignez config.js pour utiliser SharePoint.</div>' : ''}
    <header class="top">
      <span class="crumb">${crumb || ''}</span>
      <div class="right">
        <label class="search">${ic('search', 16)}<input type="search" id="q" placeholder="Rechercher…" aria-label="Rechercher" autocomplete="off"><kbd class="hide-m">Ctrl K</kbd><div class="sresults" id="sres" hidden></div></label>
        ${isAdmin() ? `<a href="#/parametres" class="btn only-m" aria-label="Paramètres" style="padding:0 10px">${ic('settings', 18)}</a>` : `<button class="btn only-m" data-a="logout" aria-label="Se déconnecter" style="padding:0 10px">${ic('logout', 18)}</button>`}
      </div>
    </header>
    <main class="content">${guardBar()}${envBar()}${metaBar()}${content}</main>
  </div>
</div>
<nav class="bottomnav" aria-label="Navigation">${mob.slice(0, 2).map(x => item(x, 22)).join('')}<button class="badd" data-a="addMenu" aria-label="Créer">${ic('plus', 26)}</button>${mob.slice(2).map(x => item(x, 22)).join('')}<a href="#" data-a="navMenu" class="${['medias', 'campagnes', 'presse', 'newsletter', 'stats', 'budget', 'charte', 'calendrier'].includes(sec) && !mob.some(x => x[0] === sec) ? 'on' : ''}">${ic('grid', 22)}<span>Menu</span></a></nav>`;
}
function addMenu() {
  const com = isCom();
  const b = (a, i, l, sub) => `<button type="button" class="addit" data-a="${a}">${ic(i, 20)}<span><b>${l}</b><small>${sub}</small></span></button>`;
  openForm({ title: 'Créer', submit: 'Fermer', fields: [{ n: 'i', t: 'info', html: `<div class="addg">${com ? b('newPub', 'send', 'Une publication', 'post, article, affiche, spot…') : ''}${b('newMedia', 'image', 'Des médias', 'photos, vidéos')}${com ? b('newCampagne', 'flag', 'Une campagne', 'avec objectifs et budget') + b('newDepense', 'euro', 'Une dépense', 'devis, facture') + b('newCommunique', 'news', 'Un communiqué', 'de presse') : ''}</div>` }], onSubmit: () => {} });
}

/* ---------- Formulaire générique ---------- */
/* Question à plusieurs réponses, chaque bouton dit ce qu'il fait */
function choix({ title, html, opts }) {
  const root = document.getElementById('modal-root');
  root.innerHTML = `<div class="ovl" data-close="1"><div class="dlg chx" role="dialog" aria-modal="true" aria-label="${esc(title)}"><h2>${esc(title)}</h2><div class="info">${html}</div>${opts.map((o, i) => `<button type="button" class="btn${o.p ? ' p' : ''}" data-ch="${i}"><b>${esc(o.l)}</b><small>${esc(o.d)}</small></button>`).join('')}<button type="button" class="btn nb0" data-cancel>Annuler, ne pas approuver</button></div></div>`;
  const close = () => { root.innerHTML = ''; };
  root.querySelector('.ovl').addEventListener('mousedown', e => { if (e.target.dataset.close) close(); });
  root.querySelector('[data-cancel]').onclick = close;
  root.querySelectorAll('[data-ch]').forEach(b => { b.onclick = () => { close(); opts[+b.dataset.ch].f(); }; });
}
function openForm({ title, fields, values = {}, submit = 'Enregistrer', onSubmit, onDelete, after }) {
  const root = document.getElementById('modal-root');
  const f = fields.map(x => {
    const v = values[x.n] != null ? values[x.n] : (x.def != null ? x.def : '');
    const cls = x.full ? ' class="full"' : '';
    const req = x.req ? ' required' : '';
    if (x.t === 'textarea') return `<label${cls}>${esc(x.l)}<textarea name="${x.n}" rows="${x.rows || 3}" placeholder="${esc(x.ph || '')}"${req}>${esc(v)}</textarea></label>`;
    if (x.t === 'select') return `<label${cls}>${esc(x.l)}<select name="${x.n}"${req}>${x.html || opts(x.o, v)}</select></label>`;
    if (x.t === 'multi') return `<label${cls}>${esc(x.l)}<select name="${x.n}" multiple>${x.o.map(([a, b]) => `<option value="${esc(a)}"${(v || []).includes(a) ? ' selected' : ''}>${esc(b)}</option>`).join('')}</select><small class="muted" style="font-weight:400">Ctrl (ou Cmd) + clic pour en choisir plusieurs.</small></label>`;
    if (x.t === 'checkbox') return `<label class="cb${x.full ? ' full' : ''}"><input type="checkbox" name="${x.n}" class="check"${v ? ' checked' : ''}>${esc(x.l)}</label>`;
    if (x.t === 'checklist') return `<div class="full" style="display:flex;flex-direction:column;gap:6px"><b style="font-size:13px">${esc(x.l)}</b>${(v || []).map(it => `<label class="cb" style="font-weight:400;display:flex;align-items:center;gap:10px"><input type="checkbox" class="check" data-clid="${esc(it.id)}"${it.fait ? ' checked' : ''}><span style="flex:1">${esc(it.texte)}</span><button type="button" class="btn sm" data-clrm aria-label="Retirer cet élément" style="min-height:30px;padding:0 8px">×</button></label>`).join('')}<textarea name="${x.n}_new" rows="2" placeholder="Ajouter des éléments, un par ligne" style="min-height:44px;border:1px solid #D0D5DD;border-radius:10px;padding:10px 12px"></textarea></div>`;
    if (x.t === 'info') return `<div class="full info">${x.html}</div>`;
    if (x.t === 'file') return `<label${cls}>${esc(x.l)}<input type="file" name="${x.n}"${x.multiple ? ' multiple' : ''}${req}></label>`;
    return `<label${cls}>${esc(x.l)}<input type="${x.t || 'text'}" name="${x.n}" value="${esc(v)}" placeholder="${esc(x.ph || '')}"${x.step ? ` step="${x.step}"` : ''}${req}></label>`;
  }).join('');
  root.innerHTML = `<div class="ovl" data-close="1"><form class="dlg" novalidate><h2>${esc(title)}</h2><div class="form">${f}</div>
    <div class="acts">${onDelete ? '<button type="button" class="btn d" data-del>Supprimer</button>' : ''}<div><button type="button" class="btn" data-cancel>Annuler</button><button type="submit" class="btn p">${esc(submit)}</button></div></div></form></div>`;
  const form = root.querySelector('form');
  const close = () => { root.innerHTML = ''; };
  root.querySelector('.ovl').addEventListener('mousedown', e => { if (e.target.dataset.close) close(); });
  root.querySelector('[data-cancel]').onclick = close;
  form.addEventListener('click', e => { const rm = e.target.closest('[data-clrm]'); if (rm) rm.closest('label').remove(); });
  if (onDelete) root.querySelector('[data-del]').onclick = async () => { if (confirm('Confirmer la suppression ?')) { close(); await onDelete(); } };
  form.onsubmit = async e => {
    e.preventDefault();
    const vals = {};
    for (const x of fields) {
      if (x.t === 'info') continue;
      const el = form.elements[x.n];
      if (x.t === 'checkbox') vals[x.n] = el.checked;
      else if (x.t === 'multi') vals[x.n] = [...el.selectedOptions].map(o => o.value);
      else if (x.t === 'file') vals[x.n] = [...el.files];
      else if (x.t === 'checklist') {
        vals[x.n] = [...form.querySelectorAll('[data-clid]')].map(cb => ({ id: cb.dataset.clid, texte: cb.nextElementSibling.textContent, fait: cb.checked }))
          .concat(form.elements[x.n + '_new'].value.split('\n').map(t => t.trim()).filter(Boolean).map(t => ({ id: uid(), texte: t, fait: false })));
        continue;
      }
      else if (x.t === 'number') vals[x.n] = el.value === '' ? '' : Number(el.value);
      else vals[x.n] = el.value.trim();
      if (x.req && (vals[x.n] === '' || (Array.isArray(vals[x.n]) && !vals[x.n].length))) { el.focus(); toast(`« ${x.l} » est obligatoire.`, true); return; }
    }
    form.querySelector('button[type=submit]').disabled = true;
    close();
    await onSubmit(vals);
  };
  setTimeout(() => { const first = form.querySelector('input,textarea,select'); if (first && window.innerWidth > 860 && !form.contains(document.activeElement)) first.focus(); }, 30);
  if (after) after(form);
}
function userSearch(form, field) {
  const inp = form.elements[field]; if (!inp) return;
  const box = document.createElement('div');
  box.className = 'full usr'; box.setAttribute('role', 'listbox');
  inp.closest('label').after(box);
  inp.setAttribute('autocomplete', 'off');
  let t = null, n = 0;
  inp.addEventListener('input', () => {
    clearTimeout(t);
    const q = inp.value.trim();
    if (q.length < 2) { box.innerHTML = ''; return; }
    box.innerHTML = '<span class="muted" style="font-size:13px">Recherche dans Microsoft 365…</span>';
    const my = ++n;
    t = setTimeout(async () => {
      try {
        const res = await store.searchUsers(q);
        if (my !== n) return;
        box.innerHTML = res.length ? res.map((u, i) => `<button type="button" class="usri" data-i="${i}">${av(u.nom, 28)}<span><b>${esc(u.nom)}</b><small>${esc(u.email)}${u.fonction ? ' · ' + esc(u.fonction) : ''}</small></span></button>`).join('') : '<span class="muted" style="font-size:13px">Aucun compte Microsoft 365 trouvé : saisissez le nom et l\'e-mail vous-même.</span>';
        box.querySelectorAll('button').forEach(b => { b.onclick = () => { const u = res[+b.dataset.i]; if (form.elements.nom) form.elements.nom.value = u.nom; if (form.elements.email) form.elements.email.value = u.email; if (u.fonction && form.elements.fonction && !form.elements.fonction.value) form.elements.fonction.value = u.fonction; if (field !== 'nom') inp.value = u.nom; box.innerHTML = `<span class="usrok">${ic('check', 14)}Compte Microsoft 365 sélectionné : ${esc(u.email)}</span>`; }; });
      } catch (e) {
        if (my !== n) return;
        const m = String(e && e.message || e);
        box.innerHTML = `<span class="muted" style="font-size:13px">La recherche dans Microsoft 365 n'a pas répondu${/consent|AADSTS65001|interaction|403|Authorization/i.test(m) ? ' : l\'autorisation « User.ReadBasic.All » doit être accordée à l\'application dans Entra ID (consentement administrateur)' : ''}. Saisissez le nom et l'e-mail vous-même.</span>`;
      }
    }, 300);
  });
}

/* ---------- Accueil ---------- */
function pubCard(p, btns) {
  return `<div class="acard"><div class="hd2"><b class="t" data-a="openPub" data-id="${p.id}">${esc(p.titre)}</b><span class="cns">${(p.canaux || []).map(c => cchip(c, 20)).join('')}</span></div><div class="am">${mchip(p.marque, 1)}<span>${p.redacteur ? 'par ' + esc(pname(p.redacteur).split(' ')[0]) + ' · ' : ''}${p.date ? 'pour le ' + fmtDs(p.date) : 'sans date'}</span></div>${btns ? `<div class="chips">${btns}</div>` : ''}</div>`;
}
function vHome() {
  const d = D(), prenom = (S.user.nom || '').split(' ')[0];
  const mk = today().slice(0, 7);
  const mois = d.publications.filter(p => p.statut === 'pub' && monthKey(p.date) === mk);
  const aval = d.publications.filter(p => p.statut === 'valid' && canValidate(p)).sort((a, b) => (a.date || '9').localeCompare(b.date || '9'));
  const encours = d.publications.filter(p => ['valid', 'revoir', 'redac'].includes(p.statut) && (isCom() || p.statut === 'valid')).sort((a, b) => (a.date || '9').localeCompare(b.date || '9'));
  const com = isCom();
  const auj = d.publications.filter(p => p.date === today()).sort((a, b) => (a.heure || '').localeCompare(b.heure || ''));
  const portee = mois.reduce((a, p) => a + (Number(p.portee) || 0), 0);
  const y = S.filt.annee, bud = budgetYear(y);
  const lateP = d.publications.filter(late);
  const prog = d.publications.filter(p => p.statut === 'prog' && p.date >= today() && p.date <= addDays(today(), 6));
  const days7 = [...Array(7)].map((_, i) => addDays(today(), i));
  const week = days7.map(dt => { const ps = d.publications.filter(p => p.date === dt); return `<div class="wd${dt === today() ? ' td' : ''}"><span class="wdh">${JOURS[parseD(dt).getDay()].slice(0, 3)}. ${parseD(dt).getDate()}</span>${ps.map(p => `<a class="wev" data-a="openPub" data-id="${p.id}" style="--c:${marque(p.marque).couleur}"><span class="cns">${(p.canaux || []).slice(0, 3).map(c => cchip(c, 16)).join('')}</span><span>${esc(p.titre)}</span></a>`).join('') || '<span class="muted" style="font-size:12px">—</span>'}</div>`; }).join('');
  return shell(`
  <div class="pagehd"><div><h1>Bonjour ${esc(prenom)}</h1><p>${esc(fmtLong(today()))}</p></div>${com ? `<button class="btn p" data-a="newPub">${ic('plus', 16)}Nouvelle publication</button>` : ''}</div>
  <div class="kpis">${kpi(mois.length, 'publications parues ce mois', prog.length ? prog.length + ' à paraître cette semaine' : '', '#1C1C68', '#475467', ['#2E5BBA', 'send'])}${kpi(portee ? portee.toLocaleString('fr-FR') : '—', 'personnes touchées ce mois', portee ? '' : 'résultats à récupérer', '#1C1C68', '#475467', ['#0E9384', 'users'])}${kpi(aval.length, com ? 'à valider par vous' : 'à approuver par vous', aval.length ? 'en attente de votre approbation' : 'rien en attente', '#1C1C68', aval.length ? '#B54708' : '#067647', ['#E8590C', 'check'])}${!com ? '' : kpi(bud.prev ? eur(bud.prev - bud.real - bud.eng) : '—', 'de budget ' + y + ' disponible', bud.prev ? `<span class="kbar"><i style="width:${Math.min(100, Math.round((bud.real + bud.eng) * 100 / bud.prev))}%"></i></span>${Math.round((bud.real + bud.eng) * 100 / bud.prev)} % consommé` : 'budget à saisir', '#1C1C68', bud.prev - bud.real - bud.eng < 0 ? '#B42318' : '#475467', ['#7A5AF8', 'euro'])}</div>
  ${boostAccueil()}${tkRappel()}
  <div class="hgrid3">
    <section class="card">${hd(com ? 'À valider' : 'À approuver', aval.length, '#B54708')}${aval.slice(0, 3).map(p => pubCard(p, `<button class="btn p sm" data-a="validPub" data-id="${p.id}">Approuver</button><button class="btn sm" data-a="openPub" data-id="${p.id}">Ouvrir</button>`)).join('') || '<p class="muted hempty">Rien à approuver.</p>'}${aval.length > 3 ? '<a href="#/publications" class="more">Tout voir</a>' : ''}</section>
    <section class="card">${hd('En préparation', encours.length, null, '<a href="#/publications" class="more">Publications</a>')}${encours.slice(0, 5).map(p => `<a class="row rowlink" data-a="openPub" data-id="${p.id}"><span class="t"><b>${esc(p.titre)}</b><small>${esc(marque(p.marque).nom)}${p.date ? ' · pour le ' + fmtDs(p.date) : ''}</small></span>${pstp(p)}</a>`).join('') || '<p class="muted hempty">Rien en préparation.</p>'}</section>
    <section class="card">${hd('Aujourd\'hui')}${auj.map(p => `<a class="row rowlink" data-a="openPub" data-id="${p.id}"><b class="hr">${esc(p.heure || '—')}</b>${(p.canaux || []).slice(0, 2).map(c => cchip(c)).join('')}<span class="t"><b>${esc(p.titre)}</b></span>${pstp(p)}</a>`).join('') || '<p class="muted hempty">Rien de prévu aujourd\'hui.</p>'}${lateP.length ? `<p class="late" style="margin:8px 0 0;font-size:13px">${lateP.length} publication${lateP.length > 1 ? 's' : ''} en retard sur sa date.</p>` : ''}</section>
  </div>
  <section class="card">${hd('Les 7 prochains jours', null, null, '<a href="#/calendrier" class="more">Calendrier complet</a>')}<div class="week">${week}</div></section>`, '<b>Accueil</b>');
}

/* ---------- Calendrier éditorial ---------- */
function vCalendrier() {
  const c = S.cal || (S.cal = { m: today().slice(0, 7), sel: today() });
  const [y, m] = c.m.split('-').map(Number);
  const off = (new Date(y, m - 1, 1).getDay() + 6) % 7;
  const start = new Date(y, m - 1, 1 - off);
  const cells = []; for (let i = 0; i < 42; i++) { const dd = new Date(start); dd.setDate(start.getDate() + i); cells.push(isoDay(dd)); }
  while (cells.length > 35 && cells.slice(-7).every(x => x.slice(0, 7) !== c.m)) cells.splice(-7);
  const f = S.filt;
  const keep = p => (!f.marque || p.marque === f.marque) && (!f.canal || (p.canaux || []).includes(f.canal));
  const pubs = D().publications.filter(p => p.date && keep(p));
  const by = {}; pubs.forEach(p => (by[p.date] = by[p.date] || []).push(p));
  Object.values(by).forEach(a => a.sort((x, z) => (x.heure || '').localeCompare(z.heure || '')));
  const fort = [];
  D().campagnes.forEach(cp => (cp.etapes || []).forEach(e => { if (e.debut) fort.push({ date: e.debut, t: cp.nom + ' · ' + e.nom, c: marque(cp.marque).couleur }); }));
  const fBy = {}; fort.forEach(x => (fBy[x.date] = fBy[x.date] || []).push(x));
  const chip = p => `<a class="ev" draggable="${isCom()}" data-drag="${p.id}" data-a="openPub" data-id="${p.id}" style="--c:${marque(p.marque).couleur}" title="${esc(p.titre)}">${(p.canaux || []).slice(0, 1).map(k => cchip(k, 15)).join('')}<span>${esc(p.titre)}</span></a>`;
  const grid = cells.map(dt => { const ev = by[dt] || [], out = dt.slice(0, 7) !== c.m;
    return `<div class="cday${out ? ' out' : ''}${dt === c.sel ? ' sel' : ''}" data-a="calSel" data-v="${dt}" data-dropday="${dt}"><span class="dn${dt === today() ? ' td' : ''}">${+dt.slice(8)}</span>${(fBy[dt] || []).map(x => `<span class="fort" style="--c:${x.c}">◆ ${esc(x.t)}</span>`).join('')}${ev.slice(0, 3).map(chip).join('')}${ev.length > 3 ? `<span class="more">+${ev.length - 3}</span>` : ''}</div>`; }).join('');
  const sel = pubs.filter(p => p.date === c.sel);
  const row = p => `<a class="row rowlink" data-a="openPub" data-id="${p.id}"><i class="pdot" style="background:${marque(p.marque).couleur}"></i><span class="t"><b>${esc(p.titre)}</b><small>${p.heure ? esc(p.heure) + ' · ' : ''}${(p.canaux || []).map(k => CANAUX[k][0]).join(', ')}</small></span>${pstp(p)}</a>`;
  const list = pubs.filter(p => p.date >= today()).sort((a, b) => (a.date + (a.heure || '')).localeCompare(b.date + (b.heure || ''))).slice(0, 60);
  const byL = []; list.forEach(p => { const g = byL[byL.length - 1]; if (g && g[0] === p.date) g[1].push(p); else byL.push([p.date, [p]]); });
  return shell(`
  <div class="pagehd"><div><h1>Calendrier éditorial</h1><p>Ce qui part, où et quand, pour toutes les marques</p></div>${isCom() ? `<button class="btn p" data-a="newPub" data-date="${c.sel}">${ic('plus', 16)}Publication</button>` : ''}</div>
  <div class="hd" style="gap:10px"><div class="chips" style="align-items:center"><button class="btn sm" data-a="calMove" data-v="-1" aria-label="Mois précédent">${ic('left', 16)}</button><b class="calt">${MOIS_L[m - 1]} ${y}</b><button class="btn sm" data-a="calMove" data-v="1" aria-label="Mois suivant">${ic('right', 16)}</button><button class="btn sm" data-a="calMove" data-v="0">Aujourd'hui</button></div>
    <div class="chips"><select class="fsel" data-f="marque" aria-label="Marque"><option value="">Toutes les marques</option>${marqueOpts(f.marque)}</select><select class="fsel" data-f="canal" aria-label="Canal"><option value="">Tous les canaux</option>${opts(Object.entries(CANAUX).map(([k, v]) => [k, v[0]]), f.canal)}</select></div></div>
  <div class="agrid hide-m">
    <div class="cal"><div class="cw">${['lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.', 'dim.'].map(x => `<span>${x}</span>`).join('')}</div><div class="cg">${grid}</div></div>
    <section class="card"><h2 class="cap">${esc(fmtLong(c.sel))}</h2><div>${sel.map(row).join('') || '<p class="muted" style="margin:0">Rien ce jour-là.</p>'}</div>${(fBy[c.sel] || []).map(x => `<p style="margin:0;font-size:13px;color:${x.c};font-weight:700">◆ ${esc(x.t)}</p>`).join('')}
      <p class="muted" style="margin:0;font-size:12.5px">Faites glisser une publication sur un autre jour pour changer sa date. Les losanges sont les étapes des campagnes.</p></section>
  </div>
  <div class="only-mb">${byL.map(([dt, ps]) => `<section class="card"><h2 class="cap" style="font-size:15px">${esc(fmtLong(dt))}</h2><div>${ps.map(row).join('')}</div></section>`).join('') || empty('Rien de programmé.')}</div>`, '<b>Calendrier</b>');
}

/* ---------- Publications ---------- */
// Publiées : rangées par année, la plus récente ouverte, du plus récent au plus ancien
function pubByYear(list, item) {
  const ys = [...new Set(list.map(p => (p.date || '').slice(0, 4) || '—'))];
  const open = S.sel.pubY === '__' ? null : ys.includes(S.sel.pubY) ? S.sel.pubY : ys[0], LIM = 12;
  return ys.map(y => {
    const its = list.filter(p => ((p.date || '').slice(0, 4) || '—') === y), on = y === open, all = S.sel.pubMore === y;
    return `<button class="pyear${on ? ' on' : ''}" data-a="pubYear" data-v="${y}" aria-expanded="${on}"><b>${y === '—' ? 'Sans date' : y}</b><span>${its.length}</span>${ic('right', 14)}</button>${on ? its.slice(0, all ? its.length : LIM).map(item).join('') + (its.length > LIM && !all ? `<button class="btn ghost sm" data-a="pubMore" data-v="${y}">Afficher les ${its.length - LIM} autres de ${y}</button>` : '') : ''}`;
  }).join('');
}
function vPublications() {
  const f = S.filt;
  const ps = D().publications.filter(p => !f.marque || p.marque === f.marque);
  const cols = [['idee', ['idee']], ['redac', ['redac', 'revoir']], ['valid', ['valid']], ['prog', ['prog']], ['pub', ['pub']]];
  const card = p => `<div class="kc" draggable="${isCom()}" data-drag="${p.id}" data-a="openPub" data-id="${p.id}">${p.statut === 'revoir' || aLaMain(p) || (p.env && p.statut === 'prog' && ['refus', 'erreur'].includes(p.env.etat)) ? pstp(p) : ''}${p.statut === 'valid' ? `<span class="vby">${(p.approbations || []).length ? (p.approbations.length + ' approbation' + (p.approbations.length > 1 ? 's' : '') + ' · ') : ''}En attente : ${esc(pendingApprovers(p).map(id => pname(id).split(' ')[0]).join(', ') || approverNames(marque(p.marque)))}</span>` : ''}<b>${esc(p.titre)}</b><span class="cns">${(p.canaux || []).map(c => cchip(c, 18)).join('')}</span><div class="ln">${mchip(p.marque, 1)}<span style="display:flex;align-items:center;gap:6px">${p.redacteur ? av(p.redacteur, 20) : ''}<span class="${late(p) ? 'late' : ''}">${p.date ? fmtDs(p.date) + (p.heure ? ' ' + p.heure : '') : '—'}</span></span></div></div>`;
  const pubRecent = ps.filter(p => p.statut === 'pub').sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const kan = cols.map(([k, sts]) => { const items = ps.filter(p => sts.includes(p.statut)).sort((a, b) => (a.date || '9').localeCompare(b.date || '9')); const n = items.length;
    return `<section class="kcol" data-drop="${k}"><h3>${pst(k)}<span class="muted" style="font-weight:400">${n}</span></h3>${k === 'pub' ? pubByYear(pubRecent, card) : items.map(card).join('')}${k === 'idee' && isCom() ? '<button class="btn ghost sm" data-a="newPub" data-st="idee">+ Idée</button>' : ''}</section>`; }).join('');
  const seg = S.sel.pseg || 'valid';
  const mrow = p => `<a class="row rowlink" data-a="openPub" data-id="${p.id}">${dateBox(p.date)}<span class="t"><b>${esc(p.titre)}</b><small>${esc(marque(p.marque).nom)} · ${(p.canaux || []).map(k => CANAUX[k][0]).join(', ')}</small></span>${aLaMain(p) ? pstp(p) : ''}</a>`;
  const mlist = ps.filter(p => seg === 'redac' ? ['idee', 'redac', 'revoir'].includes(p.statut) : p.statut === seg).sort((a, b) => (a.date || '9').localeCompare(b.date || '9'));
  return shell(`
  <div class="pagehd"><div><h1>Publications</h1><p>Du brouillon à la mise en ligne, avec validation</p></div><div class="chips">${isCom() && metaLinked() ? `<button class="btn" data-a="pubLien">${ic('link', 15)}Ajouter par lien</button>` : ''}<button class="btn p" data-a="newPub">${ic('plus', 16)}Nouvelle publication</button></div></div>
  <div class="hd"><div class="chips">${[['', 'Toutes'], ...D().reglages.marques.map(m => [m.id, m.nom])].map(([v, l]) => `<button class="fchip${f.marque === v ? ' on' : ''}" data-a="fset" data-f="marque" data-v="${v}">${esc(l)}</button>`).join('')}</div><span class="muted hide-m" style="font-size:12.5px">Idée → En rédaction → À valider → Programmée → Publiée</span></div>
  <div class="kanban k5 hide-m">${kan}</div>
  <div class="only-mb"><div class="seg">${[['redac', 'En cours'], ['valid', 'À valider'], ['prog', 'Programmées'], ['pub', 'Publiées']].map(([k, l]) => `<button class="${seg === k ? 'on' : ''}" data-a="pseg" data-v="${k}">${l}</button>`).join('')}</div><section class="card">${seg === 'pub' ? (pubRecent.length ? pubByYear(pubRecent, mrow) : empty('Rien ici.')) : mlist.map(mrow).join('') || empty('Rien ici.')}</section></div>
  <p class="muted hide-m" style="margin:0;font-size:12.5px">Faites glisser une carte pour changer son étape. Une publication soumise passe « À valider » ; les approbateurs de la marque l'approuvent ou la renvoient « À revoir » avec un commentaire.</p>`, '<b>Publications</b>');
}

function vPublication() {
  const p = pubById(S.route.id);
  if (!p) return shell(empty('Publication introuvable. <a href="#/publications">Retour aux publications</a>'), '');
  const ro = !isCom();
  const tab = S.sel.ptab && (p.canaux || []).includes(S.sel.ptab) ? S.sel.ptab : (p.canaux || [])[0];
  const txt = tab ? ((p.textes || {})[tab] || '') : '';
  const lim = tab ? CANAUX[tab][3] : 0;
  const mq = marque(p.marque);
  const medias = (p.medias || []).map(id => D().medias.find(m => m.id === id)).filter(Boolean);
  const chk = p.checklist || {};
  const nChk = CHECKS.filter(([k]) => chk[k]).length;
  const camp = D().campagnes.find(c => c.id === p.campagne);
  const validateur = approverNames(mq);
  const pend = pendingApprovers(p);
  let actions = '';
  if (!ro) {
    if (['idee', 'redac', 'revoir'].includes(p.statut)) actions = `<button class="btn p" data-a="submitPub" data-id="${p.id}">${ic('send', 15)}Soumettre à validation</button>`;
    if (p.statut === 'valid') actions = '';
    if (p.statut === 'prog') actions = `${envActif(p) ? '' : `<button class="btn p" data-a="donePub" data-id="${p.id}">${ic('check', 15)}Marquer comme publiée</button>`}<button class="btn" data-a="backPub" data-id="${p.id}">Repasser en rédaction</button>`;
    if (p.statut === 'pub') actions = `<button class="btn" data-a="resPub" data-id="${p.id}">${ic('chart', 15)}Saisir les résultats</button><button class="btn" data-a="backPub" data-id="${p.id}">Rouvrir</button>`;
  }
  if (p.statut === 'valid') actions = (canValidate(p) ? `<button class="btn p" data-a="validPub" data-id="${p.id}">${ic('check', 15)}Approuver</button><button class="btn" data-a="refusePub" data-id="${p.id}">Renvoyer avec un commentaire</button>` : '') + (pend.length || !approvers(mq).length ? `<span class="pill" style="color:#B54708;background:#FEF0E1">En attente de ${esc(pend.length ? pend.map(pname).join(mq.regle === 'tous' ? ', ' : ' ou ') : validateur)}</span>` : '');
  const autres = (p.canaux || []).filter(k => k !== 'facebook' || !surFb(p)).map(k => CANAUX[k][0]).join(', ');
  const diff = p.statut !== 'prog' || (p.env && !p.env.retrait) ? '' : `<div class="notice${surFb(p) ? ' okn' : ''}">${ic(surFb(p) ? 'check' : 'alert', 18)}<span>${surFb(p)
    ? `<b>Programmée sur Facebook</b> le ${fmtD(p.date)} à ${esc(p.heure || '10:00')}${(p.fb.posts || []).length > 1 ? ', sur ' + p.fb.posts.length + ' pages' : ''}.${autres ? ` <b>À publier à la main :</b> ${esc(autres)}.` : ''}`
    : `<b>À publier à la main</b>${autres ? ' sur ' + esc(autres) : ''} : rien ne part automatiquement. Une fois en ligne, cliquez sur « Marquer comme publiée ».${(p.canaux || []).includes('facebook') ? ' Pour que Facebook la publie seul, repassez-la en rédaction, puis approuvez-la de nouveau.' : ''}`}</span></div>`;
  const appr = (p.approbations || []).map(a => `<div class="kv"><span>${ic('check', 13)} ${esc(a.nom)}</span><b>${fmtD(a.le)}</b></div>`).join('');
  const preview = tab ? `<div class="fbp"><div class="fbh"><span class="fba" style="background:${mq.couleur}">${esc(initials(compteName(p, tab).replace(/^@/, '') || mq.nom))}</span><span><b>${esc(compteName(p, tab) || mq.nom)}</b><small>${p.date ? fmtLong(p.date) + (p.heure ? ' à ' + p.heure : '') : 'date à définir'} · ${CANAUX[tab][0]}</small></span></div><p>${esc(txt || 'Le texte apparaîtra ici.').replace(/\n/g, '<br>')}</p>${medias[0] ? mfull(medias[0]) : ''}</div>` : '';
  return shell(`
  <div class="pgrid3">
    <section class="card">
      <div class="chips">${mchip(p.marque)}${pstp(p)}${p.importe ? '<span class="pill" style="color:#475467;background:#F2F4F7">Importée de Meta</span>' : ''}${late(p) ? '<span class="late" style="font-size:12.5px">Date dépassée</span>' : ''}</div>
      ${diff}
      <textarea class="titlein" rows="2" data-pf="titre" aria-label="Titre" ${ro ? 'disabled' : ''}>${esc(p.titre)}</textarea>
      <div class="chips">${actions}</div>${envLignes(p)}
      <div class="ctabs">${(p.canaux || []).map(k => `<button class="ctab${k === tab ? ' on' : ''}" data-a="ptab" data-v="${k}">${cchip(k, 18)}${CANAUX[k][0]}${pubCibles(p).filter(c => cibleCanal(c) === k && c.startsWith('c:')).length > 1 ? ` <small class="muted">×${pubCibles(p).filter(c => cibleCanal(c) === k).length}</small>` : ''}</button>`).join('')}${ro ? '' : `<button class="ctab add" data-a="pubCanaux" data-id="${p.id}">Où publier…</button>`}</div>
      ${tab && !ro && !envActif(p) ? `<button class="aidb${txt.trim() ? '' : ' vide'}" data-a="aide" data-id="${p.id}">${ic('spark', 20)}<span><b>Aide-moi à écrire</b><small>Dites ce que vous voulez exprimer, l'application propose des textes</small></span></button>` : ''}
      ${tab ? `<label class="fl">Texte pour ${CANAUX[tab][0]}<textarea data-pt="${tab}" rows="9" ${ro || envActif(p) ? 'disabled' : ''} placeholder="Rédigez le texte de ce canal…">${esc(txt)}</textarea></label>
      <div class="chips" style="font-size:12px;color:#475467;align-items:center"><span class="ccount">${txt.length} caractères${lim ? ' sur ' + lim.toLocaleString('fr-FR') : ''}</span>${ro ? '' : `<button class="btn sm" data-a="copyFrom" data-id="${p.id}">Reprendre le texte d'un autre canal</button><button class="btn sm" data-a="gabarit" data-id="${p.id}">Partir d'un gabarit</button>`}<button class="btn sm" data-a="copyText" data-id="${p.id}">${ic('copy', 14)}Copier</button></div>
      <p class="tone"><b>Ton ${esc(mq.nom)} :</b> ${esc(mq.ton || '')}</p>` : empty('Choisissez au moins un canal avec « + Canal ».')}
      <div class="mgrid">${medias.map(m => `<div class="mcell">${mthumb(m, 96)}${ro ? '' : `<button class="mrm" data-a="unlinkMedia" data-id="${p.id}" data-m="${m.id}" aria-label="Retirer">✕</button>`}</div>`).join('')}${ro ? '' : `<button class="mpick" data-a="pickMedia" data-id="${p.id}">${ic('image', 20)}Depuis la médiathèque</button><button class="mpick" data-a="uploadPubMedia" data-id="${p.id}">${ic('upload', 20)}Déposer un fichier</button>`}</div>
    </section>
    <div class="col">${tab ? `<div class="slabr"><span class="slab">Aperçu</span><button class="btn sm" data-a="apercuMail" data-id="${p.id}">${ic('mail', 14)}Envoyer par e-mail</button></div>${preview}` : ''}</div>
    <div class="col">
      <section class="card">${hd('Diffusion', null, null, ro ? '' : `<button class="btn sm" data-a="editPubMeta" data-id="${p.id}">${ic('edit', 14)}Modifier</button>`)}
        ${[['Date et heure', p.date ? fmtD(p.date) + (p.heure ? ' à ' + p.heure : '') : '—'], ['Où', pubCibles(p).map(c => esc(cibleLabel(c))).join('<br>') || '—'], ['Rédaction', pname(p.redacteur) || '—'], ['Approbation', esc(validateur) + (approvers(mq).length > 1 ? (mq.regle === 'tous' ? ' (tous)' : ' (un seul suffit)') : '')], ['Campagne', camp ? `<a href="#/campagne/${camp.id}">${esc(camp.nom)}</a>` : '—'], ['Coût', p.cout ? eur(p.cout) : '—'], ...(p.fb && p.fb.id && !p.env ? [['Facebook', p.statut === 'pub' ? 'publié automatiquement' : `programmé pour le ${new Date(p.fb.pour).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' })}`]] : [])].map(([a, b]) => `<div class="kv"><span>${a}</span><b>${b}</b></div>`).join('')}
        ${Object.entries(p.stats || {}).map(([k, v]) => `<div class="kv"><span>${cchip(k, 16)} ${CANAUX[k][0]}</span><b>${(+v.portee || 0).toLocaleString('fr-FR')} pers. · ${(+v.interactions || 0).toLocaleString('fr-FR')} inter.${(p.liens || {})[k] ? ` <a href="${esc(GUARD.safeHref(p.liens[k]))}" target="_blank" rel="noopener" aria-label="Voir le post">${ic('link', 13)}</a>` : ''}</b></div>`).join('')}${Object.entries(p.parts || {}).filter(([, x]) => Object.keys(x).length > 1).map(([k, x]) => Object.values(x).map(y => `<div class="kv sous"><span>${esc((compteById(y.compte) || {}).nom || CANAUX[k][0])}</span><b>${nf(+y.portee || 0)} pers. · ${nf(+y.interactions || 0)} inter.${y.lien ? ` <a href="${esc(GUARD.safeHref(y.lien))}" target="_blank" rel="noopener" aria-label="Voir le post">${ic('link', 13)}</a>` : ''}</b></div>`).join('')).join('')}${p.statut === 'pub' ? `<div class="kv"><span>Personnes touchées</span><b>${p.portee ? Number(p.portee).toLocaleString('fr-FR') : '—'}</b></div><div class="kv"><span>Interactions</span><b>${p.interactions ? Number(p.interactions).toLocaleString('fr-FR') : '—'}</b></div>` : ''}
      </section>
      ${boostCarte(p)}
      ${appr || p.statut === 'valid' ? `<section class="card">${hd('Approbations', (p.approbations || []).length || null)}${appr || '<p class="muted" style="margin:0;font-size:13px">Aucune approbation pour le moment.</p>'}</section>` : ''}
      <section class="card">${hd('Avant de valider', `${nChk}/${CHECKS.length}`, nChk === CHECKS.length ? '#067647' : '#B54708')}${CHECKS.map(([k, l]) => `<label class="cbrow"><input type="checkbox" class="check" data-chk="${k}" ${chk[k] ? 'checked' : ''} ${ro ? 'disabled' : ''}>${l}</label>`).join('')}</section>
      <section class="card">${hd('Échanges', (p.comments || []).length || null)}${(p.comments || []).map(c => `<div class="cmt">${av(c.par, 26)}<span><b>${esc(c.par)}</b> · <small>${esc(new Date(c.q).toLocaleString('fr-FR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }))}</small><br>${esc(c.t)}</span></div>`).join('') || '<p class="muted" style="margin:0;font-size:13px">Aucun échange pour le moment.</p>'}
        <div class="cmtin"><input id="cmt" placeholder="Écrire un commentaire…" aria-label="Commentaire"><button class="btn sm p" data-a="addComment" data-id="${p.id}">Envoyer</button></div></section>
      ${ro ? '' : `<button class="btn d sm" data-a="delPub" data-id="${p.id}" style="align-self:flex-start">Supprimer la publication</button>`}
    </div>
  </div>`, `<a href="#/publications">Publications</a> › <b>${esc(p.titre)}</b>`);
}


/* ---------- Médiathèque ---------- */
// Dossier d'un média : la Page ou le compte d'où il vient, sinon « déposés dans l'application »
const mDossier = m => m.compte || '_app';
const dossierNom = k => k === '_app' ? 'Déposés dans l\'application' : ((compteById(k) || {}).nom || 'Autre compte');
const dossierCanal = k => k === '_app' ? '' : ((compteById(k) || {}).canal || (k.startsWith('ig_') ? 'instagram' : 'facebook'));
function vMedias() {
  const f = S.filt, all = D().medias;
  const base = all.filter(m => (!f.mtype || m.type === f.mtype) && (!f.mdroits || m.droits === f.mdroits));
  const mqs = D().reglages.marques.map(m => ({ m, n: base.filter(x => x.marque === m.id).length })).filter(x => x.n || x.m.id === f.mmarque);
  if (f.mmarque && !mqs.some(x => x.m.id === f.mmarque)) f.mmarque = '';
  const inMq = base.filter(m => !f.mmarque || m.marque === f.mmarque);
  const dossiers = [...new Set(inMq.map(mDossier))].map(k => ({ k, n: inMq.filter(m => mDossier(m) === k).length })).sort((a, b) => (a.k === '_app') - (b.k === '_app') || b.n - a.n);
  if (f.mdos && !dossiers.some(x => x.k === f.mdos)) f.mdos = '';
  const ms = inMq.filter(m => !f.mdos || mDossier(m) === f.mdos).sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const sel = all.find(m => m.id === S.sel.media) || null;
  const nAv = all.filter(m => m.droits !== 'ok').length;
  const used = sel ? D().publications.filter(p => (p.medias || []).includes(sel.id)) : [];
  const det = sel ? `<section class="card mdet">${mthumb(sel, 190)}<h2 style="font-size:16px">${esc(sel.titre || sel.name)}</h2>${sel.source && CANAUX[sel.source] ? `<p class="muted" style="margin:0;font-size:12.5px">${cchip(sel.source, 16)} Importée de ${CANAUX[sel.source][0]} · publiée le ${fmtD(sel.date)}${sel.lienPost ? ` · <a href="${esc(GUARD.safeHref(sel.lienPost))}" target="_blank" rel="noopener">voir la publication</a>` : ''}</p>` : ''}
    ${[['Date', fmtD(sel.date)], ['Ajouté par', esc(sel.auteur || '')], ['Marque', esc(marque(sel.marque).nom)], ['Type', TYPES_MEDIA[sel.type] || ''], ['Fichier', esc(sel.name)], ['Utilisé dans', used.length + ' publication' + (used.length > 1 ? 's' : '')]].map(([a, b]) => `<div class="kv"><span>${a}</span><b>${b}</b></div>`).join('')}
    <div class="chips">${(sel.tags || []).map(t => `<span class="tag">${ic('tag', 12)}${esc(t)}</span>`).join('')}</div>
    ${pill(DROITS[sel.droits || 'averifier'])}
    <div class="chips">${isCom() ? `<button class="btn p sm" data-a="newPub" data-media="${sel.id}">Utiliser dans une publication</button>` : ''}${sel.webUrl && !DEMO ? `<a class="btn sm" href="${esc(sel.webUrl)}" target="_blank" rel="noopener">${ic('download', 14)}Ouvrir</a>` : ''}<button class="btn sm" data-a="editMedia" data-id="${sel.id}">${ic('edit', 14)}Modifier</button></div></section>` : `<section class="card mdet hide-m"><p class="muted" style="margin:0">Cliquez sur un média pour voir ses informations et son droit à l'image.</p></section>`;
  const card = m => `<button class="mcard${sel && sel.id === m.id ? ' on' : ''}" data-a="selMedia" data-id="${m.id}">${mthumb(m, 118)}<span class="mrow">${m.compte ? `<span class="mcpt">${cchip(dossierCanal(m.compte), 14)}<span>${esc(dossierNom(m.compte))}</span></span>` : mchip(m.marque, 1)}${m.droits === 'ok' ? '' : pill([m.droits === 'mineurs' ? 'Mineurs' : 'À vérifier', DROITS[m.droits || 'averifier'][1], DROITS[m.droits || 'averifier'][2]])}</span></button>`;
  const LIM = 18;
  // Rangement : marque, puis Page ou compte d'origine
  const group = (list, k, mq) => { const a = list.filter(m => mDossier(m) === k); return `<div class="mgrp"><div class="mgh">${k === '_app' ? ic('upload', 15) : cchip(dossierCanal(k), 18)}<b>${esc(dossierNom(k))}</b><span class="muted">${a.length} média${a.length > 1 ? 's' : ''}</span>${a.length > LIM ? `<button class="btn sm" data-a="mopen" data-mq="${mq}" data-dos="${k}">Tout voir</button>` : ''}</div><div class="mg">${a.slice(0, f.mdos ? a.length : LIM).map(card).join('')}</div></div>`; };
  const marqueBlock = x => { const list = ms.filter(m => m.marque === x.m.id); if (!list.length) return ''; const ks = [...new Set(list.map(mDossier))].sort((a, b) => (a === '_app') - (b === '_app') || list.filter(m => mDossier(m) === b).length - list.filter(m => mDossier(m) === a).length); return `<section class="mmq"><div class="mmh"><span class="dot" style="background:${x.m.couleur}"></span><h2>${esc(x.m.nom)}</h2><span class="muted">${list.length} média${list.length > 1 ? 's' : ''}</span>${!f.mmarque ? `<button class="btn sm" data-a="fset" data-f="mmarque" data-v="${x.m.id}">Ouvrir</button>` : ''}</div>${ks.map(k => group(list, k, x.m.id)).join('')}</section>`; };
  const tabs = `<div class="mtabs" role="tablist"><button class="mtab${!f.mmarque ? ' on' : ''}" data-a="mopen" data-mq="" data-dos="">Toutes les marques <span>${base.length}</span></button>${mqs.map(x => `<button class="mtab${f.mmarque === x.m.id ? ' on' : ''}" data-a="mopen" data-mq="${x.m.id}" data-dos=""><i style="background:${x.m.couleur}"></i>${esc(x.m.nom)} <span>${x.n}</span></button>`).join('')}</div>`;
  const sub = f.mmarque && dossiers.length > 1 ? `<div class="chips">${[{ k: '', n: inMq.length }].concat(dossiers).map(x => `<button class="fchip${(f.mdos || '') === x.k ? ' on' : ''}" data-a="mopen" data-mq="${f.mmarque}" data-dos="${x.k}">${x.k ? (x.k === '_app' ? '' : cchip(dossierCanal(x.k), 14) + ' ') + esc(dossierNom(x.k)) : 'Toutes les Pages'} · ${x.n}</button>`).join('')}</div>` : '';
  return shell(`
  <div class="pagehd"><div><h1>Médiathèque</h1><p>Photos, vidéos, logos et visuels, rangés par marque puis par Page d'origine · dans SharePoint</p></div><div class="chips">${isCom() && metaLinked() ? `<button class="btn" data-a="metaPhotos">${ic('download', 15)}Photos des réseaux</button>` : ''}<button class="btn p" data-a="newMedia">${ic('upload', 16)}Déposer</button></div></div>
  ${tabs}${sub}
  <div class="chips"><select class="fsel" data-f="mtype" aria-label="Type"><option value="">Tous les types</option>${opts(Object.entries(TYPES_MEDIA), f.mtype)}</select><select class="fsel" data-f="mdroits" aria-label="Droits"><option value="">Tous les droits</option>${opts(Object.entries(DROITS).map(([k, v]) => [k, v[0]]), f.mdroits)}</select>${nAv ? `<button class="fchip" data-a="fset" data-f="mdroits" data-v="averifier">${nAv} à vérifier</button>` : ''}</div>
  <div class="mlay">
    <div class="mcol">${ms.length ? mqs.map(marqueBlock).join('') : empty('Aucun média. Déposez vos premières photos avec « Déposer » ou importez celles de vos Pages avec « Photos des réseaux ».')}</div>
    ${det}
  </div>`, '<b>Médiathèque</b>');
}

/* ---------- Campagnes ---------- */
function campBudget(c) {
  const deps = D().depenses.filter(x => x.campagne === c.id);
  const eng = deps.filter(x => ['devis', 'commande'].includes(x.statut)).reduce((a, x) => a + (+x.montant || 0), 0);
  const real = deps.filter(x => ['facture', 'paye'].includes(x.statut)).reduce((a, x) => a + (+x.montant || 0), 0);
  const prev = Number(c.budget) || 0;
  return { prev, eng, real, reste: prev - eng - real };
}
function vCampagnes() {
  const cs = D().campagnes.slice().sort((a, b) => (b.debut || '').localeCompare(a.debut || ''));
  return shell(`
  <div class="pagehd"><div><h1>Campagnes</h1><p>Recrutement, événement, temps fort : objectifs, publications, budget et kit</p></div><button class="btn p" data-a="newCampagne">${ic('plus', 16)}Nouvelle campagne</button></div>
  ${cs.length ? `<div class="pgrid">${cs.map(c => { const b = campBudget(c); const ps = D().publications.filter(p => p.campagne === c.id); const on = c.debut <= today() && (!c.fin || c.fin >= today());
    return `<a class="pcard2" href="#/campagne/${c.id}" style="--pc:${marque(c.marque).couleur}"><div class="hd"><b class="tt">${esc(c.nom)}</b>${c.fin && c.fin >= today() ? `<span class="cdn">J-${days(today(), c.fin)}</span>` : ''}</div><div class="hd" style="font-size:12.5px"><span class="muted">${c.debut ? fmtD(c.debut) : ''}${c.fin ? ' → ' + fmtD(c.fin) : ''}</span>${on ? '<span class="pill" style="color:#067647;background:#E3F4EA">En cours</span>' : ''}</div><div class="chips">${mchip(c.marque, 1)}<span class="muted" style="font-size:12.5px">${ps.length} publication${ps.length > 1 ? 's' : ''}${b.prev ? ' · ' + eur(b.real + b.eng) + ' / ' + eur(b.prev) : ''}</span></div></a>`; }).join('')}</div>` : empty('Aucune campagne. Créez la première avec « Nouvelle campagne ».')}`, '<b>Campagnes</b>');
}
function vCampagne() {
  const c = D().campagnes.find(x => x.id === S.route.id);
  if (!c) return shell(empty('Campagne introuvable. <a href="#/campagnes">Retour</a>'), '');
  const ps = D().publications.filter(p => p.campagne === c.id).sort((a, b) => (a.date || '9').localeCompare(b.date || '9'));
  const b = campBudget(c);
  const et = c.etapes || [];
  const kit = (c.kit || []).map(id => D().medias.find(m => m.id === id)).filter(Boolean);
  const cur = et.findIndex(e => e.debut <= today() && (!e.fin || e.fin >= today()));
  const fr = et.length ? `<div class="frise">${et.map((e, i) => `<div class="fz ${e.fin && e.fin < today() ? 'done' : i === cur ? 'cur' : 'todo'}"><i></i><b>${esc(e.nom)}</b><small>${fmtDs(e.debut)}${e.fin ? ' → ' + fmtDs(e.fin) : ''}</small></div>`).join('')}</div>` : '';
  return shell(`
  <section class="card"><div class="hd" style="align-items:flex-start"><div style="display:flex;flex-direction:column;gap:6px;flex:1;min-width:0"><div class="chips">${mchip(c.marque)}</div><h1 style="font-size:24px;text-transform:uppercase">${esc(c.nom)}</h1><p class="muted" style="margin:0;font-size:13.5px">${c.debut ? fmtD(c.debut) : ''}${c.fin ? ' → ' + fmtD(c.fin) : ''}${c.public ? ' · public : ' + esc(c.public) : ''}${c.message ? ' · « ' + esc(c.message) + ' »' : ''}</p>${c.projet ? `<p style="margin:0;font-size:13.5px">${ic('flag', 14)} Projet lié : <a href="${esc((CFG.suiviUrl || '') + '#/projet/' + encodeURIComponent(c.projet.id))}" target="_blank" rel="noopener"><b>${esc(c.projet.nom)}</b></a></p>` : ''}</div>${c.fin && c.fin >= today() ? `<div class="count"><b>J-${days(today(), c.fin)}</b><span>fin le ${fmtD(c.fin)}</span></div>` : ''}</div>${fr}<div class="chips"><button class="btn sm" data-a="editCampagne" data-id="${c.id}">${ic('edit', 14)}Modifier</button><button class="btn sm" data-a="newPub" data-camp="${c.id}">${ic('plus', 14)}Publication</button></div></section>
  <div class="cgrid">
    <section class="card">${hd('Publications', ps.length)}${ps.map(p => `<a class="row rowlink" data-a="openPub" data-id="${p.id}">${dateBox(p.date)}<span class="cns">${(p.canaux || []).map(k => cchip(k, 20)).join('')}</span><span class="t"><b>${esc(p.titre)}</b></span>${pstp(p)}</a>`).join('') || '<p class="muted hempty">Aucune publication rattachée.</p>'}</section>
    <section class="card">${hd('Objectifs', null, null, `<button class="btn sm" data-a="objCampagne" data-id="${c.id}">${ic('edit', 14)}</button>`)}${(c.objectifs || []).map(o => { const pc = o.cible ? Math.round((+o.actuel || 0) * 100 / o.cible) : 0; return `<div class="obj"><div class="hd2"><span>${esc(o.libelle)}</span><b>${+o.actuel || 0} / ${+o.cible || 0}</b></div>${bar(pc, pc >= 100 ? '#067647' : '#1C1C68')}</div>`; }).join('') || '<p class="muted hempty">Aucun objectif chiffré.</p>'}</section>
    <section class="card">${hd('Budget')}${[['Prévisionnel', eur(b.prev)], ['Engagé', eur(b.eng)], ['Réalisé', eur(b.real)], ['Reste', `<span style="color:${b.reste < 0 ? '#B42318' : '#067647'}">${eur(b.reste)}</span>`]].map(([a, v]) => `<div class="kv"><span>${a}</span><b>${v}</b></div>`).join('')}${b.prev ? `<div class="bar"><i style="width:${Math.min(100, b.real * 100 / b.prev)}%"></i></div>` : ''}<button class="btn sm" data-a="newDepense" data-camp="${c.id}">${ic('plus', 14)}Dépense</button></section>
    <section class="card">${hd('Kit de campagne', kit.length || null, null, `<button class="btn sm" data-a="kitCampagne" data-id="${c.id}">${ic('plus', 14)}</button>`)}${kit.map(m => `<a class="row rowlink" data-a="goMedia" data-id="${m.id}">${ic(m.type === 'document' ? 'file' : 'image', 16)}<span class="t">${esc(m.titre || m.name)}</span>${m.webUrl && !DEMO ? '' : ''}</a>`).join('') || '<p class="muted hempty">Affiches, visuels, argumentaires : ajoutez-les depuis la médiathèque.</p>'}</section>
  </div>`, `<a href="#/campagnes">Campagnes</a> › <b>${esc(c.nom)}</b>`);
}

/* ---------- Presse ---------- */
function vPresse() {
  const d = D();
  const cps = d.communiques.slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const rts = d.retombees.slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const y = today().slice(0, 4);
  return shell(`
  <div class="pagehd"><div><h1>Presse et médias</h1><p>Contacts, communiqués et retombées</p></div><button class="btn p" data-a="newCommunique">${ic('plus', 16)}Nouveau communiqué</button></div>
  <div class="cgrid3">
    <section class="card">${hd('Carnet de contacts', d.contacts.length, null, `<button class="btn sm" data-a="newContact">${ic('plus', 14)}</button>`)}${d.contacts.slice().sort((a, b) => a.media.localeCompare(b.media, 'fr')).map(c => `<div class="row"><span class="cic" style="background:${c.type === 'radio' ? '#B54708' : c.type === 'tv' ? '#6941C6' : '#1C1C68'}">${ic(c.type === 'radio' ? 'radio' : 'news', 16)}</span><span class="t" data-a="editContact" data-id="${c.id}" style="cursor:pointer"><b>${esc(c.media)}</b><small>${esc([c.nom, c.role].filter(Boolean).join(' · '))}</small></span>${c.email ? `<a href="mailto:${esc(c.email)}" aria-label="E-mail">${ic('mail', 16)}</a>` : ''}${c.tel ? `<a href="tel:${esc(c.tel)}" aria-label="Téléphone">${ic('phone', 16)}</a>` : ''}</div>`).join('') || '<p class="muted hempty">Ajoutez vos contacts presse et radio.</p>'}</section>
    <section class="card">${hd('Communiqués', cps.length)}${cps.map(c => `<a class="row rowlink" data-a="editCommunique" data-id="${c.id}">${dateBox(c.date)}<span class="t"><b>${esc(c.titre)}</b><small>${(c.envoyes || []).length ? 'envoyé à ' + c.envoyes.length + ' média' + (c.envoyes.length > 1 ? 's' : '') : 'non envoyé'}</small></span>${pst(c.statut || 'redac')}</a>`).join('') || '<p class="muted hempty">Aucun communiqué.</p>'}<p class="muted" style="margin:0;font-size:12.5px">Le communiqué s'imprime sur le papier à en-tête de l'association et s'envoie depuis votre messagerie.</p></section>
    <section class="card">${hd('Revue de presse', null, null, `<span class="muted" style="font-size:12.5px">${y} : ${rts.filter(r => (r.date || '').startsWith(y)).length} retombée(s)</span><button class="btn sm" data-a="newRetombee">${ic('plus', 14)}</button>`)}${rts.map(r => `<div class="row"><span class="t" data-a="editRetombee" data-id="${r.id}" style="cursor:pointer"><b>${esc(r.titre)}</b><small>${esc(r.media || '')} · ${fmtD(r.date)}</small></span>${r.url ? `<a href="${esc(GUARD.safeHref(r.url))}" target="_blank" rel="noopener" aria-label="Lire">${ic('link', 16)}</a>` : ''}${pill(r.ton === 'neg' ? ['Négatif', '#B42318', '#FDECEA'] : r.ton === 'neutre' ? ['Neutre', '#475467', '#F2F4F7'] : ['Positif', '#067647', '#E3F4EA'])}</div>`).join('') || '<p class="muted hempty">Notez ici les articles et reportages qui parlent de l\'association.</p>'}</section>
  </div>`, '<b>Presse</b>');
}

/* ---------- Newsletter ---------- */
function vNewsletters() {
  const ns = D().newsletters.slice().sort((a, b) => (b.mois || '').localeCompare(a.mois || ''));
  return shell(`
  <div class="pagehd"><div><h1>Bénévole Info</h1><p>La newsletter des bénévoles, construite section par section</p></div><button class="btn p" data-a="newNewsletter">${ic('plus', 16)}Nouveau numéro</button></div>
  <section class="card">${ns.map(n => { const done = (n.sections || []).filter(s => s.fait).length; return `<a class="row rowlink" href="#/newsletter/${n.id}"><span class="date">${n.mois ? MOIS[+n.mois.slice(5) - 1].toUpperCase() : '—'}<small>${n.mois ? n.mois.slice(0, 4) : ''}</small></span><span class="t"><b>${esc(n.titre)}</b><small>${done} / ${(n.sections || []).length} sections prêtes${n.dateEnvoi ? ' · envoi le ' + fmtD(n.dateEnvoi) : ''}${n.ouverture ? ' · ' + n.ouverture + ' % d\'ouverture' : ''}</small></span>${pst(n.statut || 'redac')}</a>`; }).join('') || empty('Aucun numéro. Créez le premier avec « Nouveau numéro ».')}</section>`, '<b>Newsletter</b>');
}
function nlHtml(n) {
  const sec = (n.sections || []).filter(s => (s.texte || '').trim());
  return `<div style="font-family:Arial,Helvetica,sans-serif;max-width:620px;margin:0 auto;background:#ffffff;color:#101828"><div style="background:#1C1C68;color:#ffffff;padding:20px 24px"><div style="font-size:22px;font-weight:bold">Bénévole Info</div><div style="font-size:13px;color:#C9CBE6">${esc(n.titre)} · Secourir, Aider, Protéger</div></div><div style="padding:20px 24px">${sec.map(s => `<h2 style="font-size:17px;color:#1C1C68;margin:18px 0 6px">${esc(s.titre)}</h2><p style="font-size:14px;line-height:1.6;margin:0">${esc(s.texte).replace(/\n/g, '<br>')}</p>`).join('')}${n.cta && n.ctaUrl ? `<p style="margin:22px 0 0"><a href="${esc(GUARD.safeHref(n.ctaUrl))}" style="background:#1C1C68;color:#ffffff;padding:12px 18px;border-radius:8px;text-decoration:none;font-weight:bold">${esc(n.cta)}</a></p>` : ''}</div><div style="padding:14px 24px;font-size:11px;color:#475467;border-top:1px solid #E4E7EC">ASSDCA · 8 rue Léon Rogé, 76200 Dieppe · assdca.fr</div></div>`;
}
function vNewsletter() {
  const n = D().newsletters.find(x => x.id === S.route.id);
  if (!n) return shell(empty('Numéro introuvable. <a href="#/newsletter">Retour</a>'), '');
  const secs = n.sections || [];
  const i = Math.min(S.sel.nls || 0, secs.length - 1);
  const s = secs[i];
  return shell(`
  <div class="pagehd"><div><h1>${esc(n.titre)}</h1><p>${(n.sections || []).filter(x => x.fait).length} / ${secs.length} sections prêtes</p></div><div class="chips"><button class="btn" data-a="copyNl" data-id="${n.id}">${ic('copy', 15)}Copier pour AssoConnect</button><button class="btn p" data-a="sendNl" data-id="${n.id}">${ic('send', 15)}Programmer l'envoi</button></div></div>
  <div class="nlgrid">
    <section class="card">${secs.map((x, k) => `<button class="nls${k === i ? ' on' : ''}" data-a="nlSec" data-v="${k}"><span class="ck ${x.fait ? 'ok' : ''}">${x.fait ? ic('check', 12) : k + 1}</span><span class="t"><b>${esc(x.titre)}</b><small>${esc((x.texte || '').slice(0, 50)) || 'à rédiger'}</small></span></button>`).join('')}<button class="btn ghost sm" data-a="nlAddSec" data-id="${n.id}">+ Section</button></section>
    <section class="card">${s ? `<input class="titlein" style="font-size:18px" data-nlt="${i}" value="${esc(s.titre)}" aria-label="Titre de la section"><label class="fl">Texte<textarea data-nl="${i}" rows="12" placeholder="Rédigez cette section…">${esc(s.texte || '')}</textarea></label><label class="cbrow"><input type="checkbox" class="check" data-nlf="${i}" ${s.fait ? 'checked' : ''}>Section prête</label>` : ''}
      <div class="kv"><span>Bouton d'appel à l'action</span><b><input class="inl" data-nlk="cta" value="${esc(n.cta || '')}" placeholder="ex. Je m'inscris"></b></div><div class="kv"><span>Lien du bouton</span><b><input class="inl" data-nlk="ctaUrl" value="${esc(n.ctaUrl || '')}" placeholder="https://…"></b></div></section>
    <div class="col"><span class="slab">Aperçu</span><div class="nlprev">${nlHtml(n)}</div>
      <section class="card">${hd('Envoi')}${[['Statut', pst(n.statut || 'redac')], ['Envoi prévu', n.dateEnvoi ? fmtD(n.dateEnvoi) : '—'], ['Taux d\'ouverture', n.ouverture ? n.ouverture + ' %' : '—'], ['Taux de clics', n.clics ? n.clics + ' %' : '—']].map(([a, b]) => `<div class="kv"><span>${a}</span><b>${b}</b></div>`).join('')}<button class="btn sm" data-a="resNl" data-id="${n.id}">${ic('chart', 14)}Saisir les résultats</button></section></div>
  </div>`, `<a href="#/newsletter">Newsletter</a> › <b>${esc(n.titre)}</b>`);
}


/* ---------- Budget : calculs ---------- */
const isEng = x => ['devis', 'commande'].includes(x.statut);
const isReal = x => ['facture', 'paye'].includes(x.statut);
const sum = (a, f = x => +x.montant || 0) => a.reduce((s, x) => s + f(x), 0);
function budgetYear(y) {
  const b = (D().reglages.budgets || {})[y] || {};
  const deps = D().depenses.filter(x => (x.date || '').startsWith(y));
  return { prev: Object.values(b).reduce((a, v) => a + (+v || 0), 0), eng: sum(deps.filter(isEng)), real: sum(deps.filter(isReal)), deps, b };
}

/* ---------- Statistiques et bilan annuel ---------- */
const perC = (p, k, f, cpt) => cpt && ((p.parts || {})[k] || {})[cpt] ? +p.parts[k][cpt][f] || 0 : p.stats && p.stats[k] ? +p.stats[k][f] || 0 : (p.canaux || []).length === 1 ? +p[f] || 0 : 0;
function dataStart() { const ds = D().publications.filter(p => p.statut === 'pub' && p.date).map(p => p.date).sort(); return ds[0] || ''; }
// Une année n'est comparable que si l'application contient ses données depuis janvier
const covered = y => { const d0 = dataStart(); return !!d0 && d0 <= `${y}-01-31`; };
// Filtres des statistiques : marque, canal, Page ou compte
const statF = () => { const f = S.filt; const c = f.scpt ? compteById(f.scpt) : null; return { marque: f.smq || '', canal: c ? c.canal : (f.scan || ''), compte: c, actif: !!(f.smq || f.scan || c) }; };
const statKeep = p => { const f = statF(); return (!f.marque || p.marque === f.marque) && (!f.canal || (p.canaux || []).includes(f.canal)) && (!f.compte || pubCibles(p).includes('c:' + f.compte.id)); };
const statVal = (p, k) => { const f = statF(); return f.canal ? perC(p, f.canal, k, f.compte && f.compte.id) : +p[k] || 0; };
const statLabel = () => { const f = statF(); return [f.marque ? marque(f.marque).nom : '', f.compte ? cibleLabel('c:' + f.compte.id) : f.canal ? CANAUX[f.canal][0] : ''].filter(Boolean).join(' · '); };
function yearData(y, until) {
  const d = D(), F = statF(), upto = x => !until || (x || '') <= until;
  const ps = d.publications.filter(p => p.statut === 'pub' && (p.date || '').startsWith(y) && upto(p.date) && statKeep(p));
  const portee = sum(ps, p => statVal(p, 'portee')), inter = sum(ps, p => statVal(p, 'interactions'));
  const nls = d.newsletters.filter(n => (n.mois || '').startsWith(y));
  const nlo = nls.filter(n => n.ouverture);
  const rts = d.retombees.filter(r => (r.date || '').startsWith(y) && upto(r.date));
  const bd = budgetYear(y);
  return {
    y, ps, ok: covered(y), n: ps.length, portee, inter, eng: portee ? inter * 100 / portee : null,
    // Avec un filtre, seuls les indicateurs des publications ont un sens (presse, newsletter et budget ne sont pas rattachés à une Page)
    presse: F.actif ? null : rts.length, communiques: F.actif ? null : d.communiques.filter(c => (c.date || '').startsWith(y)).length,
    nl: F.actif ? null : nls.filter(n => n.statut === 'pub' || n.dateEnvoi).length, nlOuv: F.actif ? null : nlo.length ? sum(nlo, n => +n.ouverture || 0) / nlo.length : null,
    campagnes: F.actif && !F.marque ? null : d.campagnes.filter(c => (c.debut || '').startsWith(y) && (!F.marque || c.marque === F.marque)).length,
    prev: F.actif ? null : bd.prev, real: F.actif ? null : bd.real, cpp: !F.actif && portee && bd.real ? bd.real * 1000 / portee : null,
    mois: MOIS.map((m, i) => { const k = `${y}-${pad(i + 1)}`; const a = ps.filter(p => monthKey(p.date) === k); return { n: a.length, portee: sum(a, p => statVal(p, 'portee')), inter: sum(a, p => statVal(p, 'interactions')) }; }),
    canaux: Object.keys(CANAUX).filter(k => !F.canal || k === F.canal).map(k => { const a = ps.filter(p => (p.canaux || []).includes(k)); return { k, n: a.length, r: sum(a, p => perC(p, k, 'portee')), i: sum(a, p => perC(p, k, 'interactions')) }; }).filter(x => x.n)
  };
}
const evo = (a, b) => b ? Math.round((a - b) * 100 / b) : null;
const evoTxt = (a, b, inv) => { const e = evo(a, b); if (e == null) return ''; const good = inv ? e <= 0 : e >= 0; return `<span style="color:${e === 0 || inv === 2 ? '#475467' : good ? '#067647' : '#B42318'}">${e > 0 ? '+' : ''}${e} %</span>`; };
const nf = v => v == null ? '—' : Math.round(v).toLocaleString('fr-FR');
// En janvier, les statistiques s'ouvrent sur l'année qui vient de se terminer : la nouvelle est encore presque vide
const enJanvier = () => today().slice(5, 7) === '01';
const statAn = () => S.filt.san || String(+today().slice(0, 4) - (enJanvier() && D().publications.some(p => p.statut === 'pub' && (p.date || '').slice(0, 4) === String(+today().slice(0, 4) - 1)) ? 1 : 0));
const janvierNote = () => { const a = today().slice(0, 4); return enJanvier() && statAn() !== a ? `<div class="notice okn">${ic('chart', 18)}<span>L'année ${a} commence : vous voyez ${statAn()}, décembre compris.</span><button class="btn sm" data-a="fset" data-f="san" data-v="${a}">Voir ${a}</button></div>` : ''; };
const statYears = () => [...new Set([today().slice(0, 4), ...D().publications.map(p => (p.date || '').slice(0, 4)).filter(Boolean), ...D().depenses.map(x => (x.date || '').slice(0, 4)).filter(Boolean)])].sort().reverse();
const pct1 = v => v == null ? '—' : v.toFixed(1).replace('.', ',') + ' %';
const BILAN_ROWS = [
  ['Publications parues', x => x.n, nf], ['Personnes touchées', x => x.portee, nf], ['Interactions', x => x.inter, nf],
  ['Taux d\'engagement (interactions / personnes touchées)', x => x.eng, pct1, 'pts'],
  ['Campagnes lancées', x => x.campagnes, nf],
  ['Communiqués de presse', x => x.communiques, nf], ['Retombées presse', x => x.presse, nf],
  ['Newsletters envoyées', x => x.nl, nf], ['Ouverture moyenne newsletter', x => x.nlOuv, v => v == null ? '—' : Math.round(v) + ' %', 'pts'],
  ['Budget réalisé', x => x.real, v => eur(v), 2], ['Coût pour 1 000 personnes touchées', x => x.cpp, v => v == null ? '—' : v.toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' €', 1]
];
// Évolution d'un indicateur : en % (ou en points pour un taux), seulement si les deux années sont comparables
function evoCell(a, b, kind, color, ca, cb) {
  if (!ca || !cb || a == null || b == null || !b) return '—';
  const v = kind === 'pts' ? a - b : (a - b) * 100 / b;
  const t = kind === 'pts' ? `${v > 0 ? '+' : ''}${v.toFixed(1).replace('.', ',')} pt` : `${v > 0 ? '+' : ''}${Math.round(v)} %`;
  if (!color) return t;
  const good = kind === 1 ? v <= 0 : v >= 0;
  return `<span style="color:${Math.abs(v) < 0.5 || kind === 2 ? '#475467' : good ? '#067647' : '#B42318'}">${t}</span>`;
}
function bilanTable(cols, color) {
  const last = cols[cols.length - 1], prev = cols[cols.length - 2];
  const rows = BILAN_ROWS.filter(([, f]) => cols.some(c => f(c)));
  const evoOk = prev && prev.ok && last.ok;
  return `<table class="tbl bil"><thead><tr><th>Indicateur</th>${cols.map(c => `<th class="n">${c.y}</th>`).join('')}${prev ? `<th class="n">Évolution ${prev.y} → ${last.y}</th>` : ''}</tr></thead><tbody>${rows.map(([l, f, fmt, kind]) => `<tr><td>${l}</td>${cols.map(c => `<td class="n">${fmt(f(c))}</td>`).join('')}${prev ? `<td class="n"><b>${evoOk ? evoCell(f(last), f(prev), kind, color, true, true) : '—'}</b></td>` : ''}</tr>`).join('')}</tbody></table>`;
}
function coverNote(cols) {
  const y = cols[cols.length - 1].y, y0 = String(+y - 1), d0 = dataStart();
  if (covered(y0) || !d0 || d0 > `${y}-12-31`) return '';
  return `Les années antérieures à ${d0.slice(0, 4) === y ? y : +d0.slice(0, 4) + 1} ne figurent pas : l'application ne contient les publications qu'à partir du ${fmtD(d0)}. Importez l'historique Facebook et Instagram sur 2 ou 3 ans pour les comparer.`;
}
const bilanCols = y => statYears().filter(x => x <= y).slice(0, 4).reverse().map(yearData).filter((c, i, a) => i === a.length - 1 || (c.ok && (c.n || c.real)));
/* Graphique mois par mois : courbe de l'année, année précédente en pointillés gris pour comparer */
// Échelle lisible : 4 intervalles égaux, pas entier (1, 2, 2,5, 3, 4, 5 × 10ⁿ)
const niceMax = v => { const raw = Math.max(v, 1) / 4; const p = Math.pow(10, Math.floor(Math.log10(raw))); const step = [1, 2, 2.5, 3, 4, 5, 10].map(k => k * p).find(st => st >= raw && Number.isInteger(st)) || Math.ceil(raw); return step * 4; };
const SDEF = [
  ['n', 'Publications', 'send', '#2E5BBA', 'Ce que <b>nous</b> avons publié : le nombre de messages parus. Le même message sur deux Pages peut compter deux fois.'],
  ['portee', 'Personnes', 'users', '#0E9384', 'Ceux qui ont <b>vu</b> : le nombre de personnes à qui la publication s\'est affichée. Quelqu\'un qui voit trois publications compte trois fois.'],
  ['inter', 'Interactions', 'chart', '#7A5AF8', 'Ceux qui ont <b>réagi</b> : j\'aime, commentaires et partages, plus les enregistrements sur Instagram.']
];
function monthChart(cur, old, y, y0, met) {
  const lastM = y === today().slice(0, 4) ? +today().slice(5, 7) : y > today().slice(0, 4) ? 0 : 12;
  const c = cur.slice(0, lastM);
  const top = niceMax(Math.max(1, ...c, ...(old || [])) * 1.12);
  const X = i => (i + 0.5) * 100 / 12, Y = v => 100 - v * 100 / top;
  const line = arr => arr.map((v, i) => `${(X(i) * 12).toFixed(1)},${(Y(v) * 10).toFixed(1)}`).join(' ');
  const area = c.length ? `${(X(0) * 12).toFixed(1)},1000 ${line(c)} ${(X(c.length - 1) * 12).toFixed(1)},1000` : '';
  const unit = met === 'n' ? 'publication' : met === 'portee' ? 'personne touchée' : 'interaction';
  const fmt = v => `${nf(v)} ${unit}${v > 1 ? 's' : ''}`;
  const best = c.length ? c.indexOf(Math.max(...c)) : -1;
  const ticks = [0, 0.25, 0.5, 0.75, 1].map(t => t * top);
  return `<div class="lc" role="img" aria-label="Évolution mensuelle ${y}${old ? ' comparée à ' + y0 : ''}">
    <div class="lc-y">${ticks.slice().reverse().map(t => `<span>${nf(t)}</span>`).join('')}</div>
    <div class="lc-plot">
      ${ticks.map(t => `<i class="lc-g" style="top:${Y(t)}%"></i>`).join('')}
      <svg viewBox="0 0 1200 1000" preserveAspectRatio="none" aria-hidden="true">
        <defs><linearGradient id="lcg" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#2E5BBA" stop-opacity=".28"/><stop offset="1" stop-color="#2EC4B6" stop-opacity=".04"/></linearGradient></defs>
        ${c.length ? `<polygon points="${area}" fill="url(#lcg)"/>` : ''}
        ${old ? `<polyline points="${line(old)}" fill="none" stroke="#E8590C" stroke-width="2" stroke-dasharray="6 5" vector-effect="non-scaling-stroke" stroke-linejoin="round"/>` : ''}
        ${c.length ? `<polyline points="${line(c)}" fill="none" stroke="#2E5BBA" stroke-width="2.5" vector-effect="non-scaling-stroke" stroke-linejoin="round" stroke-linecap="round"/>` : ''}
      </svg>
      ${c.map((v, i) => `<b class="lc-d" style="left:${X(i)}%;top:${Y(v)}%"></b>`).join('')}
      ${best >= 0 && c[best] ? `<span class="lc-v" style="left:${X(best)}%;top:${Y(c[best])}%">${nf(c[best])}</span>` : ''}
      ${MOIS.map((m, i) => `<div class="lc-h" style="left:${i * 100 / 12}%"><div class="lc-tip"><b>${MOIS_L[i]}</b>${i < lastM ? `<span><i style="background:#2E5BBA"></i>${y} : ${fmt(cur[i])}</span>` : `<span class="muted">${y} : à venir</span>`}${old ? `<span><i style="background:#E8590C"></i>${y0} : ${fmt(old[i])}</span>` : ''}</div></div>`).join('')}
    </div>
    <div class="lc-x">${MOIS.map(m => `<span data-i="${m[0].toUpperCase()}"><em>${m}</em></span>`).join('')}</div>
  </div>
  <div class="lc-leg"><span><i class="ln"></i>${y}</span>${old ? `<span><i class="ln dash"></i>${y0}</span>` : ''}<span class="muted">Survolez un mois pour le détail.</span></div>`;
}
/* Abonnés par Page : dernier relevé, évolution sur 30 jours et depuis janvier */
function followersCard() {
  const F = statF(), ab = ((D().reglages.meta || {}).abonnes || []);
  if (!ab.length) return '';
  const cs = allComptes().filter(c => (c.meta || c.canal === 'tiktok') && (!F.marque || c.marque === F.marque) && (!F.canal || c.canal === F.canal) && (!F.compte || c.id === F.compte.id));
  const rows = cs.map(c => {
    const pts = ab.filter(a => a.id === c.id); if (!pts.length) return '';
    const last = pts[pts.length - 1];
    const at = d => { const p = pts.filter(a => a.date <= d); return p.length ? p[p.length - 1].n : null; };
    const d30 = at(addDays(today(), -30)), dj = at(today().slice(0, 4) + '-01-01') ?? pts[0].n;
    const sp = pts.filter(a => a.date >= addDays(today(), -180));
    const lo = Math.min(...sp.map(a => a.n)), hi = Math.max(...sp.map(a => a.n));
    const spark = sp.length > 1 ? `<svg viewBox="0 0 100 28" preserveAspectRatio="none" class="spk" aria-hidden="true"><polyline points="${sp.map((a, i) => `${(i * 100 / (sp.length - 1)).toFixed(1)},${(26 - (hi > lo ? (a.n - lo) * 24 / (hi - lo) : 12)).toFixed(1)}`).join(' ')}" fill="none" stroke="${CANAUX[c.canal][2]}" stroke-width="2" vector-effect="non-scaling-stroke"/></svg>` : '<span class="muted" style="font-size:12px">historique à venir</span>';
    const dv = (a, b) => b == null || b === a ? '<span class="muted">—</span>' : `<b style="color:${a > b ? '#067647' : '#B42318'}">${a > b ? '+' : ''}${nf(a - b)}</b>`;
    return `<tr><td>${cchip(c.canal, 18)} ${esc(c.nom)}<br><small class="muted">${esc(marque(c.marque).nom)}</small></td><td><b>${nf(last.n)}</b></td><td>${dv(last.n, d30)}</td><td>${dv(last.n, dj)}</td><td class="hide-m">${spark}</td></tr>`;
  }).join('');
  if (!rows) return '';
  return `<section class="card">${hd('Abonnés par Page')}<div class="tblw"><table class="tbl"><thead><tr><th>Page ou compte</th><th>Abonnés</th><th>30 derniers jours</th><th>Depuis janvier</th><th class="hide-m">6 derniers mois</th></tr></thead><tbody>${rows}</tbody></table></div><p class="muted" style="margin:0;font-size:12.5px">Relevé à chaque mise à jour automatique. Facebook fournit aussi l'historique de ses Pages sur 90 jours ; pour Instagram, l'historique se construit à partir du premier relevé.</p></section>`;
}
/* Meilleurs moments pour publier : interactions moyennes par jour et par créneau */
const SLOTS = [['Matin', 6, 11], ['Midi', 11, 14], ['Après-midi', 14, 18], ['Soir', 18, 24]];
function bestTimesCard() {
  const F = statF();
  const ps = D().publications.filter(p => p.statut === 'pub' && p.heure && p.date && p.date >= addDays(today(), -730) && statKeep(p) && (p.interactions || (p.stats && Object.keys(p.stats).length)));
  if (ps.length < 8) return '';
  const days = [1, 2, 3, 4, 5, 6, 0];
  const cell = {}; ps.forEach(p => { const h = +p.heure.slice(0, 2); const sl = SLOTS.findIndex(([, a, b]) => h >= a && h < b); if (sl < 0) return; const k = parseD(p.date).getDay() + '_' + sl; (cell[k] = cell[k] || []).push(statVal(p, 'interactions')); });
  const avg = a => a.reduce((x, y) => x + y, 0) / a.length;
  const vals = Object.values(cell).filter(a => a.length >= 2).map(avg); const mx = Math.max(1, ...vals);
  let best = null; Object.entries(cell).forEach(([k, a]) => { if (a.length >= 3 && (!best || avg(a) > best.v)) best = { k, v: avg(a), n: a.length }; });
  const jour = i => JOURS[i].charAt(0).toUpperCase() + JOURS[i].slice(1);
  const grid = `<div class="bt"><span></span>${SLOTS.map(s => `<span class="bth">${s[0]}<small>${s[1]} h – ${s[2] === 24 ? 'minuit' : s[2] + ' h'}</small></span>`).join('')}${days.map(d => `<span class="btd">${jour(d).slice(0, 3)}.</span>${SLOTS.map((s, i) => { const a = cell[d + '_' + i] || []; const v = a.length ? avg(a) : 0; const t = a.length >= 2 ? v / mx : 0; return `<span class="btc${best && best.k === d + '_' + i ? ' best' : ''}${t > 0.55 ? ' dk' : ''}" style="--t:${t.toFixed(2)}" title="${jour(d)} ${s[0].toLowerCase()} : ${a.length ? nf(v) + ' interactions en moyenne sur ' + a.length + ' publication' + (a.length > 1 ? 's' : '') : 'aucune publication'}">${a.length >= 2 ? nf(v) : a.length ? '·' : ''}</span>`; }).join('')}`).join('')}</div>`;
  const [bd, bs] = best ? best.k.split('_').map(Number) : [];
  return `<section class="card">${hd('Meilleurs moments pour publier')}${best ? `<p style="margin:0;font-size:14px">C'est le <b>${jour(bd).toLowerCase()} ${SLOTS[bs][0].toLowerCase()}</b> que vos publications${F.actif ? ' (' + esc(statLabel()) + ')' : ''} suscitent le plus de réactions : <b>${nf(best.v)} interactions</b> en moyenne, sur ${best.n} publications.</p>` : ''}${grid}<p class="muted" style="margin:0;font-size:12.5px">Interactions moyennes par publication sur les deux dernières années, selon le jour et l'heure de diffusion. Les cases plus foncées marchent mieux ; une case n'est colorée qu'à partir de 2 publications.</p></section>`;
}
/* Rapport mensuel : le mois écoulé comparé au mois précédent, à envoyer au bureau */
function rapportData(mk) {
  const d = D(), prevMk = (() => { const [y, m] = mk.split('-').map(Number); const t = new Date(y, m - 2, 1); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}`; })();
  const pubs = k => d.publications.filter(p => p.statut === 'pub' && monthKey(p.date) === k);
  const cur = pubs(mk), prev = pubs(prevMk);
  const tot = (a, f) => sum(a, p => +p[f] || 0);
  const y = mk.slice(0, 4), bd = budgetYear(y);
  const next = d.publications.filter(p => ['prog', 'valid'].includes(p.statut) && p.date >= today()).sort((a, b) => (a.date + (a.heure || '')).localeCompare(b.date + (b.heure || ''))).slice(0, 8);
  return { mk, prevMk, n: cur.length, n0: prev.length, portee: tot(cur, 'portee'), portee0: tot(prev, 'portee'), inter: tot(cur, 'interactions'), inter0: tot(prev, 'interactions'),
    marques: d.reglages.marques.map(m => [m.nom, cur.filter(p => p.marque === m.id).length]).filter(x => x[1]),
    top: cur.slice().sort((a, b) => (+b.interactions || 0) - (+a.interactions || 0)).filter(p => p.interactions).slice(0, 3),
    budget: bd, next, presse: d.retombees.filter(r => monthKey(r.date) === mk).length };
}
function rapportHtml(mk) {
  const r = rapportData(mk), [yy, mm] = mk.split('-').map(Number), nomMois = MOIS_L[mm - 1] + ' ' + yy;
  const ev = (a, b) => { if (!b) return ''; const e = Math.round((a - b) * 100 / b); return ` <span style="color:${e >= 0 ? '#067647' : '#B42318'};font-size:12px">${e > 0 ? '+' : ''}${e} %</span>`; };
  const box = (v, l, c) => `<td style="padding:12px;border-radius:10px;background:#F7F8FC;border-top:4px solid ${c};width:33%"><div style="font-size:22px;font-weight:800;color:#101828">${v}</div><div style="font-size:12.5px;color:#475467">${l}</div></td>`;
  const url = appUrl();
  return `<div style="font-family:Arial,Helvetica,sans-serif;max-width:640px;color:#101828"><div style="background:#1C1C68;color:#fff;padding:16px 20px;border-radius:10px 10px 0 0"><div style="font-size:18px;font-weight:bold">Communication ASSDCA · rapport de ${nomMois}</div><div style="font-size:12.5px;color:#C9CBE6">Secourir, Aider, Protéger</div></div><div style="border:1px solid #E4E7EC;border-top:0;padding:18px 20px;border-radius:0 0 10px 10px">
  <table style="width:100%;border-collapse:separate;border-spacing:8px 0;margin:0 -8px 14px"><tr>${box(r.n + ev(r.n, r.n0), 'publications parues', '#2E5BBA')}${box(nf(r.portee) + ev(r.portee, r.portee0), 'personnes touchées', '#0E9384')}${box(nf(r.inter) + ev(r.inter, r.inter0), 'interactions', '#7A5AF8')}</tr></table>
  <p style="margin:0 0 6px;font-size:12px;color:#475467">Évolutions par rapport à ${MOIS_L[+r.prevMk.slice(5) - 1]}.${r.presse ? ` ${r.presse} retombée${r.presse > 1 ? 's' : ''} presse ce mois-ci.` : ''}</p>
  ${r.marques.length ? `<p style="margin:12px 0 4px;font-weight:bold;color:#1C1C68">Par marque</p><p style="margin:0;font-size:14px">${r.marques.map(([n, k]) => `${esc(n)} : ${k}`).join(' · ')}</p>` : ''}
  ${r.top.length ? `<p style="margin:14px 0 4px;font-weight:bold;color:#1C1C68">Publications les plus engageantes</p>${r.top.map(p => `<p style="margin:0 0 4px;font-size:14px">${fmtD(p.date)} · ${esc(p.titre)} · <b>${nf(+p.interactions)} interactions</b></p>`).join('')}` : ''}
  ${r.budget.prev ? `<p style="margin:14px 0 4px;font-weight:bold;color:#1C1C68">Budget ${yy}</p><p style="margin:0;font-size:14px">${eur(r.budget.real + r.budget.eng)} engagés ou réalisés sur ${eur(r.budget.prev)} (${Math.round((r.budget.real + r.budget.eng) * 100 / r.budget.prev)} %).</p>` : ''}
  ${r.next.length ? `<p style="margin:14px 0 4px;font-weight:bold;color:#1C1C68">À venir</p>${r.next.map(p => `<p style="margin:0 0 4px;font-size:14px">${fmtD(p.date)}${p.heure ? ' à ' + p.heure : ''} · ${esc(p.titre)} · ${esc(marque(p.marque).nom)}${p.statut === 'valid' ? ' <i style="color:#B54708">(en attente d\'approbation)</i>' : ''}</p>`).join('')}` : ''}
  <p style="margin:18px 0 0"><a href="${url}#/stats" style="display:inline-block;background:#1C1C68;color:#fff;text-decoration:none;padding:11px 18px;border-radius:8px;font-weight:bold;font-size:14px">Voir les statistiques</a></p></div></div>`;
}
const prevMonth = () => { const t = new Date(); t.setDate(1); t.setMonth(t.getMonth() - 1); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}`; };
function autoCard() {
  const a = D().reglages.auto || {}, adm = isAdmin();
  const dest = (a.destinataires || []);
  return `<section class="card">${hd('Rappels et rapport mensuel')}
    <label class="cbrow"><input type="checkbox" class="check" data-auto="rappels" ${a.rappels !== false ? 'checked' : ''} ${adm ? '' : 'disabled'}>Rappels chaque matin : approbation en attente depuis plus de 48 h, diffusion prévue le lendemain</label>
    <label class="cbrow"><input type="checkbox" class="check" data-auto="rapport" ${a.rapport !== false ? 'checked' : ''} ${adm ? '' : 'disabled'}>Rapport mensuel envoyé le 1er du mois</label>
    <div class="kv"><span>Destinataires du rapport</span><b>${dest.length ? dest.map(esc).join(', ') : 'à choisir'}</b></div>
    <div class="chips">${adm ? `<button class="btn sm" data-a="editDest">${ic('edit', 14)}Destinataires</button>` : ''}<button class="btn sm" data-a="previewRapport">${ic('eye', 14)}Voir le rapport de ${MOIS_L[+prevMonth().slice(5) - 1]}</button>${adm && dest.length ? `<button class="btn sm p" data-a="sendRapport">${ic('send', 14)}L'envoyer maintenant</button>` : ''}</div>
    <p class="muted" style="margin:0;font-size:12.5px">Les envois automatiques partent chaque matin de la messagerie du président, même si personne n'ouvre l'application.</p></section>`;
}
function vStats() {
  const y = statAn(), y0 = String(+y - 1);
  // Année en cours : comparaison à date avec l'année précédente
  const aDate = y === today().slice(0, 4), lim = aDate ? `${y0}-${today().slice(5)}` : null;
  const cur = yearData(y), old = yearData(y0, lim), oldFull = lim ? yearData(y0) : old;
  const years = statYears();
  const cols = bilanCols(y);
  const cmpOk = cur.ok && old.ok;
  const met = S.sel.smet || 'n';
  const mx = Math.max(1, ...cur.mois.map(m => m[met]), ...(cur.ok && old.ok ? oldFull.mois.map(m => m[met]) : []));
  const top = cur.ps.slice().sort((a, b) => statVal(b, 'interactions') - statVal(a, 'interactions')).filter(p => statVal(p, 'interactions')).slice(0, 5);
  const F = statF();
  const cptOpts = allComptes().filter(c => ['facebook', 'instagram', 'tiktok', 'linkedin'].includes(c.canal) && (!F.marque || c.marque === F.marque)).map(c => [c.id, `${CANAUX[c.canal][0]} · ${c.nom}`]);
  const filtres = `<div class="sfilt"><select class="fsel" data-f="smq" aria-label="Marque"><option value="">Toutes les marques</option>${marqueOpts(S.filt.smq)}</select><select class="fsel" data-f="scan" aria-label="Canal"><option value="">Tous les canaux</option>${opts(Object.entries(CANAUX).map(([k, v]) => [k, v[0]]), S.filt.scan)}</select><select class="fsel" data-f="scpt" aria-label="Page ou compte"><option value="">Toutes les Pages et comptes</option>${opts(cptOpts, S.filt.scpt)}</select>${F.actif ? `<button class="btn sm" data-a="statReset">Effacer les filtres</button>` : ''}</div>`;
  const byMq = D().reglages.marques.map(m => ({ m, n: cur.ps.filter(p => p.marque === m.id).length })).filter(x => x.n);
  const k = (v, l, a, b, inv, acc) => kpi(v, l, cmpOk && b ? evoTxt(a, b, inv) + ` <span class="muted" style="font-weight:400">vs ${y0}${aDate ? ' à date' : ''}</span>` : '', '#1C1C68', '#475467', acc);
  return shell(`
  <div class="pagehd"><div><h1>Statistiques ${y}</h1><p>${F.actif ? esc(statLabel()) + ' · ' : ''}bilan de l'année et comparaison avec ${y0}</p></div><div class="chips">${metaLinked() ? `<span class="autosync" title="Les statistiques Facebook et Instagram se mettent à jour seules, au plus toutes les 6 heures">${ic('refresh', 14)}${S.metaRun ? 'Mise à jour en cours…' : (D().reglages.meta || {}).derniere ? 'Mis à jour automatiquement le ' + new Date(D().reglages.meta.derniere).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) : 'Mise à jour automatique'}</span>` : ''}${majBouton()}<a class="btn" href="#/tiktok">${cchip('tiktok', 16)}Relevé TikTok</a><a class="btn p" href="#/bilan">${ic('file', 15)}Bilan détaillé</a><select class="fsel" data-f="san" aria-label="Année">${opts(years.map(x => [x, x]), y)}</select></div></div>
  ${janvierNote()}
  ${filtres}
  <div class="kpis">${k(cur.n, 'publications parues', cur.n, old.n, 0, ['#2E5BBA', 'send'])}${k(nf(cur.portee), 'personnes touchées', cur.portee, old.portee, 0, ['#0E9384', 'users'])}${k(nf(cur.inter), 'interactions', cur.inter, old.inter, 0, ['#7A5AF8', 'chart'])}${F.actif ? k(pct1(cur.eng), 'taux d\'engagement', cur.eng, old.eng, 0, ['#E8590C', 'flag']) : k(cur.presse, 'retombées presse', cur.presse, old.presse, 0, ['#E8590C', 'news'])}</div>
  ${!cmpOk && old.n + cur.n ? `<div class="notice">${ic('alert', 18)}<span>${old.ok ? `${y} est incomplète dans l'application` : `${y0} est incomplète dans l'application (publications enregistrées à partir du ${fmtD(dataStart())})`} : les évolutions ne sont pas calculées. ${metaLinked() ? '<button class="btn sm" data-a="metaImport">Importer l\'historique sur 2 ou 3 ans</button>' : 'Importez l\'historique Facebook et Instagram pour comparer les années.'}</span></div>` : ''}
  <section class="card">${hd(cmpOk ? `Mois par mois : ${y} et ${y0}` : `Mois par mois : ${y}`, null, null, `<div class="seg" style="min-width:300px">${[['n', 'Publications'], ['portee', 'Personnes'], ['inter', 'Interactions']].map(([a, l]) => `<button class="${met === a ? 'on' : ''}" data-a="smet" data-v="${a}">${l}</button>`).join('')}</div>`)}
    ${monthChart(cur.mois.map(m => m[met]), cmpOk ? oldFull.mois.map(m => m[met]) : null, y, y0, met)}
    <div class="sdef"><b>Que veulent dire ces trois chiffres ?</b><div>${SDEF.map(([k, t, i, c, x]) => `<button class="${met === k ? 'on' : ''}" data-a="smet" data-v="${k}" aria-pressed="${met === k}" style="--c:${c}"><span>${ic(i, 16)}${t}</span><small>${x}</small></button>`).join('')}</div><small class="muted">Les résultats sont comptés dans le mois où la publication est parue.</small></div></section>
  <div class="cgrid">${bestTimesCard()}${followersCard()}</div>
  <section class="card">${hd('Bilan annuel comparé', null, null, `<span class="muted" style="font-size:12.5px">${cols.length > 1 ? cols.length + ' années' : 'les années précédentes apparaîtront ici'}</span>`)}<div class="tblw">${bilanTable(cols, true)}</div>${coverNote(cols) ? `<p class="muted" style="margin:0;font-size:12.5px">${coverNote(cols)}</p>` : ''}</section>
  <div class="cgrid">
    <section class="card">${hd('Par canal en ' + y)}${cur.canaux.length ? `<div class="tblw"><table class="tbl"><thead><tr><th>Canal</th><th>Publ.</th><th>Personnes</th><th>Interactions</th><th>vs ${y0}</th></tr></thead><tbody>${cur.canaux.map(x => { const o = old.canaux.find(c => c.k === x.k); return `<tr><td>${cchip(x.k, 18)} ${CANAUX[x.k][0]}</td><td>${x.n}</td><td><div class="cbar"><i style="width:${Math.max(4, x.r * 100 / Math.max(1, ...cur.canaux.map(z => z.r)))}%;background:${CANAUX[x.k][2]}"></i><span>${x.r ? nf(x.r) : '—'}</span></div></td><td>${x.i ? nf(x.i) : '—'}</td><td>${!cmpOk ? '—' : o ? evoTxt(x.r || x.n, o.r || o.n) || '—' : '<span class="muted">nouveau</span>'}</td></tr>`; }).join('')}</tbody></table></div>` : '<p class="muted hempty">Aucune publication parue cette année.</p>'}</section>
    <section class="card">${hd('Par marque')}${byMq.map(x => `<div class="obj"><div class="hd2"><span>${esc(x.m.nom)}</span><b>${x.n}</b></div>${bar(x.n * 100 / cur.n, x.m.couleur)}</div>`).join('') || '<p class="muted hempty">—</p>'}</section>
    <section class="card">${hd('Publications les plus engageantes')}${top.map(p => `<a class="row rowlink" data-a="openPub" data-id="${p.id}"><span class="cns">${(p.canaux || []).slice(0, 2).map(k => cchip(k, 18)).join('')}</span><span class="t"><b>${esc(p.titre)}</b><small>${fmtD(p.date)}</small></span><b>${nf(statVal(p, 'interactions'))}</b></a>`).join('') || '<p class="muted hempty">Saisissez ou récupérez les résultats des publications parues pour voir ce classement.</p>'}</section>
  </div>
  <p class="muted" style="margin:0;font-size:12.5px">${Meta.on() ? 'Facebook et Instagram : chiffres récupérés automatiquement. TikTok : à saisir une fois par mois dans « Relevé TikTok ». Autres canaux : sur chaque publication (« Saisir les résultats »).' : 'Les chiffres des réseaux sociaux se saisissent sur chaque publication (« Saisir les résultats »).'}</p>`, '<b>Statistiques</b>');
}
/* ---------- Budget ---------- */
function vBudget() {
  const y = S.filt.annee;
  const bd = budgetYear(y);
  const postes = D().reglages.postes;
  const reste = bd.prev - bd.eng - bd.real;
  const rows = postes.map(po => { const a = bd.deps.filter(x => x.poste === po.id); const pv = +bd.b[po.id] || 0, e = sum(a.filter(isEng)), r = sum(a.filter(isReal)); return { po, pv, e, r, rs: pv - e - r }; });
  const byMq = D().reglages.marques.map(m => ({ m, v: sum(bd.deps.filter(x => x.marque === m.id && (isEng(x) || isReal(x)))) })).filter(x => x.v);
  const cps = D().campagnes.filter(c => +c.budget || D().depenses.some(x => x.campagne === c.id)).map(c => ({ c, b: campBudget(c) }));
  let cum = 0; const curve = MOIS.map((m, i) => { cum += sum(bd.deps.filter(x => isReal(x) && monthKey(x.date) === `${y}-${pad(i + 1)}`)); return cum; });
  const mx = Math.max(bd.prev, cum, 1);
  const W = 520, H = 150;
  const pts = curve.map((v, i) => `${(i * W / 11).toFixed(1)},${(H - v * H / mx).toFixed(1)}`).join(' ');
  const deps = bd.deps.slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const years = [...new Set([today().slice(0, 4), String(+today().slice(0, 4) + 1), ...Object.keys(D().reglages.budgets || {}), ...D().depenses.map(x => (x.date || '').slice(0, 4)).filter(Boolean)])].sort().reverse();
  return shell(`
  <div class="pagehd"><div><h1>Budget communication ${y}</h1><p>Prévisionnel voté, engagé (devis signés, commandes) et réalisé (factures)</p></div><div class="chips"><select class="fsel" data-f="annee" aria-label="Année">${opts(years.map(x => [x, x]), y)}</select><button class="btn" data-a="editBudget">${ic('edit', 15)}Prévisionnel</button><button class="btn" data-a="printBudget">${ic('print', 15)}Imprimer pour le CA</button><button class="btn p" data-a="newDepense">${ic('plus', 16)}Dépense</button></div></div>
  <div class="kpis">${kpi(eur(bd.prev), 'budget prévisionnel ' + y, bd.prev ? '' : 'à saisir avec « Prévisionnel »')}${kpi(eur(bd.eng), 'engagé', 'devis signés et commandes', '#1D4ED8', '#475467')}${kpi(eur(bd.real), 'réalisé', bd.prev ? Math.round(bd.real * 100 / bd.prev) + ' % du prévisionnel' : 'factures reçues', '#067647', '#475467')}${kpi(eur(reste), 'reste disponible', reste < 0 ? 'dépassement' : '', reste < 0 ? '#B42318' : '#1C1C68', '#B42318')}</div>
  <section class="card flush"><div class="tblw"><table class="tbl bud"><thead><tr><th>Poste</th><th>Prévisionnel</th><th>Engagé</th><th>Réalisé</th><th>Reste</th><th class="hide-m" style="width:28%">Consommation</th></tr></thead><tbody>
  ${rows.map(x => `<tr><td><b>${esc(x.po.nom)}</b><br><small class="muted">${esc(x.po.desc || '')}</small></td><td>${eur(x.pv)}</td><td>${eur(x.e)}</td><td>${eur(x.r)}</td><td style="color:${x.rs < 0 ? '#B42318' : 'inherit'};font-weight:700">${eur(x.rs)}</td><td class="hide-m"><div class="sbar"><i style="width:${x.pv ? Math.min(100, x.r * 100 / x.pv) : 0}%;background:#067647"></i><i style="width:${x.pv ? Math.min(100, x.e * 100 / x.pv) : 0}%;background:#93B4F5"></i></div></td></tr>`).join('')}
  <tr class="tot"><td>Total</td><td>${eur(bd.prev)}</td><td>${eur(bd.eng)}</td><td>${eur(bd.real)}</td><td style="color:${reste < 0 ? '#B42318' : 'inherit'}">${eur(reste)}</td><td class="hide-m"></td></tr></tbody></table></div></section>
  <div class="cgrid">
    <section class="card">${hd('Réalisé cumulé et prévisionnel')}<svg viewBox="-4 -6 ${W + 8} ${H + 28}" class="curve" role="img" aria-label="Courbe du réalisé cumulé"><line x1="0" x2="${W}" y1="${(H - bd.prev * H / mx).toFixed(1)}" y2="${(H - bd.prev * H / mx).toFixed(1)}" stroke="#B42318" stroke-dasharray="5 4"/><polyline points="${pts}" fill="none" stroke="#1C1C68" stroke-width="2.5"/>${MOIS.map((m, i) => `<text x="${(i * W / 11).toFixed(1)}" y="${H + 18}" text-anchor="middle" font-size="11" fill="#475467">${m[0].toUpperCase()}</text>`).join('')}</svg><p class="muted" style="margin:0;font-size:12.5px">Trait bleu : réalisé cumulé · pointillés rouges : prévisionnel annuel.</p></section>
    <section class="card">${hd('Par marque')}${byMq.map(x => `<div class="obj"><div class="hd2"><span>${esc(x.m.nom)}</span><b>${eur(x.v)}</b></div>${bar(x.v * 100 / Math.max(1, bd.eng + bd.real), x.m.couleur)}</div>`).join('') || '<p class="muted hempty">Aucune dépense cette année.</p>'}</section>
    <section class="card">${hd('Par campagne')}${cps.map(x => `<a class="row rowlink" href="#/campagne/${x.c.id}"><span class="t"><b>${esc(x.c.nom)}</b><small>${eur(x.b.real + x.b.eng)} sur ${eur(x.b.prev)}</small></span><span style="font-weight:700;color:${x.b.reste < 0 ? '#B42318' : '#067647'}">${eur(x.b.reste)}</span></a>`).join('') || '<p class="muted hempty">Aucune campagne avec budget.</p>'}</section>
  </div>
  ${boostBudget(y)}
  <section class="card">${hd('Dépenses ' + y, deps.length)}<div class="tblw"><table class="tbl"><thead><tr><th>Date</th><th>Libellé</th><th class="hide-m">Fournisseur</th><th class="hide-m">Poste</th><th class="hide-m">Marque</th><th>Montant TTC</th><th>Statut</th></tr></thead><tbody>
  ${deps.map(x => `<tr data-a="editDepense" data-id="${x.id}"><td>${fmtD(x.date)}</td><td><b>${esc(x.libelle)}</b>${x.campagne ? `<br><small class="muted">${esc((D().campagnes.find(c => c.id === x.campagne) || {}).nom || '')}</small>` : ''}</td><td class="hide-m">${esc(x.fournisseur || '')}</td><td class="hide-m">${esc((postes.find(p => p.id === x.poste) || {}).nom || '')}</td><td class="hide-m">${x.marque ? mchip(x.marque, 1) : ''}</td><td><b>${eur(x.montant)}</b></td><td>${pill(DEPSTAT[x.statut] || DEPSTAT.devis)}</td></tr>`).join('') || `<tr><td colspan="7">${empty('Aucune dépense saisie.')}</td></tr>`}
  </tbody></table></div></section>`, '<b>Budget</b>');
}

/* ---------- Charte et modèles ---------- */
const VARIANTES = { couleur: 'En couleur', blanc: 'Blanc (sur fond foncé)', mono: 'Noir / monochrome', icone: 'Icône seule' };
function vCharte() {
  const mq = D().reglages.marques, c = D().reglages.charte, com = isCom();
  const f = S.filt.lmarque || '';
  const logos = c.logos.filter(l => !f || l.marque === f);
  const edit = (a, t = 'Modifier') => com ? `<button class="btn sm" data-a="${a}">${ic('edit', 14)}${t}</button>` : '';
  const logoCard = l => `<div class="lgc">${`<div class="lgt ${l.variante === 'blanc' ? 'dark' : ''}" data-th="${l.id}"><span>${ic('image', 22)}</span></div>`}<div class="lgi"><b>${esc(l.nom)}</b><small>${esc(marque(l.marque).nom)} · ${esc(VARIANTES[l.variante] || '')} · ${esc((l.name || '').split('.').pop().toUpperCase())}</small></div><div class="chips">${l.webUrl ? `<a class="btn sm" href="${esc(l.webUrl)}" ${l.webUrl.startsWith('data:') ? `download="${esc(l.name)}"` : 'target="_blank" rel="noopener"'}>${ic('download', 14)}Télécharger</a>` : ''}${com ? `<button class="btn sm" data-a="editLogo" data-id="${l.id}" aria-label="Modifier">${ic('edit', 14)}</button>` : ''}</div></div>`;
  return shell(`
  <div class="pagehd"><div><h1>Charte et logos</h1><p>Logos officiels, couleurs, typographies, tons et règles de l'ASSDCA et de ses marques</p></div>${com ? `<button class="btn p" data-a="newLogo">${ic('upload', 16)}Ajouter un logo</button>` : ''}</div>
  <section class="card">${hd('Logos', c.logos.length || null, null, `<div class="chips">${[['', 'Toutes'], ...mq.map(m => [m.id, m.nom])].map(([v, l]) => `<button class="fchip${f === v ? ' on' : ''}" data-a="fset" data-f="lmarque" data-v="${v}">${esc(l)}</button>`).join('')}</div>`)}
    ${logos.length ? `<div class="lgg">${logos.map(logoCard).join('')}</div>` : `<div class="empty2">${ic('image', 28)}<p>${c.logos.length ? 'Aucun logo pour cette marque.' : 'Aucun logo pour l\'instant.'}${com ? ' Ajoutez les fichiers officiels (PNG, SVG, PDF) avec « Ajouter un logo » : ils seront rangés dans SharePoint et téléchargeables par tous.' : ''}</p></div>`}</section>
  <div class="cgrid">
    <section class="card">${hd('Couleurs', null, null, edit('editCouleurs'))}<div class="sw">${c.couleurs.map(x => `<button class="swc" data-a="copyVal" data-v="${esc(x.hex)}" title="Copier le code"><i style="background:${esc(x.hex)}"></i><b>${esc(x.nom)}</b><small>${esc(x.hex)}</small></button>`).join('')}</div><p class="muted" style="margin:0;font-size:12.5px">Cliquez sur une couleur pour copier son code.</p></section>
    <section class="card">${hd('Typographies', null, null, edit('editPolices'))}<div class="kv"><span>Titres</span><b style="font-family:'${esc(c.titres)}',Arial,sans-serif;font-size:17px">${esc(c.titres)}</b></div><div class="kv"><span>Textes</span><b style="font-family:'${esc(c.textes)}',Arial,sans-serif;font-size:15px">${esc(c.textes)}</b></div>
      <div class="chips">${[c.titres, c.textes].filter((x, i, a) => x && a.indexOf(x) === i).map(x => `<a class="btn sm" href="https://fonts.google.com/specimen/${encodeURIComponent(x).replace(/%20/g, '+')}" target="_blank" rel="noopener">${ic('download', 14)}${esc(x)}</a>`).join('')}</div></section>
    <section class="card">${hd('Documents de la charte', c.documents.length || null, null, com ? `<button class="btn sm" data-a="newCharteDoc">${ic('upload', 14)}Ajouter</button>` : '')}${c.documents.map(x => `<div class="row">${ic('file', 18)}<span class="t"><b>${esc(x.nom)}</b><small>${esc(x.name)} · ajouté le ${fmtD(x.date)}</small></span>${x.webUrl ? `<a class="btn sm" href="${esc(x.webUrl)}" ${x.webUrl.startsWith('data:') ? `download="${esc(x.name)}"` : 'target="_blank" rel="noopener"'}>Ouvrir</a>` : ''}${com ? `<button class="btn sm d" data-a="delCharteDoc" data-id="${x.id}" aria-label="Supprimer">✕</button>` : ''}</div>`).join('') || '<p class="muted hempty">Déposez ici la charte graphique complète (PDF), les modèles d\'affiche, le papier à en-tête…</p>'}</section>
    <section class="card">${hd('Marques et tons', null, null, com ? `<div class="chips"><button class="btn sm" data-a="newMarque">${ic('plus', 14)}Marque</button>${edit('editMarques')}</div>` : '')}${mq.map(m => `<div class="row"><span class="cic" style="background:${m.couleur}">${esc(initials(m.nom))}</span><span class="t"><b>${esc(m.nom)}</b><small>${esc(m.ton || '')}</small></span><span class="muted" style="font-size:12px">${esc(m.couleur)}</span></div>`).join('')}</section>
    <section class="card">${hd('Règles', null, null, edit('editRegles'))}<ul class="rules">${c.regles.map(r => `<li>${esc(r)}</li>`).join('')}</ul></section>
    <section class="card">${hd('Modèles de publication par marque')}${mq.map(m => { const mo = m.modele || {}; return `<div class="row"><span class="cic" style="background:${m.couleur}">${esc(initials(m.nom))}</span><span class="t"><b>${esc(m.nom)}</b><small>${esc([mo.infos, mo.hashtags].filter(Boolean).join(' · ').replace(/\n/g, ' · ') || 'aucun modèle')}</small></span>${com ? `<button class="btn sm" data-a="editModele" data-id="${m.id}" aria-label="Modifier">${ic('edit', 14)}</button>` : ''}</div>`; }).join('')}<p class="muted" style="margin:0;font-size:12.5px">Le modèle remplit automatiquement le texte des nouvelles publications de la marque.</p></section>
    <section class="card">${hd('Gabarits de texte')}${Object.entries(GABARITS).map(([k, [l, t]]) => `<div class="row"><span class="t"><b>${esc(l)}</b><small>${esc(t.split('\n')[0])}</small></span>${com ? `<button class="btn sm" data-a="newPub" data-gab="${k}">Utiliser</button>` : ''}</div>`).join('')}</section>
  </div>`, '<b>Charte</b>');
}

/* ---------- Paramètres ---------- */
const ROLES = { admin: ['Administrateur', 'tout, y compris les paramètres'], com: ['Service communication', 'rédige, publie, gère le budget'], approbateur: ['Approbateur', 'approuve les publications, consulte le calendrier, la médiathèque et la charte'] };
function vParametres() {
  const d = D(), adm = isAdmin();
  const acc = S.acc;
  if (adm && !acc && !S.accLoading) { S.accLoading = true; store.listAccess().then(a => { S.acc = a; S.accLoading = false; if (S.route.name === 'parametres') render(); }).catch(() => { S.acc = []; S.accLoading = false; }); }
  const T = [
    ['acces', 'Accès', ['demandes', 'personnes', 'sharepoint'], (d.demandesAcces || []).length],
    ['publication', 'Publication', ['approbation', 'comptes', 'themes']],
    ['reseaux', 'Facebook et Instagram', ['meta']],
    ['envois', 'Envois automatiques', ['auto']],
    ['budget', 'Budget', ['boost', 'postes']],
    ['application', 'Application', ['app', 'histo']]
  ];
  const ok = k => T.some(t => t[0] === k), tab = ok(S.route.id) ? S.route.id : ok(S.sel.ptabP) ? S.sel.ptabP : 'acces';
  S.sel.ptabP = tab;
  const C = {
    demandes: () => `${adm ? `<section class="card">${hd('Demandes d\'accès', (d.demandesAcces || []).length || null, '#B42318')}${(d.demandesAcces || []).map(r => `<div class="row">${av(r.nom, 32)}<span class="t"><b>${esc(r.nom)}</b><small>${esc(r.email)} · ${new Date(r.le).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' })}</small></span><button class="btn sm p" data-a="approveReq" data-e="${esc(r.email)}">Approuver</button><button class="btn sm d" data-a="refuseReq" data-e="${esc(r.email)}">Refuser</button></div>`).join('') || '<p class="muted hempty">Aucune demande en attente.</p>'}<p class="muted" style="margin:0;font-size:12.5px">Toute personne qui se connecte sans avoir été approuvée arrive ici et ne voit rien de l'application.</p></section>` : ''}`,
    personnes: () => `<section class="card">${hd('Personnes et rôles', d.personnes.length, null, adm ? `<button class="btn sm p" data-a="newPerson">${ic('plus', 14)}Ajouter</button>` : '')}
      ${d.personnes.slice().sort((a, b) => a.nom.localeCompare(b.nom, 'fr')).map(p => `<div class="row">${av(p.id, 32)}<span class="t"><b>${esc(p.nom)}</b><small>${esc(p.email || '')}</small></span>${pill([ROLES[p.role][0], p.role === 'demandeur' ? '#475467' : '#1C1C68', p.role === 'demandeur' ? '#F2F4F7' : '#E8E8F3'])}${adm ? `<button class="btn sm" data-a="editPerson" data-id="${p.id}" aria-label="Modifier">${ic('edit', 14)}</button>` : ''}</div>`).join('') || '<p class="muted hempty">Personne pour l\'instant.</p>'}
      <p class="muted" style="margin:0;font-size:12.5px">${Object.values(ROLES).map(r => `<b>${r[0]}</b> : ${r[1]}`).join(' · ')}.</p></section>`,
    approbation: () => `<section class="card">${hd('Approbation par marque')}${d.reglages.marques.map(m => `<div class="row"><span class="cic" style="background:${m.couleur}">${esc(initials(m.nom))}</span><span class="t"><b>${esc(m.nom)}</b><small>${approvers(m).length ? esc(approvers(m).map(pname).join(', ')) + (approvers(m).length > 1 ? (m.regle === 'tous' ? ' · tous doivent approuver' : ' · un seul suffit') : '') : 'Pas d\'approbateur désigné : le service communication approuve'}</small></span>${adm ? `<button class="btn sm" data-a="editApprob" data-id="${m.id}">${ic('edit', 14)}</button>` : ''}</div>`).join('')}<label class="cbrow"><input type="checkbox" class="check" data-notif="1" ${D().reglages.notifMail !== false ? 'checked' : ''} ${adm ? '' : 'disabled'}>Prévenir par e-mail : les approbateurs quand une publication est soumise, le rédacteur quand elle est approuvée ou renvoyée</label><p class="muted" style="margin:0;font-size:12.5px">Une publication soumise ne part qu'une fois approuvée selon la règle de sa marque. Les e-mails partent de la messagerie de la personne qui fait l'action ; Microsoft lui demande son autorisation la première fois.</p></section>`,
    sharepoint: () => `${adm ? `<section class="card">${hd('Accès au dossier SharePoint', acc ? acc.length : null, null, `<button class="btn sm" data-a="refreshAcc">${ic('refresh', 14)}</button>`)}${!acc ? '<p class="muted hempty">Chargement…</p>' : acc.map(a => `<div class="row">${av(a.nom, 28)}<span class="t"><b>${esc(a.nom)}</b><small>${esc(a.email || (a.type === 'group' ? 'groupe' : a.type === 'link' ? 'lien de partage' : ''))}</small></span><span class="muted" style="font-size:12.5px">${a.roles.includes('owner') ? 'Propriétaire' : a.roles.includes('write') ? 'Modification' : 'Lecture'}</span></div>`).join('')}<p class="muted" style="margin:0;font-size:12.5px">Ajouter une personne lui ouvre automatiquement le dossier en modification. Les demandeurs doivent aussi pouvoir écrire pour déposer leurs demandes.</p></section>` : ''}`,
    meta: () => `${metaCard()}`,
    themes: () => `${isCom() ? `<section class="card">${hd('Thèmes des publications')}<p style="margin:0;font-size:13.5px">${D().reglages.themes.map(t => esc(t.nom)).join(' · ')}</p><div class="chips">${isAdmin() ? `<button class="btn sm" data-a="editThemes">${ic('edit', 14)}Thèmes et mots-clés</button>` : ''}</div></section>` : ''}`,
    auto: () => `${isCom() ? autoCard() : ''}`,
    comptes: () => `<section class="card">${hd('Comptes de publication', allComptes().length, null, adm ? `<button class="btn sm" data-a="editComptes">${ic('edit', 14)}Autres comptes</button>` : '')}${allComptes().map(c => `<div class="row">${cchip(c.canal, 22)}<span class="t"><b>${esc(c.nom)}</b><small>${CANAUX[c.canal][0]} · ${esc(marque(c.marque).nom)}${c.meta ? ' · relié à Meta' : ''}</small></span></div>`).join('') || '<p class="muted hempty">Aucun compte.</p>'}<p class="muted" style="margin:0;font-size:12.5px">Ce sont les choix proposés dans « Où publier » sur chaque publication. Ajoutez ici TikTok, LinkedIn ou d'autres sites.</p></section>`,
    boost: () => boostParam(adm),
    postes: () => `<section class="card">${hd('Postes budgétaires', d.reglages.postes.length, null, adm ? `<button class="btn sm" data-a="editPostes">${ic('edit', 14)}</button>` : '')}${d.reglages.postes.map(p => `<div class="kv"><span>${esc(p.nom)}</span><b class="muted" style="font-weight:400">${esc(p.desc || '')}</b></div>`).join('')}</section>`,
    app: () => `<section class="card">${hd('Application')}${[['Version', APP_VERSION], ['Stockage', DEMO ? 'ce navigateur (démonstration)' : 'SharePoint · ' + DATA_FILE], ['Dernières modifications', d.historique.slice(0, 1).map(h => esc(h.par) + ' ' + esc(h.action) + ', le ' + new Date(h.q).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' })).join('') || '—']].map(([a, b]) => `<div class="kv"><span>${a}</span><b>${b}</b></div>`).join('')}
      <p class="muted" style="margin:0;font-size:12.5px">Sur téléphone : ouvrez l'adresse dans le navigateur puis « Ajouter à l'écran d'accueil ». L'application se met à jour toute seule.</p></section>`,
    histo: () => `<section class="card">${hd('Historique')}${d.historique.slice(0, 12).map(h => `<div class="kv"><span>${esc(h.par)} ${esc(h.action)}</span><b class="muted" style="font-weight:400">${new Date(h.q).toLocaleDateString('fr-FR')}</b></div>`).join('') || '<p class="muted hempty">—</p>'}</section>`
  };
  return shell(`
  <div class="pagehd"><div><h1>Paramètres</h1><p>${esc(S.user.nom)} · ${esc(S.user.email)} · ${me() ? ROLES[me().role][0] : (DEMO ? 'démonstration' : '')}</p></div><button class="btn" data-a="logout">${ic('logout', 15)}${DEMO ? 'Effacer la démonstration' : 'Se déconnecter'}</button></div>
  <nav class="ptabs" aria-label="Rubriques des paramètres">${T.map(t => `<button class="${t[0] === tab ? 'on' : ''}" data-a="ptabP" data-v="${t[0]}">${t[1]}${t[3] ? `<span class="pbad">${t[3]}</span>` : ''}</button>`).join('')}</nav>
  <div class="pgrid">${T.find(t => t[0] === tab)[2].map(k => C[k]()).join('')}</div>`, '<b>Paramètres</b>');
}


/* ---------- Bilan détaillé : période au choix, bilan général, puis une fiche par Page et compte ---------- */
const SOCIAL = ['facebook', 'instagram', 'tiktok', 'linkedin'];
const FORMATS = { reel: 'Reel', video: 'Vidéo', carrousel: 'Carrousel', photo: 'Photo', lien: 'Lien', texte: 'Texte seul' };

/* --- Rattachement des publications --- */
// Comptes réellement concernés : compte relevé avec les statistiques, puis cibles, puis identifiant Facebook, puis marque
function pubComptes(p) {
  const st = [...new Set(Object.values(p.stats || {}).map(s => s && s.compte).concat(Object.values(p.parts || {}).flatMap(x => Object.values(x).map(y => y.compte))).filter(Boolean))];
  if (Object.values(p.parts || {}).some(x => Object.keys(x).length > 1)) return st;
  if (st.length && st.length >= (p.canaux || []).filter(k => SOCIAL.includes(k)).length) return [...new Set(st)];
  if ((p.cibles || []).length) return [...new Set(st.concat(p.cibles.filter(c => c.startsWith('c:')).map(c => c.slice(2))))];
  const ids = p.postIds || {}, lp = linkedPages(), out = new Set(st);
  const pg = ids.facebook ? String(ids.facebook).split('_')[0] : null, l = pg && lp.find(x => x.pageId === pg);
  (p.canaux || []).forEach(k => {
    if ([...out].some(id => (compteById(id) || {}).canal === k)) return;
    if (l && k === 'facebook') out.add('fb_' + l.pageId);
    else if (l && k === 'instagram' && l.igId) out.add('ig_' + l.igId);
    else { const c = pubCibles({ canaux: [k], marque: p.marque }).find(x => x.startsWith('c:')); if (c) out.add(c.slice(2)); }
  });
  return [...out];
}
// Format : relevé par Meta, sinon déduit des médias joints
function pubFormat(p, canal) {
  const s = p.stats || {}, f = canal ? (s[canal] || {}).format : (Object.values(s).find(x => x && x.format) || {}).format;
  if (f) return f;
  const ms = (p.medias || []).map(id => D().medias.find(m => m.id === id)).filter(Boolean);
  if (ms.some(m => m.type === 'video')) return 'video';
  if (ms.length > 1) return 'carrousel';
  if (ms.length) return 'photo';
  return /https?:\/\//.test(mainText(p)) ? 'lien' : 'inconnu';
}
const mainText = p => { const t = p.textes || {}; return t.facebook || t.instagram || Object.values(t).find(Boolean) || ''; };
// Thème : choisi sur la publication, sinon estimé à partir des mots-clés
function pubTheme(p) {
  if (p.theme) return { id: p.theme, est: false };
  const txt = ' ' + norm((p.titre || '') + ' ' + Object.values(p.textes || {}).join(' ')) + ' ';
  let best = null;
  D().reglages.themes.forEach(t => { const n = String(t.mots || '').split(',').map(w => norm(w)).filter(Boolean).reduce((a, w) => a + (txt.includes(' ' + w) ? 1 : 0), 0); if (n && (!best || n > best.n)) best = { id: t.id, n }; });
  return best ? { id: best.id, est: true } : { id: 'autre', est: true };
}
const themeNom = id => id === 'autre' ? 'Autres sujets' : ((D().reglages.themes.find(t => t.id === id) || {}).nom || id);

/* --- Périodes --- */
const leap = y => y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0);
const shiftY = (d, k) => { const y = +d.slice(0, 4) + k; let s = y + d.slice(4); if (s.slice(5) === '02-29' && !leap(y)) s = y + '-02-28'; return s; };
const short = d => d.slice(8, 10) + '/' + d.slice(5, 7);
function bPeriod() {
  const b = S.bp || (S.bp = { type: 'annee' }), y = statAn(), t = today();
  const cap = d => d > t ? t : d;
  let from = `${y}-01-01`, to = cap(`${y}-12-31`), label = y, kind = b.type;
  if (/^T[1-4]$/.test(b.type)) { const q = +b.type[1]; from = `${y}-${pad(q * 3 - 2)}-01`; to = cap(isoDay(new Date(+y, q * 3, 0))); label = `${q === 1 ? '1er' : q + 'e'} trimestre ${y}`; }
  else if (b.type === 'dps') { from = `${y}-04-01`; to = cap(`${y}-09-30`); label = `Saison des DPS ${y}`; }
  else if (b.type === 'camp') { const c = D().campagnes.find(x => x.id === b.camp) || D().campagnes.slice().sort((a, c2) => (c2.debut || '').localeCompare(a.debut || ''))[0]; if (c) { b.camp = c.id; from = c.debut || from; to = cap(c.fin || t); label = `Campagne « ${c.nom} »`; } else kind = 'annee'; }
  else if (b.type === 'perso') { from = b.from || `${y}-01-01`; to = cap(b.to || t); if (to < from) to = from; label = `Du ${fmtD(from)} au ${fmtD(to)}`; }
  if (to < from) to = from;
  if (kind === 'annee' && to < `${y}-12-31`) label = `${y} au ${fmtD(to)}`;
  return { from, to, label, kind, y: from.slice(0, 4), aDate: to === t && to < `${to.slice(0, 4)}-12-31` };
}
const prevP = (P, k = 1) => { const y = String(+P.y - k); return { from: shiftY(P.from, -k), to: shiftY(P.to, -k), y, kind: P.kind, label: P.kind === 'annee' ? y + (P.aDate ? ' au ' + short(P.to) : '') : `même période de ${y}`, col: P.kind === 'annee' ? y + (P.aDate ? ' au ' + short(P.to) : '') : `${short(shiftY(P.from, -k))}→${short(shiftY(P.to, -k))} ${y}` }; };
const monthKeys = P => { const out = []; const d = new Date(+P.from.slice(0, 4), +P.from.slice(5, 7) - 1, 1); const end = P.to.slice(0, 7); for (let i = 0; i < 60; i++) { const k = `${d.getFullYear()}-${pad(d.getMonth() + 1)}`; if (k > end) break; out.push(k); d.setMonth(d.getMonth() + 1); } return out; };
const mLabel = k => MOIS_L[+k.slice(5) - 1];
const nbMonths = P => Math.max(1, (parseD(P.to) - parseD(P.from)) / 864e5 / 30.44);
const inP = (P, d) => !!d && d >= P.from && d <= P.to;
const coveredP = P => { const d0 = dataStart(); return !!d0 && d0 <= addDays(P.from, 31); };

function periodData(P) {
  const d = D(), ps = d.publications.filter(p => p.statut === 'pub' && inP(P, p.date));
  const portee = sum(ps, p => +p.portee || 0), inter = sum(ps, p => +p.interactions || 0);
  const nls = d.newsletters.filter(n => n.mois && n.mois >= P.from.slice(0, 7) && n.mois <= P.to.slice(0, 7)), nlo = nls.filter(n => n.ouverture);
  const deps = d.depenses.filter(x => inP(P, x.date)), real = sum(deps.filter(isReal));
  return {
    P, y: P.col || P.label, ps, ok: coveredP(P), n: ps.length, portee, inter, eng: portee ? inter * 100 / portee : null,
    presse: d.retombees.filter(r => inP(P, r.date)).length, communiques: d.communiques.filter(c => inP(P, c.date)).length,
    nl: nls.filter(n => n.statut === 'pub' || n.dateEnvoi).length, nlOuv: nlo.length ? sum(nlo, n => +n.ouverture || 0) / nlo.length : null,
    campagnes: d.campagnes.filter(c => inP(P, c.debut)).length, prev: null, real, cpp: portee && real ? real * 1000 / portee : null,
    mois: monthKeys(P).map(k => { const a = ps.filter(p => monthKey(p.date) === k); return { k, n: a.length, portee: sum(a, p => +p.portee || 0), inter: sum(a, p => +p.interactions || 0) }; }),
    canaux: Object.keys(CANAUX).map(k => { const a = ps.filter(p => (p.canaux || []).includes(k)); return { k, n: a.length, r: sum(a, p => perC(p, k, 'portee')), i: sum(a, p => perC(p, k, 'interactions')) }; }).filter(x => x.n)
  };
}
function compteData(c, P) {
  const ps = D().publications.filter(p => p.statut === 'pub' && inP(P, p.date) && pubComptes(p).includes(c.id));
  const v = (p, f) => perC(p, c.canal, f, c.id), st = p => ((p.parts || {})[c.canal] || {})[c.id] || (p.stats || {})[c.canal] || {};
  const portee = sum(ps, p => v(p, 'portee')), inter = sum(ps, p => v(p, 'interactions'));
  const det = {}; ['reactions', 'jaime', 'commentaires', 'partages', 'enregistrements', 'clics', 'clicsLien', 'vues'].forEach(k => { const a = ps.filter(p => st(p)[k] != null); if (a.length) det[k] = { v: sum(a, p => +st(p)[k] || 0), n: a.length }; });
  const mois = monthKeys(P).map(k => { const a = ps.filter(p => monthKey(p.date) === k); return { k, n: a.length, portee: sum(a, p => v(p, 'portee')), inter: sum(a, p => v(p, 'interactions')) }; });
  return { c, ps, n: ps.length, portee, inter, eng: portee ? inter * 100 / portee : null, det, mois, v, st };
}

/* --- Abonnés --- */
const abSeries = id => (((D().reglages.meta || {}).abonnes) || []).filter(a => a.id === id).sort((a, b) => a.date.localeCompare(b.date));
const abAt = (pts, d) => { const p = pts.filter(a => a.date <= d); return p.length ? p[p.length - 1].n : null; };
function fluxP(id, P) {
  const f = (((D().reglages.meta || {}).flux) || {})[id] || {};
  const days = Object.keys(f).filter(k => inP(P, k)).sort(); if (!days.length) return null;
  const plus = sum(days, k => +f[k][0] || 0), mv = days.filter(k => f[k][1] != null), moins = mv.length ? sum(mv, k => +f[k][1] || 0) : null;
  return { plus, moins, debut: days[0], mois: monthKeys(P).map(k => { const a = days.filter(x => x.startsWith(k)); return a.length ? { p: sum(a, x => +f[x][0] || 0), m: a.some(x => f[x][1] != null) ? sum(a, x => +f[x][1] || 0) : null } : null; }) };
}
function abInfo(c, P) {
  const pts = abSeries(c.id), last = pts.length ? (abAt(pts, P.to) ?? pts[pts.length - 1].n) : null;
  const deb = pts.length ? (abAt(pts, P.from) ?? pts[0].n) : null, fx = fluxP(c.id, P), m = D().reglages.meta || {};
  return { pts, last, deb, gain: last != null && deb != null ? last - deb : null, fx, demo: (m.demo || {})[c.id], profil: (m.profil || {})[c.id] };
}

/* --- Analyses --- */
function bestSlot(ps, val, min) {
  const cell = {}; ps.filter(p => p.heure).forEach(p => { const h = +p.heure.slice(0, 2); const sl = SLOTS.findIndex(([, a, b]) => h >= a && h < b); if (sl < 0) return; const k = parseD(p.date).getDay() + '_' + sl; (cell[k] = cell[k] || []).push(val(p)); });
  let best = null; Object.entries(cell).forEach(([k, a]) => { const m = a.reduce((x, y) => x + y, 0) / a.length; if (a.length >= (min || 3) && (!best || m > best.m)) best = { k, m, n: a.length }; });
  if (!best) return null; const [d, s] = best.k.split('_').map(Number); return { jour: JOURS[d], moment: SLOTS[s][0].toLowerCase(), m: best.m, n: best.n };
}
// Regroupement : moyenne d'interactions et de personnes touchées par groupe
function groupBy(ps, keyFn, vi = p => +p.interactions || 0, vr = p => +p.portee || 0) {
  const g = {}; ps.forEach(p => { const k = keyFn(p); if (k == null) return; (g[k] = g[k] || []).push(p); });
  return Object.entries(g).map(([k, a]) => { const i = sum(a, vi), r = sum(a, vr); return { k, n: a.length, i, r, mi: i / a.length, mr: r / a.length, eng: r ? i * 100 / r : null }; }).sort((a, b) => b.mi - a.mi);
}
const EMO = /\p{Extended_Pictographic}/u;
const FACTEURS = [
  ['Longueur du texte', p => { const l = mainText(p).length; return l ? (l < 150 ? 'Court (moins de 150 caractères)' : l <= 500 ? 'Moyen (150 à 500)' : 'Long (plus de 500)') : null; }],
  ['Émojis', p => mainText(p) ? (EMO.test(mainText(p)) ? 'Avec émojis' : 'Sans émoji') : null],
  ['Hashtags', p => { const t = mainText(p); if (!t) return null; const n = (t.match(/#[\p{L}\p{N}_]+/gu) || []).length; return n === 0 ? 'Aucun' : n <= 3 ? '1 à 3' : '4 ou plus'; }],
  ['Lien dans le texte', p => mainText(p) ? (/https?:\/\/|www\./.test(mainText(p)) ? 'Avec lien' : 'Sans lien') : null],
  ['Jour', p => { const d = parseD(p.date).getDay(); return d === 0 || d === 6 ? 'Week-end' : 'Semaine'; }]
];

/* --- Rendu commun (styles en ligne : identiques à l'écran, à l'impression et dans Word) --- */
const nfk = v => v >= 10000 ? (v / 1000).toFixed(0) + ' k' : v >= 1000 ? (v / 1000).toFixed(1).replace('.', ',') + ' k' : nf(v);
const pctOf = (a, b) => b ? Math.round(a * 100 / b) + ' %' : '—';
const evoPlain = (a, b) => { if (!b || a == null) return ''; const e = Math.round((a - b) * 100 / b); return `${e > 0 ? '+' : ''}${e} %`; };
const evoCol = (a, b, ok) => { if (!ok) return '—'; const t = evoPlain(a, b); if (!t) return '—'; const e = parseInt(t, 10); return `<span style="color:${e === 0 ? '#475467' : e > 0 ? '#067647' : '#B42318'};font-weight:700">${t}</span>`; };
const dec1 = v => (+v).toFixed(1).replace('.', ',');
const H3 = t => `<p style="margin:14px 0 4px;font-weight:700;color:#1C1C68">${t}</p>`;
const kbox = (v, l, sub, col) => `<div style="flex:1 1 130px;min-width:120px;border:1px solid #E4E7EC;border-top:4px solid ${col};border-radius:10px;padding:10px 12px;background:#fff"><div style="font-size:20px;font-weight:800;color:#101828;font-family:Montserrat,Arial,sans-serif">${v}</div><div style="font-size:12px;color:#475467">${l}</div>${sub ? `<div style="font-size:11.5px;margin-top:2px">${sub}</div>` : ''}</div>`;
const kboxes = a => `<div style="display:flex;flex-wrap:wrap;gap:8px;margin:4px 0 10px">${a.join('')}</div>`;
const tbl = (head, rows, num, foot) => `<div class="tblw"><table class="tbl bil"><thead><tr>${head.map((h, i) => `<th${num.includes(i) ? ' class="n"' : ''}>${h}</th>`).join('')}</tr></thead><tbody>${rows.map(r => `<tr>${r.map((v, i) => `<td${num.includes(i) ? ' class="n"' : ''}>${v}</td>`).join('')}</tr>`).join('')}${foot ? `<tr class="t">${foot.map((v, i) => `<td${num.includes(i) ? ' class="n"' : ''}><b>${v}</b></td>`).join('')}</tr>` : ''}</tbody></table></div>`;
const obsList = a => a.length ? `<ul style="margin:4px 0 8px;padding-left:20px;line-height:1.55">${a.map(x => `<li>${x}</li>`).join('')}</ul>` : '';
const muted = t => `<p class="muted" style="margin:6px 0 0;font-size:12px;color:#475467">${t}</p>`;
const hbar = (pct, col) => `<div style="height:8px;background:#EEF0F4;border-radius:5px;overflow:hidden"><i style="display:block;height:100%;width:${Math.max(0, Math.min(100, pct || 0)).toFixed(1)}%;background:${col}"></i></div>`;
function miniMonths(mois, key, color, unit, notes = {}) {
  const mx = Math.max(1, ...mois.map(m => m[key])), n = mois.length;
  return `<div style="display:grid;grid-template-columns:repeat(${n},1fr);gap:4px;align-items:end;height:120px;margin:6px 0 2px">${mois.map(m => { const h = m[key] ? Math.max(3, m[key] * 92 / mx) : 0; return `<div title="${mLabel(m.k)} : ${nf(m[key])} ${unit} · ${m.n} publication${m.n > 1 ? 's' : ''}${notes[m.k] ? ' · ' + esc(notes[m.k]) : ''}" style="display:flex;flex-direction:column;justify-content:flex-end;align-items:center;height:100%"><span style="font-size:10px;color:#475467;margin-bottom:2px;white-space:nowrap">${m[key] ? nfk(m[key]) : ''}${notes[m.k] ? ' ★' : ''}</span><i style="display:block;width:100%;max-width:34px;height:${h.toFixed(1)}%;background:${color};border-radius:4px 4px 0 0"></i></div>`; }).join('')}</div><div style="display:grid;grid-template-columns:repeat(${n},1fr);gap:4px;font-size:10.5px;color:#475467;text-align:center">${mois.map(m => `<span>${MOIS[+m.k.slice(5) - 1].replace('.', '')}</span>`).join('')}</div>`;
}
const btn = (a, label, data = '') => `<button class="btn sm" data-a="${a}" ${data}>${ic('edit', 13)}${label}</button>`;
function noFilt(fn) { const f = S.filt, s = [f.smq, f.scan, f.scpt]; f.smq = f.scan = f.scpt = ''; try { return fn(); } finally { [f.smq, f.scan, f.scpt] = s; } }
const objOf = (id, y) => ((D().reglages.objectifs || {})[y] || {})[id] || null;

/* --- Données du bilan --- */
function bilanData() {
  const P = bPeriod(), P0 = prevP(P);
  return noFilt(() => {
    const G = periodData(P), G0 = periodData(P0), cmp = G.ok && G0.ok && G0.n > 0;
    const cur = Object.assign({}, G, { y: P.kind === 'annee' ? P.y + (P.aDate ? ' au ' + short(P.to) : '') : 'Période' });
    const cols = [3, 2, 1].map(k => periodData(prevP(P, k))).filter(c => c.ok && c.n).concat([cur]);
    const comptes = allComptes().filter(c => SOCIAL.includes(c.canal) || D().publications.some(p => inP(P, p.date) && pubComptes(p).includes(c.id)));
    const fiches = comptes.map(c => ({ c, cur: compteData(c, P), old: compteData(c, P0), ab: abInfo(c, P) })).filter(f => f.cur.n || f.old.n || f.ab.pts.length);
    return { P, P0, G, G0, cmp, cols, fiches };
  });
}

/* --- Recommandations --- */
function recommandations(B, slot) {
  const out = [], { G } = B;
  const fm = groupBy(G.ps, p => { const f = pubFormat(p); return f === 'inconnu' ? null : f; }).filter(x => x.n >= 5);
  if (fm.length >= 2 && fm[0].mi > fm[fm.length - 1].mi * 1.3) out.push(`<b>Privilégier le format ${(FORMATS[fm[0].k] || fm[0].k).toLowerCase()}</b> : ${nf(fm[0].mi)} interactions en moyenne, contre ${nf(fm[fm.length - 1].mi)} pour le format ${(FORMATS[fm[fm.length - 1].k] || fm[fm.length - 1].k).toLowerCase()}.`);
  const th = groupBy(G.ps, p => pubTheme(p).id).filter(x => x.n >= 5 && x.k !== 'autre');
  if (th.length >= 2) out.push(`<b>Développer le thème « ${esc(themeNom(th[0].k))} »</b>, le plus engageant (${nf(th[0].mi)} interactions par publication).`);
  if (slot) out.push(`<b>Programmer les publications importantes le ${slot.jour} ${slot.moment}</b>, créneau le plus efficace sur la période.`);
  FACTEURS.slice(0, 3).forEach(([nom, fn]) => { const g = groupBy(G.ps, fn).filter(x => x.n >= 5); if (g.length >= 2 && g[0].mi > g[g.length - 1].mi * 1.3) out.push(`${nom} : les publications « ${g[0].k.toLowerCase()} » obtiennent ${nf(g[0].mi)} interactions en moyenne, contre ${nf(g[g.length - 1].mi)} pour « ${g[g.length - 1].k.toLowerCase()} ».`); });
  if (nbMonths(B.P) >= 2) B.fiches.filter(f => SOCIAL.includes(f.c.canal) && f.cur.n < 2 * nbMonths(B.P)).forEach(f => out.push(`<b>Relancer ${esc(f.c.nom)}</b> (${CANAUX[f.c.canal][0]}) : ${f.cur.n} publication${f.cur.n > 1 ? 's' : ''} sur la période, moins de 2 par mois.`));
  const ig = G.canaux.find(x => x.k === 'instagram'), fb = G.canaux.find(x => x.k === 'facebook');
  if (fb && (!ig || ig.n < fb.n * 0.5)) out.push(`<b>Décliner davantage sur Instagram</b> : ${ig ? ig.n : 0} publications contre ${fb.n} sur Facebook. Un même contenu peut être programmé sur les deux.`);
  B.fiches.forEach(f => { const o = objOf(f.c.id, B.P.y); if (o && o.abonnes && f.ab.last != null && f.ab.last < o.abonnes) out.push(`Objectif d'abonnés de ${esc(f.c.nom)} : ${nf(f.ab.last)} sur ${nf(o.abonnes)} visés.`); });
  B.fiches.filter(f => f.ab.gain != null && f.ab.gain < 0).forEach(f => out.push(`<b>${esc(f.c.nom)} perd des abonnés</b> (${nf(f.ab.gain)} sur la période) : revoir la fréquence et le contenu.`));
  return out;
}
function corrNote(G, res, RES) {
  const ms = G.mois.filter(m => res[m.k]); if (ms.length < 4) return '';
  const med = ms.map(m => m.portee).sort((a, b) => a - b)[Math.floor(ms.length / 2)], hi = ms.filter(m => m.portee >= med), lo = ms.filter(m => m.portee < med);
  const has = (m, k) => res[m.k][k] !== '' && res[m.k][k] != null;
  const out = RES.map(([k, l]) => { const a = hi.filter(m => has(m, k)), b = lo.filter(m => has(m, k)); if (a.length < 2 || b.length < 2) return null; const ma = sum(a, m => +res[m.k][k] || 0) / a.length, mb = sum(b, m => +res[m.k][k] || 0) / b.length; return mb ? `${l.toLowerCase()} ${evoPlain(ma, mb)}` : null; }).filter(Boolean);
  return out.length ? muted(`Les mois de plus forte visibilité, comparés aux autres : ${out.join(' ; ')}. Une corrélation n'est pas une preuve, d'autres facteurs comptent.`) : '';
}

/* --- Sections du bilan général --- */
function bilanSections(view) {
  const B = bilanData(), { P, P0, G, G0, cmp } = B, S1 = [], notes = D().reglages.notesBilan || {}, E = view && isCom();
  const slot = bestSlot(G.ps, p => +p.interactions || 0, 5);
  // 1. Synthèse
  const byMq = D().reglages.marques.map(m => { const a = G.ps.filter(p => p.marque === m.id); return { m, n: a.length, r: sum(a, p => +p.portee || 0), i: sum(a, p => +p.interactions || 0) }; }).filter(x => x.n);
  const bm = G.mois.reduce((b, m) => !b || m.portee > b.portee ? m : b, null);
  const topCanal = G.canaux.slice().sort((a, b) => b.r - a.r)[0], topF = B.fiches.slice().sort((a, b) => b.cur.portee - a.cur.portee)[0];
  const ev = (a, b) => cmp && b ? ` (${evoPlain(a, b)} par rapport à ${P0.label})` : '';
  const cpm = +D().reglages.cpm || 6, vp = G.portee * cpm / 1000;
  const obs = [];
  if (G.n) obs.push(`Rythme : <b>${dec1(G.n / nbMonths(P))} publications par mois</b>${cmp ? `, contre ${dec1(G0.n / nbMonths(P0))} sur la même période de ${P0.y}` : ''}.`);
  if (G.n && G.portee) obs.push(`Chaque publication touche en moyenne <b>${nf(G.portee / G.n)} personnes</b>${cmp && G0.portee ? ` (${nf(G0.portee / G0.n)} en ${P0.y})` : ''} et suscite ${nf(G.inter / G.n)} interactions.`);
  if (bm && bm.portee && G.mois.length > 1) obs.push(`Meilleur mois : <b>${mLabel(bm.k)}</b>, ${nf(bm.portee)} personnes touchées${notes[bm.k] ? ` (${esc(notes[bm.k])})` : ''}.`);
  if (topCanal && topCanal.r) obs.push(`Canal le plus puissant : <b>${CANAUX[topCanal.k][0]}</b>, ${pctOf(topCanal.r, sum(G.canaux, x => x.r))} des personnes touchées.`);
  if (topF && topF.cur.portee) obs.push(`Page ou compte le plus vu : <b>${esc(topF.c.nom)}</b> (${CANAUX[topF.c.canal][0]}), ${nf(topF.cur.portee)} personnes touchées.`);
  if (slot) obs.push(`Créneau le plus efficace : le <b>${slot.jour} ${slot.moment}</b>, ${nf(slot.m)} interactions en moyenne (${slot.n} publications).`);
  if (vp >= 1) obs.push(`Valeur publicitaire équivalente : <b>${eur(vp)}</b>, ce qu'aurait coûté la même portée en publicité payante.`);
  S1.push({ id: 'synthese', t: 'Synthèse', h: `<p style="margin:0 0 10px;line-height:1.6">Sur la période (${esc(P.label)}), l'ASSDCA a publié <b>${G.n} contenu${G.n > 1 ? 's' : ''}</b>${ev(G.n, G0.n)}${G.portee ? `, qui ont touché <b>${nf(G.portee)} personnes</b>${ev(G.portee, G0.portee)}` : ''}${G.inter ? ` et suscité <b>${nf(G.inter)} interactions</b>${ev(G.inter, G0.inter)}` : ''}, sur ${B.fiches.filter(f => f.cur.n).length} Pages et comptes et ${byMq.length} marque${byMq.length > 1 ? 's' : ''}.${G.campagnes ? ` ${G.campagnes} campagne${G.campagnes > 1 ? 's ont été lancées' : ' a été lancée'}.` : ''}${G.presse ? ` La presse a parlé de l'association ${G.presse} fois.` : ''}${G.real ? ` Dépenses de communication réalisées : ${eur(G.real)}.` : ''}</p>
    ${kboxes([kbox(nf(G.n), 'publications parues', cmp ? evoCol(G.n, G0.n, true) + ` <span style="color:#475467">vs ${esc(P0.label)}</span>` : '', '#2E5BBA'), kbox(nf(G.portee), 'personnes touchées', evoCol(G.portee, G0.portee, cmp), '#0E9384'), kbox(nf(G.inter), 'interactions', evoCol(G.inter, G0.inter, cmp), '#7A5AF8'), kbox(pct1(G.eng), 'taux d\'engagement', cmp && G0.eng != null ? `${G.eng - G0.eng >= 0 ? '+' : ''}${dec1(G.eng - G0.eng)} pt` : '', '#E8590C')])}
    ${H3('Points clés')}${obsList(obs)}${cmp && P.aDate && P.kind === 'annee' ? muted(`Comparaison à date : du 1er janvier au ${fmtD(P0.to)}, pour comparer des périodes de même durée.`) : ''}` });
  // 2. Indicateurs comparés
  S1.push({ id: 'indic', t: B.cols.length > 1 ? 'Indicateurs comparés sur la même période des années précédentes' : 'Indicateurs de la période', h: `<div class="tblw">${bilanTable(B.cols, true)}</div>` + (B.cols.length < 2 && dataStart() ? muted(`Les périodes précédentes n'apparaissent pas : l'application ne contient les publications qu'à partir du ${fmtD(dataStart())}.`) : '') });
  // 3. Mois par mois
  if (G.mois.length > 1) {
    const mr = G.mois.map((m, i) => { const o = G0.mois[i]; return [mLabel(m.k).charAt(0).toUpperCase() + mLabel(m.k).slice(1), nf(m.n), nf(m.portee), nf(m.inter), m.portee ? pct1(m.inter * 100 / m.portee) : '—', ...(cmp ? [nf(o ? o.portee : 0), evoCol(m.portee, o && o.portee, true)] : []), `${notes[m.k] ? esc(notes[m.k]) : ''}${E ? ` <button class="btn sm" data-a="editNote" data-k="${m.k}" title="Fait marquant du mois">${ic('edit', 12)}</button>` : ''}`]; });
    S1.push({ id: 'mois', t: 'Mois par mois', h: miniMonths(G.mois, 'portee', '#2E5BBA', 'personnes touchées', notes) + tbl(['Mois', 'Publications', 'Personnes touchées', 'Interactions', 'Engagement', ...(cmp ? ['Personnes ' + P0.y, 'Évolution'] : []), 'Fait marquant'], mr, [1, 2, 3, 4, 5, 6], ['Total', nf(G.n), nf(G.portee), nf(G.inter), pct1(G.eng), ...(cmp ? [nf(G0.portee), evoCol(G.portee, G0.portee, true)] : []), '']) + muted('★ : mois accompagné d\'un fait marquant, qui explique un pic ou un creux.') });
  }
  // 4. Objectifs
  const ob = B.fiches.filter(f => SOCIAL.includes(f.c.canal)).map(f => ({ f, o: objOf(f.c.id, P.y) }));
  if (ob.some(x => x.o) || E) {
    const Py = { from: `${P.y}-01-01`, to: P.to };
    const cell = (v, n, t) => t ? `${v} / ${t.toLocaleString('fr-FR')}${hbar(n * 100 / t, n >= t ? '#067647' : '#0E9384')}` : '—';
    S1.push({ id: 'objectifs', t: `Objectifs ${P.y} par Page et compte`, h: ob.some(x => x.o) ? tbl(['Page ou compte', 'Publications par mois', 'Abonnés', `Personnes touchées en ${P.y}`, ...(E ? [''] : [])], ob.map(({ f, o }) => { const cy = compteData(f.c, Py), rate = cy.n / nbMonths(Py); return [`${cchip(f.c.canal, 14)} ${esc(f.c.nom)}`, o && o.pubsMois ? cell(dec1(rate), rate, +o.pubsMois) : '—', o && o.abonnes ? cell(f.ab.last != null ? nf(f.ab.last) : '—', f.ab.last || 0, +o.abonnes) : '—', o && o.portee ? cell(nf(cy.portee), cy.portee, +o.portee) : '—', ...(E ? [btn('editObjectifs', 'Modifier', `data-c="${f.c.id}"`)] : [])]; }), []) : `<p style="margin:0">Aucun objectif fixé pour ${P.y}. Fixez-en un par Page ou compte :</p>${E ? `<div class="chips" style="margin-top:8px">${ob.map(({ f }) => btn('editObjectifs', esc(f.c.nom), `data-c="${f.c.id}"`)).join('')}</div>` : ''}` });
  }
  // 5. Par marque
  if (byMq.length) S1.push({ id: 'marques', t: 'Par marque', h: tbl(['Marque', 'Publications', 'Part', 'Personnes touchées', 'Interactions', 'Engagement', 'Personnes par publication', ...(cmp ? ['Évolution des personnes'] : [])], byMq.sort((a, b) => b.r - a.r).map(x => { const a0 = G0.ps.filter(p => p.marque === x.m.id); return [`<span style="display:inline-block;width:10px;height:10px;border-radius:3px;background:${x.m.couleur};margin-right:6px"></span>${esc(x.m.nom)}`, nf(x.n), pctOf(x.n, G.n), nf(x.r), nf(x.i), x.r ? pct1(x.i * 100 / x.r) : '—', nf(x.r / x.n), ...(cmp ? [evoCol(x.r, sum(a0, p => +p.portee || 0), true)] : [])]; }), [1, 2, 3, 4, 5, 6, 7]) });
  // 6. Par canal
  if (G.canaux.length) S1.push({ id: 'canaux', t: 'Par canal', h: tbl(['Canal', 'Publications', 'Personnes touchées', 'Part', 'Interactions', 'Engagement', 'Personnes par publication', ...(cmp ? ['Évolution des personnes'] : [])], G.canaux.slice().sort((a, b) => b.r - a.r).map(x => { const o = G0.canaux.find(c => c.k === x.k); return [`${cchip(x.k, 16)} ${CANAUX[x.k][0]}`, nf(x.n), x.r ? nf(x.r) : '—', pctOf(x.r, sum(G.canaux, z => z.r)), x.i ? nf(x.i) : '—', x.r ? pct1(x.i * 100 / x.r) : '—', x.n && x.r ? nf(x.r / x.n) : '—', ...(cmp ? [o ? evoCol(x.r, o.r, true) : 'nouveau'] : [])]; }), [1, 2, 3, 4, 5, 6, 7]) });
  // 7. Par format
  const fmt = groupBy(G.ps, p => pubFormat(p));
  if (fmt.length) S1.push({ id: 'formats', t: 'Par format', h: tbl(['Format', 'Publications', 'Personnes par publication', 'Interactions par publication', 'Engagement'], fmt.map(x => [x.k === 'inconnu' ? 'Non déterminé' : FORMATS[x.k] || x.k, nf(x.n), nf(x.mr), nf(x.mi), pct1(x.eng)]), [1, 2, 3, 4]) + muted('Format relevé sur Facebook et Instagram, ou déduit des médias joints. « Non déterminé » : format précisé à la prochaine mise à jour automatique.') });
  // 8. Par thème
  const th = groupBy(G.ps, p => pubTheme(p).id), est = G.ps.filter(p => !p.theme).length;
  if (th.length) S1.push({ id: 'themes', t: 'Par thème', h: tbl(['Thème', 'Publications', 'Part', 'Personnes par publication', 'Interactions par publication', 'Engagement'], th.map(x => [esc(themeNom(x.k)), nf(x.n), pctOf(x.n, G.n), nf(x.mr), nf(x.mi), pct1(x.eng)]), [1, 2, 3, 4, 5]) + muted(`${est ? `Thème estimé d'après les mots-clés pour ${est} publication${est > 1 ? 's' : ''} sur ${G.n} ; il se choisit dans « Diffusion » sur chaque publication. ` : ''}Les mots-clés se règlent dans Paramètres › Thèmes.`) });
  // 9. Ce qui fait réagir
  const fr = FACTEURS.map(([nom, fn]) => ({ nom, g: groupBy(G.ps, fn).sort((a, b) => a.k.localeCompare(b.k)) })).filter(x => x.g.length > 1 && x.g.every(y => y.n >= 3));
  if (fr.length) S1.push({ id: 'facteurs', t: 'Ce qui fait réagir', h: tbl(['Facteur', 'Variante', 'Publications', 'Interactions par publication', 'Personnes par publication'], fr.flatMap(x => { const mx = Math.max(...x.g.map(y => y.mi)); return x.g.map((y, i) => [i ? '' : `<b>${x.nom}</b>`, y.k, nf(y.n), y.mi === mx ? `<b style="color:#067647">${nf(y.mi)}</b>` : nf(y.mi), nf(y.mr)]); }), [2, 3, 4]) + muted('En vert : la variante qui obtient le plus d\'interactions. Une corrélation n\'est pas une preuve : le sujet de la publication compte aussi.') });
  // 10. Vidéos et Reels
  const vids = G.ps.filter(p => /video|reel/.test(pubFormat(p)));
  if (vids.length) { const vv = p => sum(Object.values(p.stats || {}), s => +(s || {}).vues || 0), dm = p => { const a = Object.values(p.stats || {}).map(s => (s || {}).dureeMoy).filter(x => x != null); return a.length ? Math.max(...a) : null; }; const withV = vids.filter(p => vv(p)); S1.push({ id: 'videos', t: 'Vidéos et Reels', h: `<p style="margin:0 0 6px">${vids.length} vidéo${vids.length > 1 ? 's' : ''} ou Reel${vids.length > 1 ? 's' : ''}${withV.length ? `, ${nf(sum(withV, vv))} vues au total` : ''}.</p>` + (withV.length ? tbl(['Date', 'Publication', 'Vues', 'Durée moyenne de visionnage', 'Interactions'], withV.sort((a, b) => vv(b) - vv(a)).slice(0, 10).map(p => [fmtD(p.date), esc(p.titre), nf(vv(p)), dm(p) != null ? dm(p) + ' s' : '—', nf(+p.interactions || 0)]), [2, 3, 4]) : muted('Les vues et la durée de visionnage s\'afficheront après la prochaine mise à jour automatique.')) + muted('Meta ne fournit plus de taux de lecture complète ; la durée moyenne de visionnage en tient lieu.') }); }
  // 11. Abonnés
  const au = B.fiches.filter(f => f.ab.pts.length || f.ab.fx);
  S1.push({ id: 'audience', t: 'Abonnés', h: au.length ? tbl(['Page ou compte', 'Début de période', 'Fin de période', 'Évolution', 'Nouveaux abonnés', 'Désabonnements'], au.map(f => [`${cchip(f.c.canal, 14)} ${esc(f.c.nom)}`, f.ab.deb != null ? nf(f.ab.deb) : '—', f.ab.last != null ? nf(f.ab.last) : '—', f.ab.gain != null ? `<b style="color:${f.ab.gain >= 0 ? '#067647' : '#B42318'}">${f.ab.gain > 0 ? '+' : ''}${nf(f.ab.gain)}</b>` : '—', f.ab.fx ? nf(f.ab.fx.plus) : '—', f.ab.fx && f.ab.fx.moins != null ? nf(f.ab.fx.moins) : '—']), [1, 2, 3, 4, 5]) + muted('Nouveaux abonnés et désabonnements : Facebook les fournit sur les 90 derniers jours, Instagram sur 28 jours et sans les désabonnements ; l\'historique s\'allonge à chaque relevé. Le profil des abonnés Instagram figure dans chaque fiche.') : `<p style="margin:0">Les abonnés s'afficheront après la prochaine mise à jour automatique.</p>` });
  // 12. Clics et trafic
  const ck = B.fiches.map(f => ({ f, lien: (f.cur.det.clicsLien || {}).v, tot: (f.cur.det.clics || {}).v, pr: Object.entries(f.ab.profil || {}).filter(([k]) => k >= P.from.slice(0, 7) && k <= P.to.slice(0, 7)).reduce((a, [, v]) => ({ vues: a.vues + (+v.vues || 0), clics: a.clics + (+v.clics || 0) }), { vues: 0, clics: 0 }) })).filter(x => x.lien || x.tot || x.pr.vues || x.pr.clics);
  const nSites = G.ps.filter(p => /assdca\.fr|les-solidaires\.org|geosecours\.fr/.test(mainText(p))).length;
  S1.push({ id: 'clics', t: 'Clics et trafic vers les sites', h: (ck.length ? tbl(['Page ou compte', 'Clics sur les liens', 'Clics au total', 'Visites du profil', 'Clics vers le site'], ck.map(x => [`${cchip(x.f.c.canal, 14)} ${esc(x.f.c.nom)}`, x.lien != null ? nf(x.lien) : '—', x.tot != null ? nf(x.tot) : '—', x.pr.vues ? nf(x.pr.vues) : '—', x.pr.clics ? nf(x.pr.clics) : '—']), [1, 2, 3, 4]) : `<p style="margin:0 0 6px">Les clics s'afficheront après la prochaine mise à jour automatique.</p>`) + (nSites ? `<p style="margin:8px 0 0">${nSites} publication${nSites > 1 ? 's renvoyaient' : ' renvoyait'} vers assdca.fr, les-solidaires.org ou geosecours.fr.</p>` : '') + muted('Visites du profil et clics vers le site : comptes Instagram, relevés mois par mois à partir de décembre 2026.') });
  // 13. Classement des Pages
  const rk = B.fiches.filter(f => SOCIAL.includes(f.c.canal) && f.cur.n >= 3);
  if (rk.length >= 2) {
    const crit = [['Personnes par publication', f => f.cur.portee / f.cur.n, nf], ['Taux d\'engagement', f => f.cur.eng || 0, pct1], ['Publications par mois', f => f.cur.n / nbMonths(P), dec1], ['Interactions par publication', f => f.cur.inter / f.cur.n, nf]];
    if (rk.filter(f => f.ab.gain != null && f.ab.deb).length >= 2) crit.push(['Croissance des abonnés', f => f.ab.gain != null && f.ab.deb ? f.ab.gain * 100 / f.ab.deb : null, v => v == null ? '—' : dec1(v) + ' %']);
    const ranks = new Map(rk.map(f => [f, []]));
    const blocks = crit.map(([nom, fn, fm]) => { const s = rk.map(f => ({ f, v: fn(f) })).filter(x => x.v != null).sort((a, b) => b.v - a.v); s.forEach((x, i) => ranks.get(x.f).push(i + 1)); const mx = Math.max(...s.map(x => Math.abs(x.v)), 1e-9); return `<div style="break-inside:avoid;page-break-inside:avoid"><p style="margin:0 0 6px;font-weight:700;font-size:13px">${nom}</p>${s.map((x, i) => `<div style="display:grid;grid-template-columns:minmax(90px,40%) 1fr 64px;gap:8px;align-items:center;font-size:12px;margin-bottom:4px"><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${i + 1}. ${esc(x.f.c.nom)}</span>${hbar(Math.max(0, x.v) * 100 / mx, CANAUX[x.f.c.canal][2])}<b style="text-align:right">${fm(x.v)}</b></div>`).join('')}</div>`; });
    const glob = rk.map(f => ({ f, m: ranks.get(f).reduce((a, b) => a + b, 0) / ranks.get(f).length })).sort((a, b) => a.m - b.m);
    S1.push({ id: 'classement', t: 'Classement des Pages et comptes', h: `<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:16px 24px">${blocks.join('')}</div>${H3('Classement général')}<p style="margin:0;line-height:1.7">${glob.map((x, i) => `${i + 1}. <b>${esc(x.f.c.nom)}</b> <span style="color:#475467">(${CANAUX[x.f.c.canal][0]})</span>`).join(' · ')}</p>` + muted('Classement général : moyenne des rangs sur les critères ci-dessus. Seuls les comptes avec au moins 3 publications sur la période sont classés.') });
  }
  // 14. Récapitulatif par Page et compte
  if (B.fiches.length) S1.push({ id: 'recap', t: 'Récapitulatif par Page et compte', h: tbl(['Page ou compte', 'Publications', 'Personnes touchées', 'Interactions', 'Engagement', 'Personnes par publication', 'Abonnés', ...(cmp ? ['Évolution des personnes'] : [])], B.fiches.slice().sort((a, b) => b.cur.portee - a.cur.portee).map(f => [`${cchip(f.c.canal, 16)} ${esc(f.c.nom)}<br><small style="color:#475467">${esc(marque(f.c.marque).nom)}</small>`, nf(f.cur.n), nf(f.cur.portee), nf(f.cur.inter), pct1(f.cur.eng), f.cur.n ? nf(f.cur.portee / f.cur.n) : '—', f.ab.last != null ? nf(f.ab.last) : '—', ...(cmp ? [evoCol(f.cur.portee, f.old.portee, f.old.n > 0)] : [])]), [1, 2, 3, 4, 5, 6, 7]) + muted('Une publication diffusée sur plusieurs Pages compte pour chacune d\'elles.') });
  // 15. Campagnes
  const camps = D().campagnes.filter(c => (c.debut || '') <= P.to && (c.fin || c.debut || '') >= P.from);
  if (camps.length) S1.push({ id: 'campagnes', t: 'Campagnes', h: camps.map(c => { const a = D().publications.filter(p => p.statut === 'pub' && p.campagne === c.id), b = campBudget(c), r = sum(a, p => +p.portee || 0), i = sum(a, p => +p.interactions || 0); return `<div style="border:1px solid #E4E7EC;border-radius:10px;padding:12px 14px;margin-bottom:10px;break-inside:avoid;page-break-inside:avoid"><p style="margin:0 0 4px"><b>${esc(c.nom)}</b> <span style="color:#475467">· ${esc(marque(c.marque).nom)} · ${c.debut ? fmtD(c.debut) : ''}${c.fin ? ' → ' + fmtD(c.fin) : ''}</span></p>${kboxes([kbox(nf(a.length), 'publications', '', '#2E5BBA'), kbox(nf(r), 'personnes touchées', '', '#0E9384'), kbox(nf(i), 'interactions', r ? pct1(i * 100 / r) + ' d\'engagement' : '', '#7A5AF8'), kbox(eur(b.real), 'dépensés', b.prev ? 'sur ' + eur(b.prev) + ' prévus' : '', '#E8590C'), ...(b.real && r ? [kbox((b.real * 1000 / r).toLocaleString('fr-FR', { maximumFractionDigits: 2 }) + ' €', 'pour 1 000 personnes touchées', '', '#1C1C68')] : [])])}${(c.objectifs || []).map(o => { const pc = o.cible ? (+o.actuel || 0) * 100 / o.cible : 0; return `<div style="display:grid;grid-template-columns:minmax(120px,40%) 1fr 90px;gap:8px;align-items:center;font-size:12.5px;margin:3px 0"><span>${esc(o.libelle)}</span>${hbar(pc, pc >= 100 ? '#067647' : '#1C1C68')}<b style="text-align:right">${+o.actuel || 0} / ${+o.cible || 0}</b></div>`; }).join('')}</div>`; }).join('') });
  // 16. Résultats pour l'association et valeur publicitaire
  const res = D().reglages.resultats || {}, mk = monthKeys(P), hasR = mk.some(k => res[k]);
  const RES = [['cadets', 'Inscriptions Cadets'], ['jva', 'Candidatures bénévoles'], ['visiteurs', 'Visiteurs des boutiques'], ['dons', 'Dons (€)']];
  const rv = (k, v) => v == null || v === '' ? '—' : k === 'dons' ? eur(+v) : nf(+v);
  S1.push({ id: 'impact', t: 'Résultats pour l\'association', h: `${hasR ? tbl(['Mois', 'Personnes touchées', ...RES.map(r => r[1])], G.mois.map(m => [mLabel(m.k), nf(m.portee), ...RES.map(([k]) => rv(k, (res[m.k] || {})[k]))]), [1, 2, 3, 4, 5], ['Total', nf(G.portee), ...RES.map(([k]) => rv(k, sum(mk.filter(x => res[x]), x => +res[x][k] || 0)))]) + corrNote(G, res, RES) : `<p style="margin:0">Saisissez chaque mois les résultats concrets (inscriptions aux Cadets, candidatures « Je veux aider », visiteurs des boutiques, dons) pour les voir à côté de la communication.</p>`}${E ? `<div class="chips" style="margin-top:8px">${btn('editResultats', 'Saisir les résultats d\'un mois')}</div>` : ''}
    ${H3('Valeur publicitaire équivalente')}<p style="margin:0">La portée obtenue représente <b>${eur(vp)}</b> d'achat d'espace publicitaire, au coût de ${cpm.toLocaleString('fr-FR')} € pour 1 000 personnes touchées${G.real ? `, pour ${eur(G.real)} de dépenses réelles` : ''}.${E ? ' ' + btn('editCpm', 'Coût retenu') : ''}</p>${muted('Hypothèse à ajuster selon les tarifs publicitaires constatés. Argument utile auprès des financeurs et des partenaires.')}` });
  // 17. Presse et newsletter
  const rts = D().retombees.filter(r => inP(P, r.date)).sort((a, b) => (b.date || '').localeCompare(a.date || '')), coms = D().communiques.filter(c => inP(P, c.date));
  const nls = D().newsletters.filter(n => n.mois && n.mois >= P.from.slice(0, 7) && n.mois <= P.to.slice(0, 7)).sort((a, b) => a.mois.localeCompare(b.mois));
  if (rts.length || coms.length || nls.length) S1.push({ id: 'presse', t: 'Presse et newsletter', h: `<p style="margin:0 0 8px">${coms.length} communiqué${coms.length > 1 ? 's' : ''} de presse, ${rts.length} retombée${rts.length > 1 ? 's' : ''} dans les médias, ${nls.length} numéro${nls.length > 1 ? 's' : ''} de Bénévole Info.</p>${rts.length ? tbl(['Date', 'Média', 'Sujet'], rts.slice(0, 15).map(r => [fmtD(r.date), esc(r.media || ''), esc(r.titre || '')]), []) : ''}${nls.length ? tbl(['Mois', 'Numéro', 'Ouverture', 'Clics'], nls.map(n => [mLabel(n.mois), esc(n.titre || ''), n.ouverture ? n.ouverture + ' %' : '—', n.clics ? n.clics + ' %' : '—']), [2, 3]) : ''}` });
  // 18. Budget
  const deps = D().depenses.filter(x => inP(P, x.date)), bd = P.kind === 'annee' ? budgetYear(P.y) : null, eng = sum(deps.filter(isEng)), rea = sum(deps.filter(isReal));
  if (deps.length || (bd && bd.prev)) S1.push({ id: 'budget', t: 'Budget', h: tbl(['Poste', ...(bd ? ['Prévisionnel annuel'] : []), 'Engagé', 'Réalisé', ...(bd ? ['Consommé'] : [])], D().reglages.postes.map(po => { const a = deps.filter(x => x.poste === po.id); return { po, pv: bd ? +bd.b[po.id] || 0 : 0, e: sum(a.filter(isEng)), r: sum(a.filter(isReal)) }; }).filter(x => x.pv || x.e || x.r).map(x => [esc(x.po.nom), ...(bd ? [eur(x.pv)] : []), eur(x.e), eur(x.r), ...(bd ? [pctOf(x.e + x.r, x.pv)] : [])]), [1, 2, 3, 4], ['Total', ...(bd ? [eur(bd.prev)] : []), eur(eng), eur(rea), ...(bd ? [pctOf(eng + rea, bd.prev)] : [])]) + (G.cpp ? `<p style="margin:6px 0 0">Coût pour 1 000 personnes touchées : <b>${G.cpp.toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} €</b>.</p>` : '') });
  // 19. Fonctionnement du service
  const prod = G.ps.filter(p => !p.importe && p.creeLe);
  if (prod.length >= 3) {
    const dd = (a, b) => a && b ? Math.max(0, Math.round((parseD(String(b).slice(0, 10)) - parseD(String(a).slice(0, 10))) / 864e5)) : null, avg = a => { const v = a.filter(x => x != null); return v.length ? v.reduce((x, y) => x + y, 0) / v.length : null; };
    const renv = p => (p.comments || []).filter(c => /^À revoir/.test(c.t || '')).length;
    const reds = [...new Set(prod.map(p => p.redacteur || '_'))];
    const byR = reds.map(k => { const a = prod.filter(p => (p.redacteur || '_') === k), m = avg(a.map(p => dd(p.creeLe, p.date))); return [k === '_' ? 'Non attribuée' : esc(pname(k) || '—'), nf(a.length), m != null ? dec1(m) + ' j' : '—', nf(sum(a, renv))]; }).sort((a, b) => +b[1].replace(/\D/g, '') - +a[1].replace(/\D/g, ''));
    const byM = D().reglages.marques.map(m => { const a = prod.filter(p => p.marque === m.id && p.soumisLe && p.valideLe); return a.length ? [esc(m.nom), nf(a.length), dec1(avg(a.map(p => dd(p.soumisLe, p.valideLe)))) + ' j'] : null; }).filter(Boolean);
    S1.push({ id: 'production', t: 'Fonctionnement du service', h: `<p style="margin:0 0 6px">${prod.length} publications créées dans l'application : <b>${dec1(avg(prod.map(p => dd(p.creeLe, p.date))) || 0)} jours</b> en moyenne entre la création et la parution, ${nf(sum(prod, renv))} renvoi${sum(prod, renv) > 1 ? 's' : ''} en correction.</p>${H3('Par rédacteur')}${tbl(['Rédacteur', 'Publications', 'Délai création → parution', 'Renvois en correction'], byR, [1, 2, 3])}${byM.length ? H3('Délai d\'approbation par marque') + tbl(['Marque', 'Publications approuvées', 'Délai moyen'], byM, [1, 2]) : ''}` + muted('Les publications importées de Facebook et d\'Instagram ne sont pas comptées ici.') });
  }
  // 20. Top 10
  const top = G.ps.slice().sort((a, b) => (+b.interactions || 0) - (+a.interactions || 0)).filter(p => +p.interactions).slice(0, 10);
  if (top.length) S1.push({ id: 'top', t: 'Les 10 publications les plus engageantes', h: tbl(['Date', 'Publication', 'Page ou compte', 'Format', 'Personnes', 'Interactions'], top.map(p => [fmtD(p.date), esc(p.titre), pubComptes(p).map(id => esc((compteById(id) || {}).nom || '')).join(', '), FORMATS[pubFormat(p)] || '—', nf(+p.portee || 0), nf(+p.interactions || 0)]), [4, 5]) });
  // 21. Recommandations
  const rec = recommandations(B, slot);
  if (rec.length) S1.push({ id: 'reco', t: `Recommandations pour ${P.kind === 'annee' ? String(+P.y + 1) : 'la suite'}`, h: obsList(rec) + muted('Recommandations calculées à partir des chiffres de la période, à discuter en équipe.') });
  // Partie 2 : une fiche par Page et compte
  const S2 = B.fiches.slice().sort((a, b) => b.cur.portee - a.cur.portee || b.cur.n - a.cur.n).map(f => ficheCompte(f, B, E));
  return { B, S1, S2, rec };
}

/* --- Fiche d'une Page ou d'un compte --- */
function ficheCompte(f, B, E) {
  const { c, cur, old, ab } = f, { P, P0, cmp } = B, ok = cmp && old.n > 0, col = CANAUX[c.canal][2], ap = B.G.eng;
  const lastDate = cur.ps.map(p => p.date).sort().pop(), slot = bestSlot(cur.ps, p => cur.v(p, 'interactions'));
  const bm = cur.mois.reduce((b, m) => !b || (m.portee || m.n) > (b.portee || b.n) ? m : b, null);
  const o = [], obj = objOf(c.id, P.y);
  if (cur.n) o.push(`Rythme : ${dec1(cur.n / nbMonths(P))} publication${cur.n / nbMonths(P) >= 2 ? 's' : ''} par mois${ok ? ` (${dec1(old.n / nbMonths(P0))} en ${P0.y})` : ''}${obj && obj.pubsMois ? `, pour un objectif de ${dec1(obj.pubsMois)}` : ''}.`);
  if (cur.n && cur.portee) o.push(`Portée moyenne : <b>${nf(cur.portee / cur.n)} personnes par publication</b>${ok && old.portee ? `, ${evoPlain(cur.portee / cur.n, old.portee / old.n)} par rapport à ${P0.y}` : ''}.`);
  if (cur.eng != null && ap != null) o.push(`Taux d'engagement de ${pct1(cur.eng)}, ${Math.abs(cur.eng - ap) < 0.3 ? 'dans la moyenne' : cur.eng > ap ? '<b>au-dessus</b> de la moyenne' : 'en dessous de la moyenne'} de l'association (${pct1(ap)}).`);
  if (bm && (bm.portee || bm.n) && cur.mois.length > 1) o.push(`Meilleur mois : ${mLabel(bm.k)}${bm.portee ? ` (${nf(bm.portee)} personnes touchées)` : ` (${bm.n} publications)`}.`);
  if (slot) o.push(`Meilleur créneau : le ${slot.jour} ${slot.moment}, ${nf(slot.m)} interactions en moyenne sur ${slot.n} publications.`);
  const fm = groupBy(cur.ps, p => pubFormat(p, c.canal), p => cur.v(p, 'interactions'), p => cur.v(p, 'portee')).filter(x => x.k !== 'inconnu');
  if (fm.length >= 2 && fm[0].n >= 3) o.push(`Format le plus efficace : ${(FORMATS[fm[0].k] || fm[0].k).toLowerCase()} (${nf(fm[0].mi)} interactions par publication).`);
  if (ab.gain != null && ab.deb != null && ab.gain) o.push(`Abonnés : ${nf(ab.deb)} en début de période, <b>${nf(ab.last)}</b> à la fin (${ab.gain > 0 ? '+' : ''}${nf(ab.gain)})${obj && obj.abonnes ? `, objectif ${nf(obj.abonnes)}` : ''}.`);
  if (P.to === today() && lastDate && lastDate < addDays(today(), -45)) o.push(`<span style="color:#B42318">Aucune publication depuis le ${fmtD(lastDate)}.</span>`);
  const det = cur.det, DL = [['reactions', 'réactions'], ['jaime', 'j\'aime'], ['commentaires', 'commentaires'], ['partages', 'partages'], ['enregistrements', 'enregistrements'], ['clicsLien', 'clics sur les liens'], ['vues', 'vues de vidéos']].filter(([k]) => det[k]);
  const srt = cur.ps.slice().sort((a, b) => cur.v(b, 'interactions') - cur.v(a, 'interactions'));
  const best = srt.filter(p => cur.v(p, 'interactions')).slice(0, 5), worst = srt.length >= 8 ? srt.slice(-3).reverse() : [];
  const prow = p => [fmtD(p.date), esc(p.titre), FORMATS[pubFormat(p, c.canal)] || '—', nf(cur.v(p, 'portee')), nf(cur.v(p, 'interactions'))];
  const fx = ab.fx, demo = ab.demo;
  const demoH = demo ? H3(`Profil des abonnés (relevé du ${fmtD(demo.date)})`) + `<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px 24px">${[['age', 'Âge'], ['gender', 'Genre'], ['city', 'Villes principales']].filter(([k]) => demo[k]).map(([k, l]) => { const e = Object.entries(demo[k]).sort((a, b) => k === 'age' ? a[0].localeCompare(b[0]) : b[1] - a[1]).slice(0, k === 'city' ? 6 : 8), t = sum(Object.values(demo[k]), v => v) || 1; return `<div style="break-inside:avoid"><p style="margin:0 0 4px;font-size:12.5px;font-weight:700">${l}</p>${e.map(([n, v]) => `<div style="display:grid;grid-template-columns:minmax(70px,42%) 1fr 40px;gap:6px;align-items:center;font-size:12px;margin-bottom:3px"><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(k === 'gender' ? ({ F: 'Femmes', M: 'Hommes', U: 'Non précisé' }[n] || n) : n)}</span>${hbar(v * 100 / t, col)}<b style="text-align:right">${Math.round(v * 100 / t)} %</b></div>`).join('')}</div>`; }).join('')}</div>` : (c.canal === 'instagram' ? muted('Profil des abonnés (âge, genre, villes) : disponible au prochain relevé si le compte a au moins 100 abonnés.') : '');
  return { t: `${CANAUX[c.canal][0]} · ${c.nom}`, sub: marque(c.marque).nom, canal: c.canal, id: c.id, h: `
    ${kboxes([kbox(nf(cur.n), 'publications', evoCol(cur.n, old.n, ok), col), kbox(nf(cur.portee), 'personnes touchées', evoCol(cur.portee, old.portee, ok), '#0E9384'), kbox(nf(cur.inter), 'interactions', evoCol(cur.inter, old.inter, ok), '#7A5AF8'), kbox(pct1(cur.eng), 'taux d\'engagement', '', '#E8590C'), ...(ab.last != null ? [kbox(nf(ab.last), 'abonnés', ab.gain ? `<span style="color:${ab.gain > 0 ? '#067647' : '#B42318'};font-weight:700">${ab.gain > 0 ? '+' : ''}${nf(ab.gain)}</span> sur la période` : '', '#1C1C68')] : [])])}
    ${obsList(o)}${E ? `<div class="chips" style="margin:-2px 0 6px">${btn('editObjectifs', `Objectifs ${P.y}`, `data-c="${c.id}"`)}</div>` : ''}
    ${cur.n && cur.mois.length > 1 ? `${H3((cur.portee ? 'Personnes touchées' : 'Publications') + ' mois par mois')}${miniMonths(cur.mois, cur.portee ? 'portee' : 'n', col, cur.portee ? 'personnes touchées' : 'publications', D().reglages.notesBilan || {})}
    ${tbl(['', ...cur.mois.map(m => MOIS[+m.k.slice(5) - 1].replace('.', '')), 'Total'], [['Publications', ...cur.mois.map(x => nf(x.n)), `<b>${nf(cur.n)}</b>`], ['Personnes', ...cur.mois.map(x => nfk(x.portee)), `<b>${nfk(cur.portee)}</b>`], ['Interactions', ...cur.mois.map(x => nfk(x.inter)), `<b>${nfk(cur.inter)}</b>`], ...(fx ? [['Nouveaux abonnés', ...fx.mois.map(x => x ? nf(x.p) : '—'), `<b>${nf(fx.plus)}</b>`], ...(fx.moins != null ? [['Désabonnements', ...fx.mois.map(x => x && x.m != null ? nf(x.m) : '—'), `<b>${nf(fx.moins)}</b>`]] : [])] : [])], [...Array(cur.mois.length + 1).keys()].map(i => i + 1))}` : ''}
    ${fm.length ? H3('Par format') + tbl(['Format', 'Publications', 'Personnes par publication', 'Interactions par publication'], fm.map(x => [FORMATS[x.k] || x.k, nf(x.n), nf(x.mr), nf(x.mi)]), [1, 2, 3]) : ''}
    ${DL.length ? `${H3('Détail des interactions')}<p style="margin:0">${DL.map(([k, l]) => `${nf(det[k].v)} ${l}`).join(' · ')}${DL.some(([k]) => det[k].n < cur.n) ? ` <span style="color:#475467;font-size:12px">(publications relevées depuis le 19/12/2026)</span>` : ''}</p>` : ''}
    ${demoH}
    ${best.length ? H3('Publications les plus engageantes') + tbl(['Date', 'Publication', 'Format', 'Personnes', 'Interactions'], best.map(prow), [3, 4]) : ''}
    ${worst.length ? H3('Publications les moins engageantes') + tbl(['Date', 'Publication', 'Format', 'Personnes', 'Interactions'], worst.map(prow), [3, 4]) : ''}
    ${!cur.n ? `<p style="margin:0;color:#475467">Aucune publication sur la période${old.n ? ` (${old.n} sur la même période de ${P0.y})` : ''}.</p>` : ''}` };
}

/* --- Vue --- */
function periodPicker() {
  const b = S.bp || { type: 'annee' }, years = statYears(), cs = D().campagnes.slice().sort((a, c) => (c.debut || '').localeCompare(a.debut || ''));
  return `<div class="sfilt"><select class="fsel" data-bp="type" aria-label="Période">${opts([['annee', 'Année'], ['T1', '1er trimestre'], ['T2', '2e trimestre'], ['T3', '3e trimestre'], ['T4', '4e trimestre'], ['dps', 'Saison des DPS (avril à septembre)'], ...(cs.length ? [['camp', 'Durée d\'une campagne']] : []), ['perso', 'Période personnalisée']], b.type)}</select>
  ${b.type === 'camp' ? `<select class="fsel" data-bp="camp" aria-label="Campagne">${opts(cs.map(c => [c.id, c.nom]), b.camp)}</select>` : b.type === 'perso' ? `<input type="date" class="fsel" data-bp="from" value="${esc(b.from || statAn() + '-01-01')}" aria-label="Du"><input type="date" class="fsel" data-bp="to" value="${esc(b.to || today())}" aria-label="Au">` : `<select class="fsel" data-f="san" aria-label="Année">${opts(years.map(x => [x, x]), statAn())}</select>`}</div>`;
}
function vBilan() {
  const { B, S1, S2 } = bilanSections(true), P = B.P;
  return shell(`
  <div class="pagehd"><div><h1>Bilan de la communication</h1><p>${esc(P.label)} · bilan général, puis le détail de chaque Page et compte</p></div><div class="chips"><a class="btn" href="#/stats">${ic('back', 15)}Statistiques</a><button class="btn" data-a="bilanCA">${ic('print', 15)}Une page pour le CA</button><button class="btn" data-a="bilanWord">${ic('download', 15)}Word</button><button class="btn" data-a="bilanPpt">${ic('present', 15)}PowerPoint</button><button class="btn p" data-a="printBilan">${ic('print', 15)}Imprimer</button></div></div>
  ${(S.bp || {}).type === 'annee' || !S.bp ? janvierNote() : ''}
  ${periodPicker()}
  <nav class="card bsom"><b>Sommaire</b><span><a data-a="bjump" data-t="bg1">1. Bilan général</a> : ${S1.map(s => `<a data-a="bjump" data-t="bs_${s.id}">${esc(s.t.replace(/ sur la même.*$/, ''))}</a>`).join(' · ')}${S2.length ? `<br><a data-a="bjump" data-t="bg2">2. Par Page et compte</a> : ${S2.map((s, i) => `<a data-a="bjump" data-t="bp${i}">${cchip(s.canal, 14)} ${esc(s.t.split(' · ').slice(1).join(' · '))}</a>`).join(' ')}` : ''}</span></nav>
  <h2 class="bpart" id="bg1">1. Bilan général</h2>
  ${S1.map(s => `<section class="card" id="bs_${s.id}">${hd(s.t)}${s.h}</section>`).join('')}
  ${S2.length ? `<h2 class="bpart" id="bg2">2. Bilan par Page et compte</h2>${S2.map((s, i) => `<section class="card" id="bp${i}"><div class="bhd"><h2>${cchip(s.canal, 20)} ${esc(s.t)}</h2><span class="muted" style="font-size:12.5px">${esc(s.sub)}</span></div>${s.h}</section>`).join('')}` : ''}
  <p class="muted" style="margin:0;font-size:12.5px">Sources : statistiques Facebook et Instagram récupérées automatiquement, chiffres saisis par le service communication pour les autres canaux et pour les résultats. Les périodes ne sont comparées que si l'application contient leurs publications.</p>`, '<a href="#/stats">Statistiques</a> › <b>Bilan</b>');
}

/* --- Impression, version CA, Word, PowerPoint --- */
const printClean = h => h.replace(/<span class="cn"[^>]*>[^<]*<\/span>/g, '').replace(/<button[\s\S]*?<\/button>/g, '').replace(/<div class="chips"[^>]*>\s*<\/div>/g, '');
function bilanBody() {
  const { B, S1, S2 } = bilanSections(false), P = B.P;
  return { P, html: `<style>h2{break-after:avoid;page-break-after:avoid}</style><h1>Bilan de la communication · ${esc(P.label)}</h1>
  <p class="note">Partie 1 : bilan général. Partie 2 : bilan détaillé de chaque Page et compte. Situation au ${fmtD(today())}.</p>
  <h1 style="font-size:14pt;margin-top:18px">1. Bilan général</h1>
  ${S1.map(s => `<h2>${s.t}</h2>${printClean(s.h)}`).join('')}
  ${S2.length ? `<h1 style="font-size:14pt;margin-top:24px;page-break-before:always">2. Bilan par Page et compte</h1>${S2.map((s, i) => `<div style="${i ? 'page-break-before:always' : ''}"><h2>${esc(s.t)} <span style="font-size:10pt;color:#475467;font-weight:400">· ${esc(s.sub)}</span></h2>${printClean(s.h)}</div>`).join('')}` : ''}
  <p class="note">Sources : statistiques Facebook et Instagram récupérées automatiquement, chiffres saisis par le service communication pour les autres canaux. Situation au ${fmtD(today())}.</p>` };
}
function printBilan() { const { P, html } = bilanBody(); printDoc('Bilan communication ' + P.label, html); }
function printBilanCA() {
  const { B, S1, rec } = bilanSections(false), { P, P0, G, cmp } = B, syn = S1.find(s => s.id === 'synthese');
  const pages = B.fiches.filter(f => f.cur.n).sort((a, b) => b.cur.portee - a.cur.portee).slice(0, 8);
  printDoc('Bilan communication pour le CA', `<style>body{font-size:10pt}h1{font-size:14pt}h2{font-size:11pt;margin:12px 0 5px}p,li{line-height:1.4}table{font-size:9pt}th,td{padding:3px 6px}</style>
  <h1>Communication · ${esc(P.label)}</h1>
  ${printClean(syn.h).split('<p style="margin:14px 0 4px;font-weight:700;color:#1C1C68">Points clés</p>')[0]}
  ${G.mois.length > 1 ? miniMonths(G.mois, 'portee', '#2E5BBA', 'personnes touchées').replace('height:120px', 'height:80px') : ''}
  <h2>Par Page et compte</h2>${printClean(tbl(['Page ou compte', 'Publications', 'Personnes touchées', 'Engagement', ...(cmp ? ['Évolution'] : [])], pages.map(f => [`${esc(f.c.nom)} <span style="color:#475467">(${CANAUX[f.c.canal][0]})</span>`, nf(f.cur.n), nf(f.cur.portee), pct1(f.cur.eng), ...(cmp ? [evoCol(f.cur.portee, f.old.portee, f.old.n > 0)] : [])]), [1, 2, 3, 4]))}
  ${rec.length ? `<h2>À retenir pour la suite</h2>${obsList(rec.slice(0, 4))}` : ''}
  <p class="note">Bilan complet dans l'application Communication. ${cmp ? `Évolutions par rapport à ${esc(P0.label)}. ` : ''}Situation au ${fmtD(today())}.</p>`);
}
const fileName = (s, ext) => `Bilan communication ${s.replace(/\//g, '-').replace(/[^\p{L}\p{N} -]/gu, '').replace(/\s+/g, ' ').trim()}.${ext}`;
function bilanWord() {
  const { P, html } = bilanBody();
  const doc = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40"><head><meta charset="utf-8"><title>Bilan communication</title><!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>100</w:Zoom></w:WordDocument></xml><![endif]--><style>@page{size:21cm 29.7cm;margin:1.8cm}body{font-family:'Open Sans',Arial,sans-serif;font-size:10.5pt;color:#101828}h1{font-family:Montserrat,Arial,sans-serif;color:#1C1C68;font-size:16pt}h2{font-family:Montserrat,Arial,sans-serif;color:#1C1C68;font-size:12.5pt;margin-top:16pt}table{border-collapse:collapse;width:100%;font-size:9.5pt;margin:4pt 0}th{background:#F1F4F4;text-align:left}th,td{border-bottom:1px solid #E4E7EC;padding:3pt 5pt}td.n,th.n{text-align:right}.note{font-size:9pt;color:#475467}</style></head><body>
  <p style="border-bottom:3px solid #1C1C68;padding-bottom:6pt"><b style="font-family:Montserrat,Arial;color:#1C1C68;font-size:12pt">Association de Sauvetage et de Secourisme Dieppe Côte d'Albâtre</b><br><span style="font-size:8.5pt;color:#475467">8 rue Léon Rogé, 76200 Dieppe · Secourir, Aider, Protéger</span></p>
  ${html.replace(/<style>[^<]*<\/style>/, '')}
  <p class="note" style="text-align:center;border-top:1px solid #E4E7EC;margin-top:20pt">ASSDCA, association loi 1901 · SIRET 792 667 743 00035 · Agrément sécurité civile n° 76D-2014-03-ADSC</p></body></html>`;
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['\ufeff', doc], { type: 'application/msword' })); a.download = fileName(P.label, 'doc'); document.body.appendChild(a); a.click(); a.remove();
  toast('Document Word téléchargé');
}
let pptxLoading = null;
const loadPptx = () => window.PptxGenJS ? Promise.resolve() : (pptxLoading = pptxLoading || new Promise((ok, ko) => { const s = document.createElement('script'); s.src = 'vendor/pptxgen.bundle.js?v=' + APP_VERSION; s.onload = ok; s.onerror = () => { pptxLoading = null; ko({ msg: 'Le module PowerPoint n\'a pas pu être chargé. Réessayez.' }); }; document.head.appendChild(s); }));
const plain = h => String(h).replace(/<[^>]+>/g, '').replace(/&#39;/g, '\'').replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
async function bilanPpt() {
  toast('Préparation de la présentation…');
  await loadPptx();
  const { B, rec } = bilanSections(false), { P, P0, G, G0, cmp } = B;
  const pp = new window.PptxGenJS(); pp.layout = 'LAYOUT_WIDE'; pp.author = 'ASSDCA'; pp.title = 'Bilan de la communication';
  const NAVY = '1C1C68', T = { fontFace: 'Montserrat', color: NAVY, bold: true }, TX = { fontFace: 'Open Sans', color: '101828' };
  pp.defineSlideMaster({ title: 'A', background: { color: 'FFFFFF' }, objects: [{ rect: { x: 0, y: 0, w: 13.33, h: 0.12, fill: { color: NAVY } } }, { text: { text: 'ASSDCA · Secourir, Aider, Protéger', options: { x: 0.5, y: 7.05, w: 8, h: 0.3, fontSize: 9, color: '475467', fontFace: 'Open Sans' } } }], slideNumber: { x: 12.4, y: 7.05, fontSize: 9, color: '475467' } });
  const title = (s, t, sub) => { s.addText(t, Object.assign({ x: 0.5, y: 0.3, w: 12.3, h: 0.75, fontSize: 26, fit: 'shrink', valign: 'middle' }, T)); if (sub) s.addText(sub, { x: 0.5, y: 1.0, w: 12.3, h: 0.4, fontSize: 13, color: '475467', fontFace: 'Open Sans' }); };
  const kpis = (s, arr, y) => arr.forEach(([v, l, e, c], i) => { const x = 0.5 + i * 3.1; s.addShape(pp.ShapeType.roundRect, { x, y, w: 2.9, h: 1.45, fill: { color: 'F7F8FC' }, line: { color: 'E4E7EC' }, rectRadius: 0.08 }); s.addShape(pp.ShapeType.rect, { x, y, w: 2.9, h: 0.08, fill: { color: c } }); s.addText(v, Object.assign({}, T, { x: x + 0.2, y: y + 0.2, w: 2.6, h: 0.6, fontSize: 26, color: '101828' })); s.addText(l, Object.assign({}, TX, { x: x + 0.2, y: y + 0.78, w: 2.6, h: 0.3, fontSize: 12, color: '475467' })); if (e) s.addText(e, Object.assign({}, TX, { x: x + 0.2, y: y + 1.05, w: 2.6, h: 0.3, fontSize: 11, bold: true, color: e.startsWith('-') ? 'B42318' : '067647' })); });
  let s = pp.addSlide(); s.background = { color: NAVY };
  s.addText('Bilan de la communication', { x: 0.7, y: 2.3, w: 12, h: 1, fontSize: 40, bold: true, color: 'FFFFFF', fontFace: 'Montserrat' });
  s.addText(P.label, { x: 0.7, y: 3.3, w: 12, h: 0.6, fontSize: 22, color: 'C9CBE6', fontFace: 'Open Sans' });
  s.addText('Association de Sauvetage et de Secourisme Dieppe Côte d\'Albâtre', { x: 0.7, y: 6.3, w: 12, h: 0.4, fontSize: 14, color: 'FFFFFF', fontFace: 'Open Sans' });
  s = pp.addSlide({ masterName: 'A' }); title(s, 'Les chiffres clés', cmp ? `Évolutions par rapport à ${P0.label}` : '');
  kpis(s, [[nf(G.n), 'publications', cmp ? evoPlain(G.n, G0.n) : '', '2E5BBA'], [nfk(G.portee), 'personnes touchées', cmp ? evoPlain(G.portee, G0.portee) : '', '0E9384'], [nf(G.inter), 'interactions', cmp ? evoPlain(G.inter, G0.inter) : '', '7A5AF8'], [pct1(G.eng), 'taux d\'engagement', '', 'E8590C']], 1.7);
  const vp = G.portee * (+D().reglages.cpm || 6) / 1000;
  s.addText([{ text: `${B.fiches.filter(f => f.cur.n).length} Pages et comptes actifs · ${G.presse} retombées presse · ${G.campagnes} campagnes`, options: { breakLine: true } }, ...(vp >= 1 ? [{ text: `Valeur publicitaire équivalente : ${eur(vp)}` }] : [])], Object.assign({}, TX, { x: 0.5, y: 3.6, w: 12.3, h: 1.2, fontSize: 16 }));
  if (G.mois.length > 1) {
    s = pp.addSlide({ masterName: 'A' }); title(s, 'Personnes touchées mois par mois');
    const labels = G.mois.map(m => MOIS[+m.k.slice(5) - 1].replace('.', '')), data = [{ name: P.y, labels, values: G.mois.map(m => m.portee) }];
    if (cmp) data.unshift({ name: P0.y, labels, values: G0.mois.map(m => m.portee) });
    s.addChart(pp.ChartType.bar, data, { x: 0.5, y: 1.4, w: 12.3, h: 5.4, barGrouping: 'clustered', chartColors: cmp ? ['E8590C', '2E5BBA'] : ['2E5BBA'], showLegend: cmp, legendPos: 'b', valAxisLabelFormatCode: '#,##0', catAxisLabelFontSize: 12, valAxisLabelFontSize: 11, valGridLine: { color: 'E4E7EC', size: 1 } });
  }
  s = pp.addSlide({ masterName: 'A' }); title(s, 'Par canal et par format');
  const cn = G.canaux.filter(x => x.r).sort((a, b) => b.r - a.r);
  if (cn.length) s.addChart(pp.ChartType.doughnut, [{ name: 'Personnes touchées', labels: cn.map(x => CANAUX[x.k][0]), values: cn.map(x => x.r) }], { x: 0.4, y: 1.4, w: 5.8, h: 5.2, chartColors: cn.map(x => CANAUX[x.k][2].replace('#', '')), showPercent: true, showLegend: true, legendPos: 'b', dataLabelColor: 'FFFFFF', holeSize: 55, showTitle: true, title: 'Personnes touchées par canal', titleFontSize: 13 });
  const fm = groupBy(G.ps, p => pubFormat(p)).filter(x => x.k !== 'inconnu');
  if (fm.length) s.addChart(pp.ChartType.bar, [{ name: 'Interactions par publication', labels: fm.map(x => FORMATS[x.k] || x.k), values: fm.map(x => Math.round(x.mi)) }], { x: 6.6, y: 1.4, w: 6.2, h: 5.2, barDir: 'bar', chartColors: ['7A5AF8'], showValue: true, showTitle: true, title: 'Interactions par publication selon le format', titleFontSize: 13, catAxisLabelFontSize: 12, valGridLine: { style: 'none' }, catAxisOrientation: 'maxMin' });
  const rk = B.fiches.filter(f => SOCIAL.includes(f.c.canal) && f.cur.n >= 3).sort((a, b) => b.cur.portee - a.cur.portee);
  if (rk.length >= 2) { s = pp.addSlide({ masterName: 'A' }); title(s, 'Pages et comptes : personnes touchées'); s.addChart(pp.ChartType.bar, [{ name: 'Personnes touchées', labels: rk.map(f => `${f.c.nom.length > 34 ? f.c.nom.slice(0, 32) + '…' : f.c.nom} (${CANAUX[f.c.canal][0]})`), values: rk.map(f => f.cur.portee) }], { x: 0.5, y: 1.4, w: 12.3, h: 5.4, barDir: 'bar', chartColors: ['0E9384'], showValue: true, dataLabelFormatCode: '#,##0', catAxisLabelFontSize: 12, valGridLine: { style: 'none' }, catAxisOrientation: 'maxMin' }); }
  B.fiches.filter(f => f.cur.n).sort((a, b) => b.cur.portee - a.cur.portee).forEach(f => {
    s = pp.addSlide({ masterName: 'A' }); title(s, `${CANAUX[f.c.canal][0]} · ${f.c.nom}`, marque(f.c.marque).nom);
    const ok = cmp && f.old.n > 0, cc = CANAUX[f.c.canal][2].replace('#', '');
    kpis(s, [[nf(f.cur.n), 'publications', ok ? evoPlain(f.cur.n, f.old.n) : '', cc], [nfk(f.cur.portee), 'personnes touchées', ok ? evoPlain(f.cur.portee, f.old.portee) : '', '0E9384'], [nf(f.cur.inter), 'interactions', ok ? evoPlain(f.cur.inter, f.old.inter) : '', '7A5AF8'], [f.ab.last != null ? nf(f.ab.last) : pct1(f.cur.eng), f.ab.last != null ? 'abonnés' : 'taux d\'engagement', f.ab.gain ? (f.ab.gain > 0 ? '+' : '') + nf(f.ab.gain) : '', '1C1C68']], 1.5);
    if (f.cur.mois.length > 1) s.addChart(pp.ChartType.bar, [{ name: f.cur.portee ? 'Personnes touchées' : 'Publications', labels: f.cur.mois.map(m => MOIS[+m.k.slice(5) - 1].replace('.', '')), values: f.cur.mois.map(m => f.cur.portee ? m.portee : m.n) }], { x: 0.5, y: 3.15, w: 7.6, h: 3.7, chartColors: [cc], valGridLine: { color: 'E4E7EC', size: 1 }, catAxisLabelFontSize: 11, valAxisLabelFontSize: 10, valAxisLabelFormatCode: '#,##0', showTitle: true, title: f.cur.portee ? 'Personnes touchées par mois' : 'Publications par mois', titleFontSize: 12 });
    const top = f.cur.ps.slice().sort((a, b) => f.cur.v(b, 'interactions') - f.cur.v(a, 'interactions')).slice(0, 4);
    s.addText([{ text: 'Les plus engageantes', options: { bold: true, color: NAVY, breakLine: true } }, ...top.map(p => ({ text: `${fmtD(p.date)} · ${p.titre.length > 48 ? p.titre.slice(0, 46) + '…' : p.titre} · ${nf(f.cur.v(p, 'interactions'))} interactions`, options: { bullet: true, breakLine: true } }))], Object.assign({}, TX, { x: 8.4, y: 3.15, w: 4.5, h: 3.7, fontSize: 11, valign: 'top' }));
  });
  if (rec.length) { s = pp.addSlide({ masterName: 'A' }); title(s, `Recommandations pour ${P.kind === 'annee' ? String(+P.y + 1) : 'la suite'}`); s.addText(rec.slice(0, 7).map(r => ({ text: plain(r), options: { bullet: true, breakLine: true, paraSpaceAfter: 8 } })), Object.assign({}, TX, { x: 0.6, y: 1.4, w: 12.1, h: 5.4, fontSize: 16, valign: 'top' })); }
  await pp.writeFile({ fileName: fileName(P.label, 'pptx') });
  toast('Présentation PowerPoint téléchargée');
}


/* ---------- Facebook et Instagram (Meta Graph API) ---------- */
const META_V = 'v25.0';
const META_SCOPES = 'pages_show_list,pages_read_engagement,read_insights,instagram_basic,instagram_manage_insights,business_management,pages_manage_posts';
const META_KEY = 'assdca_com_meta';
const appUrl = () => location.origin + location.pathname.replace(/index\.html$/, '');
/* Mise à jour en arrière-plan, au plus toutes les 6 heures, tant que la connexion Facebook de la personne est active (aucune clé stockée).
   Connexion expirée : un bandeau propose de se reconnecter, sans jamais quitter la page tout seul. */
const AUTO_GAP = 6 * 36e5, AUTO_LATER = 'assdca_com_meta_later', AUTO_TRY = 'assdca_com_meta_try', STALE = 72 * 36e5;
const lsg = k => { try { return localStorage.getItem(k); } catch (e) { return null; } };
const lss = (k, v) => { try { if (v == null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) { /* stockage indisponible */ } };
const Meta = {
  on: () => !!CFG.metaAppId,
  tok() { try { const t = JSON.parse(sessionStorage.getItem(META_KEY)); return t && t.exp > Date.now() + 60000 ? t.token : null; } catch (e) { return null; } },
  login() {
    sessionStorage.setItem('assdca_com_meta_back', location.hash || '#/parametres');
    const st = 'meta' + uid();
    sessionStorage.setItem('assdca_com_meta_state', st);
    location.href = `https://www.facebook.com/${META_V}/dialog/oauth?client_id=${encodeURIComponent(CFG.metaAppId)}&redirect_uri=${encodeURIComponent(appUrl())}&response_type=token&auth_type=rerequest&scope=${META_SCOPES}&state=${st}`;
  },
  // Retour de Facebook : le jeton arrive dans l'adresse, on le range et on remet la page demandée
  catchRedirect() {
    const h = location.hash;
    if (!/[#&](access_token|error)=/.test(h)) return false;
    const q = new URLSearchParams(h.replace(/^#\/?/, ''));
    const st = q.get('state') || '';
    if (!st.startsWith('meta')) return false;
    const ok = st === sessionStorage.getItem('assdca_com_meta_state');
    if (ok && q.get('access_token')) sessionStorage.setItem(META_KEY, JSON.stringify({ token: q.get('access_token'), exp: Date.now() + (+q.get('expires_in') || 3600) * 1000 }));
    S.metaMsg = !ok ? 'Connexion Facebook refusée : réessayez.' : q.get('error') ? 'Connexion Facebook annulée.' : '';
    S.metaJust = ok && !!q.get('access_token');
    history.replaceState(null, '', location.pathname + location.search + (sessionStorage.getItem('assdca_com_meta_back') || '#/parametres'));
    return true;
  },
  logout() { sessionStorage.removeItem(META_KEY); try { localStorage.removeItem(META_KEY); } catch (e) { /* rien */ } },
  async g(path, token) {
    const t = token || this.tok();
    if (!t) throw { code: 'metalogin', msg: 'Connexion Facebook expirée : reconnectez-vous.' };
    const r = await fetch(`https://graph.facebook.com/${META_V}/${path}${path.includes('?') ? '&' : '?'}access_token=${encodeURIComponent(t)}`);
    const j = await r.json().catch(() => ({}));
    if (!r.ok || j.error) { const e = j.error || {}; if (e.code === 190) { this.logout(); throw { code: 'metalogin', msg: 'Connexion Facebook expirée : reconnectez-vous.' }; } throw { code: 'meta', num: e.code, msg: e.message || 'Erreur Facebook ' + r.status }; }
    return j;
  },
  async pages() {
    const F = 'id,name,access_token,instagram_business_account{id,username}';
    const r = await this.g(`me/accounts?fields=${F}&limit=100`);
    let out = r.data || [];
    {
      // Pages rangées dans un portefeuille business (Les Solidaires, boutiques…) : on les ajoute aussi
      try { const b = await this.g(`me/businesses?fields=owned_pages.limit(100){${F}},client_pages.limit(100){${F}}&limit=50`); (b.data || []).forEach(x => ['owned_pages', 'client_pages'].forEach(k => ((x[k] || {}).data || []).forEach(p => { if (p.access_token && !out.some(o => o.id === p.id)) out.push(p); }))); } catch (e) { if (e.code === 'metalogin') throw e; }
    }
    return out;
  },
  async missing() {
    try { const r = await this.g('me/permissions'); const ok = new Set((r.data || []).filter(x => x.status === 'granted').map(x => x.permission)); return ['pages_show_list', 'pages_read_engagement', 'read_insights'].filter(x => !ok.has(x)); } catch (e) { return []; }
  },
  async list(path, max = 200, token) {
    let out = [], next = path;
    while (next && out.length < max) {
      const r = next.startsWith('http') ? await (await fetch(next)).json() : await this.g(next, token);
      if (r.error) throw r.error.code === 190 ? { code: 'metalogin', msg: 'Connexion Facebook expirée : reconnectez-vous.' } : { code: 'meta', num: r.error.code, msg: r.error.message };
      out = out.concat(r.data || []); next = r.paging && r.paging.next;
    }
    return out;
  },
  async insight(id, metrics, token) {
    // Les indicateurs changent selon les versions de Meta : on essaie dans l'ordre et on garde le premier qui répond
    for (const m of metrics) {
      try { const r = await this.g(`${id}/insights?metric=${m}`, token); const v = r.data && r.data[0] && r.data[0].values && r.data[0].values[0]; if (v && v.value != null) return +v.value || 0; } catch (e) { if (e.code === 'metalogin') throw e; }
    }
    return null;
  }
};
const localDay = iso => isoDay(new Date(iso));
const norm = s => String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
const sim = (a, b) => { const A = new Set(norm(a).split(' ').filter(w => w.length > 3)), B = new Set(norm(b).split(' ').filter(w => w.length > 3)); if (!A.size || !B.size) return 0; let n = 0; A.forEach(w => { if (B.has(w)) n++; }); return n / Math.min(A.size, B.size); };
function recalcPub(p) {
  const st = Object.values(p.stats || {}), m = p.manuel || {};
  p.portee = st.reduce((a, x) => a + (+x.portee || 0), 0) + (+m.portee || 0) || '';
  p.interactions = st.reduce((a, x) => a + (+x.interactions || 0), 0) + (+m.interactions || 0) || '';
}
// Associe chaque post récupéré à une publication : lien déjà saisi, sinon même jour et texte proche
function matchPosts(pubs, posts, canal) {
  const used = new Set(), out = [];
  pubs.forEach(p => { const ids = pubPosts(p, canal); if (!ids.length) return; const po = posts.find(x => ids.some(y => memePost(y, x.id))); if (po) { used.add(po.id); out.push([p, po]); } });
  pubs.forEach(p => { if (out.some(o => o[0] === p)) return; const l = (p.liens || {})[canal]; if (!l) return; const po = posts.find(x => x.permalink && (x.permalink === l || l.includes(x.id.split('_').pop()) || x.permalink.includes(l.replace(/\/$/, '').split('/').pop()))); if (po) { used.add(po.id); out.push([p, po]); } });
  pubs.forEach(p => {
    const multi = (p.cibles || []).filter(c => c.startsWith(canal === 'facebook' ? 'c:fb_' : 'c:ig_')).length > 1 && posts.length > 0 && !((p.parts || {})[canal] || {})[posts[0].compte] && ((p.stats || {})[canal] || {}).compte !== posts[0].compte;
    if (((p.liens || {})[canal] && !p.parLien && !multi) || !p.date || out.some(o => o[0] === p)) return;
    const cands = posts.filter(x => !used.has(x.id) && localDay(x.date) === p.date);
    if (!cands.length) return;
    const txt = ((p.textes || {})[canal] || Object.values(p.textes || {}).join(' ')) + ' ' + p.titre;
    const best = cands.map(x => [x, sim(txt, x.text)]).sort((a, b) => b[1] - a[1])[0];
    if ((cands.length === 1 && !p.parLien && !(multi && (p.liens || {})[canal])) || best[1] >= 0.3) { used.add(best[0].id); out.push([p, best[0]]); }
  });
  return out;
}
/* Pages Facebook reliées : chacune rattachée à une marque, avec son compte Instagram éventuel */
const linkedPages = () => ((D().reglages.meta || {}).pages || []);
const metaLinked = () => Meta.on() && linkedPages().length > 0;
async function livePages() {
  const lp = linkedPages();
  if (!lp.length) throw { msg: 'Reliez d\'abord vos Pages Facebook dans Paramètres.' };
  const all = await Meta.pages();
  const out = lp.map(l => Object.assign({}, all.find(x => x.id === l.pageId) || {}, { lien: l })).filter(x => x.access_token);
  if (!out.length) throw { msg: 'Votre compte Facebook n\'a accès à aucune des Pages reliées.' };
  return out;
}
async function pageById(pageId) { const pg = (await livePages()).find(x => x.id === pageId); if (!pg) { const l = linkedPages().find(x => x.pageId === pageId); throw { msg: `Votre compte Facebook n'a pas accès à la Page « ${(l && l.pageName) || pageId} ».` }; } return pg; }
const FB_F = 'id,message,created_time,permalink_url,status_type,attachments{media_type,type},shares,reactions.summary(total_count).limit(0),comments.summary(total_count).limit(0)';
const IG_F = 'id,caption,timestamp,permalink,like_count,comments_count,media_type,media_product_type';
const mapFb = page => x => ({ id: x.id, canal: 'facebook', compte: 'fb_' + page.id, page, date: x.created_time, text: x.message || '', permalink: x.permalink_url, inter: ((x.reactions && x.reactions.summary.total_count) || 0) + ((x.comments && x.comments.summary.total_count) || 0) + ((x.shares && x.shares.count) || 0),
      det: { reactions: (x.reactions && x.reactions.summary.total_count) || 0, commentaires: (x.comments && x.comments.summary.total_count) || 0, partages: (x.shares && x.shares.count) || 0 }, format: fbFormat(x) });
const mapIg = page => x => ({ id: x.id, canal: 'instagram', compte: 'ig_' + page.instagram_business_account.id, page, date: x.timestamp, text: x.caption || '', permalink: x.permalink, inter: (x.like_count || 0) + (x.comments_count || 0), det: { jaime: x.like_count || 0, commentaires: x.comments_count || 0 }, format: x.media_product_type === 'REELS' ? 'reel' : x.media_type === 'CAROUSEL_ALBUM' ? 'carrousel' : x.media_type === 'VIDEO' ? 'video' : 'photo' });
async function fetchFb(page, days) {
  const since = Math.floor((Date.now() - days * 864e5) / 1000);
  return (await Meta.list(`${page.id}/published_posts?fields=${FB_F}&since=${since}&limit=100`, 1500, page.access_token)).map(mapFb(page));
}
async function fetchIg(page, days) {
  const since = Date.now() - days * 864e5;
  return (await Meta.list(`${page.instagram_business_account.id}/media?fields=${IG_F}&limit=100`, 1500, page.access_token)).filter(x => new Date(x.timestamp) > since).map(mapIg(page));
}
// etat fourni : un compte en échec n'empêche pas les autres, et la cause est notée. Sans etat (import) : toute erreur arrête l'opération.
async function fetchAll(days, quiet, etat) {
  const pages = await livePages(); let fb = [], ig = [];
  const lire = async (id, fn) => {
    try { const r = await fn(); if (etat) etat[id] = { ok: true }; return r; }
    catch (e) { if (!etat || e.code === 'metalogin') throw e; etat[id] = { err: causeOf(e) }; return []; }
  };
  if (etat) linkedPages().filter(l => !pages.some(p => p.id === l.pageId)).forEach(l => { etat['fb_' + l.pageId] = { err: 'acces' }; if (l.igId) etat['ig_' + l.igId] = { err: 'acces' }; });
  for (const pg of pages) {
    if (!quiet) toast(`Lecture de « ${pg.name} »…`);
    fb = fb.concat(await lire('fb_' + pg.id, () => fetchFb(pg, days)));
    if (pg.instagram_business_account) ig = ig.concat(await lire('ig_' + pg.instagram_business_account.id, () => fetchIg(pg, days)));
    else if (etat && pg.lien.igId) etat['ig_' + pg.lien.igId] = { err: 'delie' };
  }
  return { fb, ig, pages };
}
/* État de chaque Page et compte : vert (à jour), orange (à surveiller), rouge (plus de 3 jours) */
const CAUSES = { absent: 'Cette Page n\'est pas dans les clés du relais : il faut régénérer les clés en la cochant.', acces: 'La dernière personne qui a lancé la mise à jour n\'a pas accès à cette Page dans Facebook.', delie: 'Ce compte Instagram n\'est plus relié à sa Page Facebook, ou n\'a pas été coché à la connexion.', droits: 'Facebook a refusé la lecture : autorisation manquante sur ce compte.', quota: 'Trop de demandes envoyées à Facebook : nouvel essai plus tard.', cle: 'La clé de cette Page n\'est plus valable : il faut la régénérer dans le relais.', meta: 'Facebook n\'a pas répondu correctement : nouvel essai à la prochaine mise à jour.' };
const causeOf = e => { const c = +(e && e.num) || 0; return [4, 17, 32, 613].includes(c) ? 'quota' : c === 10 || (c >= 200 && c < 300) ? 'droits' : 'meta'; };
function accList() {
  const m = D().reglages.meta || {}, et = m.etat || {}, now = Date.now(), out = [];
  linkedPages().forEach(l => [['facebook', 'fb_' + l.pageId, l.pageName], l.igId ? ['instagram', 'ig_' + l.igId, '@' + (l.igUser || l.pageName)] : null].filter(Boolean).forEach(([canal, id, nom]) => {
    const e = et[id] || {}, ok = e.ok || (et[id] ? '' : m.derniere) || '', age = ok ? now - new Date(ok).getTime() : Infinity;
    const niv = age > STALE ? 'r' : e.err || age > 24 * 36e5 ? 'o' : 'v';
    out.push({ canal, id, nom, marque: l.marque, ok, age, niv, cause: e.err ? CAUSES[e.err] || CAUSES.meta : niv === 'v' ? '' : ok ? (m.relais ? 'Le relais n\'a rien transmis récemment.' : 'Aucune mise à jour récente : quelqu\'un doit se reconnecter à Facebook.') : 'Jamais mis à jour.' });
  }));
  return out;
}
// Relais en service : il passe quatre fois par jour, personne n'a besoin d'être connecté à Facebook
const relaisOn = () => { const m = D().reglages.meta || {}; return !!m.relais && Date.now() - new Date(m.relais).getTime() < STALE; };
const metaDue = () => { const l = accList(); return l.length > 0 && !relaisOn() && l.some(a => a.age > AUTO_GAP); };
const quand = iso => iso ? new Date(iso).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) : 'jamais';
function metaBar() {
  if (!metaLinked() || !isCom() || S.metaRun) return '';
  const co = !!Meta.tok(), rouges = accList().filter(a => a.niv === 'r');
  const btn = co ? '<button class="btn sm" data-a="metaSync">Mettre à jour</button>' : '<button class="btn sm p" data-a="metaLogin">Se reconnecter</button>';
  const fin = (D().reglages.meta || {}).relaisFin, j = fin ? Math.ceil((new Date(fin).getTime() - Date.now()) / 864e5) : null;
  if (isAdmin() && relaisOn() && j != null && j <= 14) return `<div class="gbar info" role="status">${ic('alert', 16)}<span><b>Clés Facebook à renouveler ${j > 0 ? `avant le ${new Date(fin).toLocaleDateString('fr-FR')}` : 'maintenant'}</b> : sans cela, le relais ne pourra plus lire les Pages.</span><a class="btn sm" href="#/parametres/reseaux">Voir l'état</a></div>`;
  if (isAdmin() && rouges.length) return `<div class="gbar" role="status">${ic('alert', 16)}<span><b>${rouges.length} compte${rouges.length > 1 ? 's' : ''} sans mise à jour depuis plus de 3 jours</b> : ${rouges.map(a => esc(a.nom)).join(', ')}.</span><a class="btn sm" href="#/parametres/reseaux">Voir l'état</a>${btn}</div>`;
  if (co || !metaDue() || lsg(AUTO_LATER) === today()) return '';
  return `<div class="gbar info" role="status">${ic('refresh', 16)}<span>Les chiffres Facebook et Instagram ne sont plus à jour. Reconnectez-vous à Facebook pour les actualiser.</span>${btn}<button class="btn sm ghost" data-a="metaLater">Plus tard</button></div>`;
}
// Une publication vise un compte précis (cible) ou, à défaut, n'importe quelle Page du canal
const pubWants = (p, po) => { if (!(p.canaux || []).includes(po.canal)) return false; const pref = po.canal === 'facebook' ? 'c:fb_' : 'c:ig_'; const cs = (p.cibles || []).filter(c => c.startsWith(pref)); if (cs.length) return cs.includes('c:' + po.compte); return !linkedPages().some(l => l.marque === p.marque) || po.page.lien.marque === p.marque; };
function matchAll(pubs, fb, ig) {
  const out = [];
  [['facebook', fb], ['instagram', ig]].forEach(([canal, posts]) => {
    const byCompte = {}; posts.forEach(po => (byCompte[po.compte] = byCompte[po.compte] || []).push(po));
    Object.values(byCompte).forEach(list => out.push(...matchPosts(pubs.filter(p => pubWants(p, list[0])), list, canal)));
  });
  return out;
}
// Format d'une publication Facebook : photo, vidéo, carrousel, lien ou texte seul
function fbFormat(x) {
  const a = ((x.attachments || {}).data || [])[0] || {}, t = String(a.media_type || a.type || '').toLowerCase(), s = String(x.status_type || '');
  if (/reel/.test(t)) return 'reel';
  if (/video/.test(t) || s === 'added_video') return 'video';
  if (/album|carousel/.test(t)) return 'carrousel';
  if (/photo|image/.test(t) || s === 'added_photos') return 'photo';
  if (/share|link/.test(t) || s === 'shared_story') return 'lien';
  return 'texte';
}
// Valeurs d'insights multiples (indicateurs absents ignorés)
async function insights(id, metrics, token) {
  const out = {};
  for (const m of metrics) { try { const r = await Meta.g(`${id}/insights?metric=${m}`, token); const v = r.data && r.data[0] && r.data[0].values && r.data[0].values[0]; if (v && v.value != null) out[m] = v.value; } catch (e) { if (e.code === 'metalogin') throw e; } }
  return out;
}
async function postStats(po, token) {
  if (po.st) return po.st; // déjà lues par le relais
  const s = await postStatsBase(po, token);
  s.format = po.format;
  const ex = {};
  if (po.canal === 'facebook') {
    const r = await insights(po.id, ['post_clicks_by_type'].concat(/video|reel/.test(po.format || '') ? ['post_video_views', 'post_video_avg_time_watched'] : []), token);
    const ck = r.post_clicks_by_type; if (ck && typeof ck === 'object') { ex.clics = Object.values(ck).reduce((a, v) => a + (+v || 0), 0); ex.clicsLien = +ck['link clicks'] || 0; }
    if (r.post_video_views != null) ex.vues = +r.post_video_views || 0;
    if (r.post_video_avg_time_watched != null) ex.dureeMoy = Math.round((+r.post_video_avg_time_watched || 0) / 1000);
  } else {
    const r = await insights(po.id, ['saved', 'shares'].concat(/video|reel/.test(po.format || '') ? ['views', 'ig_reels_avg_watch_time'] : []), token);
    if (r.saved != null) ex.enregistrements = +r.saved || 0;
    if (r.shares != null) ex.partages = +r.shares || 0;
    if (r.views != null) ex.vues = +r.views || 0;
    if (r.ig_reels_avg_watch_time != null) ex.dureeMoy = Math.round((+r.ig_reels_avg_watch_time || 0) / 1000);
  }
  s.det = Object.assign({}, s.det || {}, ex);
  return s;
}
async function postStatsBase(po, token) {
  if (po.canal === 'facebook') return { postId: po.id, compte: po.compte, det: po.det, portee: await Meta.insight(po.id, ['post_impressions_unique', 'post_total_media_view_unique'], token), interactions: po.inter, lien: po.permalink, maj: today() };
  const reach = await Meta.insight(po.id, ['reach', 'views'], token);
  const tot = await Meta.insight(po.id, ['total_interactions'], token);
  return { postId: po.id, compte: po.compte, det: po.det, portee: reach, interactions: tot != null ? tot : po.inter, lien: po.permalink, maj: today() };
}
async function inBatches(items, fn, label) {
  const out = [];
  for (let i = 0; i < items.length; i += 5) {
    if (label && items.length > 10) toast(`${label} ${Math.min(i + 5, items.length)} / ${items.length}…`);
    out.push(...await Promise.all(items.slice(i, i + 5).map(fn)));
  }
  return out;
}
/* Une même publication peut paraître sur plusieurs Pages : chaque Page garde ses résultats (p.parts), et le canal en porte le total */
const applyStats = (p, canal, s) => {
  p.stats = p.stats || {}; p.liens = p.liens || {}; p.postIds = p.postIds || {};
  const av = p.stats[canal] || {}, parts = (p.parts = p.parts || {})[canal] = p.parts[canal] || {}, cpt = s.compte || av.compte || '_';
  if (!Object.keys(parts).length && av.compte && av.compte !== cpt) parts[av.compte] = Object.assign({}, av, { postId: p.postIds[canal] || '', lien: p.liens[canal] || '' });
  const old = parts[cpt] || (av.compte === cpt || !av.compte ? av : {});
  parts[cpt] = Object.assign({ format: s.format || old.format, portee: s.portee == null ? old.portee || 0 : s.portee, interactions: s.interactions, maj: s.maj }, s.compte ? { compte: s.compte } : {}, s.det || {}, { postId: s.postId || '', lien: s.lien || '' });
  const l = Object.values(parts), un = l.length === 1, tot = Object.assign({}, parts[cpt]); delete tot.postId; delete tot.lien;
  if (!un) { delete tot.compte; ['portee', 'interactions', 'reactions', 'commentaires', 'partages', 'clics', 'clicsLien', 'vues', 'enregistrements'].forEach(k => { if (l.some(x => x[k] != null)) tot[k] = l.reduce((a, x) => a + (+x[k] || 0), 0); }); }
  p.stats[canal] = tot;
  if (un || !p.liens[canal]) p.liens[canal] = s.lien;
  if (s.postId && (un || !p.postIds[canal])) p.postIds[canal] = s.postId;
  if (p.manuel && p.manuel.migre) delete p.manuel; recalcPub(p);
};
// Tous les numéros de posts d'une publication, une Page = un post
const pubPosts = (p, canal) => [...new Set([(p.postIds || {})[canal]].concat(Object.values((p.parts || {})[canal] || {}).map(x => x.postId), canal === 'facebook' && p.fb ? (p.fb.posts || []).map(x => x.id).concat(p.fb.id) : [], Object.entries((p.env || {}).comptes || {}).filter(([k]) => k.startsWith(canal === 'facebook' ? 'fb_' : 'ig_')).map(([, x]) => x.id)).filter(Boolean).map(String))];
const memePost = (a, b) => a === b || ((!a.includes('_') || !b.includes('_')) && a.split('_').pop() === b.split('_').pop());
// Abonnés de chaque Page et compte Instagram : un relevé par jour, et l'historique Facebook des 90 derniers jours quand Meta le fournit
// Statistiques des Pages et comptes : abonnés gagnés et perdus, profil des abonnés Instagram, visites et clics du profil
async function pageStats(pages) {
  const out = { flux: {}, demo: {}, profil: {} }, now = Math.floor(Date.now() / 1000), d90 = now - 90 * 864e5 / 1000, d28 = now - 28 * 864e5 / 1000;
  const series = async (id, metric, token, since, extra = '') => { try { const r = await Meta.g(`${id}/insights?metric=${metric}&period=day&since=${Math.floor(since)}&until=${now}${extra}`, token); return ((r.data && r.data[0] && r.data[0].values) || []).filter(v => v.value != null && v.end_time); } catch (e) { if (e.code === 'metalogin') throw e; return []; } };
  for (const pg of pages) {
    const fid = 'fb_' + pg.id, f = out.flux[fid] = {};
    (await series(pg.id, 'page_daily_follows_unique', pg.access_token, d90)).forEach(v => { const k = localDay(v.end_time); (f[k] = f[k] || [0, 0])[0] = +v.value || 0; });
    (await series(pg.id, 'page_daily_unfollows_unique', pg.access_token, d90)).forEach(v => { const k = localDay(v.end_time); (f[k] = f[k] || [0, 0])[1] = +v.value || 0; });
    const ig = pg.instagram_business_account; if (!ig) continue;
    const iid = 'ig_' + ig.id, g = out.flux[iid] = {};
    (await series(ig.id, 'follower_count', pg.access_token, d28)).forEach(v => { g[localDay(v.end_time)] = [+v.value || 0, null]; });
    const demo = {};
    for (const b of ['age', 'gender', 'city']) {
      for (const tf of ['&timeframe=this_month', '']) {
        try {
          const r = await Meta.g(`${ig.id}/insights?metric=follower_demographics&period=lifetime&metric_type=total_value&breakdown=${b}${tf}`, pg.access_token);
          const res = (((((r.data || [])[0] || {}).total_value || {}).breakdowns || [])[0] || {}).results || [];
          if (res.length) { demo[b] = Object.fromEntries(res.map(x => [String((x.dimension_values || [])[0] || '?'), +x.value || 0])); break; }
        } catch (e) { if (e.code === 'metalogin') throw e; }
      }
    }
    if (Object.keys(demo).length) out.demo[iid] = Object.assign(demo, { date: today() });
    // Visites du profil et clics vers le site : mois en cours
    const m0 = new Date(); m0.setDate(1); m0.setHours(0, 0, 0, 0);
    const pr = {};
    for (const m of ['profile_views', 'website_clicks']) { try { const r = await Meta.g(`${ig.id}/insights?metric=${m}&period=day&metric_type=total_value&since=${Math.floor(m0 / 1000)}&until=${now}`, pg.access_token); const v = (((r.data || [])[0] || {}).total_value || {}).value; if (v != null) pr[m === 'profile_views' ? 'vues' : 'clics'] = +v || 0; } catch (e) { if (e.code === 'metalogin') throw e; } }
    if (Object.keys(pr).length) out.profil[iid] = { [today().slice(0, 7)]: pr };
  }
  return out;
}
function mergePageStats(d, ps) {
  if (!ps) return;
  const m = d.reglages.meta = d.reglages.meta || {}, lim = addDays(today(), -800);
  m.flux = m.flux || {}; Object.entries(ps.flux).forEach(([id, f]) => { const t = m.flux[id] = m.flux[id] || {}; Object.entries(f).forEach(([k, v]) => { t[k] = v; }); Object.keys(t).forEach(k => { if (k < lim) delete t[k]; }); });
  m.demo = Object.assign({}, m.demo, ps.demo);
  m.profil = m.profil || {}; Object.entries(ps.profil).forEach(([id, p]) => { m.profil[id] = Object.assign({}, m.profil[id], p); });
}
async function followersSnapshot(pages) {
  const out = [];
  for (const pg of pages) {
    try { const r = await Meta.g(`${pg.id}?fields=followers_count,fan_count`, pg.access_token); const n = r.followers_count != null ? r.followers_count : r.fan_count; if (n != null) out.push({ id: 'fb_' + pg.id, date: today(), n }); } catch (e) { if (e.code === 'metalogin') throw e; }
    try {
      const since = Math.floor((Date.now() - 90 * 864e5) / 1000);
      const r = await Meta.g(`${pg.id}/insights?metric=page_follows&period=day&since=${since}&until=${Math.floor(Date.now() / 1000)}`, pg.access_token);
      ((r.data && r.data[0] && r.data[0].values) || []).forEach(v => { if (v.value != null && v.end_time) out.push({ id: 'fb_' + pg.id, date: localDay(v.end_time), n: +v.value, hist: 1 }); });
    } catch (e) { if (e.code === 'metalogin') throw e; }
    if (pg.instagram_business_account) { try { const r = await Meta.g(`${pg.instagram_business_account.id}?fields=followers_count`, pg.access_token); if (r.followers_count != null) out.push({ id: 'ig_' + pg.instagram_business_account.id, date: today(), n: r.followers_count }); } catch (e) { if (e.code === 'metalogin') throw e; } }
  }
  return out;
}
const mergeFollowers = (d, snaps) => { const m = d.reglages.meta; const list = (m.abonnes || []).filter(a => !snaps.some(s => s.id === a.id && s.date === a.date)); m.abonnes = list.concat(snaps.map(({ id, date, n }) => ({ id, date, n }))).sort((a, b) => a.date.localeCompare(b.date)).slice(-4000); };
async function metaSync(quiet) {
  lss(AUTO_TRY, String(Date.now()));
  const etat = {}, { fb, ig, pages } = await fetchAll(400, quiet, etat);
  const okN = Object.values(etat).filter(e => e.ok).length; S.metaEch = Object.values(etat).filter(e => e.err).length;
  let snaps = []; try { snaps = await followersSnapshot(pages); } catch (e) { if (e.code === 'metalogin') throw e; }
  let pst = null; try { pst = await pageStats(pages); } catch (e) { if (e.code === 'metalogin') throw e; }
  const pubs = D().publications.filter(p => p.statut === 'pub' || (p.statut === 'prog' && p.fb && p.fb.id && p.date <= today()));
  const pairs = matchAll(pubs, fb, ig);
  const res = await inBatches(pairs, async ([p, po]) => [p.id, po, await postStats(po, po.page.access_token)], 'Statistiques');
  await mutate(d => {
    res.forEach(([id, po, s]) => { const p = d.publications.find(x => x.id === id); if (p) { applyStats(p, po.canal, s); if (p.statut === 'prog') p.statut = 'pub'; } });
    const now = new Date().toISOString(), av = (d.reglages.meta || {}).etat || {}, leg = (d.reglages.meta || {}).derniere || '';
    const et = {}; Object.entries(etat).forEach(([id, e]) => { et[id] = e.ok ? { ok: now } : { ok: av[id] ? av[id].ok || '' : leg, err: e.err, essai: now }; });
    d.reglages.meta = Object.assign({}, d.reglages.meta, okN ? { derniere: now, par: S.user.nom } : {}, { etat: et });
    mergeFollowers(d, snaps);
    mergePageStats(d, pst);
  }, `a récupéré les statistiques Facebook et Instagram (${res.length} publication${res.length > 1 ? 's' : ''})`, { lenient: true });
  S.metaNouv = (await importPosts(fb, ig, true)).n;
  return res.length;
}
// Import de l'historique : chaque post absent de l'application devient une publication « Publiée »
const syncMsg = n => { const nv = S.metaNouv || 0; S.metaNouv = 0; const ech = S.metaEch || 0; S.metaEch = 0; return (n ? `Statistiques mises à jour pour ${n} publication${n > 1 ? 's' : ''}` : 'Statistiques à jour') + (nv ? ` · ${nv} nouvelle${nv > 1 ? 's' : ''} publication${nv > 1 ? 's' : ''} ajoutée${nv > 1 ? 's' : ''} depuis Facebook et Instagram` : '') + (ech ? ` · ${ech} compte${ech > 1 ? 's' : ''} non lu${ech > 1 ? 's' : ''}, voir Paramètres` : ''); };
/* Relais : un programme hors de l'application lit les Pages et dépose un fichier dans SharePoint ; la première personne qui ouvre l'application l'intègre */
const lienSur = (u, canal) => { const l = parseLien(u); return !!l && l.canal === canal; };
function relayPosts(r) {
  const out = { facebook: [], instagram: [] }, txt = (v, n) => String(v == null ? '' : v).slice(0, n);
  (Array.isArray(r.posts) ? r.posts : []).forEach(x => {
    const s = (r.stats || {})[x.id]; if (!s || !out[x.canal] || !x.id || isNaN(new Date(x.date)) || !lienSur(x.permalink, x.canal)) return;
    const l = linkedPages().find(q => (x.canal === 'facebook' ? 'fb_' + q.pageId : 'ig_' + q.igId) === x.compte); if (!l) return;
    const num = v => v == null ? null : (+v || 0), det = {}; Object.entries(s.det || {}).forEach(([k, v]) => { if (/^[a-zA-Z]{2,20}$/.test(k)) det[k] = +v || 0; });
    const format = /^[a-z]{2,12}$/.test(x.format || '') ? x.format : 'texte';
    out[x.canal].push({ id: txt(x.id, 80), canal: x.canal, compte: x.compte, date: x.date, text: txt(x.text, 70000), permalink: x.permalink, inter: +x.inter || 0, det, format, page: { id: l.pageId, name: l.pageName, lien: l, instagram_business_account: l.igId ? { id: l.igId } : null },
      st: { postId: txt(x.id, 80), compte: x.compte, det, portee: num(s.portee), interactions: +s.interactions || 0, lien: x.permalink, maj: /^\d{4}-\d\d-\d\d$/.test(s.maj) ? s.maj : today(), format } });
  });
  return out;
}
async function relayApply(r) {
  const fait = d => { const a = (d.reglages.meta || {}).relais; return !!a && a >= r.date; };
  if (!r || r.v !== 1 || isNaN(new Date(r.date)) || new Date(r.date).getTime() > Date.now() + 36e5 || fait(D())) return null;
  const { facebook: fb, instagram: ig } = relayPosts(r);
  const pairs = matchAll(D().publications.filter(p => p.statut === 'pub' || (p.statut === 'prog' && p.fb && p.fb.id && p.date <= today())), fb, ig).map(([p, po]) => [p.id, po]);
  const ids = new Set(linkedPages().flatMap(l => ['fb_' + l.pageId].concat(l.igId ? ['ig_' + l.igId] : []))), garde = o => Object.fromEntries(Object.entries(o || {}).filter(([k, v]) => ids.has(k) && v && typeof v === 'object'));
  const jour = k => /^\d{4}-\d\d-\d\d$/.test(k);
  const snaps = (r.abonnes || []).filter(a => a && ids.has(a.id) && jour(a.date) && a.n >= 0), pst = r.profils ? { flux: garde(r.profils.flux), demo: garde(r.profils.demo), profil: garde(r.profils.profil) } : null;
  await mutate(d => {
    if (fait(d)) return;
    pairs.forEach(([id, po]) => { const p = d.publications.find(x => x.id === id); if (p) { applyStats(p, po.canal, po.st); if (p.statut === 'prog') p.statut = 'pub'; } });
    const m = d.reglages.meta = Object.assign({}, d.reglages.meta), av = m.etat || {}, leg = m.derniere || '', et = {};
    ids.forEach(id => { const e = (r.etat || {})[id]; et[id] = e && e.ok ? { ok: r.date } : { ok: av[id] ? av[id].ok || '' : leg, err: e ? (CAUSES[e.err] ? e.err : 'meta') : 'absent', essai: r.date }; });
    Object.assign(m, { etat: et, envois: r.droits && typeof r.droits === 'object' ? { fb: r.droits.fb === true, ig: r.droits.ig === true } : {}, relais: r.date, relaisFin: r.fin && !isNaN(new Date(r.fin)) ? r.fin : '' });
    if (Object.values(et).some(e => e.ok === r.date)) { m.derniere = r.date; m.par = 'le relais'; }
    mergeFollowers(d, snaps); mergePageStats(d, pst);
  }, r.rapide ? null : `a intégré les données du relais (${pairs.length} publication${pairs.length > 1 ? 's' : ''})`, { lenient: true });
  S.metaNouv = (await importPosts(fb, ig, true)).n;
  return pairs.length;
}
async function relayQuiet() {
  if (S.relRun || S.metaRun || !metaLinked() || !isCom() || editing()) return false;
  S.relRun = true;
  try { const f = await store.relay(S.relTag); S.relErr = ''; if (!f) return false; if (!f.data) return true; const n = await relayApply(f.data); S.relTag = f.etag; if (n != null) { const nv = S.metaNouv || 0; S.metaNouv = 0; render(); if (nv) toast(`${nv} nouvelle${nv > 1 ? 's' : ''} publication${nv > 1 ? 's' : ''} ajoutée${nv > 1 ? 's' : ''} depuis Facebook et Instagram`); } return true; }
  catch (e) { console.warn('[relais]', e && (e.code || e.message)); S.relErr = String((e && (e.code || e.message)) || 'inconnue').slice(0, 80); if (isAdmin() && S.route.name === 'parametres' && !editing()) render(); return false; }
  finally { S.relRun = false; }
}
const autoMaj = () => relayQuiet().then(() => envTout()).then(() => metaQuiet());
// En arrière-plan, avec la connexion Facebook déjà active (jamais de passage par Facebook en cours de travail)
function metaQuiet() {
  if (S.metaRun || !Meta.on() || !metaLinked() || !isCom() || !Meta.tok()) return;
  if (!metaDue() || Date.now() - (+lsg(AUTO_TRY) || 0) < AUTO_GAP) return;
  S.metaRun = true; if (S.route.name === 'stats') render();
  metaSync(true).then(n => { S.metaRun = false; toast('Mise à jour automatique · ' + syncMsg(n)); render(); }).catch(() => { S.metaRun = false; if (S.route.name === 'stats') render(); });
}
async function metaImport(years = 1) {
  const { fb, ig } = await fetchAll(366 * years);
  return importPosts(fb, ig);
}
// Crée une publication « Publiée » pour chaque post absent de l'application (postés directement sur Facebook ou Instagram)
async function importPosts(fb, ig, auto, unSeul) {
  const pubs = D().publications, ign = new Set(((D().reglages.meta || {}).ignores) || []);
  // Le relais donne tout l'historique : un message absent est repris, sauf s'il a été supprimé ici
  if (auto && !relaisOn()) { const m = D().reglages.meta || {}, ref = m.importe, since = ref ? new Date(ref).getTime() - 3 * 864e5 : Date.now() - 60 * 864e5; fb = fb.filter(x => new Date(x.date).getTime() >= since); ig = ig.filter(x => new Date(x.date).getTime() >= since); }
  fb = fb.filter(x => !ign.has(x.id)); ig = ig.filter(x => !ign.has(x.id));
  const known = new Set();
  const hm = iso => { const t = new Date(iso); return `${pad(t.getHours())}:${pad(t.getMinutes())}`; };
  const clean = t => String(t || '').replace(/\s+/g, ' ').trim().slice(0, 120);
  const isKnown = po => pubs.some(p => pubPosts(p, po.canal).some(y => memePost(y, po.id)) || (p.liens || {})[po.canal] === po.permalink || (p.importe && !(p.postIds || {})[po.canal] && (p.canaux || []).includes(po.canal) && p.date === localDay(po.date) && p.heure === hm(po.date) && clean((p.textes || {})[po.canal]) === clean(po.text)));
  fb.concat(ig).forEach(po => { if (isKnown(po)) known.add(po.id); });
  matchAll(pubs, fb, ig).forEach(([, po]) => known.add(po.id));
  const nf = fb.filter(x => !known.has(x.id)), ni = ig.filter(x => !known.has(x.id));
  if (!nf.length && !ni.length) return { n: 0 };
  const stats = new Map();
  (await inBatches(nf.concat(ni), async po => [po.id, await postStats(po, po.page.access_token)], 'Import')).forEach(([id, s]) => stats.set(id, s));
  // Un même message publié le même jour sur Facebook et Instagram = une seule publication
  const groups = nf.map(f => [f]); const usedIg = new Set();
  groups.forEach(g => { const f = g[0]; const m = ni.filter(x => !usedIg.has(x.id) && x.page.id === f.page.id && localDay(x.date) === localDay(f.date)).map(x => [x, sim(f.text, x.text)]).sort((a, b) => b[1] - a[1])[0]; if (m && m[1] >= 0.4) { usedIg.add(m[0].id); g.push(m[0]); } });
  ni.filter(x => !usedIg.has(x.id)).forEach(x => groups.push([x]));
  const titre = t => { const l = String(t || '').split('\n').map(x => x.trim()).find(Boolean) || ''; return l ? (l.length > 70 ? l.slice(0, 67).replace(/\s+\S*$/, '') + '…' : l) : ''; };
  await mutate(d => {
    groups.forEach(g => {
      if (g.some(x => d.publications.some(p => pubPosts(p, x.canal).some(y => memePost(y, x.id))))) return; // ajouté entre-temps par quelqu'un d'autre
      const dt = new Date(g[0].date);
      const p = { id: uid(), titre: titre(g[0].text) || `Publication ${g.map(x => CANAUX[x.canal][0]).join(' et ')} du ${fmtD(localDay(g[0].date))}`, marque: g[0].page.lien.marque || 'assdca', statut: 'pub', canaux: g.map(x => x.canal), cibles: g.map(x => 'c:' + x.compte), date: isoDay(dt), heure: `${pad(dt.getHours())}:${pad(dt.getMinutes())}`, redacteur: '', campagne: '', demande: '', textes: Object.fromEntries(g.map(x => [x.canal, x.text])), medias: [], checklist: {}, comments: [], importe: true, creeLe: today(), creePar: S.user.nom };
      g.forEach(x => applyStats(p, x.canal, stats.get(x.id)));
      d.publications.push(p);
    });
    if (!unSeul) d.reglages.meta = Object.assign({}, d.reglages.meta, { importe: new Date().toISOString() });
  }, `a importé ${groups.length} publication${groups.length > 1 ? 's' : ''} depuis Facebook et Instagram`, { lenient: true });
  return { n: groups.length };
}
/* Programmation sur la Page Facebook : Facebook publie lui-même à l'heure prévue */
const fbWhen = p => { const [h, m] = (p.heure || '10:00').split(':').map(Number); const d = parseD(p.date); d.setHours(h, m || 0, 0, 0); return d; };
const fbTargets = p => { const lp = linkedPages(); const ids = pubCibles(p).filter(c => c.startsWith('c:fb_')).map(c => c.slice(5)); return ids.length ? lp.filter(l => ids.includes(l.pageId)) : (lp.find(l => l.marque === p.marque) ? [lp.find(l => l.marque === p.marque)] : []); };
function fbCheck(p) {
  if (!Meta.on() || !(p.canaux || []).includes('facebook') || !fbTargets(p).length) return null;
  if (!((p.textes || {}).facebook || '').trim()) return 'Pas de texte Facebook : la publication n\'est pas envoyée à Facebook.';
  if (!p.date) return 'Pas de date de diffusion : la publication n\'est pas envoyée à Facebook.';
  const t = fbWhen(p).getTime(), now = Date.now();
  if (t < now + 10 * 60000) return 'Date trop proche ou passée : Facebook exige au moins 10 minutes d\'avance. Publiez-la à la main.';
  if (t > now + 30 * 864e5) return 'Date à plus de 30 jours : Facebook refuse. Validez de nouveau dans les 30 jours avant la date.';
  return 'ok';
}
const fbImage = p => (p.medias || []).map(id => D().medias.find(m => m.id === id)).find(m => m && m.type !== 'video' && m.type !== 'document');
/* Lit la photo avant tout envoi : si elle est illisible, rien ne part sur Facebook */
async function fbBlob(p) {
  const img = fbImage(p);
  if (!img) return null;
  let blob = null;
  try { blob = await store.blob(img); } catch (e) { blob = null; }
  if (!blob || !blob.size) throw { msg: `Rien n'a été envoyé à Facebook : la photo « ${img.titre || img.name} » n'a pas pu être lue. Réessayez, ou remplacez la photo.` };
  return blob;
}
async function fbScheduleOne(p, page, blob) {
  const when = Math.floor(fbWhen(p).getTime() / 1000);
  const msg = p.textes.facebook;
  const img = fbImage(p);
  const fd = new FormData();
  fd.append('access_token', page.access_token); fd.append('published', 'false'); fd.append('scheduled_publish_time', String(when));
  let url;
  if (blob) { fd.append('source', blob, img.name || 'image.jpg'); fd.append('caption', msg); fd.append('unpublished_content_type', 'SCHEDULED'); url = `${page.id}/photos`; }
  else { fd.append('message', msg); url = `${page.id}/feed`; }
  const r = await fetch(`https://graph.facebook.com/${META_V}/${url}`, { method: 'POST', body: fd });
  const j = await r.json().catch(() => ({}));
  if (!r.ok || j.error) { const e = j.error || {}; if (e.code === 190) { Meta.logout(); throw { code: 'metalogin', msg: 'Connexion Facebook expirée : reconnectez-vous puis approuvez de nouveau.' }; } throw { msg: `Facebook a refusé la programmation sur « ${page.name} » : ` + (e.error_user_msg || e.message || r.status) }; }
  return { pageId: page.id, id: j.post_id || j.id, image: !!blob };
}
const fbDelete = async (id, token) => { try { const r = await fetch(`https://graph.facebook.com/${META_V}/${id}?access_token=${encodeURIComponent(token)}`, { method: 'DELETE' }); return r.ok; } catch (e) { return false; } };
/* Une page a échoué : retire les envois déjà programmés, pour pouvoir recommencer sans doublon */
async function fbAnnule(pages, posts, page, e) {
  const nom = x => `« ${x.name} »`;
  const reste = [];
  for (const x of posts) { const pg = pages.find(y => y.id === x.pageId); if (!(await fbDelete(x.id, pg.access_token))) reste.push(nom(pg)); }
  let msg = (e && e.msg) || `Pas de réponse de Facebook pour ${nom(page)}.`;
  if (!/[.!?]$/.test(msg)) msg += '.';
  if (!e || !e.msg) reste.push(nom(page)); // réponse perdue : le post a pu être créé quand même
  if (reste.length) msg += ` Avant de recommencer, vérifiez dans Meta Business Suite qu'il ne reste pas de post programmé sur ${reste.join(', ')}.`;
  else msg += posts.length ? ' Les envois déjà faits sur les autres pages ont été annulés : rien n\'est programmé, vous pouvez recommencer.' : ' Rien n\'est programmé.';
  return { code: e && e.code, msg };
}
async function fbSchedule(p) {
  const targets = fbTargets(p);
  const blob = await fbBlob(p);
  // Accès à toutes les pages vérifié avant le premier envoi
  const pages = [];
  for (const t of targets) pages.push(await pageById(t.pageId));
  const posts = [];
  for (const page of pages) {
    try { posts.push(await fbScheduleOne(p, page, blob)); }
    catch (e) { throw await fbAnnule(pages, posts, page, e); }
  }
  return { id: posts[0].id, posts, pour: fbWhen(p).toISOString(), le: new Date().toISOString(), par: S.user.nom, image: posts.some(x => x.image) };
}
async function fbUnschedule(p) {
  if (!p.fb || !p.fb.id || p.statut === 'pub' || !Meta.tok()) return false;
  const posts = p.fb.posts || [{ pageId: (linkedPages()[0] || {}).pageId, id: p.fb.id }];
  try { let ok = true; for (const x of posts) { const page = await pageById(x.pageId); const r = await fetch(`https://graph.facebook.com/${META_V}/${x.id}?access_token=${encodeURIComponent(page.access_token)}`, { method: 'DELETE' }); ok = ok && r.ok; } return ok; } catch (e) { return false; }
}
async function choosePage() {
  const pages = await Meta.pages();
  if (!pages.length) {
    const miss = await Meta.missing();
    Meta.logout();
    if (miss.length) throw { msg: 'Facebook n\'a pas accordé l\'accès aux Pages (autorisation refusée lors de la connexion). Cliquez à nouveau sur « Connecter Facebook » et acceptez toutes les autorisations demandées.' };
    throw { msg: 'Aucune Page n\'a été partagée avec l\'application. Cliquez à nouveau sur « Connecter Facebook », puis « Modifier l\'accès » et cochez les Pages de l\'ASSDCA et leurs comptes Instagram.' };
  }
  const cur = linkedPages();
  const guess = pg => { const c = cur.find(l => l.pageId === pg.id); if (c) return c.marque; const n = norm(pg.name); const ms = D().reglages.marques.slice().sort((a, b) => (a.id === 'assdca') - (b.id === 'assdca')); const m = ms.find(x => n.includes(norm(x.nom).replace(/^les /, '').replace(/ de l assdca$/, '')) || n.includes(x.id)); return cur.length ? '' : (m ? m.id : (/assdca|sauvetage/.test(n) ? 'assdca' : '')); };
  const fields = pages.map(pg => ({ n: 'pg_' + pg.id, l: pg.name + (pg.instagram_business_account ? ' · Instagram @' + pg.instagram_business_account.username : ''), t: 'select', o: [['', 'Ne pas relier'], ...D().reglages.marques.map(m => [m.id, 'Marque ' + m.nom])], full: 1 }));
  const values = Object.fromEntries(pages.map(pg => ['pg_' + pg.id, guess(pg)]));
  return new Promise(res => openForm({ title: 'Pages Facebook à relier', submit: 'Enregistrer', fields: [...fields, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Chaque Page reliée devient un compte de publication, avec son Instagram s\'il y en a un. Les posts importés prennent la marque de leur Page.</p>' }], values, onSubmit: async v => {
    const sel = pages.filter(pg => v['pg_' + pg.id]).map(pg => ({ pageId: pg.id, pageName: pg.name, marque: v['pg_' + pg.id], igId: pg.instagram_business_account ? pg.instagram_business_account.id : '', igUser: pg.instagram_business_account ? pg.instagram_business_account.username : '' }));
    await mutate(d => { const m = d.reglages.meta = Object.assign({}, d.reglages.meta, { pages: sel }); delete m.pageId; delete m.pageName; delete m.igId; delete m.igUser; }, `a relié ${sel.length} Page${sel.length > 1 ? 's' : ''} Facebook`);
    res();
  } }));
}
// Diagnostic : ce que Facebook renvoie vraiment pour le compte connecté
/* Ajouter un post par son lien : utile pour ceux que Facebook ne transmet pas dans la liste (offres d'emploi…) */
function parseLien(u) {
  let x; try { x = new URL(String(u || '').trim()); } catch (e) { return null; }
  const h = x.hostname.toLowerCase(), q = x.searchParams;
  if (x.protocol !== 'https:') return null;
  if (/(^|\.)instagram\.com$/.test(h)) { const m = x.pathname.match(/\/(?:p|reel|tv)\/([\w-]+)/); return { canal: 'instagram', cle: m ? m[1] : '', url: 'https://www.instagram.com' + x.pathname }; }
  if (!/(^|\.)(facebook\.com|fb\.watch)$/.test(h)) return null;
  const cle = q.get('story_fbid') || q.get('fbid') || q.get('v') || (x.pathname.match(/(pfbid\w+)/) || [])[1] || (x.pathname.match(/\/(?:posts|videos|reel|photos)\/(?:[^/]+\/)*(\d{6,})/) || [])[1] || '';
  const keep = ['story_fbid', 'fbid', 'id', 'v'].filter(k => q.get(k)).map(k => k + '=' + encodeURIComponent(q.get(k))).join('&');
  return { canal: 'facebook', cle, url: `https://${h === 'fb.watch' ? h : 'www.facebook.com'}${x.pathname}${keep ? '?' + keep : ''}` };
}
const pubByLien = l => D().publications.find(p => { const v = (p.liens || {})[l.canal]; if (!v) return false; if (v === l.url) return true; const w = parseLien(v); return !!(l.cle && w && w.cle === l.cle); });
async function trouverPost(l, compte) {
  const page = (await livePages()).find(p => (l.canal === 'facebook' ? 'fb_' + p.id : 'ig_' + (p.instagram_business_account || {}).id) === compte);
  if (!page) throw { code: 'meta', num: 200 };
  if (l.canal === 'instagram') return l.cle ? (await fetchIg(page, 1100)).find(x => (parseLien(x.permalink) || {}).cle === l.cle) || null : null;
  if (/^\d+$/.test(l.cle)) for (const id of [`${page.id}_${l.cle}`, l.cle]) { try { const x = await Meta.g(`${id}?fields=${FB_F}`, page.access_token); if (x && x.created_time && String(x.id).startsWith(page.id)) return mapFb(page)(x); } catch (e) { if (e.code === 'metalogin') throw e; } }
  // Le flux complet de la Page contient parfois des posts absents de la liste habituelle
  const same = x => { const w = parseLien(x.permalink_url) || {}; return l.cle && (w.cle === l.cle || String(x.id).split('_').pop() === l.cle); };
  for (const f of ['published_posts', 'feed']) { try { const x = (await Meta.list(`${page.id}/${f}?fields=${FB_F}&since=${Math.floor((Date.now() - 400 * 864e5) / 1000)}&limit=100`, 1500, page.access_token)).find(same); if (x) return mapFb(page)(x); } catch (e) { if (e.code === 'metalogin') throw e; } }
  return null;
}
function lienManuel(l, compte, raison, vals) {
  const a = accList().find(x => x.id === compte) || {};
  openForm({ title: 'Ajouter ce post à la main', submit: 'Ajouter', fields: [
    { n: 'x', t: 'info', html: `<p class="muted" style="margin:0;font-size:13px">${esc(raison)} Recopiez l'essentiel : la publication entrera dans la colonne Publiées et dans le bilan.</p>` },
    { n: 'titre', l: 'Titre', req: 1, full: 1 }, { n: 'date', l: 'Date de parution', t: 'date', req: 1 }, { n: 'heure', l: 'Heure', t: 'time' },
    { n: 'texte', l: 'Texte du post', t: 'textarea', rows: 4, full: 1 },
    { n: 'portee', l: 'Personnes touchées', t: 'number' }, { n: 'interactions', l: 'Interactions', t: 'number' }], values: vals || { date: today() },
    onSubmit: v => {
      if (v.date > today()) { lienManuel(l, compte, raison, v); toast('La date de parution ne peut pas être dans le futur.', true); return; }
      return act(async () => {
        const id = uid();
        await mutate(d => { const p = { id, titre: v.titre, marque: a.marque || 'assdca', statut: 'pub', canaux: [l.canal], cibles: ['c:' + compte], date: v.date, heure: v.heure || '', redacteur: '', campagne: '', demande: '', textes: { [l.canal]: v.texte || '' }, medias: [], checklist: {}, comments: [], liens: { [l.canal]: l.url }, parLien: true, manuel: { portee: Math.max(0, +v.portee || 0), interactions: Math.max(0, +v.interactions || 0), migre: true }, creeLe: today(), creePar: S.user.nom }; recalcPub(p); d.publications.push(p); }, `a ajouté « ${v.titre} » à partir de son lien`);
        go('#/publication/' + id);
      }, 'Publication ajoutée');
    } });
}
function formLien(vals) {
    if (!isCom()) return;
    const l = accList(); if (!l.length) { toast('Reliez d\'abord vos Pages Facebook dans Paramètres.', true); return; }
    openForm({ title: 'Ajouter un post par son lien', submit: 'Rechercher', fields: [
      { n: 'url', l: 'Lien du post Facebook ou Instagram', t: 'url', req: 1, full: 1 },
      { n: 'compte', l: 'Page ou compte', t: 'select', o: l.map(a => [a.id, CANAUX[a.canal][0] + ' · ' + a.nom]), full: 1 },
      { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Sur Facebook, cliquez sur la date du post pour ouvrir son adresse complète, puis copiez-la. Si le post ne peut pas être récupéré, vous pourrez le saisir à la main.</p>' }], values: vals || {},
      onSubmit: v => {
        const x = parseLien(v.url), a = l.find(q => q.id === v.compte);
        if (!x) { formLien(v); toast('Collez un lien https de facebook.com ou d\'instagram.com.', true); return; }
        if (a.canal !== x.canal) { formLien(v); toast(`Ce lien vient ${x.canal === 'facebook' ? 'de Facebook' : 'd\'Instagram'} : choisissez un compte ${CANAUX[x.canal][0]}.`, true); return; }
        const deja = pubByLien(x);
        setTimeout(() => { if (deja) { go('#/publication/' + deja.id); toast('Ce post est déjà dans l\'application'); } else ajoutLien(x, v.compte); }, 50);
      } });
  }
async function ajoutLien(l, compte) {
  if (!Meta.tok()) { lienManuel(l, compte, 'Vous n\'êtes pas connecté à Facebook, le post ne peut pas être récupéré automatiquement.'); return; }
  toast('Recherche du post…');
  let po = null;
  try { po = await trouverPost(l, compte); }
  catch (e) { if (e.code === 'metalogin') { render(); toast(e.msg, true); return; } lienManuel(l, compte, e.num ? CAUSES[causeOf(e)] : 'La recherche n\'a pas abouti.'); return; }
  if (!po) { lienManuel(l, compte, 'Facebook ne transmet pas ce post à l\'application (cas de certaines offres d\'emploi et des liens de partage).'); return; }
  await act(async () => {
    if ((((D().reglages.meta || {}).ignores) || []).includes(po.id)) await mutate(d => { d.reglages.meta.ignores = d.reglages.meta.ignores.filter(x => x !== po.id); }, 'a réintégré un post supprimé');
    await importPosts(po.canal === 'facebook' ? [po] : [], po.canal === 'instagram' ? [po] : [], false, true);
    const p = D().publications.find(x => pubPosts(x, po.canal).some(y => memePost(y, po.id)));
    if (p) go('#/publication/' + p.id);
  }, 'Post récupéré avec ses statistiques');
}
async function metaDiag() {
  const out = { perms: [], pages: [], portefeuilles: [], moi: '' };
  try { out.moi = (await Meta.g('me?fields=name')).name || ''; } catch (e) { if (e.code === 'metalogin') throw e; }
  try { out.perms = ((await Meta.g('me/permissions')).data || []).map(x => [x.permission, x.status]); } catch (e) { /* rien */ }
  try { out.pages = ((await Meta.g('me/accounts?fields=id,name,tasks,instagram_business_account{username}&limit=100')).data || []).map(x => ({ nom: x.name, id: x.id, ig: x.instagram_business_account ? '@' + x.instagram_business_account.username : '', taches: x.tasks || [] })); } catch (e) { /* rien */ }
  try { ((await Meta.g('me/businesses?fields=name,owned_pages.limit(100){id,name},client_pages.limit(100){id,name}&limit=50')).data || []).forEach(b => out.portefeuilles.push({ nom: b.name, pages: [...((b.owned_pages || {}).data || []), ...((b.client_pages || {}).data || [])].map(x => ({ nom: x.name, id: x.id, direct: out.pages.some(y => y.id === x.id) })) })); } catch (e) { out.portefeuillesErr = e.msg || 'lecture impossible'; }
  return out;
}
function showDiag(d) {
  const linked = linkedPages().map(l => l.pageId);
  const pg = d.pages.map(x => `<tr><td><b>${esc(x.nom)}</b>${x.ig ? `<br><small class="muted">Instagram ${esc(x.ig)}</small>` : '<br><small class="muted">pas d\'Instagram professionnel relié</small>'}</td><td>${x.taches.includes('MANAGE') ? 'Contrôle total' : x.taches.length ? 'Accès partiel' : '—'}</td><td>${linked.includes(x.id) ? '<b style="color:#067647">Reliée</b>' : 'Non reliée'}</td></tr>`).join('');
  const pf = d.portefeuilles.map(b => `<p style="margin:8px 0 4px;font-weight:700">${esc(b.nom)}</p>${b.pages.map(x => `<div class="kv"><span>${esc(x.nom)}</span><b>${x.direct ? 'partagée avec l\'application' : '<span style="color:#B42318">non partagée avec l\'application</span>'}</b></div>`).join('') || '<p class="muted" style="margin:0">Aucune Page.</p>'}`).join('');
  const refus = d.perms.filter(x => x[1] !== 'granted').map(x => x[0]);
  openForm({ title: 'Ce que Facebook transmet', submit: 'Fermer', fields: [{ n: 'x', t: 'info', html: `<p style="margin:0 0 8px;font-size:13.5px">Compte Facebook connecté : <b>${esc(d.moi || '?')}</b></p>
    <p style="margin:0 0 6px;font-weight:700">Pages partagées avec l'application (${d.pages.length})</p>${pg ? `<div class="tblw"><table class="tbl"><thead><tr><th>Page</th><th>Votre accès</th><th>Dans l'application</th></tr></thead><tbody>${pg}</tbody></table></div>` : '<p class="muted" style="margin:0">Aucune.</p>'}
    <p style="margin:12px 0 0;font-weight:700">Portefeuilles business</p>${pf || `<p class="muted" style="margin:0">${d.portefeuillesErr ? 'Lecture impossible : ' + esc(d.portefeuillesErr) : 'Aucun portefeuille visible.'}</p>`}
    ${refus.length ? `<p style="margin:12px 0 0;color:#B42318;font-size:13px">Autorisations refusées : ${refus.map(esc).join(', ')}.</p>` : ''}
    <p class="muted" style="margin:12px 0 0;font-size:12.5px">Une Page absente de ces listes n'est pas gérée par ce compte Facebook, ou n'a pas été cochée lors de la connexion.</p>` }], onSubmit: () => {} });
}
const metaErr = e => { if (e && e.code === 'metalogin') { render(); return { msg: e.msg }; } return e; };
const metaActions = {
  metaLogin: () => Meta.login(),
  metaLater: () => { lss(AUTO_LATER, today()); render(); },
  pubLien: () => formLien(),
  metaDiag: () => { if (!Meta.tok()) { Meta.login(); return; } act(async () => { try { showDiag(await metaDiag()); } catch (e) { throw metaErr(e); } }); },
  relaisOuvrir: () => {
    if (!isAdmin() || !CFG.relaisAppId) return;
    if (!confirm('Autoriser le relais à écrire dans le dossier SharePoint « Relais », et uniquement dans ce dossier ?')) return;
    act(async () => { try { await store.relayOuvrir(); S.relOuv = true; } catch (e) { throw e.msg && !e.code ? e : { msg: `Microsoft a refusé l'autorisation (code ${e.code || '?'}${e.msg ? ' : ' + String(e.msg).slice(0, 140) : ''}).` }; } }, 'Relais autorisé : vous pouvez lancer l\'essai');
  },
  metaLogout: () => { Meta.logout(); render(); toast('Facebook déconnecté de cet appareil'); },
  metaPage: () => act(async () => { try { await choosePage(); } catch (e) { throw metaErr(e); } }, 'Pages Facebook enregistrées'),
  metaImport: () => { if (!Meta.tok()) { Meta.login(); return; } openForm({ title: 'Importer l\'historique Facebook et Instagram', submit: 'Importer', fields: [{ n: 'y', l: 'Période', t: 'select', o: [['1', '12 derniers mois'], ['2', '2 dernières années'], ['3', '3 dernières années']], full: 1 }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Les posts déjà présents dans l\'application ne seront pas dupliqués. Facebook ne fournit plus toujours le nombre de personnes touchées pour les posts de plus de deux ans : seules les interactions remontent alors.</p>' }], values: { y: '2' }, onSubmit: v => act(async () => { try { S.metaRes = (await metaImport(+v.y)).n; } catch (e) { throw metaErr(e); } }).then(() => { if (S.metaRes != null) toast(S.metaRes ? `${S.metaRes} publication${S.metaRes > 1 ? 's importées' : ' importée'}, rangées dans la marque de leur Page` : 'Rien à importer : tout est déjà dans l\'application.'); S.metaRes = null; }) }); },
  metaSync: () => { if (!Meta.tok()) { Meta.login(); return; } act(async () => { try { const n = await metaSync(); S.metaRes = n; } catch (e) { throw metaErr(e); } }, '').then(() => { if (S.metaRes != null) toast(syncMsg(S.metaRes)); S.metaRes = null; }); }
};
// État de l'autorisation du relais, demandé à SharePoint : il reste exact après un rechargement
function relaisVerif() {
  if (S.relOuv != null || S.relVerif || !isAdmin() || !CFG.relaisAppId) return;
  S.relVerif = true;
  store.relayOuvert().then(v => { S.relOuv = !!v; }).catch(() => { S.relOuv = false; }).then(() => { S.relVerif = false; if (S.route.name === 'parametres' && !editing()) render(); });
}
function relaisNote(m) {
  if (!isAdmin() || !CFG.relaisAppId || (m.relais && !S.relErr)) return '';
  relaisVerif();
  const note = (i, t, b = '') => `<div class="gbar info note" role="note" style="margin:4px 0">${ic(i, 16)}<span>${t}</span>${b}</div>`;
  if (S.relErr) return note('alert', `<b>Données du relais illisibles</b> (code ${esc(S.relErr)}) : nouvel essai dans 15 minutes.`);
  if (S.relOuv == null) return note('refresh', 'Vérification du relais…');
  return S.relOuv ? note('check', '<b>Relais autorisé.</b> Les données arrivent après son premier passage.') : note('alert', '<b>Relais à autoriser</b> : il pourra déposer les publications et les statistiques dans le dossier SharePoint « Relais », et nulle part ailleurs.', '<button class="btn sm p" data-a="relaisOuvrir">Autoriser le relais</button>');
}
function metaCard() {
  if (!Meta.on()) return '';
  const m = D().reglages.meta || {}, t = Meta.tok(), lp = linkedPages();
  return `<section class="card">${hd('Facebook et Instagram', lp.length || null)}
    <div class="kv"><span>Compte Facebook</span><b>${t ? '<span style="color:#067647">connecté sur cet appareil</span>' : 'non connecté'}</b></div>
    ${accList().map(a => `<div class="row"><span class="dot-e ${a.niv}" role="img" aria-label="${{ v: 'À jour', o: 'À surveiller', r: 'En panne' }[a.niv]}"></span>${cchip(a.canal, 22)}<span class="t"><b>${esc(a.nom)}</b><small>${esc(marque(a.marque).nom)} · ${a.ok ? 'mis à jour le ' + quand(a.ok) : 'jamais mis à jour'}</small>${a.cause ? `<small class="cause ${a.niv}">${esc(a.cause)}</small>` : ''}</span><span class="etat ${a.niv}">${{ v: 'À jour', o: 'À surveiller', r: 'Plus de 3 jours' }[a.niv]}</span></div>`).join('') || '<p class="muted" style="margin:0;font-size:13px">Aucune Page reliée.</p>'}
    ${[['Historique importé', m.importe ? 'le ' + new Date(m.importe).toLocaleDateString('fr-FR') : 'non'], ['Récupération automatique', relaisOn() ? '<span style="color:#067647">par le relais, quatre fois par jour</span>' : m.relais ? '<span style="color:#B42318">relais arrêté depuis le ' + quand(m.relais) + '</span>' : 'toutes les 6 h, tant que Facebook est connecté'], ['Dernière récupération', m.derniere ? new Date(m.derniere).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) + (m.par ? ' par ' + esc(m.par) : '') : '—']].map(([a, b]) => `<div class="kv"><span>${a}</span><b>${b}</b></div>`).join('')}
    ${relaisOn() ? '<p class="muted" style="margin:0;font-size:13px">Les publications et les statistiques arrivent toutes seules. ' + (envDroits().fb ? `Les publications approuvées partent par le relais${envDroits().ig ? '' : ' sur Facebook ; Instagram reste à publier à la main'}. La connexion à Facebook ne sert plus qu\'à importer des photos.` : 'La connexion à Facebook ne sert plus qu\'à programmer une publication ou à importer des photos.') + '</p>' : ''}
    ${relaisNote(m)}
    <div class="chips">${t ? `${isAdmin() ? `<button class="btn sm" data-a="metaPage">${lp.length ? 'Choisir les Pages' : 'Relier les Pages'}</button>` : ''}${lp.length ? `<button class="btn sm p" data-a="metaSync">${ic('refresh', 14)}Mettre à jour maintenant</button>${isCom() ? `<button class="btn sm" data-a="metaImport">${ic('download', 14)}Importer l'historique</button>` : ''}` : ''}<button class="btn sm" data-a="metaDiag">Diagnostic</button><button class="btn sm" data-a="metaLogout">Déconnecter</button>` : `<button class="btn sm p" data-a="metaLogin">Connecter Facebook</button>`}${lp.length ? `<button class="btn sm" data-a="pubLien">${ic('link', 14)}Ajouter un post par lien</button>` : ''}</div>
    <p class="muted" style="margin:0;font-size:12.5px">Si une Page manque, reconnectez-vous et cochez-la dans la fenêtre Facebook (« Modifier l'accès »). TikTok reste à saisir à la main.</p></section>`;
}

/* ---------- Photos des Pages et comptes vers la médiathèque, rangées par marque ---------- */
// Photos publiées : Facebook (photo seule ou album) et Instagram (image ou carrousel) ; les vidéos ne sont pas importées
async function photosOf(page, lien, days) {
  const since = Math.floor((Date.now() - days * 864e5) / 1000), out = [];
  const fb = await Meta.list(`${page.id}/published_posts?fields=id,message,created_time,permalink_url,attachments{media_type,media{image{src}},subattachments.limit(30){media_type,media{image{src}}}}&since=${since}&limit=50`, 3000, page.access_token);
  fb.forEach(x => {
    const imgs = [];
    ((x.attachments || {}).data || []).forEach(a => {
      const subs = ((a.subattachments || {}).data || []);
      (subs.length ? subs : [a]).forEach(s => { const src = ((s.media || {}).image || {}).src; if (src && /photo|album|image/.test(String(s.media_type || a.media_type || '').toLowerCase())) imgs.push(src); });
    });
    imgs.forEach((src, i) => out.push({ key: x.id + '#' + i, canal: 'facebook', postId: x.id, date: localDay(x.created_time), text: x.message || '', lien: x.permalink_url, src, marque: lien.marque, compte: 'fb_' + page.id }));
  });
  const ig = page.instagram_business_account;
  if (ig) {
    const media = await Meta.list(`${ig.id}/media?fields=id,caption,timestamp,permalink,media_type,media_url,children{media_type,media_url}&limit=50`, 3000, page.access_token);
    media.filter(x => new Date(x.timestamp) / 1000 > since).forEach(x => {
      const imgs = x.media_type === 'CAROUSEL_ALBUM' ? ((x.children || {}).data || []).filter(c => c.media_type === 'IMAGE').map(c => c.media_url) : x.media_type === 'IMAGE' ? [x.media_url] : [];
      imgs.filter(Boolean).forEach((src, i) => out.push({ key: x.id + '#' + i, canal: 'instagram', postId: x.id, date: localDay(x.timestamp), text: x.caption || '', lien: x.permalink, src, marque: lien.marque, compte: 'ig_' + ig.id }));
    });
  }
  return out;
}
const sha256 = async blob => [...new Uint8Array(await crypto.subtle.digest('SHA-256', await blob.arrayBuffer()))].map(b => b.toString(16).padStart(2, '0')).join('');
const photoTitle = t => { const l = String(t || '').split('\n').map(x => x.trim()).find(Boolean) || ''; return l.length > 70 ? l.slice(0, 67).replace(/\s+\S*$/, '') + '…' : l; };
async function metaPhotos(v) {
  const sel = linkedPages().filter(l => v.pages.includes(l.pageId));
  const live = await livePages(), known = new Set(D().medias.flatMap(m => [m.src].concat(m.autres || [])).filter(Boolean)), hashes = new Set(D().medias.map(m => m.hash).filter(Boolean));
  let cands = [];
  for (const l of sel) {
    const page = live.find(p => p.id === l.pageId); if (!page) continue;
    toast(`Lecture des photos de « ${l.pageName} »…`);
    cands = cands.concat(await photosOf(page, l, +v.jours));
  }
  const todo = cands.filter(c => !known.has(c.key)).sort((a, b) => b.date.localeCompare(a.date));
  if (!todo.length) return { n: 0, reste: 0, vus: cands.length };
  const lot = todo.slice(0, 120), done = [], doublons = [];
  let echec = 0;
  const flush = async () => {
    if (!done.length && !doublons.length) return;
    const batch = done.splice(0), dup = doublons.splice(0);
    await mutate(d => {
      batch.forEach(m => {
        d.medias.push(m);
        const p = d.publications.find(x => pubPosts(x, m.source).includes(String(m.postId)));
        if (p) { p.medias = p.medias || []; if (!p.medias.includes(m.id)) p.medias.push(m.id); }
      });
      // Photo déjà présente (même image sur Facebook et Instagram) : on garde la trace pour ne pas la relire
      dup.forEach(([key, id]) => { const m = d.medias.find(x => x.id === id); if (m) m.autres = [...new Set((m.autres || []).concat(key))]; });
    }, `a importé ${batch.length} photo${batch.length > 1 ? 's' : ''} depuis Facebook et Instagram`, { lenient: true });
  };
  for (let i = 0; i < lot.length; i++) {
    const c = lot[i];
    if (i % 5 === 0) toast(`Photos : ${i + 1} sur ${lot.length}${todo.length > lot.length ? ' (premier lot)' : ''}…`);
    let blob;
    try { const r = await fetch(c.src, { mode: 'cors', credentials: 'omit', referrerPolicy: 'no-referrer' }); if (!r.ok) throw new Error(r.status); blob = await r.blob(); }
    catch (e) { echec++; if (echec >= 3 && echec === i + 1) throw { msg: 'Facebook ou Instagram refuse le téléchargement des photos depuis ce navigateur. Réessayez depuis un ordinateur avec Chrome ou Edge.' }; continue; }
    if (!/^image\//.test(blob.type) || blob.size > 15e6) { echec++; continue; }
    const h = await sha256(blob), same = D().medias.find(m => m.hash === h) || done.find(m => m.hash === h);
    if (hashes.has(h) || same) { if (same) doublons.push([c.key, same.id]); continue; }
    hashes.add(h);
    const ext = blob.type === 'image/png' ? 'png' : blob.type === 'image/webp' ? 'webp' : 'jpg';
    const titre = photoTitle(c.text) || `Photo ${CANAUX[c.canal][0]} du ${fmtD(c.date)}`;
    const file = new File([blob], `${c.date} ${slug(titre).slice(0, 50) || 'photo'} ${c.postId.slice(-6)}-${c.key.split('#')[1]}.${ext}`, { type: blob.type });
    const up = await store.upload(`${mediaSub(c.marque)}/Réseaux sociaux/${c.date.slice(0, 4)}`, file);
    done.push(Object.assign({ id: uid(), titre, marque: c.marque, type: 'photo', tags: [CANAUX[c.canal][0]], droits: v.droits, date: c.date, auteur: S.user.nom, src: c.key, hash: h, source: c.canal, postId: c.postId, compte: c.compte, lienPost: c.lien }, up));
    if (done.length >= 15) await flush();
  }
  await flush();
  const n = D().medias.filter(m => m.src && lot.some(c => c.key === m.src)).length;
  return { n, reste: Math.max(0, todo.length - lot.length), vus: cands.length, echec };
}
function photosForm() {
  const lp = linkedPages();
  if (!lp.length) { toast('Reliez d\'abord vos Pages Facebook dans Paramètres.', true); return; }
  openForm({ title: 'Importer les photos de Facebook et Instagram', submit: 'Importer', fields: [
    { n: 'pages', l: 'Pages et comptes Instagram associés', t: 'multi', o: lp.map(l => [l.pageId, `${l.pageName}${l.igUser ? ' + @' + l.igUser : ''} · ${marque(l.marque).nom}`]), full: 1, req: 1 },
    { n: 'jours', l: 'Période', t: 'select', o: [['92', '3 derniers mois'], ['183', '6 derniers mois'], ['366', '12 derniers mois'], ['731', '2 dernières années'], ['1100', '3 dernières années']] },
    { n: 'droits', l: 'Droit à l\'image', t: 'select', o: [['ok', 'Déjà publiées par l\'association : vérifié'], ['averifier', 'À vérifier une par une']] },
    { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Chaque photo est rangée dans la marque de sa Page, dans SharePoint (Medias › marque › Réseaux sociaux › année) et reliée à sa publication. Les photos déjà importées et les doublons (même photo sur Facebook et Instagram) sont ignorés. Import par lots de 120 photos : relancez pour la suite. Préférez un ordinateur.</p>' }
  ], values: { pages: lp.map(l => l.pageId), jours: '366', droits: 'ok' }, onSubmit: v => act(async () => {
    try { S.photoRes = await metaPhotos(v); } catch (e) { throw metaErr(e); }
    const r = S.photoRes;
    toast(r.n ? `${r.n} photo${r.n > 1 ? 's' : ''} importée${r.n > 1 ? 's' : ''}${r.reste ? ` · ${r.reste} restante${r.reste > 1 ? 's' : ''} : relancez l'import` : ''}` : r.vus ? 'Aucune nouvelle photo : tout est déjà dans la médiathèque.' : 'Aucune photo trouvée sur la période.');
  }) });
}

/* ---------- Publication par le relais : l'approbateur valide, le relais publie, sans connexion à Facebook ----------
   L'application dépose une demande (texte, image, comptes, heure) dans « Relais / Envois ». Le relais vérifie lui-même,
   auprès de SharePoint, que la personne qui l'a déposée est bien approbateur de la marque. */
const envDroits = () => { const m = D().reglages.meta || {}; return relaisOn() && m.envois ? m.envois : {}; };
const envCompte = k => { const l = linkedPages().find(x => 'fb_' + x.pageId === k || 'ig_' + x.igId === k) || {}; return k.startsWith('ig_') ? '@' + (l.igUser || 'Instagram') : l.pageName || 'Page Facebook'; };
const envActif = p => !!p.env && !p.env.retrait && ['depot', 'attente', 'programme'].includes(p.env.etat);
const ENV = { depot: ['En attente du relais', '#B54708'], attente: ['En attente du relais', '#B54708'], encours: ['Envoi en cours', '#B54708'], programme: ['Programmée', '#6941C6'], publie: ['Publiée', '#067647'], retire: ['Retirée', '#475467'], refus: ['Refusée par le relais', '#B42318'], erreur: ['Non partie', '#B42318'], verifier: ['À vérifier sur la Page', '#B42318'] };
// Facebook publie à l'heure prévue : l'application l'annonce sans attendre la confirmation du relais
const envParue = p => !!p.env && !p.env.retrait && p.env.etat === 'programme' && p.env.quand && Date.now() > new Date(p.env.quand).getTime() + 2 * 60000;
const emailDe = id => ((person(id) || {}).email || '').toLowerCase();
const envApprob = mq => { const ap = approvers(mq); return (ap.length ? ap : D().personnes.filter(x => x.role === 'admin' || x.role === 'com').map(x => x.id)).map(emailDe).filter(Boolean); };
const envPeut = mq => DEMO || envApprob(mq).includes(S.user.email);
const envImage = p => (p.medias || []).map(id => D().medias.find(m => m.id === id)).find(m => m && m.type !== 'video' && m.type !== 'document');
// Ce que le relais enverrait pour cette publication ; null si elle n'est pas concernée
function envPlan(p, seulement) {
  const dr = envDroits(); if (!dr.fb && !dr.ig) return null;
  const notes = [], garde = k => !seulement || seulement.includes(k), img = envImage(p);
  let fb = dr.fb && (p.canaux || []).includes('facebook') ? fbTargets(p).map(l => l.pageId).filter(id => garde('fb_' + id)) : [];
  let ig = [];
  if ((p.canaux || []).includes('instagram')) {
    const cs = pubCibles(p).filter(c => c.startsWith('c:ig_')).map(c => c.slice(5)); ig = linkedPages().filter(l => l.igId && (cs.length ? cs.includes(l.igId) : l.marque === p.marque)).map(l => l.igId).filter(id => garde('ig_' + id));
    if (ig.length && !dr.ig) { notes.push('Instagram reste à publier à la main.'); ig = []; } else if (ig.length && !img) { notes.push('Instagram demande une image : à publier à la main.'); ig = []; }
  }
  if (fb.length && !((p.textes || {}).facebook || '').trim()) { notes.push('Pas de texte Facebook : rien ne sera envoyé à Facebook.'); fb = []; }
  if (!fb.length && !ig.length) return notes.length ? { rien: notes.join(' ') } : null;
  if (!p.date) return { rien: 'Pas de date de diffusion : indiquez-la avant d\'approuver.', bloque: true };
  const q = fbWhen(p), now = Date.now();
  if (q.getTime() < now - 20 * 36e5) return { rien: 'La date de diffusion est passée : changez-la avant d\'approuver.', bloque: true };
  return { fb, ig, quand: q.toISOString(), vite: q.getTime() < now + 45 * 60000, img, notes };
}
// L'image est refaite en JPEG (seul format accepté par Instagram), à une taille raisonnable
async function envJpeg(m, max = 2048, q = 0.9) {
  let b; try { b = await store.blob(m); } catch (e) { b = null; } if (!b) throw { msg: `L'image « ${m.titre || m.name} » n'a pas pu être lue : rien n'a été envoyé.` };
  const i = await createImageBitmap(b, { imageOrientation: 'from-image' }), k = Math.min(1, max / Math.max(i.width, i.height)), c = document.createElement('canvas'); c.width = Math.round(i.width * k); c.height = Math.round(i.height * k);
  const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(i, 0, 0, c.width, c.height);
  const o = await new Promise(r => c.toBlob(r, 'image/jpeg', q)); if (!o || o.size > 8e6) throw { msg: 'L\'image est trop lourde pour être envoyée.' }; return o;
}
async function envDepose(p, plan, approb) {
  const n = 'e' + uid() + Date.now().toString(36);
  const d = { v: 1, n, id: p.id, titre: p.titre, marque: p.marque, quand: plan.quand, fb: plan.fb, ig: plan.ig, texteFb: plan.fb.length ? p.textes.facebook : '', texteIg: plan.ig.length ? (p.textes.instagram || p.textes.facebook || '') : '', image: plan.img ? n + '.jpg' : '', approb };
  if (plan.img) await store.relayPut(`Envois/${n}.jpg`, await envJpeg(plan.img), 'image/jpeg');
  await store.relayPut(`Envois/${n}.json`, JSON.stringify(d), 'application/json');
  return { n, etat: 'depot', le: new Date().toISOString(), par: S.user.nom, quand: plan.quand, comptes: Object.fromEntries(plan.fb.map(x => ['fb_' + x, { etat: 'depot' }]).concat(plan.ig.map(x => ['ig_' + x, { etat: 'depot' }]))) };
}
const envRetire = p => store.relayPut(`Envois/${p.env.n}.retrait`, 'retrait', 'text/plain');
const envQuand = (p, plan) => plan.vite ? 'dès le prochain passage du relais (dans l\'heure, entre 7 h et 21 h)' : `le ${fmtD(p.date)} à ${p.heure || '10:00'}`;
const envOu = plan => plan.fb.map(x => envCompte('fb_' + x)).concat(plan.ig.map(x => envCompte('ig_' + x))).join(', ');
function envApprouve(p, plan, appro) {
  toast('Dépôt pour le relais…');
  act(async () => {
    const approb = [...new Set((p.approbations || []).concat([appro]).map(a => emailDe(a.par)).filter(Boolean))], env = await envDepose(p, plan, approb);
    try { await mutate(d => { const x = d.publications.find(y => y.id === p.id); if (!x || x.statut !== 'valid') throw { msg: 'Cette publication a changé entre-temps : rouvrez-la.' }; (x.approbations = x.approbations || []).push(appro); x.statut = 'prog'; x.validePar = S.user.nom; x.valideLe = today(); delete x.fb; x.env = env; }, `a approuvé « ${p.titre} », confiée au relais`); }
    catch (e) { try { await store.relayPut(`Envois/${env.n}.retrait`, 'retrait', 'text/plain'); } catch (e2) { /* le relais refusera un doublon */ } throw e; }
    const q = pubById(p.id); setTimeout(() => notify(authors(q), 'Approuvée : ' + q.titre, q, `${esc(S.user.nom)} a approuvé votre publication. Elle sera publiée automatiquement.`), 1500);
  }, `Approuvée : publication ${envQuand(p, plan)}`);
}
/* Suivi : le relais écrit l'état de chaque envoi, l'application le recopie dans la publication */
async function envSync() {
  if (!isCom() || editing() || !CFG.relaisAppId || !D().publications.some(p => p.env && !['publie', 'retire'].includes(p.env.etat))) return;
  const f = await store.relaySuivi(S.suiTag).catch(() => null); if (!f || !f.data) return; S.suiTag = f.etag;
  const L = f.data.envois || {}, vus = D().publications.filter(p => p.env && L[p.env.n] && (L[p.env.n].maj || L[p.env.n].le) !== p.env.maj); if (!vus.length) return;
  const net = (t, n) => String(t == null ? '' : t).slice(0, n), ok = e => ENV[e] ? e : 'verifier';
  await mutate(d => vus.forEach(({ id, env }) => {
    const p = d.publications.find(x => x.id === id), s = L[env.n]; if (!p || !p.env || p.env.n !== env.n) return;
    const e = p.env; e.etat = ok(s.etat); e.maj = s.maj || s.le; e.msg = net(s.msg, 240); Object.entries(s.comptes || {}).forEach(([k, c]) => { if (e.comptes[k]) e.comptes[k] = { etat: ok(c.etat), msg: net(c.msg, 240), id: net(c.id, 80) }; });
    if (e.etat === 'refus') Object.values(e.comptes).forEach(c => { c.etat = 'refus'; });
    const fb = Object.entries(e.comptes).filter(([k, c]) => k.startsWith('fb_') && c.id && ['programme', 'publie'].includes(c.etat)); if (fb.length && !e.retrait) p.fb = { id: fb[0][1].id, posts: fb.map(([k, c]) => ({ pageId: k.slice(3), id: c.id })), pour: e.quand, le: e.maj, par: 'le relais' };
    if (e.etat === 'publie' && !e.retrait && p.statut === 'prog') p.statut = 'pub';
  }), null, { lenient: true });
  render();
}
// Liste des approbateurs, lue par le relais : il ne l'accepte que si l'administrateur principal l'a écrite
async function envRegles() {
  if (DEMO ? !S.envTest : !bootAdmin()) return; if (!relaisOn() || !linkedPages().length) return;
  const eq = D().personnes.filter(x => x.role === 'admin' || x.role === 'com').map(x => emailDe(x.id)), mq = {};
  D().reglages.marques.forEach(m => { mq[m.id] = { emails: envApprob(m).sort(), regle: m.regle === 'tous' ? 'tous' : 'un' }; });
  const r = { v: 1, marques: mq, pages: linkedPages().map(l => l.pageId), instagram: linkedPages().map(l => l.igId).filter(Boolean), equipe: [...new Set(eq.concat(Object.values(mq).flatMap(x => x.emails)))].filter(Boolean).sort() };
  const t = JSON.stringify(r); if (S.regles === t) return;
  const a = await store.relayRegles(); if (!a || a.texte !== t || a.par !== S.user.email) await store.relayPut('regles.json', t, 'application/json'); S.regles = t;
}
const envTout = () => envRegles().catch(e => console.warn('[relais] règles', e && (e.code || e.message))).then(() => envSync()).catch(e => console.warn('[relais] suivi', e && (e.code || e.message)));
function envLignes(p) {
  if (!p.env) return ''; const e = p.env, pb = ['refus', 'erreur'].includes(e.etat) && !e.retrait;
  return `<div class="envb${pb ? ' ko' : ''}"><b>${e.retrait ? (e.etat === 'retire' ? 'Retirée avant parution' : e.etat === 'erreur' ? 'Retrait non confirmé' : 'Retrait demandé au relais') : 'Publication par le relais'}</b>${Object.entries(e.comptes || {}).map(([k, c]) => { const t = c.etat === 'programme' && envParue(p) ? ['Parue', '#067647'] : ENV[c.etat] || ENV.verifier; return `<span class="envl">${cchip(k.startsWith('ig_') ? 'instagram' : 'facebook', 16)}<span>${esc(envCompte(k))}${c.msg ? `<small>${esc(c.msg)}</small>` : ''}</span><em style="color:${t[1]}">${t[0]}</em></span>`; }).join('')}${e.msg ? `<small class="envm">${esc(e.msg)}</small>` : ''}${(x => x && !e.retrait ? `<small><b>À publier à la main :</b> ${esc(x)}.</small>` : '')((p.canaux || []).filter(k => !Object.keys(e.comptes || {}).some(c => c.startsWith(k === 'facebook' ? 'fb_' : k === 'instagram' ? 'ig_' : '#'))).map(k => CANAUX[k][0]).join(', '))}${envActif(p) && e.etat !== 'programme' ? '<small>Le relais passe environ une fois par heure, entre 7 h et 21 h.</small>' : ''}${envParue(p) ? '<small>L\'heure prévue est passée. Les premiers chiffres arriveront au prochain relevé, dans l\'heure.</small>' : envActif(p) ? '<small>Pour changer le texte, l\'image ou l\'heure, repassez-la d\'abord en rédaction.</small>' : ''}${pb && envPeut(marque(p.marque)) && envDroits().fb !== undefined && Object.values(e.comptes).some(c => ['erreur', 'refus'].includes(c.etat)) ? `<button class="btn sm p" data-a="envRenvoi" data-id="${p.id}">Renvoyer</button>` : ''}</div>`;
}
function envBar() {
  if (!isCom()) return ''; const l = D().publications.filter(p => p.env && !p.env.vu && ['refus', 'erreur'].includes(p.env.etat)); if (!l.length) return '';
  return `<div class="gbar" role="status">${ic('alert', 16)}<span><b>${l.length > 1 ? l.length + ' publications ne sont pas parties' : 'Une publication n\'est pas partie'}</b> : ${l.slice(0, 3).map(p => esc(p.titre)).join(', ')}.</span><a class="btn sm" href="#/publication/${l[0].id}">Voir</a><button class="btn sm ghost" data-a="envVu">C'est vu</button></div>`;
}
Object.assign(metaActions, {
  envVu: () => act(() => mutate(d => d.publications.forEach(p => { if (p.env && ['refus', 'erreur'].includes(p.env.etat)) p.env.vu = true; }), null, { lenient: true })),
  envRenvoi: el => {
    const p = pubById(PID(el)), ks = Object.entries(p.env.comptes).filter(([, c]) => ['erreur', 'refus'].includes(c.etat)).map(([k]) => k), plan = envPlan(p, ks);
    if (!plan || plan.rien) { toast(plan ? plan.rien : 'Le relais ne peut pas publier pour le moment.', true); return; }
    if (!confirm(`Renvoyer ${envQuand(p, plan)} sur : ${envOu(plan)} ?`)) return;
    act(async () => { const env = await envDepose(p, plan, [...new Set((p.approbations || []).map(a => emailDe(a.par)).concat([S.user.email]).filter(Boolean))]); await mutate(d => { const x = d.publications.find(y => y.id === p.id); env.comptes = Object.assign({}, x.env.comptes, env.comptes); x.env = env; }, `a renvoyé « ${p.titre} » au relais`); }, 'Confiée à nouveau au relais');
  }
});

/* Mise à jour à la demande : l'application dépose un signal, Power Automate réveille le relais */
const MAJ_ACTIF = false; // affiché une fois l'automatisme Power Automate en service
const majBouton = () => MAJ_ACTIF && relaisOn() && isCom() && envDroits().fb !== undefined ? `<button class="btn" data-a="majStats"${S.majA ? ' disabled' : ''}>${ic('refresh', 15)}${S.majA ? 'Mise à jour demandée…' : 'Mettre à jour'}</button>` : '';
async function majStats() {
  if (S.majA) return; const avant = (D().reglages.meta || {}).relais || '';
  if (Date.now() - new Date(avant || 0) < 3 * 60000) { toast('Les chiffres datent de moins de trois minutes.'); return; }
  S.majA = Date.now(); render();
  try { await store.relayPut(`Envois/maj-${Date.now().toString(36)}.maj`, 'maj', 'text/plain'); toast('Mise à jour demandée : les chiffres arrivent dans quelques minutes'); }
  catch (e) { S.majA = 0; render(); toast('La demande n\'est pas partie. Réessayez dans un instant.', true); return; }
  const fin = ok => { S.majA = 0; if (!editing()) render(); toast(ok ? 'Chiffres à jour' : 'Le relevé prend plus de temps que prévu : il arrivera tout seul.'); };
  const voir = async n => { await relayQuiet(); if (((D().reglages.meta || {}).relais || '') > avant) { await envSync().catch(() => {}); fin(true); } else if (n >= 20) fin(false); else setTimeout(() => voir(n + 1), 30000); };
  setTimeout(() => voir(0), 45000);
}

/* ---------- Aide à la rédaction : quelques questions, trois textes composés avec les mots saisis, et une demande prête à coller dans une IA ---------- */
const AIDE_T = {
  evt: ['Un événement', ['✨ Une belle date à noter !', '📣 À noter dans votre agenda', '📣 Bloquez la date !'], 'venir'],
  bout: ['Du nouveau en boutique', ['💛 Du nouveau dans nos boutiques !', '🛍️ Nouveautés en boutique', '🛍️ Ça vient d\'arriver !'], 'venir'],
  hor: ['Horaires ou fermeture', ['ℹ️ Un petit changement à noter', 'ℹ️ Information pratique', '⏰ Attention, changement !'], ''],
  ben: ['Recherche de bénévoles', ['💙 Et si vous nous rejoigniez ?', '🤝 Nous recherchons des bénévoles', '🙌 Envie de vous rendre utile ?'], 'rejoindre', ['💙 Et si tu nous rejoignais ?', '🤝 Nous recherchons des bénévoles', '🙌 Envie de te rendre utile ?']],
  mis: ['Retour sur une mission', ['🚑 Retour en images', '🚑 Nos secouristes sur le terrain', '🚑 Sur le terrain, à vos côtés !'], ''],
  merci: ['Un remerciement', ['🙏 Un immense merci !', '🙏 Merci à toutes et à tous', '👏 Bravo et merci !'], ''],
  cons: ['Un conseil, un bon réflexe', ['💡 Un petit réflexe qui change tout', '💡 Le bon réflexe', '💡 Le réflexe à avoir !'], 'partager'],
  autre: ['Autre chose', ['', '', ''], '']
};
const AIDE_TON = [['0', 'Chaleureux'], ['1', 'Sobre'], ['2', 'Dynamique']];
const AIDE_PUB = [['', 'Tout le monde'], ['clients', 'Clients des boutiques'], ['benevoles', 'Bénévoles'], ['jeunes', 'Jeunes et parents'], ['partenaires', 'Partenaires']];
const AIDE_SALUT = { '': 'Bonjour à toutes et à tous,', clients: 'À toutes nos clientes et tous nos clients,', benevoles: 'À toutes et tous nos bénévoles,', jeunes: 'Aux jeunes et à leurs parents,', partenaires: 'À nos partenaires,' };
const AIDE_ACT = [['', 'Rien de particulier'], ['venir', 'Venir'], ['ecrire', 'Nous écrire'], ['rejoindre', 'Nous rejoindre'], ['site', 'Aller sur le site'], ['partager', 'Partager']];
const aideSite = p => ((D().reglages.comptes || []).find(c => c.canal === 'site' && c.marque === p.marque) || {}).nom || 'assdca.fr';
const aideLieux = p => String((marque(p.marque).modele || {}).infos || '').split('\n').map(x => x.replace(/\s*·\s*/g, ', ').trim()).filter(x => /\d/.test(x) && !/horaires/i.test(x)).slice(0, 4);
const aideNet = t => { const s = String(t || '').replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim(); return s ? s[0].toUpperCase() + s.slice(1) : ''; };
const aidePhrase = t => { const s = aideNet(t); return s && !/[.!?…:)»]$|\p{Extended_Pictographic}\uFE0F?$/u.test(s) ? s + '.' : s; };
function aideDef(p) { const t = ((marque(p.marque).ton || '') + '').toLowerCase(); return { type: 'evt', quoi: '', plus: '', quand: '', ou: '', pub: '', ton: /sobre|factuel/.test(t) ? '1' : /motivant|dynami/.test(t) ? '2' : '0', tu: '', act: 'venir', recu: '' }; }
function aideAppel(a, p) {
  const tu = a.tu === '1', n = +a.ton, site = aideSite(p);
  return { venir: tu ? ['On t\'attend !', 'Nous t\'attendons.', 'Viens nous voir !'][n] : ['On vous attend avec plaisir !', 'Nous vous attendons.', 'Venez nous voir !'][n],
    ecrire: tu ? '📩 Une question ? Écris-nous en message privé.' : '📩 Une question ? Écrivez-nous en message privé.',
    rejoindre: tu ? '📩 Rejoins-nous : écris-nous en message privé.' : '📩 Rejoignez-nous : écrivez-nous en message privé.',
    site: `👉 Toutes les informations sur ${site}`, partager: tu ? '🔁 Partage autour de toi, merci !' : '🔁 Partagez autour de vous, merci !' }[a.act] || '';
}
// Trois versions composées avec les mots de la personne : rien n'est inventé
function aideTextes(a, p) {
  const quoi = aidePhrase(a.quoi); if (!quoi) return [];
  const T = AIDE_T[a.type] || AIDE_T.autre, acc = ((a.tu === '1' && T[3]) || T[1])[+a.ton] || '', plus = aidePhrase(a.plus), quand = aideNet(a.quand), ou = aideNet(a.ou), appel = aideAppel(a, p), mq = marque(p.marque);
  const tags = String((mq.modele || {}).hashtags || '').match(/#[\p{L}\p{N}_]+/gu) || [], j = l => l.filter(Boolean).join('\n\n');
  const infos = [quand && '📅 ' + quand, ou && '📍 ' + ou].filter(Boolean).join('\n');
  const prem = (quoi.match(/^[\s\S]*?[.!?…](?=\s|$)/) || [quoi])[0];
  const sign = p.marque === 'assdca' ? 'ASSDCA · Secourir, Aider, Protéger' : 'L\'équipe ' + (/^Les /.test(mq.nom) ? 'des ' + mq.nom.slice(4) : mq.nom);
  return [
    ['Court', 'Va à l\'essentiel', j([acc, prem, infos, appel, tags.slice(0, 2).join(' ')])],
    ['Complet', 'Le bon équilibre pour Facebook', j([acc, quoi, plus, infos, appel, tags.slice(0, 4).join(' ')])],
    ['Détaillé', 'Avec salutation et signature', j([acc, a.tu === '1' ? '' : AIDE_SALUT[a.pub] || AIDE_SALUT[''], quoi, plus, infos && 'En pratique :\n' + infos, appel, a.ton === '0' ? 'Merci pour votre soutien, et à très bientôt !'.replace('votre', a.tu === '1' ? 'ton' : 'votre') : '', sign, tags.slice(0, 5).join(' ')])]
  ].filter((x, i, l) => l.findIndex(y => y[2] === x[2]) === i);
}
function aideDemande(a, p, tab) {
  const mq = marque(p.marque), L = (o, v) => (o.find(x => x[0] === v) || [])[1], lim = CANAUX[tab][3];
  return ['Tu aides le service communication de l\'ASSDCA (Association de Sauvetage et de Secourisme Dieppe Côte d\'Albâtre, association loi 1901). Écris en français une publication pour ' + CANAUX[tab][0] + '.', '',
    'Marque : ' + mq.nom, mq.ton && 'Ton habituel de la marque : ' + mq.ton, 'Sujet : ' + AIDE_T[a.type][0], 'Ce que je veux dire : ' + aideNet(a.quoi), a.plus && 'Détail à mettre en valeur : ' + aideNet(a.plus), a.quand && 'Quand : ' + aideNet(a.quand), a.ou && 'Où : ' + aideNet(a.ou),
    'Public : ' + L(AIDE_PUB, a.pub), 'Ton souhaité : ' + L(AIDE_TON, a.ton).toLowerCase() + ', en ' + (a.tu === '1' ? 'tutoyant' : 'vouvoyant') + ' le lecteur', a.act && 'Ce que le lecteur doit faire : ' + L(AIDE_ACT, a.act).toLowerCase() + (a.act === 'site' ? ' (' + aideSite(p) + ')' : ''), (mq.modele || {}).hashtags && 'Mots-clés habituels : ' + mq.modele.hashtags, '',
    'Consignes :', '- Propose 3 versions différentes : une courte, une équilibrée, une plus détaillée.', '- Structure : une accroche d\'une ligne, 3 à 5 lignes de texte, un appel à l\'action, 3 à 5 mots-clés à la fin.', lim && lim < 5000 && `- ${lim} caractères au maximum.`, '- N\'invente aucune date, aucun chiffre, aucun horaire, aucun prix ni aucun nom. S\'il manque une information importante, pose la question au lieu de la deviner.', '- Phrases simples, quelques émojis au plus, pas de jargon.'].filter(x => x || x === '').join('\n');
}
function aideListe(a, p) {
  const l = aideTextes(a, p);
  return l.length ? l.map(([n, d, t], i) => `<article class="aprop"><header><b>${n}</b><small>${d} · ${t.length} caractères</small></header><p>${esc(t).replace(/\n/g, '<br>')}</p><button type="button" class="btn sm p" data-au="${i}">${ic('check', 14)}Utiliser ce texte</button></article>`).join('') : `<div class="avide">${ic('edit', 26)}<b>Vos textes apparaîtront ici</b><span>Écrivez ce que vous voulez dire, même en quelques mots.</span></div>`;
}
function aideOuvre(p) {
  const tab = curTab(p); if (!tab) { toast('Choisissez d\'abord où publier.', true); return; }
  const a = (S.aide = S.aide || {})[p.id] = S.aide[p.id] || aideDef(p), root = document.getElementById('modal-root'), mq = marque(p.marque), lieux = aideLieux(p);
  const ch = (k, l, t) => `<fieldset class="aq"><legend>${t}</legend><div class="chips">${l.map(([v, n]) => `<button type="button" class="fchip${a[k] === v ? ' on' : ''}" data-ak="${k}" data-v="${esc(v)}" aria-pressed="${a[k] === v}">${esc(n)}</button>`).join('')}</div></fieldset>`;
  root.innerHTML = `<div class="ovl" data-close="1"><div class="dlg aide" role="dialog" aria-modal="true" aria-label="Aide à la rédaction">
    <div class="ahd"><div><h2>Aide à la rédaction</h2><p>${mchip(p.marque, 1)} ${cchip(tab, 18)} ${CANAUX[tab][0]}</p></div><button type="button" class="axx" data-ax aria-label="Fermer">✕</button></div>
    <div class="agr"><form class="afo" autocomplete="off">
      ${ch('type', Object.entries(AIDE_T).map(([k, v]) => [k, v[0]]), 'De quoi voulez-vous parler ?')}
      <label class="fl">Que voulez-vous dire ?<textarea data-ai="quoi" rows="4" maxlength="2000" placeholder="Ex. : nous organisons une braderie de vêtements d'hiver, tout à petit prix">${esc(a.quoi)}</textarea></label>
      <label class="fl">Un détail qui donne envie ? <span class="muted">facultatif</span><input data-ai="plus" maxlength="600" value="${esc(a.plus)}" placeholder="Ex. : les bénéfices financent nos missions de secours"></label>
      <div class="a2"><label class="fl">Quand ?<input data-ai="quand" maxlength="160" value="${esc(a.quand)}" placeholder="Ex. : samedi 16 janvier, de 10 h à 17 h"></label><label class="fl">Où ?<input data-ai="ou" maxlength="200" value="${esc(a.ou)}" placeholder="Ex. : 8 rue Léon Rogé, Dieppe"></label></div>
      ${lieux.length ? `<div class="chips alx">${lieux.map(x => `<button type="button" class="btn sm" data-al="${esc(x)}">${esc(x.split(',')[0])}</button>`).join('')}</div>` : ''}
      ${ch('act', AIDE_ACT, 'Que doivent faire les lecteurs ?')}${ch('pub', AIDE_PUB, 'À qui parlez-vous ?')}
      <div class="a2">${ch('ton', AIDE_TON, 'Sur quel ton ?')}${ch('tu', [['', 'Vous'], ['1', 'Tu']], 'Vous ou tu ?')}</div>
      <button type="button" class="btn p avoir" data-av>Voir les textes proposés</button>
    </form>
    <div class="ares"><h3>Textes proposés</h3><p class="muted anote">Composés avec vos mots : rien n'est inventé. Vous pourrez tout modifier ensuite.</p><div data-alist>${aideListe(a, p)}</div>
      <section class="aia"><h3>${ic('spark', 18)}Aller plus loin avec une IA</h3><p>Pour un texte plus travaillé, copiez votre demande et collez-la dans l'assistant que vous utilisez, par exemple Claude.</p>
      <div class="chips"><button type="button" class="btn" data-ac>${ic('copy', 15)}Copier ma demande</button><a class="btn" href="https://claude.ai/new" target="_blank" rel="noopener">${ic('link', 15)}Ouvrir Claude</a></div>
      <label class="fl">Collez ici le texte que vous avez choisi<textarea data-ai="recu" rows="4" maxlength="8000">${esc(a.recu)}</textarea></label><button type="button" class="btn p" data-ar>Utiliser ce texte</button>
      <p class="awarn">${ic('alert', 15)}<span>N'écrivez jamais le nom d'une victime, d'un bénéficiaire ou d'un mineur. Vérifiez toujours les dates, les prix et les horaires.</span></p></section></div></div></div></div>`;
  const dlg = root.querySelector('.dlg'), liste = dlg.querySelector('[data-alist]'), maj = () => { liste.innerHTML = aideListe(a, p); };
  const pose = t => { const q = pubById(p.id), av = ((q.textes || {})[tab] || '').trim(); if (!t.trim()) { toast('Collez d\'abord un texte.', true); return; } if (av && av !== t.trim() && !confirm('Remplacer le texte actuel de ' + CANAUX[tab][0] + ' ?')) return; root.innerHTML = ''; editPub(p.id, x => { x.textes = x.textes || {}; x.textes[tab] = t.trim(); }, `a rédigé « ${p.titre} » avec l'aide à la rédaction`, 'Texte repris : relisez-le et modifiez-le librement'); };
  root.querySelector('.ovl').addEventListener('mousedown', e => { if (e.target.dataset.close) root.innerHTML = ''; });
  dlg.querySelector('form').onsubmit = e => e.preventDefault();
  dlg.addEventListener('input', e => { const k = e.target.dataset.ai; if (!k) return; a[k] = e.target.value; if (k !== 'recu') maj(); });
  dlg.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
    if (d.ak) { a[d.ak] = d.v; const marqueOn = k => dlg.querySelectorAll(`[data-ak="${k}"]`).forEach(x => { const on = x.dataset.v === a[k]; x.classList.toggle('on', on); x.setAttribute('aria-pressed', on); }); if (d.ak === 'type') { a.act = AIDE_T[d.v][2]; marqueOn('act'); } marqueOn(d.ak); maj(); }
    else if (d.al) { a.ou = d.al; dlg.querySelector('[data-ai=ou]').value = d.al; maj(); }
    else if (d.au) pose(aideTextes(a, p)[+d.au][2]);
    else if ('ax' in d) root.innerHTML = '';
    else if ('av' in d) { if (!a.quoi.trim()) { toast('Écrivez d\'abord ce que vous voulez dire.', true); dlg.querySelector('[data-ai=quoi]').focus(); return; } dlg.querySelector('.ares').scrollIntoView({ behavior: 'smooth' }); }
    else if ('ac' in d) { if (!a.quoi.trim()) { toast('Écrivez d\'abord ce que vous voulez dire.', true); return; } copy(aideDemande(a, p, tab), 'Demande copiée : collez-la dans votre assistant'); }
    else if ('ar' in d) pose(a.recu);
  });
}
/* ---------- Aperçu envoyé par e-mail, depuis la messagerie de la personne connectée ---------- */
const mailOk = m => /^[^\s@<>"',;]+@[^\s@<>"',;]+\.[a-z]{2,}$/i.test(m), dansAsso = m => /@assdca\.fr$/i.test(m);
function apercuHtml(p, mot, photo, lien) {
  const mq = marque(p.marque), blocs = []; (p.canaux || []).forEach(k => { const t = ((p.textes || {})[k] || '').trim(), b = blocs.find(x => x.t === t); b ? b.c.push(k) : blocs.push({ t, c: [k] }); });
  const ou = pubCibles(p).map(cibleLabel).join(', '), quand = p.date ? fmtLong(p.date) + (p.heure ? ' à ' + p.heure : '') : 'date à définir', vid = (p.medias || []).map(id => D().medias.find(m => m.id === id)).some(m => m && m.type === 'video');
  const etat = p.statut === 'pub' ? ['Publiée', '#067647', '#E3F4EA'] : p.statut === 'prog' ? ['Approuvée, pas encore publiée', '#6941C6', '#F0EBFC'] : ['Aperçu, pas encore publié', '#93370D', '#FEF3DC'];
  return `<div style="background:#F1F4F4;padding:20px 10px;font-family:'Open Sans',Arial,sans-serif;color:#26324A"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;margin:0 auto">
  <tr><td style="background:#1C1C68;color:#fff;padding:18px 22px;border-radius:12px 12px 0 0;font-family:Montserrat,Arial,sans-serif;font-size:18px;font-weight:bold">Aperçu de publication<div style="font:13px Arial,sans-serif;color:#D5D7EE;padding-top:3px">ASSDCA · service communication</div></td></tr>
  ${mot ? `<tr><td style="background:#fff;padding:18px 22px 0;font-size:15px;line-height:1.55">${esc(mot).replace(/\n/g, '<br>')}<div style="padding-top:10px;color:#475467">${esc(S.user.nom)}</div></td></tr>` : ''}
  <tr><td style="background:#fff;padding:18px 22px"><span style="display:inline-block;background:${etat[2]};color:${etat[1]};font-size:12px;font-weight:bold;padding:4px 10px;border-radius:12px">${etat[0]}</span>
  <div style="font-family:Montserrat,Arial,sans-serif;font-size:20px;font-weight:bold;color:#1C1C68;padding:10px 0 4px">${esc(p.titre)}</div><div style="font-size:13px;color:#475467;line-height:1.5">${esc(mq.nom)} · ${esc(quand)}${ou ? '<br>' + esc(ou) : ''}</div></td></tr>
  ${blocs.map((b, i) => `<tr><td style="background:#fff;padding:0 22px 18px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #DDE1E6;border-radius:10px"><tr><td style="padding:14px 16px 4px;font-size:13px;color:#475467"><b style="color:#26324A">${esc(compteName(p, b.c[0]) || mq.nom)}</b><br>${b.c.map(k => CANAUX[k][0]).join(', ')}</td></tr><tr><td style="padding:8px 16px 14px;font-size:15px;line-height:1.5">${esc(b.t || 'Texte à venir.').replace(/\n/g, '<br>')}</td></tr>${photo && !i ? '<tr><td><img src="cid:photo" alt="Photo de la publication" width="554" style="display:block;width:100%;height:auto;border-radius:0 0 9px 9px"></td></tr>' : ''}</table></td></tr>`).join('')}
  ${vid ? '<tr><td style="background:#fff;padding:0 22px 18px;font-size:13px;color:#475467">Une vidéo accompagne cette publication ; elle n\'est pas jointe à ce message.</td></tr>' : ''}${lien ? `<tr><td style="background:#fff;padding:0 22px 20px"><a href="${esc(lien)}" style="display:inline-block;background:#1C1C68;color:#fff;text-decoration:none;font-weight:bold;font-size:14px;padding:11px 18px;border-radius:8px">Ouvrir dans Communication</a></td></tr>` : ''}
  <tr><td style="background:#fff;border-radius:0 0 12px 12px;border-top:1px solid #EAECF0;padding:12px 22px;font-size:12px;color:#667085">${p.statut === 'pub' ? '' : 'Document de travail : merci de ne pas le diffuser. '}ASSDCA · Secourir, Aider, Protéger</td></tr></table></div>`;
}
function apercuOuvre(p) {
  const root = document.getElementById('modal-root'), choisis = new Set(), gens = D().personnes.filter(x => x.email && x.email.toLowerCase() !== S.user.email).sort((a, b) => a.nom.localeCompare(b.nom, 'fr')), img = envImage(p);
  // Photo préparée dès l'ouverture : l'envoi part ensuite sans attendre
  let echec = false; const photo = img ? envJpeg(img, 1200, 0.85).then(b => new Promise((ok, ko) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(',')[1]); r.onerror = ko; r.readAsDataURL(b); })).catch(() => { echec = true; return ''; }) : Promise.resolve('');
  root.innerHTML = `<div class="ovl" data-close="1"><div class="dlg apm" role="dialog" aria-modal="true" aria-label="Envoyer l'aperçu par e-mail"><div class="ahd"><div><h2>Envoyer l'aperçu par e-mail</h2><p>« ${esc(p.titre)} »</p></div><button type="button" class="axx" data-ax aria-label="Fermer">✕</button></div>
    ${gens.length ? `<fieldset class="aq"><legend>À qui ?</legend><div class="chips">${gens.map(x => `<button type="button" class="fchip" data-m="${esc(x.email)}" aria-pressed="false">${esc(x.nom)}</button>`).join('')}</div></fieldset>` : ''}
    <label class="fl">${gens.length ? 'Une autre adresse ?' : 'Adresse e-mail'} <span class="muted">séparez plusieurs adresses par une virgule</span><input type="text" inputmode="email" autocapitalize="none" autocomplete="off" data-autre placeholder="prenom.nom@exemple.fr"></label>
    <label class="fl">Votre message<textarea data-mot rows="3" maxlength="1500">Bonjour,\n\nVoici l'aperçu de notre prochaine publication. Dites-moi ce que vous en pensez.</textarea></label>
    <p class="muted" style="margin:0;font-size:13px">L'e-mail contient le texte${img ? ', la photo' : ''}, la date et les Pages. Il part de votre messagerie Microsoft et reste dans vos éléments envoyés.</p>
    <div class="acts"><div><button type="button" class="btn" data-ax>Annuler</button><button type="button" class="btn p" data-go>${ic('send', 15)}Envoyer</button></div></div></div></div>`;
  const dlg = root.querySelector('.dlg'), mot = dlg.querySelector('[data-mot]'); if (p.statut === 'pub') mot.value = 'Bonjour,\n\nVoici notre dernière publication.';
  root.querySelector('.ovl').addEventListener('mousedown', e => { if (e.target.dataset.close) root.innerHTML = ''; });
  dlg.addEventListener('click', async e => {
    const b = e.target.closest('button'); if (!b) return;
    if ('ax' in b.dataset) { root.innerHTML = ''; return; }
    if (b.dataset.m) { const m = b.dataset.m, on = !choisis.has(m); on ? choisis.add(m) : choisis.delete(m); b.classList.toggle('on', on); b.setAttribute('aria-pressed', on); return; }
    if (!('go' in b.dataset) || b.disabled) return;
    const plus = dlg.querySelector('[data-autre]').value.split(/[,;\s]+/).filter(Boolean), faux = plus.find(m => !mailOk(m)); if (faux) { toast(`L'adresse « ${faux} » n'est pas complète.`, true); return; }
    const to = [...new Set([...choisis, ...plus].map(m => m.toLowerCase()))]; if (!to.length) { toast('Choisissez au moins une personne.', true); return; } if (to.length > 15) { toast('15 destinataires au maximum.', true); return; }
    const hors = to.filter(m => !dansAsso(m)); if (hors.length && p.statut !== 'pub' && !confirm(`${hors.join(', ')} : adresse extérieure à l'association. Lui envoyer cet aperçu pas encore publié ?`)) return;
    b.disabled = true; b.textContent = 'Envoi…';
    try {
      if (store.mailToken) await store.mailToken();
      const ph = await photo; if (echec && !confirm('La photo n\'a pas pu être lue. Envoyer l\'aperçu sans la photo ?')) { b.disabled = false; b.textContent = 'Envoyer'; return; }
      const q = pubById(p.id) || p, connus = to.every(m => D().personnes.some(x => (x.email || '').toLowerCase() === m));
      await store.sendMail(to, 'Aperçu : ' + q.titre, apercuHtml(q, mot.value.trim(), !!ph, connus ? appUrl() + '#/publication/' + q.id : ''), ph ? [{ '@odata.type': '#microsoft.graph.fileAttachment', name: 'photo.jpg', contentType: 'image/jpeg', contentBytes: ph, contentId: 'photo', isInline: true }] : []);
      root.innerHTML = ''; toast(`Aperçu envoyé à ${to.length > 1 ? to.length + ' personnes' : (D().personnes.find(x => (x.email || '').toLowerCase() === to[0]) || {}).nom || to[0]}`);
      mutate(() => {}, `a envoyé l'aperçu de « ${q.titre} » à ${to.map(m => (D().personnes.find(x => (x.email || '').toLowerCase() === m) || {}).nom || (dansAsso(m) ? m : 'une adresse extérieure')).join(', ')}`, { lenient: true }).catch(() => {});
    } catch (e2) { b.disabled = false; b.textContent = 'Envoyer'; toast(e2 && e2.code === 'mailconsent' ? 'Autorisez l\'envoi d\'e-mails dans la fenêtre Microsoft, puis recommencez.' : 'L\'e-mail n\'est pas parti. Vérifiez votre connexion et recommencez.', true); }
  });
}

/* ---------- Boost d'une publication : demande, accord obligatoire, lancement sur Facebook, suivi du budget ----------
   Aucun paiement ni aucune carte dans l'application : le règlement se fait chez Meta. */
const eurc = v => (Math.round(v * 100) / 100).toLocaleString('fr-FR', { minimumFractionDigits: Math.round(v * 100) % 100 ? 2 : 0, maximumFractionDigits: 2 }) + ' €';
const BOOST_ACTIF = true;
const BOOST_LANCER = false; // ouvert quand le compte publicitaire de l'association sera prêt
const BOOST = { max: 30, mois: 100 };
const boostR = () => Object.assign({}, BOOST, D().reglages.boost || {});
const BSTAT = { demande: ['Accord demandé', '#B54708', '#FEF0E1'], accord: ['Accordé, à lancer', '#1D4ED8', '#E6EEFC'], lance: ['En cours', '#6941C6', '#F0EBFC'], fini: ['Terminé', '#067647', '#E3F4EA'], refus: ['Refusé', '#B42318', '#FDECEA'] };
const BBUT = [['voir', 'Être vu par plus de monde', 'eye'], ['reagir', 'Avoir plus de réactions', 'chart'], ['message', 'Recevoir des messages', 'mail']];
const boostTous = () => D().publications.flatMap(p => (p.boosts || []).map(b => ({ p, b })));
const boostPris = b => ['demande', 'accord', 'lance', 'fini'].includes(b.etat);
const boostCout = b => b.etat === 'fini' && b.reel != null && b.reel !== '' ? +b.reel : +b.montant;
const boostMois = (mk, sauf) => boostTous().filter(x => boostPris(x.b) && x.b.id !== sauf && monthKey(x.b.debut) === mk).reduce((a, x) => a + boostCout(x.b), 0);
const boostPresident = () => (D().personnes.find(x => (CFG.admins || []).map(m => m.toLowerCase()).includes((x.email || '').toLowerCase())) || {}).id;
const boostHors = b => +b.montant > boostR().max || boostMois(monthKey(b.debut), b.id) + +b.montant > boostR().mois;
// Accord du responsable désigné, et celui du président en plus au-delà des limites
const boostVeut = b => [...new Set([person(boostR().accord) ? boostR().accord : 'adesigner', boostHors(b) ? boostPresident() : ''].filter(Boolean))];
const boostAttend = b => boostVeut(b).filter(id => !(b.accords || []).some(a => a.par === id));
const boostMoi = b => b.etat === 'demande' && !!me() && boostAttend(b).includes(me().id);
const boostPages = p => { const l = (p.fb && p.fb.posts || []).map(x => [x.pageId, String(x.id).includes('_') ? x.id : x.pageId + '_' + x.id]); const u = (p.postIds || {}).facebook; if (u && !l.some(x => x[1] === u)) l.push([String(u).split('_')[0], u]); return l.map(([pg, id]) => ({ pg, id, nom: (linkedPages().find(x => x.pageId === pg) || {}).pageName || 'Page Facebook' })); };
const boostLien = b => 'https://www.facebook.com/' + encodeURIComponent(b.post || '');
const boostPeut = p => isCom() && p.statut === 'pub' && boostPages(p).length > 0;
const boostSensible = p => /pr[ée]carit|solidarit|pauvret|exclusion|r[ée]fugi|migrant|[ée]galit|handicap|politique|[ée]lection|climat|[ée]colog/i.test(Object.values(p.textes || {}).join(' ') + ' ' + p.titre);
const jauge = (v, max, c = '#1C1C68') => `<span class="bjg"><i style="width:${Math.min(100, Math.round(v * 100 / Math.max(1, max)))}%;background:${v > max ? '#B42318' : c}"></i></span>`;
function boostSuivi(mk, plus = 0, sauf) {
  const r = boostR(), v = boostMois(mk, sauf), bd = budgetYear(mk.slice(0, 4)), reste = bd.prev - bd.eng - bd.real;
  return `<div class="bsuiv"><div><span>Boosts de ${MOIS_L[+mk.slice(5) - 1]}</span><b>${eurc(v + plus)} <small>sur ${eur(r.mois)}</small></b>${jauge(v + plus, r.mois)}</div><div><span>Budget communication ${mk.slice(0, 4)} restant</span><b>${bd.prev ? eurc(reste - plus) : 'à saisir'}</b>${bd.prev ? jauge(bd.eng + bd.real + plus, bd.prev, '#0E9384') : ''}</div></div>`;
}
const boostDetail = b => `<div class="bdet"><div><b>${eurc(boostCout(b))}</b><span>${b.etat === 'fini' ? 'payés' : 'au total'}</span></div><div><b>${b.jours} jour${b.jours > 1 ? 's' : ''}</b><span>${fmtDs(b.debut)} au ${fmtDs(addDays(b.debut, b.jours - 1))}</span></div><div><b>${esc(b.lieu)}</b><span>et ${b.km} km autour</span></div><div><b>${esc((BBUT.find(x => x[0] === b.but) || [])[1] || '')}</b><span>${esc(b.nomPage)}</span></div></div>`;
/* Fiche de la publication */
function boostCarte(p) {
  if (!BOOST_ACTIF) return '';
  const l = p.boosts || []; if (!l.length && !boostPeut(p)) return '';
  const actif = l.some(b => ['demande', 'accord', 'lance'].includes(b.etat));
  return `<section class="card bcar">${hd('Boost Facebook')}${l.slice().reverse().map(b => `<div class="bitem">${boostDetail(b)}<div class="chips">${pill(BSTAT[b.etat])}${b.etat === 'demande' ? `<span class="muted" style="font-size:13px">En attente de ${esc(boostAttend(b).map(i => pname(i) || 'la personne à désigner dans les paramètres').join(' et '))}</span>` : ''}${(b.accords || []).length && b.etat !== 'demande' ? `<span class="muted" style="font-size:13px">Accord : ${esc(b.accords.map(a => pname(a.par)).join(', '))}</span>` : ''}</div>
    ${b.motif ? `<p class="bmot"><b>Motif :</b> ${esc(b.motif)}</p>` : ''}${boostMoi(b) ? `<div class="chips"><button class="btn p" data-a="boostVoir" data-id="${p.id}" data-b="${b.id}">${ic('check', 15)}Examiner la demande</button></div>` : ''}
    ${b.etat === 'accord' && isCom() && !BOOST_LANCER ? '<p class="muted" style="margin:0;font-size:13.5px">Accordé. Le lancement sera ouvert dès que le compte publicitaire de l\'association sera prêt. N\'utilisez pas votre carte personnelle.</p>' : ''}${b.etat === 'accord' && isCom() && BOOST_LANCER ? `<div class="chips"><button class="btn p" data-a="boostLancer" data-id="${p.id}" data-b="${b.id}">${ic('send', 15)}Lancer sur Facebook</button></div>` : ''}${b.etat === 'lance' && isCom() ? `<div class="chips"><button class="btn" data-a="boostFin" data-id="${p.id}" data-b="${b.id}">${ic('chart', 15)}Saisir le résultat</button></div>` : ''}
    ${b.etat === 'fini' ? `<div class="bres"><div><b>${nf(b.vues || 0)}</b><span>personnes en plus</span></div><div><b>${nf(b.reac || 0)}</b><span>réactions en plus</span></div><div><b>${b.vues ? eurc(boostCout(b) * 100 / b.vues) : '—'}</b><span>pour 100 personnes</span></div></div>` : ''}</div>`).join('')}
    ${!actif && boostPeut(p) ? `<p class="muted" style="margin:0;font-size:13.5px">Montrez cette publication à plus de monde autour de vous, contre quelques euros.</p><button class="btn p" data-a="boostDem" data-id="${p.id}">${ic('spark', 16)}Demander un boost</button>` : ''}</section>`;
}
/* Accueil du responsable */
function boostAccueil() {
  if (!BOOST_ACTIF) return '';
  const l = boostTous().filter(x => boostMoi(x.b)); if (!l.length) return '';
  return `<section class="card bacc">${hd('Boosts à accorder', l.length, '#B54708')}${l.map(({ p, b }) => `<div class="row"><span class="beu">${eur(b.montant)}</span><span class="t"><b>${esc(p.titre)}</b><small>${esc(b.nomPage)} · ${b.jours} jours · demandé par ${esc(b.parNom)}</small></span><button class="btn p sm" data-a="boostVoir" data-id="${p.id}" data-b="${b.id}">Examiner</button></div>`).join('')}</section>`;
}
/* Budget : suivi du mois et conseil */
function boostBudget(y) {
  if (!BOOST_ACTIF) return '';
  const mk = y === today().slice(0, 4) ? today().slice(0, 7) : y + '-12', l = boostTous().filter(x => (x.b.debut || '').startsWith(y)).sort((a, b) => b.b.debut.localeCompare(a.b.debut));
  const c = D().publications.filter(p => boostPeut(p) && !(p.boosts || []).length && p.date >= addDays(today(), -21) && +p.portee >= 50 && !boostSensible(p)).map(p => [p, (+p.interactions || 0) * 100 / +p.portee]).sort((a, b) => b[1] - a[1]).slice(0, 3);
  if (!l.length && !c.length) return '';
  return `<section class="card">${hd('Boosts Facebook', l.length || null)}${boostSuivi(mk)}${l.map(({ p, b }) => `<a class="row rowlink" data-a="openPub" data-id="${p.id}"><span class="beu">${eurc(boostCout(b))}</span><span class="t"><b>${esc(p.titre)}</b><small>${esc(b.nomPage)} · à partir du ${fmtDs(b.debut)}${b.vues ? ' · ' + nf(b.vues) + ' personnes en plus' : ''}</small></span>${pill(BSTAT[b.etat])}</a>`).join('')}
  ${c.length ? `<div class="bcons"><b>${ic('spark', 17)}Les plus prometteuses à booster</b><small>Elles font déjà réagir toutes seules : votre argent sera mieux utilisé.</small>${c.map(([p, t]) => `<div class="row"><span class="t"><b>${esc(p.titre)}</b><small>${nf(p.portee)} personnes · ${t.toFixed(1).replace('.', ',')} % ont réagi</small></span><button class="btn sm" data-a="boostDem" data-id="${p.id}">Booster</button></div>`).join('')}</div>` : ''}</section>`;
}
const boostBoite = (titre, sous, corps) => { const root = document.getElementById('modal-root'); root.innerHTML = `<div class="ovl" data-close="1"><div class="dlg bdl" role="dialog" aria-modal="true" aria-label="${esc(titre)}"><div class="ahd"><div><h2>${esc(titre)}</h2><p>${esc(sous)}</p></div><button type="button" class="axx" data-ax aria-label="Fermer">✕</button></div>${corps}</div></div>`; root.querySelector('.ovl').addEventListener('mousedown', e => { if (e.target.dataset.close) root.innerHTML = ''; }); root.querySelectorAll('[data-ax]').forEach(b => { b.onclick = () => { root.innerHTML = ''; }; }); return root.querySelector('.dlg'); };
const boostMaj = (pid, bid, fn, action, ok) => act(() => mutate(d => { const p = d.publications.find(x => x.id === pid), b = p && (p.boosts || []).find(x => x.id === bid); if (!b) throw { msg: 'Cette demande n\'existe plus.' }; fn(b, p, d); }, action), ok);
function boostDem(p) {
  const pgs = boostPages(p), a = { page: 0, montant: 15, jours: 5, km: 20, but: 'voir', lieu: 'Dieppe', debut: today() }, r = boostR();
  const ch = (k, l) => `<div class="chips">${l.map(([v, n]) => `<button type="button" class="fchip${String(a[k]) === String(v) ? ' on' : ''}" data-bk="${k}" data-v="${v}">${esc(n)}</button>`).join('')}</div>`;
  const dlg = boostBoite('Demander un boost', '« ' + p.titre + ' »', `
    ${pgs.length > 1 ? `<fieldset class="aq"><legend>Quelle Page ?</legend>${ch('page', pgs.map((x, i) => [i, x.nom]))}</fieldset>` : ''}
    <fieldset class="aq"><legend>Combien au total ?</legend>${ch('montant', [[10, '10 €'], [15, '15 €'], [20, '20 €'], [30, '30 €'], ['', 'Autre']])}<label class="fl bautre" hidden>Montant en euros<input type="number" min="5" max="500" step="1" inputmode="numeric" data-bm></label></fieldset>
    <fieldset class="aq"><legend>Pendant combien de temps ?</legend>${ch('jours', [[3, '3 jours'], [5, '5 jours'], [7, '7 jours'], [10, '10 jours']])}</fieldset>
    <fieldset class="aq"><legend>Autour de Dieppe, jusqu'où ?</legend>${ch('km', [[10, '10 km'], [20, '20 km'], [40, '40 km']])}</fieldset>
    <fieldset class="aq"><legend>Dans quel but ?</legend>${ch('but', BBUT.map(x => [x[0], x[1]]))}</fieldset>
    <div data-bres></div>${boostSensible(p) ? `<div class="notice">${ic('alert', 18)}<span>Ce message touche peut-être à un sujet social. Dans l'Union européenne, Meta refuse souvent ce type de publicité.</span></div>` : ''}
    <div class="acts"><div><button type="button" class="btn" data-ax>Annuler</button><button type="button" class="btn p" data-go>${ic('send', 15)}Envoyer la demande</button></div></div>`);
  const maj = () => { const m = +a.montant || 0, hors = m > r.max || boostMois(monthKey(a.debut)) + m > r.mois, q = [pname(r.accord), hors ? pname(boostPresident()) : ''].filter(Boolean); dlg.querySelector('[data-bres]').innerHTML = `<div class="brecap"><p><b>${eur(m)}</b> sur ${a.jours} jours, soit environ ${eurc(m / a.jours)} par jour.</p>${boostSuivi(monthKey(a.debut), m)}<p class="bqui">${ic('check', 15)}<span>${q.length ? `Accord obligatoire : <b>${esc([...new Set(q)].join(' et '))}</b>${hors ? ', car la demande dépasse les limites fixées' : ''}.` : 'La personne qui donne l\'accord reste à désigner dans Paramètres, Budget.'}</span></p></div>`; dlg.querySelector('[data-go]').disabled = !m || !q.length; };
  maj();
  dlg.addEventListener('input', e => { if ('bm' in e.target.dataset) { a.montant = Math.max(0, Math.min(500, Math.round(+e.target.value || 0))); maj(); } });
  dlg.addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; const k = b.dataset.bk;
    if (k) { a[k] = ['but'].includes(k) ? b.dataset.v : +b.dataset.v; dlg.querySelectorAll(`[data-bk="${k}"]`).forEach(x => x.classList.toggle('on', x === b)); if (k === 'montant') { const au = dlg.querySelector('.bautre'); au.hidden = b.dataset.v !== ''; if (!au.hidden) { a.montant = +au.querySelector('input').value || 0; au.querySelector('input').focus(); } } maj(); return; }
    if (!('go' in b.dataset)) return; if (!person(boostR().accord)) { toast('La personne qui donne l\'accord n\'est pas encore désignée : voyez avec un administrateur.', true); return; } const pg = pgs[a.page];
    const bo = { id: uid(), page: pg.pg, post: pg.id, nomPage: pg.nom, montant: +a.montant, jours: a.jours, km: a.km, lieu: a.lieu, but: a.but, debut: a.debut, etat: 'demande', par: (me() || {}).id || '', parNom: S.user.nom, le: new Date().toISOString(), accords: [] };
    document.getElementById('modal-root').innerHTML = '';
    act(() => mutate(d => { const x = d.publications.find(y => y.id === p.id); (x.boosts = x.boosts || []).push(bo); }, `a demandé un boost de ${bo.montant} € pour « ${p.titre} »`), 'Demande envoyée').then(() => setTimeout(() => notify(boostVeut(bo), `Boost à accorder : ${bo.montant} €`, pubById(p.id), `${esc(S.user.nom)} demande un boost de <b>${eur(bo.montant)}</b> sur ${bo.jours} jours pour cette publication.`), 1200)); });
}
function boostVoir(p, b) {
  const hors = boostHors(b), dlg = boostBoite('Accorder ce boost ?', `Demandé par ${b.parNom} le ${fmtD(b.le.slice(0, 10))}`, `
    <div class="bpub"><b>${esc(p.titre)}</b><p>${esc(((p.textes || {}).facebook || '').slice(0, 220))}${((p.textes || {}).facebook || '').length > 220 ? '…' : ''}</p><small>${nf(p.portee || 0)} personnes · ${nf(p.interactions || 0)} interactions jusqu'ici</small></div>
    ${boostDetail(b)}${boostSuivi(monthKey(b.debut), +b.montant, b.id)}
    ${hors ? `<div class="notice">${ic('alert', 18)}<span>Cette demande dépasse les limites fixées : elle demande aussi l'accord de ${esc(pname(boostPresident()))}.</span></div>` : `<div class="notice okn">${ic('check', 18)}<span>Dans les limites fixées : ${eur(boostR().max)} par boost et ${eur(boostR().mois)} par mois.</span></div>`}
    <label class="fl bref" hidden>Pourquoi refuser ?<textarea rows="3" data-bmo maxlength="500"></textarea></label>
    <div class="acts"><div><button type="button" class="btn d" data-non>Refuser</button><button type="button" class="btn p" data-oui>${ic('check', 15)}Accorder ${eur(b.montant)}</button></div></div>`);
  dlg.querySelector('[data-oui]').onclick = () => { document.getElementById('modal-root').innerHTML = ''; boostMaj(p.id, b.id, x => { if (!boostMoi(x)) throw { msg: 'Cette demande n\'attend plus votre accord.' }; (x.accords = x.accords || []).push({ par: me().id, le: new Date().toISOString() }); if (!boostAttend(x).length) x.etat = 'accord'; }, `a accordé le boost de ${b.montant} € pour « ${p.titre} »`, 'Boost accordé').then(() => setTimeout(() => notify([b.par], 'Boost accordé : ' + p.titre, pubById(p.id), `${esc(S.user.nom)} a accordé le boost de <b>${eur(b.montant)}</b>.`), 1200)); };
  dlg.querySelector('[data-non]').onclick = () => { const z = dlg.querySelector('.bref'), t = z.querySelector('textarea'); if (z.hidden) { z.hidden = false; t.focus(); dlg.querySelector('[data-non]').textContent = 'Confirmer le refus'; return; } if (!t.value.trim()) { toast('Indiquez le motif du refus.', true); return; } document.getElementById('modal-root').innerHTML = ''; boostMaj(p.id, b.id, x => { if (!boostMoi(x)) throw { msg: 'Cette demande n\'attend plus votre accord.' }; x.etat = 'refus'; x.motif = t.value.trim(); }, `a refusé le boost de « ${p.titre} »`, 'Boost refusé').then(() => setTimeout(() => notify([b.par], 'Boost refusé : ' + p.titre, pubById(p.id), `${esc(S.user.nom)} n'a pas accordé ce boost.`, '<b>Motif :</b> ' + esc(t.value.trim())), 1200)); };
}
function boostLancer(p, b) {
  if (!BOOST_LANCER) return;
  const L = [['Objectif', { voir: 'Plus de vues ou d\'interactions', reagir: 'Plus d\'interactions', message: 'Plus de messages' }[b.but]], ['Zone', `${b.lieu} + ${b.km} km`], ['Durée', `${b.jours} jours`], ['Budget total', eur(b.montant)]];
  const dlg = boostBoite('Lancer le boost sur Facebook', b.nomPage, `<ol class="bet"><li><b>Ouvrez la publication</b><span>Le paiement se fait sur Facebook, avec le compte publicitaire de l'association.</span><a class="btn p" href="${esc(boostLien(b))}" target="_blank" rel="noopener">${ic('link', 15)}Ouvrir sur Facebook</a></li><li><b>Touchez « Booster la publication » et recopiez</b><div class="bcop">${L.map(([k, v]) => `<div class="kv"><span>${k}</span><b>${esc(v)}</b></div>`).join('')}</div></li><li><b>Revenez ici une fois le boost lancé</b><span>La dépense de ${eur(b.montant)} sera ajoutée au budget, au poste « Publicité en ligne ».</span></li></ol><div class="acts"><div><button type="button" class="btn" data-ax>Plus tard</button><button type="button" class="btn p" data-ok>${ic('check', 15)}C'est lancé</button></div></div>`);
  dlg.querySelector('[data-ok]').onclick = () => { document.getElementById('modal-root').innerHTML = ''; boostMaj(p.id, b.id, (x, pu, d) => { if (x.etat !== 'accord') throw { msg: 'Ce boost n\'est plus à lancer.' }; x.etat = 'lance'; x.debut = today(); x.dep = uid(); d.depenses.push({ id: x.dep, libelle: 'Boost Facebook : ' + pu.titre, date: today(), montant: +x.montant, fournisseur: 'Meta', statut: 'commande', poste: d.reglages.postes.some(z => z.id === 'pub') ? 'pub' : d.reglages.postes[0].id, marque: pu.marque, campagne: pu.campagne || '', par: S.user.nom }); }, `a lancé le boost de ${b.montant} € pour « ${p.titre} »`, 'Boost lancé, dépense ajoutée au budget'); };
}
function boostFin(p, b) {
  openForm({ title: 'Résultat du boost', submit: 'Enregistrer', fields: [{ n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13.5px">Ces chiffres se trouvent sur Facebook, dans « Voir les résultats » sous la publication.</p>' }, { n: 'reel', l: 'Montant réellement payé (€)', t: 'number', step: '0.01', req: 1 }, { n: 'vues', l: 'Personnes touchées en plus', t: 'number' }, { n: 'reac', l: 'Réactions en plus', t: 'number' }], values: { reel: b.montant },
    onSubmit: v => boostMaj(p.id, b.id, (x, pu, d) => { x.etat = 'fini'; x.reel = +v.reel || 0; x.vues = +v.vues || 0; x.reac = +v.reac || 0; const z = d.depenses.find(y => y.id === x.dep); if (z) { z.montant = x.reel; z.statut = 'paye'; } }, `a saisi le résultat du boost de « ${p.titre} »`, 'Résultat enregistré, budget mis à jour') });
}
const boostDe = el => { const p = pubById(el.dataset.id); return [p, (p.boosts || []).find(b => b.id === el.dataset.b)]; };
function boostReglages() {
  const r = boostR();
  openForm({ title: 'Règles des boosts', fields: [{ n: 'accord', l: 'Qui donne l\'accord ?', t: 'select', o: [['', 'À désigner'], ...D().personnes.filter(x => x.role !== 'demandeur').map(x => [x.id, x.nom])], full: 1 }, { n: 'max', l: 'Maximum par boost (€)', t: 'number', req: 1 }, { n: 'mois', l: 'Maximum par mois (€)', t: 'number', req: 1 }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13.5px">Au-delà de ces montants, l\'accord du président est demandé en plus.</p>' }], values: r, onSubmit: v => act(() => mutate(d => { d.reglages.boost = { accord: v.accord, max: +v.max || 0, mois: +v.mois || 0 }; }, 'a modifié les règles des boosts'), 'Règles enregistrées') });
}
const boostParam = adm => { if (!BOOST_ACTIF) return ''; const r = boostR(); return `<section class="card">${hd('Boosts Facebook', null, null, adm ? `<button class="btn sm" data-a="boostReglages">${ic('edit', 14)}</button>` : '')}<div class="kv"><span>Accord obligatoire</span><b>${esc(pname(r.accord) || 'à désigner')}</b></div><div class="kv"><span>Maximum par boost</span><b>${eur(r.max)}</b></div><div class="kv"><span>Maximum par mois</span><b>${eur(r.mois)}</b></div><p class="muted" style="margin:0;font-size:12.5px">Au-delà, l'accord du président est demandé en plus. Aucune carte bancaire n'est enregistrée ici.</p></section>`; };

/* ---------- Relevé TikTok : les chiffres du mois saisis sur un seul écran ----------
   TikTok ne donne pas accès aux chiffres à un outil interne : le service communication les recopie une fois par mois.
   Ils rejoignent les statistiques de la publication, comme ceux de Facebook et d'Instagram. */
const TKF = [['vues', 'Vues', 'eye'], ['jaime', 'J\'aime', 'check'], ['commentaires', 'Commentaires', 'mail'], ['partages', 'Partages', 'send']];
const tkComptes = () => (D().reglages.comptes || []).filter(c => c.canal === 'tiktok');
const tkMoisAv = (k, n) => { const d = new Date(+k.slice(0, 4), +k.slice(5, 7) - 1 + n, 1); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}`; };
const tkNom = k => MOIS_L[+k.slice(5) - 1] + ' ' + k.slice(0, 4);
const tkDe = m => (/^[aeiouéèêh]|^ao/i.test(m) ? 'd\'' : 'de ') + m;
const tkVideos = k => D().publications.filter(p => p.statut === 'pub' && (p.canaux || []).includes('tiktok') && monthKey(p.date) === k).sort((a, b) => (b.date + (b.heure || '')).localeCompare(a.date + (a.heure || '')));
const tkSt = p => (p.stats || {}).tiktok || {};
// Un mois est à relever une fois terminé, tant que personne ne l'a fait après sa fin
const tkFait = k => { const r = (D().reglages.relevesTk || {})[k]; return !!r && r.le >= tkMoisAv(k, 1) + '-01'; };
const tkDu = () => { const k = tkMoisAv(today().slice(0, 7), -1); return isCom() && tkComptes().length && !tkFait(k) ? k : ''; };
const tkS = () => { if (!S.tk) S.tk = { k: tkDu() || (tkVideos(today().slice(0, 7)).length ? today().slice(0, 7) : tkMoisAv(today().slice(0, 7), -1)), v: {}, ab: {} }; return S.tk; };
const tkVal = (p, f) => { const b = tkS().v[p.id]; if (b && b[f] != null) return b[f]; const s = tkSt(p); return s[f] != null ? s[f] : ''; };
const tkInter = o => (+o.jaime || 0) + (+o.commentaires || 0) + (+o.partages || 0);
const tkAb = (id, av) => { const l = ((D().reglages.meta || {}).abonnes || []).filter(a => a.id === id && (!av || a.date < av)); return l.length ? l[l.length - 1] : null; };
const tkModif = () => Object.values(tkS().v).some(x => Object.keys(x).length) || Object.values(tkS().ab).some(x => x !== '');
const tkLien = u => { try { const h = new URL(u); return h.protocol === 'https:' && /(^|\.)tiktok\.com$/i.test(h.hostname); } catch (e) { return false; } };
function tkTotaux(ps) {
  const val = f => sum(ps, p => +tkVal(p, f) || 0), vues = val('vues'), inter = val('jaime') + val('commentaires') + val('partages');
  return `${kpi(ps.length, `vidéo${ps.length > 1 ? 's' : ''} parue${ps.length > 1 ? 's' : ''}`, '', '#101828', '#475467', ['#2E5BBA', 'send'])}${kpi(nf(vues), 'vues', '', '#101828', '#475467', ['#0E9384', 'eye'])}${kpi(nf(inter), 'interactions', vues ? pct1(inter * 100 / vues) + ' des vues' : '', '#101828', '#475467', ['#7A5AF8', 'chart'])}`;
}
function tkEtat(p) {
  const n = TKF.filter(([f]) => tkVal(p, f) !== '').length, b = tkS().v[p.id];
  if (b && Object.keys(b).length) return pill(['À enregistrer', '#B54708', '#FEF0E1']);
  return n ? pill(['Relevé le ' + fmtDs(tkSt(p).maj || today()), '#067647', '#E3F4EA']) : pill(['À relever', '#475467', '#F2F4F7']);
}
function vTiktok() {
  const cs = tkComptes(), s = tkS(), k = s.k, ps = tkVideos(k), moi = today().slice(0, 7), du = tkDu(), fil = '<a href="#/stats">Statistiques</a> › <b>Relevé TikTok</b>';
  if (!cs.length) return shell(`<div class="pagehd"><div><h1>Relevé TikTok</h1><p>Les chiffres du mois, sur un seul écran</p></div></div>
    <section class="card tkvide">${cchip('tiktok', 46)}<h2>Indiquez d'abord votre compte TikTok</h2><p>Il apparaîtra ensuite dans « Où publier », dans les statistiques et dans le bilan.</p><button class="btn p" data-a="tkCompte">${ic('plus', 16)}Ajouter le compte</button></section>`, fil);
  const fait = (D().reglages.relevesTk || {})[k];
  return shell(`
  <div class="pagehd"><div><h1>Relevé TikTok</h1><p>${esc(cs.map(c => c.nom).join(', '))} · les chiffres du mois, sur un seul écran</p></div><div class="chips"><button class="btn" data-a="tkAjout">${ic('plus', 16)}Ajouter une vidéo</button></div></div>
  <div class="tkmois"><button class="btn" data-a="tkMois" data-v="-1" aria-label="Mois précédent">‹</button><div><b>${esc(tkNom(k))}</b><small>${fait ? `Relevé le ${fmtDs(fait.le)} par ${esc(fait.par)}` : k === moi ? 'Mois en cours' : 'Relevé à faire'}</small></div><button class="btn" data-a="tkMois" data-v="1" aria-label="Mois suivant" ${k >= moi ? 'disabled' : ''}>›</button></div>
  ${du && du !== k ? `<div class="notice">${ic('alert', 18)}<span>Le relevé ${esc(tkDe(tkNom(du)))} n'est pas fait.</span><button class="btn sm" data-a="tkMois" data-k="${du}">L'ouvrir</button></div>` : ''}
  <div class="kpis tkk" id="tktot">${tkTotaux(ps)}</div>
  <details class="tkaide"><summary>${ic('eye', 16)}Où trouver ces chiffres ?</summary><p>Ouvrez TikTok et allez sur votre profil : le nombre de vues est écrit sur chaque vidéo, et le nombre d'abonnés en haut. Touchez une vidéo : les j'aime, les commentaires et les partages sont à droite. Pour 1,2 K, écrivez 1200.</p></details>
  ${ps.map(p => `<section class="card tkv" data-p="${p.id}"><div class="tkh"><div><b data-a="openPub" data-id="${p.id}">${esc(p.titre)}</b><div class="tkm"><span>${fmtD(p.date)}</span>${mchip(p.marque, 1)}<span data-tke="${p.id}">${tkEtat(p)}</span></div></div>${(p.liens || {}).tiktok && tkLien(p.liens.tiktok) ? `<a class="btn sm" href="${esc(GUARD.safeHref(p.liens.tiktok))}" target="_blank" rel="noopener">${ic('link', 14)}Voir la vidéo</a>` : ''}</div>
    <div class="tkg">${TKF.map(([f, l]) => `<label>${l}<input type="number" min="0" step="1" inputmode="numeric" placeholder="—" data-tk="${f}" data-id="${p.id}" value="${esc(String(tkVal(p, f)))}"></label>`).join('')}</div></section>`).join('') || `<section class="card tkvide">${ic('image', 30)}<h2>Aucune vidéo TikTok en ${esc(tkNom(k))}</h2><p>Une vidéo publiée directement depuis TikTok n'arrive pas toute seule ici : ajoutez-la en quelques secondes.</p><button class="btn p" data-a="tkAjout">${ic('plus', 16)}Ajouter une vidéo</button></section>`}
  ${cs.map(c => { const a = tkAb(c.id), v = s.ab[c.id]; return `<section class="card tkab"><div><b>Abonnés aujourd'hui</b><small>${esc(c.nom)}${a ? ` · ${nf(a.n)} le ${fmtDs(a.date)}` : ' · premier relevé'}</small></div><input type="number" min="0" step="1" inputmode="numeric" placeholder="—" aria-label="Abonnés de ${esc(c.nom)}" data-tkab="${c.id}" value="${esc(String(v != null ? v : ''))}"></section>`; }).join('')}
  <p class="muted tkn">TikTok compte des vues, pas des personnes : une personne qui regarde deux fois compte deux fois. Dans les statistiques, ces vues s'ajoutent aux « personnes touchées ».</p>
  <div class="tkbar"><span id="tkinf">${tkInfo()}</span><button class="btn p" data-a="tkSave">${ic('check', 16)}Enregistrer le relevé</button></div>`, fil);
}
const tkInfo = () => { const r = tkVideos(tkS().k).filter(p => tkVal(p, 'vues') === '').length; return r ? `${r} vidéo${r > 1 ? 's' : ''} encore sans chiffre` : tkModif() ? 'Tout est rempli' : 'Relevé à jour'; };
function tkSaisie(el) {
  const s = tkS(), v = el.value.trim() === '' ? '' : String(Math.max(0, Math.round(+el.value || 0)));
  if (el.dataset.tkab) s.ab[el.dataset.tkab] = v;
  else { const b = s.v[el.dataset.id] = s.v[el.dataset.id] || {}, p = pubById(el.dataset.id); b[el.dataset.tk] = v; if (p) { const o = tkSt(p)[el.dataset.tk]; if (String(o != null ? o : '') === v) delete b[el.dataset.tk]; const e = document.querySelector(`[data-tke="${CSS.escape(p.id)}"]`); if (e) e.innerHTML = tkEtat(p); } }
  const t = document.getElementById('tktot'), i = document.getElementById('tkinf'); if (t) t.innerHTML = tkTotaux(tkVideos(s.k)); if (i) i.textContent = tkInfo();
}
function tkSave() {
  const s = tkS(), k = s.k, ps = tkVideos(k), vides = ps.filter(p => tkVal(p, 'vues') === ''), cs = tkComptes();
  const faire = () => act(async () => {
    const v = JSON.parse(JSON.stringify(s.v)), ab = Object.assign({}, s.ab), ids = ps.map(p => p.id);
    await mutate(d => {
      ids.forEach(id => {
        const p = d.publications.find(x => x.id === id), b = v[id]; if (!p || !b || !Object.keys(b).length) return;
        const o = Object.assign({}, (p.stats || {}).tiktok); TKF.forEach(([f]) => { if (b[f] == null) return; if (b[f] === '') delete o[f]; else o[f] = +b[f]; });
        p.stats = p.stats || {};
        if (!TKF.some(([f]) => o[f] != null)) delete p.stats.tiktok;
        else { const c = (p.cibles || []).map(x => x.slice(2)).find(x => cs.some(y => y.id === x)) || cs[0].id; p.stats.tiktok = Object.assign(o, { format: 'video', portee: +o.vues || 0, interactions: tkInter(o), compte: c, maj: today(), saisi: true }); }
        // L'ancienne saisie globale ne concernait que TikTok : elle est remplacée, pas ajoutée
        if (p.manuel && (p.canaux || []).every(x => x === 'tiktok' || (['facebook', 'instagram'].includes(x) && p.stats[x]))) delete p.manuel;
        recalcPub(p);
      });
      const sn = Object.entries(ab).filter(([, n]) => n !== '').map(([id, n]) => ({ id, date: today(), n: +n })); if (sn.length) { d.reglages.meta = d.reglages.meta || {}; mergeFollowers(d, sn); }
      (d.reglages.relevesTk = d.reglages.relevesTk || {})[k] = { le: today(), par: S.user.nom };
    }, `a fait le relevé TikTok ${tkDe(tkNom(k))}`);
    S.tk = { k, v: {}, ab: {} };
  }, 'Relevé enregistré : les statistiques et le bilan sont à jour');
  if (vides.length) choix({ title: 'Enregistrer le relevé', html: `<p><b>${vides.length} vidéo${vides.length > 1 ? 's n\'ont' : ' n\'a'} pas de nombre de vues.</b><br>${esc(vides.slice(0, 4).map(p => p.titre).join(', '))}</p>`, opts: [{ l: 'Enregistrer quand même', d: 'Vous pourrez compléter plus tard.', p: 1, f: faire }] });
  else faire();
}
function tkAjout(deja) {
  const s = tkS(), cs = tkComptes(), moi = s.k === today().slice(0, 7), refait = (v, m) => { tkAjout(v); toast(m, true); };
  openForm({ title: 'Ajouter une vidéo TikTok', submit: 'Ajouter', fields: [{ n: 'titre', l: 'Titre', req: 1, full: 1, ph: 'ex. Une journée avec nos secouristes' }, { n: 'date', l: 'Date de parution', t: 'date', req: 1 }, { n: 'marque', l: 'Activité', t: 'select', o: D().reglages.marques.map(m => [m.id, m.nom]) }, ...(cs.length > 1 ? [{ n: 'cpt', l: 'Compte', t: 'select', o: cs.map(c => [c.id, c.nom]) }] : []), { n: 'lien', l: 'Lien de la vidéo (facultatif)', t: 'url', full: 1, ph: 'https://www.tiktok.com/…' }],
    values: deja || { date: moi ? today() : s.k + '-01', marque: 'assdca', cpt: cs[0].id }, onSubmit: v => {
      const lien = (v.lien || '').trim(); if (lien && !tkLien(lien)) { refait(v, 'Ce lien n\'est pas un lien TikTok.'); return; }
      if (v.date > today()) { refait(v, 'La date de parution est dans le futur.'); return; }
      const net = u => String(u || '').split('?')[0].replace(/\/$/, ''); if (lien && D().publications.some(p => net((p.liens || {}).tiktok) === net(lien))) { toast('Cette vidéo est déjà dans l\'application.', true); return; }
      const id = uid(); s.k = v.date.slice(0, 7);
      act(() => mutate(d => { d.publications.push({ id, titre: v.titre, marque: v.marque, statut: 'pub', canaux: ['tiktok'], cibles: ['c:' + (v.cpt || cs[0].id)], date: v.date, heure: '', redacteur: '', campagne: '', demande: '', textes: { tiktok: '' }, medias: [], checklist: {}, comments: [], approbations: [], liens: lien ? { tiktok: lien } : {}, creePar: S.user.nom }); }, `a ajouté la vidéo TikTok « ${v.titre} »`), 'Vidéo ajoutée');
    } });
}
function tkCompte() {
  openForm({ title: 'Compte TikTok', submit: 'Ajouter', fields: [{ n: 'nom', l: 'Nom du compte', req: 1, full: 1, ph: '@nom.du.compte' }, { n: 'marque', l: 'Activité principale', t: 'select', o: D().reglages.marques.map(m => [m.id, m.nom]), full: 1 }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Si le compte sert à toutes les activités, choisissez ASSDCA : l\'activité se précise ensuite sur chaque vidéo.</p>' }], values: { nom: '@assdca.dieppe', marque: 'assdca' }, onSubmit: v => {
    const nom = '@' + v.nom.trim().replace(/^@+/, '').slice(0, 40); if (!/^@[\w.]{2,}$/.test(nom)) { toast('Ce nom de compte n\'est pas valable.', true); return; }
    act(() => mutate(d => { const l = d.reglages.comptes = d.reglages.comptes || []; if (!l.some(c => c.canal === 'tiktok' && c.nom.toLowerCase() === nom.toLowerCase())) l.push({ id: 'tiktok_' + uid(), canal: 'tiktok', nom, marque: v.marque }); }, `a ajouté le compte TikTok ${nom}`), 'Compte ajouté');
  } });
}
/* Accueil : rappel une fois le mois terminé */
function tkRappel() {
  const k = tkDu(); if (!k) return '';
  const n = tkVideos(k).length;
  return `<section class="card tkrap">${cchip('tiktok', 38)}<div><b>Relevé TikTok ${esc(tkDe(tkNom(k)))}</b><small>${n ? `${n} vidéo${n > 1 ? 's' : ''} à relever, quelques minutes suffisent` : 'Ajoutez les vidéos parues, puis leurs chiffres'}</small></div><a class="btn p" href="#/tiktok">Faire le relevé</a></section>`;
}
const tkActions = { tkSave, tkAjout: () => tkAjout(), tkCompte, tkMois: el => { const s = tkS(), k = el.dataset.k || tkMoisAv(s.k, +el.dataset.v); const va = () => { S.tk = { k, v: {}, ab: {} }; render(); }; if (tkModif() && !confirm('Des chiffres ne sont pas enregistrés. Changer de mois quand même ?')) return; va(); } };


/* ---------- Formulaires ---------- */
// Modèle de la marque : texte d'accroche, informations pratiques, hashtags
const modeleTexte = mq => { const m = (marque(mq) || {}).modele || {}; return [m.texte, m.infos, m.hashtags].filter(x => (x || '').trim()).join('\n\n'); };
const canalOpts = () => Object.entries(CANAUX).map(([k, v]) => [k, v[0]]);
/* Comptes de publication : Pages et comptes Instagram reliés, sites et autres comptes saisis */
function allComptes() {
  const out = [];
  linkedPages().forEach(l => { out.push({ id: 'fb_' + l.pageId, canal: 'facebook', nom: l.pageName, marque: l.marque, meta: 1 }); if (l.igId) out.push({ id: 'ig_' + l.igId, canal: 'instagram', nom: '@' + l.igUser, marque: l.marque, meta: 1 }); });
  return out.concat((D().reglages.comptes || []).filter(c => !(c.canal === 'facebook' && out.some(o => o.canal === 'facebook' && o.nom === c.nom))));
}
const compteById = id => allComptes().find(c => c.id === id);
const cibleOpts = () => Object.keys(CANAUX).flatMap(k => { const cs = allComptes().filter(c => c.canal === k); return cs.length ? cs.map(c => ['c:' + c.id, `${CANAUX[k][0]} · ${c.nom}`]) : [['k:' + k, CANAUX[k][0]]]; });
const cibleCanal = c => c.startsWith('k:') ? c.slice(2) : ((compteById(c.slice(2)) || {}).canal || '');
const cibleLabel = c => { if (c.startsWith('k:')) return (CANAUX[c.slice(2)] || [''])[0]; const x = compteById(c.slice(2)); return x ? `${CANAUX[x.canal][0]} · ${x.nom}` : ''; };
// Cibles d'une publication (les anciennes publications n'ont que des canaux : on choisit le compte de leur marque)
const pubCibles = p => { if ((p.cibles || []).length) return p.cibles.filter(c => cibleCanal(c)); return (p.canaux || []).map(k => { const cs = allComptes().filter(c => c.canal === k); const c = cs.find(x => x.marque === p.marque) || (cs.length === 1 ? cs[0] : null); return c ? 'c:' + c.id : 'k:' + k; }); };
// Par défaut, seule la Page Facebook de la marque est cochée ; sans Page pour la marque, rien n'est coché (jamais la Page d'une autre marque)
const defCibles = mq => { const cs = allComptes().filter(x => x.canal === 'facebook'); if (!cs.length) return ['k:facebook']; const c = cs.find(x => x.marque === mq); return c ? ['c:' + c.id] : []; };
const canauxOf = cibles => [...new Set(cibles.map(cibleCanal).filter(Boolean))];
const compteName = (p, k) => { const c = pubCibles(p).find(x => cibleCanal(x) === k && x.startsWith('c:')); const x = c && compteById(c.slice(2)); return x ? x.nom : ''; };
const mediaSub = mq => 'Medias/' + slug(marque(mq).nom || 'Divers');

function pubForm(preset = {}) {
  openForm({ title: 'Nouvelle publication', submit: 'Créer', fields: [
    { n: 'titre', l: 'Titre (interne)', req: 1, full: 1, ph: 'ex. Arrivage de manteaux à L\'Écosse Solidaire' },
    { n: 'marque', l: 'Marque', t: 'select', o: D().reglages.marques.map(m => [m.id, m.nom]) },
    { n: 'statut', l: 'Étape', t: 'select', o: [['idee', 'Idée'], ['redac', 'En rédaction']] },
    { n: 'cibles', l: 'Où publier (Ctrl ou appui long pour en choisir plusieurs)', t: 'multi', o: cibleOpts(), full: 1, req: 1 },
    { n: 'date', l: 'Date de diffusion', t: 'date' }, { n: 'heure', l: 'Heure', t: 'time' },
    { n: 'redacteur', l: 'Rédaction', t: 'select', html: personOpts(preset.redacteur || (me() || {}).id, 'Non attribuée') },
    { n: 'campagne', l: 'Campagne', t: 'select', html: campOpts(preset.campagne) },
    { n: 'theme', l: 'Thème', t: 'select', o: [['', 'Automatique (selon le texte)'], ...D().reglages.themes.map(t => [t.id, t.nom])] }
  ], values: Object.assign({ marque: 'assdca', statut: 'redac', cibles: defCibles(preset.marque || 'assdca') }, preset), after: f => { const mq = f.querySelector('[name=marque]'), cb = f.querySelector('[name=cibles]'); if (mq && cb) mq.addEventListener('change', () => { const d = defCibles(mq.value); [...cb.options].forEach(o => { if (o.value.startsWith('c:')) { const c = compteById(o.value.slice(2)); if (c && (c.canal === 'facebook' || c.canal === 'instagram')) o.selected = d.includes(o.value) || (o.selected && c.marque === mq.value); } }); }); }, onSubmit: v => { v.canaux = canauxOf(v.cibles);
    const id = uid();
    const texte = preset.gab ? GABARITS[preset.gab][1] : modeleTexte(v.marque);
    act(async () => { await mutate(d => { d.publications.push({ id, titre: v.titre, marque: v.marque, statut: v.statut, canaux: v.canaux, cibles: v.cibles, date: v.date, heure: v.heure, redacteur: v.redacteur, campagne: v.campagne, theme: v.theme || '', textes: Object.fromEntries(v.canaux.map(k => [k, texte])), medias: preset.media ? [preset.media] : [], checklist: {}, comments: [], creeLe: today(), creePar: S.user.nom }); }, `a créé la publication « ${v.titre} »`); go('#/publication/' + id); }, 'Publication créée');
  } });
}
// Confiée au relais, une publication ne se modifie plus : ce qui a été approuvé est ce qui paraît
const ENV_FIGE = ['statut', 'date', 'heure', 'textes', 'medias', 'cibles', 'canaux', 'marque'];
const editPub = (id, fn, action, ok) => {
  const q = pubById(id); if (q && envActif(q)) { const t = clone(q); try { fn(t, clone(S.data)); } catch (e) { /* vérifié à l'enregistrement */ } if (ENV_FIGE.some(k => JSON.stringify(t[k]) !== JSON.stringify(q[k]))) { toast('Cette publication est confiée au relais. Touchez « Repasser en rédaction » pour la modifier.', true); render(); return Promise.resolve(); } }
  return editPubSans(id, fn, action, ok);
};
const editPubSans = (id, fn, action, ok) => act(() => mutate(d => { const p = d.publications.find(x => x.id === id); if (p) fn(p, d); }, action), ok);

function mediaForm(after) {
  openForm({ title: 'Déposer des médias', submit: 'Déposer', fields: [
    { n: 'files', l: 'Fichiers', t: 'file', multiple: 1, req: 1, full: 1 },
    { n: 'titre', l: 'Titre', ph: 'laisser vide pour garder le nom du fichier', full: 1 },
    { n: 'marque', l: 'Marque', t: 'select', o: D().reglages.marques.map(m => [m.id, m.nom]) },
    { n: 'type', l: 'Type', t: 'select', o: Object.entries(TYPES_MEDIA) },
    { n: 'tags', l: 'Mots-clés', ph: 'séparés par des virgules', full: 1 },
    { n: 'droits', l: 'Droit à l\'image', t: 'select', o: [['ok', 'Vérifié'], ['mineurs', 'Mineurs : autorisations à vérifier'], ['averifier', 'À vérifier']], full: 1 }
  ], values: { marque: 'assdca', type: 'photo', droits: 'averifier' }, onSubmit: v => act(async () => {
    const ids = [];
    for (const f of v.files) {
      toast('Envoi de ' + f.name + '…');
      const up = await store.upload(mediaSub(v.marque), f);
      const type = /^video\//.test(f.type) ? 'video' : /pdf|word|document/.test(f.type) ? 'document' : v.type;
      const m = Object.assign({ id: uid(), titre: v.files.length > 1 || !v.titre ? f.name.replace(/\.[^.]+$/, '') : v.titre, marque: v.marque, type, tags: v.tags.split(',').map(t => t.trim()).filter(Boolean), droits: v.droits, date: today(), auteur: S.user.nom }, up);
      ids.push(m.id);
      await mutate(d => { d.medias.push(m); }, `a déposé « ${m.titre} » dans la médiathèque`);
    }
    if (after) await after(ids);
  }, v.files.length > 1 ? v.files.length + ' médias déposés' : 'Média déposé') });
}
function depenseForm(x, preset = {}) {
  openForm({ title: x ? 'Dépense' : 'Nouvelle dépense', fields: [
    { n: 'libelle', l: 'Libellé', req: 1, full: 1, ph: 'ex. 500 flyers braderie' },
    { n: 'date', l: 'Date', t: 'date', req: 1 }, { n: 'montant', l: 'Montant TTC (€)', t: 'number', step: '0.01', req: 1 },
    { n: 'fournisseur', l: 'Fournisseur' }, { n: 'statut', l: 'Statut', t: 'select', o: Object.entries(DEPSTAT).map(([k, v]) => [k, v[0] + (k === 'devis' || k === 'commande' ? ' (engagé)' : ' (réalisé)')]) },
    { n: 'poste', l: 'Poste', t: 'select', o: D().reglages.postes.map(p => [p.id, p.nom]) },
    { n: 'marque', l: 'Marque', t: 'select', o: D().reglages.marques.map(m => [m.id, m.nom]) },
    { n: 'campagne', l: 'Campagne', t: 'select', html: campOpts((x || preset).campagne), full: 1 },
    { n: 'pj', l: x && x.pj ? 'Remplacer le justificatif (' + x.pj.name + ')' : 'Devis ou facture', t: 'file', full: 1 }
  ], values: x || Object.assign({ date: today(), statut: 'devis', poste: 'impression', marque: 'assdca' }, preset),
  onDelete: x ? () => act(() => mutate(d => { d.depenses = d.depenses.filter(y => y.id !== x.id); }, `a supprimé la dépense « ${x.libelle} »`), 'Dépense supprimée') : null,
  onSubmit: v => act(async () => {
    let pj = x ? x.pj : null;
    if (v.pj[0]) pj = await store.upload('Budget/' + v.date.slice(0, 4), v.pj[0]);
    const rec = { libelle: v.libelle, date: v.date, montant: +v.montant || 0, fournisseur: v.fournisseur, statut: v.statut, poste: v.poste, marque: v.marque, campagne: v.campagne, pj };
    await mutate(d => { if (x) Object.assign(d.depenses.find(y => y.id === x.id), rec); else d.depenses.push(Object.assign({ id: uid(), par: S.user.nom }, rec)); }, `a ${x ? 'modifié' : 'saisi'} la dépense « ${v.libelle} » (${eur(v.montant)})`);
  }, 'Dépense enregistrée') });
}
function campagneForm(c) {
  const et = (c && c.etapes) || [];
  const ef = [];
  for (let i = 0; i < 4; i++) ef.push({ n: 'e' + i + 'n', l: 'Étape ' + (i + 1), ph: ['Teasing', 'Lancement', 'Relances', 'Bilan'][i] }, { n: 'e' + i + 'd', l: 'du', t: 'date' }, { n: 'e' + i + 'f', l: 'au', t: 'date' });
  const vals = c ? Object.assign({}, c, { projet: c.projet ? c.projet.id : '' }) : { marque: 'assdca' };
  et.forEach((e, i) => { vals['e' + i + 'n'] = e.nom; vals['e' + i + 'd'] = e.debut; vals['e' + i + 'f'] = e.fin; });
  openForm({ title: c ? 'Modifier la campagne' : 'Nouvelle campagne', fields: [
    { n: 'nom', l: 'Nom', req: 1, full: 1, ph: 'ex. Recrutement des bénévoles 2027' },
    { n: 'marque', l: 'Marque', t: 'select', o: D().reglages.marques.map(m => [m.id, m.nom]) }, { n: 'budget', l: 'Budget prévisionnel (€)', t: 'number' },
    ...((S.projets || []).length ? [{ n: 'projet', l: 'Projet lié (suivi des projets)', t: 'select', o: [['', 'Aucun'], ...S.projets.map(p => [p.id, p.nom])], full: 1 }] : []),
    { n: 'debut', l: 'Début', t: 'date', req: 1 }, { n: 'fin', l: 'Fin', t: 'date' },
    { n: 'public', l: 'Public visé', full: 1 }, { n: 'message', l: 'Message clé', full: 1 }, ...ef
  ], values: vals,
  onDelete: c ? () => act(async () => { await mutate(d => { d.campagnes = d.campagnes.filter(x => x.id !== c.id); d.publications.forEach(p => { if (p.campagne === c.id) p.campagne = ''; }); }, `a supprimé la campagne « ${c.nom} »`); go('#/campagnes'); }, 'Campagne supprimée') : null,
  onSubmit: v => {
    const etapes = [0, 1, 2, 3].filter(i => v['e' + i + 'n']).map(i => ({ nom: v['e' + i + 'n'], debut: v['e' + i + 'd'], fin: v['e' + i + 'f'] }));
    const pj = (S.projets || []).find(p => p.id === v.projet);
    const rec = { nom: v.nom, marque: v.marque, budget: +v.budget || 0, debut: v.debut, fin: v.fin, public: v.public, message: v.message, etapes, projet: pj ? { id: pj.id, nom: pj.nom } : (c && c.projet && v.projet === undefined ? c.projet : null) };
    const id = c ? c.id : uid();
    act(async () => { await mutate(d => { if (c) Object.assign(d.campagnes.find(x => x.id === id), rec); else d.campagnes.push(Object.assign({ id, objectifs: [], kit: [] }, rec)); }, `a ${c ? 'modifié' : 'créé'} la campagne « ${v.nom} »`); go('#/campagne/' + id); }, 'Campagne enregistrée');
  } });
}
function personFormC(p, pre) {
  openForm({ title: p ? p.nom : 'Ajouter une personne', fields: [
    { n: 'nom', l: 'Nom (ou recherche Microsoft 365)', req: 1, full: 1 }, { n: 'email', l: 'E-mail Microsoft 365', t: 'email', req: 1, full: 1 },
    { n: 'role', l: 'Rôle', t: 'select', o: Object.entries(ROLES).map(([k, v]) => [k, v[0] + ' : ' + v[1]]), full: 1 }
  ], values: p || pre || { role: 'com' }, after: f => { if (!p && !pre) userSearch(f, 'nom'); },
  onDelete: p && p.email !== S.user.email ? () => act(async () => {
    await mutate(d => { d.personnes = d.personnes.filter(x => x.id !== p.id); d.reglages.marques.forEach(m => { m.approbateurs = (m.approbateurs || []).filter(id => id !== p.id); }); }, `a retiré ${p.nom}`);
    let left = 0; try { for (const g of (await store.listAccess()).filter(g => !g.inherited && g.email === (p.email || '').toLowerCase())) { try { await store.revoke(g.id); } catch (e) { left++; } } } catch (e) { left++; } try { await store.relayAccess(p.email || '', false); } catch (e) { left++; }
    S.acc = null; toast(left ? `${p.nom} n'a plus accès à l'application. Ses droits sur le dossier SharePoint n'ont pas tous pu être retirés : seul un propriétaire du dossier le peut.` : `${p.nom} n'a plus accès à l'application ni au dossier SharePoint.`, !!left);
  }) : null,
  onSubmit: v => act(async () => {
    const email = v.email.toLowerCase();
    if (!p && D().personnes.some(x => (x.email || '').toLowerCase() === email)) throw { msg: 'Cette personne est déjà dans la liste.' };
    await mutate(d => { if (p) Object.assign(d.personnes.find(x => x.id === p.id), { nom: v.nom, email, role: v.role }); else d.personnes.push({ id: uid(), nom: v.nom, email, role: v.role }); d.demandesAcces = (d.demandesAcces || []).filter(r => r.email !== email); }, `a ${p ? 'modifié' : 'approuvé'} ${v.nom} (${ROLES[v.role][0]})`);
    if (!p && !DEMO) { try { await store.grantAccess(email, 'write'); store.relayAccess(email, true).catch(() => { /* dossier du relais absent ou non partagé */ }); S.acc = null; toast(v.nom + ' ajouté(e) : le dossier SharePoint lui est partagé.'); } catch (e) { toast(v.nom + ' ajouté(e), mais le dossier n\'a pas pu lui être partagé : seul un propriétaire du dossier peut le faire.', true); } }
  }, p ? 'Enregistré' : (DEMO ? v.nom + ' ajouté(e)' : '')) });
}
function contactForm(c) {
  openForm({ title: c ? c.media : 'Nouveau contact presse', fields: [
    { n: 'media', l: 'Média', req: 1, ph: 'ex. Les Informations dieppoises' }, { n: 'type', l: 'Type', t: 'select', o: [['presse', 'Presse écrite'], ['radio', 'Radio'], ['tv', 'Télévision'], ['web', 'Média en ligne']] },
    { n: 'nom', l: 'Journaliste' }, { n: 'role', l: 'Fonction' }, { n: 'email', l: 'E-mail', t: 'email' }, { n: 'tel', l: 'Téléphone', t: 'tel' }
  ], values: c || { type: 'presse' },
  onDelete: c ? () => act(() => mutate(d => { d.contacts = d.contacts.filter(x => x.id !== c.id); }, `a supprimé le contact ${c.media}`), 'Contact supprimé') : null,
  onSubmit: v => act(() => mutate(d => { if (c) Object.assign(d.contacts.find(x => x.id === c.id), v); else d.contacts.push(Object.assign({ id: uid() }, v)); }, `a enregistré le contact ${v.media}`), 'Contact enregistré') });
}
function communiqueForm(c) {
  const ctc = D().contacts.filter(x => x.email);
  openForm({ title: c ? 'Communiqué de presse' : 'Nouveau communiqué', submit: 'Enregistrer', fields: [
    { n: 'titre', l: 'Titre', req: 1, full: 1 }, { n: 'date', l: 'Date', t: 'date' }, { n: 'statut', l: 'État', t: 'select', o: [['redac', 'En rédaction'], ['valid', 'À valider'], ['pub', 'Envoyé']] },
    { n: 'texte', l: 'Texte', t: 'textarea', rows: 12, full: 1 },
    { n: 'envoyes', l: 'Destinataires', t: 'multi', o: ctc.map(x => [x.id, x.media + (x.nom ? ' · ' + x.nom : '')]), full: 1 },
    ...(c ? [{ n: 'x', t: 'info', html: `<div class="chips"><button type="button" class="btn sm" data-a="printCom" data-id="${c.id}">${ic('print', 14)}Imprimer sur papier à en-tête</button><button type="button" class="btn sm" data-a="mailCom" data-id="${c.id}">${ic('mail', 14)}Envoyer depuis ma messagerie</button></div>` }] : [])
  ], values: c || { date: today(), statut: 'redac', texte: GABARITS.communique[1], envoyes: [] },
  onDelete: c ? () => act(() => mutate(d => { d.communiques = d.communiques.filter(x => x.id !== c.id); }, `a supprimé le communiqué « ${c.titre} »`), 'Communiqué supprimé') : null,
  onSubmit: v => { delete v.x; act(() => mutate(d => { if (c) Object.assign(d.communiques.find(x => x.id === c.id), v); else d.communiques.push(Object.assign({ id: uid() }, v)); }, `a enregistré le communiqué « ${v.titre} »`), 'Communiqué enregistré'); } });
}
function retombeeForm(r) {
  openForm({ title: r ? 'Retombée presse' : 'Nouvelle retombée', fields: [
    { n: 'titre', l: 'Titre de l\'article ou du reportage', req: 1, full: 1 }, { n: 'media', l: 'Média' }, { n: 'date', l: 'Date', t: 'date' },
    { n: 'url', l: 'Lien', t: 'url', full: 1 }, { n: 'ton', l: 'Ton', t: 'select', o: [['pos', 'Positif'], ['neutre', 'Neutre'], ['neg', 'Négatif']] }
  ], values: r || { date: today(), ton: 'pos' },
  onDelete: r ? () => act(() => mutate(d => { d.retombees = d.retombees.filter(x => x.id !== r.id); }, 'a supprimé une retombée'), 'Retombée supprimée') : null,
  onSubmit: v => act(() => mutate(d => { if (r) Object.assign(d.retombees.find(x => x.id === r.id), v); else d.retombees.push(Object.assign({ id: uid() }, v)); }, `a noté la retombée « ${v.titre} »`), 'Retombée enregistrée') });
}

function logoForm(l) {
  openForm({ title: l ? 'Logo' : 'Ajouter un logo', submit: l ? 'Enregistrer' : 'Ajouter', fields: [
    ...(l ? [] : [{ n: 'f', l: 'Fichier (PNG, SVG, JPG, PDF)', t: 'file', req: 1, full: 1, accept: 'image/*,.svg,.pdf,.eps,.ai' }]),
    { n: 'nom', l: 'Nom', full: 1, ph: 'ex. Logo ASSDCA horizontal' },
    { n: 'marque', l: 'Marque', t: 'select', o: D().reglages.marques.map(m => [m.id, m.nom]) },
    { n: 'variante', l: 'Version', t: 'select', o: Object.entries(VARIANTES) }
  ], values: l || { marque: 'assdca', variante: 'couleur' },
  onDelete: l ? () => act(async () => { try { await store.remove(l.itemId); } catch (e) { /* déjà supprimé */ } await mutate(d => { d.reglages.charte.logos = d.reglages.charte.logos.filter(x => x.id !== l.id); }, `a retiré le logo « ${l.nom} »`); }, 'Logo retiré') : null,
  onSubmit: v => act(async () => {
    if (l) { await mutate(d => { Object.assign(d.reglages.charte.logos.find(x => x.id === l.id), { nom: v.nom, marque: v.marque, variante: v.variante }); }, `a modifié le logo « ${v.nom} »`); return; }
    const f = v.f[0]; const up = await store.upload('Charte/Logos/' + slug(marque(v.marque).nom), f);
    await mutate(d => { d.reglages.charte.logos.push(Object.assign({ id: uid(), nom: v.nom || f.name.replace(/\.[^.]+$/, ''), marque: v.marque, variante: v.variante, type: 'logo', date: today(), par: S.user.nom }, up)); }, `a ajouté le logo « ${v.nom || f.name} »`);
  }, l ? 'Logo enregistré' : 'Logo ajouté à la charte') });
}

/* ---------- Notifications par e-mail (envoyées depuis la messagerie de la personne connectée) ---------- */
const mailOn = () => D().reglages.notifMail !== false;
const emailsOf = ids => [...new Set(ids.map(person).filter(p => p && p.email && p.email.toLowerCase() !== S.user.email).map(p => p.email))];
function mailHtml(p, intro, extra) {
  const mq = marque(p.marque), url = appUrl() + '#/publication/' + p.id;
  const txt = Object.entries(p.textes || {}).find(([, t]) => (t || '').trim());
  return `<div style="font-family:Arial,Helvetica,sans-serif;max-width:600px;color:#101828"><div style="background:#1C1C68;color:#fff;padding:14px 18px;border-radius:10px 10px 0 0"><b style="font-size:16px">Communication ASSDCA</b></div><div style="border:1px solid #E4E7EC;border-top:0;padding:18px;border-radius:0 0 10px 10px">
  <p style="margin:0 0 12px;font-size:14px">${intro}</p>
  <p style="margin:0 0 4px;font-size:17px;font-weight:bold;color:#1C1C68">${esc(p.titre)}</p>
  <p style="margin:0 0 12px;font-size:13px;color:#475467">${esc(mq.nom)} · ${(p.canaux || []).map(k => CANAUX[k][0]).join(', ')}${p.date ? ' · le ' + fmtD(p.date) + (p.heure ? ' à ' + p.heure : '') : ''}</p>
  ${extra ? `<p style="margin:0 0 12px;font-size:14px;background:#FEF3DC;padding:10px 12px;border-radius:8px">${extra}</p>` : ''}
  ${txt ? `<p style="margin:0 0 14px;font-size:14px;line-height:1.5;border-left:3px solid #1C1C68;padding-left:10px;color:#344054">${esc(txt[1].slice(0, 400)).replace(/\n/g, '<br>')}${txt[1].length > 400 ? '…' : ''}</p>` : ''}
  <p style="margin:0"><a href="${url}" style="display:inline-block;background:#1C1C68;color:#fff;text-decoration:none;padding:11px 18px;border-radius:8px;font-weight:bold;font-size:14px">Ouvrir la publication</a></p></div></div>`;
}
async function notify(ids, subject, p, intro, extra) {
  if (!mailOn() || !p) return;
  const to = emailsOf(ids);
  if (!to.length) return;
  try { await store.sendMail(to, subject, mailHtml(p, intro, extra)); toast(`E-mail envoyé à ${to.length > 1 ? to.length + ' personnes' : (D().personnes.find(x => x.email === to[0]) || {}).nom || to[0]}`); }
  catch (e) { toast('C\'est enregistré, mais l\'e-mail n\'a pas pu partir' + (e && e.code === 'mailconsent' ? ' : autorisez l\'envoi d\'e-mails quand la fenêtre Microsoft s\'ouvre (vérifiez que les fenêtres surgissantes ne sont pas bloquées).' : '.'), true); }
}
const comTeam = () => D().personnes.filter(x => x.role === 'com' || x.role === 'admin').map(x => x.id);
const toApprove = p => { const ap = approvers(marque(p.marque)); return (ap.length ? ap : comTeam()).filter(id => !approvedBy(p).includes(id)); };
const authors = p => [p.redacteur, (D().personnes.find(x => x.nom === p.creePar) || {}).id].filter(Boolean);

/* ---------- Impression sur papier à en-tête ---------- */
function printDoc(title, body) {
  const w = window.open('', '_blank');
  if (!w) { toast('Autorisez les fenêtres surgissantes pour imprimer.', true); return; }
  const logo = new URL('logo.png', location.href).href;
  w.document.write(`<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>${esc(title)}</title><style>
  @page{size:A4;margin:16mm 18mm}body{font-family:'Open Sans',Arial,sans-serif;color:#101828;font-size:11pt;margin:0}
  .eh{display:flex;align-items:center;gap:14px;border-bottom:3px solid #1C1C68;padding-bottom:10px;margin-bottom:22px}.eh img{height:62px}.eh b{font-family:Montserrat,Arial,sans-serif;color:#1C1C68;font-size:13pt;display:block}.eh span{font-size:8.5pt;color:#475467}
  h1{font-family:Montserrat,Arial,sans-serif;color:#1C1C68;font-size:16pt;margin:0 0 12px}h2{font-family:Montserrat,Arial,sans-serif;color:#1C1C68;font-size:12.5pt;margin:20px 0 8px}.note{font-size:9pt;color:#475467;margin-top:8px}table{page-break-inside:avoid}p{line-height:1.55;margin:0 0 10px}table{border-collapse:collapse;width:100%;font-size:10pt}th,td{border-bottom:1px solid #E4E7EC;padding:6px 8px;text-align:left}th{background:#F1F4F4}td.n,th.n{text-align:right}tr.t td{font-weight:700;border-top:2px solid #1C1C68}
  .ft{margin-top:26px;font-size:7.5pt;color:#475467;text-align:center;border-top:1px solid #E4E7EC;padding-top:5px}
  </style></head><body><div class="eh"><img src="${logo}" alt=""><div><b>Association de Sauvetage et de Secourisme Dieppe Côte d'Albâtre</b><span>8 rue Léon Rogé, 76200 Dieppe · Secourir, Aider, Protéger</span></div></div>${body}
  <div class="ft">ASSDCA, association loi 1901 · SIRET 792 667 743 00035 · Agrément sécurité civile n° 76D-2014-03-ADSC</div></body></html>`);
  w.document.close();
  setTimeout(() => { try { w.focus(); w.print(); } catch (e) { /* l'utilisateur imprime lui-même */ } }, 600);
}
function printBudget() {
  const y = S.filt.annee, bd = budgetYear(y);
  const rows = D().reglages.postes.map(po => { const a = bd.deps.filter(x => x.poste === po.id); const pv = +bd.b[po.id] || 0, e = sum(a.filter(isEng)), r = sum(a.filter(isReal)); return `<tr><td>${esc(po.nom)}</td><td class="n">${eur(pv)}</td><td class="n">${eur(e)}</td><td class="n">${eur(r)}</td><td class="n">${eur(pv - e - r)}</td></tr>`; }).join('');
  printDoc('Budget communication ' + y, `<h1>Budget communication ${y} · situation au ${fmtD(today())}</h1>
  <table><thead><tr><th>Poste</th><th class="n">Prévisionnel</th><th class="n">Engagé</th><th class="n">Réalisé</th><th class="n">Reste</th></tr></thead><tbody>${rows}<tr class="t"><td>Total</td><td class="n">${eur(bd.prev)}</td><td class="n">${eur(bd.eng)}</td><td class="n">${eur(bd.real)}</td><td class="n">${eur(bd.prev - bd.eng - bd.real)}</td></tr></tbody></table>
  <p style="margin-top:14px;font-size:9.5pt;color:#475467">Engagé : devis signés et commandes. Réalisé : factures reçues ou payées. Montants TTC.</p>
  <h1 style="font-size:13pt;margin-top:22px">Détail des dépenses</h1><table><thead><tr><th>Date</th><th>Libellé</th><th>Fournisseur</th><th>Statut</th><th class="n">Montant</th></tr></thead><tbody>${bd.deps.slice().sort((a, b) => (a.date || '').localeCompare(b.date || '')).map(x => `<tr><td>${fmtD(x.date)}</td><td>${esc(x.libelle)}</td><td>${esc(x.fournisseur || '')}</td><td>${DEPSTAT[x.statut][0]}</td><td class="n">${eur(x.montant)}</td></tr>`).join('') || '<tr><td colspan="5">Aucune dépense.</td></tr>'}</tbody></table>`);
}
async function copyRich(html, text) {
  try { await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]); }
  catch (e) { await navigator.clipboard.writeText(text); }
}
const copy = async (t, msg) => { try { await navigator.clipboard.writeText(t); toast(msg || 'Copié'); } catch (e) { toast('Copie impossible sur cet appareil.', true); } };

/* ---------- Actions ---------- */
const PID = el => el.dataset.id;
const A = {
  guardShow: () => openForm({ title: 'Éléments suspects', submit: 'Fermer', fields: [{ n: 'x', t: 'info', html: `<p class="muted" style="margin:0 0 10px;font-size:13px">Ces textes ont été repérés par la garde de sécurité au chargement. Ils sont affichés sans être exécutés. Corrigez-les ou supprimez l'élément concerné ; si vous ne les reconnaissez pas, prévenez le président.</p>${(S.guardIssues || []).map(g => `<div class="kv" style="align-items:flex-start"><span style="font-size:12.5px">${esc(g.path)}</span><b style="font-weight:600;font-size:13px">${esc(g.reason)}<br><span class="muted" style="font-weight:400">« ${esc(g.extrait)} »</span></b></div>`).join('')}` }], onSubmit: () => {} }),
  logout: () => { if (DEMO) { if (confirm('Effacer toutes les données de démonstration de ce navigateur ?')) store.logout(); } else if (confirm('Se déconnecter de l\'application ?')) store.logout(); },
  addMenu: () => addMenu(),
  navMenu: () => { const com = isCom(); const l = NAV.filter(x => com || !x[4]).concat([['charte', 'Charte et logos', 'palette', '#/charte']].concat(isAdmin() ? [['parametres', 'Paramètres', 'settings', '#/parametres']] : [])); openForm({ title: 'Menu', submit: 'Fermer', fields: [{ n: 'i', t: 'info', html: `<div class="addg">${l.map(([k, lab, i, h]) => `<a class="addit" href="${h}">${ic(i, 20)}<span><b>${lab}</b></span></a>`).join('')}${isAdmin() ? '' : `<button type="button" class="addit" data-a="logout">${ic('logout', 20)}<span><b>Se déconnecter</b></span></button>`}</div>` }], onSubmit: () => {} }); },
  fset: el => { S.filt[el.dataset.f] = el.dataset.v; if (el.dataset.f === 'mmarque') S.filt.mdos = ''; render(); },
  mopen: el => { S.filt.mmarque = el.dataset.mq || ''; S.filt.mdos = el.dataset.dos || ''; render(); window.scrollTo({ top: 0, behavior: 'smooth' }); },
  calSel: el => { S.cal.sel = el.dataset.v; render(); },
  calMove: el => { const n = +el.dataset.v; if (!n) S.cal = { m: today().slice(0, 7), sel: today() }; else { const [y, m] = S.cal.m.split('-').map(Number); const d = new Date(y, m - 1 + n, 1); S.cal.m = isoDay(d).slice(0, 7); } render(); },
  pseg: el => { S.sel.pseg = el.dataset.v; render(); },
  pubYear: el => { const y = el.dataset.v; S.sel.pubY = S.sel.pubY === y && el.classList.contains('on') ? '__' : y; S.sel.pubMore = null; render(); },
  pubMore: el => { S.sel.pubMore = el.dataset.v; render(); },
  ptabP: el => { S.sel.ptabP = el.dataset.v; go('#/parametres/' + el.dataset.v); window.scrollTo(0, 0); },
  ptab: el => { S.sel.ptab = el.dataset.v; render(); },
  nlSec: el => { S.sel.nls = +el.dataset.v; render(); },
  openPub: el => { closeModal(); go('#/publication/' + PID(el)); },
  newPub: el => { closeModal(); const ds = (el && el.dataset) || {}; pubForm({ date: ds.date || '', statut: ds.st || 'redac', campagne: ds.camp || '', media: ds.media || '', gab: ds.gab || '' }); },
  newMedia: () => { closeModal(); mediaForm(); },
  newCampagne: () => { closeModal(); campagneForm(); },
  newDepense: el => { closeModal(); depenseForm(null, { campagne: (el && el.dataset.camp) || '' }); },
  newCommunique: () => { closeModal(); communiqueForm(); },
  editDepense: el => depenseForm(D().depenses.find(x => x.id === PID(el))),
  editCampagne: el => campagneForm(D().campagnes.find(x => x.id === PID(el))),
  objCampagne: el => {
    const c = D().campagnes.find(x => x.id === PID(el)), o = c.objectifs || [];
    const f = [], vals = {};
    for (let i = 0; i < 4; i++) { f.push({ n: 'l' + i, l: 'Objectif ' + (i + 1), ph: i ? '' : 'ex. Nouveaux bénévoles inscrits' }, { n: 'c' + i, l: 'Cible', t: 'number' }, { n: 'a' + i, l: 'Atteint', t: 'number' }); if (o[i]) { vals['l' + i] = o[i].libelle; vals['c' + i] = o[i].cible; vals['a' + i] = o[i].actuel; } }
    openForm({ title: 'Objectifs de la campagne', fields: f, values: vals, onSubmit: v => act(() => mutate(d => { d.campagnes.find(x => x.id === c.id).objectifs = [0, 1, 2, 3].filter(i => v['l' + i]).map(i => ({ libelle: v['l' + i], cible: +v['c' + i] || 0, actuel: +v['a' + i] || 0 })); }, `a mis à jour les objectifs de « ${c.nom} »`), 'Objectifs enregistrés') });
  },
  kitCampagne: el => {
    const c = D().campagnes.find(x => x.id === PID(el));
    if (!D().medias.length) { toast('La médiathèque est vide : déposez d\'abord les fichiers du kit.', true); return; }
    openForm({ title: 'Kit de campagne', fields: [{ n: 'kit', l: 'Fichiers de la médiathèque', t: 'multi', o: D().medias.map(m => [m.id, (m.titre || m.name) + ' · ' + marque(m.marque).nom]), full: 1 }], values: { kit: c.kit || [] }, onSubmit: v => act(() => mutate(d => { d.campagnes.find(x => x.id === c.id).kit = v.kit; }, `a mis à jour le kit de « ${c.nom} »`), 'Kit enregistré') });
  },
  goMedia: el => { S.sel.media = PID(el); go('#/medias'); },
  selMedia: el => { S.sel.media = PID(el); render(); if (window.innerWidth <= 860) { const d = document.querySelector('.mdet'); if (d) d.scrollIntoView({ behavior: 'smooth' }); } },
  editMedia: el => {
    const m = D().medias.find(x => x.id === PID(el));
    openForm({ title: 'Média', fields: [{ n: 'titre', l: 'Titre', full: 1, req: 1 }, { n: 'marque', l: 'Marque', t: 'select', o: D().reglages.marques.map(x => [x.id, x.nom]) }, { n: 'type', l: 'Type', t: 'select', o: Object.entries(TYPES_MEDIA) }, { n: 'tags', l: 'Mots-clés', full: 1, ph: 'séparés par des virgules' }, { n: 'droits', l: 'Droit à l\'image', t: 'select', o: [['ok', 'Vérifié'], ['mineurs', 'Mineurs : autorisations à vérifier'], ['averifier', 'À vérifier']], full: 1 }],
      values: Object.assign({}, m, { tags: (m.tags || []).join(', ') }),
      onDelete: () => act(async () => { try { await store.remove(m.itemId); } catch (e) { /* déjà supprimé */ } await mutate(d => { d.medias = d.medias.filter(x => x.id !== m.id); d.publications.forEach(p => { p.medias = (p.medias || []).filter(x => x !== m.id); }); d.campagnes.forEach(c => { c.kit = (c.kit || []).filter(x => x !== m.id); }); }, `a supprimé le média « ${m.titre} »`); S.sel.media = null; }, 'Média supprimé'),
      onSubmit: v => act(() => mutate(d => { Object.assign(d.medias.find(x => x.id === m.id), { titre: v.titre, marque: v.marque, type: v.type, tags: v.tags.split(',').map(t => t.trim()).filter(Boolean), droits: v.droits }); }, `a modifié le média « ${v.titre} »`), 'Média enregistré') });
  },
  /* Publication */
  submitPub: el => { const p = pubById(PID(el)); if (!(p.canaux || []).some(k => ((p.textes || {})[k] || '').trim())) { toast('Rédigez au moins un texte avant de soumettre.', true); return; } editPub(p.id, x => { x.statut = 'valid'; x.soumisLe = today(); x.approbations = []; }, `a soumis « ${p.titre} » à validation`, 'Soumise à ' + approverNames(marque(p.marque))).then(() => { const q = pubById(p.id); if (q && q.statut === 'valid') setTimeout(() => notify(toApprove(q), 'À approuver : ' + q.titre, q, `${esc(S.user.nom)} vous demande d'approuver cette publication.`), 1500); }); },
  validPub: el => { const p = pubById(PID(el)); const m = me(); const mq = marque(p.marque);
    const appro = { par: m ? m.id : 'demo', nom: S.user.nom, le: today() };
    const after = { ...p, approbations: (p.approbations || []).concat([appro]) };
    if (!approvalDone(after)) { const rest = pendingApprovers(after); editPub(p.id, x => { (x.approbations = x.approbations || []).push(appro); }, `a approuvé « ${p.titre} »`, `Approbation enregistrée. En attente de ${rest.map(pname).join(', ')}`); return; }
    const chk = fbCheck(p);
    const aFb = (p.canaux || []).includes('facebook');
    const suite = extra => extra ? 'Elle est programmée sur Facebook.' : 'Elle est à publier à la main.';
    const valid = extra => editPub(p.id, x => { (x.approbations = x.approbations || []).push(appro); x.statut = 'prog'; x.validePar = S.user.nom; x.valideLe = today(); if (extra) x.fb = extra; }, `a approuvé « ${p.titre} », ${extra ? 'programmée sur Facebook' : 'à publier à la main'}`, extra ? `Approuvée et programmée sur Facebook le ${fmtD(p.date)} à ${p.heure || '10:00'}` : `Approuvée : à publier à la main${aFb ? ', rien n\'est envoyé à Facebook' : ''}`).then(() => { const q = pubById(p.id); if (q && q.statut === 'prog') setTimeout(() => notify(authors(q), 'Approuvée : ' + q.titre, q, `${esc(S.user.nom)} a approuvé votre publication. ${suite(extra)}`), 1500); });
    const plan = envPlan(p);
    if (plan && plan.bloque) { toast(plan.rien, true); return; }
    if (plan && !plan.rien) {
      if (!envPeut(mq)) { toast('Seul un approbateur de la marque peut faire partir une publication.', true); return; }
      choix({ title: 'Approuver la publication', html: `<p><b>${plan.vite ? 'Dès le prochain passage du relais' : esc(fmtLong(p.date)) + ' à ' + esc(p.heure || '10:00')}</b><br>${esc(envOu(plan))}<br>${plan.img ? 'Avec la photo' : 'Sans photo'}${plan.notes.length ? '<br>' + esc(plan.notes.join(' ')) : ''}</p>`, opts: [
        { l: 'Approuver et publier', d: plan.vite ? 'Elle part dans l\'heure, entre 7 h et 21 h. Aucune connexion à Facebook.' : 'Elle part toute seule, à la date et à l\'heure ci-dessus. Aucune connexion à Facebook.', p: 1, f: () => envApprouve(p, plan, appro) },
        { l: 'Approuver sans publier', d: 'Rien n\'est envoyé. La publication sera à publier à la main.', f: () => valid() }] });
      return;
    }
    if (!aFb) { valid(); return; }
    const sans = { l: 'Approuver sans Facebook', d: 'Rien n\'est envoyé. La publication sera à publier à la main.', f: () => valid() };
    if (chk !== 'ok') { choix({ title: 'Approuver la publication', html: `<p><b>Facebook ne pourra pas la publier automatiquement.</b><br>${esc(chk || 'La page Facebook choisie n\'est pas reliée à l\'application.')}${/^Date trop proche/.test(chk || '') ? '<br>Pour passer par Facebook, annulez et choisissez une heure plus tardive dans « Diffusion ».' : ''}</p>`, opts: [Object.assign(sans, { p: 0 })] }); return; }
    const pages = fbTargets(p).map(l => l.pageName || l.pageId);
    const recap = `<p><b>${esc(fmtLong(p.date))} à ${esc(p.heure || '10:00')}</b><br>${esc(pages.join(', '))}<br>${fbImage(p) ? 'Avec la photo' : 'Sans photo'}</p>`;
    if (!Meta.tok()) { choix({ title: 'Approuver la publication', html: recap, opts: [{ l: 'Se connecter à Facebook', d: 'Nécessaire pour la programmer. À votre retour, cliquez de nouveau sur « Approuver ».', p: 1, f: () => Meta.login() }, sans] }); return; }
    choix({ title: 'Approuver la publication', html: recap, opts: [{ l: 'Programmer sur Facebook', d: 'Facebook la publiera seul, à la date et à l\'heure ci-dessus.', p: 1, f: () => { toast('Envoi à Facebook…'); return fbSchedule(p).then(valid, e => { if (e && e.code === 'metalogin') render(); toast((e && e.msg) || 'Programmation Facebook impossible.', true); }); } }, sans] }); },
  refusePub: el => { const p = pubById(PID(el)); openForm({ title: 'Renvoyer pour correction', submit: 'Renvoyer', fields: [{ n: 't', l: 'Ce qu\'il faut revoir', t: 'textarea', rows: 4, req: 1, full: 1 }], onSubmit: v => editPub(p.id, x => { x.statut = 'revoir'; x.approbations = []; (x.comments = x.comments || []).push({ par: S.user.nom, q: new Date().toISOString(), t: 'À revoir : ' + v.t }); }, `a renvoyé « ${p.titre} » pour correction`, 'Renvoyée à la rédaction').then(() => setTimeout(() => notify(authors(pubById(p.id)), 'À revoir : ' + p.titre, pubById(p.id), `${esc(S.user.nom)} demande des corrections avant d'approuver cette publication.`, '<b>À revoir :</b> ' + esc(v.t)), 1500)) }); },
  donePub: el => { const p = pubById(PID(el)); editPub(p.id, x => { x.statut = 'pub'; if (!x.date) x.date = today(); }, `a marqué « ${p.titre} » comme publiée`, 'Publiée : pensez à saisir les résultats dans quelques jours'); },
  backPub: el => { const p = pubById(PID(el));
    if (p.env && p.statut === 'prog' && envActif(p)) { if (confirm('Cette publication est confiée au relais. Elle sera retirée à son prochain passage, si elle n\'est pas déjà parue. Continuer ?')) act(async () => { await envRetire(p); await mutate(d => { const x = d.publications.find(y => y.id === p.id); x.statut = 'redac'; x.approbations = []; delete x.fb; x.env.retrait = true; }, `a repassé « ${p.titre} » en rédaction`); }, 'Repassée en rédaction : retrait demandé au relais'); return; }
    if (p.fb && p.fb.id && p.statut === 'prog' && !confirm('Cette publication est programmée sur Facebook. Elle va être retirée de Facebook si vous êtes connecté ; sinon supprimez-la dans Meta Business Suite. Continuer ?')) return; fbUnschedule(p).then(ok => editPub(p.id, x => { const was = x.statut; x.statut = 'redac'; x.approbations = []; if (was !== 'pub') delete x.fb; }, `a repassé « ${p.titre} » en rédaction`, p.fb && p.fb.id && !ok ? 'Repassée en rédaction : pensez à supprimer le post programmé dans Meta Business Suite' : 'Repassée en rédaction')); },
  resPub: el => { const p = pubById(PID(el)); const auto = Object.entries(p.stats || {}).map(([k, v]) => `${CANAUX[k][0]} : ${(+v.portee || 0).toLocaleString('fr-FR')} personnes, ${(+v.interactions || 0).toLocaleString('fr-FR')} interactions (${v.saisi ? 'relevé' : 'récupéré'} le ${fmtD(v.maj)})`).join('<br>'); openForm({ title: 'Résultats de la publication', fields: [...(auto ? [{ n: 'a', t: 'info', html: `<p style="margin:0;font-size:13px"><b>Déjà compté</b><br>${auto}</p>` }] : []), { n: 'portee', l: auto ? 'Personnes touchées sur les autres canaux (site, LinkedIn…)' : 'Personnes touchées (couverture)', t: 'number' }, { n: 'interactions', l: 'Interactions (réactions, commentaires, partages, clics)', t: 'number' }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Pour les canaux non reliés : chiffres à relever sur LinkedIn ou sur le site, quelques jours après la publication. Pour TikTok, utilisez « Relevé TikTok » dans les statistiques.</p>' }], values: p.manuel || {}, onSubmit: v => editPub(p.id, x => { x.manuel = { portee: v.portee, interactions: v.interactions }; recalcPub(x); }, `a saisi les résultats de « ${p.titre} »`, 'Résultats enregistrés') }); },
  delPub: el => { const p = pubById(PID(el)); if (confirm('Supprimer la publication « ' + p.titre + ' » ?')) act(async () => { if (envActif(p)) await envRetire(p); else if (p.fb && p.fb.id && p.statut === 'prog' && !(await fbUnschedule(p))) toast('Pensez à supprimer aussi le post programmé dans Meta Business Suite.', true); await mutate(d => { d.publications = d.publications.filter(x => x.id !== p.id); const ids = ['facebook', 'instagram'].flatMap(k => pubPosts(p, k)); if (ids.length) { d.reglages.meta = d.reglages.meta || {}; d.reglages.meta.ignores = ((d.reglages.meta.ignores || []).concat(ids)).slice(-500); } }, `a supprimé la publication « ${p.titre} »`); go('#/publications'); }, 'Publication supprimée'); },
  pubCanaux: el => { const p = pubById(PID(el)); openForm({ title: 'Où publier', fields: [{ n: 'cibles', l: 'Pages, comptes et supports (Ctrl ou appui long pour en choisir plusieurs)', t: 'multi', o: cibleOpts(), full: 1, req: 1 }], values: { cibles: pubCibles(p) }, onSubmit: v => editPub(p.id, x => { x.cibles = v.cibles; x.canaux = canauxOf(v.cibles); x.textes = x.textes || {}; const src = Object.values(x.textes).find(t => t) || ''; x.canaux.forEach(k => { if (x.textes[k] == null) x.textes[k] = src; }); }, `a changé la diffusion de « ${p.titre} »`) }); },
  editPubMeta: el => { const p = pubById(PID(el)); openForm({ title: 'Diffusion', fields: [{ n: 'marque', l: 'Marque', t: 'select', o: D().reglages.marques.map(m => [m.id, m.nom]) }, { n: 'redacteur', l: 'Rédaction', t: 'select', html: personOpts(p.redacteur, 'Non attribuée') }, { n: 'date', l: 'Date', t: 'date' }, { n: 'heure', l: 'Heure', t: 'time' }, { n: 'campagne', l: 'Campagne', t: 'select', html: campOpts(p.campagne) }, { n: 'theme', l: 'Thème', t: 'select', o: [['', 'Automatique (selon le texte)'], ...D().reglages.themes.map(t => [t.id, t.nom])] }, { n: 'cout', l: 'Coût (€), ex. publicité sponsorisée', t: 'number' }, ...((p.canaux || []).includes('facebook') ? [{ n: 'lfb', l: 'Lien du post Facebook (une fois publié)', t: 'url', full: 1 }] : []), ...((p.canaux || []).includes('instagram') ? [{ n: 'lig', l: 'Lien du post Instagram (une fois publié)', t: 'url', full: 1 }] : [])], values: Object.assign({}, p, { lfb: (p.liens || {}).facebook || '', lig: (p.liens || {}).instagram || '' }), onSubmit: v => editPub(p.id, x => { const { lfb, lig, ...rest } = v; Object.assign(x, rest); x.liens = x.liens || {}; if (lfb !== undefined) x.liens.facebook = lfb; if (lig !== undefined) x.liens.instagram = lig; }, `a modifié la diffusion de « ${p.titre} »`, 'Enregistré') }); },
  copyFrom: el => { const p = pubById(PID(el)), tab = curTab(p); const src = (p.canaux || []).filter(k => k !== tab && ((p.textes || {})[k] || '').trim()); if (!src.length) { toast('Aucun autre canal n\'a encore de texte.', true); return; } openForm({ title: 'Reprendre le texte d\'un autre canal', submit: 'Reprendre', fields: [{ n: 'src', l: 'Canal', t: 'select', o: src.map(k => [k, CANAUX[k][0]]) }], onSubmit: v => editPub(p.id, x => { x.textes[tab] = x.textes[v.src]; }) }); },
  gabarit: el => { const p = pubById(PID(el)), tab = curTab(p); openForm({ title: 'Partir d\'un gabarit', submit: 'Utiliser', fields: [{ n: 'g', l: 'Gabarit', t: 'select', o: [['__marque', 'Modèle ' + marque(p.marque).nom], ...Object.entries(GABARITS).map(([k, v]) => [k, v[0]])] }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Le texte actuel de ce canal sera remplacé.</p>' }], onSubmit: v => editPub(p.id, x => { x.textes[tab] = v.g === '__marque' ? modeleTexte(x.marque) : GABARITS[v.g][1]; }) }); },
  majStats: () => majStats(),
  boostDem: el => boostDem(pubById(PID(el))), boostVoir: el => boostVoir(...boostDe(el)), boostLancer: el => boostLancer(...boostDe(el)), boostFin: el => boostFin(...boostDe(el)), boostReglages,
  aide: el => aideOuvre(pubById(PID(el))), apercuMail: el => apercuOuvre(pubById(PID(el))),
  copyText: el => { const p = pubById(PID(el)); copy((p.textes || {})[curTab(p)] || '', 'Texte copié : collez-le dans ' + CANAUX[curTab(p)][0]); },
  addComment: el => { const i = document.getElementById('cmt'); const t = i && i.value.trim(); if (!t) return; editPub(PID(el), x => { (x.comments = x.comments || []).push({ par: S.user.nom, q: new Date().toISOString(), t }); }, 'a commenté une publication'); },
  pickMedia: el => { const p = pubById(PID(el)); if (!D().medias.length) { toast('La médiathèque est vide : utilisez « Déposer un fichier ».', true); return; } openForm({ title: 'Médias de la publication', fields: [{ n: 'medias', l: 'Médiathèque', t: 'multi', o: D().medias.slice().sort((a, b) => (b.date || '').localeCompare(a.date || '')).map(m => [m.id, (m.titre || m.name) + ' · ' + marque(m.marque).nom + (m.droits !== 'ok' ? ' (droits à vérifier)' : '')]), full: 1 }], values: p, onSubmit: v => editPub(p.id, x => { x.medias = v.medias; }, `a choisi les médias de « ${p.titre} »`) }); },
  unlinkMedia: el => editPub(PID(el), x => { x.medias = (x.medias || []).filter(m => m !== el.dataset.m); }),
  uploadPubMedia: el => { const id = PID(el); mediaForm(ids => mutate(d => { const p = d.publications.find(x => x.id === id); p.medias = (p.medias || []).concat(ids); })); },
  /* Presse */
  newContact: () => contactForm(), editContact: el => contactForm(D().contacts.find(x => x.id === PID(el))),
  editCommunique: el => communiqueForm(D().communiques.find(x => x.id === PID(el))),
  newRetombee: () => retombeeForm(), editRetombee: el => retombeeForm(D().retombees.find(x => x.id === PID(el))),
  printCom: el => { const c = D().communiques.find(x => x.id === PID(el)); printDoc(c.titre, `<p style="text-align:right;font-size:10pt">Dieppe, le ${fmtLong(c.date).replace(/^\S+ /, '')}</p><h1>COMMUNIQUÉ DE PRESSE<br><span style="font-size:14pt">${esc(c.titre)}</span></h1>${esc(c.texte || '').split(/\n{2,}/).map(x => `<p>${x.replace(/\n/g, '<br>')}</p>`).join('')}<p style="margin-top:18px;font-size:10pt"><b>Contact presse :</b> ${esc(S.user.nom)} · ${esc(S.user.email)}</p>`); },
  mailCom: el => { const c = D().communiques.find(x => x.id === PID(el)); const bcc = D().contacts.filter(x => (c.envoyes || []).includes(x.id) && x.email).map(x => x.email); location.href = `mailto:?bcc=${encodeURIComponent(bcc.join(','))}&subject=${encodeURIComponent('Communiqué de presse : ' + c.titre)}&body=${encodeURIComponent(c.texte || '')}`; },
  /* Newsletter */
  newNewsletter: () => { const m = today().slice(0, 7); openForm({ title: 'Nouveau numéro de Bénévole Info', submit: 'Créer', fields: [{ n: 'mois', l: 'Mois', t: 'month', req: 1 }, { n: 'titre', l: 'Titre', ph: 'laisser vide : Bénévole Info de <mois>', full: 1 }], values: { mois: m }, onSubmit: v => { const id = uid(); const titre = v.titre || `Bénévole Info · ${MOIS_L[+v.mois.slice(5) - 1]} ${v.mois.slice(0, 4)}`; act(async () => { await mutate(d => { d.newsletters.push({ id, mois: v.mois, titre, statut: 'redac', sections: NL_SECTIONS.map(t => ({ titre: t, texte: '', fait: false })), cta: '', ctaUrl: '' }); }, `a créé « ${titre} »`); S.sel.nls = 0; go('#/newsletter/' + id); }, 'Numéro créé'); } }); },
  nlAddSec: el => act(() => mutate(d => { d.newsletters.find(x => x.id === PID(el)).sections.push({ titre: 'Nouvelle section', texte: '', fait: false }); })),
  copyNl: el => { const n = D().newsletters.find(x => x.id === PID(el)); copyRich(nlHtml(n), (n.sections || []).filter(s => s.texte).map(s => s.titre.toUpperCase() + '\n' + s.texte).join('\n\n')).then(() => toast('Copié : collez-le dans l\'éditeur d\'e-mail d\'AssoConnect')); },
  sendNl: el => { const n = D().newsletters.find(x => x.id === PID(el)); openForm({ title: 'Programmer l\'envoi', fields: [{ n: 'dateEnvoi', l: 'Date d\'envoi', t: 'date', req: 1 }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">L\'envoi se fait depuis AssoConnect : copiez le contenu avec « Copier pour AssoConnect » puis programmez-le là-bas à la même date.</p>' }], values: n, onSubmit: v => act(() => mutate(d => { Object.assign(d.newsletters.find(x => x.id === n.id), { dateEnvoi: v.dateEnvoi, statut: 'prog' }); }, `a programmé « ${n.titre} »`), 'Envoi programmé') }); },
  resNl: el => { const n = D().newsletters.find(x => x.id === PID(el)); openForm({ title: 'Résultats de la newsletter', fields: [{ n: 'ouverture', l: 'Taux d\'ouverture (%)', t: 'number' }, { n: 'clics', l: 'Taux de clics (%)', t: 'number' }], values: n, onSubmit: v => act(() => mutate(d => { Object.assign(d.newsletters.find(x => x.id === n.id), v, { statut: 'pub' }); }, `a saisi les résultats de « ${n.titre} »`), 'Résultats enregistrés') }); },
  /* Budget */
  editBudget: () => { const y = S.filt.annee, b = (D().reglages.budgets || {})[y] || {}; openForm({ title: 'Budget prévisionnel ' + y, fields: D().reglages.postes.map(p => ({ n: p.id, l: p.nom + ' (€)', t: 'number' })), values: b, onSubmit: v => act(() => mutate(d => { d.reglages.budgets[y] = Object.fromEntries(Object.entries(v).map(([k, x]) => [k, +x || 0])); }, `a saisi le budget prévisionnel ${y}`), 'Prévisionnel enregistré') }); },
  printBudget: () => printBudget(),
  printBilan: () => printBilan(),
  metaPhotos: () => photosForm(),
  bilanCA: () => printBilanCA(),
  bilanWord: () => bilanWord(),
  bilanPpt: () => bilanPpt().catch(e => { console.error(e); toast((e && e.msg) || 'La présentation n\'a pas pu être créée.', true); }),
  editNote: el => { const k = el.dataset.k; openForm({ title: 'Fait marquant · ' + mLabel(k) + ' ' + k.slice(0, 4), fields: [{ n: 't', l: 'Ce qui explique le pic ou le creux du mois', t: 'textarea', rows: 3, full: 1, ph: 'ex. Rallye de Dieppe et Festival le Murmure du son' }], values: { t: (D().reglages.notesBilan || {})[k] || '' }, onSubmit: v => act(() => mutate(d => { d.reglages.notesBilan = d.reglages.notesBilan || {}; if (v.t.trim()) d.reglages.notesBilan[k] = v.t.trim().slice(0, 200); else delete d.reglages.notesBilan[k]; }, `a noté un fait marquant pour ${mLabel(k)} ${k.slice(0, 4)}`), 'Enregistré') }); },
  editObjectifs: el => { const c = compteById(el.dataset.c), y = bPeriod().y; if (!c) return; const o = objOf(c.id, y) || {}; openForm({ title: `Objectifs ${y} · ${c.nom}`, fields: [{ n: 'pubsMois', l: 'Publications par mois', t: 'number' }, { n: 'abonnes', l: 'Abonnés en fin d\'année', t: 'number' }, { n: 'portee', l: 'Personnes touchées sur l\'année', t: 'number' }], values: o, onSubmit: v => act(() => mutate(d => { const all = d.reglages.objectifs = d.reglages.objectifs || {}; const yy = all[y] = all[y] || {}; const x = { pubsMois: +v.pubsMois || 0, abonnes: +v.abonnes || 0, portee: +v.portee || 0 }; if (x.pubsMois || x.abonnes || x.portee) yy[c.id] = x; else delete yy[c.id]; }, `a fixé les objectifs ${y} de ${c.nom}`), 'Objectifs enregistrés') }); },
  editResultats: () => { const ks = monthKeys(bPeriod()).reverse(); const res = D().reglages.resultats || {}; openForm({ title: 'Résultats pour l\'association', fields: [{ n: 'k', l: 'Mois', t: 'select', o: ks.map(k => [k, mLabel(k) + ' ' + k.slice(0, 4)]) }, { n: 'cadets', l: 'Inscriptions aux Cadets', t: 'number' }, { n: 'jva', l: 'Candidatures « Je veux aider »', t: 'number' }, { n: 'visiteurs', l: 'Visiteurs des boutiques', t: 'number' }, { n: 'dons', l: 'Dons reçus (€)', t: 'number' }], values: Object.assign({ k: ks[0] }, res[ks[0]] || {}), after: f => { const s = f.querySelector('[name=k]'); s.addEventListener('change', () => { const r = res[s.value] || {}; ['cadets', 'jva', 'visiteurs', 'dons'].forEach(n => { f.querySelector(`[name=${n}]`).value = r[n] != null ? r[n] : ''; }); }); }, onSubmit: v => act(() => mutate(d => { const r = d.reglages.resultats = d.reglages.resultats || {}; const x = {}; ['cadets', 'jva', 'visiteurs', 'dons'].forEach(n => { if (v[n] !== '' && v[n] != null) x[n] = +v[n]; }); if (Object.keys(x).length) r[v.k] = x; else delete r[v.k]; }, `a saisi les résultats de ${mLabel(v.k)} ${v.k.slice(0, 4)}`), 'Résultats enregistrés') }); },
  editCpm: () => openForm({ title: 'Valeur publicitaire équivalente', fields: [{ n: 'cpm', l: 'Coût pour 1 000 personnes touchées (€)', t: 'number' }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Prix moyen d\'une campagne sponsorisée sur Facebook et Instagram pour toucher 1 000 personnes. Ajustez-le avec vos propres campagnes payantes.</p>' }], values: { cpm: D().reglages.cpm || 6 }, onSubmit: v => act(() => mutate(d => { d.reglages.cpm = Math.max(0.5, +v.cpm || 6); }, 'a modifié le coût publicitaire de référence'), 'Enregistré') }),
  editThemes: () => openForm({ title: 'Thèmes des publications', fields: [{ n: 't', l: 'Un thème par ligne : Nom : mot-clé, mot-clé…', t: 'textarea', rows: 10, full: 1 }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Les mots-clés servent à estimer le thème des publications non classées. Le thème se choisit aussi sur chaque publication, dans « Diffusion ».</p>' }], values: { t: D().reglages.themes.map(t => `${t.nom} : ${t.mots || ''}`).join('\n') }, onSubmit: v => { const lines = v.t.split('\n').map(l => l.trim()).filter(Boolean); if (!lines.length) { toast('Indiquez au moins un thème.', true); return; } act(() => mutate(d => { const old = d.reglages.themes; d.reglages.themes = lines.map(l => { const [nom, ...m] = l.split(':'); const n = nom.trim().slice(0, 60), ex = old.find(t => t.nom === n); return { id: ex ? ex.id : norm(n).replace(/ /g, '-').slice(0, 30) || uid(), nom: n, mots: m.join(':').trim().slice(0, 500) }; }); }, 'a modifié les thèmes des publications'), 'Thèmes enregistrés'); } }),
  bjump: el => { const t = document.getElementById(el.dataset.t); if (t) t.scrollIntoView({ behavior: 'smooth', block: 'start' }); },
  statReset: () => { S.filt.smq = ''; S.filt.scan = ''; S.filt.scpt = ''; render(); },
  smet: el => { S.sel.smet = el.dataset.v; render(); },
  /* Paramètres */
  newPerson: () => personFormC(), editPerson: el => personFormC(person(PID(el))),
  approveReq: el => { const r = (D().demandesAcces || []).find(x => x.email === el.dataset.e); personFormC(null, { nom: r.nom, email: r.email, role: 'approbateur' }); },
  refuseReq: el => { if (confirm('Refuser la demande de ' + el.dataset.e + ' ?')) act(() => mutate(d => { d.demandesAcces = (d.demandesAcces || []).filter(x => x.email !== el.dataset.e); }, 'a refusé la demande d\'accès de ' + el.dataset.e), 'Demande refusée'); },
  refreshAcc: () => { S.acc = null; render(); },
  editPostes: () => { openForm({ title: 'Postes budgétaires', fields: [{ n: 'p', l: 'Un poste par ligne : Nom : description', t: 'textarea', rows: 9, full: 1 }], values: { p: D().reglages.postes.map(p => p.nom + ' : ' + (p.desc || '')).join('\n') }, onSubmit: v => act(() => mutate(d => { const old = d.reglages.postes; d.reglages.postes = v.p.split('\n').map(l => l.trim()).filter(Boolean).map(l => { const [nom, ...r] = l.split(':'); const n = nom.trim(); const ex = old.find(o => o.nom === n); return { id: ex ? ex.id : slug(n).toLowerCase().replace(/\s/g, '-') || uid(), nom: n, desc: r.join(':').trim() }; }); }, 'a modifié les postes budgétaires'), 'Postes enregistrés') }); },
  editComptes: () => { const cs = D().reglages.comptes || []; openForm({ title: 'Autres comptes et supports', fields: [{ n: 'c', l: 'Un compte par ligne : Canal ; Nom ; Marque', t: 'textarea', rows: 9, full: 1 }, { n: 'x', t: 'info', html: `<p class="muted" style="margin:0;font-size:13px">Canaux possibles : ${Object.values(CANAUX).map(v => v[0]).join(', ')}. Marques : ${D().reglages.marques.map(m => m.nom).join(', ')}.<br>Exemple : TikTok ; @lessolidaires ; Les Solidaires<br>Les Pages Facebook et comptes Instagram reliés à Meta s'ajoutent tout seuls.</p>` }], values: { c: cs.map(c => `${CANAUX[c.canal][0]} ; ${c.nom} ; ${marque(c.marque).nom}`).join('\n') }, onSubmit: v => {
    const fc = t => { const n = norm(t); return Object.keys(CANAUX).find(k => norm(CANAUX[k][0]) === n || k === n) || Object.keys(CANAUX).find(k => norm(CANAUX[k][0]).startsWith(n) || n.startsWith(k)); };
    const fm = t => { const n = norm(t); return (D().reglages.marques.find(m => norm(m.nom) === n || m.id === n) || D().reglages.marques.find(m => norm(m.nom).includes(n)) || {}).id; };
    const lines = v.c.split('\n').map(l => l.trim()).filter(Boolean); const out = []; const bad = [];
    lines.forEach(l => { const [a, b, c] = l.split(';').map(x => (x || '').trim()); const k = fc(a), m = fm(c || 'ASSDCA'); if (!k || !b || !m) bad.push(l); else { const ex = cs.find(x => x.canal === k && x.nom === b); out.push({ id: ex ? ex.id : k + '_' + uid(), canal: k, nom: b, marque: m }); } });
    if (bad.length) { toast('Ligne non comprise : ' + bad[0], true); return; }
    act(() => mutate(d => { d.reglages.comptes = out; }, 'a modifié les comptes de publication'), 'Comptes enregistrés'); } }); },
  editApprob: el => { const mq = marque(el.dataset.id); const ppl = D().personnes.slice().sort((a, b) => a.nom.localeCompare(b.nom, 'fr'));
    openForm({ title: 'Approbation · ' + mq.nom, fields: [{ n: 'ap', l: 'Approbateurs', t: 'multi', o: ppl.map(p => [p.id, p.nom + ' · ' + ROLES[p.role][0]]), full: 1 }, { n: 'regle', l: 'Règle', t: 'select', o: [['un', 'Un seul approbateur suffit'], ['tous', 'Tous les approbateurs doivent approuver']], full: 1 }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Sans approbateur, n\'importe quel membre du service communication peut approuver. Pour ajouter quelqu\'un à la liste, ajoutez-le d\'abord dans « Personnes et rôles ».</p>' }],
      values: { ap: mq.approbateurs || [], regle: mq.regle || 'un' }, onSubmit: v => act(() => mutate(d => { const m = d.reglages.marques.find(x => x.id === mq.id); m.approbateurs = v.ap; m.regle = v.regle; }, `a modifié les approbateurs de ${mq.nom}`), 'Approbateurs enregistrés') }); },
  newLogo: () => logoForm(),
  editLogo: el => logoForm(D().reglages.charte.logos.find(x => x.id === PID(el))),
  newCharteDoc: () => openForm({ title: 'Document de la charte', submit: 'Déposer', fields: [{ n: 'f', l: 'Fichier', t: 'file', req: 1, full: 1 }, { n: 'nom', l: 'Nom affiché', ph: 'ex. Charte graphique 2026', full: 1 }], onSubmit: v => act(async () => { const up = await store.upload('Charte/Documents', v.f[0]); await mutate(d => { d.reglages.charte.documents.push(Object.assign({ id: uid(), nom: v.nom || v.f[0].name.replace(/\.[^.]+$/, ''), date: today() }, up)); }, `a ajouté « ${v.nom || v.f[0].name} » à la charte`); }, 'Document ajouté') }),
  delCharteDoc: el => { const x = D().reglages.charte.documents.find(y => y.id === PID(el)); if (confirm('Retirer « ' + x.nom + ' » de la charte ?')) act(async () => { try { await store.remove(x.itemId); } catch (e) { /* déjà supprimé */ } await mutate(d => { d.reglages.charte.documents = d.reglages.charte.documents.filter(y => y.id !== x.id); }, `a retiré « ${x.nom} » de la charte`); }, 'Document retiré'); },
  editCouleurs: () => openForm({ title: 'Couleurs de la charte', fields: [{ n: 'c', l: 'Une couleur par ligne : Nom : #code', t: 'textarea', rows: 8, full: 1 }], values: { c: D().reglages.charte.couleurs.map(x => x.nom + ' : ' + x.hex).join('\n') }, onSubmit: v => { const cs = v.c.split('\n').map(l => l.trim()).filter(Boolean).map(l => { const m = l.match(/^(.*?)[\s:]*(#[0-9a-fA-F]{3,8})\s*$/); return m ? { nom: m[1].trim() || m[2], hex: m[2].toUpperCase() } : null; }); if (cs.some(x => !x)) { toast('Chaque ligne doit finir par un code couleur, par exemple : Bleu ASSDCA : #1C1C68', true); return; } act(() => mutate(d => { d.reglages.charte.couleurs = cs; }, 'a modifié les couleurs de la charte'), 'Couleurs enregistrées'); } }),
  editPolices: () => openForm({ title: 'Typographies', fields: [{ n: 'titres', l: 'Police des titres' }, { n: 'textes', l: 'Police des textes' }], values: D().reglages.charte, onSubmit: v => act(() => mutate(d => { d.reglages.charte.titres = v.titres; d.reglages.charte.textes = v.textes; }, 'a modifié les typographies'), 'Typographies enregistrées') }),
  editModele: el => { const m = marque(el.dataset.id); const mo = m.modele || {}; openForm({ title: 'Modèle · ' + m.nom, fields: [{ n: 'texte', l: 'Texte de départ (accroche, phrase habituelle)', t: 'textarea', rows: 3, full: 1 }, { n: 'infos', l: 'Informations pratiques (adresses, horaires, site)', t: 'textarea', rows: 4, full: 1 }, { n: 'hashtags', l: 'Hashtags', full: 1, ph: '#Dieppe …' }, { n: 'x', t: 'info', html: '<p class="muted" style="margin:0;font-size:13px">Ce modèle remplit automatiquement le texte des nouvelles publications de la marque.</p>' }], values: mo, onSubmit: v => act(() => mutate(d => { d.reglages.marques.find(x => x.id === m.id).modele = { texte: v.texte, infos: v.infos, hashtags: v.hashtags }; }, `a modifié le modèle de ${m.nom}`), 'Modèle enregistré') }); },
  editDest: () => { const ppl = D().personnes.filter(p => p.email); const cur = (D().reglages.auto || {}).destinataires || []; openForm({ title: 'Destinataires du rapport mensuel', fields: [{ n: 'p', l: 'Personnes de l\'application', t: 'multi', o: ppl.map(p => [p.email.toLowerCase(), p.nom]), full: 1 }, { n: 'e', l: 'Autres adresses (une par ligne), par exemple les membres du bureau', t: 'textarea', rows: 3, full: 1 }], values: { p: cur.filter(e => ppl.some(p => p.email.toLowerCase() === e)), e: cur.filter(e => !ppl.some(p => p.email.toLowerCase() === e)).join('\n') }, onSubmit: v => { const ex = v.e.split(/[\s,;]+/).map(x => x.trim().toLowerCase()).filter(Boolean); const bad = ex.filter(x => !/^[^@\s]+@[^@\s]+\.[a-z]{2,}$/.test(x)); if (bad.length) { toast('Adresse non valide : ' + bad[0], true); return; } act(() => mutate(d => { d.reglages.auto = Object.assign({}, d.reglages.auto, { destinataires: [...new Set(v.p.concat(ex))] }); }, 'a modifié les destinataires du rapport mensuel'), 'Destinataires enregistrés'); } }); },
  previewRapport: () => openForm({ title: 'Rapport de ' + MOIS_L[+prevMonth().slice(5) - 1], submit: 'Fermer', fields: [{ n: 'x', t: 'info', html: `<div class="rprev">${rapportHtml(prevMonth())}</div>` }], onSubmit: () => {} }),
  sendRapport: () => { const dest = (D().reglages.auto || {}).destinataires || []; if (!confirm(`Envoyer le rapport de ${MOIS_L[+prevMonth().slice(5) - 1]} à ${dest.length} destinataire${dest.length > 1 ? 's' : ''} ?`)) return; act(async () => { await store.sendMail(dest, 'Communication ASSDCA · rapport de ' + MOIS_L[+prevMonth().slice(5) - 1], rapportHtml(prevMonth())); }, 'Rapport envoyé'); },
  editRegles: () => openForm({ title: 'Règles de communication', fields: [{ n: 'r', l: 'Une règle par ligne', t: 'textarea', rows: 10, full: 1 }], values: { r: D().reglages.charte.regles.join('\n') }, onSubmit: v => act(() => mutate(d => { d.reglages.charte.regles = v.r.split('\n').map(l => l.trim()).filter(Boolean); }, 'a modifié les règles de communication'), 'Règles enregistrées') }),
  newMarque: () => openForm({ title: 'Nouvelle marque', submit: 'Ajouter', fields: [{ n: 'nom', l: 'Nom', req: 1, full: 1, ph: 'ex. MSC' }, { n: 'couleur', l: 'Couleur', t: 'color' }, { n: 'ton', l: 'Ton', full: 1, ph: 'ex. Sobre, factuel' }], values: { couleur: '#344054' }, onSubmit: v => { const id = slug(v.nom).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '') || uid(); if (D().reglages.marques.some(m => m.id === id)) { toast('Cette marque existe déjà.', true); return; } act(() => mutate(d => { d.reglages.marques.push({ id, nom: v.nom, couleur: v.couleur, fond: v.couleur + '1A', ton: v.ton, approbateurs: [], regle: 'un' }); }, `a ajouté la marque ${v.nom}`), 'Marque ajoutée'); } }),
  editMarques: () => { const mq = D().reglages.marques; const f = []; const vals = {}; mq.forEach(m => { f.push({ n: 'n_' + m.id, l: 'Nom', req: 1 }, { n: 'c_' + m.id, l: 'Couleur', t: 'color' }, { n: 't_' + m.id, l: 'Ton', full: 1 }); vals['n_' + m.id] = m.nom; vals['c_' + m.id] = m.couleur; vals['t_' + m.id] = m.ton; }); const used = id => D().publications.some(p => p.marque === id) || D().medias.some(x => x.marque === id) || D().reglages.charte.logos.some(x => x.marque === id) || D().campagnes.some(x => x.marque === id); const free = mq.filter(m => !used(m.id)); if (free.length) f.push({ n: 'del', l: 'Retirer des marques (seulement celles qui ne servent nulle part)', t: 'multi', o: free.map(m => [m.id, m.nom]), full: 1 }); openForm({ title: 'Marques et tons', fields: f, values: vals, onSubmit: v => act(() => mutate(d => { d.reglages.marques.forEach(m => { m.nom = v['n_' + m.id] || m.nom; m.couleur = v['c_' + m.id] || m.couleur; m.ton = v['t_' + m.id]; }); if (v.del && v.del.length) d.reglages.marques = d.reglages.marques.filter(m => !v.del.includes(m.id)); }, 'a modifié les marques et leurs tons'), 'Marques enregistrées') }); },
  copyVal: el => copy(el.dataset.v, el.dataset.v + ' copié')
};
const curTab = p => S.sel.ptab && (p.canaux || []).includes(S.sel.ptab) ? S.sel.ptab : (p.canaux || [])[0];
const closeModal = () => { document.getElementById('modal-root').innerHTML = ''; };


/* ---------- Navigation ---------- */
const COM_ONLY = ['campagnes', 'campagne', 'presse', 'newsletter', 'stats', 'tiktok', 'budget'];
function parseRoute() {
  const h = location.hash.replace(/^#\/?/, '');
  const [name, id] = h.split('/');
  return { name: name || 'home', id: id ? decodeURIComponent(id) : '' };
}
const go = h => { if (location.hash === h) { S.route = parseRoute(); render(); } else location.hash = h; };
window.addEventListener('hashchange', () => {
  const prev = S.route;
  S.route = parseRoute();
  if (prev.name !== S.route.name || prev.id !== S.route.id) { if (S.route.name === 'publication' && prev.id !== S.route.id) S.sel.ptab = null; window.scrollTo(0, 0); }
  closeModal();
  render();
});

/* ---------- Photos Microsoft 365 ---------- */
const PHOTOS = new Map();
const photoAsked = new Set();
let photosOff = false;
function hydratePhotos() {
  if (DEMO || photosOff) return;
  document.querySelectorAll('[data-ph]').forEach(el => {
    const em = el.dataset.ph;
    if (PHOTOS.has(em) || photoAsked.has(em)) return;
    photoAsked.add(em);
    store.getPhoto(em).then(url => {
      PHOTOS.set(em, url || '');
      if (url) document.querySelectorAll(`[data-ph="${CSS.escape(em)}"]`).forEach(x => { x.style.backgroundImage = `url(${url})`; x.textContent = ''; });
    }).catch(e => { if (e && e.code === 'consent') photosOff = true; PHOTOS.set(em, ''); });
  });
}

/* ---------- Rendu ---------- */
function render() {
  if (!S.loaded) return;
  let n = S.route.name;
  if (!isCom() && COM_ONLY.includes(n)) n = 'home';
  if (n === 'parametres' && !isAdmin()) n = 'home';
  const views = { home: vHome, calendrier: vCalendrier, publications: vPublications, publication: vPublication, medias: vMedias, campagnes: vCampagnes, campagne: vCampagne, presse: vPresse, newsletter: S.route.id ? vNewsletter : vNewsletters, stats: vStats, tiktok: vTiktok, bilan: vBilan, budget: vBudget, charte: vCharte, parametres: vParametres };
  const a = document.activeElement;
  const keep = a && a.id === 'q' ? { v: a.value, s: a.selectionStart } : null;
  const y = window.scrollY;
  document.getElementById('app').innerHTML = (views[n] || vHome)();
  if (keep) { const q = document.getElementById('q'); q.value = keep.v; q.focus(); try { q.setSelectionRange(keep.s, keep.s); } catch (e) { /* rien */ } }
  window.scrollTo(0, y);
  hydratePhotos(); hydrateThumbs(); hydrateFulls();
}

/* ---------- Recherche ---------- */
function search(q) {
  const box = document.getElementById('sres'); if (!box) return;
  q = q.trim().toLowerCase();
  if (q.length < 2) { box.hidden = true; return; }
  const m = s => String(s || '').toLowerCase().includes(q);
  const d = D(), com = isCom(), r = [];
  d.publications.filter(p => m(p.titre) || Object.values(p.textes || {}).some(m)).slice(0, 6).forEach(p => r.push([`#/publication/${p.id}`, 'send', p.titre, 'Publication · ' + (aLaMain(p) ? MAIN : PSTAT[p.statut])[0]]));
  if (com) d.campagnes.filter(c => m(c.nom)).forEach(c => r.push([`#/campagne/${c.id}`, 'flag', c.nom, 'Campagne']));
  d.medias.filter(x => m(x.titre) || m(x.name) || (x.tags || []).some(m)).slice(0, 5).forEach(x => r.push([`#/medias`, 'image', x.titre || x.name, 'Média · ' + marque(x.marque).nom, x.id]));
  if (com) d.contacts.filter(c => m(c.media) || m(c.nom)).slice(0, 4).forEach(c => r.push(['#/presse', 'news', c.media, 'Contact presse' + (c.nom ? ' · ' + c.nom : '')]));
  box.innerHTML = r.length ? r.map(([h, i, t, s, mid]) => `<a href="${h}" class="sr"${mid ? ` data-sm="${mid}"` : ''}>${ic(i, 16)}<span><b>${esc(t)}</b><small>${esc(s)}</small></span></a>`).join('') : '<p class="muted" style="margin:8px 10px">Aucun résultat.</p>';
  box.hidden = false;
}

Object.assign(A, metaActions, tkActions);
/* ---------- Événements ---------- */
document.addEventListener('click', e => {
  const sm = e.target.closest('[data-sm]'); if (sm) S.sel.media = sm.dataset.sm;
  const el = e.target.closest('[data-a]');
  if (!el || el.disabled) return;
  if (el.tagName === 'A' && el.getAttribute('href') && el.getAttribute('href') !== '#' && !el.dataset.id) return;
  if (el.closest('input[type=checkbox]') || e.target.closest('input[type=checkbox]')) return;
  e.preventDefault();
  const fn = A[el.dataset.a];
  if (fn) fn(el, e);
});
document.addEventListener('change', e => {
  const el = e.target, id = S.route.id;
  if (el.classList.contains('fsel') && el.dataset.f) { S.filt[el.dataset.f] = el.value; if (el.dataset.f === 'smq' || el.dataset.f === 'scan') { const c = S.filt.scpt && compteById(S.filt.scpt); if (c && ((S.filt.smq && c.marque !== S.filt.smq) || (S.filt.scan && c.canal !== S.filt.scan))) S.filt.scpt = ''; } render(); return; }
  if (el.dataset.bp) { S.bp = Object.assign(S.bp || { type: 'annee' }, { [el.dataset.bp]: el.value }); render(); return; }
  if (el.dataset.auto) { act(() => mutate(d => { d.reglages.auto = Object.assign({}, d.reglages.auto, { [el.dataset.auto]: el.checked }); }, 'a modifié les envois automatiques'), 'Enregistré'); return; }
  if (el.dataset.notif) { act(() => mutate(d => { d.reglages.notifMail = el.checked; }, el.checked ? 'a activé les notifications par e-mail' : 'a désactivé les notifications par e-mail'), el.checked ? 'Notifications activées' : 'Notifications désactivées'); return; }
  if (el.dataset.pf) { const v = el.value.trim(); if (v) editPub(id, x => { x.titre = v; }); return; }
  if (el.dataset.pt) { editPub(id, x => { x.textes = x.textes || {}; x.textes[el.dataset.pt] = el.value; }); return; }
  if (el.dataset.chk) { editPub(id, x => { x.checklist = x.checklist || {}; x.checklist[el.dataset.chk] = el.checked; }); return; }
  const nl = fn => act(() => mutate(d => fn(d.newsletters.find(x => x.id === id))));
  if (el.dataset.nl != null) { nl(n => { n.sections[+el.dataset.nl].texte = el.value; }); return; }
  if (el.dataset.nlt != null) { nl(n => { n.sections[+el.dataset.nlt].titre = el.value; }); return; }
  if (el.dataset.nlf != null) { nl(n => { n.sections[+el.dataset.nlf].fait = el.checked; }); return; }
  if (el.dataset.nlk) { nl(n => { n[el.dataset.nlk] = el.value.trim(); }); }
});
document.addEventListener('input', e => {
  if (e.target.id === 'q') search(e.target.value);
  if (e.target.dataset.tk || e.target.dataset.tkab) tkSaisie(e.target);
  if (e.target.dataset.pt) { const c = e.target.closest('.card').querySelector('.ccount'); if (c) { const lim = CANAUX[e.target.dataset.pt][3]; c.textContent = `${e.target.value.length} caractères${lim ? ' sur ' + lim.toLocaleString('fr-FR') : ''}`; c.style.color = lim && e.target.value.length > lim ? '#B42318' : ''; } }
});
document.addEventListener('keydown', e => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') { const q = document.getElementById('q'); if (q) { e.preventDefault(); q.focus(); } return; }
  if (e.key === 'Enter' && e.target.id === 'cmt') { e.preventDefault(); const b = document.querySelector('[data-a="addComment"]'); if (b) A.addComment(b); return; }
  if (e.key === 'Escape' && document.getElementById('modal-root').innerHTML) closeModal();
});
document.addEventListener('focusout', e => { if (e.target.id === 'q') setTimeout(() => { const b = document.getElementById('sres'); if (b) b.hidden = true; }, 200); });
// Glisser-déposer : étape (kanban) ou date (calendrier)
document.addEventListener('dragstart', e => { const c = e.target.closest && e.target.closest('[data-drag]'); if (c) e.dataTransfer.setData('text/plain', c.dataset.drag); });
document.addEventListener('dragover', e => { const z = e.target.closest && e.target.closest('[data-drop],[data-dropday]'); if (z) { e.preventDefault(); z.classList.add('over'); } });
document.addEventListener('dragleave', e => { const z = e.target.closest && e.target.closest('[data-drop],[data-dropday]'); if (z) z.classList.remove('over'); });
document.addEventListener('drop', e => {
  const z = e.target.closest && e.target.closest('[data-drop],[data-dropday]');
  if (!z) return;
  e.preventDefault();
  const id = e.dataTransfer.getData('text/plain'); const p = pubById(id); if (!p) return;
  if (z.dataset.dropday) { const dt = z.dataset.dropday; if (dt !== p.date) editPub(id, x => { x.date = dt; }, `a déplacé « ${p.titre} » au ${fmtD(dt)}`, 'Date changée : ' + fmtD(dt)); return; }
  let st = z.dataset.drop; if (st === p.statut || (st === 'redac' && p.statut === 'revoir')) return;
  if (st === 'prog' && p.statut !== 'pub') { toast('Une publication passe en « Programmée » par l\'approbation : ouvrez-la et cliquez sur « Approuver ».', true); render(); return; }
  editPub(id, x => { x.statut = st; if (st === 'prog') { x.validePar = S.user.nom; x.valideLe = today(); } if (st === 'pub' && !x.date) x.date = today(); }, `a passé « ${p.titre} » à « ${PSTAT[st][0]} »`);
});
// Actualisation automatique des modifications des autres
setInterval(async () => {
  if (document.hidden || !S.loaded || document.getElementById('modal-root').innerHTML) return;
  const a = document.activeElement; if (a && ['TEXTAREA', 'INPUT', 'SELECT'].includes(a.tagName)) return;
  try { const r = await store.getData(); if (r.etag && r.etag !== S.etag) { S.data = normalize(r.data); S.etag = r.etag; render(); } } catch (e) { /* hors ligne */ }
}, 60000);

/* ---------- Mise à jour automatique ---------- */
function editing() { const a = document.activeElement; return !!document.getElementById('modal-root').innerHTML || (a && ['TEXTAREA', 'INPUT', 'SELECT'].includes(a.tagName) && a.id !== 'q'); }
async function checkUpdate() {
  let v = 0;
  try { v = (await (await fetch('version.json?t=' + Date.now(), { cache: 'no-store' })).json()).version || 0; } catch (e) { return; }
  if (v <= APP_VERSION) return;
  const url = location.origin + location.pathname.replace(/index\.html$/, '') + '?v=' + v + location.hash;
  let tried = ''; try { tried = sessionStorage.getItem('assdca_com_maj'); } catch (e) { /* rien */ }
  if (tried !== String(v) && !editing()) { try { sessionStorage.setItem('assdca_com_maj', String(v)); } catch (e) { /* rien */ } location.replace(url); return; }
  if (!document.getElementById('maj')) {
    const b = document.createElement('div'); b.id = 'maj';
    b.style.cssText = 'position:fixed;left:50%;top:12px;transform:translateX(-50%);z-index:90;background:#1C1C68;color:#fff;border-radius:12px;padding:10px 14px;display:flex;gap:12px;align-items:center;font-size:14px;box-shadow:0 8px 24px rgba(0,0,0,.25)';
    b.innerHTML = '<span>Une nouvelle version est disponible.</span>';
    const btn = document.createElement('button'); btn.className = 'btn sm'; btn.textContent = 'Mettre à jour'; btn.onclick = () => location.replace(url);
    b.appendChild(btn); document.body.appendChild(b);
  }
}
setInterval(checkUpdate, 300000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) { checkUpdate(); if (S.data && S.loaded) autoMaj(); } });
setInterval(() => { if (S.data && S.loaded && !document.hidden) autoMaj(); }, 4 * 60000);

/* ---------- Écrans d'accueil ---------- */
function loginScreen(err) {
  const li = (i, t, d) => `<div class="li"><span class="ic">${ic(i)}</span><span><b>${t}</b><br><span class="muted">${d}</span></span></div>`;
  document.getElementById('app').innerHTML = `<div class="login"><div class="box">
    <div class="a"><img src="logo.png" alt="Logo ASSDCA"><div><h1 style="font-size:28px;font-weight:800">Communication</h1><p class="muted" style="font-size:15px">Connectez-vous avec votre compte Microsoft 365 de l'ASSDCA.</p></div>
    ${err ? `<p style="color:#B42318;font-size:14px;margin:0">${esc(err)}</p>` : ''}
    <button class="btn p" id="login" style="width:100%;max-width:340px;min-height:54px;font-size:16px">Se connecter avec Microsoft 365</button>
    <span class="muted" style="font-size:13px">Un accès manquant ? Contactez le service communication.</span><span class="muted" style="font-size:11px">version ${APP_VERSION}</span></div>
    <div class="b">${li('cal', 'Calendrier éditorial', 'Toutes les publications de l’ASSDCA, des Solidaires, des Cadets et de Geosecours au même endroit.')}${li('check', 'Approbation', 'Rien ne part sans l’accord des approbateurs de la marque.')}${li('image', 'Logos et charte', 'Les logos, couleurs et règles de l’association toujours à jour.')}${li('folder', 'Les données restent chez nous', 'Tout est enregistré dans le dossier SharePoint de l’association.')}</div>
  </div></div>`;
  document.getElementById('login').onclick = () => store.login();
}
function pendingScreen(ok) {
  document.getElementById('app').innerHTML = `<div class="login"><div class="box"><div class="a"><img src="logo.png" alt="Logo ASSDCA"><h1 style="font-size:24px">Accès en attente d'approbation</h1><p class="muted" style="font-size:15px">${ok ? `Bonjour ${esc(S.user.nom)}, votre demande d'accès à l'application communication a bien été transmise. Un administrateur doit l'approuver : vous pourrez ensuite vous connecter.` : `Bonjour ${esc(S.user.nom)}, votre compte n'a pas accès à l'application communication. Demandez l'accès au président de l'association.`}</p><button class="btn" id="lo">Se déconnecter</button></div></div></div>`;
  document.getElementById('lo').onclick = () => store.logout();
}
function fatal(msg, detail) {
  document.getElementById('app').innerHTML = `<div class="login"><div class="box"><div class="a"><img src="logo.png" alt="Logo ASSDCA"><h1 style="font-size:24px">Connexion au dossier impossible</h1><p class="muted" style="font-size:15px">${esc(msg)}</p>${detail ? `<p style="font-size:12.5px;color:#475467;background:#F2F4F7;border-radius:10px;padding:10px 12px;text-align:left;word-break:break-word;margin:0">${esc(detail)}</p>` : ''}<button class="btn p" id="retry">Réessayer</button><span class="muted" style="font-size:11px">version ${APP_VERSION}</span>${DEMO ? '' : '<button class="btn" id="lo">Se déconnecter</button>'}</div></div></div>`;
  const lo = document.getElementById('lo'); if (lo) lo.onclick = () => store.logout();
  const rt = document.getElementById('retry'); if (rt) rt.onclick = () => location.reload();
}

/* ---------- Démarrage ---------- */
async function start() {
  if (Meta.on()) Meta.catchRedirect();
  S.route = parseRoute();
  checkUpdate();
  try {
    S.user = await store.init();
    if (!S.user) { loginScreen(sessionStorage.getItem('assdca_idle') ? 'Vous avez été déconnecté après 30 minutes d\'inactivité.' : undefined); sessionStorage.removeItem('assdca_idle'); return; }
    if (!DEMO) GUARD.idle(30, () => { try { sessionStorage.setItem('assdca_idle', '1'); } catch (e) { /* rien */ } store.logout(); });
    await loadData();
    if (S.pending) return;
    if (S.route.name === 'demande' || S.route.name === 'demandes') { location.replace('#/'); S.route = parseRoute(); }
    render();
    if (S.metaMsg) toast(S.metaMsg, true);
    if (S.metaJust) { S.metaJust = false; act(async () => { try { if (!linkedPages().length) await choosePage(); if (linkedPages().length) S.metaRes = await metaSync(); } catch (e) { throw metaErr(e); } }).then(() => { if (S.metaRes != null) toast('Facebook connecté · ' + syncMsg(S.metaRes)); S.metaRes = null; }); }
    else autoMaj();
    store.listProjets().then(l => { S.projets = l; }).catch(() => { S.projets = []; });
    if (!DEMO) store.backup({ date: new Date().toISOString(), par: S.user.nom, data: S.data }).catch(() => { /* au prochain passage */ });
  } catch (e) {
    console.error(e);
    if (e && e.errorCode) { loginScreen('La connexion a échoué. Réessayez.'); return; }
    const detail = `Étape : ${S.step || 'démarrage'} · code : ${(e && (e.code || e.errorCode || e.name)) || '?'} · ${(e && (e.msg || e.message || e.errorMessage)) || String(e)}`;
    fatal(e && e.code === 403 ? 'Votre compte n\'a pas accès au dossier SharePoint de la communication. Demandez l\'accès au service communication.' : e && e.code === 404 ? 'Le dossier SharePoint indiqué dans config.js est introuvable.' : (e && e.msg) || 'Erreur inattendue.', detail);
  }
}
start();
})();
