/* Horaires : lecture du fichier Excel, chiffrement par employé, affichage.
   Utilisé par index.html (employés) et admin.html (gérant). Aucune dépendance. */
(function (g) {
  'use strict';

  /* ---------- Lecture du .xlsx / .xlsm (zip) ---------- */

  async function unzip(buf) {
    const dv = new DataView(buf), u8 = new Uint8Array(buf);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 70000); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error("Ce fichier n'est pas un fichier Excel (.xlsx ou .xlsm).");
    const n = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const files = {};
    const dec = new TextDecoder();
    for (let k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true);
      const csize = dv.getUint32(p + 20, true);
      const nameLen = dv.getUint16(p + 28, true), extra = dv.getUint16(p + 30, true), comment = dv.getUint16(p + 32, true);
      const local = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nameLen));
      files[name] = { method, csize, local };
      p += 46 + nameLen + extra + comment;
    }
    async function read(name) {
      const f = files[name];
      if (!f) return null;
      const start = f.local + 30 + dv.getUint16(f.local + 26, true) + dv.getUint16(f.local + 28, true);
      const data = u8.subarray(start, start + f.csize);
      if (f.method === 0) return dec.decode(data);
      const ds = new DecompressionStream('deflate-raw');
      const out = await new Response(new Blob([data]).stream().pipeThrough(ds)).arrayBuffer();
      return dec.decode(out);
    }
    return { names: Object.keys(files), read };
  }

  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  const unxml = s => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) =>
    e[0] === '#' ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : +e.slice(1)) : (ENT[e] ?? m));
  const attr = (tag, a) => { const m = tag.match(new RegExp('\\s' + a + '="([^"]*)"')); return m ? unxml(m[1]) : null; };

  function colIdx(ref) { let c = 0; for (const ch of ref.match(/^[A-Z]+/)[0]) c = c * 26 + ch.charCodeAt(0) - 64; return c; }
  const colName = i => { let s = ''; while (i > 0) { const r = (i - 1) % 26; s = String.fromCharCode(65 + r) + s; i = (i - 1 - r) / 26; } return s; };

  function parseStyles(xml) {
    const fontsSec = (xml.match(/<fonts[^>]*>([\s\S]*?)<\/fonts>/) || [])[1] || '';
    const fonts = (fontsSec.match(/<font>[\s\S]*?<\/font>|<font\/>|<font [\s\S]*?<\/font>/g) || []).map(f => {
      const c = f.match(/<color [^>]*\/>/);
      if (!c) return null;
      const th = attr(c[0], 'theme'), rgb = attr(c[0], 'rgb');
      if (th != null) return 't' + th;
      if (rgb) return 'r' + rgb.slice(-6).toUpperCase();
      return null;
    });
    const xfSec = (xml.match(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/) || [])[1] || '';
    const xfs = (xfSec.match(/<xf [^>]*?(\/>|>)/g) || []).map(t => +(attr(t, 'fontId') || 0));
    /* Italique : les noms en italique dans l'horaire sont les étudiants / extras */
    const ital = (fontsSec.match(/<font>[\s\S]*?<\/font>|<font\/>|<font [\s\S]*?<\/font>/g) || []).map(f => /<i\/>|<i val="(1|true)"\/>/.test(f));
    const fn = s => fonts[xfs[s] ?? 0] ?? null;
    fn.it = s => !!ital[xfs[s] ?? 0];
    return fn;
  }

  function parseShared(xml) {
    if (!xml) return [];
    return (xml.match(/<si>[\s\S]*?<\/si>/g) || []).map(si =>
      (si.match(/<t(?: [^>]*)?>([\s\S]*?)<\/t>/g) || []).map(t => unxml(t.replace(/<t(?: [^>]*)?>|<\/t>/g, ''))).join(''));
  }

  function parseSheet(xml, shared, fontOf) {
    const cells = {};
    const re = /<c ([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let m;
    while ((m = re.exec(xml))) {
      const head = m[1], body = m[2] || '';
      const r = attr(' ' + head, 'r'); if (!r) continue;
      const t = attr(' ' + head, 't'), s = +(attr(' ' + head, 's') || 0);
      let v = null;
      const vm = body.match(/<v>([\s\S]*?)<\/v>/);
      if (t === 's') v = vm ? shared[+vm[1]] : null;
      else if (t === 'inlineStr') v = (body.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || []).map(x => unxml(x.replace(/<\/?t[^>]*>/g, ''))).join('');
      else if (t === 'str') v = vm ? unxml(vm[1]) : null;
      else if (t === 'e' || t === 'b') v = null;
      else { v = vm ? parseFloat(vm[1]) : null; if (Number.isNaN(v)) v = null; }
      if (v === '' ) v = null;
      cells[r] = { v, c: fontOf(s), i: fontOf.it ? fontOf.it(s) : false };
    }
    return cells;
  }

  /* ---------- Interprétation du modèle d'horaire ---------- */

  const RAYONS = { 't4': 'Caisse', 't5': 'Charcuterie', 't9': 'Fruits & légumes', 't7': 'Crémerie', 'r7030A0': 'Traiteur', 'rED5DE3': 'Boulangerie', 'rFF66CC': 'Boulangerie' };
  const RAYON_NOMS = { caisse: 'Caisse', charcut: 'Charcuterie', charcuterie: 'Charcuterie', 'f&l': 'Fruits & légumes', cremerie: 'Crémerie', 'crémerie': 'Crémerie', traiteur: 'Traiteur', boulangerie: 'Boulangerie' };
  const CODES = { CP: 'Congé', F: 'Férié', MA: 'Maladie', CSS: 'Congé sans solde', R: 'Repos', FO: 'Formation' };
  const JOURS = ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi', 'Dimanche'];
  const MOIS = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];

  function toMinutes(v) {
    if (typeof v === 'number' && v >= 0) { const f = v % 1; return Math.round(f * 1440) % 1440; }
    if (typeof v === 'string') {
      const m = v.trim().match(/^(\d{1,2})\s*[h:.]\s*(\d{0,2})$/i);
      if (m && +m[1] < 24) return +m[1] * 60 + (+m[2] || 0);
    }
    return null;
  }

  const iso = d => d.toISOString().slice(0, 10);
  function isoWeekMonday(y, w) {
    const j4 = new Date(Date.UTC(y, 0, 4));
    const mon = new Date(j4.getTime() - ((j4.getUTCDay() + 6) % 7) * 864e5);
    return new Date(mon.getTime() + (w - 1) * 7 * 864e5);
  }
  function guessMonday(week, dayOfMonth, today) {
    const y0 = today.getFullYear();
    let best = null;
    for (const y of [y0 - 1, y0, y0 + 1]) {
      const d = isoWeekMonday(y, week);
      if (dayOfMonth && d.getUTCDate() !== dayOfMonth) continue;
      const dist = Math.abs(d - today);
      if (!best || dist < best.dist) best = { d, dist };
    }
    return best ? best.d : isoWeekMonday(y0, week);
  }

  function readWeek(name, cells, today) {
    const val = ref => cells[ref] ? cells[ref].v : null;
    const col = ref => cells[ref] ? cells[ref].c : null;
    const legend = Object.assign({}, RAYONS);
    for (let r = 1; r <= 5; r++) for (let c = 16; c <= 20; c++) {
      const ref = colName(c) + r, v = val(ref);
      if (typeof v === 'string' && col(ref)) {
        const nom = RAYON_NOMS[v.trim().toLowerCase()];
        if (nom) legend[col(ref)] = nom;
      }
    }
    const week = +name;
    const b4 = val('B4');
    const monday = guessMonday(week, typeof b4 === 'number' && b4 >= 1 && b4 <= 31 ? Math.round(b4) : null, today);
    const people = [];
    for (let r = 6; r <= 120; r++) {
      const a = val('A' + r);
      if (typeof a !== 'string') continue;
      const label = a.replace(/\s+/g, ' ').trim();
      if (!label) continue;
      if (/maladie|cong[ée]s|hors circuit|^sp$|^sa$|total|pr[ée]vision/i.test(label) || val('B' + r) === 'Lundi') break;
      if (!/[a-zà-ÿ]/i.test(label)) continue;
      const days = JOURS.map((_, i) => {
        const cs = colName(2 + i * 2), ce = colName(3 + i * 2);
        const seg = [], codes = [];
        for (const row of [r, r + 1]) {
          const s = val(cs + row), e = val(ce + row);
          const ms = toMinutes(s), me = toMinutes(e);
          if (ms != null && me != null && (typeof s === 'number' || typeof s === 'string') && me !== ms) {
            const k = col(cs + row) || col(ce + row);
            seg.push([ms, me, legend[k] || '']);
          } else {
            for (const x of [s, e]) if (typeof x === 'string' && toMinutes(x) == null && x.trim()) {
              const c = x.trim().toUpperCase();
              if (!codes.includes(c)) codes.push(c);
            }
          }
        }
        const min = seg.reduce((t, [a, b]) => t + (b > a ? b - a : b + 1440 - a), 0);
        return { d: iso(new Date(monday.getTime() + i * 864e5)), seg, codes, min };
      });
      const num = ref => { const v = val(ref); return typeof v === 'number' ? Math.round(v * 1440) : null; };
      people.push({ name: label, days, ecart: num('P' + r), solde: num('Q' + r), contrat: num('A' + (r + 2)), etu: !!(cells['A' + r] && cells['A' + r].i) });
      r += 2;
    }
    const filled = people.some(p => p.days.some(d => d.seg.length || d.codes.length));
    return { name, week, monday: iso(monday), people, filled };
  }

  async function readWorkbook(buf, today = new Date()) {
    const z = await unzip(buf);
    const wb = await z.read('xl/workbook.xml');
    if (!wb) throw new Error("Ce fichier n'est pas un classeur Excel.");
    const rels = await z.read('xl/_rels/workbook.xml.rels');
    const relMap = {};
    for (const t of rels.match(/<Relationship [^>]*>/g) || []) relMap[attr(t, 'Id')] = attr(t, 'Target');
    const shared = parseShared(await z.read('xl/sharedStrings.xml'));
    const fontOf = parseStyles((await z.read('xl/styles.xml')) || '');
    const weeks = [];
    for (const t of wb.match(/<sheet [^>]*>/g) || []) {
      const name = attr(t, 'name'), rid = attr(t, 'r:id');
      if (!/^\d{1,2}$/.test(name) || +name < 1 || +name > 53) continue;
      let target = relMap[rid]; if (!target) continue;
      target = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
      const xml = await z.read(target); if (!xml) continue;
      weeks.push(readWeek(name, parseSheet(xml, shared, fontOf), today));
    }
    weeks.sort((a, b) => a.monday < b.monday ? -1 : 1);
    return weeks;
  }

  /* ---------- Codes personnels et chiffrement ---------- */

  const te = new TextEncoder();
  const ALPHA = '23456789ABCDEFGHJKLMNPQRSTUVWXYZ';
  const cr = () => g.crypto.subtle;
  const b64 = u8 => { let s = ''; for (const b of u8) s += String.fromCharCode(b); return btoa(s); };
  const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
  const hex = u8 => Array.from(u8, b => b.toString(16).padStart(2, '0')).join('');

  /* Nom normalisé, mots triés : « MINKO'O Anelle » et « ANELLE MINKO'O » donnent la même personne */
  const normName = n => n.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().split(/\s+/).filter(Boolean).sort().join(' ');
  const normCode = c => (c || '').toUpperCase().replace(/[^A-Z0-9]/g, '').replace(/O/g, '0').replace(/I/g, '1');
  const showCode = c => c.slice(0, 4) + '-' + c.slice(4);

  async function personCode(secret, name) {
    const key = await cr().importKey('raw', te.encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
    const sig = new Uint8Array(await cr().sign('HMAC', key, te.encode('horaire:' + normName(name))));
    return Array.from(sig.slice(0, 8), b => ALPHA[b % 32]).join('');
  }

  async function idFor(code, salt) {
    const h = await cr().digest('SHA-256', new Uint8Array([...salt, ...te.encode('id:' + code)]));
    return hex(new Uint8Array(h)).slice(0, 24);
  }
  async function keyFor(code, salt, iter, usage) {
    const base = await cr().importKey('raw', te.encode(code), 'PBKDF2', false, ['deriveKey']);
    return cr().deriveKey({ name: 'PBKDF2', salt, iterations: iter, hash: 'SHA-256' }, base, { name: 'AES-GCM', length: 256 }, false, [usage]);
  }

  /* Regroupe les semaines choisies par personne et produit le fichier horaires.json */
  /* Regroupe par personne les semaines choisies, avec l'historique du solde d'heures (toutes les semaines jusqu'à la dernière choisie) */
  function groupPeople(weeks, allWeeks = weeks) {
    const byPerson = new Map();
    for (const w of weeks) for (const p of w.people) {
      const k = normName(p.name);
      if (!byPerson.has(k)) byPerson.set(k, { name: p.name, weeks: [], balance: [] });
      const e = byPerson.get(k);
      if (!e.weeks.length || w.monday > e.weeks[e.weeks.length - 1].monday) e.name = p.name;
      e.weeks.push({ week: w.week, monday: w.monday, days: p.days });
    }
    fillBalances(allWeeks);
    const last = weeks.reduce((m, w) => w.monday > m ? w.monday : m, '');
    for (const w of allWeeks.filter(w => w.monday <= last).sort((a, b) => a.monday < b.monday ? -1 : 1)) for (const p of w.people) {
      const e = byPerson.get(normName(p.name));
      if (e && p.solde != null) e.balance.push({ week: w.week, monday: w.monday, ecart: p.ecart, solde: p.solde });
    }
    return byPerson;
  }

  /* Semaine sans solde calculé dans l'Excel (fichier jamais ouvert dans Excel) : on le recalcule
     à partir du solde de la semaine d'avant. Un jour CP, férié ou maladie compte pour une journée de contrat. */
  const CREDIT = ['CP', 'F', 'MA'];
  function fillBalances(weeks) {
    const prev = new Map();
    for (const w of weeks.slice().sort((a, b) => a.monday < b.monday ? -1 : 1)) for (const p of w.people) {
      const k = normName(p.name), before = prev.get(k);
      if (p.solde == null && before != null && p.contrat > 0) {
        const jour = p.contrat === 1824 ? 456 : Math.round(p.contrat / 5);
        const fait = p.days.reduce((t, d) => t + d.min + (d.codes.some(c => CREDIT.includes(c)) ? jour : 0), 0);
        p.ecart = fait - p.contrat; p.solde = before + p.ecart; p.calcule = true;
      }
      if (p.solde != null) prev.set(k, p.solde);
    }
  }

  async function buildFile(secret, weeks, onProgress, allWeeks, revoked) {
    const rev = new Set((revoked || []).map(normName));
    const byPerson = groupPeople(weeks, allWeeks);
    const salt = g.crypto.getRandomValues(new Uint8Array(16));
    const iter = 120000;
    const entries = {};
    const codes = [];
    let i = 0;
    for (const [, p] of byPerson) {
      if (rev.has(normName(p.name))) { onProgress && onProgress(++i, byPerson.size); continue; } /* accès révoqué : pas d'entrée */
      const code = await personCode(secret, p.name);
      const key = await keyFor(code, salt, iter, 'encrypt');
      const iv = g.crypto.getRandomValues(new Uint8Array(12));
      const ct = new Uint8Array(await cr().encrypt({ name: 'AES-GCM', iv }, key, te.encode(JSON.stringify(p))));
      entries[await idFor(code, salt)] = { iv: b64(iv), ct: b64(ct) };
      codes.push({ name: p.name, code });
      onProgress && onProgress(++i, byPerson.size);
    }
    const file = {
      v: 1, updated: new Date().toISOString(), salt: b64(salt), iter,
      weeks: weeks.map(w => ({ week: w.week, monday: w.monday })), entries
    };
    /* Copie complète pour l'espace gérant, chiffrée avec la clé du gérant : il retrouve tout sans réimporter l'Excel */
    const all = (allWeeks || weeks).map(w => ({ name: w.name, week: w.week, monday: w.monday, filled: w.filled, people: w.people }));
    const akey = await keyFor('gerant:' + secret, salt, iter, 'encrypt');
    const aiv = g.crypto.getRandomValues(new Uint8Array(12));
    const packed = await gzip(te.encode(JSON.stringify({ weeks: all, revoked: [...rev] })));
    file.admin = { iv: b64(aiv), ct: b64(new Uint8Array(await cr().encrypt({ name: 'AES-GCM', iv: aiv }, akey, packed))) };
    return { file, codes };
  }

  const gzip = async u8 => new Uint8Array(await new Response(new Blob([u8]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer());
  const gunzip = async u8 => new Uint8Array(await new Response(new Blob([u8]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer());

  /* Espace gérant : relit toutes les semaines depuis le fichier en ligne, avec la clé du gérant */
  async function openAdmin(file, secret) {
    if (!file || !file.admin) return { error: 'absent' };
    try {
      const salt = unb64(file.salt);
      const key = await keyFor('gerant:' + secret, salt, file.iter, 'decrypt');
      const pt = await cr().decrypt({ name: 'AES-GCM', iv: unb64(file.admin.iv) }, key, unb64(file.admin.ct));
      const o = JSON.parse(new TextDecoder().decode(await gunzip(new Uint8Array(pt))));
      return Array.isArray(o) ? { weeks: o, revoked: [] } : { weeks: o.weeks || [], revoked: o.revoked || [] };
    } catch { return { error: 'cle' }; }
  }

  async function openFile(file, rawCode) {
    const code = normCode(rawCode);
    if (code.length !== 8) return { error: 'format' };
    const salt = unb64(file.salt);
    const e = file.entries[await idFor(code, salt)];
    if (!e) return { error: 'inconnu' };
    const key = await keyFor(code, salt, file.iter, 'decrypt');
    const pt = await cr().decrypt({ name: 'AES-GCM', iv: unb64(e.iv) }, key, unb64(e.ct));
    return { code, data: JSON.parse(new TextDecoder().decode(pt)) };
  }

  /* ---------- Affichage d'un horaire ---------- */

  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const hm = m => Math.floor(m / 60) + 'h' + String(m % 60).padStart(2, '0');
  const dur = m => m ? Math.floor(m / 60) + 'h' + (m % 60 ? String(m % 60).padStart(2, '0') : '') : '0h';
  const POLY = 'Polyvalent';
  /* Abréviations quand la bulle n'a pas la place à côté des heures */
  const RAY_SHORT = { 'Fruits & légumes': 'F&L', 'Charcuterie': 'Charcu.', 'Boulangerie': 'Boulang.', 'Crémerie': 'Crém.', 'Traiteur': 'Traiteur', 'Caisse': 'Caisse' };
  const RAY_CLASS = { 'Caisse': 'caisse', 'Charcuterie': 'charcu', 'Fruits & légumes': 'fl', 'Crémerie': 'creme', 'Traiteur': 'traiteur', 'Boulangerie': 'boul' };
  const localISO = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  const dayLabel = s => { const [y, m, d] = s.split('-').map(Number); return d + ' ' + MOIS[m - 1]; };
  const weekRange = monday => {
    const [y, m, d] = monday.split('-').map(Number);
    const end = new Date(Date.UTC(y, m - 1, d + 6));
    return 'du ' + dayLabel(monday) + ' au ' + dayLabel(iso(end));
  };

  /* Choisit la semaine à montrer d'abord : celle d'aujourd'hui, sinon la prochaine, sinon la dernière */
  function pickWeek(weeks, today = localISO(new Date())) {
    let idx = weeks.findIndex(w => w.days[0].d <= today && today <= w.days[6].d);
    if (idx < 0) idx = weeks.findIndex(w => w.days[0].d > today);
    if (idx < 0) idx = weeks.length - 1;
    return idx;
  }

  function weekHTML(w, today = localISO(new Date())) {
    const total = w.days.reduce((t, d) => t + d.min, 0);
    const days = w.days.map((d, i) => {
      const isToday = d.d === today, past = d.d < today;
      const codes = d.codes.map(c => `<span class="code">${esc(CODES[c] || c)}</span>`).join('');
      /* Chaque plage porte son propre rayon : une journée à moitié en couleur se lit d'un coup d'œil */
      /* Plages consécutives au même rayon : une seule bulle pour le groupe */
      const groups = [];
      for (const [a, b, r] of d.seg) {
        const g = groups[groups.length - 1];
        if (g && g.r === r) g.t.push([a, b]); else groups.push({ r, t: [[a, b]] });
      }
      const segs = groups.map(({ r, t }) => {
        const k = RAY_CLASS[r] || 'poly';
        const times = t.map(([a, b]) => `<span class="t">${hm(a)} – ${hm(b)}</span>`).join('');
        return `<div class="seg s-${k}${t.length > 1 ? ' multi' : ''}"><span class="ts">${times}</span>${r ? `<span class="ray ${k}" data-s="${esc(RAY_SHORT[r] || r)}">${esc(r)}</span>` : ''}</div>`;
      }).join('');
      const body = segs || codes ? segs + (codes ? `<div class="codes">${codes}</div>` : '') : '<div class="off">Repos</div>';
      return `<li class="day${isToday ? ' today' : ''}${past ? ' past' : ''}${!d.seg.length ? ' free' : ''}" data-d="${d.d}">
        <div class="dh"><span class="dn">${JOURS[i].slice(0, 3)}</span><span class="dd">${+d.d.slice(8)}</span></div>
        <div class="db">${isToday ? '<span class="now">Aujourd’hui</span>' : ''}${body}${d.min ? `<span class="dm">${dur(d.min)} de travail</span>` : ''}</div></li>`;
    }).join('');
    return `<div class="wk-sum"><span>Semaine ${esc(w.week)}, ${weekRange(w.days[0].d)}</span><strong>${dur(total)}</strong></div><ol class="days">${days}</ol>`;
  }

  const sdur = m => (m > 0 ? '+' : m < 0 ? '−' : '') + dur(Math.abs(m));

  /* Solde d'heures : chiffre de la semaine affichée et évolution */
  function balanceHTML(balance, monday, open = true) {
    if (!balance || !balance.length) return '';
    const hist = balance.filter(b => b.monday <= monday);
    const cur = hist[hist.length - 1];
    if (!cur || cur.monday !== monday) return '';
    const max = Math.max(60, ...hist.map(b => Math.abs(b.solde)));
    const anyNeg = hist.some(b => b.solde < 0), anyPos = hist.some(b => b.solde > 0);
    const bars = hist.map(b => {
      const h = Math.abs(b.solde) / max * 100;
      return `<span class="bc${b === cur ? ' cur' : ''}" title="Semaine ${esc(b.week)} : ${sdur(b.solde)}"><i class="${b.solde < 0 ? 'neg' : 'pos'}" style="--h:${h.toFixed(1)}%"></i></span>`;
    }).join('');
    const rows = hist.slice(-6).reverse().map(b =>
      `<tr><td>Semaine ${esc(b.week)}</td><td class="${b.ecart < 0 ? 'mn' : ''}">${b.ecart == null ? '' : sdur(b.ecart)}</td><td class="${b.solde < 0 ? 'mn' : ''}"><b>${sdur(b.solde)}</b></td></tr>`).join('');
    const word = cur.solde > 0 ? 'heures en plus' : cur.solde < 0 ? 'heures en moins' : 'à jour';
    return `<div class="bal${open ? ' open' : ''}" role="button" tabindex="0" aria-expanded="${!!open}" data-bal>
      <div class="bal-top"><div><span class="bl">Ton solde d’heures fin de semaine ${esc(cur.week)}</span>
        <strong class="bv ${cur.solde < 0 ? 'mn' : ''}">${sdur(cur.solde)}</strong><span class="bw">${word}</span></div>
        ${cur.ecart != null ? `<div class="be"><span class="bl">Cette semaine</span><strong class="${cur.ecart < 0 ? 'mn' : ''}">${sdur(cur.ecart)}</strong></div>` : ''}</div>
      <div class="bal-more">${hist.length > 1 ? `<div class="chart${anyNeg && anyPos ? ' both' : anyNeg ? ' negonly' : ''}" role="img" aria-label="Évolution du solde sur ${hist.length} semaines">${bars}</div>
      <div class="cx"><span>Sem. ${esc(hist[0].week)}</span><span>Sem. ${esc(cur.week)}</span></div>` : ''}
      <table class="bt"><thead><tr><th>Semaine</th><th>Écart</th><th>Solde</th></tr></thead><tbody>${rows}</tbody></table></div>
      <span class="bal-tog">${open ? 'Masquer le détail' : 'Voir le détail'}</span>
    </div>`;
  }

  /* Horaire d'une semaine en texte simple, pour un mail */
  function weekText(w, balance) {
    const lines = w.days.map((d, i) => {
      const segs = d.seg.map(([a, b, r]) => hm(a) + '-' + hm(b) + (r ? ' (' + r + ')' : '')).join(' et ');
      const rays = '';
      const codes = d.codes.map(c => CODES[c] || c).join(', ');
      const txt = [segs + (rays ? ' (' + rays + ')' : ''), codes].filter(Boolean).join(' ; ') || 'repos';
      return JOURS[i] + ' ' + dayLabel(d.d) + ' : ' + txt;
    });
    const total = w.days.reduce((t, d) => t + d.min, 0);
    const b = (balance || []).find(x => x.monday === w.days[0].d);
    return lines.join('\n') + '\n\nTotal de la semaine : ' + dur(total) +
      (b ? '\nSolde d’heures fin de semaine : ' + sdur(b.solde) + (b.ecart != null ? ' (cette semaine : ' + sdur(b.ecart) + ')' : '') : '');
  }

  /* Prochain service à venir (aujourd'hui s'il n'est pas fini, sinon le suivant) */
  function nextShift(weeks, now = new Date()) {
    const today = localISO(now), nowMin = now.getHours() * 60 + now.getMinutes();
    const tomorrow = localISO(new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1));
    const days = weeks.flatMap(w => w.days.map((d, i) => ({ ...d, i }))).sort((a, b) => a.d < b.d ? -1 : 1);
    const d = days.find(d => d.seg.length && (d.d > today || (d.d === today && Math.max(...d.seg.map(s => s[1])) > nowMin)));
    if (!d) return null;
    const when = d.d === today ? 'Aujourd’hui' : d.d === tomorrow ? 'Demain' : JOURS[d.i] + ' ' + dayLabel(d.d);
    return { when, segs: d.seg.map(([a, b, r]) => [hm(a) + ' – ' + hm(b), r]), min: d.min };
  }

  function nextHTML(weeks, now) {
    const n = nextShift(weeks, now);
    if (!n) return '<span class="nl">Prochain service</span><p class="nn">Aucun autre service publié pour l’instant.</p>';
    return `<span class="nl">Prochain service</span><strong class="nw">${esc(n.when)}</strong>
      <div class="nt">${n.segs.map(([t, r], i) => `<div class="nseg"><span>${t}</span>${r && (n.segs[i + 1] || [])[1] !== r ? `<span class="ray ${RAY_CLASS[r] || ''}" data-s="${esc(RAY_SHORT[r] || r)}">${esc(r)}</span>` : ''}</div>`).join('')}</div>
      <div class="nr"><span class="nd">${dur(n.min)} de travail</span></div>`;
  }

  /* Mail HTML de l'horaire d'une semaine (styles en ligne, lisible dans toutes les messageries) */
  const RAY_COLOR = { 'Caisse': '#2f63c4', 'Charcuterie': '#d0641a', 'Fruits & légumes': '#3f9a2e', 'Crémerie': '#b88400', 'Traiteur': '#7a35b0', 'Boulangerie': '#c8389f' };
  function mailHTML(w, balance, { fn, link, code }) {
    const F = 'font-family:Inter,Segoe UI,Helvetica,Arial,sans-serif;';
    const total = w.days.reduce((t, d) => t + d.min, 0);
    const b = (balance || []).find(x => x.monday === w.days[0].d);
    const rows = w.days.map((d, i) => {
      const segs = d.seg.map(([a, z, r]) => `<div style="border-left:4px solid ${RAY_COLOR[r] || '#9aa5ae'};padding:2px 0 2px 8px;margin:3px 0">${hm(a)} – ${hm(z)}${r ? ` <span style="display:inline-block;padding:1px 8px;border-radius:999px;background:${RAY_COLOR[r]};color:#fff;font-size:12px;font-weight:700;vertical-align:1px">${esc(r)}</span>` : ''}</div>`).join('');
      const rays = '';
      const codes = d.codes.map(c => esc(CODES[c] || c)).join(', ');
      const what = segs ? `<div style="font-size:16px;font-weight:700;color:#101714">${segs}</div>${rays}${codes ? `<div style="color:#66706b">${codes}</div>` : ''}`
        : `<div style="font-size:15px;color:#66706b">${codes || 'Repos'}</div>`;
      return `<tr><td style="${F}padding:12px 0;border-top:1px solid #e3e8e5;width:70px;vertical-align:top">
          <div style="font-size:12px;font-weight:700;color:#66706b;text-transform:uppercase">${JOURS[i].slice(0, 3)}</div>
          <div style="font-size:20px;font-weight:800;color:#101714">${+d.d.slice(8)}</div></td>
        <td style="${F}padding:12px 0;border-top:1px solid #e3e8e5;vertical-align:top">${what}</td>
        <td style="${F}padding:12px 0;border-top:1px solid #e3e8e5;text-align:right;vertical-align:top;color:#66706b;font-weight:700;white-space:nowrap">${d.min ? dur(d.min) : ''}</td></tr>`;
    }).join('');
    const sol = b ? `<tr><td colspan="3" style="${F}padding:14px 16px;background:#eef6f1;border-radius:14px">
        <span style="color:#66706b;font-size:13px">Ton solde d’heures</span><br>
        <span style="font-size:24px;font-weight:800;color:${b.solde < 0 ? '#d42a1e' : '#0a7a3e'}">${sdur(b.solde)}</span>
        ${b.ecart != null ? `<span style="color:#66706b;font-size:14px">&nbsp; (cette semaine : ${sdur(b.ecart)})</span>` : ''}</td></tr>` : '';
    return `<div style="background:#f3f5f4;padding:24px 12px">
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:20px;overflow:hidden">
    <tr><td style="${F}background:#0a7a3e;color:#ffffff;padding:22px 24px">
      <div style="font-size:14px;opacity:.85">Semaine ${esc(w.week)}, ${weekRange(w.days[0].d)}</div>
      <div style="font-size:24px;font-weight:800;margin-top:2px">Bonjour ${esc(fn)}, ton horaire est prêt</div></td></tr>
    <tr><td style="padding:8px 24px 4px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0">${rows}
      <tr><td colspan="2" style="${F}padding:12px 0;border-top:2px solid #101714;font-weight:700">Total de la semaine</td>
        <td style="${F}padding:12px 0;border-top:2px solid #101714;text-align:right;font-weight:800">${dur(total)}</td></tr>
      ${sol}</table></td></tr>
    <tr><td style="${F}padding:18px 24px 24px">
      ${link ? `<a href="${esc(link)}" style="display:inline-block;background:#0a7a3e;color:#ffffff;text-decoration:none;font-weight:700;padding:12px 20px;border-radius:12px">Voir toutes mes semaines</a>` : ''}
      <p style="color:#66706b;font-size:13px;margin:14px 0 0">Ton code personnel : <b style="color:#101714;letter-spacing:.06em">${esc(showCode(code))}</b>. Ne le partage pas.</p></td></tr>
  </table></div>`;
  }

  /* Image PNG de l'horaire d'une semaine, à partager (crèche, famille…). Sans les notes perso. */
  async function weekImage(w, name) {
    const W = 1080, PAD = 64, HEAD = 230, FOOT = 24, LINE = 50;
    const rowH = d => Math.max(118, 46 + Math.max(1, d.seg.length + (d.codes.length && d.seg.length ? 1 : 0)) * LINE);
    const H_ = HEAD + w.days.reduce((t, d) => t + rowH(d), 0) + FOOT;
    const c = g.document.createElement('canvas'); c.width = W; c.height = H_;
    const x = c.getContext('2d');
    try { await g.document.fonts.ready; } catch {}
    const F = (wt, sz) => `${wt} ${sz}px "Plus Jakarta Sans", Inter, "Segoe UI", Roboto, Helvetica, Arial, sans-serif`;
    x.fillStyle = '#ffffff'; x.fillRect(0, 0, W, H_);
    x.fillStyle = '#0a7a3e'; x.fillRect(0, 0, W, HEAD);
    x.fillStyle = '#ffffff'; x.font = F(800, 52); x.textBaseline = 'alphabetic';
    x.fillText('Horaire de ' + name, PAD, 108, W - 2 * PAD);
    x.font = F(500, 32); x.fillStyle = 'rgba(255,255,255,.88)';
    const yr = w.days[6].d.slice(0, 4);
    x.fillText('Semaine ' + w.week + ', ' + weekRange(w.days[0].d) + ' ' + yr, PAD, 166, W - 2 * PAD);
    let y = HEAD, total = 0;
    w.days.forEach((d, i) => {
      const h = rowH(d); total += d.min || 0;
      if (i % 2) { x.fillStyle = '#f4f7f5'; x.fillRect(0, y, W, h); }
      x.fillStyle = '#16211b'; x.font = F(800, 36);
      x.fillText(JOURS[i], PAD, y + 62);
      const dt = new Date(d.d + 'T12:00:00');
      x.fillStyle = '#6b7a72'; x.font = F(500, 28);
      x.fillText(dt.toLocaleDateString('fr-BE', { day: 'numeric', month: 'long' }), PAD, y + 98);
      const X = 400; let ly = y + 62;
      x.font = F(700, 38); x.fillStyle = '#16211b';
      for (const [a, b] of d.seg) { x.fillText(hm(a) + ' – ' + hm(b), X, ly); ly += LINE; }
      const codes = d.codes.map(k => CODES[k] || k).join(', ');
      if (codes) { x.font = F(700, 34); x.fillStyle = '#b8560f'; x.fillText(codes, X, ly); ly += LINE; }
      if (!d.seg.length && !codes) { x.font = F(600, 36); x.fillStyle = '#9aa5ae'; x.fillText('Repos', X, y + 62); }
      y += h;
      x.fillStyle = '#e3e9e5'; x.fillRect(PAD, y - 2, W - 2 * PAD, 2);
    });
    return new Promise(r => c.toBlob(r, 'image/png'));
  }

  /* ---------- Document réservé à quelques personnes (Info F&L) ----------
     Le document est chiffré avec une clé aléatoire ; cette clé est rangée une fois
     pour chaque personne autorisée, sous son code. Les autres ne peuvent ni l'ouvrir
     ni savoir qui y a accès. */
  async function sealDoc(secret, names, bytes, meta) {
    const salt = g.crypto.getRandomValues(new Uint8Array(16)), iter = 120000;
    const raw = g.crypto.getRandomValues(new Uint8Array(32));
    const ck = await cr().importKey('raw', raw, 'AES-GCM', false, ['encrypt']);
    const iv = g.crypto.getRandomValues(new Uint8Array(12));
    const body = te.encode(JSON.stringify({ ...meta, data: b64chunks(bytes) }));
    const ct = new Uint8Array(await cr().encrypt({ name: 'AES-GCM', iv }, ck, body));
    const keys = {};
    for (const n of names) {
      const code = await personCode(secret, n);
      const k = await keyFor(code, salt, iter, 'encrypt');
      const kiv = g.crypto.getRandomValues(new Uint8Array(12));
      keys[await idFor(code, salt)] = { iv: b64(kiv), ct: b64(new Uint8Array(await cr().encrypt({ name: 'AES-GCM', iv: kiv }, k, raw))) };
    }
    return { v: 1, updated: new Date().toISOString(), salt: b64(salt), iter, iv: b64(iv), ct: b64chunks(ct), keys };
  }
  const b64chunks = u8 => { let s = ''; for (let i = 0; i < u8.length; i += 8192) s += String.fromCharCode(...u8.subarray(i, i + 8192)); return btoa(s); };
  async function canOpenDoc(file, rawCode) {
    const code = normCode(rawCode);
    return !!(file && file.keys && file.keys[await idFor(code, unb64(file.salt))]);
  }
  async function openDoc(file, rawCode) {
    const code = normCode(rawCode), salt = unb64(file.salt);
    const e = file.keys[await idFor(code, salt)];
    if (!e) return null;
    const k = await keyFor(code, salt, file.iter, 'decrypt');
    const raw = new Uint8Array(await cr().decrypt({ name: 'AES-GCM', iv: unb64(e.iv) }, k, unb64(e.ct)));
    const ck = await cr().importKey('raw', raw, 'AES-GCM', false, ['decrypt']);
    const pt = await cr().decrypt({ name: 'AES-GCM', iv: unb64(file.iv) }, ck, unb64(file.ct));
    const d = JSON.parse(new TextDecoder().decode(pt));
    return { ...d, bytes: unb64(d.data), data: undefined };
  }

  const api = { sealDoc, canOpenDoc, openDoc, weekImage, openAdmin, mailHTML, nextShift, nextHTML, weekText, groupPeople, balanceHTML, sdur, readWorkbook, buildFile, openFile, personCode, normCode, showCode, normName, weekHTML, pickWeek, weekRange, esc, dur, localISO };
  g.Horaires = api;
  if (typeof module !== 'undefined') module.exports = api;
})(globalThis);
