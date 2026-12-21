/* The holiday reader: turns a booking email, PDF or photo into holiday details, on this device (nothing is sent anywhere).
   Loaded by holiday.js the first time you read something. Photos use Tesseract (vendor/ocr), PDFs use PDF.js (vendor/pdf).
   It is a best guess: the form shows everything it found so you can check and correct it. */
(() => {
  const abs = p => new URL(p, location.href).href;
  const pad = n => String(n).padStart(2, '0');
  const MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12 };
  const MON_RE = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';

  /* ---------- getting the text out of a file ---------- */
  function loadScript(src) { return new Promise((ok, no) => { if (window.Tesseract) return ok(); const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('ocr')); document.head.appendChild(s); }); }
  async function ocr(img, prog) {
    await loadScript('vendor/ocr/tesseract.min.js');
    const w = await window.Tesseract.createWorker('eng', 1, { workerPath: abs('vendor/ocr/worker.min.js'), corePath: abs('vendor/ocr/core'), langPath: abs('vendor/ocr/lang'), workerBlobURL: false, gzip: true,
      logger: m => { if (prog && m.status === 'recognizing text') prog(Math.round(m.progress * 100)); } });
    try { const r = await w.recognize(img); return r.data.text || ''; } finally { w.terminate(); }
  }
  async function imageText(blob, prog) { // drawn on a canvas first, so any format the browser can show works (and big photos are scaled)
    const url = URL.createObjectURL(blob);
    try {
      const im = await new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = no; i.src = url; });
      const k = Math.min(1, 2600 / Math.max(im.naturalWidth, im.naturalHeight)), c = document.createElement('canvas');
      c.width = Math.round(im.naturalWidth * k); c.height = Math.round(im.naturalHeight * k);
      const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(im, 0, 0, c.width, c.height);
      return await ocr(c, prog);
    } finally { URL.revokeObjectURL(url); }
  }
  let pdfjs = null;
  async function pdfText(buf, prog) {
    if (!pdfjs) { pdfjs = await import(abs('vendor/pdf/pdf.min.mjs')); pdfjs.GlobalWorkerOptions.workerSrc = abs('vendor/pdf/pdf.worker.min.mjs'); }
    const doc = await pdfjs.getDocument({ data: new Uint8Array(buf), isEvalSupported: false }).promise;
    let out = '';
    for (let p = 1; p <= Math.min(doc.numPages, 30); p++) {
      const pg = await doc.getPage(p), tc = await pg.getTextContent();
      out += tc.items.map(it => (it.str || '') + (it.hasEOL ? '\n' : ' ')).join('') + '\n';
      if (prog) prog(Math.round(p / doc.numPages * 100));
    }
    if (out.replace(/\s/g, '').length > 40) return out;
    out = ''; // a scanned PDF: read the pictures of its first pages
    for (let p = 1; p <= Math.min(doc.numPages, 3); p++) {
      const pg = await doc.getPage(p), vp = pg.getViewport({ scale: 2 }), c = document.createElement('canvas');
      c.width = vp.width; c.height = vp.height; await pg.render({ canvasContext: c.getContext('2d'), viewport: vp, canvas: c }).promise;
      out += await ocr(c, prog) + '\n';
    }
    return out;
  }
  function htmlText(html) {
    const d = new DOMParser().parseFromString(html, 'text/html');
    d.querySelectorAll('script,style,head').forEach(x => x.remove());
    d.querySelectorAll('br').forEach(x => x.replaceWith('\n'));
    d.querySelectorAll('p,div,tr,li,h1,h2,h3,h4,h5,h6,table,section,article,header,footer').forEach(x => { x.prepend('\n'); x.append('\n'); });
    d.querySelectorAll('td,th').forEach(x => x.append('  '));
    return (d.body ? d.body.textContent : d.textContent || '').replace(/\u00a0/g, ' ');
  }
  // .eml (a saved email): its text, plus any PDF or picture attached to it
  const qp = s => s.replace(/=\r?\n/g, '').replace(/(=[0-9A-F]{2})+/gi, m => { try { return new TextDecoder('utf-8').decode(new Uint8Array(m.slice(1).split('=').map(h => parseInt(h, 16)))); } catch { return m; } });
  const b64 = s => { const b = atob(s.replace(/[^A-Za-z0-9+/=]/g, '')); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; };
  function mimeParts(raw, out) {
    const i = raw.search(/\r?\n\r?\n/), head = i < 0 ? raw : raw.slice(0, i), body = i < 0 ? '' : raw.slice(i).replace(/^\r?\n\r?\n/, '');
    const h = head.replace(/\r?\n[ \t]+/g, ' '), get = n => { const m = new RegExp('^' + n + ':\\s*(.*)$', 'im').exec(h); return m ? m[1] : ''; };
    const ct = get('Content-Type') || 'text/plain', enc = get('Content-Transfer-Encoding').toLowerCase().trim(), bd = /boundary="?([^";]+)"?/i.exec(ct);
    if (/^multipart\//i.test(ct) && bd) { for (const part of body.split('--' + bd[1]).slice(1)) if (!/^--/.test(part)) mimeParts(part.replace(/^\r?\n/, ''), out); return; }
    const type = ct.split(';')[0].trim().toLowerCase(), cs = (/charset="?([^";]+)"?/i.exec(ct) || [])[1] || 'utf-8';
    if (type.startsWith('text/')) {
      let t = body; if (enc === 'base64') { try { t = new TextDecoder(cs).decode(b64(body)); } catch { t = ''; } } else if (enc === 'quoted-printable') t = qp(body);
      out.push({ type, text: type === 'text/html' ? htmlText(t) : t });
    } else if (enc === 'base64' && (type === 'application/pdf' || type.startsWith('image/'))) out.push({ type, bytes: b64(body) });
  }
  async function emlText(raw, prog) {
    const parts = []; mimeParts(raw, parts);
    const plain = parts.filter(p => p.type === 'text/plain'), html = parts.filter(p => p.type === 'text/html');
    let t = (html.length ? html : plain).map(p => p.text).join('\n');
    const subj = /^Subject:\s*(.*)$/im.exec(raw), from = /^From:\s*(.*)$/im.exec(raw);
    t = [(from ? 'From: ' + from[1] : ''), (subj ? 'Subject: ' + subj[1] : ''), t].join('\n');
    for (const p of parts) if (p.bytes) { try { t += '\n' + (p.type === 'application/pdf' ? await pdfText(p.bytes.buffer, prog) : await imageText(new Blob([p.bytes], { type: p.type }), prog)); } catch {} }
    return t;
  }
  async function fileText(f, prog) {
    const n = (f.name || '').toLowerCase(), type = f.type || '';
    if (/\.msg$/.test(n)) throw new Error('msg');
    if (type === 'application/pdf' || /\.pdf$/.test(n)) return pdfText(await f.arrayBuffer(), prog);
    if (type.startsWith('image/') || /\.(jpe?g|png|webp|gif|bmp|heic|heif)$/.test(n)) return imageText(f, prog);
    const raw = await f.text();
    if (/\.eml$/.test(n) || type === 'message/rfc822' || /^(Received|From|MIME-Version|Return-Path):/im.test(raw.slice(0, 2000))) return emlText(raw, prog);
    if (/\.html?$/.test(n) || /<html|<body|<table/i.test(raw.slice(0, 3000))) return htmlText(raw);
    return raw;
  }

  /* ---------- finding things in the text ---------- */
  const AIRLINES = { BA: 'British Airways', BAW: 'British Airways', U2: 'easyJet', EZY: 'easyJet', EJU: 'easyJet', EZS: 'easyJet', FR: 'Ryanair', RYR: 'Ryanair', RK: 'Ryanair', LS: 'Jet2', EXS: 'Jet2', BY: 'TUI', TOM: 'TUI', VS: 'Virgin Atlantic', VIR: 'Virgin Atlantic',
    EI: 'Aer Lingus', W6: 'Wizz Air', W9: 'Wizz Air', WZZ: 'Wizz Air', LM: 'Loganair', EW: 'Eurowings', HV: 'Transavia', VY: 'Vueling', V7: 'Volotea', IB: 'Iberia', I2: 'Iberia Express', UX: 'Air Europa', NT: 'Binter', TP: 'TAP Air Portugal', KL: 'KLM', AF: 'Air France',
    LH: 'Lufthansa', LX: 'Swiss', OS: 'Austrian', SN: 'Brussels Airlines', SK: 'SAS', AY: 'Finnair', DY: 'Norwegian', D8: 'Norwegian', TK: 'Turkish Airlines', PC: 'Pegasus', XQ: 'SunExpress', A3: 'Aegean', AZ: 'ITA Airways', KM: 'KM Malta Airlines', FI: 'Icelandair',
    OU: 'Croatia Airlines', LO: 'LOT', BT: 'airBaltic', EK: 'Emirates', QR: 'Qatar Airways', EY: 'Etihad', WY: 'Oman Air', GF: 'Gulf Air', MS: 'EgyptAir', AT: 'Royal Air Maroc', AA: 'American Airlines', DL: 'Delta', UA: 'United', B6: 'JetBlue', AC: 'Air Canada', WS: 'WestJet',
    SQ: 'Singapore Airlines', CX: 'Cathay Pacific', MH: 'Malaysia Airlines', TG: 'Thai Airways', AI: 'Air India', QF: 'Qantas', NZ: 'Air New Zealand', ET: 'Ethiopian', KQ: 'Kenya Airways', BW: 'Caribbean Airlines', T3: 'Eastern Airways', '2L': 'Helvetic' };
  const AIRPORTS = { LGW: 'London Gatwick|Gatwick', LHR: 'London Heathrow|Heathrow', STN: 'London Stansted|Stansted', LTN: 'London Luton|Luton', LCY: 'London City', SEN: 'London Southend|Southend', MAN: 'Manchester', BHX: 'Birmingham', BRS: 'Bristol', SOU: 'Southampton', BOH: 'Bournemouth',
    EXT: 'Exeter', CWL: 'Cardiff', NQY: 'Newquay', EMA: 'East Midlands', LBA: 'Leeds Bradford|Leeds', LPL: 'Liverpool', NCL: 'Newcastle', MME: 'Teesside', DSA: 'Doncaster', HUY: 'Humberside', NWI: 'Norwich', EDI: 'Edinburgh', GLA: 'Glasgow', PIK: 'Glasgow Prestwick|Prestwick', ABZ: 'Aberdeen',
    INV: 'Inverness', BFS: 'Belfast International', BHD: 'Belfast City', JER: 'Jersey', GCI: 'Guernsey', IOM: 'Isle of Man', DUB: 'Dublin', ORK: 'Cork', SNN: 'Shannon', PMI: 'Palma|Majorca|Mallorca', IBZ: 'Ibiza', MAH: 'Menorca|Mahon', AGP: 'Malaga', ALC: 'Alicante', MJV: 'Murcia', RMU: 'Murcia International|Corvera',
    LEI: 'Almeria', GRX: 'Granada', SVQ: 'Seville', XRY: 'Jerez', BCN: 'Barcelona', REU: 'Reus', GRO: 'Girona', VLC: 'Valencia', MAD: 'Madrid', BIO: 'Bilbao', SCQ: 'Santiago de Compostela', TFS: 'Tenerife South', TFN: 'Tenerife North', LPA: 'Gran Canaria|Las Palmas', ACE: 'Lanzarote|Arrecife',
    FUE: 'Fuerteventura', SPC: 'La Palma', FAO: 'Faro', LIS: 'Lisbon', OPO: 'Porto', FNC: 'Funchal|Madeira', PDL: 'Ponta Delgada|Azores', CDG: 'Paris Charles de Gaulle|Paris CDG|Charles de Gaulle', ORY: 'Paris Orly|Orly', NCE: 'Nice', MRS: 'Marseille', LYS: 'Lyon', GNB: 'Grenoble', CMF: 'Chambery',
    TLS: 'Toulouse', BOD: 'Bordeaux', EGC: 'Bergerac', LRH: 'La Rochelle', NTE: 'Nantes', GVA: 'Geneva', ZRH: 'Zurich', BSL: 'Basel', SZG: 'Salzburg', INN: 'Innsbruck', VIE: 'Vienna', AMS: 'Amsterdam|Schiphol', BRU: 'Brussels', CRL: 'Brussels Charleroi|Charleroi', BER: 'Berlin', MUC: 'Munich',
    FRA: 'Frankfurt', DUS: 'Dusseldorf', HAM: 'Hamburg', CGN: 'Cologne', CPH: 'Copenhagen', OSL: 'Oslo', ARN: 'Stockholm Arlanda|Stockholm', HEL: 'Helsinki', KEF: 'Reykjavik|Keflavik', RVN: 'Rovaniemi', PRG: 'Prague', KRK: 'Krakow', WAW: 'Warsaw', GDN: 'Gdansk', BUD: 'Budapest',
    FCO: 'Rome Fiumicino|Rome|Fiumicino', CIA: 'Rome Ciampino|Ciampino', MXP: 'Milan Malpensa|Malpensa', LIN: 'Milan Linate|Linate', BGY: 'Milan Bergamo|Bergamo', VCE: 'Venice', TSF: 'Treviso', VRN: 'Verona', PSA: 'Pisa', FLR: 'Florence', BLQ: 'Bologna', NAP: 'Naples', BRI: 'Bari', BDS: 'Brindisi',
    CTA: 'Catania', PMO: 'Palermo', CAG: 'Cagliari', OLB: 'Olbia', AHO: 'Alghero', MLA: 'Malta|Luqa', DBV: 'Dubrovnik', SPU: 'Split', PUY: 'Pula', ZAD: 'Zadar', TIV: 'Tivat', TIA: 'Tirana', ATH: 'Athens', HER: 'Heraklion|Crete', CHQ: 'Chania', RHO: 'Rhodes', CFU: 'Corfu', KGS: 'Kos',
    ZTH: 'Zante|Zakynthos', EFL: 'Kefalonia|Cephalonia', JMK: 'Mykonos', JTR: 'Santorini|Thira', SKG: 'Thessaloniki', PVK: 'Preveza', SMI: 'Samos', LCA: 'Larnaca', PFO: 'Paphos', DLM: 'Dalaman', AYT: 'Antalya', BJV: 'Bodrum', ADB: 'Izmir', IST: 'Istanbul', SAW: 'Istanbul Sabiha Gokcen|Sabiha Gokcen',
    RAK: 'Marrakech|Marrakesh', AGA: 'Agadir', TUN: 'Tunis', NBE: 'Enfidha', MIR: 'Monastir', SSH: 'Sharm el Sheikh|Sharm', HRG: 'Hurghada', RMF: 'Marsa Alam', DXB: 'Dubai', AUH: 'Abu Dhabi', DOH: 'Doha', MCT: 'Muscat', MLE: 'Male|Maldives', CMB: 'Colombo', BKK: 'Bangkok', HKT: 'Phuket', SIN: 'Singapore',
    JFK: 'New York JFK|JFK|New York', EWR: 'Newark', BOS: 'Boston', MCO: 'Orlando', MIA: 'Miami', TPA: 'Tampa', FLL: 'Fort Lauderdale', LAS: 'Las Vegas', LAX: 'Los Angeles', SFO: 'San Francisco', YYZ: 'Toronto', YVR: 'Vancouver', CUN: 'Cancun', PUJ: 'Punta Cana', MBJ: 'Montego Bay', BGI: 'Barbados',
    ANU: 'Antigua', UVF: 'St Lucia', CPT: 'Cape Town', JNB: 'Johannesburg', MRU: 'Mauritius', SEZ: 'Seychelles' };
  const APT_NAME = {}; for (const [c, n] of Object.entries(AIRPORTS)) for (const x of n.split('|')) APT_NAME[x.toLowerCase()] = c;
  const APT_RE = new RegExp('\\b(' + Object.keys(APT_NAME).sort((a, b) => b.length - a.length).map(x => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|') + ')\\b', 'gi');
  const CITY = c => (AIRPORTS[c] || '').split('|')[0];
  const COMPANIES = { travel: ['TUI', 'Jet2holidays', 'easyJet holidays', 'British Airways Holidays', 'Virgin Holidays', 'loveholidays', 'On the Beach', 'lastminute.com', 'Expedia', 'Booking.com', 'Hotels.com', 'Airbnb', 'Vrbo', 'Trip.com', 'Agoda', 'Kuoni', 'Hays Travel', 'Trailfinders', 'Travel Republic', 'Barrhead Travel', 'Thomas Cook', 'Sunvil', 'Saga', 'Iglu Cruise', 'Cruise Nation', 'Planet Cruise', 'Cruise1st'],
    air: ['Jet2', 'easyJet', 'Ryanair', 'British Airways', 'Virgin Atlantic', 'Aer Lingus', 'Wizz Air', 'Loganair', 'Emirates', 'Qatar Airways', 'Vueling', 'Iberia', 'KLM', 'Lufthansa', 'Turkish Airlines'],
    cruise: ['P&O Cruises', 'Royal Caribbean', 'MSC Cruises', 'Celebrity Cruises', 'Princess Cruises', 'Cunard', 'Carnival', 'Norwegian Cruise Line', 'Virgin Voyages', 'Fred. Olsen', 'Fred Olsen', 'Marella Cruises', 'Holland America', 'Costa Cruises', 'Ambassador Cruise Line', 'Viking', 'Disney Cruise Line', 'Seabourn', 'Oceania Cruises', 'Azamara', 'Silversea', 'Saga Cruises'],
    park: ['Holiday Extras', 'APH', 'Purple Parking', 'Airparks', 'Looking4Parking', 'SkyParkSecure', 'NCP', 'Simply Parking', 'Paypark'],
    exc: ['Viator', 'GetYourGuide', 'Klook', 'Tiqets', 'Musement', 'Civitatis', 'Attraction World'],
    xfer: ['Holiday Taxis', 'Hoppa', 'Suntransfers', 'Welcome Pickups', 'Shuttle Direct', 'HolidayTransfers', 'Resorthoppa', 'Transfeero', 'Blacklane'],
    car: ['Hertz', 'Avis', 'Europcar', 'Enterprise', 'Sixt', 'Goldcar', 'Record Go', 'Centauro', 'Rentalcars.com', 'Zest Car Rental'] };
  const coRe = n => new RegExp('(^|[^A-Za-z])' + n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s*') + '(?![A-Za-z])', 'i');
  function findCompany(text, kinds) { // the one mentioned first wins; longer names before shorter ones (easyJet holidays before easyJet)
    let best = null;
    for (const k of kinds) for (const n of COMPANIES[k].slice().sort((a, b) => b.length - a.length)) { const m = coRe(n).exec(text); if (m && (!best || m.index < best.i - 40 || (m.index < best.i + 40 && n.length > best.n.length))) best = { n, i: m.index, k }; }
    return best;
  }

  function yearFor(m, d, ref) { // no year given: the next time that date comes round (allowing for a recent one)
    const t = ref || new Date(); let y = t.getFullYear(); const back = new Date(t.getTime() - 60 * 864e5);
    if (new Date(y, m - 1, d) < back) y++; return y;
  }
  const okDate = (y, m, d) => { if (y < 100) y += 2000; const x = new Date(y, m - 1, d); return m >= 1 && m <= 12 && x.getMonth() === m - 1 && y >= 2000 && y < 2100 ? `${y}-${pad(m)}-${pad(d)}` : null; };
  function datesIn(line) {
    const out = [], add = (i, len, iso) => { if (iso) out.push({ i, len, iso }); };
    let m;
    const A = /\b(20\d\d)-(\d\d)-(\d\d)\b/g; while ((m = A.exec(line))) add(m.index, m[0].length, okDate(+m[1], +m[2], +m[3]));
    const B = /\b(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})\b/g; while ((m = B.exec(line))) add(m.index, m[0].length, okDate(+m[3], +m[2], +m[1]));
    const C = new RegExp('\\b(\\d{1,2})(?:st|nd|rd|th)?(?:\\s+of)?[\\s-]+' + MON_RE + '\\.?,?(?:[\\s-]+(20\\d\\d|\\d\\d(?![\\d:.])))?\\b', 'gi');
    while ((m = C.exec(line))) { const mo = MON[m[2].slice(0, m[2].toLowerCase().startsWith('sept') ? 4 : 3).toLowerCase()] || MON[m[2].slice(0, 3).toLowerCase()], d = +m[1]; add(m.index, m[0].length, okDate(m[3] ? +m[3] : yearFor(mo, d), mo, d)); }
    const D = new RegExp('\\b' + MON_RE + '\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?,?(?:\\s+(20\\d\\d))?\\b', 'gi');
    while ((m = D.exec(line))) { const mo = MON[m[1].slice(0, 3).toLowerCase()], d = +m[2]; add(m.index, m[0].length, okDate(m[3] ? +m[3] : yearFor(mo, d), mo, d)); }
    const E = /\b(\d{1,2})(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)(\d{2})?\b/g; while ((m = E.exec(line))) { const mo = MON[m[2].toLowerCase()], d = +m[1]; add(m.index, m[0].length, okDate(m[3] ? +m[3] : yearFor(mo, d), mo, d)); }
    out.sort((a, b) => a.i - b.i || b.len - a.len);
    return out.filter((x, i) => !out.slice(0, i).some(y => x.i < y.i + y.len && y.i < x.i + x.len));
  }
  function timesIn(line) {
    const out = [], re = /(^|[^£$€\d.,:])([01]?\d|2[0-3])[:.]([0-5]\d)(?![\d])(?:\s*([ap])\.?m\b\.?)?/gi; let m;
    while ((m = re.exec(line))) {
      if (m[3] && /\.\d/.test(line.slice(m.index + m[0].length, m.index + m[0].length + 2))) continue;
      let h = +m[2]; const ap = (m[4] || '').toLowerCase(); if (ap === 'p' && h < 12) h += 12; if (ap === 'a' && h === 12) h = 0;
      if (!ap && m[0].includes('.') && /[£$€]|\b(gbp|eur|price|total|cost)\b/i.test(line)) continue; // 12.50 next to a price is money
      out.push({ i: m.index + m[1].length, t: pad(h) + ':' + m[3] });
    }
    return out;
  }
  function moneyIn(line) { const out = [], re = /(?:£|GBP\s?)\s?(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d{2}))?/gi; let m; while ((m = re.exec(line))) out.push({ i: m.index, n: +(m[1].replace(/,/g, '') + '.' + (m[2] || '00')) }); return out; }
  function airportsIn(text) {
    const out = []; let m;
    const code = /\(([A-Z]{3})\)|\b([A-Z]{3})\b/g; while ((m = code.exec(text))) { const c = m[1] || m[2]; if (AIRPORTS[c]) out.push({ i: m.index, c }); }
    APT_RE.lastIndex = 0; while ((m = APT_RE.exec(text))) { const c = APT_NAME[m[1].toLowerCase()]; if (c && !out.some(o => Math.abs(o.i - m.index) < 30 && o.c === c)) out.push({ i: m.index, c }); }
    return out.sort((a, b) => a.i - b.i).filter((x, i, a) => i === 0 || x.c !== a[i - 1].c);
  }
  const REF_RE = /\b(?:booking|confirmation|reservation|order|itinerary|holiday|trip)\s*(?:ref(?:erence)?|number|no\.?|code|id)?\s*(?:is)?\s*[:#.]?\s*([A-Z0-9][A-Z0-9-]{4,15})\b|\b(?:PNR|ref(?:erence)?)\s*(?:no\.?|number)?\s*[:#]?\s*([A-Z0-9]{5,12})\b/gi;
  function refsIn(text) { const out = []; let m; REF_RE.lastIndex = 0; while ((m = REF_RE.exec(text))) { const r = m[1] || m[2]; if (/^[A-Z0-9-]+$/.test(r) && (/\d/.test(r) || r.length === 6) && !/^(CONFIRMED|DETAILS|BOOKING|NUMBER|PLEASE|THANKS)$/.test(r)) out.push({ i: m.index, r }); } return out; }
  const near = (list, i) => list.slice().sort((a, b) => Math.abs(a.i - i) - Math.abs(b.i - i))[0];

  function parse(raw) {
    const text = String(raw || '').replace(/\r/g, '').replace(/[\u00a0\u2007\u202f]/g, ' ').replace(/[ \t]+/g, ' ');
    const lines = text.split('\n').map(l => l.trim()).filter(Boolean), joined = lines.join('\n');
    const at = []; { let p = 0; for (const l of lines) { at.push(p); p += l.length + 1; } } // where each line starts in joined
    const lineAt = i => { let lo = 0; for (let k = 0; k < at.length; k++) if (at[k] <= i) lo = k; return lo; };
    const win = (i, a, b) => lines.slice(Math.max(0, i - a), i + b + 1).join('\n');
    const firstDate = (i, a, b) => { for (let d = 0; d <= Math.max(a, b); d++) { for (const k of [i + d, i - d]) if (k >= 0 && k < lines.length && (k >= i - a && k <= i + b)) { const x = datesIn(lines[k]); if (x.length) return x[0].iso; } } return ''; };
    const out = { bookings: [], flights: [], hotels: [], cruises: [], parking: [], transfers: [], cars: [], excursions: [], payments: [] };
    const refs = refsIn(joined), mainRef = refs[0] ? refs[0].r : '';

    // flights: a flight number, with the date, times and airports around it
    const codes = Object.keys(AIRLINES).sort((a, b) => b.length - a.length).join('|');
    const FN = new RegExp('\\b(' + codes + ')\\s?(\\d{1,4})\\b(?![:.]\\d)', 'g');
    const fnLines = lines.map((l, i) => { FN.lastIndex = 0; return FN.test(l) ? i : -1; }).filter(i => i >= 0);
    lines.forEach((l, i) => {
      let m; FN.lastIndex = 0;
      // each flight only looks at its own lines: from just after the previous flight number to just before the next one
      const nx = fnLines.find(k => k > i), pv = fnLines.filter(k => k < i).pop();
      const end = Math.min(nx == null ? i + 4 : nx - 1, i + 4), start = Math.max(pv == null ? i - 2 : pv + 1, i - 2);
      while ((m = FN.exec(l))) {
        if (/^\d{1,4}$/.test(m[2]) && /\b(?:tel|phone|call|room|flat|unit|seat|gate|terminal)\b/i.test(l.slice(Math.max(0, m.index - 12), m.index))) continue;
        const no = m[1] + m[2], ctxLines = lines.slice(i, end + 1);
        const date = firstDate(i, i - start, end - i); const times = ctxLines.flatMap(timesIn).map(x => x.t);
        let ap = airportsIn(ctxLines.join('\n')).map(x => x.c);
        if (ap.length < 2) ap = airportsIn(lines.slice(start, end + 1).join('\n')).map(x => x.c);
        if (!date && !times.length && ap.length < 2) continue;
        const f = { no, date, dep: times[0] || '', arr: times[1] || '', from: ap[0] ? `${CITY(ap[0])} (${ap[0]})` : '', to: ap[1] ? `${CITY(ap[1])} (${ap[1]})` : '', airline: AIRLINES[m[1]] || '', ref: '' };
        { const cx = lines.slice(start, end + 1).join('\n');
          const se = /\bseats?\b(?:\s*(?:numbers?|no\.?))?\s*[:\-–]?\s*(\d{1,2}[A-K](?:\s*(?:,|&|and|\/)\s*\d{1,2}[A-K])*)\b/i.exec(cx); if (se) f.seats = se[1].replace(/\s+/g, ' ');
          const te = /\bterminal\s*:?\s*([A-Z]|\d{1,2}|north|south)\b/i.exec(cx); if (te) f.terminal = te[1].length > 2 ? te[1][0].toUpperCase() + te[1].slice(1).toLowerCase() : te[1].toUpperCase(); }
        if (f.dep && f.arr && f.arr < f.dep && date) { const d = new Date(+date.slice(0, 4), +date.slice(5, 7) - 1, +date.slice(8) + 1); f.arrDate = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
        if (!out.flights.some(x => x.no === f.no && (x.date === f.date || !f.date))) out.flights.push(f);
      }
    });

    // hotels
    const HOTEL_W = /\b(hotel|resort|apartments?|aparthotel|villas?|suites|lodge|inn|hostel|guest ?house|parador|riad|b&b|spa)\b/i;
    const NOT_NAME = /check|transfer|booking|\.com|price|£|total|offer|deals?|reviews?|insurance|parking|flight|airport|thank|your |included|cancel|terms|policy|search|book |manage|nights?\b|guests?\b|room type|board/i;
    const hotelNames = [];
    lines.forEach((l, i) => { const m = /^(?:hotel|accommodation|property|resort|staying at|where you'?re staying)\s*(?:name)?\s*[:\-–]\s*(.{3,80})$/i.exec(l); if (m && !NOT_NAME.test(m[1])) hotelNames.push({ i, name: m[1].trim() }); });
    if (!hotelNames.length) lines.forEach((l, i) => { if (l.length <= 70 && HOTEL_W.test(l) && !NOT_NAME.test(l) && !/^(?:to|from|pick[\s-]?up|drop[\s-]?off|destination)\b/i.test(l) && /[A-Z]/.test(l[0]) && !/[.!?]$/.test(l) && l.split(' ').length <= 9) hotelNames.push({ i, name: l.replace(/[,:;]+$/, '') }); });
    const seen = new Set();
    for (const { i, name } of hotelNames.slice(0, 6)) {
      const key = name.toLowerCase().replace(/\W/g, ''); if (seen.has(key)) continue; seen.add(key);
      const h = { name, address: '', inDate: '', outDate: '', inTime: '', outTime: '', board: '', room: '', ref: '' };
      const addr = []; for (let k = i + 1; k <= i + 3 && k < lines.length; k++) { const l = lines[k]; if (/check|arriv|depart|tel|phone|email|www\.|http|£|room|board|night|guest/i.test(l) || datesIn(l).length) break; if (/,|\d|spain|portugal|greece|italy|france|turkey|cyprus|malta|croatia|egypt|usa|mexico|morocco|tunisia|madeira|canar|balear/i.test(l)) addr.push(l); else break; }
      h.address = addr.join(', ').slice(0, 200);
      const zone = win(i, 6, 25).split('\n');
      zone.forEach((l, k) => {
        if (/check[\s-]?in|arriv(?:e|al|ing)\b/i.test(l) && !/online|flight|airport|opens/i.test(l) && !h.inDate) { const d = datesIn(l)[0] || datesIn(zone[k + 1] || '')[0]; if (d) h.inDate = d.iso; const t = timesIn(l)[0]; if (t) h.inTime = t.t; }
        if (/check[\s-]?out|leav(?:e|ing)\b|departure date/i.test(l) && !/flight|airport/i.test(l) && !h.outDate) { const d = datesIn(l)[0] || datesIn(zone[k + 1] || '')[0]; if (d) h.outDate = d.iso; const t = timesIn(l)[0]; if (t) h.outTime = t.t; }
        const b = /(all[\s-]?inclusive|half[\s-]?board|full[\s-]?board|bed (?:and|&) breakfast|b&b|room only|self[\s-]?catering)/i.exec(l);
        if (b && !h.board) { const s = b[1].toLowerCase(); h.board = /all/.test(s) ? 'All inclusive' : /half/.test(s) ? 'Half board' : /full/.test(s) ? 'Full board' : /breakfast|b&b/.test(s) ? 'Bed and breakfast' : /room/.test(s) ? 'Room only' : 'Self catering'; }
        const r = /^room(?: type)?\s*[:\-]\s*(.{3,60})$/i.exec(l); if (r && !h.room) h.room = r[1];
      });
      const nights = /(\d{1,2})\s*nights?/i.exec(win(i, 6, 25));
      if (h.inDate && !h.outDate && nights) { const d = new Date(+h.inDate.slice(0, 4), +h.inDate.slice(5, 7) - 1, +h.inDate.slice(8) + +nights[1]); h.outDate = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
      if (h.inDate || h.address || hotelNames.length === 1) out.hotels.push(h);
    }

    // cruise: ship and line, and the itinerary (dated lines that name a port or a sea day)
    const isCruise = /\b(cruise|embark|disembark|sailing|ports? of call|at sea|cabin|stateroom)\b/i.test(joined);
    if (isCruise) {
      const co = findCompany(joined, ['cruise']);
      const c = { line: co ? co.n.replace(/^Fred Olsen$/, 'Fred. Olsen') : '', ship: '', cabin: '', ref: mainRef, stops: [] };
      const sh = /\b(?:ship|vessel)\s*(?:name)?\s*[:\-–]\s*([A-Z][\w'’. -]{2,40})/i.exec(joined) || /\b(?:on board|aboard)\s+([A-Z][\w'’.-]+(?:\s+(?:of the\s+)?[A-Z][\w'’.-]+){0,3})/.exec(joined);
      if (sh) c.ship = sh[1].trim().replace(/[.,]+$/, '');
      const cab = /\b(?:cabin|stateroom)\s*(?:number|no\.?)?\s*[:#]?\s*([A-Z]?\d{3,5}[A-Z]?)\b/i.exec(joined); if (cab) c.cabin = cab[1];
      const BAD = /flight|check|balance|due|payment|total|deposit|hotel|transfer|parking|book|insurance|price|£|paid|cabin|passenger|guest/i;
      for (const l of lines) {
        const ds = datesIn(l); if (ds.length !== 1) continue;
        let rest = l.slice(0, ds[0].i) + ' ' + l.slice(ds[0].i + ds[0].len);
        const ts = timesIn(rest).map(x => x.t);
        rest = rest.replace(/(^|[^£\d])([01]?\d|2[0-3])[:.][0-5]\d(\s*[ap]\.?m\.?)?/gi, ' ').replace(/\bday\s*\d+\b/gi, ' ').replace(/\b(mon|tue|wed|thu|fri|sat|sun)[a-z]*\b\.?/gi, ' ')
          .replace(/\b(arrive|arrives|arrival|arr|depart|departs|departure|dep|sail|sails|all aboard|embark(ation)?|disembark(ation)?|from|to|at)\b\.?/gi, ' ').replace(/[|•·–—\-:]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/^[,.\s]+|[,.\s]+$/g, '');
        if (BAD.test(l)) continue;
        if (/\b(at sea|sea day|cruising|scenic cruising)\b/i.test(l)) c.stops.push({ date: ds[0].iso, port: 'At sea', arrive: '', depart: '' });
        else if (rest.length >= 3 && rest.length <= 50 && /^[A-Za-zÀ-ÿ]/.test(rest)) c.stops.push({ date: ds[0].iso, port: rest, arrive: ts.length > 1 ? ts[0] : /arr/i.test(l) ? ts[0] || '' : '', depart: ts.length > 1 ? ts[1] : !/arr/i.test(l) ? ts[0] || '' : '' });
      }
      const dd = new Set(); c.stops = c.stops.filter(s => { const k = s.date + s.port; if (dd.has(k)) return false; dd.add(k); return true; }).sort((a, b) => a.date.localeCompare(b.date));
      if (c.stops.length < 3) c.stops = [];
      if (c.stops.length) { c.stops[0].arrive = ''; c.stops[c.stops.length - 1].depart = ''; }
      if (c.line || c.ship || c.stops.length) out.cruises.push(c);
    }

    // bags: usually said once for the whole booking, so it goes on every flight that has none
    { const bg = /(\d+\s*x\s*\d+\s*kg[^\n,;.]{0,40})|(\d+\s*kg\s+(?:hold|checked)[^\n,;.]{0,30})|((?:hold|checked)\s+(?:luggage|baggage|bags?)\s*[:\-–]\s*[^\n,;.]{2,40})/i.exec(joined);
      if (bg) for (const f of out.flights) if (!f.bags) f.bags = (bg[1] || bg[2] || bg[3]).trim(); }

    // car hire: pick-up and drop-off with their dates, the car, fuel policy and excess
    const cco = findCompany(joined, ['car']);
    if (cco || (joined.match(/\bcar\s*(?:hire|rental)\b|\brental\s*car\b|\bvehicle\s*(?:hire|rental)\b/gi) || []).length >= 2) {
      const c = { company: cco ? cco.n : '', car: '', pickPlace: '', pickDate: '', pickTime: '', dropPlace: '', dropDate: '', dropTime: '', fuel: '', excess: '', ref: cco ? mainRef : '', contact: '', price: '' };
      lines.forEach((l, k) => { const nx = lines[k + 1] || '';
        if (!c.pickDate && /pick[\s-]?up|collect(?:ion)?|start/i.test(l) && !/transfer|parking/i.test(l)) { const d = datesIn(l)[0] || datesIn(nx)[0]; if (d) { c.pickDate = d.iso; c.pickTime = (timesIn(l)[0] || timesIn(nx)[0] || {}).t || ''; } }
        if (!c.dropDate && /drop[\s-]?off|return|end/i.test(l) && !/transfer|parking|flight/i.test(l)) { const d = datesIn(l)[0] || datesIn(nx)[0]; if (d) { c.dropDate = d.iso; c.dropTime = (timesIn(l)[0] || timesIn(nx)[0] || {}).t || ''; } }
        let m;
        if (!c.pickPlace && (m = /pick[\s-]?up\s*(?:location|desk|point|address|branch)\s*[:\-–]\s*(.{3,100})/i.exec(l))) c.pickPlace = m[1].trim();
        if (!c.dropPlace && (m = /(?:drop[\s-]?off|return)\s*(?:location|desk|point|address|branch)\s*[:\-–]\s*(.{3,100})/i.exec(l))) c.dropPlace = m[1].trim();
        if (!c.car && (m = /(?:car|vehicle)\s*(?:group|type|class|category|model)?\s*[:\-–]\s*(.{3,60})/i.exec(l)) && !/hire|rental|insurance/i.test(m[1])) c.car = m[1].trim();
        if (!c.car && /\bor similar\b/i.test(l) && l.length < 70) c.car = l.trim();
        if (!c.excess && /\bexcess\b/i.test(l) && moneyIn(l + ' ' + nx).length) c.excess = String(moneyIn(l + ' ' + nx)[0].n);
        if (!c.price && /total|price|paid|cost/i.test(l) && !/excess|deposit/i.test(l) && moneyIn(l).length) c.price = String(moneyIn(l)[0].n);
      });
      const fu = /(full\s*(?:to|-)\s*full|full\s*(?:to|-)\s*empty|same\s*(?:to|-)\s*same|pre[\s-]?purchase)/i.exec(joined);
      if (fu) { const s = fu[1].toLowerCase(); c.fuel = /pre/.test(s) ? 'Pre-purchase' : /same/.test(s) ? 'Same to same' : /empty/.test(s) ? 'Full to empty' : 'Full to full'; }
      if (!c.pickPlace) { const za = airportsIn(joined); if (za.length && /airport/i.test(joined)) c.pickPlace = CITY(za[0].c) + ' Airport'; }
      if (c.pickDate) out.cars.push(c);
    }

    // parking
    const pco = findCompany(joined, ['park']);
    if (pco || (joined.match(/\bparking\b|car park|meet\s*(?:&|and)\s*greet|park\s*(?:&|and)\s*ride/gi) || []).length >= 2) {
      const start = pco ? 0 : Math.max(0, lines.findIndex(l => /parking|car park|meet\s*(?:&|and)\s*greet|park\s*(?:&|and)\s*ride/i.test(l)) - 3);
      const zone = pco ? lines : lines.slice(start, start + 30);
      const p = { company: pco ? pco.n : '', airport: '', type: '', inDate: '', inTime: '', outDate: '', outTime: '', ref: '', price: '' };
      zone.forEach((l, k) => {
        if (!p.inDate && /drop[\s-]?off|arriv\w*|entry|enter|outbound|start|check[\s-]?in|from/i.test(l)) { const d = datesIn(l)[0] || datesIn(zone[k + 1] || '')[0]; if (d) { p.inDate = d.iso; p.inTime = (timesIn(l)[0] || timesIn(zone[k + 1] || '')[0] || {}).t || ''; return; } }
        if (!p.outDate && /pick[\s-]?up|collect\w*|return\w*|exit|inbound|until|end|check[\s-]?out|^to\b/i.test(l)) { const d = datesIn(l)[0] || datesIn(zone[k + 1] || '')[0]; if (d) { p.outDate = d.iso; p.outTime = (timesIn(l)[0] || timesIn(zone[k + 1] || '')[0] || {}).t || ''; } }
      });
      if (!p.inDate) { const ds = zone.flatMap(datesIn).map(x => x.iso).sort(); if (ds.length) { p.inDate = ds[0]; p.outDate = ds.length > 1 ? ds[ds.length - 1] : ''; } }
      const za = airportsIn(zone.join('\n')); if (za.length) p.airport = CITY(za[0].c) + ' Airport';
      const ty = /(meet\s*(?:&|and)\s*greet|park\s*(?:&|and)\s*ride|valet|on[\s-]airport|off[\s-]airport)/i.exec(zone.join(' ')); if (ty) p.type = /meet/i.test(ty[1]) ? 'Meet and greet' : /ride/i.test(ty[1]) ? 'Park and ride' : /valet/i.test(ty[1]) ? 'Valet' : /^on/i.test(ty[1]) ? 'On airport' : 'Off airport';
      const pr = zone.find(l => /total|price|paid|cost|amount/i.test(l) && moneyIn(l).length); if (pr) p.price = String(moneyIn(pr)[0].n);
      if (pco) p.ref = mainRef;
      if (p.inDate) out.parking.push(p);
    }

    // transfers: each pick-up line with a date (outbound and return), from and to where they're labelled
    const xco = findCompany(joined, ['xfer']);
    if (xco || (joined.match(/\btransfers?\b/gi) || []).length >= 2) {
      const XL = /\b(transfer|pick[\s-]?up|collection|outbound|inbound|return journey|arrival|departure)\b/i;
      lines.forEach((l, i) => {
        if (!XL.test(l) || /parking|car park|check[\s-]?(in|out)|flight\b/i.test(l) && !/transfer|pick[\s-]?up/i.test(l)) return;
        const date = (datesIn(l)[0] || datesIn(lines[i + 1] || '')[0] || {}).iso; if (!date) return;
        if (out.transfers.some(x => x.date === date)) return;
        let e = i + 1; while (e < lines.length && e <= i + 6 && !(e > i + 1 && XL.test(lines[e]) && (datesIn(lines[e]).length || datesIn(lines[e + 1] || '').length))) e++;
        const zone = lines.slice(i, e).join('\n'), tm = /pick[\s-]?up(?: time)?\s*[:\-–]?\s*(?:at\s*)?([01]?\d|2[0-3])[:.]([0-5]\d)/i.exec(zone), ts = timesIn(l)[0] || timesIn(lines[i + 1] || '')[0];
        const fr = /(?:^|\n)\s*(?:from|pick[\s-]?up (?:point|location|address))\s*[:\-–]\s*(.{3,100})/i.exec(zone), to = /(?:^|\n)\s*(?:to|drop[\s-]?off(?: point| location| address)?|destination)\s*[:\-–]\s*(.{3,100})/i.exec(zone);
        const ph = /(?:phone|tel|telephone|call|contact|emergency)\D{0,20}?(\+?\d[\d\s()-]{7,18}\d)/i.exec(zone);
        const pr = zone.split('\n').find(x => /total|price|paid|cost/i.test(x) && moneyIn(x).length);
        const ty = /(private|shared|shuttle|taxi|coach)/i.exec(zone);
        out.transfers.push({ date, time: tm ? pad(+tm[1]) + ':' + tm[2] : ts ? ts.t : '', from: fr ? fr[1].trim() : '', to: to ? to[1].trim() : '', type: ty ? (/private/i.test(ty[1]) ? 'Private' : /shared|shuttle/i.test(ty[1]) ? 'Shared shuttle' : /taxi/i.test(ty[1]) ? 'Taxi' : 'Coach') : '', company: xco ? xco.n : '', ref: xco ? mainRef : '', contact: ph ? ph[1].trim() : '', price: pr ? String(moneyIn(pr)[0].n) : '' });
      });
      if (out.transfers.length > 4) out.transfers = out.transfers.slice(0, 4);
    }

    // excursions
    const eco = findCompany(joined, ['exc']);
    lines.forEach((l, i) => {
      const m = /^(?:excursion|activity|tour|experience|product|attraction|ticket)\s*(?:name)?\s*[:\-–]\s*(.{3,100})$/i.exec(l);
      const title = m ? m[1] : (eco && i === lines.findIndex(x => /\b(tour|excursion|trip|experience|tickets?|admission|cruise)\b/i.test(x) && x.length < 100 && !/book|thank|your|manage/i.test(x)) ? l : '');
      if (!title) return;
      const zone = win(i, 3, 10), date = firstDate(i, 3, 10); if (!date) return;
      const loc = /(?:meeting point|pick[\s-]?up(?: point| location)?|location|address|where)\s*[:\-–]\s*(.{3,120})/i.exec(zone);
      const tm = /(?:start(?:ing)? time|time|departs?|pick[\s-]?up time|at)\s*[:\-–]?\s*([01]?\d|2[0-3])[:.]([0-5]\d)/i.exec(zone) || null;
      const ts = timesIn(zone)[0];
      const pr = zone.split('\n').find(x => /total|price|paid|cost/i.test(x) && moneyIn(x).length);
      if (out.excursions.some(x => x.date === date && x.title.toLowerCase() === title.trim().toLowerCase())) return;
      out.excursions.push({ date, time: tm ? pad(+tm[1]) + ':' + tm[2] : ts ? ts.t : '', title: title.trim(), location: loc ? loc[1].trim() : '', company: eco ? eco.n : '', ref: eco ? mainRef : '', price: pr ? String(moneyIn(pr)[0].n) : '' });
    });

    // payments: deposit, balance and any payment plan
    let total = null;
    lines.forEach((l, i) => {
      const next = lines[i + 1] || '', both = l + ' ' + next, am = moneyIn(l)[0] || moneyIn(next)[0];
      if (/\btotal\b/i.test(l) && !/\b(sub[\s-]?total|per person|pp\b)/i.test(l) && am && (total == null || am.n > total)) total = am.n;
      if (/\bbalance\b/i.test(l) && !/\bbalance (?:of|on) (?:your|the) account\b/i.test(l) && am) {
        const d = (datesIn(l)[0] || datesIn(next)[0] || datesIn(lines[i + 2] || '')[0] || {}).iso || '';
        if (!out.payments.some(p => p.what === 'Balance')) out.payments.push({ what: 'Balance', amount: String(am.n), due: d, paid: /\b(paid in full|has been paid|received)\b/i.test(both) });
      } else if (/\bdeposit\b/i.test(l) && am && !out.payments.some(p => p.what === 'Deposit')) out.payments.push({ what: 'Deposit', amount: String(am.n), due: (datesIn(l)[0] || {}).iso || '', paid: !/\b(due|payable|to pay|outstanding)\b/i.test(both) || /\bpaid\b/i.test(both) });
      else if (/\b(instal?ments?|direct debit|payment\s*\d|monthly payment)\b/i.test(l) && am) { const d = (datesIn(l)[0] || datesIn(next)[0] || {}).iso || ''; if (d) out.payments.push({ what: 'Instalment', amount: String(am.n), due: d, paid: /\bpaid\b/i.test(l) }); }
    });
    if (/payment (?:schedule|plan)|instal?ments/i.test(joined)) { // a table of dates and amounts
      const s = lines.findIndex(l => /payment (?:schedule|plan)|instal?ments/i.test(l));
      for (const l of lines.slice(s + 1, s + 20)) { const d = datesIn(l), a = moneyIn(l); if (d.length === 1 && a.length === 1 && !out.payments.some(p => p.due === d[0].iso)) out.payments.push({ what: 'Instalment', amount: String(a[0].n), due: d[0].iso, paid: /\bpaid\b/i.test(l) }); }
    }

    // who it's booked with
    const main = findCompany(joined, ['travel', 'cruise', 'air', 'park', 'exc', 'car']);
    if (main) {
      const covers = main.k === 'park' ? 'Parking' : main.k === 'exc' ? 'Excursions' : main.k === 'car' ? 'Car hire' : out.cruises.length ? 'Cruise' : out.flights.length && out.hotels.length ? 'Package (flights and hotel)' : out.flights.length ? 'Flights' : out.hotels.length ? 'Hotel' : 'Other';
      const ph = /(?:tel|phone|call(?: us)?(?: on)?)\s*[:\-]?\s*((?:\+44\s?|0)\d[\d\s]{8,12}\d)/i.exec(joined), web = /\b(?:https?:\/\/)?(www\.[a-z0-9-]+\.[a-z.]{2,10})\b/i.exec(joined);
      out.bookings.push({ company: main.n, covers, ref: mainRef, price: total != null ? String(total) : '', contact: ph ? ph[1].replace(/\s+/g, ' ') : web ? web[1] : '' });
      for (const k of ['flights', 'hotels', 'cruises', 'payments']) for (const x of out[k]) { if (!x.company) x.company = main.n; if ('ref' in x && !x.ref) x.ref = mainRef; }
    }
    // a name for the holiday: where the first flight lands, else the first port or hotel
    const f0 = out.flights.find(f => f.to), dest = f0 ? f0.to.replace(/\s*\(.*$/, '') : out.cruises[0] && out.cruises[0].stops[1] ? (out.cruises[0].ship || out.cruises[0].line || 'Cruise') : out.hotels[0] ? out.hotels[0].name : '';
    const yr = (out.flights[0] && out.flights[0].date) || (out.hotels[0] && out.hotels[0].inDate) || (out.cruises[0] && out.cruises[0].stops[0] && out.cruises[0].stops[0].date) || '';
    out.dest = dest; out.name = dest ? dest + (yr ? ' ' + yr.slice(0, 4) : '') : '';
    return out;
  }
  window.HolRead = { parse, fileText, _datesIn: datesIn, _timesIn: timesIn };
})();
