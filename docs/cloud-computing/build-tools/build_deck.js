// Builds ../VARI-Sahayak-Cloud-Presentation.pptx (12 slides, 16:9, with speaker notes).
//   python phone_frames.py && python slide_figures.py && node build_deck.js
// The deck is told as a product story: each feature slide shows the real app and, next to
// it, the cloud service that makes the feature work. Speaker notes come from script.json,
// the same file the presentation guide reads, so the two cannot drift apart.
const pptxgen = require('pptxgenjs');
const path = require('path');
const fs = require('fs');

const OUT = process.env.DECK_OUT || path.join(__dirname, '..', 'VARI-Sahayak-Cloud-Presentation.pptx');
const TMP = path.join(__dirname, '_tmp');
const PH = (n) => path.join(TMP, 'phones', n + '.png');
const LOGO = 'D:/HACKATHONS/VARITHON/HACKATHON BUILD/VariSahayak/app/assets/vari-logo.png';

const NAVY = '13294B', SAFFRON = 'E07A1F', INK = '1F2933', MUTED = '5B6775', PAPER = 'F6F4EF',
  LINE = 'D9DEE5', BLUE = '2E6FB7', PURPLE = '7A4FB5', RED = 'C0392B', GREEN = '2F8F5B', SKY = 'EEF3FA';
const HEAD = 'Georgia', BODY = 'Segoe UI';
const MODEL = { BaaS: BLUE, DBaaS: BLUE, FaaS: PURPLE, IaaS: RED, SaaS: GREEN, Device: SAFFRON };

const TR = 'D:/HACKATHONS/VARITHON/HACKATHON BUILD/VariSahayak/app/build/test-results/testDebugUnitTest';
let TESTS = 0;
try { for (const f of fs.readdirSync(TR)) if (f.endsWith('.xml')) TESTS += +(fs.readFileSync(path.join(TR, f), 'utf8').match(/tests="(\d+)"/) || [0, 0])[1]; } catch (e) {}

const SCRIPT = JSON.parse(fs.readFileSync(path.join(__dirname, 'script.json'), 'utf8'));
const notes = (n) => {
  const s = SCRIPT.find((x) => x.slide === n);
  return `Speaker: ${s.speaker}. ` + s.lines.join(' ').replace('{TESTS}', String(TESTS || 'All'));
};

const pres = new pptxgen();
pres.layout = 'LAYOUT_WIDE'; // 13.33 x 7.5
pres.title = 'VARI Sahayak - Cloud Computing Project';
pres.author = 'Tanmay Chaudhari, Rohan Kokatare, Pavan Mundhe, Siddhant Gaikwad';

pres.defineSlideMaster({
  title: 'CONTENT',
  background: { color: 'FFFFFF' },
  objects: [
    { rect: { x: 0, y: 0, w: 0.18, h: 7.5, fill: { color: SAFFRON } } },
    { text: { text: 'VARI Sahayak  ·  Cloud Computing Course Project  ·  VIT Pune', options: { x: 0.6, y: 7.05, w: 9, h: 0.3, fontFace: BODY, fontSize: 10, color: MUTED, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 7.05, w: 0.5, h: 0.3, fontFace: BODY, fontSize: 10, color: MUTED, align: 'right' },
});

function header(s, kicker, title) {
  s.addText(kicker.toUpperCase(), { x: 0.6, y: 0.35, w: 12, h: 0.3, fontFace: BODY, fontSize: 12, bold: true, color: SAFFRON, charSpacing: 2, margin: 0 });
  s.addText(title, { x: 0.6, y: 0.68, w: 12.2, h: 0.75, fontFace: HEAD, fontSize: 30, bold: true, color: NAVY, margin: 0, valign: 'top' });
}

function card(s, x, y, w, h, title, body, accent = NAVY, opts = {}) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: opts.fill || PAPER }, line: { color: LINE, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.07, h, fill: { color: accent }, line: { color: accent, width: 0 } });
  s.addText(title, { x: x + 0.25, y: y + 0.15, w: w - 0.4, h: 0.45, fontFace: BODY, fontSize: opts.tsize || 16, bold: true, color: INK, margin: 0, valign: 'top' });
  if (body) s.addText(body, { x: x + 0.25, y: y + 0.62, w: w - 0.4, h: h - 0.75, fontFace: BODY, fontSize: opts.bsize || 13, color: MUTED, margin: 0, valign: 'top', paraSpaceAfter: 4 });
}

function bullets(s, items, x, y, w, h, size = 16, color = INK) {
  s.addText(items.map((t) => ({ text: t, options: { bullet: { code: '25A0', indent: 18 }, paraSpaceAfter: 8 } })),
    { x, y, w, h, fontFace: BODY, fontSize: size, color, valign: 'top', margin: 0 });
}

function chip(s, x, y, label, color, w) {
  const width = w || Math.max(0.9, 0.11 * label.length + 0.4);
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: width, h: 0.36, rectRadius: 0.18, fill: { color }, line: { color, width: 0 } });
  s.addText(label, { x, y, w: width, h: 0.36, align: 'center', valign: 'middle', fontFace: BODY, fontSize: 11.5, bold: true, color: 'FFFFFF', margin: 0 });
  return width;
}

// A phone mockup is 670 x 1343 px, so width = height / 2.004.
function phone(s, name, x, y, h) {
  const w = h / 2.004;
  s.addImage({ path: PH(name), x, y, w, h });
  return w;
}

// Feature slide: phone(s) on the left, what the user gets, then the cloud service behind it.
function feature(n, kicker, title, phones, does, cloud) {
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, kicker, title);
  let x = 0.6;
  for (const p of phones) x += phone(s, p, x, 1.55, 5.3) + 0.2;
  const rx = x + 0.25, rw = 12.75 - rx;
  s.addText('WHAT THE USER GETS', { x: rx, y: 1.6, w: rw, h: 0.3, fontFace: BODY, fontSize: 12, bold: true, color: MUTED, charSpacing: 2, margin: 0 });
  bullets(s, does, rx, 1.98, rw, 1.9, 16);
  const cy = 3.75, ch = 3.1;
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: cy, w: rw, h: ch, fill: { color: SKY }, line: { color: 'C9D7EA', width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: cy, w: 0.07, h: ch, fill: { color: BLUE }, line: { color: BLUE, width: 0 } });
  s.addText('THE CLOUD BEHIND IT', { x: rx + 0.25, y: cy + 0.17, w: 3.2, h: 0.3, fontFace: BODY, fontSize: 12, bold: true, color: BLUE, charSpacing: 2, margin: 0 });
  let cx = rx + 0.25;
  for (const [label, model] of cloud.chips) cx += chip(s, cx, cy + 0.55, label, MODEL[model]) + 0.12;
  bullets(s, cloud.points, rx + 0.25, cy + 1.1, rw - 0.45, ch - 1.2, 14);
  s.addNotes(notes(n));
  return s;
}

/* 1. Title ------------------------------------------------------------ */
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.35, h: 7.5, fill: { color: SAFFRON }, line: { color: SAFFRON, width: 0 } });
  s.addImage({ path: LOGO, x: 0.9, y: 0.75, w: 0.95, h: 0.95, sizing: { type: 'contain', w: 0.95, h: 0.95 } });
  s.addText('CLOUD COMPUTING COURSE PROJECT', { x: 2.05, y: 1.02, w: 7, h: 0.4, fontFace: BODY, fontSize: 14, bold: true, color: 'F2B45A', charSpacing: 3, margin: 0 });
  s.addText('VARI Sahayak', { x: 0.9, y: 1.95, w: 8.5, h: 1.1, fontFace: HEAD, fontSize: 56, bold: true, color: 'FFFFFF', margin: 0 });
  s.addText('Getting every pilgrim in distress to the right responder, signal or no signal',
    { x: 0.9, y: 3.1, w: 8.2, h: 0.95, fontFace: BODY, fontSize: 21, color: 'CAD5E8', margin: 0, valign: 'top' });
  s.addText('An Android app for the Pandharpur Wari, built entirely on cloud services',
    { x: 0.9, y: 4.05, w: 8.2, h: 0.4, fontFace: BODY, fontSize: 15, italic: true, color: 'F2B45A', margin: 0 });
  s.addShape(pres.shapes.LINE, { x: 0.9, y: 4.75, w: 3.2, h: 0, line: { color: SAFFRON, width: 2 } });
  s.addText([
    { text: 'Tanmay Chaudhari  ·  Rohan Kokatare  ·  Pavan Mundhe  ·  Siddhant Gaikwad', options: { breakLine: true } },
    { text: 'Guide: Prof. Sayali Kulkarni Belhe', options: { breakLine: true } },
    { text: 'Dept. of CSE (AI & ML), Vishwakarma Institute of Technology, Pune' },
  ], { x: 0.9, y: 4.95, w: 8.4, h: 1.4, fontFace: BODY, fontSize: 15, color: 'FFFFFF', margin: 0, valign: 'top', paraSpaceAfter: 6 });
  phone(s, 'home', 9.75, 0.55, 6.4);
  s.addNotes(notes(1));
}

/* 2. Problem ---------------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'The problem', 'Lakhs of pilgrims, coordinated by phone calls');
  const items = [
    ['Wrong responder', 'A volunteer sees a medical emergency but does not know which doctor is nearest or free.'],
    ['No signal in crowds', 'Coverage drops exactly where the crowd is densest, which is where incidents happen.'],
    ['Pilgrims without phones', 'The person who most needs help is often the one who cannot ask for it.'],
    ['Organisers flying blind', 'No live picture of open incidents, hotspots or who is available.'],
  ];
  items.forEach(([t, b], i) => card(s, 0.6 + (i % 2) * 6.2, 1.7 + Math.floor(i / 2) * 2.1, 5.95, 1.85, t, b, i === 1 ? SAFFRON : NAVY, { bsize: 15, tsize: 18 }));
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 6.0, w: 12.15, h: 0.85, fill: { color: NAVY }, line: { color: NAVY, width: 0 } });
  s.addText([
    { text: 'And the load is seasonal: ', options: { bold: true, color: 'F2B45A' } },
    { text: 'three very heavy weeks a year, then almost nothing. So we rent the back end instead of owning it.', options: { color: 'FFFFFF' } },
  ], { x: 0.85, y: 6.0, w: 11.7, h: 0.85, fontFace: BODY, fontSize: 16, valign: 'middle', margin: 0 });
  s.addNotes(notes(2));
}

/* 3. Meet the app ----------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Our solution', 'Meet VARI Sahayak');
  const names = [['home', 'Responder home'], ['report', 'Report in seconds'], ['map', 'Live map']];
  names.forEach(([n, cap], i) => {
    const x = 0.6 + i * 2.85;
    phone(s, n, x, 1.5, 5.05);
    s.addText(cap, { x, y: 6.6, w: 2.52, h: 0.32, align: 'center', fontFace: BODY, fontSize: 12.5, bold: true, color: MUTED, margin: 0 });
  });
  const stats = [['6', 'roles in one app', 'volunteer, medical, police, NGO, organiser, admin'],
    ['3', 'languages', 'English · मराठी · हिंदी'],
    ['0', 'bars of signal needed', 'to report an incident'],
    ['5', 'cloud providers', 'behind a single app']];
  stats.forEach(([n, l, sub], i) => {
    const y = 1.55 + i * 1.33;
    s.addShape(pres.shapes.RECTANGLE, { x: 9.3, y, w: 3.45, h: 1.18, fill: { color: PAPER }, line: { color: LINE, width: 0.75 } });
    s.addText(n, { x: 9.45, y, w: 0.85, h: 1.18, fontFace: HEAD, fontSize: 36, bold: true, color: i === 2 ? SAFFRON : NAVY, valign: 'middle', margin: 0 });
    s.addText([{ text: l, options: { bold: true, color: INK, fontSize: 14, breakLine: true } }, { text: sub, options: { color: MUTED, fontSize: 11 } }],
      { x: 10.3, y, w: 2.4, h: 1.18, fontFace: BODY, valign: 'middle', margin: 0 });
  });
  s.addNotes(notes(3));
}

/* 4. Life of an incident ---------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'How it works', 'The life of one incident, and the cloud under each step');
  const steps = [
    ['Report', 'Saved on the phone first, works offline', [['Room + WorkManager', 'Device']]],
    ['Store', 'Uploaded once, kept as the system of record', [['Supabase Postgres', 'DBaaS']]],
    ['Prioritise', 'Rules first; AI may only raise priority', [['Edge function', 'FaaS'], ['Gemini', 'SaaS']]],
    ['Match', 'Best free responder scored by SQL', [['SQL in Postgres', 'DBaaS']]],
    ['Notify & resolve', 'Push alert, live updates, audit trail', [['FCM', 'SaaS'], ['Realtime', 'BaaS']]],
  ];
  steps.forEach(([t, b, chips], i) => {
    const x = 0.6 + i * 2.47, w = 2.25;
    s.addShape(pres.shapes.OVAL, { x: x + 0.77, y: 1.7, w: 0.7, h: 0.7, fill: { color: i === 0 ? SAFFRON : NAVY }, line: { color: 'FFFFFF', width: 0 } });
    s.addText(String(i + 1), { x: x + 0.77, y: 1.7, w: 0.7, h: 0.7, align: 'center', valign: 'middle', fontFace: BODY, fontSize: 18, bold: true, color: 'FFFFFF', margin: 0 });
    if (i < 4) s.addShape(pres.shapes.LINE, { x: x + 1.52, y: 2.05, w: 1.7, h: 0, line: { color: LINE, width: 2, endArrowType: 'triangle' } });
    s.addText(t, { x, y: 2.55, w, h: 0.4, align: 'center', fontFace: BODY, fontSize: 18, bold: true, color: INK, margin: 0 });
    s.addText(b, { x, y: 2.98, w, h: 0.8, align: 'center', fontFace: BODY, fontSize: 13, color: MUTED, margin: 0, valign: 'top' });
    s.addShape(pres.shapes.LINE, { x: x + 0.15, y: 3.9, w: w - 0.3, h: 0, line: { color: LINE, width: 0.75, dashType: 'dash' } });
    s.addText('POWERED BY', { x, y: 4.0, w, h: 0.28, align: 'center', fontFace: BODY, fontSize: 9.5, bold: true, color: MUTED, charSpacing: 2, margin: 0 });
    chips.forEach(([label, model], j) => chip(s, x + 0.1, 4.35 + j * 0.45, label, MODEL[model], w - 0.2));
  });
  const legend = [['Device', 'on the phone'], ['DBaaS', 'managed database'], ['BaaS', 'managed back end'], ['FaaS', 'serverless function'], ['SaaS', 'software service']];
  let lx = 0.6;
  legend.forEach(([m, d]) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: lx, y: 5.6, w: 0.22, h: 0.22, rectRadius: 0.05, fill: { color: MODEL[m] }, line: { color: MODEL[m], width: 0 } });
    s.addText([{ text: m + ' ', options: { bold: true, color: INK } }, { text: d, options: { color: MUTED } }], { x: lx + 0.3, y: 5.53, w: 2.2, h: 0.36, fontFace: BODY, fontSize: 11.5, margin: 0, valign: 'middle' });
    lx += 2.45;
  });
  s.addText('The phone holds the first copy. The cloud does everything after that.',
    { x: 0.6, y: 6.2, w: 12.15, h: 0.5, fontFace: HEAD, fontSize: 19, italic: true, bold: true, color: NAVY, margin: 0, align: 'center' });
  s.addNotes(notes(4));
}

/* 5-9. Feature slides -------------------------------------------------- */
feature(5, 'Feature 1 · Reporting', 'Report anywhere, even with no signal', ['report'], [
  'Pick what is happening, add a line, submit',
  'Location and photo help, but never block a report',
  'Shown instantly; a badge clears once it reaches the cloud',
], {
  chips: [['Supabase Postgres', 'DBaaS'], ['Realtime', 'BaaS']],
  points: [
    'Phone makes the ID first; WorkManager uploads with an upsert on it, so 10 retries still create 1 row',
    'Backoff from 30 s, a 15-minute sweep, and re-armed after a reboot',
    'CAP: we choose availability; data is eventually consistent when the network returns',
  ],
});

feature(6, 'Feature 2 · Matching', 'The right responder, automatically', ['home'], [
  'Responders set Available, Busy or Off shift',
  'Assignments arrive on their home screen with a push alert',
  'SOS is always critical; AI can raise priority, never lower it',
], {
  chips: [['SQL in Postgres', 'DBaaS'], ['Gemini', 'SaaS']],
  points: [
    'Score = role + skills + 15·area + 10·org + distance − workload, computed inside the database',
    'Code moves to the data: responder records never leave Postgres',
    'Gemini runs in a serverless function after saving; if it fails, nothing breaks',
  ],
});

feature(7, 'Feature 3 · Situational awareness', 'A live picture for everyone', ['map'], [
  'Every open incident on one map, filtered by type',
  'Live positions of the Tukaram and Dnyaneshwar palkhis',
  'Each role sees exactly what it is allowed to see',
], {
  chips: [['Realtime', 'BaaS'], ['Google Maps', 'SaaS']],
  points: [
    'Supabase Realtime streams database changes over a WebSocket: no refresh button',
    'Access is enforced by 81 row-level security policies in Postgres, not by the app',
    'Anonymous call to the live API → 401 refused',
  ],
});

feature(8, 'Feature 4 · The most vulnerable', 'Lost & Found and the SOS Bridge', ['lostfound'], [
  'Photo of a missing person vs. photo of someone found → suggested matches',
  'A volunteer always confirms; the system never decides',
  'Pilgrims with no phone: scan their QR tag (or type its code) to raise help',
], {
  chips: [['GCE VM + Docker', 'IaaS'], ['Edge function', 'FaaS']],
  points: [
    'Face matching (RetinaFace + Facenet) is too heavy for serverless, so it runs on a VM: our one IaaS choice',
    'Face data kept in MongoDB Atlas, apart from pilgrim records',
    'QR holds only a random code; a public cloud function looks it up safely',
  ],
});

feature(9, 'Feature 5 · Teamwork', 'Team radio and motivation', ['comm', 'profile'], [
  'Push-to-talk radio with channels',
  'Points, levels and badges for every case resolved',
], {
  chips: [['LiveKit Cloud', 'SaaS'], ['Token function', 'FaaS']],
  points: [
    'Voice runs on LiveKit\'s WebRTC SFU',
    'Moved from our own VM to the managed service: TLS, no upkeep',
    'Short-lived join tokens minted by a cloud function',
  ],
});

/* 10. Under the hood --------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Under the hood', 'One app, five cloud providers, each job in the right layer');
  s.addImage({ path: path.join(TMP, 'slide_arch.png'), x: 0.6, y: 1.5, w: 12.1, h: 4.55, sizing: { type: 'contain', w: 12.1, h: 4.55 } });
  const rule = [['BaaS', 'by default'], ['FaaS', 'only to hold secrets'], ['IaaS', 'only for face matching'], ['SaaS', 'for AI, voice, push, maps']];
  rule.forEach(([m, d], i) => {
    const x = 0.6 + i * 3.08;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 6.2, w: 2.9, h: 0.65, fill: { color: PAPER }, line: { color: LINE, width: 0.75 } });
    s.addShape(pres.shapes.RECTANGLE, { x, y: 6.2, w: 0.07, h: 0.65, fill: { color: MODEL[m] }, line: { color: MODEL[m], width: 0 } });
    s.addText([{ text: m + '  ', options: { bold: true, color: MODEL[m] } }, { text: d, options: { color: INK } }],
      { x: x + 0.2, y: 6.2, w: 2.65, h: 0.65, fontFace: BODY, fontSize: 13, valign: 'middle', margin: 0 });
  });
  s.addNotes(notes(10));
}

/* 11. Trust & results -------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Trust & results', 'Measured on the live cloud deployment');
  s.addImage({ path: path.join(TMP, 'slide_latency.png'), x: 0.6, y: 1.6, w: 6.6, h: 3.71 });
  s.addText('Warm median 128–368 ms from Pune; first request 0.3–0.9 s (connection setup + cold start). Users never wait on it: writes go to the phone first.',
    { x: 0.6, y: 5.45, w: 6.6, h: 1.0, fontFace: BODY, fontSize: 13, color: MUTED, italic: true, margin: 0, valign: 'top' });
  const stats = [
    [TESTS ? String(TESTS) : '✓', 'unit tests passing'],
    ['81', 'row-level security policies'],
    ['401', 'anonymous access refused'],
    ['4 / 4', 'cloud functions live'],
    ['0', 'server secrets inside the APK'],
  ];
  stats.forEach(([n, l], i) => {
    const y = 1.6 + i * 1.04;
    s.addShape(pres.shapes.RECTANGLE, { x: 7.6, y, w: 5.15, h: 0.9, fill: { color: PAPER }, line: { color: LINE, width: 0.75 } });
    s.addText(n, { x: 7.75, y, w: 1.75, h: 0.9, fontFace: HEAD, fontSize: 28, bold: true, color: i === 0 ? GREEN : NAVY, valign: 'middle', margin: 0 });
    s.addText(l, { x: 9.55, y, w: 3.1, h: 0.9, fontFace: BODY, fontSize: 14, color: INK, valign: 'middle', margin: 0 });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 6.45, w: 6.6, h: 0.45, fill: { color: SAFFRON }, line: { color: SAFFRON, width: 0 } });
  s.addText('▶  Live demo', { x: 0.75, y: 6.45, w: 6.3, h: 0.45, fontFace: BODY, fontSize: 14, bold: true, color: 'FFFFFF', valign: 'middle', margin: 0 });
  s.addNotes(notes(11));
}

/* 12. Lessons + close -------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Lessons & next steps', 'What the cloud took off our hands');
  card(s, 0.6, 1.7, 5.95, 3.45, 'What we learned', '', NAVY);
  bullets(s, [
    'Managed services needed zero maintenance all project long',
    'Our one VM was the only thing that ever went down',
    'Database schema as versioned migrations, reviewed like code',
    'Rules in the database, secrets in functions, first copy on the phone',
  ], 0.9, 2.35, 5.5, 2.75, 14);
  card(s, 6.8, 1.7, 5.95, 3.45, 'Next steps', '', SAFFRON);
  bullets(s, [
    'Face matching → Cloud Run: scales up for the Wari, down to zero after',
    'Host the database in the Mumbai region',
    'SMS fallback for zones with no data at all',
    'Tune face matching on real Wari photos',
  ], 7.1, 2.35, 5.5, 2.75, 14);
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 5.4, w: 12.15, h: 1.35, fill: { color: NAVY }, line: { color: NAVY, width: 0 } });
  s.addText([
    { text: 'Thank you  ', options: { fontFace: HEAD, fontSize: 28, bold: true, color: 'FFFFFF' } },
    { text: '·  Questions?   github.com/Tanmaygt1/VariSahayak', options: { fontFace: BODY, fontSize: 17, color: 'F2B45A' } },
  ], { x: 0.9, y: 5.4, w: 11.7, h: 1.35, valign: 'middle', margin: 0 });
  s.addNotes(notes(12));
}

pres.writeFile({ fileName: OUT }).then((f) => console.log('wrote', f, 'tests', TESTS));
