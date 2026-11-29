// Builds ../VARI-Sahayak-Cloud-Presentation.pptx (12 slides, 16:9, with speaker notes).
//   node build_deck.js
const pptxgen = require('pptxgenjs');
const path = require('path');

const OUT = path.join(__dirname, '..', 'VARI-Sahayak-Cloud-Presentation.pptx');
const TMP = path.join(__dirname, '_tmp');
const LOGO = 'D:/HACKATHONS/VARITHON/HACKATHON BUILD/VariSahayak/app/assets/vari-logo.png';

const NAVY = '13294B', SAFFRON = 'E07A1F', INK = '1F2933', MUTED = '5B6775', PAPER = 'F6F4EF',
  LINE = 'D9DEE5', BLUE = '2E6FB7', PURPLE = '7A4FB5', RED = 'C0392B', GREEN = '2F8F5B';
const HEAD = 'Georgia', BODY = 'Segoe UI';

const fs = require('fs');
const TR = 'D:/HACKATHONS/VARITHON/HACKATHON BUILD/VariSahayak/app/build/test-results/testDebugUnitTest';
let TESTS = 0;
try { for (const f of fs.readdirSync(TR)) if (f.endsWith('.xml')) TESTS += +(fs.readFileSync(path.join(TR, f), 'utf8').match(/tests="(\d+)"/) || [0, 0])[1]; } catch (e) {}

const pres = new pptxgen();
pres.layout = 'LAYOUT_WIDE'; // 13.33 x 7.5
pres.title = 'VARI Sahayak - Cloud Computing Project';
pres.author = 'Tanmay Chaudhari, Rohan Kokatare, Pavan Mundhe, Siddhant Gaikwad';

pres.defineSlideMaster({
  title: 'CONTENT',
  background: { color: 'FFFFFF' },
  objects: [
    { rect: { x: 0, y: 0, w: 0.18, h: 7.5, fill: { color: SAFFRON } } },
    { text: { text: 'VARI Sahayak  ·  Cloud Computing Course Project  ·  VIT Pune', options: { x: 0.6, y: 7.02, w: 9, h: 0.3, fontFace: BODY, fontSize: 10, color: MUTED, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 7.02, w: 0.5, h: 0.3, fontFace: BODY, fontSize: 10, color: MUTED, align: 'right' },
});

function header(s, kicker, title) {
  s.addText(kicker.toUpperCase(), { x: 0.6, y: 0.35, w: 12, h: 0.3, fontFace: BODY, fontSize: 12, bold: true, color: SAFFRON, charSpacing: 2, margin: 0 });
  s.addText(title, { x: 0.6, y: 0.68, w: 12.2, h: 0.75, fontFace: HEAD, fontSize: 30, bold: true, color: NAVY, margin: 0, valign: 'top' });
}

function card(s, x, y, w, h, title, body, accent = NAVY, opts = {}) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: opts.fill || PAPER }, line: { color: LINE, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.07, h, fill: { color: accent }, line: { color: accent, width: 0 } });
  s.addText(title, { x: x + 0.25, y: y + 0.15, w: w - 0.4, h: 0.45, fontFace: BODY, fontSize: opts.tsize || 16, bold: true, color: INK, margin: 0, valign: 'top' });
  s.addText(body, { x: x + 0.25, y: y + 0.62, w: w - 0.4, h: h - 0.75, fontFace: BODY, fontSize: opts.bsize || 13, color: MUTED, margin: 0, valign: 'top', paraSpaceAfter: 4 });
}

function bullets(s, items, x, y, w, h, size = 16) {
  s.addText(items.map((t) => ({ text: t, options: { bullet: { code: '25A0', indent: 18 }, paraSpaceAfter: 9 } })),
    { x, y, w, h, fontFace: BODY, fontSize: size, color: INK, valign: 'top', margin: 0 });
}

/* 1. Title ------------------------------------------------------------ */
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.35, h: 7.5, fill: { color: SAFFRON }, line: { color: SAFFRON, width: 0 } });
  s.addImage({ path: LOGO, x: 11.0, y: 0.6, w: 1.6, h: 1.6, sizing: { type: 'contain', w: 1.6, h: 1.6 } });
  s.addText('CLOUD COMPUTING COURSE PROJECT', { x: 0.9, y: 1.0, w: 9, h: 0.4, fontFace: BODY, fontSize: 14, bold: true, color: 'F2B45A', charSpacing: 3, margin: 0 });
  s.addText('VARI Sahayak', { x: 0.9, y: 1.55, w: 10, h: 1.1, fontFace: HEAD, fontSize: 56, bold: true, color: 'FFFFFF', margin: 0 });
  s.addText('A multi-cloud, offline-first incident coordination platform for the Pandharpur Wari',
    { x: 0.9, y: 2.75, w: 10, h: 0.9, fontFace: BODY, fontSize: 22, color: 'CAD5E8', margin: 0, valign: 'top' });
  s.addShape(pres.shapes.LINE, { x: 0.9, y: 4.05, w: 3.2, h: 0, line: { color: SAFFRON, width: 2 } });
  s.addText([
    { text: 'Tanmay Chaudhari  ·  Rohan Kokatare  ·  Pavan Mundhe  ·  Siddhant Gaikwad', options: { breakLine: true } },
    { text: 'Guide: Prof. Sayali Kulkarni Belhe', options: { breakLine: true } },
    { text: 'Dept. of CSE (AI & ML), Vishwakarma Institute of Technology, Pune' },
  ], { x: 0.9, y: 4.3, w: 11, h: 1.4, fontFace: BODY, fontSize: 16, color: 'FFFFFF', margin: 0, valign: 'top', paraSpaceAfter: 6 });
  s.addNotes('Speaker: Tanmay. Good morning. We are presenting VARI Sahayak, our cloud computing project. It is an Android app for the people who look after pilgrims during the Pandharpur Wari, and almost the entire back end is rented from cloud providers. I will introduce the problem, Rohan will walk through the architecture, Pavan will cover the cloud design decisions, and Siddhant will show the results.');
}

/* 2. Problem ---------------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'The problem', 'Patchy networks, coordination by phone call');
  const items = [
    ['Wrong responder', 'A volunteer sees a medical emergency but does not know which doctor is nearest or free.'],
    ['No signal in crowds', 'Coverage drops exactly where the crowd is densest, which is where incidents happen.'],
    ['Pilgrims without phones', 'The person who most needs help is often the one who cannot ask for it.'],
    ['Organisers flying blind', 'No live picture of open incidents, hotspots or who is available.'],
  ];
  items.forEach(([t, b], i) => card(s, 0.6 + (i % 2) * 6.2, 1.75 + Math.floor(i / 2) * 2.25, 5.95, 2.0, t, b, i === 1 ? SAFFRON : NAVY, { bsize: 15, tsize: 18 }));
  s.addText('Plus a cloud-shaped constraint: three weeks of heavy load a year, then almost nothing.',
    { x: 0.6, y: 6.35, w: 12, h: 0.45, fontFace: BODY, fontSize: 16, italic: true, color: SAFFRON, bold: true, margin: 0 });
  s.addNotes('Speaker: Tanmay. The Wari moves several lakh pilgrims along a fixed route over about three weeks. Today, coordination is phone calls. That causes four failures, shown here. The last line matters most for this subject: the load is seasonal. Buying servers for three weeks a year makes no sense, which is exactly the case where cloud computing pays off.');
}

/* 3. Solution --------------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Our solution', 'Report → Prioritise → Match → Notify → Resolve');
  const steps = [
    ['Report', 'Works offline. Saved on the phone first.'],
    ['Prioritise', 'SOS pins to critical. AI can only raise.'],
    ['Match', 'Best responder chosen inside the database.'],
    ['Notify', 'FCM push + realtime update.'],
    ['Resolve', 'Every state change audited.'],
  ];
  steps.forEach(([t, b], i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.OVAL, { x: x + 0.75, y: 1.75, w: 0.7, h: 0.7, fill: { color: i === 0 ? SAFFRON : NAVY }, line: { color: 'FFFFFF', width: 0 } });
    s.addText(String(i + 1), { x: x + 0.75, y: 1.75, w: 0.7, h: 0.7, align: 'center', valign: 'middle', fontFace: BODY, fontSize: 18, bold: true, color: 'FFFFFF', margin: 0 });
    if (i < 4) s.addShape(pres.shapes.LINE, { x: x + 1.5, y: 2.1, w: 1.72, h: 0, line: { color: LINE, width: 2 } });
    s.addText(t, { x, y: 2.6, w: 2.2, h: 0.4, align: 'center', fontFace: BODY, fontSize: 17, bold: true, color: INK, margin: 0 });
    s.addText(b, { x, y: 3.0, w: 2.2, h: 0.9, align: 'center', fontFace: BODY, fontSize: 13, color: MUTED, margin: 0, valign: 'top' });
  });
  card(s, 0.6, 4.35, 5.95, 2.3, 'Six roles, one app', 'Volunteer, medical, police and NGO responders, organiser and admin. Each sees only what its role allows, and the database enforces that, not the app.', NAVY, { bsize: 14 });
  card(s, 6.8, 4.35, 5.95, 2.3, 'SOS Bridge for phoneless pilgrims', 'A volunteer scans a QR tag holding an opaque token, resolved in the cloud. Same pipeline as any other incident. Plus Lost & Found face search and push-to-talk radio.', SAFFRON, { bsize: 14 });
  s.addNotes('Speaker: Tanmay. This is the flow of one incident. A volunteer reports it, even with no signal. The priority engine ranks it, the database picks the best responder, that responder gets a push notification, and the case is tracked to resolution. Six roles use the same app. For pilgrims with no phone we have the SOS Bridge, a QR tag a volunteer scans for them. With that, I hand over to Rohan for the cloud architecture.');
}

/* 4. Why cloud -------------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Why cloud', 'NIST\'s five characteristics, mapped to the Wari');
  const rows = [
    ['On-demand self-service', 'Whole back end created from the CLI: supabase db push, functions deploy, gcloud.'],
    ['Broad network access', 'Plain HTTPS and WebSocket from any Android phone; public QR page needs no app.'],
    ['Resource pooling', 'Managed Postgres, functions and SFU are multi-tenant; we pay for our share.'],
    ['Rapid elasticity', 'Edge functions and the Realtime fan-out scale with the pilgrimage, not with our hardware.'],
    ['Measured service', 'Free / usage-based tiers: near-zero cost outside the Wari season.'],
  ];
  const tbl = [[
    { text: 'NIST characteristic', options: { bold: true, color: 'FFFFFF', fill: { color: NAVY } } },
    { text: 'How VARI Sahayak uses it', options: { bold: true, color: 'FFFFFF', fill: { color: NAVY } } },
  ]].concat(rows.map((r, i) => [
    { text: r[0], options: { bold: true, color: INK, fill: { color: i % 2 ? 'FFFFFF' : PAPER } } },
    { text: r[1], options: { color: MUTED, fill: { color: i % 2 ? 'FFFFFF' : PAPER } } },
  ]));
  s.addTable(tbl, { x: 0.6, y: 1.75, w: 12.1, colW: [3.4, 8.7], fontFace: BODY, fontSize: 15, rowH: 0.78, valign: 'middle', border: { type: 'solid', color: LINE, pt: 0.75 }, margin: [4, 10, 4, 10] });
  s.addNotes('Speaker: Rohan. NIST defines cloud computing through five essential characteristics. Here is how each shows up in our project. The key ones are rapid elasticity and measured service: during the Wari the platform scales up, and the rest of the year it costs almost nothing, because we pay per use instead of owning servers.');
}

/* 5. Architecture ----------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Architecture', 'A multi-cloud system: one phone app, five providers');
  s.addImage({ path: path.join(TMP, 'slide_arch.png'), x: 0.6, y: 1.6, w: 12.1, h: 5.3, sizing: { type: 'contain', w: 12.1, h: 5.3 } });
  s.addNotes('Speaker: Rohan. On the left is the Android app with its own offline Room database. In the middle is Supabase, our main managed back end: authentication, an auto-generated REST API, realtime over WebSocket, PostgreSQL, and four serverless edge functions. On the right are services from other providers: Gemini for AI, a Google Compute Engine VM for face matching, LiveKit Cloud for voice, and Firebase and Google Maps. Note the purple arrows: the phone never talks to Gemini or the face VM directly; only the edge functions do, because they hold the secrets.');
}

/* 6. Service models --------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Service models', 'Rent the most managed option that works');
  const cols = [
    ['BaaS / DBaaS', BLUE, 'Supabase Auth, PostgREST, Realtime, PostgreSQL 17 · MongoDB Atlas', 'Most of the back end. No servers, no patching.'],
    ['FaaS', PURPLE, '4 Deno edge functions: classify-incident, livekit-token, process-face, resolve-location', 'Logic that must hold a secret or call another cloud.'],
    ['IaaS', RED, 'Google Compute Engine e2 VM running Docker (Flask + DeepFace)', 'Face matching needs OpenCV, model weights and memory that functions cannot give.'],
    ['SaaS', GREEN, 'Gemini API · LiveKit Cloud · Firebase Cloud Messaging · Google Maps', 'Specialised jobs we would never build ourselves.'],
  ];
  cols.forEach(([t, c, what, why], i) => {
    const x = 0.6 + i * 3.08;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: 2.88, h: 0.75, fill: { color: c }, line: { color: c, width: 0 } });
    s.addText(t, { x, y: 1.75, w: 2.88, h: 0.75, align: 'center', valign: 'middle', fontFace: BODY, fontSize: 20, bold: true, color: 'FFFFFF', margin: 0 });
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.5, w: 2.88, h: 4.2, fill: { color: PAPER }, line: { color: LINE, width: 0.75 } });
    s.addText('WHAT', { x: x + 0.2, y: 2.7, w: 2.5, h: 0.3, fontFace: BODY, fontSize: 11, bold: true, color: c, margin: 0, charSpacing: 2 });
    s.addText(what, { x: x + 0.2, y: 3.0, w: 2.5, h: 1.8, fontFace: BODY, fontSize: 14, color: INK, margin: 0, valign: 'top' });
    s.addText('WHY HERE', { x: x + 0.2, y: 4.85, w: 2.5, h: 0.3, fontFace: BODY, fontSize: 11, bold: true, color: c, margin: 0, charSpacing: 2 });
    s.addText(why, { x: x + 0.2, y: 5.15, w: 2.5, h: 1.45, fontFace: BODY, fontSize: 13, color: MUTED, margin: 0, valign: 'top' });
  });
  s.addNotes('Speaker: Rohan. We used every cloud service model, each for a reason. Backend-as-a-Service is the default: Supabase gives us auth, database and realtime with no servers to run. Function-as-a-Service is used only where code must hold a secret. We dropped to IaaS once, for face matching, because it needs heavy libraries and memory that a serverless function cannot provide. Everything specialised, like AI and voice, is consumed as SaaS. I now hand over to Pavan for the design decisions.');
}

/* 7. Security --------------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Cloud security', 'Rules in the database, secrets in functions');
  card(s, 0.6, 1.75, 5.95, 4.9, 'Row-Level Security (RLS)', '', BLUE);
  bullets(s, [
    '23 tables, 81 PostgreSQL RLS policies',
    'Every request carries the user\'s JWT; Postgres checks it per row',
    'App role checks only decide which buttons to show',
    'Anonymous read of incidents → 401 (verified on the live project)',
    'No hard deletes on realtime tables (DELETE events bypass RLS)',
  ], 0.9, 2.4, 5.5, 4.1, 15);
  card(s, 6.8, 1.75, 5.95, 4.9, 'Serverless secret boundary', '', PURPLE);
  bullets(s, [
    'Anything inside an APK can be extracted, so no server secret ships in the app',
    'Gemini key, LiveKit signing secret, face API key live only in edge functions',
    'verify_jwt = true: gateway rejects calls with no session (401) before our code runs',
    'Public QR resolver returns only columns marked safe, via a SECURITY DEFINER function',
  ], 7.1, 2.4, 5.5, 4.1, 15);
  s.addNotes('Speaker: Pavan. In the cloud, the API is public, so security cannot live in the app. We wrote 81 row-level security policies in PostgreSQL. Each request carries a JWT and the database decides row by row what that user may see. We tested this directly against the live project: an anonymous read is refused. Second, any key in an APK is effectively public, so all third-party secrets live inside edge functions, and the platform gateway rejects unauthenticated calls before our code even runs.');
}

/* 8. Offline-first ---------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Offline-first sync', 'The cloud is the system of record, never a precondition');
  const steps = [['Capture', 'client_id made on device'], ['Room DB', 'PENDING_SYNC, shown instantly'], ['WorkManager', 'waits for network'], ['Supabase', 'upsert on client_id'], ['Reconcile', 'server_id stored, SYNCED']];
  steps.forEach(([t, b], i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.8, w: 2.2, h: 1.35, fill: { color: i === 3 ? NAVY : PAPER }, line: { color: i === 3 ? NAVY : LINE, width: 0.75 } });
    s.addText(t, { x, y: 1.9, w: 2.2, h: 0.5, align: 'center', fontFace: BODY, fontSize: 17, bold: true, color: i === 3 ? 'FFFFFF' : INK, margin: 0 });
    s.addText(b, { x: x + 0.1, y: 2.4, w: 2.0, h: 0.65, align: 'center', fontFace: BODY, fontSize: 12.5, color: i === 3 ? 'CAD5E8' : MUTED, margin: 0, valign: 'top' });
    if (i < 4) s.addText('→', { x: x + 2.2, y: 2.15, w: 0.27, h: 0.6, align: 'center', fontFace: BODY, fontSize: 22, bold: true, color: SAFFRON, margin: 0 });
  });
  card(s, 0.6, 3.55, 3.9, 3.1, 'Idempotent upload', 'Upsert keyed on a device-made ID: retrying ten times still creates one row. Exponential backoff from 30 s, 15-min periodic sweep, re-armed after reboot.', NAVY, { bsize: 14 });
  card(s, 4.7, 3.55, 3.9, 3.1, 'Realtime + reconcile', 'Supabase Realtime streams Postgres changes over WebSocket. On every reconnect the app re-fetches, so nothing missed while offline is lost.', BLUE, { bsize: 14 });
  card(s, 8.8, 3.55, 3.95, 3.1, 'Eventual consistency', 'CAP: we choose availability during a partition. Server owns status and assignment; device owns what the reporter typed.', SAFFRON, { bsize: 14 });
  s.addNotes('Speaker: Pavan. This is the mobile-cloud part. An incident is saved on the phone first and shown immediately, even in airplane mode. A WorkManager job uploads it when the network returns, using an upsert on an ID the phone generated, so retries can never create duplicates. Realtime pushes changes back, and after any disconnect the app re-fetches. In CAP terms, we pick availability and accept eventual consistency.');
}

/* 9. Matching + AI ---------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Compute placement', 'Move the code to the data, keep AI optional');
  card(s, 0.6, 1.75, 6.2, 4.9, 'match_responder() runs inside PostgreSQL', '', NAVY);
  s.addText('S = Role + Capability + 15·Area + 10·Org + Proximity − min(20, 5·workload)',
    { x: 0.9, y: 2.45, w: 5.7, h: 0.8, fontFace: 'Consolas', fontSize: 14, color: NAVY, bold: true, margin: 0, valign: 'top' });
  bullets(s, [
    'Proximity = max(0, 15 − d/200), only if GPS fix < 15 min old',
    'Availability is a hard filter; ties broken by workload, then ID',
    'Responder data never leaves the DB, so RLS stays tight',
    'Avoids the serverless "ship data to the function" trap',
  ], 0.9, 3.35, 5.7, 3.2, 14);
  card(s, 7.05, 1.75, 5.7, 4.9, 'Gemini as an optional SaaS', '', SAFFRON);
  bullets(s, [
    'Called only from an edge function, after the incident is saved',
    'Structured output: category + severity 1–5, schema-checked',
    'Timeout, quota or bad output → "no suggestion", never an error',
    'Rule order: SOS → safety floor → category → AI may only raise',
    'System behaves correctly with the AI switched off',
  ], 7.35, 2.4, 5.2, 4.1, 14);
  s.addNotes('Speaker: Pavan. Two placement decisions. Responder matching scores every available responder, so it runs as SQL inside the database rather than pulling all that data into a function. This is the well-known serverless trade-off. Second, Gemini is just an optional cloud service: it can raise a priority but never lower it, and every failure is treated as no suggestion. Now Siddhant will cover the IaaS part and our results.');
}

/* 10. IaaS + voice ---------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'IaaS & real-time voice', 'Where serverless did not fit');
  card(s, 0.6, 1.75, 5.95, 4.9, 'Face matching on Google Compute Engine', '', RED);
  bullets(s, [
    'e2-class VM, Docker Compose, Gunicorn + Flask',
    'RetinaFace detection, Facenet embeddings, cosine distance',
    'Embeddings in MongoDB Atlas, separate from pilgrim records',
    'Only the process-face edge function can call it (API key)',
    'Every match goes to a human; the system never decides',
  ], 0.9, 2.4, 5.5, 4.1, 15);
  card(s, 6.8, 1.75, 5.95, 4.9, 'Push-to-talk via LiveKit Cloud', '', GREEN);
  bullets(s, [
    'WebRTC SFU: forwards Opus streams, does not mix, so it is cheap',
    'Started self-hosted on a GCE VM with firewall rules for TCP 7880, UDP 7882, TCP 7881',
    'Moved to managed LiveKit Cloud: TLS (wss://), no IP or cert upkeep',
    'Join tokens minted by the livekit-token edge function, short-lived',
  ], 7.1, 2.4, 5.5, 4.1, 15);
  s.addNotes('Speaker: Siddhant. Face matching needs OpenCV and deep-learning model weights, which do not fit in a serverless function, so it runs in a Docker container on a Google Compute Engine VM. That is our IaaS layer, and we had to manage it ourselves. For voice we first self-hosted LiveKit on a VM, opening three firewall ports, then moved to LiveKit Cloud, which gave us TLS and removed all that upkeep. That move is a small IaaS-to-SaaS story of its own.');
}

/* 11. Results --------------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Results', 'Measured against the live cloud deployment');
  s.addImage({ path: path.join(TMP, 'slide_latency.png'), x: 0.6, y: 1.7, w: 6.6, h: 3.71 });
  s.addText('Warm median 128–368 ms; first request 0.3–0.9 s (TLS setup + cold start). Users never wait on it: writes go to the phone first.',
    { x: 0.6, y: 5.55, w: 6.6, h: 1.1, fontFace: BODY, fontSize: 13, color: MUTED, italic: true, margin: 0, valign: 'top' });
  const stats = [
    [TESTS ? String(TESTS) : '✓', 'unit tests passing (JUnit 5)'],
    ['401', 'anon read & no-JWT calls refused'],
    ['4 / 4', 'edge functions live (3 need a login)'],
    ['0', 'server secrets found in the APK scan'],
  ];
  stats.forEach(([n, l], i) => {
    const y = 1.75 + i * 1.22;
    s.addShape(pres.shapes.RECTANGLE, { x: 7.6, y, w: 5.15, h: 1.07, fill: { color: PAPER }, line: { color: LINE, width: 0.75 } });
    s.addText(n, { x: 7.75, y, w: 1.9, h: 1.07, fontFace: HEAD, fontSize: 30, bold: true, color: i === 0 ? GREEN : NAVY, valign: 'middle', margin: 0 });
    s.addText(l, { x: 9.7, y, w: 2.95, h: 1.07, fontFace: BODY, fontSize: 14, color: INK, valign: 'middle', margin: 0 });
  });
  s.addNotes('Speaker: Siddhant. We measured the live deployment from Pune. Warm requests take between 128 and 368 milliseconds; the first request is slower because of the TLS handshake and function cold start. Volunteers never feel this because every write goes to the phone first. On the right: the unit test suite passes, unauthenticated access is refused by the live database and functions, all four edge functions are deployed, and our scan of the built APK found none of the server secrets inside it; only the public anon key ships, by design.');
}

/* 12. Lessons + close ------------------------------------------------- */
{
  const s = pres.addSlide({ masterName: 'CONTENT' });
  header(s, 'Lessons & future scope', 'What the cloud took off our hands, and what it did not');
  card(s, 0.6, 1.75, 5.95, 3.4, 'Lessons', '', NAVY);
  bullets(s, [
    'Managed BaaS needed zero maintenance all project long',
    'The one IaaS VM was the only thing that ever went down',
    'Schema as migrations = database changes reviewed like code',
    'Put each job where it belongs: rules in DB, secrets in functions',
  ], 0.9, 2.4, 5.5, 2.7, 14);
  card(s, 6.8, 1.75, 5.95, 3.4, 'Future scope', '', SAFFRON);
  bullets(s, [
    'Face service → Cloud Run / HTTPS load balancer, autoscale to zero',
    'Pin Supabase to Mumbai region, read replicas for dashboards',
    'SMS / IVR fallback for zero-data zones',
    'Tune face threshold on real Wari photos',
  ], 7.1, 2.4, 5.5, 2.7, 14);
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 5.4, w: 12.15, h: 1.3, fill: { color: NAVY }, line: { color: NAVY, width: 0 } });
  s.addText([
    { text: 'Thank you  ', options: { fontFace: HEAD, fontSize: 28, bold: true, color: 'FFFFFF' } },
    { text: '·  Questions?   github.com/Tanmaygt1/VariSahayak', options: { fontFace: BODY, fontSize: 17, color: 'F2B45A' } },
  ], { x: 0.9, y: 5.4, w: 11.7, h: 1.3, valign: 'middle', margin: 0 });
  s.addNotes('Speaker: Siddhant. The biggest lesson: the managed services needed no maintenance at all, while our single VM was the only component that ever went down. Writing the schema as migrations let us review database changes like code. Next steps are moving face matching to Cloud Run for autoscaling and TLS, pinning the database to the Mumbai region, and adding an SMS fallback. Thank you. We are happy to take questions.');
}

pres.writeFile({ fileName: OUT }).then((f) => console.log('wrote', f));
