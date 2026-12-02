"""One speaker pack per team member, built from script.json and the exported deck PDF.

Writes ../Team Packs/<n>-<Name>-Speaker-Pack.docx. Prof. Sayali Kulkarni Belhe is the guide and
presents nothing, so she appears only on the cover line.
"""
import glob
import json
import os
import xml.etree.ElementTree as ET

import fitz
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, ".."))
OUTDIR = os.path.join(ROOT, "Team Packs")
SLIDES = os.path.join(HERE, "_tmp", "slides")
REPO = r"D:\HACKATHONS\VARITHON\HACKATHON BUILD\VariSahayak"
os.makedirs(OUTDIR, exist_ok=True)
os.makedirs(SLIDES, exist_ok=True)

tests = sum(int(ET.parse(f).getroot().get("tests")) for f in
            glob.glob(os.path.join(REPO, "app", "build", "test-results", "testDebugUnitTest", "TEST-*.xml")))
TESTS = str(tests) if tests else "all"

deck = fitz.open(os.path.join(ROOT, "VARI-Sahayak-Cloud-Presentation.pdf"))
for i, page in enumerate(deck, 1):
    page.get_pixmap(dpi=110).save(os.path.join(SLIDES, f"s{i}.png"))

SCRIPT = {s["slide"]: s for s in json.load(open(os.path.join(HERE, "script.json"), encoding="utf-8"))}

NAVY = RGBColor(0x13, 0x29, 0x4B)
SAFFRON = RGBColor(0xE0, 0x7A, 0x1F)
MUTED = RGBColor(0x5B, 0x67, 0x75)

PEOPLE = [
    # key, full name, slides, part, time, receives from, hands to
    ("Tanmay", "Tanmay Pramod Chaudhari", [1, 2, 3], "Introduction: opening, the problem, meet the app",
     "about 2.5 min + 3 min demo", None, "Rohan"),
    ("Rohan", "Rohan Gangaram Kokatare", [4, 5, 6], "Life of an incident, offline reporting, responder matching",
     "about 3 min", "Tanmay", "Pavan"),
    ("Pavan", "Pavan Sanjay Mundhe", [7, 8, 9], "Live map and security, Lost & Found and SOS Bridge, team radio",
     "about 2.75 min", "Rohan", "Siddhant"),
    ("Siddhant", "Siddhant Santosh Gaikwad", [10, 11, 12], "Architecture, results, lessons, then Q&A",
     "about 3 min", "Pavan", "Tanmay (live demo)"),
]

KEY_POINTS = {
    1: ["An Android app for volunteers, police, doctors and NGOs on the Pandharpur Wari.",
        "Only the app runs on our hardware; everything behind it is rented from cloud providers.",
        "Say who presents what next."],
    2: ["Four failures today: nobody knows the nearest free doctor, network dies in crowds, many "
        "pilgrims have no smartphone, organisers have no live picture.",
        "Load is three heavy weeks then almost nothing, so renting beats buying servers."],
    3: ["Real screenshots against the live cloud back end: home, report form, live map.",
        "6 roles, 3 languages (English, Marathi, Hindi), works with no signal."],
    4: ["Phone saves the first copy, then Supabase (managed PostgreSQL) stores it.",
        "A function asks Gemini for a priority hint; the database picks the responder.",
        "Firebase pushes the alert; Realtime updates every screen until resolved."],
    5: ["The phone gives the incident an ID and saves it locally first, even in airplane mode.",
        "WorkManager uploads later with an upsert on that ID: ten retries, still one row.",
        "CAP: we choose availability, consistency follows when the network returns."],
    6: ["Score = role + skills + area + organisation + distance - workload.",
        "The score runs as SQL inside the database: move code to the data.",
        "Gemini can only raise priority, never lower it; SOS is always critical; works without Gemini."],
    7: ["Live map of open incidents plus the two palkhis.",
        "Supabase Realtime: database changes pushed over WebSocket, no refresh.",
        "81 row-level security policies in the database decide who sees what, not the app."],
    8: ["Lost & Found: system suggests face matches, a human always confirms.",
        "Face matching is too heavy for a serverless function, so Docker on a Google Compute Engine "
        "VM: our only IaaS piece.",
        "SOS Bridge: QR tag holds only a random code; a cloud function looks it up."],
    9: ["Push-to-talk radio on LiveKit Cloud (managed); we moved off our own VM for encryption and "
        "no upkeep.",
        "Points and badges keep volunteers going for three weeks."],
    10: ["Whole system on one page: app, Supabase in the middle, other providers on the right.",
         "BaaS by default, functions only to hold secrets, VM only for faces, SaaS for AI, voice, "
         "push and maps."],
    11: ["Warm requests 128-368 ms from Pune; first request slower (setup + cold start).",
         f"{TESTS} unit tests pass; anonymous access refused; no server secrets inside the APK.",
         "Hand over to the live demo."],
    12: ["Managed services needed no maintenance; our one VM was the only thing that went down.",
         "Next: face matching on Cloud Run, database in the Mumbai region, SMS fallback.",
         "Thank the panel and open questions."],
}

QA = {
    "Tanmay": [
        ("Which cloud service models did you use?",
         "All of them. BaaS and DBaaS (Supabase, MongoDB Atlas), FaaS (4 edge functions), IaaS (a Compute "
         "Engine VM running Docker) and SaaS (Gemini, LiveKit Cloud, Firebase messaging, Google Maps)."),
        ("Which deployment model is it?",
         "Public cloud, and multi-cloud, because it uses Supabase, Google Cloud, MongoDB and LiveKit together. "
         "Not hybrid, since nothing runs on-premises."),
        ("Why Supabase and not Firebase?",
         "Our data is relational (incidents, assignments, responders) and matching is a SQL query. Supabase "
         "gives real PostgreSQL with row-level security. We still use Firebase for push notifications."),
        ("Why cloud at all for this problem?",
         "The load is seasonal: about three weeks a year. Pay-per-use means we are not paying for idle "
         "servers for the other eleven months."),
        ("How much does it cost?",
         "Free or usage-based tiers everywhere. The only always-on cost is the small VM, and it can be "
         "stopped outside the event."),
    ],
    "Rohan": [
        ("How do you avoid duplicate incidents when the network is flaky?",
         "The phone generates the incident ID before any upload and the server does an upsert on it. "
         "Sending it many times still gives one row, so the upload is idempotent."),
        ("What if two people edit the same incident offline?",
         "Ownership rules: the server owns status, priority and assignment; the reporter's device owns the "
         "text they typed. A record waiting to sync is never overwritten by an older server copy."),
        ("What is CAP and where does your system sit?",
         "During a network partition you keep either consistency or availability. We keep availability, so "
         "people can report offline, and the data becomes consistent when the network returns."),
        ("Why calculate the match in SQL instead of a function?",
         "A function would have to download every responder's location and workload first. Running it in "
         "the database avoids moving that data and avoids giving clients access to other people's positions."),
        ("What if Gemini is down?",
         "Nothing breaks. The incident is already saved, the rule-based priority engine still runs, and the "
         "function returns 'no suggestion'. AI can only raise a priority."),
        ("What is WorkManager?",
         "Android's library for background work that must eventually run. Ours waits for a network, retries "
         "with backoff from 30 s, and is rescheduled after a reboot."),
    ],
    "Pavan": [
        ("What is row-level security?",
         "A PostgreSQL feature where each table has policies that filter rows per user. The database reads "
         "the user from the JWT and returns only the rows the policy allows. We have 81 policies."),
        ("Your anon key is inside the APK. Is that a leak?",
         "No. The anon key is meant to be public; it only identifies the app. What a caller can do is "
         "controlled by RLS. The real secrets (service role, Gemini, LiveKit, face API) are never in the app."),
        ("What does Realtime use underneath?",
         "Supabase Realtime reads PostgreSQL's write-ahead log and pushes row changes to subscribed phones "
         "over a WebSocket. When a phone reconnects it re-fetches anything it missed."),
        ("Why not run face matching as a serverless function?",
         "It needs OpenCV, TensorFlow model weights, more memory and a longer run time than an edge function "
         "allows. A Docker container on a VM fits."),
        ("Is face data safe?",
         "Embeddings are stored in MongoDB Atlas, separate from pilgrim records. Only one edge function can "
         "call the face service, with an API key, and a human confirms every match."),
        ("What is an SFU?",
         "A Selective Forwarding Unit. Each speaker sends one audio stream and the server forwards it to "
         "listeners without mixing, so it stays cheap even with many listeners."),
    ],
    "Siddhant": [
        ("What is serverless? Is there really no server?",
         "There are servers, but the provider runs and scales them. We deploy only functions; they run on "
         "demand and are billed per call."),
        ("What is a cold start? Did you see one?",
         "The delay when a function runs for the first time and the platform starts a new instance. Our first "
         "requests took 0.3-0.9 s against warm medians of 128-368 ms; part of that is also TLS setup."),
        ("How did you measure latency?",
         "Twelve requests per endpoint from a home broadband connection in Pune; first request reported "
         "separately, median and p90 over the rest."),
        ("How would you scale for the Wari season?",
         "The managed parts scale on their own. The VM does not, so we would move face matching to Cloud Run "
         "or a managed instance group behind a load balancer."),
        ("How is the infrastructure reproducible?",
         "The schema is 7 versioned SQL migrations in git; supabase db push applies them and supabase db reset "
         "rebuilds from nothing. Functions deploy from the repo and secrets are set with the CLI. The VM runs "
         "a docker-compose file."),
        ("What was the biggest lesson?",
         "The managed services needed no maintenance; the one VM we managed ourselves was the only part that "
         "went down. That is the practical difference between IaaS and BaaS."),
    ],
}

NUMBERS = {
    "Tanmay": [("Roles / languages", "6 roles · English, Marathi, Hindi"),
               ("Providers", "Supabase, Google Cloud, MongoDB Atlas, LiveKit, Google (Gemini, FCM, Maps)"),
               ("Client", "160 Kotlin files, about 28,700 lines")],
    "Rohan": [("Sync", "Upsert on client_id · backoff from 30 s · 15-min periodic sweep"),
              ("Matching", "S = Role + Capability + 15·Area + 10·Org + Proximity − min(20, 5·workload)"),
              ("Proximity", "P = max(0, 15 − d/200), d in metres; 0 if last location > 15 min old"),
              ("AI", "gemini-3.5-flash-lite · severity 1-5 · can only raise priority")],
    "Pavan": [("Database", "PostgreSQL 17 · 23 tables · 81 RLS policies · 51 SQL functions"),
              ("Face matching", "RetinaFace + FaceNet · cosine distance, cut-off 0.40 · GCE e2 VM in Docker"),
              ("Radio", "LiveKit Cloud SFU · join token valid 600 s")],
    "Siddhant": [("Latency", "Warm median 128-368 ms · first request 0.3-0.9 s"),
                 ("Tests", f"{TESTS} JVM unit tests, 0 failures"),
                 ("Serverless", "4 edge functions: classify-incident, livekit-token, process-face, resolve-location"),
                 ("Infra as code", "7 SQL migrations · docker compose on the VM")],
}


def shade(cell, hexcolor):
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexcolor)
    cell._tc.get_or_add_tcPr().append(sh)


def new_doc():
    doc = Document()
    for s in doc.sections:
        s.left_margin = s.right_margin = Inches(0.85)
        s.top_margin = s.bottom_margin = Inches(0.75)
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    for name, size in (("Heading 1", 15), ("Heading 2", 12.5), ("Title", 24)):
        h = doc.styles[name]
        h.font.name = "Georgia"
        h.font.size = Pt(size)
        h.font.color.rgb = NAVY
        h.font.bold = True
        rf = h.element.get_or_add_rPr().find(qn("w:rFonts"))
        if rf is not None:
            for a in list(rf.attrib):
                del rf.attrib[a]
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rf.set(qn(a), "Georgia")
    return doc


def para(doc, text, bold=False, italic=False, color=None, size=None, after=6, indent=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold, r.italic = bold, italic
    if color:
        r.font.color.rgb = color
    if size:
        r.font.size = Pt(size)
    p.paragraph_format.space_after = Pt(after)
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    return p


def table(doc, header, rows, widths, highlight=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        shade(c, "13294B")
    for ri, row in enumerate(rows, 1):
        for ci, v in enumerate(row):
            c = t.rows[ri].cells[ci]
            c.text = v
            if highlight is not None and ri - 1 == highlight:
                shade(c, "FBE3C8")
                c.paragraphs[0].runs[0].bold = True
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


ORDER = [("Tanmay Chaudhari", "1–3", "Introduction: opening, the problem, meet the app", "2.5 min"),
         ("Rohan Kokatare", "4–6", "Life of an incident, offline reporting, matching", "3 min"),
         ("Pavan Mundhe", "7–9", "Live map & security, Lost & Found / SOS Bridge, radio", "2.75 min"),
         ("Siddhant Gaikwad", "10–12", "Architecture, results, lessons", "3 min"),
         ("Tanmay Chaudhari", "Demo", "Live app on the phone", "3 min"),
         ("Everyone", "Q&A", "Answer your own area; pass others to the owner", "—")]

DEMO = [
    "Sign in as a volunteer. Say: \"Supabase Auth just issued a JWT; every request now carries it.\"",
    "Airplane mode on. Report a Medical incident: it shows at once as pending sync.",
    "Airplane mode off. The pending badge clears within seconds; show the row once in the Supabase "
    "table editor.",
    "Point out the priority: Medical is High or Critical without any AI (the safety floor).",
    "Change its status from a second account or the dashboard; the phone updates without refresh.",
    "Skip Lost & Found matching live (the face VM is off); explain it from slide 8 if asked.",
    "If anything fails, go back to the slides and describe what would have happened. Do not debug live.",
]

written = []
for n, (key, full, slides, part, time, prev, nxt) in enumerate(PEOPLE, 1):
    doc = new_doc()
    doc.add_paragraph("VARI Sahayak — Speaker Pack", style="Title")
    para(doc, full, bold=True, size=15, color=SAFFRON, after=2)
    para(doc, f"Your slides: {slides[0]}–{slides[-1]}  ·  {part}  ·  {time}", bold=True, after=2)
    para(doc, "Cloud Computing course project · Dept. of CSE (AI & ML), VIT Pune · "
              "Guide: Prof. Sayali Kulkarni Belhe", color=MUTED, after=10)

    doc.add_heading("1. Running order", level=1)
    hl = {"Tanmay": 0, "Rohan": 1, "Pavan": 2, "Siddhant": 3}[key]
    table(doc, ["Speaker", "Slides", "Part", "Time"], [list(r) for r in ORDER], [1.5, 0.65, 3.4, 0.75],
          highlight=hl)
    if prev:
        para(doc, f"You start when {prev} says your name. First line: \"{SCRIPT[slides[0]]['lines'][0]}\"",
             italic=True, color=MUTED)
    para(doc, f"You finish by handing over to {nxt}.", italic=True, color=MUTED)

    doc.add_page_break()
    doc.add_heading("2. Your slides and script", level=1)
    para(doc, "Read the script a few times, then say it in your own words. If you blank out, the key "
              "points are enough. Look at the panel, not the screen.", italic=True, color=MUTED)
    for s in slides:
        item = SCRIPT[s]
        if s != slides[0]:
            doc.add_page_break()
        doc.add_heading(f"Slide {s} — {item['title']}  ({item['minutes']})", level=2)
        doc.add_picture(os.path.join(SLIDES, f"s{s}.png"), width=Inches(5.0))
        para(doc, "Key points", bold=True, color=NAVY, after=2)
        for kp in KEY_POINTS[s]:
            p = doc.add_paragraph(kp, style="List Bullet")
            p.paragraph_format.space_after = Pt(1)
        para(doc, "Script", bold=True, color=NAVY, after=2)
        for ln in item["lines"]:
            para(doc, ln.replace("{TESTS}", TESTS), indent=0.25, after=4)
    doc.add_page_break()

    if key == "Tanmay":
        doc.add_heading("3. Live demo (you drive it, 3 min)", level=1)
        for d in DEMO:
            p = doc.add_paragraph(d, style="List Number")
            p.paragraph_format.space_after = Pt(2)
        sec = 4
    else:
        sec = 3

    doc.add_heading(f"{sec}. Questions likely to come to you", level=1)
    para(doc, "Answer questions about your own slides. If a question is about someone else's part, say "
              "\"my teammate worked on that\" and pass it on.", italic=True, color=MUTED)
    for q, a in QA[key]:
        p = doc.add_paragraph()
        r = p.add_run("Q. " + q)
        r.bold = True
        r.font.color.rgb = NAVY
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.keep_with_next = True
        para(doc, a, after=8)

    doc.add_heading(f"{sec + 1}. Numbers to remember", level=1)
    table(doc, ["What", "Value"], [list(r) for r in NUMBERS[key]], [1.6, 4.7])

    out = os.path.join(OUTDIR, f"{n}-{key}-Speaker-Pack.docx")
    doc.core_properties.title = f"VARI Sahayak speaker pack: {full}"
    doc.core_properties.author = "VARI Sahayak team"
    doc.save(out)
    written.append(out)

print("\n".join(written))
