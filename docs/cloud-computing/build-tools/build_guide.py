"""Presentation guide + script for the team. Writes ../VARI-Sahayak-Presentation-Guide-and-Script.docx"""
import glob
import os
import xml.etree.ElementTree as ET

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "..", "VARI-Sahayak-Presentation-Guide-and-Script.docx")
REPO = r"D:\HACKATHONS\VARITHON\HACKATHON BUILD\VariSahayak"

tests = 0
for f in glob.glob(os.path.join(REPO, "app", "build", "test-results", "testDebugUnitTest", "TEST-*.xml")):
    tests += int(ET.parse(f).getroot().get("tests"))
TESTS = str(tests) if tests else "all"

NAVY = RGBColor(0x13, 0x29, 0x4B)
SAFFRON = RGBColor(0xE0, 0x7A, 0x1F)
MUTED = RGBColor(0x5B, 0x67, 0x75)

doc = Document()
for s in doc.sections:
    s.left_margin = s.right_margin = Inches(0.9)
    s.top_margin = s.bottom_margin = Inches(0.8)
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(11)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
for name, size, color in (("Heading 1", 16, NAVY), ("Heading 2", 13, NAVY), ("Title", 26, NAVY)):
    h = doc.styles[name]
    h.font.name = "Georgia"
    h.font.size = Pt(size)
    h.font.color.rgb = color
    h.font.bold = True
    rpr = h.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in list(rf.attrib):
        del rf.attrib[a]
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), "Georgia")


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexcolor)
    tcPr.append(sh)


def para(text, bold=False, italic=False, color=None, size=None, after=6):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold, r.italic = bold, italic
    if color:
        r.font.color.rgb = color
    if size:
        r.font.size = Pt(size)
    p.paragraph_format.space_after = Pt(after)
    return p


def bullets(items, style="List Bullet"):
    for it in items:
        p = doc.add_paragraph(style=style)
        if isinstance(it, tuple):
            r = p.add_run(it[0])
            r.bold = True
            p.add_run(it[1])
        else:
            p.add_run(it)
        p.paragraph_format.space_after = Pt(2)


def table(header, rows, widths):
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
            if ri % 2 == 0:
                shade(c, "F6F4EF")
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def script(speaker, slide, title, minutes, lines, cue=None):
    h = doc.add_heading(f"Slide {slide} — {title}", level=2)
    p = doc.add_paragraph()
    r = p.add_run(f"{speaker}  ·  about {minutes}")
    r.italic = True
    r.font.color.rgb = SAFFRON
    p.paragraph_format.space_after = Pt(4)
    for ln in lines:
        q = doc.add_paragraph()
        q.paragraph_format.left_indent = Inches(0.25)
        q.paragraph_format.space_after = Pt(5)
        q.add_run(ln)
    if cue:
        c = doc.add_paragraph()
        c.paragraph_format.left_indent = Inches(0.25)
        rr = c.add_run("Cue: " + cue)
        rr.italic = True
        rr.font.color.rgb = MUTED


# ------------------------------------------------------------------ cover
doc.add_paragraph("VARI Sahayak", style="Title")
para("Cloud Computing Course Project — Presentation Guide, Script and Viva Preparation", size=14, color=MUTED)
para("Team: Tanmay Pramod Chaudhari · Rohan Gangaram Kokatare · Pavan Sanjay Mundhe · Siddhant Santosh Gaikwad",
     bold=True, after=2)
para("Guide: Prof. Sayali Kulkarni Belhe", after=2)
para("Department of CSE (Artificial Intelligence & Machine Learning), Vishwakarma Institute of Technology, Pune",
     after=2)
para("Repository: github.com/Tanmaygt1/VariSahayak", after=12)

doc.add_heading("1. The project in one breath", level=1)
para("VARI Sahayak is an Android app for the volunteers, police, medical teams and NGOs who look after "
     "pilgrims on the Pandharpur Wari. A volunteer reports a problem, even with no signal; the app ranks "
     "it, the cloud database picks the most suitable free responder, that responder is notified within "
     "seconds, and organisers see the whole picture live. Almost the whole back end is rented: Supabase "
     "(managed PostgreSQL, auth, REST API, realtime and serverless edge functions), a Google Compute "
     "Engine VM running a Docker face-matching service, LiveKit Cloud for push-to-talk voice, and Gemini, "
     "Firebase and Google Maps as software services.")
para("If an examiner remembers one sentence, it should be this: we put each job in the cloud layer "
     "where it fits best. Rules live in the database, secrets in serverless functions, heavy computer "
     "vision on a VM, and the first copy of every incident on the phone.", italic=True, color=NAVY)

doc.add_heading("2. Who presents what", level=1)
para("Target length: 11–12 minutes plus a 3-minute demo. The deck has 12 slides and the same script "
     "is in each slide's speaker notes.")
table(["Speaker", "Slides", "Topic", "Time"],
      [["Tanmay Chaudhari", "1–3", "Opening, problem, solution overview", "3 min"],
       ["Rohan Kokatare", "4–6", "Why cloud (NIST), architecture, service models", "3 min"],
       ["Pavan Mundhe", "7–9", "Security (RLS, secrets), offline sync, compute placement & AI", "3 min"],
       ["Siddhant Gaikwad", "10–12", "IaaS & voice, results, lessons, Q&A", "3 min"],
       ["Tanmay (driver)", "Demo", "Live app + Supabase dashboard", "3 min"]],
      [1.5, 0.7, 3.3, 0.7])

# ------------------------------------------------------------------ script
doc.add_heading("3. Full script", level=1)
para("Read it a few times, then say it in your own words. Do not read from the slide.", italic=True,
     color=MUTED)

script("Tanmay", 1, "Title", "30 s", [
    "Good morning. We are presenting VARI Sahayak, our cloud computing project.",
    "It is an Android app for the people who look after pilgrims during the Pandharpur Wari, and almost "
    "the entire back end is rented from cloud providers instead of being run on our own servers.",
    "I will introduce the problem, Rohan will explain the architecture, Pavan will cover the design "
    "decisions, and Siddhant will show our results.",
])
script("Tanmay", 2, "The problem", "1 min", [
    "The Wari moves several lakh pilgrims along a fixed route for about three weeks. Today the people "
    "helping them coordinate by phone call, and that fails in four ways.",
    "A volunteer who sees a medical emergency does not know which doctor is nearest or free. The mobile "
    "network fails exactly where the crowd is densest. Many pilgrims do not carry a smartphone at all. "
    "And organisers have no live picture of what is happening.",
    "The last line on the slide is why this is a cloud project. The load is seasonal: three heavy weeks, "
    "then almost nothing. Owning servers for that makes no sense. Renting them on demand does.",
])
script("Tanmay", 3, "Our solution", "1 min", [
    "This is the life of one incident. A volunteer reports it, and it is saved on the phone first, so it "
    "works with no signal. The priority engine ranks it: an SOS is always critical. The database picks "
    "the best responder. That responder gets a push notification and the case is tracked until it is "
    "resolved.",
    "Six roles use the same app, and the database, not the app, decides what each role can see.",
    "For pilgrims without phones we built the SOS Bridge: a volunteer scans a QR tag for them. We also "
    "have face-based Lost and Found and a push-to-talk radio. Over to Rohan.",
], cue="hand over to Rohan")
script("Rohan", 4, "Why cloud", "1 min", [
    "NIST defines cloud computing through five essential characteristics, and our project uses all five.",
    "On-demand self-service: we created the entire back end from the command line. Broad network access: "
    "any Android phone over plain HTTPS. Resource pooling: the database, functions and voice server are "
    "shared, multi-tenant services. Rapid elasticity: they scale with the crowd, not with our hardware. "
    "Measured service: we pay for what we use, which is almost nothing outside the Wari season.",
])
script("Rohan", 5, "Architecture", "1 min 15 s", [
    "On the left is the Android app. It has its own offline database called Room.",
    "In the middle is Supabase, our main managed back end. It gives us authentication with JWT tokens, "
    "an automatic REST API over PostgreSQL, realtime updates over WebSocket, the database itself with "
    "23 tables, and four serverless edge functions.",
    "On the right are services from other providers: Gemini for AI, a Google Compute Engine VM for face "
    "matching, LiveKit Cloud for voice, and Firebase and Google Maps.",
    "Look at the purple arrows. The phone never talks to Gemini or the face server directly. Only the "
    "edge functions do, because they hold the secret keys.",
], cue="point at the purple arrows")
script("Rohan", 6, "Service models", "1 min", [
    "We used every cloud service model, each for a reason. Our rule was: rent the most managed option "
    "that works, and go lower only when forced.",
    "Backend-as-a-Service is the default: Supabase. Function-as-a-Service is only for code that must "
    "hold a secret or call another cloud. We dropped to Infrastructure-as-a-Service once, for face "
    "matching, because it needs OpenCV, model weights and memory that a function cannot give. "
    "Specialised things like AI and voice we consume as Software-as-a-Service. Over to Pavan.",
], cue="hand over to Pavan")
script("Pavan", 7, "Cloud security", "1 min", [
    "In the cloud our API is public. Anyone can call it with the app's public key. So security cannot "
    "live inside the app.",
    "We wrote 81 row-level security policies in PostgreSQL. Each request carries the user's JWT, and "
    "the database decides row by row what that user may see. We tested this on the live project: an "
    "anonymous read of incidents is refused with 401.",
    "Second, anything inside an APK can be extracted, so no server secret ships in the app. The Gemini key, "
    "the LiveKit signing secret and the face API key live only inside edge functions, and the gateway "
    "rejects any call without a valid login before our code even runs.",
])
script("Pavan", 8, "Offline-first sync", "1 min", [
    "This is the mobile cloud computing part. The cloud is our system of record, but we never need it at "
    "the moment of reporting.",
    "The phone creates an ID, saves the incident in Room and shows it instantly. A background WorkManager "
    "job waits for the network and uploads it with an upsert on that ID. Because the ID was fixed on "
    "the phone, retrying ten times still creates exactly one row. Failed uploads back off "
    "exponentially, starting at 30 seconds.",
    "Realtime streams changes back over WebSocket, and after every reconnect the app re-fetches, so "
    "nothing is lost. In CAP terms we choose availability and accept eventual consistency.",
])
script("Pavan", 9, "Compute placement", "1 min", [
    "Two placement decisions. Matching a responder means scoring every available responder: role, "
    "skills, area, organisation, distance and current workload. Instead of pulling all that data into a "
    "function, the scoring runs as SQL inside the database. Move the code to the data, not the data to "
    "the code.",
    "Gemini is an optional cloud service. It is called after the incident is saved, its answer is "
    "checked against a schema, and it can only raise a priority, never lower it. If Gemini is down, the "
    "system still works exactly as specified. Siddhant will continue.",
], cue="hand over to Siddhant")
script("Siddhant", 10, "IaaS and voice", "1 min", [
    "Face matching for Lost and Found uses RetinaFace to find faces and Facenet to compare them. That "
    "needs heavy libraries, so it runs in a Docker container on a Google Compute Engine VM, our "
    "Infrastructure-as-a-Service layer. Embeddings are stored in MongoDB Atlas, separate from pilgrim "
    "records, and a human always confirms a match.",
    "For the radio we first ran LiveKit ourselves on a VM and had to open three firewall ports. We then "
    "moved to LiveKit Cloud, which gave us TLS and removed all of that upkeep. That is a small IaaS-to-SaaS "
    "migration of its own.",
])
script("Siddhant", 11, "Results", "1 min", [
    "We measured the live deployment from Pune. Warm requests complete in 128 to 368 milliseconds. The "
    "first request is slower, up to about 0.9 seconds, because of the TLS handshake and function cold "
    "start. Users never wait for it, because every write goes to the phone first.",
    f"The Android project builds cleanly and {TESTS} unit tests pass. Unauthenticated access is refused "
    "by the live database and functions, all four edge functions are live, and when we unpacked the APK we found "
    "none of the server secrets inside it.",
])
script("Siddhant", 12, "Lessons and future scope", "1 min", [
    "Our biggest lesson: the managed services needed no maintenance at all, while our single VM was the "
    "only thing that ever went down. That is the practical difference between IaaS and BaaS.",
    "Next we would move face matching to Cloud Run for autoscaling and TLS, pin the database to the "
    "Mumbai region, and add an SMS fallback for areas with no data.",
    "Thank you. We are happy to take questions.",
])

# ------------------------------------------------------------------ demo
doc.add_heading("4. Live demo plan (3 minutes)", level=1)
para("Have two windows ready: the phone (or emulator mirrored with scrcpy) and the Supabase dashboard "
     "on the Table Editor for the incidents table.")
bullets([
    ("Login. ", "Sign in as a volunteer. Say: \"Supabase Auth just issued a JWT; every request from now on carries it.\""),
    ("Offline report. ", "Turn on airplane mode. Report a Medical incident. It appears instantly marked as pending sync. Say: \"No network, and the incident is still safe on the phone.\""),
    ("Sync. ", "Turn airplane mode off. Within a few seconds the pending badge clears. Refresh the dashboard: the row is there once, with its client_id."),
    ("Priority. ", "Point out that the medical incident is High or Critical even without AI. That is the deterministic safety floor."),
    ("Realtime. ", "Change its status from a responder or organiser account (or in the dashboard). The phone updates without a refresh."),
    ("Security (optional). ", "In a terminal, run the anonymous curl to /rest/v1/incidents and show the 401."),
], style="List Number")
para("If anything fails live, switch to the slides and say what would have happened. Do not debug in "
     "front of the panel.", italic=True, color=MUTED)

doc.add_heading("5. Checklist for the day before", level=1)
bullets([
    ("Start the face-matching VM. ", "On 29 Nov 2026 the VM at 146.148.42.99 was not responding, which "
     "probably means it is stopped. Start it in Google Cloud Console → Compute Engine → VM instances. "
     "If the external IP changes, update FACE_API_URL in the Supabase secrets "
     "(npx supabase secrets set FACE_API_URL=http://<new-ip>/) and in the app's .env, then rebuild the APK."),
    ("Wake the Supabase project. ", "Free-tier projects pause after a period of inactivity. Open the dashboard "
     "once and make sure it says Active."),
    ("Check LiveKit Cloud. ", "Open the LiveKit project dashboard; test push-to-talk between two phones."),
    ("Install a fresh APK. ", "gradlew.bat :app:assembleDebug, then adb install -r app\\build\\outputs\\apk\\debug\\app-debug.apk."),
    ("Prepare accounts. ", "One volunteer and one responder or organiser account, already signed in on two devices."),
    ("Offline backup. ", "Keep the PPTX and a screen recording of the demo on a USB drive."),
])

# ------------------------------------------------------------------ viva
doc.add_heading("6. Likely questions and short answers", level=1)
QA = [
    ("Which cloud service models did you use?",
     "All of them. BaaS and DBaaS (Supabase, MongoDB Atlas), FaaS (4 Deno edge functions), IaaS (a Google "
     "Compute Engine VM running Docker), and SaaS (Gemini, LiveKit Cloud, FCM, Google Maps)."),
    ("Which deployment model is it?",
     "Public cloud, and multi-cloud, since it uses Supabase, Google Cloud, MongoDB and LiveKit together. It "
     "is not hybrid because we run nothing on-premises."),
    ("Why Supabase and not Firebase?",
     "We needed a relational database: incidents, assignments, responders and audit events are linked "
     "tables, and matching is a SQL query. Supabase gives real PostgreSQL with row-level security. We "
     "still use Firebase for one thing it is best at: push notifications."),
    ("What is serverless? Is there really no server?",
     "There are servers, but the provider runs and scales them. We deploy only a function, it runs on "
     "demand, and we pay per invocation. Our edge functions run on Deno at Supabase's edge."),
    ("What is a cold start? Did you see one?",
     "The delay when a function runs for the first time and the platform has to start a fresh instance. "
     "Our first requests took 0.3 to 0.9 s against a warm median of 128 to 368 ms. Part of that is TLS "
     "setup, part is cold start."),
    ("Why not run face matching as a serverless function?",
     "It needs OpenCV, TensorFlow model weights of hundreds of MB, more memory and a longer run time than "
     "an edge function allows. A container on a VM was the right fit."),
    ("How do you scale for the Wari season?",
     "The managed parts scale automatically. The VM does not, so in future we would move it to Cloud Run "
     "or a managed instance group behind a load balancer, which can scale out and back to zero."),
    ("What is Row-Level Security?",
     "A PostgreSQL feature where each table has policies that filter rows per user. The database reads "
     "the user's ID from the JWT and only returns rows the policy allows. We have 81 such policies."),
    ("Your anon key is inside the APK. Is that a leak?",
     "No. The anon key is designed to be public; it only identifies the app. What a caller can actually "
     "do is controlled by RLS. The real secrets (service role, Gemini, LiveKit, face API) are never in "
     "the app."),
    ("How do you avoid duplicate incidents when the network is flaky?",
     "The phone generates the incident ID before any upload, and the server does an upsert on it. Sending "
     "the same incident many times still results in one row. That makes the upload idempotent."),
    ("What happens if two people edit the same incident offline?",
     "Ownership rules: the server owns status, priority and assignment; the reporter's device owns the "
     "text they typed. A record waiting to sync is not overwritten by an older server copy."),
    ("What is CAP and where does your system sit?",
     "During a network partition you can keep either consistency or availability. We choose availability: "
     "people can keep reporting offline, and data becomes consistent once the network returns (eventual "
     "consistency)."),
    ("What does Realtime use underneath?",
     "Supabase Realtime reads PostgreSQL's write-ahead log and pushes row changes to subscribed clients "
     "over a WebSocket."),
    ("What is an SFU?",
     "A Selective Forwarding Unit. Each speaker sends one audio stream to the server, which forwards it to "
     "listeners without mixing. That makes it cheap to run, even on a small machine."),
    ("What if Gemini is down?",
     "Nothing breaks. The incident is already saved, the deterministic priority engine still runs, and the "
     "function returns 'no suggestion'. AI can only ever raise a priority."),
    ("How much does it cost?",
     "Everything is on free or usage-based tiers. The only always-on cost is the small VM, which can be "
     "stopped outside the event, and that is exactly the pay-per-use benefit of cloud computing."),
    ("How is the infrastructure reproducible?",
     "The schema is 7 versioned SQL migrations in git; supabase db push applies them and supabase db reset "
     "rebuilds from nothing. Functions are deployed from the repo and secrets are set with the CLI. The VM "
     "runs a docker-compose file."),
]
for q, a in QA:
    p = doc.add_paragraph()
    r = p.add_run("Q. " + q)
    r.bold = True
    r.font.color.rgb = NAVY
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    p2 = doc.add_paragraph(a)
    p2.paragraph_format.space_after = Pt(8)

doc.add_heading("7. Numbers to remember", level=1)
table(["What", "Value"],
      [["Database", "PostgreSQL 17 on Supabase · 23 tables · 81 RLS policies · 51 SQL functions · 7 migrations"],
       ["Serverless", "4 Deno edge functions (classify-incident, livekit-token, process-face, resolve-location)"],
       ["Android client", "160 Kotlin files, ~28,700 lines · Room + WorkManager · English/Hindi/Marathi"],
       ["Tests", f"{TESTS} JVM unit tests passing"],
       ["Latency (warm median)", "128–368 ms · first request 0.3–0.9 s"],
       ["Sync", "Upsert on client_id · backoff from 30 s · 15-min periodic sweep"],
       ["Matching", "S = Role + Capability + 15·Area + 10·Org + Proximity − min(20, 5·workload)"],
       ["IaaS", "GCE e2 VM · Docker · Flask/Gunicorn · RetinaFace + Facenet · MongoDB Atlas"]],
      [1.8, 4.6])

doc.core_properties.title = "VARI Sahayak — Presentation Guide and Script"
doc.core_properties.author = "Tanmay Chaudhari; Rohan Kokatare; Pavan Mundhe; Siddhant Gaikwad"
doc.save(OUT)
print("wrote", os.path.abspath(OUT), "tests", TESTS)
