"""Builds the IEEE-format paper for the VARI Sahayak cloud computing project.

    .venv/Scripts/python build_ieee.py

Writes ../VARI-Sahayak-IEEE-Paper.docx (US Letter, two columns, Times New Roman).
Unit-test counts are read from the Android Gradle test results when present.
"""
import glob
import os
import re
import xml.etree.ElementTree as ET

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
OUTDIR = os.path.abspath(os.path.join(HERE, ".."))
REPO = r"D:\HACKATHONS\VARITHON\HACKATHON BUILD\VariSahayak"
OUT = os.path.join(OUTDIR, "VARI-Sahayak-IEEE-Paper.docx")
TMP = os.path.join(HERE, "_tmp")
os.makedirs(TMP, exist_ok=True)

FONT = "Times New Roman"
MONO = "Courier New"
COL_W = 3.5

# ---------------------------------------------------------------- references
REFS = {
    "nist": 'P. Mell and T. Grance, "The NIST definition of cloud computing," National Institute of Standards and Technology, Gaithersburg, MD, USA, NIST Special Publication 800-145, Sep. 2011.',
    "armbrust": 'M. Armbrust <i>et al.</i>, "A view of cloud computing," <i>Commun. ACM</i>, vol. 53, no. 4, pp. 50-58, Apr. 2010.',
    "berkeley": 'E. Jonas <i>et al.</i>, "Cloud programming simplified: A Berkeley view on serverless computing," EECS Dept., Univ. of California, Berkeley, Tech. Rep. UCB/EECS-2019-3, Feb. 2019.',
    "hellerstein": 'J. M. Hellerstein <i>et al.</i>, "Serverless computing: One step forward, two steps back," in <i>Proc. Conf. Innovative Data Systems Research (CIDR)</i>, 2019.',
    "coldstart": 'L. Wang, M. Li, Y. Zhang, T. Ristenpart, and M. Swift, "Peeking behind the curtains of serverless platforms," in <i>Proc. USENIX Annu. Tech. Conf. (ATC)</i>, 2018, pp. 133-146.',
    "dinh": 'H. T. Dinh, C. Lee, D. Niyato, and P. Wang, "A survey of mobile cloud computing: Architecture, applications, and approaches," <i>Wireless Commun. Mobile Comput.</i>, vol. 13, no. 18, pp. 1587-1611, 2013.',
    "cloudlet": 'M. Satyanarayanan, P. Bahl, R. Caceres, and N. Davies, "The case for VM-based cloudlets in mobile computing," <i>IEEE Pervasive Comput.</i>, vol. 8, no. 4, pp. 14-23, Oct.-Dec. 2009.',
    "fog": 'F. Bonomi, R. Milito, J. Zhu, and S. Addepalli, "Fog computing and its role in the Internet of Things," in <i>Proc. 1st MCC Workshop Mobile Cloud Comput.</i>, 2012, pp. 13-16.',
    "cap": 'E. Brewer, "CAP twelve years later: How the \'rules\' have changed," <i>Computer</i>, vol. 45, no. 2, pp. 23-29, Feb. 2012.',
    "vogels": 'W. Vogels, "Eventually consistent," <i>Commun. ACM</i>, vol. 52, no. 1, pp. 40-44, Jan. 2009.',
    "localfirst": 'M. Kleppmann, A. Wiggins, P. van Hardenberg, and M. McGranaghan, "Local-first software: You own your data, in spite of the cloud," in <i>Proc. ACM SIGPLAN Int. Symp. New Ideas, New Paradigms, and Reflections on Programming and Software (Onward!)</i>, 2019, pp. 154-178.',
    "docker": 'D. Merkel, "Docker: Lightweight Linux containers for consistent development and deployment," <i>Linux J.</i>, vol. 2014, no. 239, Art. no. 2, Mar. 2014.',
    "jwt": 'M. Jones, J. Bradley, and N. Sakimura, "JSON Web Token (JWT)," IETF, RFC 7519, May 2015.',
    "websocket": 'I. Fette and A. Melnikov, "The WebSocket protocol," IETF, RFC 6455, Dec. 2011.',
    "webrtc": 'H. Alvestrand, "Overview: Real-time protocols for browser-based applications," IETF, RFC 8825, Jan. 2021.',
    "rls": 'PostgreSQL Global Development Group, "Row security policies," <i>PostgreSQL Documentation</i>, Sec. 5.9. [Online]. Available: https://www.postgresql.org/docs/current/ddl-rowsecurity.html',
    "supabase": 'Supabase Inc., "Supabase documentation: Database, Auth, Realtime, Storage and Edge Functions." [Online]. Available: https://supabase.com/docs',
    "fcm": 'Google, "Firebase Cloud Messaging." [Online]. Available: https://firebase.google.com/docs/cloud-messaging',
    "gce": 'Google Cloud, "Compute Engine documentation." [Online]. Available: https://cloud.google.com/compute/docs',
    "livekit": 'LiveKit Inc., "LiveKit documentation: SFU architecture and access tokens." [Online]. Available: https://docs.livekit.io',
    "facenet": 'F. Schroff, D. Kalenichenko, and J. Philbin, "FaceNet: A unified embedding for face recognition and clustering," in <i>Proc. IEEE Conf. Comput. Vis. Pattern Recognit. (CVPR)</i>, 2015, pp. 815-823.',
    "retinaface": 'J. Deng, J. Guo, E. Ververas, I. Kotsia, and S. Zafeiriou, "RetinaFace: Single-shot multi-level face localisation in the wild," in <i>Proc. IEEE/CVF Conf. Comput. Vis. Pattern Recognit. (CVPR)</i>, 2020, pp. 5203-5212.',
}
ref_order = []


def cite(keys):
    nums = []
    for k in keys.split(","):
        k = k.strip()
        if k not in REFS:
            raise KeyError(k)
        if k not in ref_order:
            ref_order.append(k)
        nums.append(ref_order.index(k) + 1)
    nums.sort()
    if len(nums) > 2 and nums == list(range(nums[0], nums[-1] + 1)):
        return f"[{nums[0]}]-[{nums[-1]}]"
    return ", ".join(f"[{n}]" for n in nums)


# low-level helpers, document setup, H1/H2/P/BULLETS/EQ/FIG/TABLE
exec(open(os.path.join(HERE, "ieee_helpers.py"), encoding="utf-8").read())


# ---------------------------------------------------------------- measurements
# Taken on 29 Nov 2026 from a home broadband connection in Pune, 12 requests per endpoint
# (first request reported separately, median/p90 over the remaining 11).
LAT = [
    # label, first, median, p90, status
    ("Supabase Auth health", 637, 368, 649, "200"),
    ("PostgREST, anon read", 934, 300, 377, "401"),
    ("Edge fn + SQL RPC", 861, 247, 381, "404"),
    ("Edge fn, JWT gate", 291, 128, 142, "401"),
    ("LiveKit Cloud", 178, 140, 154, "200"),
]

# ---------------------------------------------------------------- test counts
suites = {}
for f in glob.glob(os.path.join(REPO, "app", "build", "test-results", "testDebugUnitTest", "TEST-*.xml")):
    root = ET.parse(f).getroot()
    suites[os.path.basename(f)] = (int(root.get("tests")), int(root.get("failures")) + int(root.get("errors")),
                    int(root.get("skipped") or 0))
total_tests = sum(v[0] for v in suites.values())
total_fail = sum(v[1] for v in suites.values())
total_skip = sum(v[2] for v in suites.values())


# ---------------------------------------------------------------- figures
def draw_architecture(path):
    plt.rcParams["font.family"] = "Times New Roman"
    fig, ax = plt.subplots(figsize=(3.4, 4.6), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 140)
    ax.axis("off")

    def box(x, y, w, h, title, lines, fc="#eef2f8", lw=0.8, tag=None):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.3,rounding_size=1.5",
                                    fc=fc, ec="black", lw=lw))
        ax.text(x + w / 2, y + h - 1.8, title, ha="center", va="top", fontsize=7.0, weight="bold")
        for i, ln in enumerate(lines):
            ax.text(x + w / 2, y + h - 6.8 - i * 4.2, ln, ha="center", va="top", fontsize=6.0)
        if tag:
            ax.text(x + w - 1, y + 1, tag, ha="right", va="bottom", fontsize=5.4, style="italic",
                    color="#333333")

    def line(x1, y1, x2, y2, label="", both=True, ls="-", dx=1.2, ha="left"):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="<|-|>" if both else "-|>", lw=0.7, color="black",
                                    linestyle=ls, shrinkA=0, shrinkB=0, mutation_scale=6))
        if label:
            ax.text((x1 + x2) / 2 + dx, (y1 + y2) / 2, label, ha=ha, va="center", fontsize=5.6)

    # tier 1: device
    box(1, 118, 98, 21, "Android client (Kotlin, Jetpack Compose)",
        ["Room DB = single source of truth  |  WorkManager sync",
         "supabase-kt (REST + Realtime WS)  |  LiveKit SDK  |  FCM"], fc="#f7f7f7", lw=1.0,
        tag="edge device")
    # tier 2: Supabase
    ax.add_patch(FancyBboxPatch((1, 52), 98, 56, boxstyle="round,pad=0.3,rounding_size=1.5",
                                fc="white", ec="black", lw=1.0, ls="--"))
    ax.text(50, 107, "Supabase (managed PaaS / BaaS)", ha="center", va="top", fontsize=7.0, weight="bold")
    box(3, 79, 30, 22, "Auth", ["GoTrue, JWT", "email/password", "role claims"], tag="BaaS")
    box(35, 79, 30, 22, "PostgREST", ["auto REST API", "over Postgres", "RLS enforced"], tag="BaaS")
    box(67, 79, 30, 22, "Realtime", ["WAL -> WebSocket", "row change", "broadcast"], tag="BaaS")
    box(3, 55, 46, 20, "PostgreSQL 17", ["23 tables, 81 RLS policies", "match_responder() in SQL"], tag="DBaaS")
    box(51, 55, 46, 20, "Edge Functions (Deno)", ["classify, livekit-token,", "process-face, resolve-location"],
        tag="FaaS")
    # tier 3: external clouds
    box(1, 22, 31, 22, "Gemini API", ["structured", "classification", "(key server-side)"], tag="SaaS")
    box(34, 22, 32, 22, "GCE VM (e2)", ["Docker: Flask +", "DeepFace/Facenet", "MongoDB Atlas"], tag="IaaS")
    box(68, 22, 31, 22, "LiveKit Cloud", ["WebRTC SFU", "push-to-talk", "voice rooms"], tag="SaaS")
    box(1, 1, 48, 15, "Firebase Cloud Messaging", ["push: assignment, SOS"], tag="SaaS")
    box(51, 1, 48, 15, "Google Maps Platform", ["map tiles, restricted key"], tag="SaaS")

    line(18, 117.5, 18, 101.5, "HTTPS + JWT")
    line(50, 117.5, 50, 101.5, "REST")
    line(82, 117.5, 82, 101.5, "WSS")
    line(74, 54.5, 16, 44.5, "", both=True)
    line(74, 54.5, 50, 44.5, "", both=True)
    ax.text(52, 49.5, "server-side calls only", ha="left", va="center", fontsize=5.6, style="italic")
    # device -> LiveKit / FCM / Maps (outside the Supabase box), drawn down the right edge
    ax.annotate("", xy=(99.6, 44.5), xytext=(99.6, 117.5),
                arrowprops=dict(arrowstyle="<|-|>", lw=0.6, color="#444444", ls=":",
                                shrinkA=0, shrinkB=0, mutation_scale=5))
    fig.savefig(path, bbox_inches="tight", pad_inches=0.02)
    plt.close(fig)


def draw_sync(path):
    plt.rcParams["font.family"] = "Times New Roman"
    fig, ax = plt.subplots(figsize=(3.4, 2.05), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 60)
    ax.axis("off")
    steps = [
        (2, 38, "Capture", ["validate,", "client_id"]),
        (27, 38, "Room", ["write row", "PENDING_", "SYNC"]),
        (52, 38, "Work-", ["Manager", "waits for", "network"]),
        (77, 38, "Supabase", ["upsert on", "client_id"]),
    ]
    for x, y, t, ls in steps:
        ax.add_patch(FancyBboxPatch((x, y), 21, 19, boxstyle="round,pad=0.3,rounding_size=1.5",
                                    fc="#eef2f8", ec="black", lw=0.7))
        ax.text(x + 10.5, y + 17.5, t, ha="center", va="top", fontsize=6.4, weight="bold")
        for i, l in enumerate(ls):
            ax.text(x + 10.5, y + 12.2 - i * 3.9, l, ha="center", va="top", fontsize=5.6,
                    weight="bold" if (t == "Work-" and i == 0) else "normal")
    for x in (23.5, 48.5, 73.5):
        ax.annotate("", xy=(x + 3, 47.5), xytext=(x, 47.5),
                    arrowprops=dict(arrowstyle="-|>", lw=0.7, color="black", mutation_scale=6))
    # back path
    ax.add_patch(FancyBboxPatch((27, 6), 46, 17, boxstyle="round,pad=0.3,rounding_size=1.5",
                                fc="#f7f7f7", ec="black", lw=0.7))
    ax.text(50, 21, "Reconcile", ha="center", va="top", fontsize=6.8, weight="bold")
    ax.text(50, 15.5, "store server_id, mark SYNCED", ha="center", va="top", fontsize=5.6)
    ax.text(50, 11, "failure: backoff from 30 s", ha="center", va="top", fontsize=5.6)
    ax.annotate("", xy=(73.5, 14), xytext=(87.5, 37.5),
                arrowprops=dict(arrowstyle="-|>", lw=0.7, color="black", mutation_scale=6,
                                connectionstyle="arc3,rad=-0.2"))
    ax.annotate("", xy=(37.5, 37.5), xytext=(27, 14),
                arrowprops=dict(arrowstyle="-|>", lw=0.7, color="black", mutation_scale=6,
                                connectionstyle="arc3,rad=-0.2"))
    ax.text(12, 27, "UI observes\nRoom only", ha="center", va="center", fontsize=5.8, style="italic")
    fig.savefig(path, bbox_inches="tight", pad_inches=0.02)
    plt.close(fig)


def draw_latency(path):
    plt.rcParams["font.family"] = "Times New Roman"
    fig, ax = plt.subplots(figsize=(3.45, 2.1), dpi=300)
    labels = [r[0] for r in LAT]
    med = [r[2] for r in LAT]
    p90 = [r[3] for r in LAT]
    first = [r[1] for r in LAT]
    y = list(range(len(LAT)))[::-1]
    ax.barh(y, med, color="#9aa9c2", edgecolor="black", lw=0.5, height=0.55, label="median (warm)")
    ax.errorbar(med, y, xerr=[[0] * len(med), [p - m for p, m in zip(p90, med)]], fmt="none",
                ecolor="black", elinewidth=0.6, capsize=2, label="p90")
    ax.scatter(first, y, marker="x", s=12, color="black", lw=0.8, label="first request", zorder=3)
    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=6.6)
    ax.set_xlabel("Round-trip time (ms)", fontsize=7)
    ax.tick_params(axis="x", labelsize=6.5)
    ax.set_xlim(0, 1000)
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.legend(fontsize=6, frameon=False, loc="lower right")
    fig.tight_layout(pad=0.3)
    fig.savefig(path)
    plt.close(fig)


arch_png = os.path.join(TMP, "architecture.png")
sync_png = os.path.join(TMP, "sync.png")
lat_png = os.path.join(TMP, "latency.png")
draw_architecture(arch_png)
draw_sync(sync_png)
draw_latency(lat_png)

# ================================================================= TITLE BLOCK
t = doc.add_paragraph()
fmt(t, WD_ALIGN_PARAGRAPH.CENTER, before=6, after=12)
r = t.add_run("VARI Sahayak: A Multi-Cloud, Offline-First Incident Coordination Platform "
              "for the Pandharpur Wari Built on Serverless Backend-as-a-Service")
set_run_font(r, 22)

DEPT = "Dept. of CSE (Artificial Intelligence & Machine Learning)"
authors = [
    ("Prof. Sayali Kulkarni Belhe", "sayali.belhe@vit.edu"),
    ("Tanmay Pramod Chaudhari", "tanmay.1252030032@vit.edu"),
    ("Rohan Gangaram Kokatare", "rohan.1252030019@vit.edu"),
    ("Pavan Sanjay Mundhe", "pavan.1252030004@vit.edu"),
    ("Siddhant Santosh Gaikwad", "siddhant.1252030002@vit.edu"),
]


def author_cell(c, name, mail):
    lines = [(name, 11, False), (DEPT, 9, True), ("Vishwakarma Institute of Technology", 9, True),
             ("Pune, India", 9, True), (mail, 9, False)]
    for j, (txt, sz, it) in enumerate(lines):
        p = c.paragraphs[0] if j == 0 else c.add_paragraph()
        fmt(p, WD_ALIGN_PARAGRAPH.CENTER)
        rr = p.add_run(txt)
        set_run_font(rr, sz, False, it)


for row_authors in (authors[:3], authors[3:]):
    at = doc.add_table(rows=1, cols=len(row_authors))
    at.alignment = WD_TABLE_ALIGNMENT.CENTER
    at.autofit = False
    no_borders(at)
    for i, (name, mail) in enumerate(row_authors):
        c = at.rows[0].cells[i]
        c.width = Inches(2.4)
        author_cell(c, name, mail)
    sp = doc.add_paragraph()
    fmt(sp, after=6)

sec1 = doc.add_section(WD_SECTION.CONTINUOUS)
page_setup(sec1)
set_cols(sec1, 2, 0.25)

# ================================================================= ABSTRACT
p = doc.add_paragraph()
fmt(p, first=0.125, after=6)
r = p.add_run("Abstract")
set_run_font(r, 9, True, True)
r = p.add_run("—")
set_run_font(r, 9, True)
test_phrase = (f"All {total_tests} unit tests of the Android client pass. "
               if total_tests and not total_fail else "")
add_rich(p, (
    "Every year the Pandharpur Wari puts several lakh pilgrims on the same few hundred kilometres "
    "of road, and the volunteers, police, medical teams and NGOs who look after them still "
    "coordinate mostly by phone call. Mobile coverage along the route is patchy and gets worse "
    "exactly where the crowd is densest. This paper presents VARI Sahayak, a native Android "
    "coordination platform whose back end is assembled almost entirely from managed cloud services. "
    "A hosted Supabase project supplies PostgreSQL, authentication, an auto-generated REST layer, "
    "change streaming over WebSocket and Deno edge functions; Google Compute Engine "
    "runs a containerised face-matching service for the Lost and Found desk; LiveKit Cloud carries "
    "push-to-talk voice; and Gemini, Firebase Cloud Messaging and Google Maps are consumed as "
    "software services. The client is offline-first: an incident is written to an on-device "
    "database before the network is touched and is pushed to the cloud by an idempotent, "
    "retrying background job. Access rules are enforced by 81 PostgreSQL row-level security "
    "policies instead of app code, responder matching runs as a SQL function inside the database, "
    "and server-side secrets such as the Gemini and LiveKit keys stay in serverless functions and "
    "never ship in the APK. "
    "Measured from Pune, warm requests to the platform completed in 128-368 ms (median) and the "
    "first request to each endpoint cost 0.3-0.9 s. " + test_phrase), size=9, bold=True)

p = doc.add_paragraph()
fmt(p, first=0.125, after=8)
r = p.add_run("Index Terms")
set_run_font(r, 9, True, True)
r = p.add_run("—cloud computing, backend-as-a-service, serverless computing, mobile cloud "
              "computing, offline-first, row-level security, multi-cloud, mass gathering management.")
set_run_font(r, 9, True)

# ================================================================= I. INTRODUCTION
H1("Introduction")
P("The Wari is a walk of about 250 km from Alandi and Dehu to Pandharpur that takes roughly three "
  "weeks every Ashadh. Many groups look after the pilgrims on the way: volunteers from different "
  "mandals and NGOs, police at the choke points, medical camps set up every few kilometres, and "
  "organisers who want to know what is happening along the whole route. Most of this still runs "
  "over phone calls and messaging groups. If a pilgrim collapses near a dindi, the volunteer next "
  "to them has no idea which doctor is closest or whether that doctor is already busy, so they "
  "keep calling people until someone picks up.")
P("We saw three problems with writing an ordinary client-server app for this. First, the mobile "
  "network is weakest where the crowd is densest, and that is also where most incidents happen. "
  "Second, many of the pilgrims who need help most, usually the elderly ones, do not carry a "
  "smartphone. Third, the load is very uneven. The system is busy for about three weeks and then "
  "almost unused for the other eleven months.")
P("The third problem is why this became a cloud project. Owning servers for a three-week event "
  "means paying for idle hardware most of the year, whereas on-demand, metered resources "
  "{ref:nist}, {ref:armbrust} suit this kind of load well. We decided early that our team would "
  "write the Android app, the SQL schema and a few small functions, and rent every other piece "
  "from a provider. In this paper we describe the resulting architecture and why each part sits "
  "in the service model it does (BaaS, FaaS, IaaS or SaaS); the offline-first sync scheme that "
  "lets a volunteer record an incident with no signal at all; how we moved authorisation into the "
  "database and kept third-party keys inside serverless functions; and the latency we measured on "
  "the live deployment. We also note what the managed services saved us from doing, and what "
  "they did not.")

# ================================================================= II. BACKGROUND
H1("Background and Related Work")
H2("Cloud Service Models")
P("NIST {ref:nist} defines three service models. With IaaS the customer gets virtual machines, "
  "disks and networks and manages everything above them; PaaS hands over a managed runtime; and "
  "SaaS is a complete application used as it is. Two later terms are also useful here. "
  "Backend-as-a-Service (BaaS) bundles what most mobile back ends need (sign-in, a database "
  "exposed through an API, file storage, notifications) behind a single SDK. "
  "Function-as-a-Service (FaaS) runs small stateless pieces of code when they are called and "
  "charges per call. The two together are commonly referred to as serverless computing "
  "{ref:berkeley}.")
H2("Serverless Trade-offs")
P("The Berkeley view of serverless {ref:berkeley} argues that it removes most operational work but "
  "brings limits on execution time, local state and start-up latency. Wang *et al.* measured the "
  "cold-start penalty on the major platforms {ref:coldstart}, and Hellerstein *et al.* warned that "
  "moving data to stateless functions can be slow and expensive {ref:hellerstein}. We followed that "
  "advice for responder matching, the one step in our system that reads many rows at once. It runs "
  "as SQL inside the database (Section IV-E), so no function has to download the responder table "
  "first.")
H2("Mobile Cloud Computing and Disconnected Operation")
P("In mobile cloud computing the handset hands storage and computation off to remote servers "
  "{ref:dinh}, and the wireless link becomes the bottleneck. Cloudlets {ref:cloudlet} and fog "
  "nodes {ref:fog} deal with this by placing compute close to the user. There is no such hardware "
  "along the Wari route, and installing any was outside our budget, so in our design the phone "
  "itself plays the role of the edge node. This is close to the local-first idea of Kleppmann "
  "*et al.* {ref:localfirst}, where the copy on the device is the primary one and the server copy "
  "catches up later. Put in CAP terms {ref:cap}, we prefer availability while the network is "
  "partitioned and accept that the cloud is only eventually consistent {ref:vogels} with the "
  "phones.")
H2("Gap Addressed")
P("Most crowd-management tools we looked at fall into two groups. One is the organiser dashboard, "
  "which expects reliable connectivity in the control room and in the field. The other is the "
  "personal SOS app, which expects the person in trouble to own a phone and be able to use it. On "
  "the Wari both expectations often fail. Our app is meant for the volunteers and responders who "
  "are already on the route, it keeps working without signal, and a volunteer can raise an "
  "incident on behalf of a pilgrim who has no phone.")

# ================================================================= III. ARCHITECTURE
H1("System Architecture")
P("The deployed system is drawn in Fig. 1. On the phone there is a native Kotlin app with a local "
  "Room (SQLite) database. Behind it is one hosted Supabase project, which gives us PostgreSQL and "
  "the services Supabase runs on top of it: GoTrue for sign-in, PostgREST for the REST API, "
  "Realtime, and edge functions. The last layer is a handful of services from other vendors, and "
  "each of them does exactly one job for us (Table I).")
FIG(arch_png, "Deployed architecture. The dashed box is the managed Supabase project and the "
    "italic labels give the service model of each part. The client reaches Gemini and the "
    "face-matching VM only through edge functions.")
TABLE("Cloud Components and Their Service Models",
      ["Component", "Provider", "Model", "Role in VARI Sahayak"],
      [["PostgreSQL + PostgREST", "Supabase", "DBaaS", "System of record, REST API, RLS"],
       ["Auth (GoTrue)", "Supabase", "BaaS", "Sign-up, JWT sessions, roles"],
       ["Realtime", "Supabase", "BaaS", "Live incident and assignment updates"],
       ["Edge Functions", "Supabase (Deno)", "FaaS", "AI, token minting, face bridge, QR"],
       ["Compute Engine VM", "Google Cloud", "IaaS", "Dockerised face-matching API"],
       ["MongoDB Atlas", "MongoDB", "DBaaS", "Face embeddings only"],
       ["LiveKit Cloud", "LiveKit", "SaaS", "WebRTC SFU for push-to-talk"],
       ["Gemini API", "Google", "SaaS", "Incident classification hints"],
       ["FCM, Maps", "Google", "SaaS", "Push notifications, map tiles"]],
      [1.0, 0.8, 0.45, 1.25])
P("Our working rule while building was to take the most managed option available and move down a "
  "level only when we had a concrete reason. So most of the back end is plain BaaS with no server "
  "code of ours at all. Four pieces of logic had to keep a secret or talk to a third party, and "
  "those became edge functions. Face matching was the exception. DeepFace pulls in OpenCV and "
  "TensorFlow, downloads its model weights on first start, and needs more memory and run time than "
  "an edge function is given. It runs in a Docker container {ref:docker} on a Compute Engine VM "
  "{ref:gce}, and that VM is the only IaaS piece in the system.")

# ================================================================= IV. CLOUD DESIGN
H1("Cloud Design Decisions")
H2("Authorisation Inside the Managed Database")
P("The Android app calls PostgREST directly with the public anon key. Any permission check that "
  "exists only in Kotlin code could be bypassed by someone calling the same REST endpoint with "
  "curl. For this reason all access rules are written as PostgreSQL row-level security (RLS) "
  "policies {ref:rls}. There are 23 tables and 81 policies, and they cover six roles (volunteer; "
  "medical, police and NGO responder; organiser; administrator). For example, a volunteer can "
  "read the incidents they reported or were assigned to, a medical responder can read medical "
  "cases in their own area, and an organiser can read all of them. The user's JWT {ref:jwt} goes "
  "with every request and Postgres checks the policies against the user ID and role inside it. "
  "Role checks in the app are only used to decide which buttons to show.")
P("We ran into two practical issues here. The first was speed: calling `auth.uid()` directly in a "
  "policy makes Postgres evaluate it for each row, so we wrapped it in a sub-select (evaluated once "
  "per statement) and indexed every column that a policy filters on. The second was less obvious. "
  "Supabase Realtime does not apply RLS to DELETE events, so a delete would reach subscribers "
  "without the usual check. Rows holding pilgrim or medical data are therefore never hard-deleted "
  "from published tables; we move them to a cancelled or resolved status instead.")
H2("Serverless Functions as a Secret Boundary")
P("An APK can be unpacked with standard tools, so any key placed in the app has to be treated as "
  "public. Keeping secrets off the phone is the main reason the four edge functions exist. "
  "`classify-incident` holds the Gemini API key. `livekit-token` holds the LiveKit signing secret "
  "and issues a join token, valid for 600 s, for rooms on an allowlist. `process-face` holds the "
  "face service's API key and writes the match status back into Postgres with the caller's own "
  "RLS permissions. `resolve-location` serves public QR scans. For the first three we set "
  "`verify_jwt = true`, which makes the Supabase gateway turn away calls without a valid user "
  "token before our function code even starts. The QR resolver is public by design, but it can "
  "read data only through one `SECURITY DEFINER` SQL function that returns a fixed list of "
  "columns we decided are safe to show.")
H2("Offline-First Synchronisation")
P("Recording an incident should never depend on the network. The write path is shown in Fig. 2. "
  "After validating the form, the app creates a `client_id` on the phone, inserts the row into "
  "Room with status `PENDING_SYNC`, and the incident appears on screen straight away. A WorkManager "
  "job that only runs when a network is available then uploads pending rows with an upsert on "
  "`client_id`. Since that ID exists before the first upload attempt, a retry after a timeout "
  "updates the same row instead of creating a duplicate, and the job can retry as often as it "
  "needs to. Retries back off exponentially from 30 s, a periodic job every 15 minutes picks up "
  "anything left behind, and the work is scheduled again after the phone reboots.")
FIG(sync_png, "Offline-first write path. The UI reads only from Room, so it works the same with "
    "or without a network, and the cloud copy catches up after the phone reconnects.")
P("Conflicting edits are decided by field ownership. Status, priority and assignment belong to the "
  "server; the description and the other fields typed by the reporter belong to the device. A "
  "local row that has not synced yet is never replaced by an older copy from the server. In "
  "practice, this is where the eventual consistency from Section II shows up in our schema.")
H2("Realtime Updates With Reconciliation")
P("Status changes and new assignments reach the phones through Supabase Realtime, which reads "
  "PostgreSQL's write-ahead log and sends row changes over a WebSocket {ref:websocket}. On a phone "
  "moving through a crowd the socket disconnects often, so we do not rely on it alone. Whenever a "
  "channel goes back to the subscribed state, the client fetches the latest rows to catch whatever "
  "it missed during the gap. When the app is in the background, Firebase Cloud Messaging "
  "{ref:fcm} wakes it up. The push payload carries just an incident ID and a type, and the app "
  "loads the actual details from Postgres, where RLS still applies.")
H2("Matching Where the Data Lives")
P("When an incident needs a responder, the function `match_responder()` scores every available "
  "responder inside PostgreSQL and returns the best one. For incident *i* and responder *r*:")
eq_score = EQ([("S", True), ("(", False), ("i", True), (", ", False), ("r", True), (") = ", False),
               ("R", True), (" + ", False), ("C", True), (" + 15", False), ("A", True), (" + 10", False),
               ("O", True), (" + ", False), ("P", True), (" − min(20, 5", False), ("w", True), (")", False)])
P("where *R* rewards a role suited to the category (up to 40, otherwise 10), *C* adds 15 for a "
  "relevant capability such as first aid, *A* and *O* are 1 when the area or organisation matches, "
  "and *w* is the responder's number of active assignments. The proximity term is")
eq_prox = EQ([("P", True), (" = max(0, 15 − ", False), ("d", True), ("/200)", False)])
P(f"with *d* in metres, and *P* = 0 if the responder's last fix is more than 15 minutes old. "
  f"Availability is a hard filter, and ties are broken by workload and then user ID so that an "
  f"assignment can be reproduced during an audit. Running ({eq_score}) and ({eq_prox}) in SQL means "
  f"the responder table never leaves the database and RLS never has to be widened so that a client "
  f"could read other people's positions.")
H2("AI as an Optional Cloud Service")
P("Gemini (`gemini-3.5-flash-lite`) is called only from `classify-incident`, and only once the "
  "incident is already stored. We ask it for structured output with one of seven categories and a "
  "severity from 1 to 5, check the reply against a schema, and throw away anything outside the "
  "allowed values. Timeouts, quota errors and malformed JSON all produce the same \"no "
  "suggestion\" result. Priority itself is decided on the phone by a rule engine that runs in a "
  "fixed order: an SOS flag always makes the incident critical, medical and crowd-surge incidents "
  "have a minimum priority, and the AI hint can raise the score but never lower it. If Gemini is "
  "down, incidents still get a sensible priority from these rules alone.")
H2("IaaS Where Serverless Does Not Fit")
P("At the Lost and Found desk a volunteer photographs a person who has been found, and the service "
  "compares that face with the photos on open missing-person reports. Faces are detected with "
  "RetinaFace {ref:retinaface} and turned into embeddings with FaceNet {ref:facenet}, and "
  "candidates are ranked by cosine distance (default cut-off 0.40). The service runs under "
  "Gunicorn inside Docker on an e2-class Compute Engine VM. Embeddings are kept in MongoDB Atlas, "
  "away from the pilgrim records in Postgres. Only `process-face` can call the service, using an "
  "API key. What comes back is a short list of possible matches for a volunteer to check; the "
  "system does not confirm a match by itself.")
H2("Managed Real-Time Voice")
P("For the walkie-talkie we use WebRTC {ref:webrtc} with a LiveKit selective forwarding unit (SFU) "
  "{ref:livekit}. An SFU relays each speaker's Opus stream to the listeners without mixing the "
  "audio, which keeps server load low even when a channel has many listeners. Our first version "
  "ran a self-hosted LiveKit server on a Compute Engine VM. Getting secure WebSocket signalling to "
  "work there meant looking after TLS certificates, a static IP and firewall rules ourselves, so "
  "we moved to LiveKit Cloud, which gives `wss://` signalling out of the box.")

# ================================================================= V. IMPLEMENTATION
H1("Implementation and Deployment")
TABLE("Implementation Summary",
      ["Layer", "Technology"],
      [["Android client", "Kotlin 2.3, Jetpack Compose, Hilt, Room 2.8, WorkManager 2.11"],
       ["Cloud SDKs", "supabase-kt 3.8 (Ktor OkHttp engine), Firebase BOM 34, LiveKit"],
       ["Client size", "160 Kotlin source files, about 28,700 lines"],
       ["Database", "7 versioned SQL migrations, 23 tables, 51 SQL functions"],
       ["Serverless", "4 Deno edge functions, about 1,200 lines of TypeScript"],
       ["Face service", "Python, Flask, Gunicorn, DeepFace, Docker Compose"],
       ["Languages", "English, Hindi, Marathi string resources"]],
      [0.95, 2.5])
P("Everything on the back end is kept in the repository. The schema is defined only by the SQL "
  "files in `supabase/migrations`: `supabase db push` applies them to the hosted project and "
  "`supabase db reset` builds a fresh local copy. Edge functions go out with "
  "`supabase functions deploy`, and their secrets are stored with `supabase secrets set`, so they "
  "are never committed to git. On the VM the face service is started with "
  "`docker compose up -d --build`; its health check allows a 90 s start period because the model "
  "weights are downloaded on the first boot. The Android build reads only the public Supabase URL, "
  "the anon key and an Android-restricted Maps key, all from a `.env` file that git ignores.")
P("This also made team work easier. Four of us were changing the project at the same time, and "
  "since every schema change was a migration file, database changes were reviewed in pull "
  "requests like the rest of the code. Nobody had to edit tables by hand in the Supabase "
  "dashboard.")
P("Pilgrims without a phone are handled through QR tags. A tag holds only a random token. A "
  "volunteer or help desk scans it, the token is looked up on the server, and the incident created "
  "from it follows the normal pipeline. If a tag is lost or someone photographs it, it gives away "
  "no personal details.")

# ================================================================= VI. RESULTS
H1("Results and Evaluation")
H2("Build and Tests")
if total_tests:
    P(f"We made a clean debug build of the client with the Gradle wrapper on JDK 21. The JVM unit "
      f"suite has {total_tests} tests in 13 test classes ({len(suites)} suites counting nested ones), "
      f"and the run finished with {total_fail} failures" + (f" and {total_skip} skipped" if total_skip else "") +
      f". The tests cover the priority rules (18 cases check that an SOS is always critical and 11 "
      f"that the AI hint can only raise a score), responder matching, role permissions, hotspot "
      f"clustering, ranking of Lost and Found candidates, dashboard metrics and parsing of "
      f"edge-function responses.")
else:
    P("We made a clean debug build of the client with the Gradle wrapper on JDK 21.")
H2("Security Checks Against the Live Project")
P("To test the security model we sent requests straight to the deployed project, without going "
  "through the app. Reading the `incidents` table through PostgREST as an anonymous user returned "
  "HTTP 401 with a Postgres permission error. Calling `classify-incident`, `livekit-token` or "
  "`process-face` without a user JWT got a 401 from the Supabase gateway. The public resolver "
  "answered an unauthenticated request as expected, and for a made-up token it returned 404 and "
  "nothing more. We also unpacked the debug APK and searched it for the LiveKit key and secret, "
  "the face-service key and the string `service_role`. None of them turned up.")
H2("Latency")
P("Table III and Fig. 3 give the round-trip times to the live services. We measured them from a "
  "home broadband connection in Pune, sending twelve requests to each endpoint. The first request "
  "is listed on its own since it includes the DNS lookup, the TCP and TLS handshakes and, for edge "
  "functions, a possible cold start {ref:coldstart}.")
TABLE("Measured Round-Trip Time (ms)",
      ["Endpoint", "First", "Median", "p90", "HTTP"],
      [[r[0], str(r[1]), str(r[2]), str(r[3]), r[4]] for r in LAT],
      [1.35, 0.5, 0.55, 0.45, 0.45], align=["l", "c", "c", "c", "c"])
FIG(lat_png, "Round-trip time per endpoint: bars show the warm median, whiskers the p90 and "
    "crosses the first request of the run.")
P("Warm medians fell between about 130 and 370 ms. The JWT gate was quickest (128 ms) because it "
  "rejects the call before any database work. The QR resolver, which has to start a Deno isolate "
  "and run a SQL function, had a median of 247 ms. First requests took two to three times longer "
  "than warm ones. A volunteer filing a report never sees these delays, since the write goes to "
  "Room and the upload runs in the background. The delay people do notice is how long an "
  "assignment takes to reach a responder, and with a working connection that stays under one "
  "second.")
H2("Operational Observations")
P("Of all the components, the face-matching VM needed the most looking after. Its external IP is "
  "ephemeral and changes whenever the instance is stopped and started, and while it is stopped "
  "Lost and Found matching is simply unavailable. During our last round of checks the VM was not "
  "responding even though every managed endpoint was. The app reaches the face service only "
  "through `process-face`, which turns a failed call into a \"service unavailable\" status, so the "
  "outage affected matching alone; reporting and assignment carried on normally. We never had to "
  "touch the Supabase, LiveKit or Google services to keep them running. For us this was the "
  "clearest practical difference between running our own VM and renting managed services.")

# ================================================================= VII. LIMITATIONS
H1("Limitations and Future Work")
BULLETS([
    "The face service is a single VM serving plain HTTP. Putting it behind an HTTPS load balancer, "
    "or moving the CPU image to Cloud Run, would give it TLS, autoscaling and scale-to-zero.",
    "The Supabase project is in one region. For an actual Wari season we would move it to the "
    "Mumbai region and add read replicas for the organiser dashboards.",
    "Push-to-talk stops when the app goes to the background, since we have not added a foreground "
    "service yet.",
    "The face-match cut-off of 0.40 is a default we picked, not a value tuned on real Wari "
    "photographs.",
    "Stretches with no mobile data would need SMS or IVR fallbacks, which we have not built.",
])

# ================================================================= VIII. CONCLUSION
H1("Conclusion")
P("With VARI Sahayak, a team of four students was able to deploy sign-in, a relational database, "
  "live updates, push notifications, AI-assisted triage, face search and group voice while running "
  "only one server of our own, by renting each part from a cloud provider. Pay-per-use pricing "
  "also fits an event that is busy for three weeks a year. Most of our design effort went into "
  "deciding where each responsibility belongs: access rules in the database, secrets in edge "
  "functions, matching next to the responder data, face recognition on a VM, and the first copy "
  "of every incident on the phone. Holding to these choices is what lets volunteers keep "
  "reporting incidents on the stretches of the route where the network gives out.")

H1_plain("Acknowledgment")
P("We are grateful to the Department of Computer Science and Engineering (AI & ML) at VIT Pune "
  "for supporting this project.")

# ================================================================= REFERENCES
H1_plain("References")
for i, key in enumerate(ref_order, 1):
    p = doc.add_paragraph()
    fmt(p, WD_ALIGN_PARAGRAPH.JUSTIFY, after=1, hanging=0.3)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(0.3))
    r = p.add_run(f"[{i}]\t")
    set_run_font(r, 8)
    for part in re.split(r"(<i>.*?</i>)", REFS[key]):
        if not part:
            continue
        if part.startswith("<i>"):
            rr = p.add_run(part[3:-4])
            set_run_font(rr, 8, italic=True)
        else:
            rr = p.add_run(part)
            set_run_font(rr, 8)

unused = [k for k in REFS if k not in ref_order]
if unused:
    print("unused references:", unused)

doc.core_properties.title = "VARI Sahayak: Multi-Cloud Offline-First Incident Coordination"
doc.core_properties.author = "; ".join(a[0] for a in authors)
doc.core_properties.subject = "Cloud Computing course project"
doc.save(OUT)
print("wrote", OUT, "| tests", total_tests, "fail", total_fail, "| refs", len(ref_order))
