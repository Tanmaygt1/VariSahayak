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
    "retrying background job. Authorisation lives in 81 PostgreSQL row-level security policies "
    "rather than in the app, responder matching runs as a SQL function inside the database, and "
    "every third-party secret is held by a serverless function so that none ships in the APK. "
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
P("The Wari is a pilgrimage on foot from Alandi and Dehu to Pandharpur that runs for roughly three "
  "weeks every monsoon. The people who keep it safe are spread thin along the route: volunteers "
  "from many organisations, police stationed at choke points, medical camps every few kilometres, "
  "and organisers who are trying to get an overall picture. When a pilgrim collapses, the volunteer "
  "standing next to them usually has no way of knowing which doctor is nearest and free. They make "
  "phone calls until somebody answers.")
P("Three things make this hard to fix with an ordinary app. The network is unreliable, and it fails "
  "precisely in dense crowds, which is where incidents happen. Many of the pilgrims who most need "
  "help do not carry a smartphone. And the load is seasonal: the system has to cope with a few "
  "weeks of heavy use and then sit almost idle for the rest of the year.")
P("That last point is what pushed us towards the cloud. Buying and running servers for a three-week "
  "event makes little sense, while the pay-per-use, on-demand model described by NIST {ref:nist} "
  "and by Armbrust *et al.* {ref:armbrust} matches the load profile closely. We therefore built "
  "VARI Sahayak so that the team writes only the mobile app, the database schema and a handful of "
  "small functions, and rents everything else. The main contributions of this paper are:")
BULLETS([
    "a working multi-cloud architecture that combines Backend-as-a-Service, Function-as-a-Service, "
    "Infrastructure-as-a-Service and Software-as-a-Service components, with a clear reason for each;",
    "an offline-first synchronisation design in which the cloud is the eventual system of record "
    "but never a precondition for capturing an incident;",
    "a security model where authorisation is enforced inside the managed database and third-party "
    "keys stay inside serverless functions;",
    "measurements of the deployed system's latency and a discussion of what the managed services "
    "did and did not take off our hands.",
])
P("Section II covers background and related work. Section III describes the architecture, "
  "Section IV the cloud design decisions in detail, and Section V the implementation and "
  "deployment. Section VI reports results, Section VII discusses limitations, and Section VIII "
  "concludes.")

# ================================================================= II. BACKGROUND
H1("Background and Related Work")
H2("Cloud Service Models")
P("The NIST definition {ref:nist} names three service models. Infrastructure-as-a-Service (IaaS) "
  "rents virtual machines, storage and networks; Platform-as-a-Service (PaaS) rents a managed "
  "runtime; Software-as-a-Service (SaaS) rents a finished application. Two newer categories sit "
  "between them. Backend-as-a-Service (BaaS) packages the common parts of a mobile back end, such "
  "as authentication, a database with an API, file storage and push, behind one SDK. "
  "Function-as-a-Service (FaaS) runs short stateless functions on demand and bills per invocation. "
  "Together these are usually called serverless computing {ref:berkeley}.")
H2("Serverless Trade-offs")
P("The Berkeley view of serverless {ref:berkeley} argues that it removes most operational work but "
  "brings limits on execution time, local state and start-up latency. Wang *et al.* measured the "
  "cold-start penalty on the major platforms {ref:coldstart}, and Hellerstein *et al.* warned that "
  "moving data to stateless functions can be slow and expensive {ref:hellerstein}. Our design took "
  "this second warning seriously: the data-heavy step, responder matching, runs inside the "
  "database instead of in a function that would have to pull every responder row across the network.")
H2("Mobile Cloud Computing and Disconnected Operation")
P("Mobile cloud computing moves storage and computation from the handset into the cloud "
  "{ref:dinh}. Its weak point is the radio link. Satyanarayanan *et al.* proposed nearby cloudlets "
  "to hide wide-area latency {ref:cloudlet}, and fog computing pushes processing towards the "
  "network edge for similar reasons {ref:fog}. We do not have edge hardware along the Wari route, so "
  "we treat the phone itself as the edge. This follows the local-first principle of Kleppmann "
  "*et al.* {ref:localfirst}: the local copy is primary and the cloud copy is a replica that catches "
  "up. In CAP terms {ref:cap} the system picks availability during a partition and accepts "
  "eventual consistency {ref:vogels} once the partition heals.")
H2("Gap Addressed")
P("Existing crowd-management tools tend to be either dashboards for organisers that assume good "
  "connectivity, or consumer SOS apps that assume the person in trouble has a phone. Neither fits "
  "the Wari. VARI Sahayak targets the people already serving pilgrims, works without a signal, and "
  "includes an assisted path for pilgrims with no phone at all.")

# ================================================================= III. ARCHITECTURE
H1("System Architecture")
P("Fig. 1 shows the deployed system. It has three tiers. The phone runs a native Kotlin app with "
  "its own Room database. The middle tier is a single hosted Supabase project, which provides the "
  "managed PostgreSQL database and the services built on it. The outer tier is a set of "
  "specialised services from other providers, each used for one job.")
FIG(arch_png, "Deployed multi-cloud architecture. Dashed outline: the managed Supabase project. "
    "Italic tags give each component's service model. Edge functions are the only path from the "
    "client to Gemini and the face-matching VM.")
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
P("The split follows one rule: rent the most managed option that does the job, and drop down a "
  "level only when something forces it. Most of the back end is BaaS. Four pieces of logic need to "
  "hold a secret or call another service, so they became edge functions. Face matching needs "
  "OpenCV, TensorFlow model weights and more memory and run time than an edge function allows, so it "
  "runs in a Docker container {ref:docker} on a Compute Engine VM {ref:gce}, the only IaaS "
  "component in the system.")

# ================================================================= IV. CLOUD DESIGN
H1("Cloud Design Decisions")
H2("Authorisation Inside the Managed Database")
P("Because the Android app talks to PostgREST directly, any check made only in the app can be "
  "skipped by anyone who calls the REST API with the public anon key. All access control is "
  "therefore written as PostgreSQL row-level security (RLS) policies {ref:rls}. The schema has 23 "
  "tables and 81 policies, covering six roles: volunteer, medical, police and NGO responder, "
  "organiser and administrator. A volunteer sees the incidents they reported or were assigned; a "
  "medical responder sees medical cases in their area; organisers see everything. Each request "
  "carries the user's JWT {ref:jwt}, and Postgres evaluates the policies against the identity "
  "inside it. The app's own role checks only decide which buttons to draw.")
P("Two details turned out to matter. Every policy wraps `auth.uid()` in a sub-select so Postgres "
  "evaluates it once per statement rather than once per row, and every column a policy filters on "
  "is indexed. In addition, the Realtime service does not apply RLS to DELETE events, so rows that "
  "hold pilgrim or medical data are never hard-deleted from published tables; they move to a "
  "cancelled or resolved state instead.")
H2("Serverless Functions as a Secret Boundary")
P("Anything compiled into an APK can be extracted from it, so a key inside the app is effectively "
  "public. The four edge functions exist mostly to keep secrets on the server side. "
  "`classify-incident` holds the Gemini key; `livekit-token` holds the LiveKit signing secret and "
  "mints a short-lived join token for an allowlisted room; `process-face` holds the face service's "
  "API key and writes match status back to Postgres under the caller's RLS; and `resolve-location` "
  "answers public QR scans. The first three are configured with `verify_jwt = true`, so the "
  "platform rejects unauthenticated calls before any of our code runs. The public resolver reads "
  "data only through a `SECURITY DEFINER` function that returns a fixed set of columns marked "
  "safe to disclose.")
H2("Offline-First Synchronisation")
P("The cloud is the system of record, but it is never required at the moment an incident is "
  "captured. Fig. 2 shows the path. The app validates the input, generates a `client_id` on the "
  "device, writes the row to Room with state `PENDING_SYNC`, and shows it at once. A WorkManager job "
  "with a network constraint later uploads pending rows with an upsert keyed on `client_id`. "
  "Because the key is fixed before the first attempt, sending the same row twice cannot create a "
  "second incident, so the job can retry freely. Failed attempts back off exponentially from 30 s, "
  "a 15-minute periodic job covers anything missed, and the job is re-armed after a reboot.")
FIG(sync_png, "Offline-first write path. The UI reads only from Room, so it behaves the same "
    "online and offline; the cloud copy converges once connectivity returns.")
P("Conflicts are settled by ownership. The server owns status, priority and assignment; the device "
  "owns what the reporter typed. A local record still waiting to sync is never overwritten by an "
  "older server copy. This is the eventual-consistency trade-off from Section II applied to a "
  "concrete schema.")
H2("Realtime Updates With Reconciliation")
P("Assignments and status changes reach phones through Supabase Realtime, which turns "
  "PostgreSQL's write-ahead log into row-change events on a WebSocket {ref:websocket}. A socket "
  "on a moving phone drops often, so Realtime is treated as a hint and not as the source of truth. "
  "Each time a channel returns to the subscribed state the client runs a reconciliation fetch to "
  "pick up anything that changed while it was disconnected. Firebase Cloud Messaging {ref:fcm} "
  "wakes a backgrounded app, and its payload carries only an incident ID and a type; the app then "
  "fetches the real data from Postgres under RLS.")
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
P("Gemini is called only from `classify-incident`, and only after the incident has already been "
  "saved. The function asks for a structured response containing a category and a severity "
  "from 1 to 5, validates it against a schema, and discards anything outside the allowed values. "
  "Every failure, including timeouts, quota errors and malformed output, returns the same "
  "\"no suggestion\" answer. On the device a deterministic priority engine applies the rules in "
  "a fixed order: an SOS flag pins the incident to critical, medical and crowd-surge incidents get "
  "a safety floor, and the AI hint may raise a score but never lower it. The system therefore "
  "behaves correctly when the AI service is unavailable.")
H2("IaaS Where Serverless Does Not Fit")
P("The Lost and Found desk compares a photo of a found person with photos attached to open "
  "missing-person reports. The service detects faces with RetinaFace {ref:retinaface}, embeds them "
  "with Facenet {ref:facenet}, and ranks candidates by cosine distance. It runs under Gunicorn in a "
  "Docker container on an e2-class Compute Engine VM and keeps embeddings in MongoDB Atlas, apart "
  "from the pilgrim records. The edge function is the only caller and authenticates with an API "
  "key. Every result goes to a human for review; the system never declares a match on its own.")
H2("Managed Real-Time Voice")
P("The walkie-talkie feature uses WebRTC {ref:webrtc} through a LiveKit selective forwarding unit "
  "{ref:livekit}. An SFU forwards each speaker's Opus stream instead of mixing them, so a small "
  "instance carries many listeners. We first self-hosted LiveKit on a Compute Engine VM and later "
  "moved to LiveKit Cloud, which provides TLS signalling (`wss://`) without us managing "
  "certificates, a reserved IP or firewall rules.")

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
P("The whole back end is described in the repository. The schema exists only as migrations under "
  "`supabase/migrations`; `supabase db push` applies them to the hosted project, and "
  "`supabase db reset` rebuilds a local copy from nothing. Edge functions are deployed with "
  "`supabase functions deploy`, and their secrets are set with `supabase secrets set`, which keeps "
  "them out of git. The face service is deployed with `docker compose up -d --build` on the VM, and "
  "its health check allows a 90-second start period because the first boot downloads the model "
  "weights. The Android build reads only the public Supabase URL, the anon key and a "
  "platform-restricted Maps key from a git-ignored `.env` file.")
P("Keeping the infrastructure in code also helped the team. Several members worked on the "
  "project at the same time, and because every schema change was a migration file, database changes "
  "went through pull requests and review like any other code instead of being clicked into a shared "
  "dashboard.")
P("For a pilgrim without a phone, a volunteer or help desk scans a QR tag that holds only an opaque "
  "token. The token is resolved on the server, so a lost or photographed tag reveals nothing "
  "personal, and the resulting incident goes through the same pipeline as any other.")

# ================================================================= VI. RESULTS
H1("Results and Evaluation")
H2("Build and Tests")
if total_tests:
    P(f"A clean debug build of the client completed with the Gradle wrapper on JDK 21. The JVM unit "
      f"test suite ran {total_tests} tests across 13 test classes ({len(suites)} nested suites), with {total_fail} "
      f"failures" + (f" and {total_skip} skipped" if total_skip else "") + ". They cover the "
      f"priority rules (including 18 cases that an SOS is always critical and 11 that AI can only "
      f"raise a score), the responder-matching rules, role permissions, hotspot clustering, "
      f"Lost and Found candidate ranking, dashboard metrics and parsing of edge-function responses.")
else:
    P("A clean debug build of the client completed with the Gradle wrapper on JDK 21.")
H2("Security Checks Against the Live Project")
P("We probed the deployed project directly rather than through the app. An anonymous read of the "
  "`incidents` table through PostgREST was refused with HTTP 401 and a Postgres permission error. "
  "Calls to `classify-incident`, `livekit-token` and `process-face` without a user JWT were "
  "rejected with 401 by the platform gateway. The public resolver accepted an unauthenticated "
  "request, as intended, and returned 404 for an unknown token without revealing anything else. "
  "Finally, we unpacked the debug APK and searched it for the LiveKit key and secret, the "
  "face-service key and the string `service_role`; none of them was present.")
H2("Latency")
P("Table III and Fig. 3 show round-trip times to the live services, measured from a home broadband "
  "connection in Pune with twelve requests per endpoint. The first request is shown separately "
  "because it includes DNS, TCP and TLS setup and, for functions, a possible cold start "
  "{ref:coldstart}.")
TABLE("Measured Round-Trip Time (ms)",
      ["Endpoint", "First", "Median", "p90", "HTTP"],
      [[r[0], str(r[1]), str(r[2]), str(r[3]), r[4]] for r in LAT],
      [1.35, 0.5, 0.55, 0.45, 0.45], align=["l", "c", "c", "c", "c"])
FIG(lat_png, "Round-trip time to each cloud endpoint. Bars: warm median; whiskers: p90; "
    "crosses: first request of the run.")
P("Warm requests settled between roughly 130 and 370 ms. The gateway that rejects a missing JWT "
  "answered fastest, since it does no database work. The resolver, which starts a Deno isolate and "
  "calls a SQL function, came in at 247 ms. First requests were two to three times slower. A volunteer "
  "never waits for any of these, because the write goes to Room first and the upload happens in the "
  "background. The assignment notification is the latency that actually affects people, and it "
  "stays well under a second on a working connection.")
H2("Operational Observations")
P("The face-matching VM is the part of the system that needed the most attention. Its external IP is "
  "ephemeral and changes if the instance is stopped, and a stopped VM simply makes the Lost and "
  "Found matcher unavailable. During our final checks the VM was not answering while every managed "
  "endpoint was. Because the face service sits behind `process-face`, which turns a failed call into "
  "a \"service unavailable\" status, an outage there disables only Lost and Found matching and "
  "leaves incident reporting untouched. The managed services, by contrast, needed no attention at all. This "
  "difference between IaaS and BaaS was the most practical lesson of the project.")

# ================================================================= VII. LIMITATIONS
H1("Limitations and Future Work")
BULLETS([
    "The face service runs on a single VM over plain HTTP. Moving it behind an HTTPS load balancer, "
    "or onto Cloud Run with a GPU-free CPU image, would add TLS, autoscaling and scale-to-zero.",
    "The Supabase project lives in one region. A Wari-season deployment should pin it to the "
    "Mumbai region and add read replicas for the organiser dashboards.",
    "Push-to-talk stops when the app is backgrounded because there is no foreground service yet.",
    "The face-match threshold is an engineering default and has not been tuned on real Wari photos.",
    "SMS and IVR fallbacks for areas with no data connection are left as future scope.",
])

# ================================================================= VIII. CONCLUSION
H1("Conclusion")
P("VARI Sahayak shows that a small student team can field a system with authentication, a "
  "relational database, realtime updates, push notifications, AI assistance, biometric search and "
  "live voice by renting each piece as a managed cloud service. The cloud model also suited the "
  "event's short, intense season. The design work that remained was mainly deciding where each "
  "responsibility should sit: authorisation in the database, secrets in functions, matching next "
  "to the data, heavy computer vision on a VM, and the first copy of every incident on the phone. "
  "Following these decisions consistently is what lets the system keep working when the network "
  "along the route does not.")

H1_plain("Acknowledgment")
P("The authors thank the Department of CSE (AI & ML), Vishwakarma Institute of Technology, Pune, "
  "for its guidance and support during this work.")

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
