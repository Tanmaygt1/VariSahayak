"""Widescreen figures for the slide deck. Writes _tmp/slide_arch.png and _tmp/slide_latency.png."""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

HERE = os.path.dirname(os.path.abspath(__file__))
TMP = os.path.join(HERE, "_tmp")
os.makedirs(TMP, exist_ok=True)
plt.rcParams["font.family"] = "Segoe UI"

NAVY, SAFFRON, INK, MUTED = "#13294B", "#E07A1F", "#1F2933", "#5B6775"
TAGC = {"BaaS": "#2E6FB7", "DBaaS": "#2E6FB7", "FaaS": "#7A4FB5", "IaaS": "#C0392B", "SaaS": "#2F8F5B"}


def arch():
    fig, ax = plt.subplots(figsize=(12, 5.6), dpi=200)
    ax.set_xlim(0, 120)
    ax.set_ylim(0, 56)
    ax.set_ylim(0.5, 56)
    ax.axis("off")

    def box(x, y, w, h, title, sub, tag=None, fc="white", ec="#9AA5B1", tc=INK):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.2,rounding_size=0.8",
                                    fc=fc, ec=ec, lw=1.2))
        ax.text(x + w / 2, y + h * 0.64, title, ha="center", va="center", fontsize=11.5,
                weight="bold", color=tc)
        ax.text(x + w / 2, y + h * 0.30, sub, ha="center", va="center", fontsize=9, color=MUTED
                if tc == INK else "#D6DEE8")
        if tag:
            ax.text(x + w - 0.6, y + h - 0.6, tag, ha="right", va="top", fontsize=8, weight="bold",
                    color=TAGC[tag])

    # device
    box(1, 20, 18.5, 16, "Android App", "Kotlin + Compose\nRoom offline DB", fc=NAVY, ec=NAVY, tc="white")
    # supabase group
    ax.add_patch(FancyBboxPatch((28, 7), 52, 47, boxstyle="round,pad=0.3,rounding_size=1.2",
                                fc="#F3F6FA", ec="#2E6FB7", lw=1.4, ls="--"))
    ax.text(54, 52.2, "Supabase  —  managed backend (PaaS / BaaS)", ha="center", va="center",
            fontsize=12, weight="bold", color="#2E6FB7")
    box(30, 38, 15, 11, "Auth", "JWT sessions", "BaaS")
    box(46.5, 38, 15, 11, "PostgREST", "auto REST API", "BaaS")
    box(63, 38, 15, 11, "Realtime", "WebSocket", "BaaS")
    box(30, 24, 22.5, 11, "PostgreSQL 17", "23 tables · 81 RLS policies", "DBaaS")
    box(55.5, 24, 22.5, 11, "Edge Functions", "4 Deno functions", "FaaS")
    ax.text(54, 15.0, "Matching runs as SQL inside the database\nSecrets live only in edge functions",
            ha="center", va="center", fontsize=9.5, color=MUTED, style="italic")
    # external
    box(87, 42, 31, 10, "Gemini API", "incident classification", "SaaS")
    box(87, 30, 31, 10, "Google Compute Engine VM", "Docker · DeepFace · MongoDB Atlas", "IaaS")
    box(87, 18, 31, 10, "LiveKit Cloud", "WebRTC push-to-talk voice", "SaaS")
    box(87, 6, 31, 10, "Firebase FCM · Google Maps", "push alerts · map tiles", "SaaS")

    def arrow(x1, y1, x2, y2, label="", col=INK, ls="-"):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="<|-|>", lw=1.3, color=col, ls=ls, mutation_scale=11))
        if label:
            ax.text((x1 + x2) / 2, (y1 + y2) / 2 + 1.2, label, ha="center", fontsize=9, color=col)

    arrow(19.8, 30, 29.6, 30, "", NAVY)
    ax.text(24.2, 31.0, "HTTPS" + chr(10) + "WSS", ha="center", fontsize=8, color=NAVY)
    arrow(78.3, 30, 86.8, 46, "", "#7A4FB5")
    arrow(78.3, 29, 86.8, 35, "", "#7A4FB5")
    ax.text(83.3, 49.0, "server" + chr(10) + "side", ha="center", fontsize=8, color="#7A4FB5")
    # device direct to LiveKit / FCM: routed under the Supabase box
    ax.plot([10.2, 10.2, 84, 84], [19.7, 2.5, 2.5, 23], color=SAFFRON, lw=1.3, ls=(0, (4, 3)))
    for yy in (23, 11):
        ax.annotate("", xy=(86.8, yy), xytext=(84, yy),
                    arrowprops=dict(arrowstyle="-|>", lw=1.3, color=SAFFRON, mutation_scale=11))
    ax.text(47, 4.0, "direct from phone: WebRTC voice (token minted by edge function) and FCM push",
            fontsize=9, color=SAFFRON, ha="center")
    fig.savefig(os.path.join(TMP, "slide_arch.png"), bbox_inches="tight", pad_inches=0.05,
                transparent=False, facecolor="white")
    plt.close(fig)


def latency():
    LAT = [("Supabase Auth", 637, 368, 649), ("PostgREST (RLS)", 934, 300, 377),
           ("Edge fn + SQL", 861, 247, 381), ("Edge fn JWT gate", 291, 128, 142),
           ("LiveKit Cloud", 178, 140, 154)]
    fig, ax = plt.subplots(figsize=(6.4, 3.6), dpi=200)
    y = list(range(len(LAT)))[::-1]
    med = [r[2] for r in LAT]
    ax.barh(y, med, color=NAVY, height=0.55, label="Median (warm)")
    ax.scatter([r[1] for r in LAT], y, marker="o", s=34, color=SAFFRON, zorder=3,
               label="First request (cold)")
    for yi, m in zip(y, med):
        ax.text(m - 10, yi, f"{m} ms", va="center", ha="right", fontsize=9, color="white", weight="bold")
    ax.set_yticks(y)
    ax.set_yticklabels([r[0] for r in LAT], fontsize=10, color=INK)
    ax.set_xlabel("Round-trip time from Pune (ms)", fontsize=10, color=MUTED)
    ax.set_xlim(0, 1000)
    ax.tick_params(axis="x", labelsize=9, colors=MUTED)
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    for s in ("left", "bottom"):
        ax.spines[s].set_color("#C5CDD6")
    ax.legend(fontsize=9, frameon=False, loc="lower right")
    fig.tight_layout()
    fig.savefig(os.path.join(TMP, "slide_latency.png"), facecolor="white")
    plt.close(fig)


arch()
latency()
print("ok")
