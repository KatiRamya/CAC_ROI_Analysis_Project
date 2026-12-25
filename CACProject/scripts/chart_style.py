"""Shared matplotlib style for EDA charts, diagrams and dashboard mock-ups."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter

S = ["#257DE0", "#F47230", "#00B894", "#F2A600", "#EE7FAC", "#008A17", "#6A4CE2", "#EC4647"]
NAVY, INK, INK2, GRID, MUTED = "#1F3864", "#252423", "#605E5C", "#E6E6E6", "#C4C4C4"
GOOD, WARN, BAD = "#2E7D32", "#F9A825", "#C62828"
SEQ = ["#CCE3FD", "#9DC8F7", "#6AABF1", "#338CED", "#2370CD", "#1757AC", "#0E3D7E"]

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 9.5, "axes.edgecolor": GRID, "axes.labelcolor": INK2,
    "xtick.color": INK2, "ytick.color": INK2, "axes.spines.top": False, "axes.spines.right": False,
    "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True,
    "axes.titleweight": "bold", "axes.titlesize": 11.5, "axes.titlelocation": "left", "axes.titlecolor": INK,
    "figure.dpi": 110, "savefig.dpi": 200, "savefig.bbox": "tight", "legend.frameon": False,
    "legend.fontsize": 8.8,
})


def inr(v, dec=2):
    """Indian short format: Cr (1e7) and L (1e5)."""
    a, sg = abs(v), ("−" if v < 0 else "")
    if a >= 1e7: return f"{sg}₹{a/1e7:.{dec}f} Cr"
    if a >= 1e5: return f"{sg}₹{a/1e5:.1f} L"
    if a >= 1e3: return f"{sg}₹{a/1e3:.1f}K"
    return f"{sg}₹{a:,.0f}"


def inr_axis(dec=1):
    return FuncFormatter(lambda v, _: inr(v, dec) if v else "0")


def pct_axis(dec=0):
    return FuncFormatter(lambda v, _: f"{v*100:.{dec}f}%")


def subtitle(ax, text, y=1.02):
    ax.text(0, y, text, transform=ax.transAxes, fontsize=8.8, color=INK2, va="bottom")


def short_seg(n):
    return {"Final-Year Students": "Final-Year Students", "Fresh Graduates": "Fresh Graduates",
            "Working Professionals - IT": "Working Prof. - IT", "Working Professionals - Non-IT": "Working Prof. - Non-IT",
            "Webinar Attendees": "Webinar Attendees", "Past Enquiries - Cold": "Past Enquiries - Cold",
            "Existing Learners - Upsell": "Existing Learners", "Purchased Lead List": "Purchased Lead List"}.get(n, n)
