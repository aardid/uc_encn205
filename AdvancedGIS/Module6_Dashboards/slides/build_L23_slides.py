"""
Build Lecture 23: Real-time GIS & Sensor Data
Advanced GIS Module — Spatial Dashboards & Web Applications (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L23_*.png
  - PowerPoint: slides/L23_Realtime_GIS.pptx (~20 slides)

Prerequisites: Students completed M1-M5, L21-L22 (Streamlit dashboards, multi-page apps,
caching, API connections).
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
import os

# ════════════════════════════════════════════════════════════════════════════
# STYLE CONSTANTS
# ════════════════════════════════════════════════════════════════════════════

BLUE = "#0f3460"
RED = "#dc3545"
TEAL = "#00b4d8"
LIGHT = "#e8f0fe"
DARK = "#1a1a2e"
WHITE = "#ffffff"
GREY = "#f5f7fa"

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
FIG_DIR = os.path.join(SCRIPT_DIR, "figures")
os.makedirs(FIG_DIR, exist_ok=True)


# ════════════════════════════════════════════════════════════════════════════
# PART 1: GENERATE FIGURES
# ════════════════════════════════════════════════════════════════════════════

def fig_polling_vs_push():
    """Comparison diagram of polling, push (SSE/WebSocket), and webhook patterns."""
    fig, axes = plt.subplots(1, 3, figsize=(16, 5))

    for ax in axes:
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 8)
        ax.axis("off")

    # --- Polling ---
    ax = axes[0]
    ax.set_title("Polling", fontsize=16, fontweight="bold", color=BLUE, pad=10)
    # Client box
    box_c = FancyBboxPatch((0.5, 5.5), 3, 1.5, boxstyle="round,pad=0.15",
                           facecolor=BLUE, alpha=0.9, edgecolor="white", linewidth=2)
    ax.add_patch(box_c)
    ax.text(2, 6.25, "Client\n(Streamlit)", ha="center", va="center",
            fontsize=10, fontweight="bold", color="white")
    # Server box
    box_s = FancyBboxPatch((6, 5.5), 3, 1.5, boxstyle="round,pad=0.15",
                           facecolor=TEAL, alpha=0.9, edgecolor="white", linewidth=2)
    ax.add_patch(box_s)
    ax.text(7.5, 6.25, "Server\n(API)", ha="center", va="center",
            fontsize=10, fontweight="bold", color="white")
    # Arrows: repeated requests
    for i, y_off in enumerate([4.5, 3.2, 1.9]):
        ax.annotate("", xy=(6, y_off + 0.3), xytext=(3.5, y_off + 0.3),
                     arrowprops=dict(arrowstyle="-|>", color=BLUE, lw=1.8))
        ax.text(4.75, y_off + 0.55, f"Request {i+1}", ha="center", fontsize=8, color=BLUE)
        ax.annotate("", xy=(3.5, y_off - 0.1), xytext=(6, y_off - 0.1),
                     arrowprops=dict(arrowstyle="-|>", color=TEAL, lw=1.8))
        label = "Data" if i < 2 else "No change"
        col = TEAL if i < 2 else RED
        ax.text(4.75, y_off - 0.35, label, ha="center", fontsize=8, color=col)
    ax.text(5, 0.8, "Client asks repeatedly\n(every N seconds)", ha="center",
            fontsize=9, color="#555555", style="italic")

    # --- Push (SSE / WebSocket) ---
    ax = axes[1]
    ax.set_title("Push (SSE / WebSocket)", fontsize=16, fontweight="bold", color=BLUE, pad=10)
    box_c2 = FancyBboxPatch((0.5, 5.5), 3, 1.5, boxstyle="round,pad=0.15",
                            facecolor=BLUE, alpha=0.9, edgecolor="white", linewidth=2)
    ax.add_patch(box_c2)
    ax.text(2, 6.25, "Client\n(Browser)", ha="center", va="center",
            fontsize=10, fontweight="bold", color="white")
    box_s2 = FancyBboxPatch((6, 5.5), 3, 1.5, boxstyle="round,pad=0.15",
                            facecolor=TEAL, alpha=0.9, edgecolor="white", linewidth=2)
    ax.add_patch(box_s2)
    ax.text(7.5, 6.25, "Server\n(Data Source)", ha="center", va="center",
            fontsize=10, fontweight="bold", color="white")
    # Single connection arrow
    ax.annotate("", xy=(6, 4.8), xytext=(3.5, 4.8),
                 arrowprops=dict(arrowstyle="-|>", color=BLUE, lw=1.8))
    ax.text(4.75, 5.05, "Subscribe", ha="center", fontsize=8, color=BLUE)
    # Push events downward
    for i, y_off in enumerate([3.8, 2.6, 1.4]):
        ax.annotate("", xy=(3.5, y_off), xytext=(6, y_off),
                     arrowprops=dict(arrowstyle="-|>", color="#2d6a4f", lw=2))
        ax.text(4.75, y_off + 0.25, f"Event {i+1}", ha="center", fontsize=8, color="#2d6a4f")
    ax.text(5, 0.6, "Server pushes when\nnew data available", ha="center",
            fontsize=9, color="#555555", style="italic")

    # --- Webhook ---
    ax = axes[2]
    ax.set_title("Webhook", fontsize=16, fontweight="bold", color=BLUE, pad=10)
    box_app = FancyBboxPatch((0.5, 5.5), 3, 1.5, boxstyle="round,pad=0.15",
                             facecolor=BLUE, alpha=0.9, edgecolor="white", linewidth=2)
    ax.add_patch(box_app)
    ax.text(2, 6.25, "Your App\n(Endpoint)", ha="center", va="center",
            fontsize=10, fontweight="bold", color="white")
    box_ext = FancyBboxPatch((6, 5.5), 3, 1.5, boxstyle="round,pad=0.15",
                             facecolor="#e85d04", alpha=0.9, edgecolor="white", linewidth=2)
    ax.add_patch(box_ext)
    ax.text(7.5, 6.25, "External\nService", ha="center", va="center",
            fontsize=10, fontweight="bold", color="white")
    # Register
    ax.annotate("", xy=(6, 4.8), xytext=(3.5, 4.8),
                 arrowprops=dict(arrowstyle="-|>", color=BLUE, lw=1.8))
    ax.text(4.75, 5.05, "Register URL", ha="center", fontsize=8, color=BLUE)
    # Callback
    ax.annotate("", xy=(3.5, 3.3), xytext=(6, 3.3),
                 arrowprops=dict(arrowstyle="-|>", color="#e85d04", lw=2.5))
    ax.text(4.75, 3.55, "HTTP POST (event data)", ha="center", fontsize=8, color="#e85d04")
    # Trigger event
    box_ev = FancyBboxPatch((6.5, 1.5), 2.5, 1.0, boxstyle="round,pad=0.1",
                            facecolor="#fff3cd", edgecolor="#e85d04", linewidth=1.5)
    ax.add_patch(box_ev)
    ax.text(7.75, 2.0, "Trigger:\nEarthquake\ndetected!", ha="center",
            fontsize=8, color="#e85d04", fontweight="bold")
    ax.annotate("", xy=(7.75, 3.0), xytext=(7.75, 2.5),
                 arrowprops=dict(arrowstyle="-|>", color="#e85d04", lw=1.5))
    ax.text(5, 0.6, "Service calls your URL\nwhen event happens", ha="center",
            fontsize=9, color="#555555", style="italic")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L23_polling_vs_push.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_geonet_api():
    """API request -> JSON -> GeoDataFrame -> Map pipeline."""
    fig, ax = plt.subplots(figsize=(14, 4.5))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 4.5)
    ax.axis("off")

    stages = [
        (1.5, 2.2, "HTTP GET\nRequest", BLUE,
         "requests.get(\n'api.geonet.org.nz\n/quake?MMI=3')"),
        (4.3, 2.2, "JSON\nResponse", TEAL,
         '{"type": "Feature\nCollection",\n"features": [...]}'),
        (7.1, 2.2, "Parse to\nGeoDataFrame", "#e85d04",
         "gpd.GeoDataFrame(\ndata, geometry=\npoints_from_xy)"),
        (9.9, 2.2, "Filter &\nProcess", "#2d6a4f",
         "gdf[gdf.magnitude\n>= threshold]\n.sort_values('time')"),
        (12.7, 2.2, "Visualise\non Map", RED,
         "folium.Map() +\nCircleMarker()\nradius ~ magnitude"),
    ]

    for x, y, label, color, desc in stages:
        box = FancyBboxPatch((x - 1.1, y - 0.65), 2.2, 1.3,
                             boxstyle="round,pad=0.12", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.1, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")
        ax.text(x, y - 1.15, desc, ha="center", va="top", fontsize=7.5,
                color="#555555", fontfamily="monospace")

    for i in range(len(stages) - 1):
        x1 = stages[i][0] + 1.1
        x2 = stages[i + 1][0] - 1.1
        ax.annotate("", xy=(x2, 2.2), xytext=(x1, 2.2),
                     arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.5))

    ax.set_title("Real-time Pipeline: GeoNet API to Interactive Map",
                 fontsize=16, fontweight="bold", color=BLUE, pad=15)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L23_geonet_api.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_auto_refresh():
    """Streamlit rerun loop diagram."""
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Central loop
    steps = [
        (5, 7.0, "App Starts", BLUE),
        (5, 5.5, "Fetch Data\nfrom API", TEAL),
        (5, 4.0, "Update\nDisplay", "#e85d04"),
        (5, 2.5, "time.sleep(60)", "#888888"),
        (5, 1.0, "st.rerun()", RED),
    ]

    for x, y, label, color in steps:
        box = FancyBboxPatch((x - 1.2, y - 0.5), 2.4, 1.0,
                             boxstyle="round,pad=0.12", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")

    # Downward arrows
    for i in range(len(steps) - 1):
        ax.annotate("", xy=(5, steps[i + 1][1] + 0.5), xytext=(5, steps[i][1] - 0.5),
                     arrowprops=dict(arrowstyle="-|>", color="#555555", lw=2))

    # Loop-back arrow from st.rerun() to App Starts
    ax.annotate("", xy=(3.3, 7.0), xytext=(3.3, 1.0),
                 arrowprops=dict(arrowstyle="-|>", color=RED, lw=2.5,
                                 connectionstyle="arc3,rad=0.4"))
    ax.text(1.8, 4.0, "Loop\nback", ha="center", fontsize=10, fontweight="bold",
            color=RED)

    # Side annotations
    ax.text(7.5, 5.5, "requests.get()\nparse JSON\nupdate GeoDataFrame",
            ha="left", fontsize=9, color="#555555", fontfamily="monospace",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT, alpha=0.8))

    ax.text(7.5, 4.0, "st.map() / folium\nst.plotly_chart()\nst.metric()",
            ha="left", fontsize=9, color="#555555", fontfamily="monospace",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT, alpha=0.8))

    ax.text(7.5, 2.5, "Controls refresh\ninterval (seconds)",
            ha="left", fontsize=9, color="#555555",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT, alpha=0.8))

    ax.set_title("Streamlit Auto-Refresh Loop Pattern",
                 fontsize=16, fontweight="bold", color=BLUE, pad=10)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L23_auto_refresh.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_alert_system():
    """Threshold monitoring with alert levels."""
    fig, ax = plt.subplots(figsize=(12, 6))

    np.random.seed(23)
    hours = np.arange(0, 48, 0.5)
    # Simulate earthquake magnitudes over 48 hours
    magnitudes = np.random.exponential(1.5, len(hours)) + 1.0
    # Add a few larger events
    magnitudes[20] = 5.8
    magnitudes[45] = 4.7
    magnitudes[60] = 6.2
    magnitudes[72] = 5.1

    ax.bar(hours, magnitudes, width=0.4, color=[
        RED if m >= 5.0 else ("#ff9800" if m >= 4.0 else (TEAL if m >= 3.0 else "#90caf9"))
        for m in magnitudes
    ], edgecolor="white", linewidth=0.3, alpha=0.85)

    # Threshold lines
    ax.axhline(y=5.0, color=RED, linewidth=2, linestyle="--", alpha=0.8)
    ax.text(47.5, 5.15, "ALERT: M5.0+\nst.error()", ha="right", fontsize=9,
            fontweight="bold", color=RED,
            bbox=dict(boxstyle="round,pad=0.3", facecolor="#ffcccc", alpha=0.9))

    ax.axhline(y=4.0, color="#ff9800", linewidth=1.5, linestyle="--", alpha=0.7)
    ax.text(47.5, 4.15, "WARNING: M4.0+\nst.warning()", ha="right", fontsize=9,
            fontweight="bold", color="#ff9800",
            bbox=dict(boxstyle="round,pad=0.3", facecolor="#fff3cd", alpha=0.9))

    ax.axhline(y=3.0, color=TEAL, linewidth=1.5, linestyle="--", alpha=0.6)
    ax.text(47.5, 3.15, "INFO: M3.0+\nst.info()", ha="right", fontsize=9,
            color=TEAL,
            bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT, alpha=0.9))

    ax.set_xlabel("Hours ago", fontsize=12)
    ax.set_ylabel("Magnitude", fontsize=12)
    ax.set_title("Threshold-Based Alert System: Earthquake Monitoring",
                 fontsize=14, fontweight="bold", color=BLUE)
    ax.set_xlim(-0.5, 48.5)
    ax.set_ylim(0, 7.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.2)
    ax.invert_xaxis()

    # Legend
    legend_patches = [
        mpatches.Patch(color="#90caf9", label="M < 3.0 (minor)"),
        mpatches.Patch(color=TEAL, label="M 3.0-3.9 (light)"),
        mpatches.Patch(color="#ff9800", label="M 4.0-4.9 (moderate)"),
        mpatches.Patch(color=RED, label="M 5.0+ (strong)"),
    ]
    ax.legend(handles=legend_patches, fontsize=9, loc="upper left", framealpha=0.9)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L23_alert_system.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_live_dashboard():
    """Annotated wireframe of a live earthquake dashboard."""
    fig, ax = plt.subplots(figsize=(14, 7))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 8)
    ax.axis("off")

    # Main frame
    main = FancyBboxPatch((0.3, 0.3), 13.4, 7.2, boxstyle="round,pad=0.1",
                          facecolor=WHITE, edgecolor="#cccccc", linewidth=2)
    ax.add_patch(main)

    # Title bar
    title_bar = FancyBboxPatch((0.3, 7.0), 13.4, 0.5, boxstyle="round,pad=0.05",
                               facecolor=BLUE, edgecolor=BLUE, linewidth=1)
    ax.add_patch(title_bar)
    ax.text(7, 7.25, "Canterbury Live Earthquake Monitor", ha="center",
            va="center", fontsize=14, fontweight="bold", color="white")

    # Sidebar
    sidebar = FancyBboxPatch((0.5, 0.5), 3.0, 6.3, boxstyle="round,pad=0.05",
                             facecolor=GREY, edgecolor="#cccccc", linewidth=1)
    ax.add_patch(sidebar)
    ax.text(2.0, 6.5, "SIDEBAR", ha="center", fontsize=10, fontweight="bold", color=BLUE)
    sidebar_items = [
        "Refresh: 60s",
        "Min magnitude: 2.0",
        "Time range: 24h",
        "Show alerts: ON",
        "Data source: GeoNet",
        "Last update: 14:32",
    ]
    for i, item in enumerate(sidebar_items):
        y_pos = 6.0 - i * 0.55
        box_item = FancyBboxPatch((0.7, y_pos - 0.18), 2.6, 0.36,
                                  boxstyle="round,pad=0.05",
                                  facecolor=WHITE, edgecolor="#dddddd", linewidth=0.8)
        ax.add_patch(box_item)
        ax.text(2.0, y_pos, item, ha="center", fontsize=8, color="#555555")

    # Main content area - Map
    map_box = FancyBboxPatch((3.8, 3.2), 5.5, 3.5, boxstyle="round,pad=0.05",
                             facecolor="#e8f4ea", edgecolor="#cccccc", linewidth=1)
    ax.add_patch(map_box)
    ax.text(6.55, 6.4, "Interactive Map (Folium)", ha="center", fontsize=10,
            fontweight="bold", color=BLUE)
    # Simulate map dots
    np.random.seed(42)
    for _ in range(12):
        mx = 4.2 + np.random.rand() * 4.7
        my = 3.5 + np.random.rand() * 2.8
        size = 3 + np.random.rand() * 8
        ax.plot(mx, my, "o", markersize=size, color=RED, alpha=0.6)
    ax.text(6.55, 3.4, "Canterbury Region", ha="center", fontsize=8,
            color="#888888", style="italic")

    # Metrics row
    metrics = [("Total Events", "47", TEAL), ("Max Mag", "5.8", RED),
               ("Avg Depth", "12.3 km", BLUE)]
    for i, (label, value, color) in enumerate(metrics):
        mx = 3.8 + i * 1.9
        box_m = FancyBboxPatch((mx, 2.3), 1.7, 0.7, boxstyle="round,pad=0.05",
                               facecolor=LIGHT, edgecolor=color, linewidth=1.5)
        ax.add_patch(box_m)
        ax.text(mx + 0.85, 2.75, value, ha="center", fontsize=12, fontweight="bold", color=color)
        ax.text(mx + 0.85, 2.45, label, ha="center", fontsize=7, color="#888888")

    # Time series chart area
    chart_box = FancyBboxPatch((9.6, 3.2), 3.9, 3.5, boxstyle="round,pad=0.05",
                               facecolor=GREY, edgecolor="#cccccc", linewidth=1)
    ax.add_patch(chart_box)
    ax.text(11.55, 6.4, "Time Series (Plotly)", ha="center", fontsize=10,
            fontweight="bold", color=BLUE)
    # Simulate time series
    xs = np.linspace(9.9, 13.2, 30)
    ys = 4.5 + np.random.rand(30) * 1.5
    ax.plot(xs, ys, color=TEAL, linewidth=1.5, alpha=0.8)
    ax.fill_between(xs, 3.5, ys, alpha=0.1, color=TEAL)

    # Alert box
    alert_box = FancyBboxPatch((9.6, 2.3), 3.9, 0.7, boxstyle="round,pad=0.05",
                               facecolor="#ffcccc", edgecolor=RED, linewidth=1.5)
    ax.add_patch(alert_box)
    ax.text(11.55, 2.65, "ALERT: M5.8 earthquake 12 min ago  |  Depth: 8 km",
            ha="center", fontsize=8, fontweight="bold", color=RED)

    # Data table area
    table_box = FancyBboxPatch((3.8, 0.5), 9.7, 1.5, boxstyle="round,pad=0.05",
                               facecolor=WHITE, edgecolor="#cccccc", linewidth=1)
    ax.add_patch(table_box)
    ax.text(8.65, 1.7, "Recent Earthquakes Table (st.dataframe)", ha="center",
            fontsize=10, fontweight="bold", color=BLUE)
    # Table header
    headers = ["Time", "Latitude", "Longitude", "Depth", "Magnitude", "MMI"]
    for j, h in enumerate(headers):
        ax.text(4.5 + j * 1.5, 1.35, h, ha="center", fontsize=7, fontweight="bold",
                color=BLUE)
    # Sample rows
    rows_data = [
        ["14:20", "-43.52", "172.63", "8 km", "5.8", "VI"],
        ["13:45", "-43.71", "171.94", "15 km", "3.2", "III"],
    ]
    for r, row in enumerate(rows_data):
        for j, val in enumerate(row):
            ax.text(4.5 + j * 1.5, 1.0 - r * 0.3, val, ha="center", fontsize=7,
                    color="#555555")

    # Annotation arrows
    annotations = [
        (1.0, 4.0, 0.3, 4.0, "Sidebar controls\nfilter + refresh", "left"),
        (6.55, 7.6, 6.55, 7.55, "", "center"),  # skip
    ]

    ax.set_title("Live Dashboard Wireframe: Canterbury Earthquake Monitor",
                 fontsize=16, fontweight="bold", color=BLUE, y=1.02)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L23_live_dashboard.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L23 figures...")
fig_polling_vs_push()
print("  L23_polling_vs_push.png")
fig_geonet_api()
print("  L23_geonet_api.png")
fig_auto_refresh()
print("  L23_auto_refresh.png")
fig_alert_system()
print("  L23_alert_system.png")
fig_live_dashboard()
print("  L23_live_dashboard.png")
print("All L23 figures generated.\n")


# ════════════════════════════════════════════════════════════════════════════
# PART 2: BUILD POWERPOINT
# ════════════════════════════════════════════════════════════════════════════

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height


# ── Helper functions ──────────────────────────────────────────────────────

def add_slide(layout_idx=6):
    """Add a blank slide."""
    return prs.slides.add_slide(prs.slide_layouts[layout_idx])


def add_bg(slide, color_hex):
    """Set solid background color."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(color_hex.lstrip("#"))


def add_textbox(slide, left, top, width, height, text, font_size=18,
                bold=False, color="#1a1a2e", alignment=PP_ALIGN.LEFT, font_name="Calibri"):
    """Add a text box."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
    p.font.name = font_name
    p.alignment = alignment
    return tf


def add_rich_textbox(slide, left, top, width, height):
    """Add empty textbox, return text_frame for manual paragraph building."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    return tf


def add_para(tf, text, font_size=18, bold=False, color="#1a1a2e", bullet=False,
             space_after=6, font_name="Calibri"):
    """Add paragraph to existing text_frame."""
    if tf.paragraphs[0].text == "" and len(tf.paragraphs) == 1:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
    p.font.name = font_name
    p.space_after = Pt(space_after)
    if bullet:
        p.level = 0
    return p


def add_code_textbox(slide, left, top, width, height, code_text, font_size=13):
    """Add a code block with monospace font and light grey background."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True

    fill = txBox.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(GREY.lstrip("#"))

    lines = code_text.strip().split("\n")
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(font_size)
        p.font.bold = False
        p.font.color.rgb = RGBColor.from_string(DARK.lstrip("#"))
        p.font.name = "Consolas"
        p.space_after = Pt(2)
    return tf


def add_image(slide, img_path, left, top, width=None, height=None):
    """Add image to slide."""
    kwargs = {}
    if width:
        kwargs["width"] = Inches(width)
    if height:
        kwargs["height"] = Inches(height)
    slide.shapes.add_picture(img_path, Inches(left), Inches(top), **kwargs)


def add_notes(slide, text):
    """Add speaker notes to a slide."""
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


def add_title_bar(slide, title_text, subtitle_text=None):
    """Add a dark blue title bar at the top of a content slide."""
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE.RECTANGLE
        Inches(0), Inches(0), SLIDE_W, Inches(1.1)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(BLUE.lstrip("#"))
    shape.line.fill.background()

    add_textbox(slide, 0.8, 0.15, 11.5, 0.7, title_text,
                font_size=28, bold=True, color=WHITE)
    if subtitle_text:
        add_textbox(slide, 0.8, 0.7, 11.5, 0.4, subtitle_text,
                    font_size=14, color="#aabbc8")


# ════════════════════════════════════════════════════════════════════════════
# SLIDES
# ════════════════════════════════════════════════════════════════════════════

# ── Slide 1: Title ──────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "MODULE 6 — SPATIAL DASHBOARDS & WEB APPLICATIONS",
            font_size=20, bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2,
            "Real-time GIS &\nSensor Data",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.4, 11.5, 1.0,
            "L23 — Live Data Feeds, Auto-refresh, Alerts & Monitoring Dashboards",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: Modules 1-5, L21-L22",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 23 on Real-time GIS and Sensor Data.\n"
    "This builds on L21-L22 where students learned Streamlit fundamentals,\n"
    "multi-page apps, caching, and API connections.\n"
    "Today we take the next step: dashboards that automatically update with\n"
    "live data, monitor sensor readings, and trigger alerts.\n"
    "Case study: Canterbury earthquake monitor using the GeoNet API.\n"
    "By the end of this lecture students will understand polling patterns,\n"
    "JSON-to-GeoDataFrame pipelines, and auto-refreshing Streamlit apps.")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Compare streaming data patterns (polling, push, webhooks) and select "
             "the appropriate pattern for a given use case",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Access live NZ spatial data feeds (GeoNet earthquakes, environmental sensors) "
             "and parse JSON API responses into GeoDataFrames",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Build auto-refreshing Streamlit dashboards using st.rerun and time.sleep "
             "for periodic data updates",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Implement threshold-based alert systems that notify users when sensor "
             "readings exceed defined limits",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5.  Create live-updating time-series charts and maps that display recent "
             "spatial events without requiring page reload",
         font_size=18, color="#555555")
add_notes(sl,
    "Five learning objectives spanning Bloom's levels:\n"
    "1. Compare (Analyse L4) — understand trade-offs between patterns.\n"
    "2. Access and parse (Apply L3) — hands-on API work.\n"
    "3. Build (Create L6) — construct the auto-refresh loop.\n"
    "4. Implement (Apply L3) — threshold alerting.\n"
    "5. Create (Create L6) — live charts and maps.\n"
    "These align with Module 6 outcomes around deploying spatial web apps.")


# ── Slide 3: Why Real-time GIS? ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Why Real-time GIS?",
              "From static maps to living dashboards")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Traditional GIS:", font_size=18, bold=True, color=DARK)
add_para(tf, "  Download data -> process -> produce map", font_size=16, color="#555555")
add_para(tf, "  Snapshot in time — stale the moment it is created", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Real-time GIS:", font_size=18, bold=True, color=TEAL)
add_para(tf, "  Connect to live data source -> update automatically", font_size=16, color="#555555")
add_para(tf, "  Always current — dashboard reflects reality NOW", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "NZ examples:", font_size=18, bold=True, color=DARK)
add_para(tf, "  GeoNet — live earthquake & volcanic monitoring", font_size=16, color="#555555")
add_para(tf, "  ECAN — river flow, air quality, rainfall gauges", font_size=16, color="#555555")
add_para(tf, "  LINZ — real-time GNSS positioning services", font_size=16, color="#555555")
add_para(tf, "  MetService — weather radar, forecast grids", font_size=16, color="#555555")
add_para(tf, "  Waka Kotahi — live traffic cameras & road status", font_size=16, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "When does real-time matter?", font_size=17, bold=True, color=RED)
add_para(tf2, "", font_size=6)
add_para(tf2, "Emergency management:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  Earthquake response, flood warnings, tsunami alerts", font_size=15, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "Environmental monitoring:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  Air quality exceedances, river flow thresholds", font_size=15, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "Infrastructure operations:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  Network status, sensor health, asset tracking", font_size=15, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "Public information:", font_size=16, bold=True, color="#555555")
add_para(tf2, "  'Did you feel that?' — community earthquake reports", font_size=15, color="#888888")
add_para(tf2, "", font_size=10)
add_para(tf2, "Key insight: real-time is not always necessary. If decisions are made weekly, "
              "daily data is sufficient. Match the refresh rate to the decision cycle.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Ground the motivation in NZ context.\n"
    "Ask students: 'How many of you have used the GeoNet website after feeling an earthquake?'\n"
    "That is real-time GIS in action — a web application that updates automatically\n"
    "with the latest seismic data.\n"
    "Important nuance: real-time adds complexity. Only use it when the decision context\n"
    "requires it. A land-use planning map does not need 60-second refresh.\n"
    "Today we learn the patterns so students can apply them when appropriate.")


# ── Slide 4: Streaming Data Patterns ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Streaming Data Patterns",
              "How does data get from sensor to dashboard?")
add_image(sl, os.path.join(FIG_DIR, "L23_polling_vs_push.png"), 0.3, 1.3, width=12.7)

tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "For Streamlit dashboards, we use Polling — the simplest pattern. "
             "The app periodically requests new data from the API.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Three patterns for getting data from source to client:\n"
    "1. POLLING: Client asks 'any new data?' every N seconds. Simple, works everywhere.\n"
    "   Downside: wasted requests when nothing changed, delay up to N seconds.\n"
    "2. PUSH (Server-Sent Events / WebSocket): Server sends data when it changes.\n"
    "   More efficient, lower latency. Requires persistent connection.\n"
    "   Not natively supported by basic Streamlit.\n"
    "3. WEBHOOK: External service calls YOUR endpoint when an event happens.\n"
    "   Best for event-driven scenarios (earthquake detected -> notify).\n"
    "   Requires a publicly accessible URL.\n\n"
    "For this course, we use polling because:\n"
    "- Streamlit's execution model reruns the entire script on each interaction.\n"
    "- st.rerun() provides a clean polling mechanism.\n"
    "- Most NZ APIs (GeoNet, ECAN) are designed for polling.")


# ── Slide 5: Polling Trade-offs ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Polling: Simple but Sufficient",
              "Trade-offs and best practices")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Advantages:", font_size=18, bold=True, color="#2d6a4f")
add_para(tf, "  Simple to implement (just requests.get in a loop)", font_size=16, color="#555555")
add_para(tf, "  Works with any REST API", font_size=16, color="#555555")
add_para(tf, "  No special server infrastructure needed", font_size=16, color="#555555")
add_para(tf, "  Resilient to network interruptions", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Disadvantages:", font_size=18, bold=True, color=RED)
add_para(tf, "  Wastes requests when data has not changed", font_size=16, color="#555555")
add_para(tf, "  Latency: up to N seconds to detect new data", font_size=16, color="#555555")
add_para(tf, "  Risk of hitting API rate limits", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Best practices:", font_size=18, bold=True, color=DARK)
add_para(tf, "  Respect rate limits (check API docs)", font_size=16, color="#555555")
add_para(tf, "  Use reasonable intervals (30-120 seconds)", font_size=16, color="#555555")
add_para(tf, "  Cache previous results to show during fetch", font_size=16, color="#555555")
add_para(tf, "  Handle errors gracefully (show stale data, not crash)", font_size=16, color="#555555")

code = (
    "# GeoNet rate limits:\n"
    "# - No official rate limit published\n"
    "# - Best practice: 1 request per 60 seconds\n"
    "# - Always include User-Agent header\n"
    "\n"
    "import requests\n"
    "import time\n"
    "\n"
    "HEADERS = {\n"
    "    'User-Agent': 'UC-AdvGIS-Student/1.0',\n"
    "    'Accept': 'application/json',\n"
    "}\n"
    "\n"
    "REFRESH_INTERVAL = 60  # seconds\n"
    "\n"
    "# Polite polling:\n"
    "# 1 request per minute = 1440/day\n"
    "# Well within reasonable limits"
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 5.0, code, font_size=12)

add_notes(sl,
    "Important professional practice: be a good API citizen.\n"
    "GeoNet is a public service funded by NZ taxpayers. Hammering their API with\n"
    "requests every second is not appropriate.\n"
    "Key rule: always include a User-Agent header identifying your application.\n"
    "This lets the API provider contact you if there is an issue.\n"
    "For student projects, 60-second intervals are more than sufficient.\n"
    "Most earthquake monitoring does not need sub-minute latency.")


# ── Slide 6: GeoNet API ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "The GeoNet Earthquake API",
              "api.geonet.org.nz — NZ's premier seismic data source")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 2.5)
add_para(tf, "GeoNet provides free, real-time earthquake data for New Zealand.",
         font_size=17, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Key endpoints:", font_size=17, bold=True, color=DARK)
add_para(tf, "  /quake?MMI=N — recent quakes felt at MMI level N+", font_size=15, color="#555555")
add_para(tf, "  /quake?MMI=-1 — all recent quakes (including unfelt)", font_size=15, color="#555555")
add_para(tf, "  /intensity?type=reported — felt reports from public", font_size=15, color="#555555")

code2 = (
    "import requests\n"
    "import pandas as pd\n"
    "import geopandas as gpd\n"
    "from shapely.geometry import Point\n"
    "\n"
    "# Fetch recent earthquakes (MMI 3+)\n"
    "url = 'https://api.geonet.org.nz/quake?MMI=3'\n"
    "headers = {'Accept': 'application/vnd.geo+json'}\n"
    "\n"
    "response = requests.get(url, headers=headers)\n"
    "data = response.json()\n"
    "\n"
    "# data is GeoJSON FeatureCollection\n"
    "print(f\"Features: {len(data['features'])}\")\n"
    "\n"
    "# Parse into GeoDataFrame\n"
    "features = data['features']\n"
    "records = []\n"
    "for f in features:\n"
    "    props = f['properties']\n"
    "    coords = f['geometry']['coordinates']\n"
    "    records.append({\n"
    "        'longitude': coords[0],\n"
    "        'latitude': coords[1],\n"
    "        'depth': coords[2],\n"
    "        'magnitude': props['magnitude'],\n"
    "        'mmi': props['mmi'],\n"
    "        'time': props['time'],\n"
    "        'quality': props['quality'],\n"
    "    })\n"
    "\n"
    "df = pd.DataFrame(records)\n"
    "gdf = gpd.GeoDataFrame(\n"
    "    df,\n"
    "    geometry=gpd.points_from_xy(df.longitude, df.latitude),\n"
    "    crs='EPSG:4326'\n"
    ")"
)
add_code_textbox(sl, 0.8, 4.0, 5.5, 3.2, code2, font_size=11)

add_image(sl, os.path.join(FIG_DIR, "L23_geonet_api.png"), 6.5, 1.3, width=6.5)

add_notes(sl,
    "Walk through the API call step by step.\n"
    "Key points:\n"
    "1. The Accept header requests GeoJSON format (vnd.geo+json).\n"
    "2. The response is a GeoJSON FeatureCollection — standard format.\n"
    "3. Each Feature has geometry (point with lon, lat, depth) and properties\n"
    "   (magnitude, MMI, time, quality).\n"
    "4. We parse this into a Pandas DataFrame first, then wrap in GeoDataFrame.\n"
    "5. The CRS is EPSG:4326 (WGS84) — standard for web APIs.\n\n"
    "In the lab, students will implement this with a fallback to synthetic data\n"
    "in case the API is unreachable (e.g., campus network issues).")


# ── Slide 7: JSON Response Structure ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Understanding the JSON Response",
              "GeoJSON FeatureCollection structure")

code3 = (
    '{\n'
    '  "type": "FeatureCollection",\n'
    '  "features": [\n'
    '    {\n'
    '      "type": "Feature",\n'
    '      "geometry": {\n'
    '        "type": "Point",\n'
    '        "coordinates": [172.63, -43.52, 8.2]\n'
    '      },\n'
    '      "properties": {\n'
    '        "publicID": "2024p123456",\n'
    '        "time": "2024-03-15T14:20:00.000Z",\n'
    '        "depth": 8.2,\n'
    '        "magnitude": 4.7,\n'
    '        "mmi": 5,\n'
    '        "quality": "reviewed"\n'
    '      }\n'
    '    },\n'
    '    { ... more features ... }\n'
    '  ]\n'
    '}'
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.5, code3, font_size=12)

tf = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf, "GeoJSON key fields:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "geometry.coordinates:", font_size=16, bold=True, color=TEAL)
add_para(tf, "  [longitude, latitude, depth]", font_size=15, color="#555555")
add_para(tf, "  Note: GeoJSON uses [lon, lat] not [lat, lon]!", font_size=15, bold=True, color=RED)
add_para(tf, "", font_size=8)
add_para(tf, "properties.magnitude:", font_size=16, bold=True, color=TEAL)
add_para(tf, "  Richter magnitude (continuous scale)", font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "properties.mmi:", font_size=16, bold=True, color=TEAL)
add_para(tf, "  Modified Mercalli Intensity (integer 1-12)", font_size=15, color="#555555")
add_para(tf, "  How strongly was the shaking felt?", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "properties.depth:", font_size=16, bold=True, color=TEAL)
add_para(tf, "  Hypocentral depth in km", font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "properties.time:", font_size=16, bold=True, color=TEAL)
add_para(tf, "  ISO 8601 UTC timestamp", font_size=15, color="#555555")
add_para(tf, "  Convert with: pd.to_datetime(time_str)", font_size=14, color="#888888")
add_para(tf, "", font_size=8)
add_para(tf, "Pro tip: use gpd.read_file() for simple GeoJSON:",
         font_size=15, bold=True, color=BLUE)
add_para(tf, "  gdf = gpd.read_file(url)  # works for GeoJSON URLs!",
         font_size=14, color="#555555", font_name="Consolas")

add_notes(sl,
    "Take time with the JSON structure — many students have not worked with\n"
    "nested JSON before.\n"
    "Key gotchas:\n"
    "1. GeoJSON coordinates are [lon, lat], not [lat, lon]. This is a common error.\n"
    "2. Depth is in the coordinates array as a third element.\n"
    "3. Time is in UTC — need to convert to NZST for display.\n"
    "4. MMI is the human-felt intensity, magnitude is the instrumental measurement.\n\n"
    "The gpd.read_file() shortcut works for simple GeoJSON endpoints but may not\n"
    "handle all the custom headers we need. Explicit parsing gives more control.")


# ── Slide 8: Auto-Refresh Pattern ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Auto-Refreshing Streamlit Apps",
              "The st.rerun + time.sleep pattern")

add_image(sl, os.path.join(FIG_DIR, "L23_auto_refresh.png"), 0.3, 1.2, width=6.0)

code4 = (
    "import streamlit as st\n"
    "import time\n"
    "\n"
    "# Sidebar: refresh interval\n"
    "refresh = st.sidebar.slider(\n"
    "    'Refresh interval (seconds)',\n"
    "    min_value=30, max_value=300,\n"
    "    value=60, step=30\n"
    ")\n"
    "\n"
    "# Main content container\n"
    "placeholder = st.empty()\n"
    "\n"
    "# Fetch data\n"
    "data = fetch_earthquake_data()\n"
    "\n"
    "# Display in the container\n"
    "with placeholder.container():\n"
    "    st.header('Live Earthquakes')\n"
    "    st.map(data)\n"
    "    st.dataframe(data)\n"
    "    st.caption(f'Last updated: {time.strftime(\"%H:%M:%S\")}')\n"
    "\n"
    "# Wait and refresh\n"
    "time.sleep(refresh)\n"
    "st.rerun()"
)
add_code_textbox(sl, 6.5, 1.3, 6.3, 5.5, code4, font_size=12)

add_notes(sl,
    "This is the core pattern for auto-refreshing Streamlit apps.\n"
    "How it works:\n"
    "1. The script runs top-to-bottom as usual.\n"
    "2. At the bottom, time.sleep(N) pauses execution for N seconds.\n"
    "3. st.rerun() then triggers a full re-execution of the script.\n"
    "4. This creates an infinite loop: fetch -> display -> sleep -> fetch...\n\n"
    "The st.empty() placeholder is important: it prevents the display from\n"
    "accumulating duplicate content on each rerun. The container() context manager\n"
    "replaces the previous content each time.\n\n"
    "Warning: during time.sleep(), the app appears frozen. Users cannot interact\n"
    "with widgets. For production apps, consider st.fragment (Streamlit 1.33+)\n"
    "which allows partial reruns.")


# ── Slide 9: st.empty and Dynamic Updates ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Dynamic Updates with st.empty()",
              "Replacing content without page reload")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "st.empty() creates a single-element container", font_size=17, color=DARK)
add_para(tf, "that can be updated in-place.", font_size=17, color=DARK)
add_para(tf, "", font_size=10)
add_para(tf, "Why it matters:", font_size=17, bold=True, color=DARK)
add_para(tf, "  Without st.empty: each rerun appends new content", font_size=15, color="#555555")
add_para(tf, "  With st.empty: content is replaced cleanly", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Pattern 1: Single metric update", font_size=17, bold=True, color=TEAL)
add_para(tf, "  metric_slot = st.empty()", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "  metric_slot.metric('Count', len(data))", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "", font_size=8)
add_para(tf, "Pattern 2: Full container replacement", font_size=17, bold=True, color=TEAL)
add_para(tf, "  container = st.empty()", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "  with container.container():", font_size=14, color="#555555", font_name="Consolas")
add_para(tf, "      st.map(data)  # all widgets inside", font_size=14, color="#555555", font_name="Consolas")

code5 = (
    "# Real example: updating metrics\n"
    "col1, col2, col3 = st.columns(3)\n"
    "\n"
    "with col1:\n"
    "    count_slot = st.empty()\n"
    "with col2:\n"
    "    max_slot = st.empty()\n"
    "with col3:\n"
    "    avg_slot = st.empty()\n"
    "\n"
    "# On each refresh:\n"
    "data = fetch_data()\n"
    "count_slot.metric(\n"
    "    'Total Events', len(data),\n"
    "    delta=len(data) - previous_count\n"
    ")\n"
    "max_slot.metric(\n"
    "    'Max Magnitude',\n"
    "    f\"{data.magnitude.max():.1f}\"\n"
    ")\n"
    "avg_slot.metric(\n"
    "    'Avg Depth',\n"
    "    f\"{data.depth.mean():.1f} km\"\n"
    ")"
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 5.0, code5, font_size=12)

add_notes(sl,
    "st.empty() is a crucial Streamlit concept for dynamic dashboards.\n"
    "Two usage patterns:\n"
    "1. Single-element: create an empty slot, then write to it.\n"
    "   When you write again, it replaces the previous content.\n"
    "2. Container: use with container.container() to group multiple widgets.\n"
    "   All widgets inside the context manager are replaced as a group.\n\n"
    "The st.metric widget is particularly nice for dashboards because it shows\n"
    "the current value AND the delta (change from previous value).\n"
    "This gives users immediate visual feedback on trends.")


# ── Slide 10: Time-Series Display ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Live Time-Series Charts",
              "Plotly for interactive, auto-updating visualisations")

code6 = (
    "import plotly.express as px\n"
    "import plotly.graph_objects as go\n"
    "\n"
    "# Convert time and aggregate\n"
    "gdf['time_nz'] = pd.to_datetime(\n"
    "    gdf['time']\n"
    ").dt.tz_convert('Pacific/Auckland')\n"
    "\n"
    "gdf['hour'] = gdf['time_nz'].dt.floor('h')\n"
    "\n"
    "# Earthquake frequency per hour\n"
    "hourly = gdf.groupby('hour').agg(\n"
    "    count=('magnitude', 'size'),\n"
    "    max_mag=('magnitude', 'max'),\n"
    "    avg_depth=('depth', 'mean')\n"
    ").reset_index()\n"
    "\n"
    "# Plotly line chart\n"
    "fig = px.line(\n"
    "    hourly, x='hour', y='count',\n"
    "    title='Earthquake Frequency (last 24h)',\n"
    "    labels={'count': 'Events', 'hour': 'Time (NZST)'},\n"
    "    markers=True\n"
    ")\n"
    "fig.update_layout(height=400)\n"
    "st.plotly_chart(fig, use_container_width=True)"
)
add_code_textbox(sl, 0.8, 1.4, 5.5, 5.5, code6, font_size=12)

tf = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf, "Why Plotly for live dashboards?", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "  Interactive: zoom, pan, hover tooltips built-in", font_size=16, color="#555555")
add_para(tf, "  Native Streamlit integration: st.plotly_chart()", font_size=16, color="#555555")
add_para(tf, "  Responsive: adapts to container width", font_size=16, color="#555555")
add_para(tf, "  Rich chart types: line, bar, scatter, 3D, maps", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Time-series tips:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "  Always convert to local timezone (NZST/NZDT)", font_size=16, color="#555555")
add_para(tf, "  Aggregate appropriately (hourly for 24h window)", font_size=16, color="#555555")
add_para(tf, "  Add rolling averages for noisy sensor data", font_size=16, color="#555555")
add_para(tf, "  Use update_layout for consistent styling", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Multiple chart approach:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Chart 1: Event frequency over time", font_size=15, color="#555555")
add_para(tf, "  Chart 2: Magnitude distribution (histogram)", font_size=15, color="#555555")
add_para(tf, "  Chart 3: Depth vs magnitude scatter plot", font_size=15, color="#555555")

add_notes(sl,
    "Time series visualisation is central to real-time dashboards.\n"
    "Key points:\n"
    "1. Always convert UTC to NZST for display — users care about local time.\n"
    "2. Choose aggregation interval based on data volume:\n"
    "   - GeoNet: ~100 quakes/day -> hourly aggregation works well.\n"
    "   - High-frequency sensors: might need 5-minute bins.\n"
    "3. Plotly is preferred over matplotlib for dashboards because it is interactive\n"
    "   and renders natively in the browser (no image conversion).\n"
    "4. use_container_width=True is essential for responsive layout.\n"
    "5. Consider adding threshold lines to the chart (e.g., M5.0 alert level).")


# ── Slide 11: Alert Systems ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Threshold-Based Alert Systems",
              "Notify users when values exceed defined limits")

add_image(sl, os.path.join(FIG_DIR, "L23_alert_system.png"), 0.3, 1.2, width=7.0)

code7 = (
    "# Alert system with severity levels\n"
    "def check_alerts(gdf):\n"
    "    max_mag = gdf['magnitude'].max()\n"
    "    recent = gdf[gdf['time_nz'] >\n"
    "        pd.Timestamp.now('Pacific/Auckland')\n"
    "        - pd.Timedelta(hours=1)]\n"
    "    \n"
    "    if max_mag >= 6.0:\n"
    "        st.error(\n"
    "            f'MAJOR EVENT: M{max_mag:.1f} '\n"
    "            f'earthquake detected!',\n"
    "            icon='\\U0001F6A8')\n"
    "    elif max_mag >= 5.0:\n"
    "        st.warning(\n"
    "            f'STRONG: M{max_mag:.1f} '\n"
    "            f'earthquake in last 24h',\n"
    "            icon='\\u26A0\\uFE0F')\n"
    "    elif max_mag >= 4.0:\n"
    "        st.info(\n"
    "            f'MODERATE: M{max_mag:.1f} '\n"
    "            f'earthquake detected',\n"
    "            icon='\\u2139\\uFE0F')\n"
    "    else:\n"
    "        st.success(\n"
    "            'All clear: no significant '\n"
    "            'events in last 24h',\n"
    "            icon='\\u2705')"
)
add_code_textbox(sl, 7.5, 1.3, 5.3, 5.8, code7, font_size=11)

add_notes(sl,
    "Alert systems are what make dashboards actionable, not just informational.\n"
    "Streamlit provides four visual alert levels:\n"
    "- st.error() — red banner, for critical alerts.\n"
    "- st.warning() — yellow banner, for caution.\n"
    "- st.info() — blue banner, for informational notices.\n"
    "- st.success() — green banner, for all-clear status.\n\n"
    "Design principles for alerts:\n"
    "1. Define thresholds based on domain knowledge (M5.0 is felt widely).\n"
    "2. Include context: what happened, when, where.\n"
    "3. Avoid alert fatigue: do not alert on every minor event.\n"
    "4. Consider the icon parameter for quick visual scanning.")


# ── Slide 12: Map Auto-Update ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Auto-Updating Maps",
              "New data points appear without page reload")

code8 = (
    "import folium\n"
    "from streamlit_folium import st_folium\n"
    "\n"
    "def create_earthquake_map(gdf):\n"
    "    \"\"\"Create folium map with earthquake markers.\"\"\"\n"
    "    m = folium.Map(\n"
    "        location=[-43.5, 172.5],\n"
    "        zoom_start=7,\n"
    "        tiles='CartoDB dark_matter'\n"
    "    )\n"
    "    \n"
    "    for _, row in gdf.iterrows():\n"
    "        # Size proportional to magnitude\n"
    "        radius = row['magnitude'] ** 2\n"
    "        \n"
    "        # Colour by depth\n"
    "        color = (\n"
    "            'red' if row['depth'] < 10\n"
    "            else 'orange' if row['depth'] < 30\n"
    "            else 'blue'\n"
    "        )\n"
    "        \n"
    "        folium.CircleMarker(\n"
    "            location=[row['latitude'],\n"
    "                      row['longitude']],\n"
    "            radius=radius,\n"
    "            color=color,\n"
    "            fill=True,\n"
    "            popup=f\"M{row['magnitude']:.1f} \"\n"
    "                  f\"Depth:{row['depth']:.0f}km\"\n"
    "        ).add_to(m)\n"
    "    \n"
    "    return m\n"
    "\n"
    "# In the refresh loop:\n"
    "map_slot = st.empty()\n"
    "with map_slot:\n"
    "    st_folium(create_earthquake_map(gdf),\n"
    "              width=700, height=500)"
)
add_code_textbox(sl, 0.8, 1.4, 5.8, 5.8, code8, font_size=11)

tf = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf, "Map design for real-time data:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Visual encoding:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Size = magnitude (larger = stronger)", font_size=15, color="#555555")
add_para(tf, "  Colour = depth (red=shallow, blue=deep)", font_size=15, color="#555555")
add_para(tf, "  Opacity = recency (recent = opaque)", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Dark basemap:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  CartoDB dark_matter works well for event data", font_size=15, color="#555555")
add_para(tf, "  Coloured markers pop against dark background", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Popup content:", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Essential: magnitude, depth, time", font_size=15, color="#555555")
add_para(tf, "  Nice to have: MMI, locality name, quality", font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Alternative: st.map()", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Simpler but less customisable", font_size=15, color="#555555")
add_para(tf, "  st.map(gdf) with latitude/longitude columns", font_size=15, color="#555555")

add_notes(sl,
    "Map auto-update works through the same st.empty() pattern.\n"
    "Each time the script reruns, a new map is created with the latest data\n"
    "and replaces the previous map in the placeholder slot.\n\n"
    "Folium vs st.map trade-offs:\n"
    "- st.map: one line of code, uses Deck.gl, very fast. But: limited customisation.\n"
    "- Folium: full map design control, popups, custom markers. But: heavier rendering.\n"
    "- For dashboards with 50-100 points, Folium works well.\n"
    "- For 1000+ points, consider pydeck via st.pydeck_chart for better performance.\n\n"
    "The streamlit-folium package (pip install streamlit-folium) provides the\n"
    "st_folium() function for embedding Folium maps in Streamlit.")


# ── Slide 13: Putting It Together ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Complete Dashboard Architecture",
              "Bringing all the pieces together")

add_image(sl, os.path.join(FIG_DIR, "L23_live_dashboard.png"), 0.3, 1.2, width=12.7)

add_notes(sl,
    "This wireframe shows the complete dashboard layout.\n"
    "Walk through each component:\n"
    "1. SIDEBAR: Controls for refresh interval, magnitude filter, time range.\n"
    "   These use st.slider, st.selectbox in st.sidebar.\n"
    "2. MAP: Interactive Folium map showing earthquake locations.\n"
    "   Marker size = magnitude, colour = depth.\n"
    "3. METRICS: st.metric widgets showing summary statistics.\n"
    "   Delta shows change since last refresh.\n"
    "4. TIME SERIES: Plotly chart showing event frequency over time.\n"
    "5. ALERT: st.error/warning/info/success based on threshold checks.\n"
    "6. DATA TABLE: st.dataframe with the raw earthquake data.\n\n"
    "Students will build this in the lab notebook.")


# ── Slide 14: ECAN Environmental Data ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Beyond Earthquakes: Environmental Sensor Data",
              "Air quality, river flow, rainfall gauges")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "ECAN environmental monitoring:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Air quality (PM2.5, PM10):", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Monitoring stations across Canterbury", font_size=15, color="#555555")
add_para(tf, "  Alert: PM2.5 > 25 ug/m3 (WHO guideline)", font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "River flow (cumecs):", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Gauges on Waimakariri, Rakaia, Selwyn etc.", font_size=15, color="#555555")
add_para(tf, "  Alert: flow exceeds flood warning level", font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Rainfall (mm/h):", font_size=17, bold=True, color=TEAL)
add_para(tf, "  Rain gauges across the region", font_size=15, color="#555555")
add_para(tf, "  Alert: intense rainfall > 20 mm/h", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Note: For the lab we use synthetic sensor data that mimics the structure "
             "of real ECAN feeds. This ensures the lab works regardless of API availability.",
         font_size=15, bold=True, color=BLUE)

code9 = (
    "# Synthetic environmental sensors\n"
    "import numpy as np\n"
    "import pandas as pd\n"
    "\n"
    "def generate_sensor_data(n_stations=5):\n"
    "    \"\"\"Generate synthetic sensor readings.\"\"\"\n"
    "    np.random.seed(int(time.time()) % 1000)\n"
    "    stations = {\n"
    "        'St Albans':   (-43.51, 172.62),\n"
    "        'Riccarton':   (-43.53, 172.59),\n"
    "        'Hornby':      (-43.55, 172.51),\n"
    "        'Rangiora':    (-43.30, 172.60),\n"
    "        'Kaiapoi':     (-43.38, 172.66),\n"
    "    }\n"
    "    records = []\n"
    "    for name, (lat, lon) in stations.items():\n"
    "        records.append({\n"
    "            'station': name,\n"
    "            'lat': lat, 'lon': lon,\n"
    "            'pm25': max(0, np.random.normal(15, 8)),\n"
    "            'pm10': max(0, np.random.normal(22, 12)),\n"
    "            'temp': np.random.normal(12, 4),\n"
    "            'humidity': np.clip(\n"
    "                np.random.normal(65, 15), 20, 100),\n"
    "        })\n"
    "    return pd.DataFrame(records)"
)
add_code_textbox(sl, 6.8, 1.4, 5.8, 5.5, code9, font_size=11)

add_notes(sl,
    "Extend the concept beyond earthquakes to environmental monitoring.\n"
    "ECAN operates real monitoring networks, but their APIs may require registration\n"
    "or have access restrictions.\n"
    "For the lab, we generate synthetic data that mimics the structure:\n"
    "- Fixed station locations (lat/lon)\n"
    "- Time-varying readings (PM2.5, PM10, temperature, humidity)\n"
    "- Randomised with a seed based on current time, so values change each refresh.\n"
    "This teaches the same patterns without API dependency.")


# ── Slide 15: Multi-Source Dashboard ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Combining Multiple Data Sources",
              "A dashboard that monitors earthquakes AND environmental conditions")

code10 = (
    "# Multi-source dashboard structure\n"
    "\n"
    "# Page config\n"
    "st.set_page_config(\n"
    "    page_title='Canterbury Monitor',\n"
    "    layout='wide'\n"
    ")\n"
    "\n"
    "# Tabs for different data sources\n"
    "tab1, tab2, tab3 = st.tabs([\n"
    "    'Earthquakes',\n"
    "    'Air Quality',\n"
    "    'River Flow'\n"
    "])\n"
    "\n"
    "with tab1:\n"
    "    eq_data = fetch_earthquake_data()\n"
    "    display_earthquake_map(eq_data)\n"
    "    check_earthquake_alerts(eq_data)\n"
    "\n"
    "with tab2:\n"
    "    aq_data = fetch_air_quality()\n"
    "    display_air_quality_map(aq_data)\n"
    "    check_air_quality_alerts(aq_data)\n"
    "\n"
    "with tab3:\n"
    "    rf_data = fetch_river_flow()\n"
    "    display_river_flow_chart(rf_data)\n"
    "    check_flood_alerts(rf_data)\n"
    "\n"
    "# Unified alert summary at bottom\n"
    "st.divider()\n"
    "st.subheader('Alert Summary')\n"
    "all_alerts = (earthquake_alerts\n"
    "    + air_alerts + flood_alerts)\n"
    "for alert in all_alerts:\n"
    "    alert.display()\n"
    "\n"
    "# Auto-refresh\n"
    "time.sleep(refresh_interval)\n"
    "st.rerun()"
)
add_code_textbox(sl, 0.8, 1.4, 5.8, 5.8, code10, font_size=12)

tf = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf, "Architecture principles:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Separation of concerns", font_size=17, bold=True, color=TEAL)
add_para(tf, "   Each data source has its own fetch, display, and alert functions",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "2. Tabs for organisation", font_size=17, bold=True, color=TEAL)
add_para(tf, "   st.tabs() keeps the interface clean when combining multiple data types",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "3. Unified alert summary", font_size=17, bold=True, color=TEAL)
add_para(tf, "   Collect alerts from all sources in one place for quick scanning",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "4. Single refresh loop", font_size=17, bold=True, color=TEAL)
add_para(tf, "   One time.sleep + st.rerun at the end refreshes all tabs",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "5. Error isolation", font_size=17, bold=True, color=TEAL)
add_para(tf, "   If one API fails, other tabs still work. Use try/except per source.",
         font_size=15, color="#555555")

add_notes(sl,
    "This slide shows how to combine multiple data sources into one dashboard.\n"
    "Key architectural decisions:\n"
    "1. Use st.tabs for clean separation — each data source gets its own tab.\n"
    "2. Keep the fetch/display/alert logic in separate functions.\n"
    "3. Have a unified alert summary at the bottom so users can see all alerts\n"
    "   at a glance without switching between tabs.\n"
    "4. One refresh loop serves all tabs — no need for separate timers.\n"
    "5. Error handling: wrap each API call in try/except so that one failed\n"
    "   API does not crash the entire dashboard.\n\n"
    "This is the structure for the lab exercise: students will build a dashboard\n"
    "that combines earthquake data with environmental sensor readings.")


# ── Slide 16: Error Handling & Resilience ────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Error Handling & Resilience",
              "What happens when the API is down?")

code11 = (
    "# Robust API fetch with fallback\n"
    "@st.cache_data(ttl=60)\n"
    "def fetch_earthquakes_safe():\n"
    "    \"\"\"Fetch with caching + error handling.\"\"\"\n"
    "    try:\n"
    "        resp = requests.get(\n"
    "            'https://api.geonet.org.nz/quake?MMI=3',\n"
    "            headers=HEADERS,\n"
    "            timeout=10  # 10-second timeout\n"
    "        )\n"
    "        resp.raise_for_status()\n"
    "        data = resp.json()\n"
    "        gdf = parse_geojson(data)\n"
    "        return gdf, 'live'\n"
    "    \n"
    "    except requests.exceptions.Timeout:\n"
    "        st.warning('API timeout — showing cached data')\n"
    "        return load_cached_fallback(), 'cached'\n"
    "    \n"
    "    except requests.exceptions.ConnectionError:\n"
    "        st.warning('No network — showing cached data')\n"
    "        return load_cached_fallback(), 'cached'\n"
    "    \n"
    "    except requests.exceptions.HTTPError as e:\n"
    "        st.error(f'API error: {e}')\n"
    "        return load_cached_fallback(), 'error'\n"
    "\n"
    "# Show data source indicator\n"
    "gdf, status = fetch_earthquakes_safe()\n"
    "if status != 'live':\n"
    "    st.caption(f'Data status: {status}')"
)
add_code_textbox(sl, 0.8, 1.4, 6.0, 5.8, code11, font_size=12)

tf = add_rich_textbox(sl, 7.2, 1.4, 5.5, 5.5)
add_para(tf, "Resilience principles:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Always set a timeout", font_size=17, color="#555555")
add_para(tf, "   timeout=10 prevents hanging forever", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "2. Cache with TTL", font_size=17, color="#555555")
add_para(tf, "   @st.cache_data(ttl=60) caches for 60s", font_size=14, color="#888888")
add_para(tf, "   Failed request? Cached data still available", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "3. Graceful degradation", font_size=17, color="#555555")
add_para(tf, "   Show stale data, not an empty page", font_size=14, color="#888888")
add_para(tf, "   Tell users the data status", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "4. Specific exception handling", font_size=17, color="#555555")
add_para(tf, "   Timeout vs connection vs HTTP error", font_size=14, color="#888888")
add_para(tf, "   Different messages for different failures", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "5. Status indicator", font_size=17, color="#555555")
add_para(tf, "   Show 'live', 'cached', or 'error' status", font_size=14, color="#888888")
add_para(tf, "   Users must know if data is current", font_size=14, color="#888888")

add_notes(sl,
    "Error handling is essential for real-time dashboards.\n"
    "APIs go down, networks fail, responses are malformed.\n"
    "Key principle: never show users a crash. Always show SOMETHING:\n"
    "- If API works: show live data.\n"
    "- If API fails but cache exists: show cached data with a warning.\n"
    "- If nothing works: show synthetic/sample data with a clear label.\n\n"
    "The @st.cache_data(ttl=60) decorator is powerful here:\n"
    "- Successful API calls are cached for 60 seconds.\n"
    "- If the next call fails, Streamlit can serve the cached version.\n"
    "- This also reduces API load (only 1 actual call per 60 seconds).\n\n"
    "Professional dashboards always indicate data freshness. Users need to know\n"
    "whether they are looking at live data or stale cached data.")


# ── Slide 17: Rate Limiting Considerations ───────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Rate Limiting & API Etiquette",
              "Being a responsible API consumer")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "What is rate limiting?", font_size=18, bold=True, color=DARK)
add_para(tf, "APIs restrict the number of requests per time period", font_size=16, color="#555555")
add_para(tf, "to prevent overload.", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Common limits:", font_size=17, bold=True, color=DARK)
add_para(tf, "  GeoNet: No published limit, be polite (1 req/min)", font_size=15, color="#555555")
add_para(tf, "  OpenWeatherMap: 60 calls/min (free tier)", font_size=15, color="#555555")
add_para(tf, "  Google Maps: 50 req/sec (with API key)", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "What happens when you exceed?", font_size=17, bold=True, color=RED)
add_para(tf, "  HTTP 429: Too Many Requests", font_size=15, color="#555555")
add_para(tf, "  Your IP may be temporarily blocked", font_size=15, color="#555555")
add_para(tf, "  In extreme cases: permanent ban", font_size=15, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Classroom context: 30 students refreshing every 30s", font_size=16, bold=True, color=RED)
add_para(tf, "= 60 requests per minute from UC campus!", font_size=16, bold=True, color=RED)
add_para(tf, "Use synthetic fallback data in tutorials.", font_size=16, bold=True, color=BLUE)

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Best practices:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "1. Read the API documentation first", font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "2. Use caching to reduce actual API calls", font_size=16, color="#555555")
add_para(tf2, "   @st.cache_data(ttl=120)", font_size=14, color="#888888", font_name="Consolas")
add_para(tf2, "", font_size=4)
add_para(tf2, "3. Implement exponential backoff", font_size=16, color="#555555")
add_para(tf2, "   If request fails, wait 2s, 4s, 8s, ...", font_size=14, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "4. Include User-Agent header", font_size=16, color="#555555")
add_para(tf2, "   Identifies your app to the API provider", font_size=14, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "5. Store fallback/sample data locally", font_size=16, color="#555555")
add_para(tf2, "   Use for development and testing", font_size=14, color="#888888")
add_para(tf2, "", font_size=4)
add_para(tf2, "6. Log your request count", font_size=16, color="#555555")
add_para(tf2, "   Track how many calls your app makes", font_size=14, color="#888888")

add_notes(sl,
    "This is a professional practice slide — important for students deploying apps.\n"
    "Key scenario: 30 students in a tutorial, all running the same code that\n"
    "hits GeoNet every 30 seconds. That is 60 requests/minute from one IP range.\n"
    "Solution: use synthetic fallback data during tutorials, live data only for\n"
    "individual development and the final submission.\n\n"
    "Caching is the single most important technique:\n"
    "- @st.cache_data(ttl=120) means the actual API call happens once per 2 minutes.\n"
    "- Intervening reruns serve cached data.\n"
    "- This reduces load by 50-75% compared to uncached polling.\n\n"
    "Also: teach students to check HTTP response headers for rate limit info:\n"
    "X-RateLimit-Limit, X-RateLimit-Remaining, Retry-After.")


# ── Slide 18: Case Study Overview ────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Canterbury Live Earthquake Monitor",
              "What you will build in today's lab")

tf = add_rich_textbox(sl, 0.8, 1.4, 11.5, 5.5)
add_para(tf, "A Streamlit dashboard that:", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Connects to the GeoNet earthquake API (with synthetic fallback if unreachable)",
         font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Displays recent earthquakes on an interactive Folium map with magnitude-scaled markers",
         font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Shows a Plotly time-series chart of earthquake frequency over the last 24 hours",
         font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Implements threshold-based alerts (M5.0+ = error, M4.0+ = warning)",
         font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5.  Auto-refreshes every 60 seconds using st.rerun",
         font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "6.  Includes synthetic environmental sensor data (air quality, river flow) with threshold alerts",
         font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "7.  Uses sidebar controls for magnitude filter, time range, and refresh interval",
         font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "8.  Handles errors gracefully: shows cached/synthetic data if API is unavailable",
         font_size=17, color="#555555")

add_notes(sl,
    "Preview the lab so students know exactly what they will build.\n"
    "This is a substantial app but students have all the building blocks from L21-22.\n"
    "New elements today: polling loop, JSON parsing, alert thresholds.\n"
    "Emphasise the synthetic fallback — the lab will work even without internet access.\n"
    "This is a best practice for any teaching context: never depend on external APIs\n"
    "being available during a tutorial session.")


# ── Slide 19: Limitations of Polling ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Beyond Polling: When You Need More",
              "WebSockets, Server-Sent Events, and production architectures")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "When polling is not enough:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Sub-second latency required", font_size=16, color="#555555")
add_para(tf, "  Emergency alerts, stock trading, vehicle tracking", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "High-frequency sensor streams", font_size=16, color="#555555")
add_para(tf, "  Seismometers (100+ samples/sec), IoT networks", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Many concurrent users", font_size=16, color="#555555")
add_para(tf, "  Public-facing dashboards with 1000+ viewers", font_size=14, color="#888888")
add_para(tf, "", font_size=10)
add_para(tf, "Alternative technologies:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "WebSocket", font_size=16, bold=True, color=TEAL)
add_para(tf, "  Bidirectional, persistent connection", font_size=14, color="#555555")
add_para(tf, "  Libraries: websockets, socket.io", font_size=14, color="#888888")
add_para(tf, "", font_size=4)
add_para(tf, "Server-Sent Events (SSE)", font_size=16, bold=True, color=TEAL)
add_para(tf, "  Server-to-client only, simpler than WebSocket", font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Message queues (Kafka, MQTT)", font_size=16, bold=True, color=TEAL)
add_para(tf, "  Enterprise-grade event streaming", font_size=14, color="#555555")

tf2 = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf2, "Streamlit evolution:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "st.fragment (v1.33+)", font_size=17, bold=True, color=TEAL)
add_para(tf2, "  Partial reruns — only refresh specific components", font_size=15, color="#555555")
add_para(tf2, "  Users can interact during data fetch", font_size=15, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "st.connection (v1.28+)", font_size=17, bold=True, color=TEAL)
add_para(tf2, "  Built-in connection management for databases, APIs", font_size=15, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Custom components", font_size=17, bold=True, color=TEAL)
add_para(tf2, "  Build React-based components with WebSocket support", font_size=15, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "For this course:", font_size=18, bold=True, color=BLUE)
add_para(tf2, "Polling with st.rerun is appropriate for all our use cases.",
         font_size=16, color=BLUE)
add_para(tf2, "The concepts transfer: once you understand polling, upgrading to",
         font_size=15, color="#555555")
add_para(tf2, "WebSockets is a change in transport, not in logic.",
         font_size=15, color="#555555")

add_notes(sl,
    "Important to set expectations: polling is not the only pattern, but it is\n"
    "the right starting point.\n"
    "Students should understand when they would need to go beyond polling:\n"
    "1. Sub-second latency: polling at 60s intervals means up to 60s delay.\n"
    "   For tsunami alerts, that is too slow.\n"
    "2. High frequency: polling for 100 samples/sec is impractical.\n"
    "3. Scale: 1000 clients polling simultaneously strains the API.\n\n"
    "But for environmental monitoring dashboards (refresh every 1-5 minutes),\n"
    "polling is entirely appropriate and far simpler to implement.\n"
    "The key transferable concept is: fetch -> process -> display -> wait -> repeat.\n"
    "Whether you fetch via polling or receive via WebSocket, the processing and\n"
    "display logic is the same.")


# ── Slide 20: Summary ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.5, 11.5, 0.8, "Summary: Key Takeaways", font_size=32,
            bold=True, color=WHITE)

tf = add_rich_textbox(sl, 0.8, 1.6, 11.5, 3.5)
add_para(tf, "1. Polling is the simplest real-time pattern: request data every N seconds "
             "using time.sleep + st.rerun — suitable for most monitoring use cases",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "2. NZ data sources like GeoNet provide free, real-time spatial data as GeoJSON — "
             "parse with requests + geopandas for instant GeoDataFrames",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "3. st.empty() enables clean in-place updates without content duplication — "
             "essential for live dashboards",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "4. Threshold-based alerts (st.error, st.warning) transform passive dashboards "
             "into active monitoring tools that guide decision-making",
         font_size=18, color=WHITE)
add_para(tf, "", font_size=6)
add_para(tf, "5. Production dashboards require resilience: caching, timeouts, fallback data, "
             "rate limit awareness, and clear data-freshness indicators",
         font_size=18, color=WHITE)

tf2 = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf2, "Next: L24 — Project Showcase & Peer Review", font_size=22, bold=True, color=TEAL)
add_para(tf2, "Prepare your dashboard for a 5-minute live demo. Bring your working app!",
         font_size=16, color="#aabbc8")

add_notes(sl,
    "Recap the five key takeaways.\n"
    "1. Polling — the core technique. Simple, reliable, sufficient.\n"
    "2. NZ data — GeoNet is a world-class free data source.\n"
    "3. st.empty — the Streamlit pattern for dynamic updates.\n"
    "4. Alerts — what makes a dashboard actionable.\n"
    "5. Resilience — what makes a dashboard professional.\n\n"
    "Preview L24: the final lecture is a showcase session.\n"
    "Students will demo their Assignment 6 dashboards to the class.\n"
    "They should have a working app deployed to Streamlit Cloud or accessible\n"
    "via a local server.\n"
    "Emphasise: the demo is assessed. Come prepared with a clear problem statement\n"
    "and a working app that does not crash during the presentation.")


# ════════════════════════════════════════════════════════════════════════════
# SAVE
# ════════════════════════════════════════════════════════════════════════════

out_path = os.path.join(SCRIPT_DIR, "L23_Realtime_GIS.pptx")
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
