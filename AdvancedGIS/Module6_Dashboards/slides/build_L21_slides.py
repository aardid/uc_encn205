"""
Build Lecture 21: Spatial Dashboards with Streamlit
Advanced GIS Module — Spatial Dashboards & Web Applications (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L21_*.png
  - PowerPoint: slides/L21_Streamlit_Dashboards.pptx (~20 slides)

Prerequisites: Students have completed M1-M5.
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

def fig_dashboard_ecosystem():
    """Comparison diagram of dashboard frameworks: Streamlit vs Dash vs Panel vs Voila."""
    fig, ax = plt.subplots(figsize=(14, 7))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 7)
    ax.axis("off")

    # Title
    ax.text(7, 6.6, "Python Dashboard Frameworks for Spatial Data",
            ha="center", va="center", fontsize=18, fontweight="bold", color=BLUE)

    # Framework boxes
    frameworks = [
        (1.8, 4.0, "Streamlit", TEAL,
         ["Pure Python", "Reactive re-run", "Built-in widgets",
          "streamlit-folium", "Free cloud hosting", "Fastest prototyping"]),
        (5.3, 4.0, "Dash (Plotly)", "#e85d04",
         ["Flask-based", "Callback pattern", "Rich Plotly charts",
          "dash-leaflet", "Enterprise features", "More boilerplate"]),
        (8.8, 4.0, "Panel (HoloViz)", "#6f42c1",
         ["Jupyter-native", "Multiple backends", "Param for state",
          "GeoViews integration", "Flexible layout", "Steeper learning"]),
        (12.3, 4.0, "Voila", "#2d6a4f",
         ["Notebook to app", "Minimal code change", "ipywidgets",
          "ipyleaflet maps", "Simple deployment", "Limited interactivity"]),
    ]

    for x, y, name, color, features in frameworks:
        # Header box
        header = FancyBboxPatch((x - 1.4, y + 0.7), 2.8, 0.8,
                                boxstyle="round,pad=0.1", facecolor=color,
                                edgecolor="white", linewidth=2)
        ax.add_patch(header)
        ax.text(x, y + 1.1, name, ha="center", va="center", fontsize=14,
                fontweight="bold", color="white")

        # Feature list box
        body = FancyBboxPatch((x - 1.4, y - 2.2), 2.8, 2.9,
                              boxstyle="round,pad=0.1", facecolor="#f8f9fa",
                              edgecolor=color, linewidth=1.5)
        ax.add_patch(body)

        for i, feat in enumerate(features):
            ax.text(x, y + 0.3 - i * 0.42, f"  {feat}", ha="center", va="center",
                    fontsize=9, color="#333333")

    # Highlight box around Streamlit
    highlight = FancyBboxPatch((0.2, 1.3), 3.2, 5.0,
                               boxstyle="round,pad=0.15", facecolor="none",
                               edgecolor=TEAL, linewidth=3, linestyle="--")
    ax.add_patch(highlight)
    ax.text(1.8, 1.6, "Our focus this module", ha="center", va="center",
            fontsize=11, fontweight="bold", color=TEAL)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L21_dashboard_ecosystem.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_streamlit_architecture():
    """Flow diagram: Python Script -> Streamlit Server -> Browser."""
    fig, ax = plt.subplots(figsize=(13, 5))
    ax.set_xlim(0, 13)
    ax.set_ylim(0, 5)
    ax.axis("off")

    ax.text(6.5, 4.7, "Streamlit Architecture: How It Works",
            ha="center", va="center", fontsize=16, fontweight="bold", color=BLUE)

    # Three main components
    components = [
        (2.0, 2.5, "Python Script\n(app.py)", BLUE,
         "import streamlit as st\nst.title('My App')\nst.map(df)\nst.slider('Year')"),
        (6.5, 2.5, "Streamlit Server\n(Tornado)", TEAL,
         "Watches file changes\nManages session state\nSerialises widgets\nSends deltas to browser"),
        (11.0, 2.5, "Web Browser\n(React Frontend)", "#e85d04",
         "Renders components\nCaptures user input\nWebSocket connection\nAuto-updates on change"),
    ]

    for x, y, label, color, desc in components:
        box = FancyBboxPatch((x - 1.6, y - 0.8), 3.2, 1.6,
                             boxstyle="round,pad=0.15", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.2, label, ha="center", va="center", fontsize=12,
                fontweight="bold", color="white")
        ax.text(x, y - 1.5, desc, ha="center", va="top", fontsize=9,
                color="#555555", family="monospace")

    # Arrows
    ax.annotate("", xy=(4.7, 2.5), xytext=(3.8, 2.5),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.5))
    ax.text(4.25, 2.9, "Runs\nscript", ha="center", va="bottom", fontsize=9, color="#888888")

    ax.annotate("", xy=(9.2, 2.7), xytext=(8.3, 2.7),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.5))
    ax.text(8.75, 3.1, "Sends\nUI deltas", ha="center", va="bottom", fontsize=9, color="#888888")

    ax.annotate("", xy=(8.3, 2.3), xytext=(9.2, 2.3),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.5))
    ax.text(8.75, 1.8, "Widget\nvalues", ha="center", va="top", fontsize=9, color="#888888")

    # Re-run arrow (loopback)
    ax.annotate("", xy=(2.0, 1.4), xytext=(6.5, 1.4),
                arrowprops=dict(arrowstyle="-|>", color=RED, lw=2.0,
                                connectionstyle="arc3,rad=-0.3"))
    ax.text(4.25, 0.6, "Widget change triggers\nfull script re-run", ha="center", va="center",
            fontsize=10, fontweight="bold", color=RED)

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L21_streamlit_architecture.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_widget_types():
    """Visual catalog of Streamlit widget types as mock representations."""
    fig, axes = plt.subplots(2, 4, figsize=(14, 6))
    fig.suptitle("Streamlit Widget Gallery", fontsize=16, fontweight="bold",
                 color=BLUE, y=1.02)

    widgets = [
        ("st.slider()", "Slider", "range"),
        ("st.selectbox()", "Dropdown", "select"),
        ("st.checkbox()", "Checkbox", "check"),
        ("st.date_input()", "Date Picker", "date"),
        ("st.text_input()", "Text Input", "text"),
        ("st.number_input()", "Number Input", "number"),
        ("st.radio()", "Radio Buttons", "radio"),
        ("st.multiselect()", "Multi-select", "multi"),
    ]

    for i, (code, label, wtype) in enumerate(widgets):
        ax = axes[i // 4][i % 4]
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.axis("off")

        # Background card
        card = FancyBboxPatch((0.3, 0.3), 9.4, 9.4,
                              boxstyle="round,pad=0.3", facecolor="#f8f9fa",
                              edgecolor=TEAL, linewidth=1.5)
        ax.add_patch(card)

        # Widget name (code)
        ax.text(5, 8.5, code, ha="center", va="center", fontsize=9,
                fontweight="bold", color=DARK, family="monospace")

        # Mock widget visualization
        if wtype == "range":
            ax.plot([2, 8], [5, 5], color="#cccccc", linewidth=3, solid_capstyle="round")
            ax.plot([2, 5.5], [5, 5], color=TEAL, linewidth=3, solid_capstyle="round")
            ax.plot(5.5, 5, "o", color=TEAL, markersize=12, markeredgecolor="white",
                    markeredgewidth=2)
            ax.text(5, 3.5, "Value: 65", ha="center", fontsize=9, color="#666666")
        elif wtype == "select":
            rect = FancyBboxPatch((1.5, 4), 7, 2, boxstyle="round,pad=0.15",
                                  facecolor="white", edgecolor="#cccccc", linewidth=1)
            ax.add_patch(rect)
            ax.text(5, 5, "Canterbury Region", ha="center", va="center",
                    fontsize=9, color=DARK)
            ax.text(7.8, 5, "v", ha="center", va="center", fontsize=10, color="#888888")
        elif wtype == "check":
            rect = FancyBboxPatch((3, 4.2), 1.5, 1.5, boxstyle="round,pad=0.1",
                                  facecolor=TEAL, edgecolor=TEAL, linewidth=1)
            ax.add_patch(rect)
            ax.text(3.75, 4.95, "X", ha="center", va="center", fontsize=14,
                    fontweight="bold", color="white")
            ax.text(6, 5, "Show labels", ha="center", va="center", fontsize=9, color=DARK)
        elif wtype == "date":
            rect = FancyBboxPatch((1.5, 4), 7, 2, boxstyle="round,pad=0.15",
                                  facecolor="white", edgecolor="#cccccc", linewidth=1)
            ax.add_patch(rect)
            ax.text(5, 5, "2024-03-15", ha="center", va="center", fontsize=9,
                    color=DARK, family="monospace")
        elif wtype == "text":
            rect = FancyBboxPatch((1.5, 4), 7, 2, boxstyle="round,pad=0.15",
                                  facecolor="white", edgecolor="#cccccc", linewidth=1)
            ax.add_patch(rect)
            ax.text(3, 5, "Christchurch|", ha="left", va="center", fontsize=9, color=DARK)
        elif wtype == "number":
            rect = FancyBboxPatch((1.5, 4), 7, 2, boxstyle="round,pad=0.15",
                                  facecolor="white", edgecolor="#cccccc", linewidth=1)
            ax.add_patch(rect)
            ax.text(5, 5, "42.5", ha="center", va="center", fontsize=9,
                    color=DARK, family="monospace")
            ax.text(7.5, 5.5, "+", ha="center", fontsize=12, color="#888888")
            ax.text(7.5, 4.5, "-", ha="center", fontsize=12, color="#888888")
        elif wtype == "radio":
            options = ["Option A", "Option B", "Option C"]
            for j, opt in enumerate(options):
                y_pos = 6 - j * 1.5
                circle_color = TEAL if j == 1 else "#cccccc"
                ax.plot(3, y_pos, "o", markersize=10, color=circle_color,
                        markeredgecolor=circle_color)
                if j == 1:
                    ax.plot(3, y_pos, "o", markersize=5, color="white")
                ax.text(4.5, y_pos, opt, va="center", fontsize=9, color=DARK)
        elif wtype == "multi":
            tags = ["Layer 1", "Layer 2"]
            x_pos = 2.5
            for tag in tags:
                tag_box = FancyBboxPatch((x_pos - 0.3, 4.5), 2.2, 1.2,
                                        boxstyle="round,pad=0.1", facecolor=TEAL,
                                        edgecolor=TEAL, linewidth=1)
                ax.add_patch(tag_box)
                ax.text(x_pos + 0.8, 5.1, tag, ha="center", va="center",
                        fontsize=8, color="white")
                x_pos += 2.8

        ax.text(5, 1.5, label, ha="center", va="center", fontsize=10, color="#888888")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L21_widget_types.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_dashboard_mockup():
    """Mock dashboard layout showing sidebar filters + map + chart + metrics."""
    fig, ax = plt.subplots(figsize=(14, 8))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 8)
    ax.axis("off")

    ax.text(7, 7.7, "Dashboard Layout Pattern: Sidebar + Main Content",
            ha="center", va="center", fontsize=16, fontweight="bold", color=BLUE)

    # Sidebar
    sidebar = FancyBboxPatch((0.3, 0.3), 3.0, 7.0,
                             boxstyle="round,pad=0.1", facecolor="#f0f2f6",
                             edgecolor="#cccccc", linewidth=1.5)
    ax.add_patch(sidebar)
    ax.text(1.8, 7.0, "SIDEBAR", ha="center", va="center", fontsize=12,
            fontweight="bold", color=DARK)

    # Sidebar widgets
    sidebar_items = [
        (1.8, 6.3, "Region Filter", "selectbox"),
        (1.8, 5.3, "Date Range", "date_range"),
        (1.8, 4.3, "Layer Toggle", "checkbox"),
        (1.8, 3.3, "Threshold", "slider"),
    ]
    for x, y, label, wtype in sidebar_items:
        ax.text(x, y + 0.3, label, ha="center", va="center", fontsize=9,
                fontweight="bold", color="#555555")
        widget_bg = FancyBboxPatch((0.7, y - 0.35), 2.2, 0.5,
                                   boxstyle="round,pad=0.05", facecolor="white",
                                   edgecolor="#dddddd", linewidth=1)
        ax.add_patch(widget_bg)
        ax.text(x, y - 0.1, "...", ha="center", va="center", fontsize=9, color="#aaaaaa")

    # Metric cards (top row of main content)
    metrics = [
        (4.5, 6.2, "Total Sites", "1,247", "+12%"),
        (6.8, 6.2, "Avg Risk Score", "0.67", "-3%"),
        (9.1, 6.2, "Affected Area", "42 km2", "+8%"),
        (11.4, 6.2, "Data Freshness", "2 hrs", "Live"),
    ]
    for x, y, label, value, delta in metrics:
        card = FancyBboxPatch((x - 1.0, y - 0.5), 2.0, 1.4,
                              boxstyle="round,pad=0.1", facecolor="white",
                              edgecolor="#e0e0e0", linewidth=1)
        ax.add_patch(card)
        ax.text(x, y + 0.35, label, ha="center", va="center", fontsize=8, color="#888888")
        ax.text(x, y - 0.0, value, ha="center", va="center", fontsize=14,
                fontweight="bold", color=DARK)
        delta_color = "#28a745" if "+" in delta or delta == "Live" else RED
        ax.text(x, y - 0.35, delta, ha="center", va="center", fontsize=8, color=delta_color)

    # Map area (left half of main content)
    map_box = FancyBboxPatch((3.7, 0.5), 5.0, 4.8,
                             boxstyle="round,pad=0.1", facecolor="#e8f4e8",
                             edgecolor="#cccccc", linewidth=1)
    ax.add_patch(map_box)
    ax.text(6.2, 4.8, "Interactive Map (Folium / st_folium)", ha="center",
            va="center", fontsize=11, fontweight="bold", color="#2d6a4f")

    # Simulated map features
    np.random.seed(21)
    map_xs = np.random.uniform(4.2, 8.2, 20)
    map_ys = np.random.uniform(1.0, 4.2, 20)
    map_colors = np.random.choice([TEAL, RED, "#e85d04"], 20)
    ax.scatter(map_xs, map_ys, c=map_colors, s=30, alpha=0.7, zorder=5)
    # Canterbury outline (simplified polygon)
    cant_x = [4.5, 5.5, 7.0, 8.0, 7.5, 5.0, 4.5]
    cant_y = [2.5, 4.0, 4.2, 3.0, 1.2, 1.0, 2.5]
    ax.plot(cant_x, cant_y, color="#2d6a4f", linewidth=1.5, alpha=0.4)

    # Chart area (right half of main content)
    chart_box = FancyBboxPatch((9.0, 0.5), 4.5, 4.8,
                               boxstyle="round,pad=0.1", facecolor="#f8f9fa",
                               edgecolor="#cccccc", linewidth=1)
    ax.add_patch(chart_box)
    ax.text(11.25, 4.8, "Plotly Chart (st.plotly_chart)", ha="center",
            va="center", fontsize=11, fontweight="bold", color="#e85d04")

    # Simulated bar chart
    bar_xs = np.arange(9.5, 13.0, 0.5)
    bar_hs = [1.5, 2.2, 1.8, 3.0, 2.5, 1.2, 2.8]
    bar_colors = [TEAL, BLUE, TEAL, RED, BLUE, TEAL, BLUE]
    for bx, bh, bc in zip(bar_xs, bar_hs, bar_colors):
        bar = FancyBboxPatch((bx, 1.0), 0.35, bh,
                             boxstyle="round,pad=0.02", facecolor=bc, alpha=0.7,
                             edgecolor="none")
        ax.add_patch(bar)

    # Labels
    ax.text(1.8, 2.3, "st.sidebar", ha="center", va="center", fontsize=10,
            fontweight="bold", color=TEAL, family="monospace")
    ax.text(6.2, 0.2, "st.columns([2, 1])", ha="center", va="center",
            fontsize=10, color=TEAL, family="monospace")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L21_dashboard_mockup.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_earthquake_dashboard():
    """Mock Canterbury earthquake explorer dashboard (map + timeline + stats)."""
    fig = plt.figure(figsize=(14, 8))

    # Title bar
    ax_title = fig.add_axes([0, 0.92, 1, 0.08])
    ax_title.set_xlim(0, 1)
    ax_title.set_ylim(0, 1)
    ax_title.axis("off")
    title_bg = FancyBboxPatch((0, 0), 1, 1, boxstyle="square",
                              facecolor=BLUE, edgecolor="none")
    ax_title.add_patch(title_bg)
    ax_title.text(0.5, 0.5, "Canterbury Earthquake Explorer Dashboard",
                  ha="center", va="center", fontsize=18, fontweight="bold", color="white")

    # Map panel (left)
    ax_map = fig.add_axes([0.02, 0.25, 0.55, 0.65])
    np.random.seed(42)
    n_quakes = 150
    lons = np.random.normal(172.5, 0.3, n_quakes)
    lats = np.random.normal(-43.5, 0.2, n_quakes)
    mags = np.random.exponential(1.5, n_quakes) + 2.0
    depths = np.random.uniform(0, 30, n_quakes)

    scatter = ax_map.scatter(lons, lats, s=mags**2 * 3, c=depths, cmap="YlOrRd",
                             alpha=0.6, edgecolor="grey", linewidth=0.3)
    ax_map.set_xlim(171.5, 173.5)
    ax_map.set_ylim(-44.0, -43.0)
    ax_map.set_xlabel("Longitude", fontsize=9)
    ax_map.set_ylabel("Latitude", fontsize=9)
    ax_map.set_title("Earthquake Locations (colour = depth)", fontsize=11,
                     fontweight="bold", color=DARK)
    plt.colorbar(scatter, ax=ax_map, shrink=0.6, label="Depth (km)")

    # Christchurch marker
    ax_map.plot(172.636, -43.532, "s", color=BLUE, markersize=8, zorder=10)
    ax_map.text(172.636, -43.48, "Christchurch", ha="center", fontsize=8,
                fontweight="bold", color=BLUE)

    # Stats panel (top right)
    ax_stats = fig.add_axes([0.6, 0.6, 0.38, 0.3])
    ax_stats.axis("off")
    stats_bg = FancyBboxPatch((0, 0), 1, 1, boxstyle="round,pad=0.05",
                              facecolor="#f8f9fa", edgecolor="#cccccc", linewidth=1,
                              transform=ax_stats.transAxes)
    ax_stats.add_patch(stats_bg)

    stats_data = [
        ("Total Events", f"{n_quakes}", TEAL),
        ("Max Magnitude", f"{mags.max():.1f}", RED),
        ("Avg Depth", f"{depths.mean():.1f} km", BLUE),
        ("Period", "2010-2023", "#555555"),
    ]
    for i, (label, value, color) in enumerate(stats_data):
        y = 0.85 - i * 0.22
        ax_stats.text(0.1, y, label, transform=ax_stats.transAxes, fontsize=10,
                      color="#888888", va="center")
        ax_stats.text(0.7, y, value, transform=ax_stats.transAxes, fontsize=14,
                      fontweight="bold", color=color, va="center", ha="center")

    # Timeline (bottom right)
    ax_time = fig.add_axes([0.6, 0.25, 0.38, 0.3])
    years = np.arange(2010, 2024)
    counts = [45, 3200, 980, 320, 150, 90, 75, 60, 55, 48, 42, 38, 35, 30]
    ax_time.bar(years, counts, color=TEAL, edgecolor="white", width=0.7)
    ax_time.set_yscale("log")
    ax_time.set_ylabel("Event Count (log)", fontsize=9)
    ax_time.set_xlabel("Year", fontsize=9)
    ax_time.set_title("Earthquake Frequency Over Time", fontsize=11,
                      fontweight="bold", color=DARK)
    ax_time.spines["top"].set_visible(False)
    ax_time.spines["right"].set_visible(False)
    ax_time.tick_params(axis="x", rotation=45)

    # Sidebar mockup (far left strip)
    ax_sidebar = fig.add_axes([0, 0, 0.02, 0.92])
    ax_sidebar.axis("off")
    sb_bg = FancyBboxPatch((0, 0), 1, 1, boxstyle="square",
                           facecolor="#f0f2f6", edgecolor="none",
                           transform=ax_sidebar.transAxes)
    ax_sidebar.add_patch(sb_bg)

    # Bottom bar
    ax_bottom = fig.add_axes([0, 0, 1, 0.05])
    ax_bottom.axis("off")
    ax_bottom.text(0.5, 0.5,
                   "Built with Streamlit + streamlit-folium + Plotly | Data: GeoNet NZ",
                   ha="center", va="center", fontsize=9, color="#888888",
                   transform=ax_bottom.transAxes)

    plt.savefig(os.path.join(FIG_DIR, "L21_earthquake_dashboard.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L21 figures...")
fig_dashboard_ecosystem()
print("  L21_dashboard_ecosystem.png")
fig_streamlit_architecture()
print("  L21_streamlit_architecture.png")
fig_widget_types()
print("  L21_widget_types.png")
fig_dashboard_mockup()
print("  L21_dashboard_mockup.png")
fig_earthquake_dashboard()
print("  L21_earthquake_dashboard.png")
print("All L21 figures generated.\n")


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
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top),
                                     Inches(width), Inches(height))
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
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top),
                                     Inches(width), Inches(height))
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
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top),
                                     Inches(width), Inches(height))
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

# ── Slide 1: Title Slide ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8,
            "ADVANCED GIS MODULE 6: DASHBOARDS & WEB APPS",
            font_size=20, bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.2,
            "Spatial Dashboards\nwith Streamlit",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.4, 11.5, 1.0,
            "L21 — From Notebooks to Interactive Spatial Applications",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: Modules 1-5",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 21, where we begin Module 6 on Dashboards and Web Applications.\n"
    "This is the bridge between doing analysis in Jupyter notebooks and sharing\n"
    "interactive spatial tools with stakeholders who do not write code.\n"
    "We focus on Streamlit because it has the lowest barrier to entry of any\n"
    "Python dashboard framework and excellent geospatial integration.\n"
    "By the end of this module you will have built a deployable spatial dashboard.")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Build a basic Streamlit application with layout, widgets, and data display "
             "for spatial datasets",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Embed interactive Folium maps and Plotly charts inside a Streamlit "
             "dashboard using streamlit-folium and st.plotly_chart",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Create user-driven filtering controls (sliders, dropdowns, date pickers) "
             "that reactively update map and chart content",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Deploy a Streamlit spatial dashboard to Streamlit Community Cloud for "
             "stakeholder access without code installation",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives covering Bloom's levels Apply through Create:\n"
    "1. Build (Apply/Create L3-L6) — construct a working Streamlit app.\n"
    "2. Embed (Apply L3) — integrate Folium and Plotly components.\n"
    "3. Create (Create L6) — design interactive filtering controls.\n"
    "4. Deploy (Apply L3) — push to Streamlit Community Cloud.\n"
    "These align with Module 6 MLOs on interactive communication and deployment.")


# ── Slide 3: Why Dashboards? ─────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Why Dashboards? From Notebooks to Products")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "The analysis-delivery gap", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "You have been doing powerful spatial analysis in Jupyter notebooks. "
             "But notebooks are for analysts, not stakeholders.",
         font_size=17, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Stakeholders need:", font_size=17, bold=True, color=DARK)
add_para(tf, "  - Interactive exploration (not static maps)", font_size=16, color="#555555")
add_para(tf, "  - Self-service filtering (not re-running cells)", font_size=16, color="#555555")
add_para(tf, "  - No installation required (browser-based)", font_size=16, color="#555555")
add_para(tf, "  - Always up-to-date (connected to live data)", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "A dashboard wraps your analysis in a user-friendly interface that "
             "non-technical users can operate independently.",
         font_size=17, bold=True, color=BLUE)

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Real-world examples:", font_size=17, bold=True, color=RED)
add_para(tf2, "", font_size=6)
add_para(tf2, "  - Emergency managers exploring hazard maps in real time",
         font_size=16, color="#555555")
add_para(tf2, "  - Council planners filtering resource consent data by zone",
         font_size=16, color="#555555")
add_para(tf2, "  - Environmental scientists monitoring water quality trends",
         font_size=16, color="#555555")
add_para(tf2, "  - Researchers sharing results with iwi and community groups",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=10)
add_para(tf2, "The notebook remains your development environment. "
              "The dashboard is the delivery mechanism.",
         font_size=17, bold=True, color=BLUE)
add_para(tf2, "", font_size=10)
add_para(tf2, "Key question:", font_size=17, bold=True, color=RED)
add_para(tf2, '"How do I turn my analysis into something a non-coder can use?"',
         font_size=17, color="#555555")

add_notes(sl,
    "Motivate the transition from analysis to delivery. Students have built great\n"
    "notebooks across Modules 1-5, but nobody outside the class can use them.\n"
    "Ask: 'If you finished a flood risk analysis for Environment Canterbury,\n"
    "how would you deliver the results?' Static PDF? Email a .ipynb?\n"
    "A dashboard provides interactive, self-service access via a web browser.\n"
    "No Python installation needed. Stakeholders can explore data themselves.")


# ── Slide 4: Dashboard Ecosystem Overview ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Python Dashboard Ecosystem",
              "Choosing the right framework for spatial applications")

add_image(sl, os.path.join(FIG_DIR, "L21_dashboard_ecosystem.png"), 0.5, 1.3, width=12.3)

add_notes(sl,
    "Walk through the four main Python dashboard frameworks.\n"
    "Streamlit: fastest to prototype, pure Python, great geospatial integration.\n"
    "Dash: more control, better for enterprise, but requires callbacks (more complex).\n"
    "Panel: Jupyter-native, flexible, but steeper learning curve.\n"
    "Voila: simplest — converts notebooks directly, but limited interactivity.\n"
    "We use Streamlit because it has the best balance of simplicity and power\n"
    "for spatial applications. streamlit-folium is a game changer.")


# ── Slide 5: Streamlit Fundamentals ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Streamlit Fundamentals",
              "Layout, widgets, and the reactive execution model")

add_image(sl, os.path.join(FIG_DIR, "L21_streamlit_architecture.png"), 0.5, 1.3, width=12.3)

tf = add_rich_textbox(sl, 0.8, 5.5, 11.5, 1.5)
add_para(tf, "Key principle: Every time a widget changes, the entire Python script re-runs "
             "from top to bottom. The UI updates automatically.",
         font_size=17, bold=True, color=BLUE)
add_para(tf, "No callbacks, no event handlers, no JavaScript. Just Python.",
         font_size=16, color="#555555")

add_notes(sl,
    "Explain the reactive execution model — this is what makes Streamlit unique.\n"
    "When a user moves a slider, the entire app.py re-runs. Streamlit diffs the\n"
    "output and sends only the changes to the browser via WebSocket.\n"
    "This means: your script is both the logic AND the UI definition.\n"
    "No separation of frontend/backend. No HTML/CSS/JS needed.\n"
    "Caveat: re-running the entire script can be slow for expensive operations.\n"
    "We will address this with caching in Lecture 22.")


# ── Slide 6: Basic Streamlit App ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Your First Streamlit App",
              "A minimal example with title, text, and data display")

code = """\
# app.py
import streamlit as st
import pandas as pd
import geopandas as gpd

st.set_page_config(page_title="My Spatial App", layout="wide")

st.title("Canterbury Earthquake Explorer")
st.write("A simple dashboard showing recent seismic activity.")

# Load data
df = pd.read_csv("earthquakes.csv")
st.dataframe(df.head(20))  # Interactive table

# Quick map (built-in)
st.map(df[["latitude", "longitude"]])  # Simple dot map

# Metrics
col1, col2, col3 = st.columns(3)
col1.metric("Total Events", len(df))
col2.metric("Max Magnitude", f"{df['magnitude'].max():.1f}")
col3.metric("Avg Depth", f"{df['depth'].mean():.1f} km")\
"""
add_code_textbox(sl, 0.8, 1.4, 7.5, 5.5, code, font_size=12)

tf = add_rich_textbox(sl, 8.8, 1.4, 4.0, 5.5)
add_para(tf, "Run with:", font_size=16, bold=True, color=DARK)
add_para(tf, "streamlit run app.py", font_size=15, color=TEAL, font_name="Consolas")
add_para(tf, "", font_size=10)
add_para(tf, "Key components:", font_size=16, bold=True, color=DARK)
add_para(tf, "  st.title() — page heading", font_size=14, color="#555555")
add_para(tf, "  st.write() — auto-renders text, tables, charts",
         font_size=14, color="#555555")
add_para(tf, "  st.dataframe() — interactive table with sorting",
         font_size=14, color="#555555")
add_para(tf, "  st.map() — simple scatter map (lat/lon)", font_size=14, color="#555555")
add_para(tf, "  st.columns() — side-by-side layout", font_size=14, color="#555555")
add_para(tf, "  st.metric() — KPI card with delta", font_size=14, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "This opens at http://localhost:8501 and auto-reloads on file save.",
         font_size=14, bold=True, color=BLUE)

add_notes(sl,
    "Walk through line by line. Emphasise how little code is needed.\n"
    "st.set_page_config must be the first Streamlit command in the script.\n"
    "st.map is a quick-and-dirty scatter map — good for prototyping but\n"
    "limited (no popups, no layers, no styling). We will use Folium for serious maps.\n"
    "st.dataframe gives an interactive table: sortable, searchable, resizable.\n"
    "st.metric shows a value with an optional delta indicator (up/down arrow).\n"
    "Demo tip: run this live if you have the environment set up.")


# ── Slide 7: Embedding Folium Maps ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Embedding Folium Maps in Streamlit",
              "streamlit-folium: the bridge between Folium and Streamlit")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Why Folium in Streamlit?", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "st.map() is very limited: no popups, no layers, no styling.",
         font_size=17, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Folium gives you full Leaflet.js power: tile layers, markers, "
             "choropleth, GeoJSON, popups, and layer control.",
         font_size=17, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "The streamlit-folium package provides:", font_size=17, bold=True, color=DARK)
add_para(tf, "  - st_folium() — render any Folium map in Streamlit",
         font_size=16, color="#555555")
add_para(tf, "  - Bi-directional: captures click events, bounds changes",
         font_size=16, color="#555555")
add_para(tf, "  - folium_static() — non-interactive (faster rendering)",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Install:", font_size=16, bold=True, color=DARK)
add_para(tf, "pip install streamlit-folium", font_size=15, color=TEAL, font_name="Consolas")

code2 = """\
# Install: pip install streamlit-folium
from streamlit_folium import st_folium
import folium

m = folium.Map(
    location=[-43.53, 172.63],
    zoom_start=11,
    tiles="cartodbpositron"
)

# Render in Streamlit — captures user interactions
map_data = st_folium(m, width=700, height=500)

# map_data contains: last_clicked, bounds, zoom
if map_data["last_clicked"]:
    st.write(f"Clicked: {map_data['last_clicked']}")\
"""
add_code_textbox(sl, 6.8, 1.4, 6.0, 5.5, code2, font_size=12)

add_notes(sl,
    "streamlit-folium is the key package that makes spatial dashboards work.\n"
    "Install with: pip install streamlit-folium\n"
    "st_folium() renders any Folium map object and returns interaction data.\n"
    "The returned dict includes: last_clicked (lat/lon), bounds (viewport),\n"
    "last_object_clicked_popup, zoom level, etc.\n"
    "This enables click-to-query patterns: user clicks a point on the map,\n"
    "and the dashboard updates to show details about that feature.")


# ── Slide 8: Folium Map with Markers ─────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Folium Map with Markers in Streamlit",
              "Displaying earthquake data with styled markers and popups")

code = """\
import streamlit as st
import folium
from streamlit_folium import st_folium
import geopandas as gpd

st.title("Earthquake Map")

# Load earthquake data
gdf = gpd.read_file("earthquakes.geojson")

# Create base map
m = folium.Map(location=[-43.53, 172.63], zoom_start=10,
               tiles="cartodbpositron")

# Add circle markers coloured by magnitude
for _, row in gdf.iterrows():
    color = "red" if row["magnitude"] > 5 else (
            "orange" if row["magnitude"] > 3 else "green")
    folium.CircleMarker(
        location=[row.geometry.y, row.geometry.x],
        radius=row["magnitude"] * 2,
        color=color,
        fill=True,
        popup=folium.Popup(
            f"<b>M{row['magnitude']:.1f}</b><br>"
            f"Depth: {row['depth']:.1f} km<br>"
            f"Date: {row['date']}",
            max_width=200
        ),
    ).add_to(m)

# Render map (captures click events)
st_folium(m, width=900, height=600, returned_objects=[])\
"""
add_code_textbox(sl, 0.8, 1.4, 7.5, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 8.8, 1.4, 4.0, 5.5)
add_para(tf, "Key patterns:", font_size=17, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "CircleMarker — size proportional to magnitude, colour by severity",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "Popup — HTML tooltip with event details on click",
         font_size=14, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "returned_objects=[] — faster rendering when you do not need click data",
         font_size=14, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "For large datasets:", font_size=16, bold=True, color=RED)
add_para(tf, "  - Use MarkerCluster for >500 points", font_size=14, color="#555555")
add_para(tf, "  - Use folium.GeoJson for polygons", font_size=14, color="#555555")
add_para(tf, "  - Use HeatMap for density patterns", font_size=14, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Performance tip: folium_static() is faster for non-interactive maps.",
         font_size=14, bold=True, color=BLUE)

add_notes(sl,
    "Walk through the code pattern for displaying spatial data.\n"
    "The loop over gdf.iterrows() works for small datasets (<1000 points).\n"
    "For larger datasets, use MarkerCluster from folium.plugins or HeatMap.\n"
    "The popup uses HTML for formatting — bold magnitude, line breaks.\n"
    "returned_objects=[] tells st_folium to not track object clicks, which\n"
    "speeds up rendering. Set returned_objects=['last_clicked'] if you need it.\n"
    "In the lab, students will build this from their earthquake dataset.")


# ── Slide 9: Plotly Charts in Streamlit ──────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Embedding Plotly Charts: st.plotly_chart",
              "Interactive scatter plots, bar charts, and choropleths")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Why Plotly in Streamlit?", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Matplotlib produces static images — no interactivity in the browser.",
         font_size=17, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Plotly provides:", font_size=17, bold=True, color=DARK)
add_para(tf, "  - Hover tooltips with data values", font_size=16, color="#555555")
add_para(tf, "  - Zoom, pan, box-select natively", font_size=16, color="#555555")
add_para(tf, "  - Animated transitions between states", font_size=16, color="#555555")
add_para(tf, "  - Plotly Express for one-line charts", font_size=16, color="#555555")
add_para(tf, "  - Choropleth maps via px.choropleth_mapbox", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Streamlit has built-in support — no extra install needed.",
         font_size=17, bold=True, color=BLUE)
add_para(tf, "", font_size=6)
add_para(tf, "st.plotly_chart(fig, use_container_width=True)",
         font_size=15, color=TEAL, font_name="Consolas")

code = """\
import plotly.express as px

# Scatter plot: magnitude vs depth
fig = px.scatter(
    gdf, x="depth", y="magnitude",
    color="region",
    size="magnitude",
    hover_data=["date", "location"],
    title="Earthquake Depth vs Magnitude",
    labels={"depth": "Depth (km)",
            "magnitude": "Magnitude (Mw)"}
)
fig.update_layout(height=500)

st.plotly_chart(fig, use_container_width=True)\
"""
add_code_textbox(sl, 6.8, 1.4, 6.0, 5.3, code, font_size=12)

add_notes(sl,
    "Plotly Express is the fast path — one function call for a full chart.\n"
    "st.plotly_chart renders any Plotly figure object in the browser.\n"
    "use_container_width=True makes it responsive to the container width.\n"
    "For spatial data, px.scatter_mapbox and px.choropleth_mapbox are powerful\n"
    "alternatives to Folium when you want Plotly-style interactivity on maps.\n"
    "Students already know matplotlib from Modules 1-5. Plotly is the interactive\n"
    "upgrade for dashboard delivery.")


# ── Slide 10: Plotly Choropleth in Streamlit ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Plotly Express Choropleth in Streamlit",
              "Region-level spatial visualisation with hover tooltips")

code = """\
import plotly.express as px
import geopandas as gpd
import json

# Load Canterbury regions with population data
gdf = gpd.read_file("canterbury_regions.geojson")

# Convert to GeoJSON dict for Plotly
geojson = json.loads(gdf.to_json())

fig = px.choropleth_mapbox(
    gdf,
    geojson=geojson,
    locations=gdf.index,
    color="population_density",
    color_continuous_scale="Viridis",
    mapbox_style="carto-positron",
    center={"lat": -43.5, "lon": 172.5},
    zoom=8,
    opacity=0.7,
    hover_name="region_name",
    hover_data={"area_km2": True, "population": True},
    title="Canterbury: Population Density by Region"
)

fig.update_layout(height=600, margin=dict(l=0, r=0, t=40, b=0))
st.plotly_chart(fig, use_container_width=True)\
"""
add_code_textbox(sl, 0.8, 1.4, 7.5, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 8.8, 1.4, 4.0, 5.5)
add_para(tf, "Plotly choropleth advantages:", font_size=16, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "- Hover shows region name + all data columns",
         font_size=14, color="#555555")
add_para(tf, "- Color scale with continuous legend", font_size=14, color="#555555")
add_para(tf, "- Mapbox basemaps (satellite, streets, etc.)", font_size=14, color="#555555")
add_para(tf, "- Zoom/pan is native browser interaction", font_size=14, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "When to use Plotly vs Folium?", font_size=16, bold=True, color=RED)
add_para(tf, "", font_size=4)
add_para(tf, "Plotly: choropleths, scatter maps, when charts and maps share same style",
         font_size=14, color="#555555")
add_para(tf, "Folium: complex layer control, WMS, GeoJSON overlays, tile layers",
         font_size=14, color="#555555")

add_notes(sl,
    "choropleth_mapbox requires GeoJSON as a dict — convert with gdf.to_json().\n"
    "The locations parameter maps rows to features. Using gdf.index works when\n"
    "the GeoJSON features maintain the same ordering as the dataframe.\n"
    "For more robust joins, use a featureidkey parameter.\n"
    "Plotly choropleths are great when the polygon count is moderate (<500).\n"
    "For complex multi-layer maps with WMS tiles or custom overlays, Folium\n"
    "remains the better choice. Students can use both in the same dashboard.")


# ── Slide 11: User-Driven Filtering ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "User-Driven Filtering: Widgets That Control Data",
              "Sliders, dropdowns, and date pickers for interactive exploration")

add_image(sl, os.path.join(FIG_DIR, "L21_widget_types.png"), 0.5, 1.3, width=12.3)

tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "Every widget returns a Python value. Use it to filter your data — "
             "the script re-runs automatically.",
         font_size=17, bold=True, color=BLUE)

add_notes(sl,
    "Streamlit widgets are just Python function calls that return values.\n"
    "st.slider('Year', 2010, 2023, 2020) returns the integer selected.\n"
    "st.selectbox('Region', ['Canterbury', 'Otago']) returns the string.\n"
    "You use these values to filter your dataframe before passing to map/chart.\n"
    "Because the script re-runs on every widget change, the filtered data\n"
    "automatically propagates to all downstream components.\n"
    "This is the core pattern: widget -> filter -> display.")


# ── Slide 12: Code: Sidebar Filtering ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Sidebar Filtering with Selectbox and Slider",
              "Filtering a GeoDataFrame to control map and chart content")

code = """\
import streamlit as st
import geopandas as gpd
from streamlit_folium import st_folium
import folium

st.set_page_config(layout="wide")

# Load data
gdf = gpd.read_file("earthquakes.geojson")

# ── Sidebar filters ──
with st.sidebar:
    st.header("Filters")

    # Region dropdown
    regions = ["All"] + sorted(gdf["region"].unique().tolist())
    selected_region = st.selectbox("Region", regions)

    # Magnitude slider
    min_mag, max_mag = st.slider(
        "Magnitude Range",
        min_value=float(gdf["magnitude"].min()),
        max_value=float(gdf["magnitude"].max()),
        value=(3.0, 7.0)
    )

    # Date range
    start_date = st.date_input("Start date", gdf["date"].min())
    end_date = st.date_input("End date", gdf["date"].max())

# ── Apply filters ──
filtered = gdf.copy()
if selected_region != "All":
    filtered = filtered[filtered["region"] == selected_region]
filtered = filtered[
    (filtered["magnitude"] >= min_mag) &
    (filtered["magnitude"] <= max_mag)
]
st.write(f"Showing {len(filtered)} of {len(gdf)} events")\
"""
add_code_textbox(sl, 0.8, 1.4, 12.0, 5.8, code, font_size=11)

add_notes(sl,
    "This is the core dashboard pattern: sidebar widgets filter a GeoDataFrame.\n"
    "with st.sidebar: puts all widgets in the left sidebar panel.\n"
    "st.selectbox returns the selected string. st.slider with a tuple value\n"
    "gives a range slider (min, max). st.date_input returns a date object.\n"
    "The filtered dataframe is then used for all downstream displays.\n"
    "Point out the f-string showing how many events pass the filters — this\n"
    "gives users immediate feedback on their filter choices.")


# ── Slide 13: Reactive Updates ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Reactive Updates: How Streamlit Re-Runs",
              "Understanding the execution model for responsive dashboards")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "The re-run model:", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1. User changes a widget (e.g., moves slider)",
         font_size=17, color="#555555")
add_para(tf, "2. Streamlit re-executes the ENTIRE script top-to-bottom",
         font_size=17, color="#555555")
add_para(tf, "3. Widget values are preserved — the slider remembers its position",
         font_size=17, color="#555555")
add_para(tf, "4. Only changed UI elements are sent to the browser (delta protocol)",
         font_size=17, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Advantages:", font_size=17, bold=True, color="#2d6a4f")
add_para(tf, "  - No callbacks to wire up", font_size=16, color="#555555")
add_para(tf, "  - Simple mental model: script = UI", font_size=16, color="#555555")
add_para(tf, "  - Easy to reason about data flow", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Challenges:", font_size=17, bold=True, color=RED)
add_para(tf, "  - Expensive operations re-run every time", font_size=16, color="#555555")
add_para(tf, "  - Solution: @st.cache_data (next lecture!)", font_size=16, color="#555555")
add_para(tf, "  - Widget state is fragile across reruns", font_size=16, color="#555555")
add_para(tf, "  - Solution: st.session_state (next lecture!)", font_size=16, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Compare with Dash (callback model):", font_size=17,
         bold=True, color="#e85d04")
add_para(tf2, "", font_size=6)

code_dash = """\
# Dash: explicit callbacks
@app.callback(
    Output('map', 'figure'),
    Input('slider', 'value')
)
def update_map(mag_range):
    filtered = df[df['mag'].between(*mag_range)]
    return create_map(filtered)

# vs Streamlit: implicit re-run
mag_range = st.slider("Magnitude", 0, 9, (3, 7))
filtered = df[df['mag'].between(*mag_range)]
st.plotly_chart(create_map(filtered))\
"""
add_code_textbox(sl, 7.0, 3.0, 5.5, 4.0, code_dash, font_size=11)

add_notes(sl,
    "The re-run model is Streamlit's most distinctive feature. It means you\n"
    "write a linear script and Streamlit handles the reactivity.\n"
    "Contrast with Dash where you must define explicit Input/Output callbacks.\n"
    "The tradeoff: Streamlit is simpler but can be slow if your script does\n"
    "expensive computation on every re-run. The answer is caching (@st.cache_data)\n"
    "which we will cover in depth in L22. For now, just understand the model.")


# ── Slide 14: Layout Design ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Layout Design: Columns, Expanders, Tabs, and Metrics",
              "Building professional dashboard layouts with Streamlit components")

code = """\
import streamlit as st

# ── Tab layout ──
tab1, tab2, tab3 = st.tabs(["Map View", "Data Table", "Analysis"])

with tab1:
    col1, col2 = st.columns([2, 1])
    with col1:
        st_folium(m, width=800, height=500)
    with col2:
        st.metric("Total Events", len(filtered), delta="+15")
        st.metric("Max Magnitude", f"{max_mag:.1f}")
        st.metric("Avg Depth", f"{avg_depth:.1f} km", delta="-2.3 km")

        with st.expander("About this data"):
            st.write("Data from GeoNet NZ API. Updated hourly.")
            st.write("Magnitudes are local (ML) scale.")

with tab2:
    st.dataframe(filtered, use_container_width=True)

with tab3:
    st.plotly_chart(depth_histogram, use_container_width=True)
    st.plotly_chart(time_series, use_container_width=True)\
"""
add_code_textbox(sl, 0.8, 1.4, 7.5, 5.8, code, font_size=12)

tf = add_rich_textbox(sl, 8.8, 1.4, 4.0, 5.5)
add_para(tf, "Layout components:", font_size=17, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "st.columns([2, 1])", font_size=14, color=TEAL, font_name="Consolas")
add_para(tf, "Side-by-side panels with ratio", font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "st.tabs(['A', 'B', 'C'])", font_size=14, color=TEAL, font_name="Consolas")
add_para(tf, "Tabbed content sections", font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "st.expander('Details')", font_size=14, color=TEAL, font_name="Consolas")
add_para(tf, "Collapsible section (hide/show)", font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "st.metric(label, value, delta)", font_size=14, color=TEAL, font_name="Consolas")
add_para(tf, "KPI card with up/down arrow", font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "st.container()", font_size=14, color=TEAL, font_name="Consolas")
add_para(tf, "Logical grouping of elements", font_size=13, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Design principle: information hierarchy. Most important content "
             "in the primary column/tab.",
         font_size=14, bold=True, color=BLUE)

add_notes(sl,
    "Show how layout components compose together to create professional dashboards.\n"
    "st.columns takes a list of relative widths: [2, 1] means 2/3 and 1/3.\n"
    "Tabs are great for separating concerns: Map / Data / Analysis views.\n"
    "st.expander hides secondary information to reduce visual clutter.\n"
    "st.metric is designed for KPI cards — includes delta indicator.\n"
    "Emphasise: good dashboard design is about information hierarchy.\n"
    "The most important insight should be visible without scrolling or clicking.")


# ── Slide 15: Multi-Column Dashboard Layout ──────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Putting It Together: Multi-Column Dashboard",
              "A complete layout with metrics, map, and chart")

add_image(sl, os.path.join(FIG_DIR, "L21_dashboard_mockup.png"), 0.5, 1.3, width=12.3)

tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "Pattern: sidebar (filters) + top row (metrics) + bottom row (map + chart). "
             "This layout works for most spatial dashboards.",
         font_size=17, bold=True, color=BLUE)

add_notes(sl,
    "This is the canonical spatial dashboard layout that students should master.\n"
    "Sidebar: all filtering controls in one place, always visible.\n"
    "Top row: key metrics that summarise the current filtered view.\n"
    "Bottom row: main content split between map (spatial) and chart (analytical).\n"
    "This pattern is used in professional dashboards worldwide.\n"
    "In the lab, students will build exactly this layout with their earthquake data.")


# ── Slide 16: Code for Complete Dashboard ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Complete Dashboard Layout",
              "Combining sidebar, metrics, map, and chart in one script")

code = """\
import streamlit as st
import geopandas as gpd
import folium
from streamlit_folium import st_folium
import plotly.express as px

st.set_page_config(page_title="Earthquake Dashboard", layout="wide")

# Load data
gdf = gpd.read_file("earthquakes.geojson")

# ── Sidebar ──
with st.sidebar:
    st.header("Earthquake Filters")
    region = st.selectbox("Region", ["All"] + sorted(gdf["region"].unique()))
    mag_range = st.slider("Magnitude", 0.0, 9.0, (3.0, 7.0))
    depth_max = st.number_input("Max Depth (km)", 0, 300, 100)

# ── Filter ──
filt = gdf[(gdf["magnitude"].between(*mag_range)) & (gdf["depth"] <= depth_max)]
if region != "All":
    filt = filt[filt["region"] == region]

# ── Metrics row ──
c1, c2, c3, c4 = st.columns(4)
c1.metric("Events", len(filt))
c2.metric("Max Mag", f"{filt['magnitude'].max():.1f}" if len(filt) else "N/A")
c3.metric("Avg Depth", f"{filt['depth'].mean():.0f} km" if len(filt) else "N/A")
c4.metric("Regions", filt["region"].nunique() if len(filt) else 0)

# ── Main content: map + chart ──
col_map, col_chart = st.columns([2, 1])
with col_map:
    m = folium.Map(location=[-43.5, 172.6], zoom_start=9)
    for _, r in filt.iterrows():
        folium.CircleMarker([r.geometry.y, r.geometry.x],
            radius=r["magnitude"] * 2, color="red").add_to(m)
    st_folium(m, width=800, height=500)
with col_chart:
    fig = px.histogram(filt, x="magnitude", nbins=20, title="Magnitude Distribution")
    st.plotly_chart(fig, use_container_width=True)\
"""
add_code_textbox(sl, 0.8, 1.4, 12.0, 5.8, code, font_size=10)

add_notes(sl,
    "This is a complete, runnable Streamlit dashboard in under 40 lines of Python.\n"
    "Walk through the structure: set_page_config, load data, sidebar filters,\n"
    "apply filters, metrics row, two-column layout with map and chart.\n"
    "This is the pattern students will implement in the lab.\n"
    "Point out: the entire thing is a linear script. No callbacks, no routes,\n"
    "no HTML templates. This is why Streamlit is so popular for prototyping.")


# ── Slide 17: Case Study — Canterbury Earthquake Explorer ────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Canterbury Earthquake Explorer Dashboard",
              "A realistic spatial dashboard for seismic data exploration")

add_image(sl, os.path.join(FIG_DIR, "L21_earthquake_dashboard.png"), 0.3, 1.3, width=12.5)

add_notes(sl,
    "Show the mockup of a Canterbury earthquake explorer dashboard.\n"
    "This is what students will build in the Module 6 lab.\n"
    "Key features: interactive map with earthquake locations sized/coloured by\n"
    "magnitude and depth, summary statistics panel, timeline of events,\n"
    "sidebar filters for date range, magnitude, and depth.\n"
    "Data source: GeoNet API (earthquakes.geonet.org.nz).\n"
    "This connects Module 6 back to Module 2 (cloud/API access) and Module 1\n"
    "(map generation).")


# ── Slide 18: Deployment — Streamlit Community Cloud ──────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Deployment: Streamlit Community Cloud",
              "Free hosting for public Streamlit apps via GitHub integration")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Deployment steps:", font_size=20, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Push your app to a public GitHub repository",
         font_size=17, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Include a requirements.txt with dependencies:",
         font_size=17, color="#555555")

code_req = """\
streamlit
geopandas
folium
streamlit-folium
plotly
pandas\
"""
add_code_textbox(sl, 1.0, 3.4, 4.5, 2.2, code_req, font_size=12)

add_para(tf, "", font_size=4)
add_para(tf, "3.  Go to share.streamlit.io and connect your GitHub account",
         font_size=17, color="#555555")
add_para(tf, "4.  Select repository, branch, and main file (app.py)",
         font_size=17, color="#555555")
add_para(tf, "5.  Click Deploy — live URL in ~2 minutes!",
         font_size=17, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "What you get (free tier):", font_size=17, bold=True, color="#2d6a4f")
add_para(tf2, "  - Public URL: your-app.streamlit.app", font_size=16, color="#555555")
add_para(tf2, "  - Auto-deploys on git push", font_size=16, color="#555555")
add_para(tf2, "  - 1 GB RAM, shared CPU", font_size=16, color="#555555")
add_para(tf2, "  - Sleeps after inactivity (wakes on visit)", font_size=16, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Limitations:", font_size=17, bold=True, color=RED)
add_para(tf2, "  - Public repos only (free tier)", font_size=16, color="#555555")
add_para(tf2, "  - Limited compute resources", font_size=16, color="#555555")
add_para(tf2, "  - No persistent database (use APIs or cloud storage)",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Alternatives: Heroku, AWS, Azure, Google Cloud Run, Docker",
         font_size=16, color="#888888")
add_para(tf2, "", font_size=8)
add_para(tf2, "For this course: Streamlit Community Cloud is sufficient and free.",
         font_size=17, bold=True, color=BLUE)

add_notes(sl,
    "Deployment is the final step that makes the dashboard useful to stakeholders.\n"
    "Streamlit Community Cloud is the simplest deployment option.\n"
    "Walk through the steps: GitHub repo -> requirements.txt -> deploy.\n"
    "Emphasise: requirements.txt must list ALL dependencies. Common mistake:\n"
    "forgetting geopandas or streamlit-folium.\n"
    "The free tier is sufficient for coursework and small research projects.\n"
    "For production use, consider Streamlit for Teams or cloud hosting.")


# ── Slide 19: NZ Context ─────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Spatial Dashboards in NZ Context",
              "Government, research, and community examples from Aotearoa")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Government dashboards:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "  LINZ Data Service — interactive data discovery and download",
         font_size=16, color="#555555")
add_para(tf, "  Stats NZ Geographic Data Portal — census and statistical areas",
         font_size=16, color="#555555")
add_para(tf, "  GeoNet Earthquake Dashboard — real-time seismic monitoring",
         font_size=16, color="#555555")
add_para(tf, "  NIWA Climate Data Explorer — station data and trends",
         font_size=16, color="#555555")
add_para(tf, "  Environment Canterbury map viewer — land use, water, hazards",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Research examples:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "  QuakeCoRE — earthquake scenario visualisation tools",
         font_size=16, color="#555555")
add_para(tf, "  MBIE Building Research — seismic risk dashboards",
         font_size=16, color="#555555")
add_para(tf, "  University research portals — interactive thesis results",
         font_size=16, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Why dashboards matter for NZ:", font_size=18, bold=True, color=RED)
add_para(tf2, "", font_size=6)
add_para(tf2, "  Te Tiriti obligations: making environmental data accessible "
              "to iwi and communities",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "  Natural hazards: NZ faces earthquakes, floods, volcanic risk — "
              "dashboards enable real-time monitoring and response",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "  Open government data: NZ has strong open data policies — "
              "dashboards make this data usable",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=4)
add_para(tf2, "  Small population, distributed geography: web-based tools "
              "enable access regardless of location",
         font_size=16, color="#555555")
add_para(tf2, "", font_size=8)
add_para(tf2, "Your capstone project could be a spatial dashboard for a real "
              "NZ stakeholder!",
         font_size=17, bold=True, color=BLUE)

add_notes(sl,
    "Connect the technical skills to NZ-specific applications.\n"
    "GeoNet is an excellent example — students already use their API data.\n"
    "LINZ Data Service and Stats NZ show government commitment to open spatial data.\n"
    "Emphasise Te Tiriti obligations: making environmental data accessible to\n"
    "iwi and community groups is both a technical and ethical imperative.\n"
    "Encourage students to think about their capstone project as a real dashboard\n"
    "that could serve a NZ stakeholder: regional council, DOC, iwi group, etc.")


# ── Slide 20: Summary ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_title_bar(sl, "Summary: Spatial Dashboards with Streamlit")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Key takeaways:", font_size=22, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Dashboards bridge the gap between notebook analysis and "
             "stakeholder delivery",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Streamlit is the fastest path from Python script to interactive web app "
             "— pure Python, no frontend code needed",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  streamlit-folium embeds full Leaflet maps with markers, choropleths, "
             "and click interaction",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Plotly charts provide interactive visualisations (hover, zoom, select) "
             "via st.plotly_chart",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5.  Sidebar widgets (slider, selectbox, date_input) filter data reactively "
             "— no callbacks required",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "6.  Streamlit Community Cloud provides free deployment with "
             "GitHub integration",
         font_size=18, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Next: L22 — Building Spatial Web Applications (multi-page, caching, "
             "external data, session state, testing)",
         font_size=18, bold=True, color=BLUE)

add_notes(sl,
    "Recap the six key points. Emphasise the progression:\n"
    "- Module 1-5: build analysis capability in Python + Jupyter.\n"
    "- Module 6: deliver that analysis as interactive tools for non-coders.\n"
    "Next lecture extends this to multi-page apps, performance optimisation\n"
    "with caching, external data connections, and deployment best practices.\n"
    "Remind students: the lab for this week is building the earthquake dashboard.\n"
    "They should start with the basic template and add features progressively.")


# ── Slide 21: Lab Preview ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "LAB PREVIEW", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.0,
            "Lab 11: Building a Spatial Dashboard",
            font_size=36, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)

tf = add_rich_textbox(sl, 0.8, 3.0, 11.5, 4.0)
add_para(tf, "Tasks:", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "1.  Set up a Streamlit project with requirements.txt and app.py",
         font_size=17, color="#cccccc")
add_para(tf, "2.  Load Canterbury earthquake data from GeoNet API into a GeoDataFrame",
         font_size=17, color="#cccccc")
add_para(tf, "3.  Create sidebar filters: region selectbox, magnitude slider, date range",
         font_size=17, color="#cccccc")
add_para(tf, "4.  Display filtered events on a Folium map with styled CircleMarkers",
         font_size=17, color="#cccccc")
add_para(tf, "5.  Add a Plotly histogram showing magnitude distribution",
         font_size=17, color="#cccccc")
add_para(tf, "6.  Add metric cards showing event count, max magnitude, average depth",
         font_size=17, color="#cccccc")
add_para(tf, "7.  Deploy to Streamlit Community Cloud (optional bonus)",
         font_size=17, color="#cccccc")
add_para(tf, "", font_size=8)
add_para(tf, "600-level extension: Add a second tab with a time series chart and "
             "data export functionality",
         font_size=16, color="#aabbc8")

add_notes(sl,
    "Lab 11 is a hands-on build of the earthquake dashboard from this lecture.\n"
    "Students should have Streamlit installed: pip install streamlit streamlit-folium plotly.\n"
    "The GeoNet API endpoint for Canterbury earthquakes was covered in Module 2.\n"
    "The lab notebook provides a starter template with the basic structure.\n"
    "400-level students complete tasks 1-6. 600-level students also add the\n"
    "time series tab and data export button (st.download_button).\n"
    "Deployment to Streamlit Community Cloud is a bonus — requires a GitHub account.")


# ════════════════════════════════════════════════════════════════════════════
# SAVE
# ════════════════════════════════════════════════════════════════════════════

out_path = os.path.join(SCRIPT_DIR, "L21_Streamlit_Dashboards.pptx")
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
