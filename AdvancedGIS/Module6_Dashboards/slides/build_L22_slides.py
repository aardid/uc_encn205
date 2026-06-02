"""
Build Lecture 22: Building Spatial Web Applications
Advanced GIS Module — Spatial Dashboards & Web Applications (400/600-level)

Generates:
  - Figures as PNG in slides/figures/L22_*.png
  - PowerPoint: slides/L22_Spatial_Web_Apps.pptx (~20 slides)

Prerequisites: Students have completed M1-M5, L21 (Streamlit dashboards).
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

def fig_multipage_architecture():
    """Diagram showing multi-page Streamlit app structure with navigation."""
    fig, ax = plt.subplots(figsize=(14, 7))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 7)
    ax.axis("off")

    ax.text(7, 6.7, "Multi-Page Streamlit App Architecture",
            ha="center", va="center", fontsize=18, fontweight="bold", color=BLUE)

    # Main app entry point
    entry = FancyBboxPatch((5.5, 5.2), 3.0, 1.0,
                           boxstyle="round,pad=0.12", facecolor=BLUE, alpha=0.95,
                           edgecolor="white", linewidth=2)
    ax.add_patch(entry)
    ax.text(7, 5.7, "app.py\n(Entry Point)", ha="center", va="center",
            fontsize=12, fontweight="bold", color="white")

    # Navigation bar
    nav = FancyBboxPatch((2.0, 3.8), 10.0, 0.8,
                         boxstyle="round,pad=0.1", facecolor="#f0f2f6",
                         edgecolor=TEAL, linewidth=2)
    ax.add_patch(nav)
    ax.text(7, 4.2, "st.navigation()  /  Sidebar Navigation", ha="center", va="center",
            fontsize=11, fontweight="bold", color=TEAL)

    # Arrow from entry to nav
    ax.annotate("", xy=(7, 4.7), xytext=(7, 5.2),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.5))

    # Page modules
    pages = [
        (1.5, 2.0, "pages/\n1_Map.py", TEAL,
         "Folium map\nLayer controls\nMarker clicks"),
        (4.3, 2.0, "pages/\n2_Data.py", "#e85d04",
         "Data table\nFiltering\nDownload CSV"),
        (7.0, 2.0, "pages/\n3_Analysis.py", "#6f42c1",
         "Charts\nStatistics\nTime series"),
        (9.7, 2.0, "pages/\n4_About.py", "#2d6a4f",
         "Documentation\nData sources\nContact info"),
        (12.4, 2.0, "pages/\n5_Settings.py", "#555555",
         "User prefs\nTheme toggle\nExport config"),
    ]

    for x, y, label, color, desc in pages:
        box = FancyBboxPatch((x - 1.2, y - 0.7), 2.4, 1.4,
                             boxstyle="round,pad=0.1", facecolor=color, alpha=0.9,
                             edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.15, label, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white", family="monospace")
        ax.text(x, y - 1.2, desc, ha="center", va="top", fontsize=8, color="#555555")

        # Arrow from nav to page
        ax.annotate("", xy=(x, 2.7), xytext=(x, 3.8),
                    arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1.5))

    # Shared state box
    state = FancyBboxPatch((3.5, -0.3), 7.0, 0.8,
                           boxstyle="round,pad=0.1", facecolor="#fff3cd",
                           edgecolor="#ffc107", linewidth=1.5)
    ax.add_patch(state)
    ax.text(7, 0.1, "st.session_state  —  Shared data across all pages",
            ha="center", va="center", fontsize=10, fontweight="bold", color="#856404")

    # Directory structure annotation
    dir_text = (
        "my_app/\n"
        "  app.py\n"
        "  pages/\n"
        "    1_Map.py\n"
        "    2_Data.py\n"
        "    3_Analysis.py\n"
        "  data/\n"
        "  requirements.txt"
    )
    ax.text(13.5, 5.5, dir_text, ha="right", va="top", fontsize=9,
            family="monospace", color="#555555",
            bbox=dict(boxstyle="round,pad=0.3", facecolor="#f8f9fa",
                      edgecolor="#dddddd", linewidth=1))

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L22_multipage_architecture.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_caching_flow():
    """Flowchart: request -> cache check -> compute or return cached result."""
    fig, ax = plt.subplots(figsize=(12, 7))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 7)
    ax.axis("off")

    ax.text(6, 6.7, "Streamlit Caching: @st.cache_data Flow",
            ha="center", va="center", fontsize=16, fontweight="bold", color=BLUE)

    # Nodes
    nodes = [
        (6, 5.8, "Function Called\nwith arguments", BLUE, "rect"),
        (6, 4.5, "Cache\nHit?", "#e85d04", "diamond"),
        (3, 3.0, "Execute Function\n(expensive!)", RED, "rect"),
        (9, 3.0, "Return Cached\nResult", "#2d6a4f", "rect"),
        (3, 1.5, "Store Result\nin Cache", TEAL, "rect"),
        (6, 0.5, "Return Result\nto App", BLUE, "rect"),
    ]

    for x, y, label, color, shape in nodes:
        if shape == "diamond":
            diamond_size = 0.8
            diamond = plt.Polygon(
                [(x, y + diamond_size), (x + diamond_size * 1.5, y),
                 (x, y - diamond_size), (x - diamond_size * 1.5, y)],
                facecolor=color, edgecolor="white", linewidth=2, alpha=0.9)
            ax.add_patch(diamond)
            ax.text(x, y, label, ha="center", va="center", fontsize=10,
                    fontweight="bold", color="white")
        else:
            box = FancyBboxPatch((x - 1.3, y - 0.4), 2.6, 0.8,
                                 boxstyle="round,pad=0.1", facecolor=color,
                                 alpha=0.9, edgecolor="white", linewidth=2)
            ax.add_patch(box)
            ax.text(x, y, label, ha="center", va="center", fontsize=10,
                    fontweight="bold", color="white")

    # Arrows
    # Entry -> cache check
    ax.annotate("", xy=(6, 5.3), xytext=(6, 5.4),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2))
    # Cache check -> NO (execute)
    ax.annotate("", xy=(3, 3.4), xytext=(4.5, 4.5),
                arrowprops=dict(arrowstyle="-|>", color=RED, lw=2))
    ax.text(3.5, 4.2, "NO", fontsize=11, fontweight="bold", color=RED)
    # Cache check -> YES (return cached)
    ax.annotate("", xy=(9, 3.4), xytext=(7.5, 4.5),
                arrowprops=dict(arrowstyle="-|>", color="#2d6a4f", lw=2))
    ax.text(8.5, 4.2, "YES", fontsize=11, fontweight="bold", color="#2d6a4f")
    # Execute -> store
    ax.annotate("", xy=(3, 1.9), xytext=(3, 2.6),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2))
    # Store -> return
    ax.annotate("", xy=(6, 0.9), xytext=(4.3, 1.5),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2))
    # Cached return -> return
    ax.annotate("", xy=(6, 0.9), xytext=(7.7, 3.0),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2,
                                connectionstyle="arc3,rad=0.3"))

    # Timing annotations
    ax.text(1.0, 3.0, "~5 sec\n(first call)", ha="center", va="center",
            fontsize=10, color=RED,
            bbox=dict(boxstyle="round,pad=0.2", facecolor="#fff5f5",
                      edgecolor=RED, linewidth=1))
    ax.text(11.0, 3.0, "~0.001 sec\n(cached)", ha="center", va="center",
            fontsize=10, color="#2d6a4f",
            bbox=dict(boxstyle="round,pad=0.2", facecolor="#f0fff0",
                      edgecolor="#2d6a4f", linewidth=1))

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L22_caching_flow.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_data_architecture():
    """Diagram: APIs + DB + Files -> Streamlit App -> User."""
    fig, ax = plt.subplots(figsize=(14, 6))
    ax.set_xlim(0, 14)
    ax.set_ylim(0, 6)
    ax.axis("off")

    ax.text(7, 5.7, "Data Architecture: External Sources to Dashboard",
            ha="center", va="center", fontsize=16, fontweight="bold", color=BLUE)

    # Data sources (left column)
    sources = [
        (1.5, 4.3, "REST APIs", TEAL, "GeoNet, LINZ,\nStats NZ, NIWA"),
        (1.5, 2.8, "Databases", "#6f42c1", "PostGIS, SQLite,\nSQL Server"),
        (1.5, 1.3, "File Storage", "#e85d04", "GeoJSON, CSV,\nShapefiles, COGs"),
    ]

    for x, y, label, color, desc in sources:
        box = FancyBboxPatch((x - 1.2, y - 0.5), 2.4, 1.0,
                             boxstyle="round,pad=0.1", facecolor=color,
                             alpha=0.9, edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y + 0.1, label, ha="center", va="center", fontsize=11,
                fontweight="bold", color="white")
        ax.text(x, y - 0.7, desc, ha="center", va="top", fontsize=8, color="#555555")

    # Data layer (middle-left)
    data_layer = FancyBboxPatch((3.8, 0.8), 2.5, 4.0,
                                boxstyle="round,pad=0.15", facecolor="#fff3cd",
                                edgecolor="#ffc107", linewidth=1.5)
    ax.add_patch(data_layer)
    ax.text(5.05, 4.5, "Data Layer", ha="center", va="center", fontsize=11,
            fontweight="bold", color="#856404")
    data_items = ["requests.get()", "sqlalchemy", "geopandas.read_file()",
                  "@st.cache_data", "Error handling"]
    for i, item in enumerate(data_items):
        ax.text(5.05, 3.8 - i * 0.55, item, ha="center", va="center",
                fontsize=9, color="#856404", family="monospace")

    # Arrows: sources -> data layer
    for _, y, _, _, _ in sources:
        ax.annotate("", xy=(3.8, y), xytext=(2.7, y),
                    arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=2))

    # Streamlit App (centre)
    app_box = FancyBboxPatch((7.0, 0.8), 2.8, 4.0,
                             boxstyle="round,pad=0.15", facecolor=BLUE,
                             alpha=0.9, edgecolor="white", linewidth=2)
    ax.add_patch(app_box)
    ax.text(8.4, 4.5, "Streamlit App", ha="center", va="center", fontsize=12,
            fontweight="bold", color="white")
    app_items = ["Multi-page nav", "Sidebar filters", "Folium maps",
                 "Plotly charts", "Session state"]
    for i, item in enumerate(app_items):
        ax.text(8.4, 3.8 - i * 0.55, item, ha="center", va="center",
                fontsize=9, color="#aabbc8")

    # Arrow: data layer -> app
    ax.annotate("", xy=(7.0, 2.8), xytext=(6.3, 2.8),
                arrowprops=dict(arrowstyle="-|>", color="#888888", lw=2.5))

    # Users (right side)
    users = [
        (11.5, 4.0, "Desktop\nBrowser", "#2d6a4f"),
        (11.5, 2.5, "Mobile\nBrowser", "#e85d04"),
        (11.5, 1.0, "Embedded\niframe", "#555555"),
    ]
    for x, y, label, color in users:
        box = FancyBboxPatch((x - 1.0, y - 0.4), 2.0, 0.8,
                             boxstyle="round,pad=0.1", facecolor=color,
                             alpha=0.85, edgecolor="white", linewidth=2)
        ax.add_patch(box)
        ax.text(x, y, label, ha="center", va="center", fontsize=10,
                fontweight="bold", color="white")

    # Arrows: app -> users
    for _, y, _, _ in users:
        ax.annotate("", xy=(10.5, y), xytext=(9.8, 2.8),
                    arrowprops=dict(arrowstyle="-|>", color="#cccccc", lw=1.5,
                                   connectionstyle="arc3,rad=0.15"))

    # Cloud deployment label
    cloud = FancyBboxPatch((6.6, -0.1), 3.6, 0.6,
                           boxstyle="round,pad=0.1", facecolor=TEAL,
                           edgecolor="white", linewidth=1.5)
    ax.add_patch(cloud)
    ax.text(8.4, 0.2, "Streamlit Community Cloud / Docker",
            ha="center", va="center", fontsize=9, fontweight="bold", color="white")

    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L22_data_architecture.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_hazard_dashboard():
    """Mock multi-page Canterbury hazard dashboard with tabs and layers."""
    fig = plt.figure(figsize=(14, 8))

    # Title bar
    ax_title = fig.add_axes([0, 0.92, 1, 0.08])
    ax_title.set_xlim(0, 1)
    ax_title.set_ylim(0, 1)
    ax_title.axis("off")
    title_bg = FancyBboxPatch((0, 0), 1, 1, boxstyle="square",
                              facecolor=BLUE, edgecolor="none")
    ax_title.add_patch(title_bg)
    ax_title.text(0.5, 0.5, "Canterbury Multi-Hazard Dashboard",
                  ha="center", va="center", fontsize=18, fontweight="bold", color="white")

    # Tab bar
    ax_tabs = fig.add_axes([0.02, 0.87, 0.96, 0.05])
    ax_tabs.set_xlim(0, 1)
    ax_tabs.set_ylim(0, 1)
    ax_tabs.axis("off")
    tab_names = ["Earthquake", "Flood", "Landslide", "Combined Risk", "Data"]
    tab_colors = [TEAL, "#2d6a4f", "#e85d04", RED, "#888888"]
    tab_width = 0.18
    for i, (name, tc) in enumerate(zip(tab_names, tab_colors)):
        alpha = 1.0 if i == 0 else 0.4
        tab_bg = FancyBboxPatch((i * 0.2, 0.1), tab_width, 0.8,
                                boxstyle="round,pad=0.05",
                                facecolor=tc, alpha=alpha, edgecolor="white",
                                linewidth=1, transform=ax_tabs.transAxes)
        ax_tabs.add_patch(tab_bg)
        ax_tabs.text(i * 0.2 + tab_width / 2, 0.5, name,
                     ha="center", va="center", fontsize=9,
                     fontweight="bold" if i == 0 else "normal",
                     color="white", transform=ax_tabs.transAxes)

    # Sidebar
    ax_side = fig.add_axes([0.02, 0.05, 0.18, 0.82])
    ax_side.set_xlim(0, 1)
    ax_side.set_ylim(0, 1)
    ax_side.axis("off")
    side_bg = FancyBboxPatch((0, 0), 1, 1, boxstyle="round,pad=0.03",
                             facecolor="#f0f2f6", edgecolor="#dddddd",
                             linewidth=1, transform=ax_side.transAxes)
    ax_side.add_patch(side_bg)
    ax_side.text(0.5, 0.95, "Filters", ha="center", va="top", fontsize=11,
                 fontweight="bold", color=DARK, transform=ax_side.transAxes)

    # Sidebar items
    sidebar_labels = ["Region", "Date Range", "Min Magnitude", "Depth (km)",
                      "Show Faults", "Show Buildings"]
    for i, label in enumerate(sidebar_labels):
        y = 0.85 - i * 0.12
        ax_side.text(0.1, y, label, va="center", fontsize=8, color="#555555",
                     transform=ax_side.transAxes)
        widget = FancyBboxPatch((0.05, y - 0.04), 0.9, 0.06,
                                boxstyle="round,pad=0.02", facecolor="white",
                                edgecolor="#dddddd", linewidth=0.5,
                                transform=ax_side.transAxes)
        ax_side.add_patch(widget)

    # Layer legend
    ax_side.text(0.5, 0.25, "Layers", ha="center", va="center", fontsize=10,
                 fontweight="bold", color=DARK, transform=ax_side.transAxes)
    legend_items = [
        ("Earthquakes", TEAL), ("Active Faults", RED),
        ("Flood Zones", "#2d6a4f"), ("Liquefaction", "#e85d04"),
    ]
    for i, (name, color) in enumerate(legend_items):
        y = 0.18 - i * 0.05
        ax_side.plot(0.1, y, "s", color=color, markersize=6,
                     transform=ax_side.transAxes)
        ax_side.text(0.2, y, name, va="center", fontsize=7, color="#555555",
                     transform=ax_side.transAxes)

    # Main map area
    ax_map = fig.add_axes([0.22, 0.35, 0.55, 0.52])
    np.random.seed(22)
    # Earthquake dots
    n_eq = 80
    eq_lons = np.random.normal(172.5, 0.25, n_eq)
    eq_lats = np.random.normal(-43.5, 0.15, n_eq)
    eq_mags = np.random.exponential(1.2, n_eq) + 2.0
    ax_map.scatter(eq_lons, eq_lats, s=eq_mags**2 * 2, c=TEAL,
                   alpha=0.5, edgecolor="white", linewidth=0.3)

    # Fault lines
    fault_x = [171.8, 172.2, 172.8, 173.2]
    fault_y = [-43.8, -43.4, -43.3, -43.6]
    ax_map.plot(fault_x, fault_y, color=RED, linewidth=2, alpha=0.6, label="Faults")

    # Flood zone (polygon fill)
    flood_x = [172.0, 172.3, 172.6, 172.4, 172.1]
    flood_y = [-43.65, -43.55, -43.6, -43.7, -43.7]
    ax_map.fill(flood_x, flood_y, color="#2d6a4f", alpha=0.15)
    ax_map.plot(flood_x + [flood_x[0]], flood_y + [flood_y[0]],
                color="#2d6a4f", linewidth=1, alpha=0.5)

    ax_map.set_xlim(171.5, 173.3)
    ax_map.set_ylim(-44.0, -43.0)
    ax_map.set_xlabel("Longitude", fontsize=9)
    ax_map.set_ylabel("Latitude", fontsize=9)
    ax_map.set_title("Earthquake View — Canterbury Region", fontsize=11,
                     fontweight="bold", color=DARK)

    # Christchurch marker
    ax_map.plot(172.636, -43.532, "D", color=BLUE, markersize=8, zorder=10)
    ax_map.text(172.636, -43.48, "Christchurch", ha="center", fontsize=8,
                fontweight="bold", color=BLUE)

    # Right panel: stats + chart
    ax_stats = fig.add_axes([0.78, 0.55, 0.2, 0.32])
    ax_stats.axis("off")
    stats_bg = FancyBboxPatch((0, 0), 1, 1, boxstyle="round,pad=0.05",
                              facecolor="white", edgecolor="#e0e0e0",
                              linewidth=1, transform=ax_stats.transAxes)
    ax_stats.add_patch(stats_bg)
    ax_stats.text(0.5, 0.92, "Summary", ha="center", va="center", fontsize=10,
                  fontweight="bold", color=DARK, transform=ax_stats.transAxes)

    stats = [("Events", str(n_eq), TEAL), ("Max Mag", f"{eq_mags.max():.1f}", RED),
             ("Fault Segments", "12", "#e85d04"), ("Flood Zones", "3", "#2d6a4f")]
    for i, (lbl, val, clr) in enumerate(stats):
        y = 0.75 - i * 0.18
        ax_stats.text(0.1, y, lbl, va="center", fontsize=8, color="#888888",
                      transform=ax_stats.transAxes)
        ax_stats.text(0.85, y, val, va="center", ha="right", fontsize=12,
                      fontweight="bold", color=clr, transform=ax_stats.transAxes)

    # Bottom chart
    ax_chart = fig.add_axes([0.22, 0.05, 0.76, 0.27])
    months = np.arange(1, 13)
    eq_monthly = [12, 8, 15, 22, 10, 6, 9, 14, 18, 11, 7, 13]
    flood_monthly = [2, 3, 1, 0, 0, 4, 6, 3, 1, 0, 1, 2]
    width = 0.35
    ax_chart.bar(months - width / 2, eq_monthly, width, color=TEAL,
                 edgecolor="white", label="Earthquakes", alpha=0.8)
    ax_chart.bar(months + width / 2, flood_monthly, width, color="#2d6a4f",
                 edgecolor="white", label="Flood Events", alpha=0.8)
    ax_chart.set_xlabel("Month", fontsize=9)
    ax_chart.set_ylabel("Event Count", fontsize=9)
    ax_chart.set_title("Monthly Hazard Events (2023)", fontsize=10,
                       fontweight="bold", color=DARK)
    ax_chart.legend(fontsize=8)
    ax_chart.spines["top"].set_visible(False)
    ax_chart.spines["right"].set_visible(False)
    ax_chart.set_xticks(months)
    ax_chart.set_xticklabels(["J", "F", "M", "A", "M", "J",
                               "J", "A", "S", "O", "N", "D"])

    plt.savefig(os.path.join(FIG_DIR, "L22_hazard_dashboard.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


def fig_ux_patterns():
    """Good vs bad dashboard UX patterns side by side."""
    fig, axes = plt.subplots(1, 2, figsize=(14, 7))

    for ax, (title, color, border, patterns) in zip(axes, [
        ("Poor UX Patterns", RED, RED, [
            ("Wall of text", "No visual hierarchy, everything same size"),
            ("No filters", "User cannot explore or drill down"),
            ("Tiny map", "Map squeezed into a corner, not primary"),
            ("No loading state", "User unsure if app is working"),
            ("Default colours", "No consistent theme or branding"),
            ("No mobile view", "Dashboard unusable on phones/tablets"),
        ]),
        ("Good UX Patterns", "#2d6a4f", "#2d6a4f", [
            ("Clear hierarchy", "Title > Metrics > Map > Details"),
            ("Sidebar filters", "All controls in consistent location"),
            ("Map dominates", "Spatial data gets largest screen area"),
            ("Loading spinner", "st.spinner() shows computation progress"),
            ("Consistent theme", "Branded colours, fonts, spacing"),
            ("Responsive layout", "st.columns adapts to screen width"),
        ]),
    ]):
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.axis("off")

        # Title
        title_bg = FancyBboxPatch((0.2, 8.5), 9.6, 1.2,
                                  boxstyle="round,pad=0.1", facecolor=color,
                                  edgecolor="white", linewidth=2)
        ax.add_patch(title_bg)
        ax.text(5, 9.1, title, ha="center", va="center", fontsize=16,
                fontweight="bold", color="white")

        # Pattern cards
        for i, (pattern, desc) in enumerate(patterns):
            y = 7.5 - i * 1.3
            card = FancyBboxPatch((0.3, y - 0.4), 9.4, 1.0,
                                  boxstyle="round,pad=0.1", facecolor="#f8f9fa",
                                  edgecolor=border, linewidth=1, alpha=0.5)
            ax.add_patch(card)

            # Icon (X or checkmark)
            icon = "X" if color == RED else "+"
            icon_color = RED if color == RED else "#2d6a4f"
            ax.text(1.0, y + 0.1, icon, ha="center", va="center",
                    fontsize=16, fontweight="bold", color=icon_color)

            ax.text(2.0, y + 0.2, pattern, ha="left", va="center",
                    fontsize=12, fontweight="bold", color=DARK)
            ax.text(2.0, y - 0.15, desc, ha="left", va="center",
                    fontsize=10, color="#666666")

    fig.suptitle("Dashboard UX: Common Patterns to Follow and Avoid",
                 fontsize=16, fontweight="bold", color=BLUE, y=1.01)
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, "L22_ux_patterns.png"), dpi=200,
                bbox_inches="tight", facecolor="white")
    plt.close()


# Generate all figures
print("Generating L22 figures...")
fig_multipage_architecture()
print("  L22_multipage_architecture.png")
fig_caching_flow()
print("  L22_caching_flow.png")
fig_data_architecture()
print("  L22_data_architecture.png")
fig_hazard_dashboard()
print("  L22_hazard_dashboard.png")
fig_ux_patterns()
print("  L22_ux_patterns.png")
print("All L22 figures generated.\n")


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
            "Building Spatial\nWeb Applications",
            font_size=44, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 3.4, 11.5, 1.0,
            "L22 — Multi-Page Apps, Caching, External Data, and Production Patterns",
            font_size=28, color=TEAL, alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 5.0, 11.5, 0.5,
            "University of Canterbury  |  Te Whare Wananga o Waitaha",
            font_size=14, color="#667788")
add_textbox(sl, 0.8, 5.6, 11.5, 0.5,
            "400/600-level  |  Prerequisites: Modules 1-5, L21",
            font_size=14, color="#667788")
add_notes(sl,
    "Welcome to Lecture 22, the second and final lecture in Module 6.\n"
    "Last time we built a single-page Streamlit dashboard with map, chart, and filters.\n"
    "Today we scale up: multi-page apps, caching for performance, connecting to\n"
    "external data sources, session state, and production-ready patterns.\n"
    "This lecture takes you from prototype to a deployable spatial web application.\n"
    "The skills here directly support the capstone project.")


# ── Slide 2: Learning Objectives ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Learning Objectives")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.0)
add_para(tf, "By the end of this lecture, you will be able to:", font_size=20, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Structure a multi-page Streamlit application using the pages/ folder "
             "convention and st.navigation for coherent spatial apps",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  Apply @st.cache_data and @st.cache_resource to optimise performance "
             "when loading shapefiles, making API calls, or computing spatial joins",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  Connect a Streamlit app to external data sources (REST APIs, databases, "
             "cloud storage) with robust error handling",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  Use st.session_state for cross-page data sharing and implement UX "
             "best practices including consistent theming and responsive layout",
         font_size=18, color="#555555")
add_notes(sl,
    "Four objectives at Bloom's Apply and Analyse levels:\n"
    "1. Structure (Apply L3) — organise multi-page apps.\n"
    "2. Apply (Apply L3) — use caching decorators for performance.\n"
    "3. Connect (Apply L3) — integrate external data sources.\n"
    "4. Use (Apply/Analyse L3-L4) — session state and UX patterns.\n"
    "These build directly on L21 and prepare students for the capstone project\n"
    "where they will build a complete spatial web application.")


# ── Slide 3: From Dashboard to Web App ───────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "From Dashboard to Web App: What Changes at Scale?",
              "Moving beyond a single-page prototype")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Single-page dashboard (L21):", font_size=18, bold=True, color=TEAL)
add_para(tf, "", font_size=4)
add_para(tf, "  - One file: app.py", font_size=16, color="#555555")
add_para(tf, "  - Everything on one screen", font_size=16, color="#555555")
add_para(tf, "  - Data loaded fresh each re-run", font_size=16, color="#555555")
add_para(tf, "  - Single user perspective", font_size=16, color="#555555")
add_para(tf, "  - Good for prototypes and demos", font_size=16, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "Multi-page web application (L22):", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "  - Multiple files: pages/ folder", font_size=16, color="#555555")
add_para(tf, "  - Navigation between views", font_size=16, color="#555555")
add_para(tf, "  - Cached data for performance", font_size=16, color="#555555")
add_para(tf, "  - Session state for user context", font_size=16, color="#555555")
add_para(tf, "  - External data connections", font_size=16, color="#555555")
add_para(tf, "  - Error handling and loading states", font_size=16, color="#555555")
add_para(tf, "  - Ready for deployment and real users", font_size=16, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "New challenges at scale:", font_size=18, bold=True, color=RED)
add_para(tf2, "", font_size=6)
add_para(tf2, "Performance", font_size=17, bold=True, color=DARK)
add_para(tf2, "Loading a 50 MB shapefile on every widget click is unacceptable. "
              "Solution: caching.",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "State management", font_size=17, bold=True, color=DARK)
add_para(tf2, "User selects a region on the Map page — the Analysis page needs to "
              "know which region. Solution: session state.",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "Data freshness", font_size=17, bold=True, color=DARK)
add_para(tf2, "Dashboard needs live earthquake data, not a stale CSV. "
              "Solution: API connections with cache TTL.",
         font_size=15, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "User experience", font_size=17, bold=True, color=DARK)
add_para(tf2, "Non-technical users need loading indicators, error messages, "
              "and mobile-friendly layout. Solution: UX patterns.",
         font_size=15, color="#555555")

add_notes(sl,
    "Frame this as a natural progression from L21. The single-page dashboard is a\n"
    "great prototype, but real-world applications need more structure.\n"
    "Walk through each challenge and its solution — these are the topics for today.\n"
    "The goal is not to learn a new framework, but to scale up the same Streamlit\n"
    "skills from L21 into production-ready patterns.\n"
    "Ask students: 'What would happen if your earthquake dashboard loaded 10 years\n"
    "of GeoNet data on every click?' — this motivates caching.")


# ── Slide 4: Multi-Page Streamlit ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Multi-Page Streamlit: Organising Your App",
              "The pages/ folder convention and st.navigation")

add_image(sl, os.path.join(FIG_DIR, "L22_multipage_architecture.png"), 0.5, 1.3, width=12.3)

tf = add_rich_textbox(sl, 0.8, 5.8, 11.5, 1.2)
add_para(tf, "Each .py file in pages/ becomes a navigable page. "
             "Filenames control order: 1_Map.py, 2_Data.py, 3_Analysis.py.",
         font_size=17, bold=True, color=BLUE)

add_notes(sl,
    "Streamlit supports multi-page apps natively via the pages/ folder convention.\n"
    "Each Python file in the pages/ directory becomes a page in the sidebar nav.\n"
    "File naming controls order: prefix with numbers (1_, 2_, 3_).\n"
    "Underscores in filenames become spaces in the sidebar: 1_Map.py -> Map.\n"
    "The new st.navigation() API gives more control over page registration.\n"
    "All pages share the same Python process and can communicate via session_state.\n"
    "This is the recommended pattern for apps with more than 2-3 views.")


# ── Slide 5: Code — Multi-Page Structure ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Multi-Page App Structure",
              "Entry point and page registration with st.navigation")

code_main = """\
# app.py — Entry point
import streamlit as st

st.set_page_config(
    page_title="Canterbury Hazard Dashboard",
    page_icon="🌍",
    layout="wide"
)

# Define pages
map_page = st.Page("pages/1_Map.py", title="Map View", icon="🗺")
data_page = st.Page("pages/2_Data.py", title="Data Table", icon="📊")
analysis_page = st.Page("pages/3_Analysis.py", title="Analysis", icon="📈")
about_page = st.Page("pages/4_About.py", title="About", icon="ℹ")

# Navigation
pg = st.navigation([map_page, data_page, analysis_page, about_page])
pg.run()\
"""
add_code_textbox(sl, 0.8, 1.4, 6.0, 4.5, code_main, font_size=12)

code_page = """\
# pages/1_Map.py
import streamlit as st
import folium
from streamlit_folium import st_folium

st.header("Earthquake Map")

# Access shared data from session state
gdf = st.session_state.get("earthquake_data")
if gdf is None:
    st.warning("No data loaded. Go to Data page first.")
    st.stop()

# Build and display map
m = folium.Map(location=[-43.5, 172.6], zoom_start=10)
for _, row in gdf.iterrows():
    folium.CircleMarker(
        [row.geometry.y, row.geometry.x],
        radius=row["magnitude"] * 2,
        color="red", fill=True
    ).add_to(m)

st_folium(m, width=900, height=600)\
"""
add_code_textbox(sl, 7.2, 1.4, 5.8, 5.5, code_page, font_size=11)

add_notes(sl,
    "Show both files: app.py is the entry point that registers pages.\n"
    "st.Page() takes a file path and optional title/icon.\n"
    "st.navigation() creates the sidebar navigation and returns the selected page.\n"
    "pg.run() executes the selected page's script.\n"
    "Each page file is a standalone Streamlit script — it can use any st.* function.\n"
    "Pages communicate via st.session_state (covered later in this lecture).\n"
    "Note the st.stop() pattern: if required data is missing, show a warning and halt.")


# ── Slide 6: Performance — Caching ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Performance: @st.cache_data for Expensive Operations",
              "Avoiding redundant computation on every widget change")

add_image(sl, os.path.join(FIG_DIR, "L22_caching_flow.png"), 0.3, 1.2, width=6.5)

tf = add_rich_textbox(sl, 7.2, 1.4, 5.5, 5.5)
add_para(tf, "Two caching decorators:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "@st.cache_data", font_size=16, bold=True, color=TEAL, font_name="Consolas")
add_para(tf, "For data that can be serialised: DataFrames, GeoDataFrames, "
             "JSON responses, computed arrays. Each caller gets a copy.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "@st.cache_resource", font_size=16, bold=True, color="#6f42c1",
         font_name="Consolas")
add_para(tf, "For shared resources: database connections, ML models, "
             "large files. All callers share one instance.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Cache invalidation:", font_size=16, bold=True, color=RED)
add_para(tf, "  - Same function + same arguments = cache hit",
         font_size=14, color="#555555")
add_para(tf, "  - Different arguments = cache miss (new entry)",
         font_size=14, color="#555555")
add_para(tf, "  - ttl=3600 sets a time-to-live (seconds)",
         font_size=14, color="#555555")
add_para(tf, "  - st.cache_data.clear() forces refresh",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Rule of thumb: cache anything that takes >0.5 seconds.",
         font_size=16, bold=True, color=BLUE)

add_notes(sl,
    "Caching is the single most important performance technique in Streamlit.\n"
    "Without it, loading a shapefile or calling an API happens on EVERY re-run.\n"
    "@st.cache_data serialises the return value — safe for DataFrames, dicts, etc.\n"
    "@st.cache_resource keeps one shared instance — use for DB connections, ML models.\n"
    "The cache is keyed by function name + argument values. Same args = cache hit.\n"
    "ttl (time to live) is critical for API data: ttl=3600 means re-fetch after 1 hour.\n"
    "Common mistake: caching a function that depends on a global variable (not an argument).\n"
    "The cache does not know about globals — pass all dependencies as arguments.")


# ── Slide 7: Code — Caching Geodata ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Caching Geodata Loading and Spatial Joins",
              "Avoiding 5-second waits on every slider change")

code = """\
import streamlit as st
import geopandas as gpd
import pandas as pd
import requests

@st.cache_data(ttl=3600)  # Re-fetch every hour
def load_earthquake_data():
    """Load Canterbury earthquakes from GeoNet API."""
    url = "https://api.geonet.org.nz/quake?MMI=3"
    resp = requests.get(url, timeout=10)
    resp.raise_for_status()
    quakes = resp.json()["features"]
    gdf = gpd.GeoDataFrame.from_features(quakes, crs="EPSG:4326")
    return gdf

@st.cache_data
def load_regions():
    """Load Canterbury regional boundaries (static file, no TTL needed)."""
    return gpd.read_file("data/canterbury_regions.geojson")

@st.cache_data
def spatial_join(_earthquakes, _regions):
    """Join earthquakes to regions — expensive, so cache it."""
    return gpd.sjoin(_earthquakes, _regions, predicate="within")

# ── Use cached functions ──
gdf = load_earthquake_data()   # Fast after first call!
regions = load_regions()        # Cached permanently
joined = spatial_join(gdf, regions)

st.write(f"Loaded {len(gdf)} earthquakes across {regions['name'].nunique()} regions")\
"""
add_code_textbox(sl, 0.8, 1.4, 8.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 9.2, 1.4, 3.8, 5.5)
add_para(tf, "Key patterns:", font_size=17, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "ttl=3600", font_size=14, bold=True, color=TEAL, font_name="Consolas")
add_para(tf, "Re-fetch API data every hour. Without ttl, data is cached forever.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "No ttl for static files", font_size=14, bold=True, color=TEAL)
add_para(tf, "Local shapefiles do not change — cache permanently.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "Underscore prefix: _arg", font_size=14, bold=True, color=TEAL,
         font_name="Consolas")
add_para(tf, "Arguments starting with _ are not hashed. Use for unhashable objects.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "raise_for_status()", font_size=14, bold=True, color=RED,
         font_name="Consolas")
add_para(tf, "Always check API responses. Raises exception on 4xx/5xx errors.",
         font_size=13, color="#555555")

add_notes(sl,
    "Walk through each cached function and explain the rationale.\n"
    "load_earthquake_data: API call, so use ttl=3600 to refresh periodically.\n"
    "load_regions: local file, no ttl needed — it never changes.\n"
    "spatial_join: expensive operation, cached to avoid re-computing on every re-run.\n"
    "The underscore prefix (_earthquakes, _regions) tells Streamlit not to hash\n"
    "these arguments — useful for GeoDataFrames which are expensive to hash.\n"
    "raise_for_status() is essential: without it, a failed API call returns an\n"
    "empty result silently. Always fail loudly in data loading functions.")


# ── Slide 8: External Data Sources ───────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Connecting to External Data: APIs, Databases, Cloud",
              "Building data pipelines for live spatial dashboards")

add_image(sl, os.path.join(FIG_DIR, "L22_data_architecture.png"), 0.5, 1.3, width=12.3)

add_notes(sl,
    "Show the data architecture diagram: multiple sources feed into the app.\n"
    "REST APIs: GeoNet for earthquakes, LINZ for property data, Stats NZ for census.\n"
    "Databases: PostGIS for spatial queries, SQLite for local persistence.\n"
    "File storage: GeoJSON files, CSVs, Cloud Optimised GeoTIFFs.\n"
    "The data layer handles all connections, caching, and error handling.\n"
    "The Streamlit app consumes clean DataFrames — it does not care about the source.\n"
    "This separation of concerns makes the app maintainable and testable.")


# ── Slide 9: Code — Fetching GeoJSON from API ────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Fetching GeoJSON from an API Endpoint",
              "Real-time data from GeoNet with error handling")

code = """\
import streamlit as st
import requests
import geopandas as gpd
from shapely.geometry import Point

@st.cache_data(ttl=600)  # Refresh every 10 minutes
def fetch_geonet_quakes(min_mmi=3, days=30):
    """Fetch recent earthquakes from GeoNet API."""
    url = f"https://api.geonet.org.nz/quake?MMI={min_mmi}"

    try:
        resp = requests.get(url, timeout=15)
        resp.raise_for_status()
    except requests.RequestException as e:
        st.error(f"Failed to fetch data: {e}")
        return gpd.GeoDataFrame()  # Return empty GeoDataFrame

    data = resp.json()
    features = data.get("features", [])
    if not features:
        st.warning("No earthquakes found for the given parameters.")
        return gpd.GeoDataFrame()

    # Parse to GeoDataFrame
    gdf = gpd.GeoDataFrame.from_features(features, crs="EPSG:4326")
    gdf["time"] = pd.to_datetime(gdf["time"])
    gdf["magnitude"] = gdf["magnitude"].astype(float)
    gdf["depth"] = gdf["depth"].astype(float)

    return gdf

# Usage
with st.spinner("Loading earthquake data from GeoNet..."):
    earthquakes = fetch_geonet_quakes(min_mmi=3)

if not earthquakes.empty:
    st.success(f"Loaded {len(earthquakes)} earthquakes")
else:
    st.stop()\
"""
add_code_textbox(sl, 0.8, 1.4, 8.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 9.2, 1.4, 3.8, 5.5)
add_para(tf, "Error handling patterns:", font_size=16, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "try/except", font_size=14, bold=True, color=TEAL)
add_para(tf, "Catch network errors, timeouts, JSON parse failures.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "st.error()", font_size=14, bold=True, color=RED, font_name="Consolas")
add_para(tf, "Show red error banner to the user.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "st.warning()", font_size=14, bold=True, color="#e85d04",
         font_name="Consolas")
add_para(tf, "Show yellow warning for non-fatal issues.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "st.spinner()", font_size=14, bold=True, color=TEAL, font_name="Consolas")
add_para(tf, "Show loading animation during slow operations.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "st.stop()", font_size=14, bold=True, color="#555555", font_name="Consolas")
add_para(tf, "Halt execution if required data is missing.",
         font_size=13, color="#555555")

add_notes(sl,
    "Error handling is critical for production apps. Students often skip this.\n"
    "Without try/except, a network timeout crashes the entire dashboard.\n"
    "The pattern: try to fetch data, catch exceptions, show user-friendly error.\n"
    "Return an empty GeoDataFrame on failure so the rest of the app can handle it.\n"
    "st.spinner shows a loading animation — important for UX when API calls take time.\n"
    "st.stop() halts the script if we cannot proceed (e.g., no data available).\n"
    "ttl=600 means the API is called at most every 10 minutes, even if the user\n"
    "changes widgets rapidly.")


# ── Slide 10: Session State ──────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Session State: Cross-Page Data Sharing",
              "st.session_state for persistent data across navigation")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "The problem:", font_size=18, bold=True, color=RED)
add_para(tf, "User filters data on the Map page, then navigates to Analysis. "
             "The filters are lost because each page re-runs independently.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "The solution: st.session_state", font_size=18, bold=True, color=TEAL)
add_para(tf, "A dictionary that persists across re-runs and page navigation "
             "for the same user session.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "What it stores:", font_size=17, bold=True, color=DARK)
add_para(tf, "  - User selections (current region, date range)",
         font_size=16, color="#555555")
add_para(tf, "  - Loaded data (GeoDataFrame, API responses)",
         font_size=16, color="#555555")
add_para(tf, "  - Computation results (filtered data, statistics)",
         font_size=16, color="#555555")
add_para(tf, "  - UI state (which tab was active, zoom level)",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Scope: per-user, per-browser-tab. Not shared between users.",
         font_size=16, bold=True, color=BLUE)

code = """\
# Store data in session state
if "earthquake_data" not in st.session_state:
    st.session_state.earthquake_data = load_data()

# Store user selection
st.session_state.selected_region = st.selectbox(
    "Region",
    regions,
    key="region_selector"  # Unique key for this widget
)

# Access from another page
region = st.session_state.get("selected_region", "All")
gdf = st.session_state.get("earthquake_data")

# Clear specific state
if st.button("Reset Filters"):
    del st.session_state["selected_region"]\
"""
add_code_textbox(sl, 6.8, 1.4, 6.0, 5.5, code, font_size=11)

add_notes(sl,
    "Session state is essential for multi-page apps. Without it, navigating\n"
    "between pages loses all context.\n"
    "The 'if key not in st.session_state' pattern prevents re-loading on every re-run.\n"
    "Widget key= parameter connects the widget to a specific session state entry.\n"
    "st.session_state.get() with a default value is safer than direct access.\n"
    "Each user gets their own session state — no data leaks between users.\n"
    "The state persists as long as the browser tab is open and the server is running.")


# ── Slide 11: Layout and UX — Theming ────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Layout & UX: Consistent Headers, Themes, Custom CSS",
              "Making your dashboard look professional")

code = """\
# .streamlit/config.toml — Theme configuration
[theme]
primaryColor = "#00b4d8"
backgroundColor = "#ffffff"
secondaryBackgroundColor = "#f0f2f6"
textColor = "#1a1a2e"
font = "sans serif"\
"""
add_code_textbox(sl, 0.8, 1.4, 5.5, 2.5, code, font_size=12)

code_header = """\
# shared/header.py — Reusable header component
import streamlit as st

def render_header():
    st.markdown(
        \"\"\"
        <div style="background-color:#0f3460; padding:15px; border-radius:8px;">
            <h1 style="color:white; margin:0;">Canterbury Hazard Dashboard</h1>
            <p style="color:#aabbc8; margin:0;">
                Real-time spatial data from GeoNet NZ
            </p>
        </div>
        \"\"\",
        unsafe_allow_html=True
    )
    st.divider()\
"""
add_code_textbox(sl, 0.8, 4.2, 5.5, 3.3, code_header, font_size=11)

tf = add_rich_textbox(sl, 6.8, 1.4, 5.8, 5.5)
add_para(tf, "Professional UX checklist:", font_size=17, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. Consistent header across all pages (reusable component)",
         font_size=15, color="#555555")
add_para(tf, "2. Theme colours matching organisation branding",
         font_size=15, color="#555555")
add_para(tf, "3. Loading spinners for all slow operations",
         font_size=15, color="#555555")
add_para(tf, "4. Error messages that tell users what to do",
         font_size=15, color="#555555")
add_para(tf, "5. st.divider() for visual separation",
         font_size=15, color="#555555")
add_para(tf, "6. st.caption() for data source attribution",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Custom CSS via st.markdown:", font_size=16, bold=True, color=TEAL)
add_para(tf, "Use unsafe_allow_html=True to inject HTML/CSS. "
             "Useful for styled headers, badges, and layout tweaks.",
         font_size=14, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Config file: .streamlit/config.toml", font_size=16, bold=True, color=BLUE)
add_para(tf, "Sets the colour theme for all pages. Deploy this file with your app.",
         font_size=14, color="#555555")

add_notes(sl,
    "Professional dashboards need visual consistency. Two main tools:\n"
    "1. config.toml: sets the global colour theme. primaryColor controls widget accent.\n"
    "2. Custom CSS via st.markdown: for anything the theme does not cover.\n"
    "The reusable header pattern: define render_header() in a shared module,\n"
    "call it at the top of every page. This ensures visual consistency.\n"
    "unsafe_allow_html=True enables raw HTML but use sparingly — it is a security\n"
    "risk with user-supplied data. Only use for static layout elements.\n"
    "st.divider() is a simple horizontal rule for section separation.")


# ── Slide 12: Code — Custom CSS Injection ─────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Custom CSS Injection in Streamlit",
              "Styling beyond the default theme")

code = """\
import streamlit as st

# Hide default Streamlit branding and menu
st.markdown(\"\"\"
<style>
    /* Hide hamburger menu and footer */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}

    /* Custom metric card styling */
    [data-testid="stMetric"] {
        background-color: #f0f2f6;
        border-radius: 8px;
        padding: 15px;
        border-left: 4px solid #00b4d8;
    }

    /* Sidebar styling */
    [data-testid="stSidebar"] {
        background-color: #0f3460;
    }
    [data-testid="stSidebar"] .stMarkdown {
        color: white;
    }

    /* Map container full width */
    iframe {
        width: 100% !important;
    }

    /* Custom button styling */
    .stButton > button {
        background-color: #00b4d8;
        color: white;
        border: none;
        border-radius: 8px;
        padding: 10px 24px;
    }
    .stButton > button:hover {
        background-color: #0f3460;
    }
</style>
\"\"\", unsafe_allow_html=True)\
"""
add_code_textbox(sl, 0.8, 1.4, 8.0, 5.8, code, font_size=11)

tf = add_rich_textbox(sl, 9.2, 1.4, 3.8, 5.5)
add_para(tf, "Common CSS targets:", font_size=16, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "#MainMenu — hamburger menu", font_size=13, color="#555555",
         font_name="Consolas")
add_para(tf, "footer — 'Made with Streamlit'", font_size=13, color="#555555",
         font_name="Consolas")
add_para(tf, "[data-testid='stMetric']", font_size=13, color="#555555",
         font_name="Consolas")
add_para(tf, "[data-testid='stSidebar']", font_size=13, color="#555555",
         font_name="Consolas")
add_para(tf, ".stButton > button", font_size=13, color="#555555", font_name="Consolas")
add_para(tf, "", font_size=8)
add_para(tf, "Caution:", font_size=16, bold=True, color=RED)
add_para(tf, "Streamlit's internal class names can change between versions. "
             "CSS customisation may break on updates.",
         font_size=13, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Best practice:", font_size=16, bold=True, color="#2d6a4f")
add_para(tf, "Use data-testid selectors (more stable than class names). "
             "Keep CSS minimal — prefer config.toml for colours.",
         font_size=13, color="#555555")

add_notes(sl,
    "CSS injection gives fine-grained control over appearance.\n"
    "Hiding the hamburger menu and footer makes the app look more professional.\n"
    "data-testid selectors are more stable than class names across versions.\n"
    "Warn students: this is fragile. Streamlit updates can change internal structure.\n"
    "Best practice: use config.toml for theme colours, CSS only for layout tweaks.\n"
    "The sidebar dark theme is popular for spatial dashboards — it matches map\n"
    "tile backgrounds and reduces visual competition with the map content.")


# ── Slide 13: Responsive Design ──────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Responsive Design: Mobile vs Desktop",
              "Handling different screen sizes in Streamlit apps")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Streamlit's responsive behaviour:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "- st.columns() stacks vertically on narrow screens",
         font_size=16, color="#555555")
add_para(tf, "- Sidebar collapses to hamburger on mobile", font_size=16, color="#555555")
add_para(tf, "- st.dataframe() adds horizontal scrolling", font_size=16, color="#555555")
add_para(tf, "- Charts resize with use_container_width=True", font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Best practices for spatial apps:", font_size=18, bold=True, color=BLUE)
add_para(tf, "", font_size=4)
add_para(tf, "1. Use layout='wide' in set_page_config for map-heavy apps",
         font_size=16, color="#555555")
add_para(tf, "2. Set map width/height as percentages, not fixed pixels",
         font_size=16, color="#555555")
add_para(tf, "3. Put filters in sidebar (auto-collapses on mobile)",
         font_size=16, color="#555555")
add_para(tf, "4. Test at 1920px (desktop) and 375px (phone) widths",
         font_size=16, color="#555555")
add_para(tf, "5. Use st.tabs instead of st.columns for mobile-critical content",
         font_size=16, color="#555555")

code = """\
# Responsive map sizing
import streamlit as st
from streamlit_folium import st_folium

# Map fills available width
st_folium(
    m,
    use_container_width=True,  # Responsive width
    height=500,                # Fixed height
    returned_objects=[]
)

# Responsive Plotly chart
st.plotly_chart(fig, use_container_width=True)\
"""
add_code_textbox(sl, 6.8, 1.4, 6.0, 4.5, code, font_size=12)

add_notes(sl,
    "Responsive design is often overlooked but matters for field use.\n"
    "Stakeholders may check your dashboard on a phone or tablet.\n"
    "Streamlit handles some responsiveness automatically (column stacking).\n"
    "use_container_width=True is the key parameter for responsive charts/maps.\n"
    "For Folium maps, use_container_width=True was added in recent streamlit-folium.\n"
    "Test your dashboard at different screen sizes using browser dev tools.\n"
    "Sidebar is the right place for filters because it auto-collapses on mobile.")


# ── Slide 14: Data Management ────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Data Management: Large Files, Chunking, Lazy Loading",
              "Strategies for handling big spatial datasets")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Challenge: spatial data can be large", font_size=18, bold=True, color=RED)
add_para(tf, "", font_size=6)
add_para(tf, "A national building footprint dataset might be 500 MB. "
             "Loading it all into memory on app startup is impractical.",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Strategies:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=4)
add_para(tf, "1. Filter before loading", font_size=16, bold=True, color="#2d6a4f")
add_para(tf, "   Use bbox or SQL WHERE clause to load only relevant features",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2. Simplify geometries", font_size=16, bold=True, color="#2d6a4f")
add_para(tf, "   gdf.simplify(tolerance=100) for display-only layers",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3. Use vector tiles or WMS for basemaps", font_size=16, bold=True,
         color="#2d6a4f")
add_para(tf, "   Let the tile server handle rendering — just display the tiles",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4. Aggregate for overview, detail on demand", font_size=16, bold=True,
         color="#2d6a4f")
add_para(tf, "   Show region-level summary, drill down on click",
         font_size=15, color="#555555")

code = """\
@st.cache_data
def load_buildings(bbox):
    """Load buildings within bounding box only."""
    return gpd.read_file(
        "buildings.gpkg",
        bbox=bbox  # Only read features in this bbox
    )

@st.cache_data
def simplify_for_display(_gdf, tolerance=50):
    """Simplify geometries for faster map rendering."""
    simplified = _gdf.copy()
    simplified["geometry"] = simplified.simplify(tolerance)
    return simplified\
"""
add_code_textbox(sl, 6.8, 1.4, 6.0, 4.8, code, font_size=11)

add_notes(sl,
    "Data management is crucial for responsive spatial dashboards.\n"
    "gpd.read_file with bbox= loads only features within a bounding box.\n"
    "This can reduce load times from 30 seconds to under 1 second.\n"
    "Geometry simplification removes detail unnecessary for screen display.\n"
    "Vector tiles (e.g., from LINZ or Mapbox) offload rendering to the server.\n"
    "The aggregate-then-detail pattern: show region-level on first load,\n"
    "then load individual features when the user clicks/zooms.\n"
    "For the capstone project, students should consider data volume early.")


# ── Slide 15: Map Controls ───────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Map Controls: Layer Toggles, Legends, Synchronized Views",
              "Advanced map interaction patterns for spatial dashboards")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Layer management in dashboards:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "Users need to control which data layers are visible on the map. "
             "Two approaches:",
         font_size=16, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "1. Folium LayerControl (built-in)", font_size=16, bold=True, color=TEAL)
add_para(tf, "   Add layers to FeatureGroups, add LayerControl to map. "
             "Toggle in the map itself.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=6)
add_para(tf, "2. Streamlit checkboxes (sidebar)", font_size=16, bold=True, color=TEAL)
add_para(tf, "   Use st.checkbox to control which layers are added to the map. "
             "More flexible but triggers re-run.",
         font_size=15, color="#555555")
add_para(tf, "", font_size=8)
add_para(tf, "Legend management:", font_size=17, bold=True, color=DARK)
add_para(tf, "  - Folium: use branca.colormap for continuous legends",
         font_size=15, color="#555555")
add_para(tf, "  - Plotly: automatic legends for choropleths",
         font_size=15, color="#555555")
add_para(tf, "  - Custom: HTML legend in sidebar or st.markdown",
         font_size=15, color="#555555")

code = """\
# Layer toggle with checkboxes controlling Folium layers
import streamlit as st
import folium
from streamlit_folium import st_folium

m = folium.Map(location=[-43.5, 172.6], zoom_start=10)

with st.sidebar:
    show_quakes = st.checkbox("Earthquakes", value=True)
    show_faults = st.checkbox("Active Faults", value=True)
    show_flood = st.checkbox("Flood Zones", value=False)

if show_quakes:
    for _, r in quakes.iterrows():
        folium.CircleMarker(
            [r.geometry.y, r.geometry.x],
            radius=r["mag"] * 2, color="red"
        ).add_to(m)

if show_faults:
    folium.GeoJson(faults, style_function=lambda x: {
        "color": "orange", "weight": 3
    }).add_to(m)

if show_flood:
    folium.GeoJson(floods, style_function=lambda x: {
        "color": "blue", "fillOpacity": 0.2
    }).add_to(m)

st_folium(m, width=900, height=600)\
"""
add_code_textbox(sl, 6.5, 1.4, 6.3, 5.8, code, font_size=10)

add_notes(sl,
    "Layer control is fundamental for multi-hazard dashboards.\n"
    "The checkbox approach is cleaner because it integrates with Streamlit's\n"
    "reactive model — changing a checkbox re-builds the map with/without layers.\n"
    "Folium's built-in LayerControl works but does not trigger Streamlit re-runs,\n"
    "so it cannot update other components (charts, metrics) when layers change.\n"
    "For the Canterbury hazard dashboard, students will toggle earthquake, fault,\n"
    "flood, and liquefaction layers using sidebar checkboxes.")


# ── Slide 16: Code — Layer Toggle ─────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Code: Advanced Layer Toggle with Feature Group",
              "Using Folium FeatureGroups with Streamlit checkbox control")

code = """\
import streamlit as st
import folium
from folium.plugins import MarkerCluster
from streamlit_folium import st_folium
import geopandas as gpd
import branca.colormap as cm

@st.cache_data
def load_all_layers():
    quakes = gpd.read_file("data/earthquakes.geojson")
    faults = gpd.read_file("data/active_faults.geojson")
    liquefaction = gpd.read_file("data/liquefaction_zones.geojson")
    return quakes, faults, liquefaction

quakes, faults, liq = load_all_layers()

# ── Layer controls ──
with st.sidebar:
    st.subheader("Map Layers")
    show_eq = st.checkbox("Earthquakes", True)
    show_fault = st.checkbox("Active Faults", True)
    show_liq = st.checkbox("Liquefaction Risk", False)
    basemap = st.radio("Basemap", ["CartoDB Positron", "OpenStreetMap", "Satellite"])

# ── Build map ──
tiles = {"CartoDB Positron": "cartodbpositron",
         "OpenStreetMap": "OpenStreetMap",
         "Satellite": "Esri.WorldImagery"}

m = folium.Map(location=[-43.53, 172.63], zoom_start=11,
               tiles=tiles[basemap])

if show_eq:
    cluster = MarkerCluster(name="Earthquakes")
    for _, r in quakes.iterrows():
        folium.CircleMarker([r.geometry.y, r.geometry.x],
            radius=max(2, r["magnitude"] * 2),
            color="red", fill=True,
            popup=f"M{r['magnitude']:.1f} | {r['depth']:.0f} km"
        ).add_to(cluster)
    cluster.add_to(m)

if show_fault:
    folium.GeoJson(faults, name="Faults",
        style_function=lambda x: {"color": "#ff6600", "weight": 3}
    ).add_to(m)

if show_liq:
    colormap = cm.LinearColormap(["green", "yellow", "red"],
                                  vmin=0, vmax=1, caption="Liquefaction Risk")
    folium.GeoJson(liq, name="Liquefaction",
        style_function=lambda x: {
            "fillColor": colormap(x["properties"]["risk"]),
            "color": "grey", "weight": 0.5, "fillOpacity": 0.5
        }
    ).add_to(m)
    colormap.add_to(m)

st_folium(m, use_container_width=True, height=600)\
"""
add_code_textbox(sl, 0.8, 1.4, 12.0, 5.8, code, font_size=10)

add_notes(sl,
    "This is a comprehensive layer toggle example with several advanced patterns:\n"
    "1. MarkerCluster for earthquake points — handles thousands of markers efficiently.\n"
    "2. Basemap radio button — users can switch between street, topo, satellite views.\n"
    "3. branca.colormap for a continuous legend on the liquefaction layer.\n"
    "4. style_function for dynamic GeoJSON styling based on feature properties.\n"
    "5. All layers are cached with @st.cache_data so loading is fast.\n"
    "This pattern scales to any number of spatial layers. Students should adapt\n"
    "it for their capstone projects.")


# ── Slide 17: Case Study — Canterbury Hazard Dashboard ────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Case Study: Canterbury Multi-Hazard Dashboard",
              "A multi-page, multi-layer spatial web application")

add_image(sl, os.path.join(FIG_DIR, "L22_hazard_dashboard.png"), 0.3, 1.3, width=12.5)

add_notes(sl,
    "Show the mockup of the full Canterbury hazard dashboard.\n"
    "Key features: multiple tabs (Earthquake, Flood, Landslide, Combined Risk, Data),\n"
    "sidebar with layer toggles and filters, main map with multiple data layers,\n"
    "summary statistics panel, timeline chart at bottom.\n"
    "This represents the level of complexity students should aim for in the capstone.\n"
    "Emphasise: this is built entirely with the patterns covered in L21 and L22.\n"
    "No new frameworks, no JavaScript — just Streamlit + Folium + Plotly.")


# ── Slide 18: Testing and Debugging ──────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Testing and Debugging Streamlit Apps",
              "Strategies for reliable spatial web applications")

tf = add_rich_textbox(sl, 0.8, 1.4, 5.5, 5.5)
add_para(tf, "Debugging techniques:", font_size=18, bold=True, color=DARK)
add_para(tf, "", font_size=6)
add_para(tf, "1. st.write() for inspection", font_size=16, bold=True, color=TEAL)
add_para(tf, "   Display variables, DataFrames, session state inline",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2. st.sidebar.write(st.session_state)", font_size=16, bold=True, color=TEAL)
add_para(tf, "   Show all session state in sidebar during development",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3. st.exception(e)", font_size=16, bold=True, color=TEAL)
add_para(tf, "   Display full traceback in the app instead of crashing",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4. Browser DevTools (F12)", font_size=16, bold=True, color=TEAL)
add_para(tf, "   Inspect network requests, console errors, element sizing",
         font_size=15, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5. streamlit run --logger.level=debug", font_size=16, bold=True, color=TEAL)
add_para(tf, "   Verbose logging in the terminal",
         font_size=15, color="#555555")

tf2 = add_rich_textbox(sl, 7.0, 1.4, 5.5, 5.5)
add_para(tf2, "Testing strategies:", font_size=18, bold=True, color=DARK)
add_para(tf2, "", font_size=6)
add_para(tf2, "Unit testing (pytest):", font_size=16, bold=True, color="#2d6a4f")
add_para(tf2, "Test data loading, filtering, and processing functions independently. "
              "These are pure Python — no Streamlit needed.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)
add_para(tf2, "AppTest (streamlit.testing):", font_size=16, bold=True, color="#2d6a4f")
add_para(tf2, "Streamlit's built-in testing framework. Simulates widget interactions "
              "and verifies output without a browser.",
         font_size=14, color="#555555")
add_para(tf2, "", font_size=6)

code_test = """\
# test_app.py
from streamlit.testing.v1 import AppTest

def test_earthquake_filters():
    at = AppTest.from_file("app.py").run()
    # Verify initial state
    assert at.metric[0].value == "150"
    # Change slider
    at.slider("Magnitude").set_value((5.0, 9.0))
    at.run()
    # Verify filtered result
    assert int(at.metric[0].value) < 150\
"""
add_code_textbox(sl, 7.0, 4.2, 5.5, 3.0, code_test, font_size=11)

add_notes(sl,
    "Testing is often neglected for dashboards but is essential for reliability.\n"
    "The key insight: separate data logic from UI. Data loading and filtering\n"
    "functions should be pure Python — testable with pytest.\n"
    "Streamlit's AppTest framework (streamlit.testing.v1) enables automated UI testing.\n"
    "AppTest.from_file runs the app in headless mode and lets you interact with widgets.\n"
    "Common debugging pattern: st.sidebar.write(st.session_state) shows all state.\n"
    "Remove debug output before deployment — or gate it behind a debug checkbox.")


# ── Slide 19: UX Patterns ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, WHITE)
add_title_bar(sl, "Dashboard UX: Good and Bad Patterns",
              "Design principles for effective spatial dashboards")

add_image(sl, os.path.join(FIG_DIR, "L22_ux_patterns.png"), 0.5, 1.3, width=12.3)

add_notes(sl,
    "Walk through the good and bad patterns side by side.\n"
    "Bad: wall of text (no hierarchy), no filters (static display), tiny map\n"
    "(spatial data should dominate), no loading state (confuses users).\n"
    "Good: clear hierarchy (title > metrics > map > details), sidebar filters\n"
    "(consistent location), map dominates (largest screen area), loading spinner.\n"
    "These are universal UX principles — not specific to Streamlit.\n"
    "Ask students to evaluate their own dashboards against this checklist.")


# ── Slide 20: Summary ────────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, LIGHT)
add_title_bar(sl, "Summary: Building Spatial Web Applications")

tf = add_rich_textbox(sl, 0.8, 1.5, 11.5, 5.5)
add_para(tf, "Key takeaways:", font_size=22, bold=True, color=DARK)
add_para(tf, "", font_size=8)
add_para(tf, "1.  Multi-page apps use the pages/ folder convention or st.navigation() "
             "for structured navigation",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "2.  @st.cache_data and @st.cache_resource eliminate redundant computation "
             "— cache anything that takes >0.5 seconds",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "3.  External data via REST APIs (requests), databases (sqlalchemy), "
             "and cloud storage with robust error handling",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "4.  st.session_state enables cross-page data sharing and persistent "
             "user selections",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "5.  Professional UX: consistent theming, loading spinners, responsive layout, "
             "custom CSS for branding",
         font_size=18, color="#555555")
add_para(tf, "", font_size=4)
add_para(tf, "6.  Testing with pytest (data logic) and AppTest (UI interactions) "
             "ensures reliability",
         font_size=18, color="#555555")
add_para(tf, "", font_size=10)
add_para(tf, "You now have the complete toolkit to build and deploy a spatial web "
             "application — the foundation for your capstone project.",
         font_size=18, bold=True, color=BLUE)

add_notes(sl,
    "Recap all six key points. This concludes the technical content of Module 6.\n"
    "Students now have all the building blocks: Streamlit for UI, Folium for maps,\n"
    "Plotly for charts, caching for performance, APIs for live data, session state\n"
    "for cross-page communication, and deployment via Streamlit Community Cloud.\n"
    "The capstone project (L23-L24) will require them to combine all of these\n"
    "skills into a complete, deployable spatial web application.\n"
    "Encourage students to start thinking about their capstone topic now.")


# ── Slide 21: Lab Preview ────────────────────────────────────────────────
sl = add_slide()
add_bg(sl, BLUE)
add_textbox(sl, 0.8, 0.8, 11.5, 0.8, "LAB PREVIEW", font_size=20,
            bold=True, color="#aabbc8", alignment=PP_ALIGN.LEFT)
add_textbox(sl, 0.8, 1.6, 11.5, 1.0,
            "Lab 12: Multi-Page Spatial Web Application",
            font_size=36, bold=True, color=WHITE, alignment=PP_ALIGN.LEFT)

tf = add_rich_textbox(sl, 0.8, 3.0, 11.5, 4.0)
add_para(tf, "Tasks:", font_size=20, bold=True, color=TEAL)
add_para(tf, "", font_size=6)
add_para(tf, "1.  Convert your L21 dashboard into a multi-page app with pages/ folder",
         font_size=17, color="#cccccc")
add_para(tf, "2.  Add @st.cache_data to all data loading functions",
         font_size=17, color="#cccccc")
add_para(tf, "3.  Connect to GeoNet API with error handling and st.spinner",
         font_size=17, color="#cccccc")
add_para(tf, "4.  Use st.session_state to share filtered data across pages",
         font_size=17, color="#cccccc")
add_para(tf, "5.  Add at least two toggleable map layers (earthquakes + faults/flood)",
         font_size=17, color="#cccccc")
add_para(tf, "6.  Apply custom theming via .streamlit/config.toml",
         font_size=17, color="#cccccc")
add_para(tf, "7.  Deploy to Streamlit Community Cloud (required)",
         font_size=17, color="#cccccc")
add_para(tf, "", font_size=8)
add_para(tf, "600-level extension: Add AppTest unit tests and a data export page "
             "with st.download_button for filtered GeoJSON",
         font_size=16, color="#aabbc8")

add_notes(sl,
    "Lab 12 extends the L21 dashboard into a full web application.\n"
    "Students must demonstrate: multi-page navigation, caching, API connection,\n"
    "session state, layer toggles, and theming.\n"
    "Deployment is required this time (not optional) — students need a live URL.\n"
    "600-level students write automated tests and add data export.\n"
    "This lab directly prepares for the capstone project in weeks 12-13.\n"
    "Remind students: their capstone must be a novel spatial web application,\n"
    "not just an extension of the earthquake dashboard.")


# ════════════════════════════════════════════════════════════════════════════
# SAVE
# ════════════════════════════════════════════════════════════════════════════

out_path = os.path.join(SCRIPT_DIR, "L22_Spatial_Web_Apps.pptx")
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
