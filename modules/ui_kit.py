"""
ui_kit.py - shared look & helpers for the Ekta dashboards
---------------------------------------------------------
Keep this file in the same folder as Live_A.py and asset_dashboard_management.py.

Why a shared file?
  * Every tab draws KPI cards the same way, so the app looks like ONE product.
  * SITE_COORDS lives in one place - the Monthly Summary map and the Asset map
    both use it, so adding a new site once fixes both.
  * Change a colour here and every tab follows.
"""
from __future__ import annotations

from datetime import time as dtime, timedelta
import json
import math
import re
from html import escape
from pathlib import Path

import streamlit as st

# ------------------------------------------------------------------
# Streamlit version compatibility
# Newer Streamlit (1.50+) replaces use_container_width=True with
# width="stretch". Using **STRETCH keeps the code working on both.
# ------------------------------------------------------------------
def _st_version() -> tuple:
    try:
        return tuple(int(p) for p in st.__version__.split(".")[:2])
    except Exception:
        return (0, 0)


STRETCH = {"width": "stretch"} if _st_version() >= (1, 50) else {"use_container_width": True}

# ------------------------------------------------------------------
# Theme colours (same green family as Live_A.py)
# ------------------------------------------------------------------
BRAND = "#0e3d30"
GOOD = "#00873e"
BAD = "#d32f2f"
AMBER = "#f9a825"

KPI_CSS = """
<style>
.page-title{font-size:1.7rem;font-weight:800;color:#0e3d30;letter-spacing:-.5px;margin:0}
.page-sub{font-size:.9rem;color:#5c7069;margin:2px 0 14px 0}

.kpi{background:#fff;border:1px solid #e1e8e5;border-radius:12px;padding:14px 16px;
     box-shadow:0 2px 6px rgba(0,0,0,.04);height:100%}
.kpi-label{font-size:.72rem;font-weight:700;letter-spacing:.5px;text-transform:uppercase;color:#5c7069}
.kpi-value{font-size:1.85rem;font-weight:800;color:#0e3d30;line-height:1.25;margin-top:2px}
.kpi-delta{font-size:.8rem;font-weight:600;margin-top:2px}
.kpi-good{color:#00873e}
.kpi-bad{color:#d32f2f}
.kpi-flat{color:#7a8b85}
.kpi-sub{font-size:.75rem;color:#7a8b85;margin-top:2px}

.chip{display:inline-block;padding:1px 9px;border-radius:999px;font-size:.72rem;font-weight:700;
      letter-spacing:.3px;border:1px solid transparent;white-space:nowrap}
.chip-ok{background:#e4f3ea;color:#00692f;border-color:#bfe0cd}
.chip-warn{background:#fff3d6;color:#8a5a00;border-color:#f1d79a}
.chip-bad{background:#fde7e5;color:#a3231c;border-color:#f3bcb7}
.chip-info{background:#e8eef0;color:#34505a;border-color:#cdd9dd}

.spec-card{background:#fff;border:1px solid #e1e8e5;border-left:5px solid #0e3d30;
           border-radius:10px;padding:10px 14px;margin-bottom:8px}
.spec-label{font-size:.7rem;text-transform:uppercase;color:#5c7069;font-weight:700;letter-spacing:.5px}
.spec-val{font-size:1rem;color:#0e3d30;font-weight:700}
</style>
"""


def inject_css() -> None:
    """Call once near the top of the page (calling it again is harmless)."""
    st.markdown(KPI_CSS, unsafe_allow_html=True)


def kpi_card(label, value, delta_pct=None, good_when_up=True, sub="",
             delta_label="vs last month") -> None:
    """One KPI card.

    delta_pct     : percentage change (e.g. 8.2 or -3.1). None = no delta line.
    good_when_up  : True  -> an increase is green  (HMR, utilisation)
                    False -> an increase is red    (diesel, breakdown)
    The flag matters because "+8%" is good news for HMR but bad news for diesel.
    """
    delta_html = ""
    if delta_pct is not None:
        if abs(delta_pct) < 0.05:
            cls, arrow = "kpi-flat", "▬"
        else:
            up = delta_pct > 0
            cls = "kpi-good" if up == good_when_up else "kpi-bad"
            arrow = "▲" if up else "▼"
        delta_html = (
            f'<div class="kpi-delta {cls}">{arrow} {abs(delta_pct):.1f}% {escape(delta_label)}</div>'
        )
    sub_html = f'<div class="kpi-sub">{escape(str(sub))}</div>' if sub else ""
    st.markdown(
        f'<div class="kpi"><div class="kpi-label">{escape(str(label))}</div>'
        f'<div class="kpi-value">{escape(str(value))}</div>{delta_html}{sub_html}</div>',
        unsafe_allow_html=True,
    )


def spec_card(label, value) -> None:
    """Small label/value card (used for the machine specification row)."""
    st.markdown(
        f'<div class="spec-card"><div class="spec-label">{escape(str(label))}</div>'
        f'<div class="spec-val">{escape(str(value or "-"))}</div></div>',
        unsafe_allow_html=True,
    )


def chip(text, kind="info") -> str:
    """Small coloured status label (returns HTML for st.markdown).

    kind: ok = green (good) | warn = amber (watch) | bad = red (act) | info = grey.
    Same colour rule on every tab, so people learn it once.
    """
    kind = kind if kind in ("ok", "warn", "bad", "info") else "info"
    return f'<span class="chip chip-{kind}">{escape(str(text))}</span>'


# ------------------------------------------------------------------
# Drop-down filter (replaces the old search boxes everywhere)
# ------------------------------------------------------------------
def dropdown(label, values, key, all_label="All", help=None):
    """Drop-down box listing every value once, A-Z, with an "All" choice first.

    Click it and pick - or start typing to jump to an option. Returns the chosen
    value, or None when "All" is selected, so callers can simply write
    `if pick: frame = frame[frame["UID"] == pick]`.
    """
    seen = {}
    for v in values:
        text = str(v).strip()
        if text and text.lower() not in ("nan", "none", "nat"):
            seen[text] = True
    options = [all_label] + sorted(seen, key=str.lower)
    chosen = st.selectbox(label, options, key=key, help=help)
    return None if chosen == all_label else chosen


# ------------------------------------------------------------------
# Number helpers
# ------------------------------------------------------------------
def pct_change(current, previous):
    """% change from previous to current. None when it cannot be computed."""
    try:
        if previous is None or current is None or float(previous) == 0:
            return None
        return (float(current) - float(previous)) / float(previous) * 100.0
    except Exception:
        return None


def hours_from_value(v) -> float:
    """Convert a 'Total Breakdown' cell to hours.

    The SQL view returns H:MM:SS text (hours can exceed 24, e.g. '125:30:00').
    That text cannot be summed directly - which is why the old KPI was always 0.
    Also accepts datetime.time, timedelta and plain numbers (treated as hours).
    """
    try:
        if v is None:
            return 0.0
        if isinstance(v, timedelta):
            return v.total_seconds() / 3600.0
        if isinstance(v, dtime):
            return v.hour + v.minute / 60.0 + v.second / 3600.0
        if isinstance(v, (int, float)):
            return 0.0 if v != v else float(v)      # v != v  -> NaN check
        text = str(v).strip()
        if not text or text.lower() in {"nan", "none", "nat"}:
            return 0.0
        parts = text.split(":")
        if len(parts) >= 2:
            h = float(parts[0])
            m = float(parts[1])
            s = float(parts[2]) if len(parts) > 2 else 0.0
            return h + m / 60.0 + s / 3600.0
        return float(text)
    except Exception:
        return 0.0


# ------------------------------------------------------------------
# Site coordinates (shared by both maps). Names are canonical; spelling
# variants go in SITE_ALIASES so one site never shows as two bubbles.
# ------------------------------------------------------------------
SITE_COORDS = {
    "Ahmedabad": (23.0225, 72.5714),
    "Anand": (22.5645, 72.9289),
    "Jaipur": (26.9124, 75.7873),
    "Kishangarh": (26.5907, 74.8532),
    "Mundra": (22.8394, 69.7219),
    "Karjan": (22.0530, 73.1240),
    "Surat": (21.1702, 72.8311),
    "Kattupalli": (13.3300, 80.3400),
    "Ennore": (13.2167, 80.3200),
    "Mandalgarh": (25.1940, 75.0910),
    "Miraj": (16.8270, 74.6500),
    "Maharashtra": (19.7515, 75.7139),
    # ---- added from your list ----
    "Arakkonam": (13.0833, 79.6667),
    "Cuttack": (20.4625, 85.8830),
    "Khemli": (24.9600, 73.8700),            # approximate - Rajsamand area, Rajasthan
    "Malanpur Gwalior": (26.3600, 78.2300),
    "Nathdwara": (24.9381, 73.8228),
    "Nagpur": (21.1458, 79.0882),
    "BMCT": (18.9500, 72.9500),              # Bharat Mumbai Container Terminals, JNPT
    "Hind Terminal": (26.8467, 80.9462),     # Uttar Pradesh centre - give the city to refine
    "MLPM": (13.0827, 80.2707),              # Chennai
    # ---- added from your second list (State given by you) ----
    "Satna": (24.6005, 80.8322),
    "Vadodara": (22.3072, 73.1812),
    "Taloja": (19.0750, 73.0950),            # Navi Mumbai MIDC
    "Pali": (23.4000, 81.0000),              # approximate - Madhya Pradesh (Umaria area)
    "Rachugnneri": (13.6000, 79.7000),       # approximate - Tirupati district, Andhra Pradesh
    "Saradhana": (26.4500, 74.7000),         # approximate - Ajmer area, Rajasthan
    "Tumb": (20.4000, 72.8500),              # approximate - Valsad district, Gujarat
    "Virochan Nagar": (23.0000, 72.3800),    # approximate - Sanand area, Gujarat
}
SITE_ALIASES = {
    "ahmedabaad": "Ahmedabad",
    "ahemdabaad": "Ahmedabad",
    "ananad": "Anand",
    "malanpur": "Malanpur Gwalior",
    "rachagunneri": "Rachugnneri",
    "saradhna": "Saradhana",
    "virochannagar": "Virochan Nagar",
}

_LOOKUP = {name.lower(): (name, lat, lon) for name, (lat, lon) in SITE_COORDS.items()}
for _alias, _canon in SITE_ALIASES.items():
    _LOOKUP[_alias] = (_canon, *SITE_COORDS[_canon])
_KEYS_LONGEST_FIRST = sorted(_LOOKUP, key=len, reverse=True)
# whole-word patterns, so a short name like "Pali" cannot match inside a longer one ("Palitana")
_PATTERNS = [
    (re.compile(r"(?<![a-z0-9])" + re.escape(key) + r"(?![a-z0-9])"), _LOOKUP[key])
    for key in _KEYS_LONGEST_FIRST
]


def coords_for_site(text):
    """Return (canonical name, lat, lon) for a site text, or None.

    Tries an exact match first, then 'does the text contain a known site name as a whole
    word' so values like 'Mundra EXIM' still land on Mundra.
    """
    t = str(text or "").strip().lower()
    if not t:
        return None
    if t in _LOOKUP:
        return _LOOKUP[t]
    for pattern, hit in _PATTERNS:
        if pattern.search(t):
            return hit
    return None


# ------------------------------------------------------------------
# City-point map (shared by Monthly Summary and Asset tabs)
# ------------------------------------------------------------------
# "tiles" = real map background with 📍-style pins (Leaflet + Esri light-grey tiles).
#           Needs internet in the browser that opens the dashboard.
# "geo"   = plain outline map drawn by Plotly itself - works fully offline.
MAP_MODE = "tiles"

# Plotly toolbar: only zoom / reset buttons, shown on hover. Scroll-zoom is OFF so
# scrolling the page never zooms the map by accident.
MAP_CONFIG = {
    "displaylogo": False,
    "displayModeBar": "hover",
    "scrollZoom": False,
    "modeBarButtonsToRemove": ["toImage", "select2d", "lasso2d"],
}

_LABEL_SPOTS = [
    "top right", "bottom right", "top left", "bottom left",
    "middle right", "middle left", "top center", "bottom center",
]


def _label_box(spot, x, y, w, h, r):
    """Pixel rectangle (x0, y0, x1, y1) a label would occupy. y grows downward."""
    g = r + 2
    if spot == "top right":
        return (x + 3, y - 3 - h, x + 3 + w, y - 3)
    if spot == "bottom right":
        return (x + 3, y + 3, x + 3 + w, y + 3 + h)
    if spot == "top left":
        return (x - 3 - w, y - 3 - h, x - 3, y - 3)
    if spot == "bottom left":
        return (x - 3 - w, y + 3, x - 3, y + 3 + h)
    if spot == "middle right":
        return (x + g, y - h / 2, x + g + w, y + h / 2)
    if spot == "middle left":
        return (x - g - w, y - h / 2, x - g, y + h / 2)
    if spot == "top center":
        return (x - w / 2, y - g - h, x + w / 2, y - g)
    return (x - w / 2, y + g, x + w / 2, y + g + h)          # bottom center


def _overlap(a, b):
    dx = min(a[2], b[2]) - max(a[0], b[0])
    dy = min(a[3], b[3]) - max(a[1], b[1])
    return dx * dy if dx > 0 and dy > 0 else 0.0


def place_labels(pixels, names, marker_r=9, char_w=7.4, label_h=16):
    """Choose a label position for every point so labels do not overlap.

    pixels : [(x, y)] approximate screen position of each point.
    Why: Plotly places labels blindly, so two nearby cities (Mandalgarh /
    Kishangarh) print on top of each other. Here the most crowded points pick
    first, and each point takes the first of 8 spots that touches no other
    label and no other marker. If every spot clashes it takes the least-bad one.
    """
    n = len(pixels)
    markers = [(x - marker_r, y - marker_r, x + marker_r, y + marker_r) for x, y in pixels]

    def crowd(i):
        return sum(1 for j in range(n) if j != i and
                   math.hypot(pixels[i][0] - pixels[j][0], pixels[i][1] - pixels[j][1]) < 140)

    order = sorted(range(n), key=lambda i: (-crowd(i), pixels[i][0]))
    placed, chosen = [], {}
    for i in order:
        x, y = pixels[i]
        w = len(str(names[i])) * char_w + 4
        best_spot, best_score = _LABEL_SPOTS[0], None
        for spot in _LABEL_SPOTS:
            box = _label_box(spot, x, y, w, label_h, marker_r)
            score = sum(_overlap(box, b) for b in placed)
            score += sum(_overlap(box, markers[j]) for j in range(n) if j != i) * 2
            if best_score is None or score < best_score:
                best_spot, best_score = spot, score
            if score == 0:
                break
        chosen[i] = best_spot
        placed.append(_label_box(best_spot, x, y, w, label_h, marker_r))
    return [chosen[i] for i in range(n)]


def _merc_y(lat):
    """Web-mercator y in 0..1 (0 = north pole side)."""
    return 0.5 - math.log(math.tan(math.pi / 4 + math.radians(lat) / 2)) / (2 * math.pi)


def _lat_from_merc_y(y):
    return math.degrees(2 * math.atan(math.exp((0.5 - y) * 2 * math.pi)) - math.pi / 2)


def fleet_map_figure(points, height=470, mode=None, assumed_width=950):
    """One small pin per city, name labels that never overlap, no bubbles.

    points: list of dicts with Site, Latitude, Longitude, hover (HTML text).
    The view is fitted automatically to wherever the sites are.
    """
    import plotly.graph_objects as go

    mode = mode or MAP_MODE
    names = [p["Site"] for p in points]
    lats = [p["Latitude"] for p in points]
    lons = [p["Longitude"] for p in points]
    hover = [p["hover"] for p in points]

    if mode == "geo":
        return _fleet_map_geo(go, names, lats, lons, hover, height, assumed_width)

    # ---- fit the zoom so every pin (and its label) is inside the card ----
    ys = [_merc_y(la) for la in lats]
    pad = 1.55
    dx = max((max(lons) - min(lons)) / 360.0 * pad, 1e-6)
    dy = max((max(ys) - min(ys)) * pad, 1e-6)
    zoom = min(math.log2(assumed_width / (512 * dx)), math.log2(height / (512 * dy)))
    zoom = max(3.4, min(zoom, 7.0))
    lon_c = (min(lons) + max(lons)) / 2
    lat_c = _lat_from_merc_y((min(ys) + max(ys)) / 2)

    world = 512 * 2 ** zoom
    pixels = [((lo + 180) / 360 * world, y * world) for lo, y in zip(lons, ys)]
    spots = place_labels(pixels, names)

    use_new = hasattr(go, "Scattermap")           # plotly >= 5.24
    Trace = go.Scattermap if use_new else go.Scattermapbox
    fig = go.Figure()
    # white ring under each pin so it stands out on any background
    fig.add_trace(Trace(lat=lats, lon=lons, mode="markers", hoverinfo="skip",
                        marker=dict(size=20, color="white", opacity=0.95)))
    # Scattermap accepts ONE textposition per trace (not a list like Scattergeo),
    # so points are grouped by their chosen label spot: one trace per spot.
    for spot in _LABEL_SPOTS:
        idx = [i for i, sp in enumerate(spots) if sp == spot]
        if not idx:
            continue
        fig.add_trace(Trace(
            lat=[lats[i] for i in idx], lon=[lons[i] for i in idx],
            mode="markers+text",
            text=[names[i] for i in idx], textposition=spot,
            textfont=dict(size=12, color=BRAND),
            marker=dict(size=12, color=BRAND),
            hovertext=[hover[i] for i in idx], hoverinfo="text",
            hoverlabel=dict(bgcolor="white", font=dict(color=BRAND, size=13)),
        ))
    view = dict(style="carto-positron", center=dict(lat=lat_c, lon=lon_c), zoom=zoom)
    fig.update_layout(**({"map": view} if use_new else {"mapbox": view}))
    fig.update_layout(
        height=height, margin=dict(l=0, r=0, t=0, b=0), showlegend=False,
        paper_bgcolor="rgba(0,0,0,0)",
    )
    return fig


def _fleet_map_geo(go, names, lats, lons, hover, height, assumed_width):
    """Offline fallback: outline map with the same non-overlapping labels."""
    lat_c, lon_c = (min(lats) + max(lats)) / 2, (min(lons) + max(lons)) / 2
    lat_span = max(max(lats) - min(lats) + 7, 12.0)
    lon_span = max(max(lons) - min(lons) + 9, 14.0)
    ratio = assumed_width / height
    if lon_span / lat_span < ratio:
        lon_span = lat_span * ratio
    else:
        lat_span = lon_span / ratio
    ppd = assumed_width / lon_span                         # pixels per degree
    pixels = [((lo - lon_c) * ppd, -(la - lat_c) * ppd * 1.06) for la, lo in zip(lats, lons)]
    spots = place_labels(pixels, names)

    fig = go.Figure(go.Scattergeo(
        lat=lats, lon=lons, mode="markers+text", text=names, textposition=spots,
        textfont=dict(size=12, color=BRAND),
        marker=dict(size=11, color=BRAND, line=dict(color="white", width=2)),
        hovertext=hover, hoverinfo="text",
        hoverlabel=dict(bgcolor="white", font=dict(color=BRAND, size=13)),
    ))
    fig.update_geos(
        projection_type="mercator", scope="asia", resolution=50,
        lonaxis_range=[lon_c - lon_span / 2, lon_c + lon_span / 2],
        lataxis_range=[lat_c - lat_span / 2, lat_c + lat_span / 2],
        showland=True, landcolor="#f3f6f4", showocean=True, oceancolor="#e3eef5",
        showcountries=True, countrycolor="#b9c7c1",
        showsubunits=True, subunitcolor="#d9e2dd",
        showcoastlines=True, coastlinecolor="#9fb3aa",
        showlakes=False, bgcolor="rgba(0,0,0,0)",
    )
    fig.update_layout(height=height, margin=dict(l=0, r=0, t=0, b=0), showlegend=False,
                      paper_bgcolor="rgba(0,0,0,0)")
    return fig


# ------------------------------------------------------------------
# State map (Leaflet, runs in the browser) - used when MAP_MODE == "tiles"
# ------------------------------------------------------------------
# What you see: Indian state borders shaded by number of machines, one red dot per site, and
# a name tag next to every dot. Click a state OR a dot to see just its number of machines.
#
# Why Leaflet instead of Plotly: Plotly's map hides labels that touch each other and cannot
# draw clickable state shapes. Here the name tags are placed by our own code (8+ spots around
# each dot, then further away with a thin line), dots that sit close together are spread a
# little, and everything is re-checked each time you zoom.
#
# State borders are a GeoJSON file downloaded by the browser from one of STATE_GEOJSON_URLS
# (needs internet). To work offline, save any India-states GeoJSON as "india_states.geojson"
# next to this file and it is used instead.
PIN_COLOR = "#e0352b"

STATE_GEOJSON_URLS = [
    "https://gist.githubusercontent.com/jbrobst/56c13bbbf9d97d187fea01ca62ea5112/raw/e388c4cae20aa53cb5090210a42ebb9b3eb5a2e5/india_states.geojson",
    "https://raw.githubusercontent.com/geohacker/india/master/state/india_state.geojson",
    "https://cdn.jsdelivr.net/gh/udit-001/india-maps-data@main/geojson/india.geojson",
]
STATE_GEOJSON_FILE = Path(__file__).with_name("india_states.geojson")

_LEAFLET_TEMPLATE = r"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css">
<style>
html,body{margin:0;height:100%;background:transparent;
  font-family:"Source Sans Pro","Segoe UI",Inter,Arial,sans-serif}
#map{position:absolute;inset:0;border-radius:10px;background:#eef1f2}
.leaflet-container img.leaflet-tile{mix-blend-mode:plus-lighter}   /* hides hairline gaps between tiles */
.leaflet-control-attribution{font-size:10px;background:rgba(255,255,255,.7)}
.leaflet-control-zoom{border:none!important;box-shadow:0 1px 4px rgba(0,0,0,.25)}
.leaflet-interactive{cursor:pointer}
.dot-wrap{background:none;border:none}
.dot{width:16px;height:16px;box-sizing:border-box;border-radius:50%;background:__PIN__;
  border:2.5px solid #fff;box-shadow:0 0 0 1px rgba(70,25,20,.35),0 2px 4px rgba(0,0,0,.30);
  transition:transform .12s}
.dot-wrap:hover .dot{transform:scale(1.3)}
.lbl{background:none;border:none;text-align:center}
.lbl span{display:inline-block;white-space:nowrap;background:rgba(255,255,255,.95);
  color:__BRAND__;font-weight:700;font-size:11.5px;line-height:17px;padding:0 7px;
  border:1px solid #d5dfda;border-radius:9px;box-shadow:0 1px 2px rgba(0,0,0,.12)}
.leaflet-popup-content-wrapper{border-radius:12px;box-shadow:0 3px 12px rgba(0,0,0,.25)}
.leaflet-popup-content{margin:10px 16px;text-align:center}
.pp-t{font-size:12px;font-weight:700;letter-spacing:.4px;text-transform:uppercase;color:#5c7069}
.pp-n{font-size:30px;font-weight:800;line-height:1.15;color:__BRAND__}
.pp-s{font-size:12px;color:#7a8b85}
.legend{background:rgba(255,255,255,.93);border:1px solid #d5dfda;border-radius:10px;padding:8px 11px;
  font-size:11.5px;color:#3d544c;box-shadow:0 1px 4px rgba(0,0,0,.15);line-height:1.5}
.legend b{color:__BRAND__}
.legend .bar{height:8px;width:130px;border-radius:4px;margin:3px 0 1px;
  background:linear-gradient(90deg,rgb(214,235,224),rgb(58,140,108))}
.legend .ends{display:flex;justify-content:space-between;width:130px;font-size:10.5px;color:#7a8b85}
.legend .sw{display:inline-block;width:10px;height:10px;border-radius:50%;background:__PIN__;
  border:2px solid #fff;box-shadow:0 0 0 1px rgba(70,25,20,.35);vertical-align:-2px;margin-right:5px}
#msg{padding:24px;color:#5c7069;font-size:14px}
/* ---- site view: machine icons on the satellite map ---- */
.mk-wrap{background:none;border:none}
.mk{display:flex;flex-direction:column;align-items:center;width:124px}
.mk .ic{width:40px;height:40px;border-radius:50%;border:3px solid #fff;box-shadow:0 2px 7px rgba(0,0,0,.55);
  display:flex;align-items:center;justify-content:center;font-size:21px;line-height:1;transition:transform .12s}
.mk:hover .ic{transform:scale(1.14)}
.mk .cap{margin-top:3px;max-width:122px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;
  background:rgba(255,255,255,.96);color:__BRAND__;font-weight:700;font-size:10.5px;line-height:15px;
  padding:0 6px;border-radius:8px;border:1px solid #d5dfda;box-shadow:0 1px 2px rgba(0,0,0,.25)}
.sitepanel{background:rgba(255,255,255,.97);border:1px solid #d5dfda;border-radius:12px;padding:10px 12px;
  box-shadow:0 2px 8px rgba(0,0,0,.3);min-width:190px;max-width:250px;font-size:12px;color:#3d544c}
.sitepanel .back{display:inline-block;cursor:pointer;background:__BRAND__;color:#fff;border:none;border-radius:8px;
  padding:6px 11px;font-weight:700;font-size:12px;margin-bottom:8px;font-family:inherit}
.sitepanel .back:hover{opacity:.88}
.sitepanel .ttl{font-size:15px;font-weight:800;color:__BRAND__;line-height:1.2}
.sitepanel .cnt{font-size:12px;color:#5c7069;margin:2px 0 6px}
.sitepanel .chip{display:inline-flex;align-items:center;gap:4px;margin:2px 4px 2px 0;padding:1px 8px 1px 2px;
  border-radius:11px;background:#f1f5f3;font-size:11px}
.sitepanel .chip i{display:inline-flex;align-items:center;justify-content:center;width:18px;height:18px;
  border-radius:50%;font-style:normal;font-size:11px}
.mm-back{position:fixed;inset:0;z-index:5000;background:rgba(8,30,24,.55);display:flex;align-items:center;
  justify-content:center;padding:12px;box-sizing:border-box}
.mm-card{background:#fff;border-radius:16px;box-shadow:0 12px 40px rgba(0,0,0,.45);width:100%;max-width:600px;
  max-height:100%;overflow:auto;color:#3d544c;font-size:13px}
.mm-head{display:flex;align-items:center;gap:12px;padding:14px 16px 10px}
.mm-ic{width:44px;height:44px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:23px;
  border:3px solid #fff;box-shadow:0 1px 5px rgba(0,0,0,.35);flex:none}
.mm-kind{font-size:11px;letter-spacing:.06em;text-transform:uppercase;color:#6a7f77}
.mm-uid{font-size:18px;font-weight:800;color:__BRAND__;line-height:1.2;word-break:break-word}
.mm-x{margin-left:auto;border:none;background:#f1f5f3;border-radius:50%;width:32px;height:32px;font-size:20px;
  line-height:1;cursor:pointer;color:#3d544c;flex:none}
.mm-x:hover{background:#e0e9e5}
.mm-tabs{display:flex;gap:6px;padding:0 16px;border-bottom:1px solid #e3ebe7;flex-wrap:wrap}
.mm-tab{border:none;background:none;padding:9px 14px;font-size:13px;font-weight:700;color:#6a7f77;cursor:pointer;
  border-bottom:3px solid transparent;margin-bottom:-1px;font-family:inherit}
.mm-tab:hover{color:__BRAND__}
.mm-tab.on{color:__BRAND__;border-bottom-color:__BRAND__}
.mm-tab small{font-weight:600;color:#9a6b00;margin-left:4px}
.mm-kpis{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;padding:14px 16px 4px}
.mm-kpi{border:1px solid #e3ebe7;border-radius:12px;padding:10px 12px;background:#fafcfb}
.mm-kl{font-size:11px;letter-spacing:.05em;text-transform:uppercase;color:#6a7f77}
.mm-kv{font-size:24px;font-weight:800;color:__BRAND__;line-height:1.25}
.mm-kv.bad{color:#c62d4a}
.mm-ks{font-size:11px;color:#6a7f77;min-height:15px}
.mm-d{display:inline-block;font-size:11px;font-weight:700;color:#4a5f57}
.mm-charts{display:flex;gap:8px;padding:6px 12px 2px;flex-wrap:wrap;justify-content:space-between}
.mm-ch{flex:1 1 150px;min-width:140px;text-align:center}
.mm-ct{font-size:11px;font-weight:700;letter-spacing:.04em;text-transform:uppercase;color:#6a7f77;margin-top:6px}
.mm-note{padding:6px 16px 14px;font-size:11px;color:#7a8b85;line-height:1.4}
@media (max-height:640px){
  .mm-head{padding:9px 14px 6px}.mm-ic{width:38px;height:38px;font-size:20px}.mm-uid{font-size:16px}
  .mm-tab{padding:6px 12px}.mm-kpis{gap:8px;padding:10px 14px 2px}.mm-kpi{padding:6px 10px}
  .mm-kv{font-size:20px;line-height:1.2}.mm-ks{min-height:13px}
  .mm-charts{padding:2px 10px 0}.mm-ch svg{max-height:86px}.mm-ct{margin-top:2px}.mm-note{padding:4px 14px 9px}
}
.fs-ctl{border:none!important;box-shadow:0 1px 4px rgba(0,0,0,.25);margin-top:8px!important;border-radius:4px}
.fs-ctl a{display:flex!important;align-items:center;justify-content:center;width:30px;height:30px;cursor:pointer;
  background:#fff;border-radius:4px;border:none!important}
.fs-ctl a:hover{background:#f1f5f3}
.sitepanel.compact{min-width:150px;max-width:160px;padding:8px 10px}
.sitepanel.compact .chip,.sitepanel.compact .note{display:none}
.sitepanel .note{font-size:10.5px;color:#7a8b85;margin-top:6px;line-height:1.35}
</style></head>
<body><div id="map"></div>
<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<script>
(function () {
  var DATA = __DATA__;
  var STATE_URLS = __STATE_URLS__;
  var STATE_INLINE = __STATE_INLINE__;
  var BRAND = '__BRAND__';
  var mapEl = document.getElementById('map');
  if (typeof L === 'undefined') {
    mapEl.innerHTML = '<div id="msg">The map could not load (it needs internet access). ' +
      'Set MAP_MODE = "geo" in ui_kit.py for the offline map.</div>';
    return;
  }

  var map = L.map('map', {zoomControl: true, scrollWheelZoom: false, attributionControl: true});
  map.createPane('states');
  map.getPane('states').style.zIndex = 250;            // state shapes sit under the lines, dots and tags

  // ---- base map tiles (Esri light grey needs no key; falls back to OpenStreetMap) ----
  var TILE_SOURCES = [
    {url: 'https://server.arcgisonline.com/ArcGIS/rest/services/Canvas/World_Light_Gray_Base/MapServer/tile/{z}/{y}/{x}',
     opts: {maxZoom: 16, attribution: 'Tiles &copy; Esri'}},
    {url: 'https://tile.openstreetmap.org/{z}/{x}/{y}.png',
     opts: {maxZoom: 19, attribution: '&copy; OpenStreetMap contributors'}}
  ];
  var tiles = null, tileErrors = 0;
  function useTiles(i) {
    if (tiles) { map.removeLayer(tiles); }
    tileErrors = 0;
    tiles = L.tileLayer(TILE_SOURCES[i].url, TILE_SOURCES[i].opts).addTo(map);
    tiles.on('tileerror', function () {
      tileErrors++;
      if (tileErrors === 4 && i < TILE_SOURCES.length - 1) { useTiles(i + 1); }
    });
  }
  useTiles(0);

  function esc(s) {
    return String(s).replace(/[&<>"]/g, function (c) {
      return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c];
    });
  }
  function popupHtml(title, n) {
    return '<div class="pp"><div class="pp-t">' + esc(title) + '</div><div class="pp-n">' + n +
           '</div><div class="pp-s">' + (n === 1 ? 'machine' : 'machines') + '</div></div>';
  }

  // =====================================================================
  //  STATES: shaded by number of machines, click = number of machines
  // =====================================================================
  var legendDiv = null, stateLayer = null, stateCounts = [], maxCount = 0, lastLegend = 'loading';

  function renderLegend(state) {            // state: 'loading' | 'ok' | 'failed'
    lastLegend = state;
    if (!legendDiv) { return; }
    var h = '<div><span class="sw"></span><b>Site</b> - click a dot to open the site</div>';
    if (state === 'ok') {
      h += '<div style="margin-top:3px"><b>Machines per state</b> - click a state</div>' +
           '<div class="bar"></div><div class="ends"><span>1</span><span>' + maxCount + '</span></div>';
    } else if (state === 'failed') {
      h += '<div style="margin-top:3px;color:#a04a42">State borders could not load (internet / file).</div>';
    }
    legendDiv.innerHTML = h;
  }
  var legend = L.control({position: 'bottomleft'});
  legend.onAdd = function () { legendDiv = L.DomUtil.create('div', 'legend'); renderLegend(lastLegend); return legendDiv; };
  legend.addTo(map);

  function nameOf(props) {
    var keys = ['ST_NM', 'st_nm', 'NAME_1', 'State_Name', 'STATE', 'State', 'NAME', 'name', 'Name'];
    for (var i = 0; i < keys.length; i++) { if (props && props[keys[i]]) { return String(props[keys[i]]); } }
    return 'State';
  }
  function ringContains(ring, x, y) {
    var inside = false;
    for (var i = 0, j = ring.length - 1; i < ring.length; j = i++) {
      var xi = ring[i][0], yi = ring[i][1], xj = ring[j][0], yj = ring[j][1];
      if (((yi > y) !== (yj > y)) && (x < (xj - xi) * (y - yi) / (yj - yi) + xi)) { inside = !inside; }
    }
    return inside;
  }
  function polyContains(poly, x, y) {
    if (!ringContains(poly[0], x, y)) { return false; }
    for (var h = 1; h < poly.length; h++) { if (ringContains(poly[h], x, y)) { return false; } }
    return true;
  }
  function polygonsOf(f) {
    var g = f.geometry;
    if (!g) { return []; }
    if (g.type === 'Polygon') { return [g.coordinates]; }
    if (g.type === 'MultiPolygon') { return g.coordinates; }
    return [];
  }
  function featureContains(f, x, y) {
    var polys = polygonsOf(f);
    for (var i = 0; i < polys.length; i++) { if (polyContains(polys[i], x, y)) { return true; } }
    return false;
  }
  function nearestDist(f, x, y) {
    var best = 1e9, polys = polygonsOf(f);
    polys.forEach(function (poly) {
      poly[0].forEach(function (pt) {
        var d = Math.hypot(pt[0] - x, pt[1] - y);
        if (d < best) { best = d; }
      });
    });
    return best;
  }
  function fillFor(n) {
    if (!n) { return '#f1f4f3'; }
    var t = maxCount > 1 ? (n - 1) / (maxCount - 1) : 1;
    var c0 = [214, 235, 224], c1 = [58, 140, 108];
    return 'rgb(' + c0.map(function (v, i) { return Math.round(v + (c1[i] - v) * t); }).join(',') + ')';
  }

  function onStates(gj) {
    var feats = gj.features || [];
    stateCounts = feats.map(function () { return 0; });
    DATA.forEach(function (d) {                  // which state is each site in? (point-in-polygon)
      var idx = -1, i;
      for (i = 0; i < feats.length; i++) { if (featureContains(feats[i], d.lon, d.lat)) { idx = i; break; } }
      if (idx < 0) {                             // coastal site just outside a simplified border -> nearest state
        var best = 1e9;
        for (i = 0; i < feats.length; i++) {
          var dd = nearestDist(feats[i], d.lon, d.lat);
          if (dd < best) { best = dd; idx = i; }
        }
        if (best > 3) { idx = -1; }
      }
      if (idx >= 0) { stateCounts[idx] += d.machines; }
    });
    maxCount = Math.max.apply(null, stateCounts.concat([0]));

    stateLayer = L.geoJSON(gj, {
      pane: 'states',
      style: function (f) {
        var n = stateCounts[feats.indexOf(f)] || 0;
        return {pane: 'states', color: '#9fb0a8', weight: 0.9, fillColor: fillFor(n), fillOpacity: n ? 0.82 : 0.5};
      },
      onEachFeature: function (f, layer) {
        var n = stateCounts[feats.indexOf(f)] || 0;
        layer.bindPopup(popupHtml(nameOf(f.properties), n));
        layer.on('mouseover', function () { layer.setStyle({weight: 2.2, color: BRAND}); });
        layer.on('mouseout', function () { stateLayer.resetStyle(layer); });
      }
    }).addTo(map);
    stateLayer.bringToBack();
    renderLegend('ok');
  }
  function loadStates(i) {
    if (STATE_INLINE) { onStates(STATE_INLINE); return; }
    if (i >= STATE_URLS.length) { renderLegend('failed'); return; }
    fetch(STATE_URLS[i])
      .then(function (r) { if (!r.ok) { throw new Error(r.status); } return r.json(); })
      .then(function (gj) {
        if (!gj || !gj.features || !gj.features.length) { throw new Error('empty'); }
        onStates(gj);
      })
      .catch(function () { loadStates(i + 1); });
  }

  // =====================================================================
  //  DOTS + NAME TAGS
  // =====================================================================
  var lineLayer = L.layerGroup().addTo(map);
  var dotLayer = L.layerGroup().addTo(map);
  var labelLayer = L.layerGroup().addTo(map);
  var dotIcon = L.divIcon({className: 'dot-wrap', html: '<div class="dot"></div>',
                           iconSize: [16, 16], iconAnchor: [8, 8], popupAnchor: [0, -9]});
  var ctx = document.createElement('canvas').getContext('2d');
  ctx.font = '700 11.5px "Source Sans Pro","Segoe UI",Arial,sans-serif';
  var R = 8, LABEL_H = 21;
  var GAPS = [3, 22, 42, 64, 86, 108];     // tag distance from its dot: next to it, then further out

  function widthOf(name) { return Math.ceil(ctx.measureText(name).width) + 17; }
  function area(a, b) {
    var dx = Math.min(a[2], b[2]) - Math.max(a[0], b[0]);
    var dy = Math.min(a[3], b[3]) - Math.max(a[1], b[1]);
    return (dx > 0 && dy > 0) ? dx * dy : 0;
  }
  function outside(box, W, H) {
    var inA = Math.max(0, Math.min(box[2], W - 2) - Math.max(box[0], 2)) *
              Math.max(0, Math.min(box[3], H - 2) - Math.max(box[1], 2));
    return (box[2] - box[0]) * (box[3] - box[1]) - inA;
  }

  // Dots in the same area are moved a little apart (never more than MAXD px). The true spot keeps a
  // tiny mark + thin line. Zooming in gives them more room, so they settle back onto the real spot.
  function spread(tips) {
    var n = tips.length, BOX = 28, MAXD = 56;
    var pos = tips.map(function (t) { return {x: t.x, y: t.y}; });
    for (var it = 0; it < 300; it++) {
      var moved = false, i, j;
      for (i = 0; i < n; i++) {
        for (j = i + 1; j < n; j++) {
          var dx = pos[j].x - pos[i].x, dy = pos[j].y - pos[i].y;
          var ox = BOX - Math.abs(dx), oy = BOX - Math.abs(dy);
          if (ox > 0 && oy > 0) {
            if (ox < oy) {
              var sx = Math.abs(dx) < 0.01 ? ((i + j) % 2 ? 1 : -1) : (dx > 0 ? 1 : -1);
              pos[i].x -= sx * ox / 2 + 0.01; pos[j].x += sx * ox / 2 + 0.01;
            } else {
              var sy = Math.abs(dy) < 0.01 ? ((i + j) % 2 ? 1 : -1) : (dy > 0 ? 1 : -1);
              pos[i].y -= sy * oy / 2 + 0.01; pos[j].y += sy * oy / 2 + 0.01;
            }
            moved = true;
          }
        }
      }
      for (i = 0; i < n; i++) {
        var gx = pos[i].x - tips[i].x, gy = pos[i].y - tips[i].y, gd = Math.hypot(gx, gy);
        if (gd > MAXD) { pos[i].x = tips[i].x + gx / gd * MAXD; pos[i].y = tips[i].y + gy / gd * MAXD; }
      }
      if (!moved) { break; }
    }
    return pos;
  }

  function candidates(p, w, h, gap) {
    var s = h * 0.95;
    var out = [
      [p.x + R + gap, p.y - h / 2],                    // right
      [p.x - R - gap - w, p.y - h / 2],                // left
      [p.x - w / 2, p.y - R - gap - h],                // above
      [p.x - w / 2, p.y + R + gap],                    // below
      [p.x + R + gap - 2, p.y - R - gap - h + 4],      // top right
      [p.x + R + gap - 2, p.y + R + gap - 4],          // bottom right
      [p.x - R - gap - w + 2, p.y - R - gap - h + 4],  // top left
      [p.x - R - gap - w + 2, p.y + R + gap - 4],      // bottom left
      [p.x + R + gap, p.y - h / 2 - s],                // right, nudged up
      [p.x + R + gap, p.y - h / 2 + s],                // right, nudged down
      [p.x - R - gap - w, p.y - h / 2 - s],            // left, nudged up
      [p.x - R - gap - w, p.y - h / 2 + s],            // left, nudged down
      [p.x - w / 2 + w * 0.6, p.y - R - gap - h],      // above, nudged right
      [p.x - w / 2 - w * 0.6, p.y - R - gap - h],      // above, nudged left
      [p.x - w / 2 + w * 0.6, p.y + R + gap],          // below, nudged right
      [p.x - w / 2 - w * 0.6, p.y + R + gap]           // below, nudged left
    ];
    return out.map(function (o) { return [o[0], o[1], o[0] + w, o[1] + h]; });
  }

  function layout() {
    if (siteMode) { return; }              // the site view is open: leave the fleet layers alone
    labelLayer.clearLayers();
    lineLayer.clearLayers();
    dotLayer.clearLayers();
    var size = map.getSize(), W = size.x, H = size.y;
    var tips = DATA.map(function (d) {
      var c = map.latLngToContainerPoint([d.lat, d.lon]);
      return {x: c.x, y: c.y};
    });
    var shown = spread(tips);
    var pts = DATA.map(function (d, i) { return {d: d, x: shown[i].x, y: shown[i].y}; });

    pts.forEach(function (p, i) {
      if (Math.hypot(p.x - tips[i].x, p.y - tips[i].y) > 4) {   // moved: mark the true spot
        L.polyline([map.containerPointToLatLng([tips[i].x, tips[i].y]), map.containerPointToLatLng([p.x, p.y])],
                   {color: '#b86b66', weight: 1.1, opacity: 0.7, interactive: false}).addTo(lineLayer);
        L.circleMarker(map.containerPointToLatLng([tips[i].x, tips[i].y]),
                   {radius: 2.5, color: '#6e1a15', weight: 0, fillColor: '#6e1a15', fillOpacity: 0.85,
                    interactive: false}).addTo(lineLayer);
      }
      var m = L.marker(map.containerPointToLatLng([p.x, p.y]), {icon: dotIcon}).addTo(dotLayer);
      if (p.d.units && p.d.units.length) {
        m.bindTooltip(esc(p.d.name) + ' \u00b7 ' + p.d.machines + (p.d.machines === 1 ? ' machine' : ' machines'),
                      {direction: 'top', offset: [0, -10]});
        m.on('click', function () { openSite(p.d); });
      } else {
        m.bindPopup(popupHtml(p.d.name, p.d.machines));     // no machine list available: old behaviour
      }
    });

    // name tags: never overlap each other or any dot
    var dotBoxes = pts.map(function (p) { return [p.x - R, p.y - R, p.x + R, p.y + R]; });
    function crowd(i) {
      var n = 0;
      pts.forEach(function (q, j) {
        if (j !== i && Math.hypot(pts[i].x - q.x, pts[i].y - q.y) < 100) n++;
      });
      return n;
    }
    var order = pts.map(function (_, i) { return i; }).sort(function (a, b) {
      return (crowd(b) - crowd(a)) || (pts[a].x - pts[b].x);
    });
    var placed = [];
    order.forEach(function (i) {
      var p = pts[i], name = p.d.name, w = widthOf(name), h = LABEL_H;
      var best = null;
      search:
      for (var lv = 0; lv < GAPS.length; lv++) {
        var cands = candidates(p, w, h, GAPS[lv]);
        for (var k = 0; k < cands.length; k++) {
          var box = cands[k], score = 0;
          placed.forEach(function (b) { score += area(box, b); });
          dotBoxes.forEach(function (b) { score += area(box, b) * 2; });
          score += outside(box, W, H) * 4;
          if (best === null || score < best.score) best = {box: box, score: score, lv: lv};
          if (score === 0) { best = {box: box, score: 0, lv: lv}; break search; }
        }
      }
      var box = best.box;
      placed.push(box);
      if (best.lv > 0) {                   // tag had to move away: thin leader line to its dot
        var nx = Math.min(Math.max(p.x, box[0]), box[2]);
        var ny = Math.min(Math.max(p.y, box[1]), box[3]);
        L.polyline([map.containerPointToLatLng([p.x, p.y]), map.containerPointToLatLng([nx, ny])],
                   {color: '#9aa9a3', weight: 1, opacity: 0.9, interactive: false}).addTo(lineLayer);
      }
      L.marker(map.containerPointToLatLng([(box[0] + box[2]) / 2, (box[1] + box[3]) / 2]), {
        icon: L.divIcon({className: 'lbl', html: '<span>' + esc(name) + '</span>',
                         iconSize: [w, h], iconAnchor: [w / 2, h / 2]}),
        interactive: false, keyboard: false, zIndexOffset: -200
      }).addTo(labelLayer);
    });
  }

  // =====================================================================
  //  SITE VIEW: click a dot -> the SAME map box zooms to that site (satellite) and shows
  //  its machines as icons. "Back to fleet map" returns. Nothing reloads, no new tab.
  //  Machines have no GPS of their own, so they are spaced around the site pin.
  // =====================================================================
  var SITE_ZOOM = 16, curSite = null, lastSiteSize = null;
  var siteMode = false, siteLayer = null, siteTiles = null, sitePanel = null, siteTileErr = 0;
  var SAT_SOURCES = [
    {url: 'https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}',
     opts: {maxZoom: 19, maxNativeZoom: 18, attribution: 'Imagery &copy; Esri'}},
    {url: 'https://tile.openstreetmap.org/{z}/{x}/{y}.png',
     opts: {maxZoom: 19, attribution: '&copy; OpenStreetMap contributors'}}
  ];
  function useSatTiles(i) {
    if (siteTiles) { map.removeLayer(siteTiles); }
    siteTileErr = 0;
    siteTiles = L.tileLayer(SAT_SOURCES[i].url, SAT_SOURCES[i].opts).addTo(map);
    siteTiles.on('tileerror', function () {
      siteTileErr++;
      if (siteTileErr === 4 && i < SAT_SOURCES.length - 1) { useSatTiles(i + 1); }
    });
  }
  function fmt(n) { return Number(n || 0).toLocaleString('en-IN', {maximumFractionDigits: 0}); }
  function unitPopup(u) {
    return '<div class="pp"><div class="pp-t">' + esc(u.kind) + '</div>' +
      '<div style="font-size:14px;font-weight:800;color:' + BRAND + ';margin:2px 0 4px">' + esc(u.uid) + '</div>' +
      '<div class="pp-s">HMR: <b>' + fmt(u.hmr) + '</b> &nbsp;&middot;&nbsp; Diesel: <b>' + fmt(u.diesel) + ' L</b></div></div>';
  }
  function mPerPx(lat, z) { return 156543.03392 * Math.cos(lat * Math.PI / 180) / Math.pow(2, z); }

  // Where each machine icon goes (pixels from the site pin). Every icon has an ideal spot on an ellipse
  // around the pin; it gets the nearest FREE spot to that, so icons never sit on top of each other, the
  // site pin, the side panel or the zoom buttons.
  function arrange(n, W, H) {
    var BW = 124, BH = 60, AX = 62, AY = 20;            // an icon + tag fills x-62..x+62, y-20..y+40
    var small = W < 520, STEP = 12;
    var grow = Math.max(1, Math.min(W / 1000, H / 520, 1.8));        // a bigger box (full screen) spreads the icons wider
    var two = n > 9, rx = Math.min((two ? 250 : 210) * grow, W / 2 - 90), ry = Math.min((two ? 150 : 128) * grow, H / 2 - 75);
    rx = Math.max(rx, 60); ry = Math.max(ry, 50);
    var inner = two ? Math.round(n * 0.4) : 0, ideal = [], i, k;
    for (i = 0; i < n; i++) {
      var inInner = i < inner, cnt = inInner ? inner : n - inner, idx = inInner ? i : i - inner;
      var a = -Math.PI / 2 + (idx + (inInner ? 0.5 : 0)) * 2 * Math.PI / cnt, f = inInner ? 0.52 : 1;
      ideal.push({x: rx * f * Math.cos(a), y: ry * f * Math.sin(a)});
    }
    var panelW = small ? 160 : 262, panelH = small ? 95 : 205;
    var blocked = [                                                    // boxes: [x0, y0, x1, y1]
      [-60, -16, 60, 36],                                              // the site pin and its name
      [W / 2 - panelW, -H / 2, W / 2, -H / 2 + panelH],                // the side panel (top right)
      [-W / 2, -H / 2, -W / 2 + 48, -H / 2 + 125]                      // zoom + full-screen buttons (top left)
    ];
    var minX = -W / 2 + AX + 6, maxX = W / 2 - AX - 6, minY = -H / 2 + AY + 6, maxY = H / 2 - (BH - AY) - 6;
    function overlap(x, y, b) {
      var x0 = x - AX, y0 = y - AY;
      return Math.min(x0 + BW, b[2]) - Math.max(x0, b[0]) > 0 && Math.min(y0 + BH, b[3]) - Math.max(y0, b[1]) > 0;
    }
    var placed = [], out = [];
    for (i = 0; i < n; i++) {
      var best = null, bd = 1e12;
      for (var x = minX; x <= maxX; x += STEP) {
        for (var y = minY; y <= maxY; y += STEP) {
          var d2 = (x - ideal[i].x) * (x - ideal[i].x) + (y - ideal[i].y) * (y - ideal[i].y);
          if (d2 >= bd) { continue; }
          var ok = true;
          for (k = 0; k < blocked.length && ok; k++) { if (overlap(x, y, blocked[k])) { ok = false; } }
          for (k = 0; k < placed.length && ok; k++) {
            if (Math.abs(x - placed[k].x) < BW - 2 && Math.abs(y - placed[k].y) < BH - 2) { ok = false; }
          }
          if (ok) { bd = d2; best = {x: x, y: y}; }
        }
      }
      if (!best) { best = {x: Math.min(Math.max(ideal[i].x, minX), maxX), y: Math.min(Math.max(ideal[i].y, minY), maxY)}; }
      placed.push(best); out.push(best);
    }
    return out;
  }

  // =====================================================================
  //  MACHINE PAGE: click a machine icon -> a pop-up page with that machine's KPIs, average and diesel
  //  for the last 3 months. One tab per month. Click the backdrop, the x, or press Esc to close.
  // =====================================================================
  var mm = null;
  function closeMachine() { if (mm && mm.parentNode) { mm.parentNode.removeChild(mm); } mm = null; }
  function nf(v, d) {
    if (v === null || v === undefined || isNaN(v)) { return '\u2014'; }
    return Number(v).toLocaleString('en-IN', {minimumFractionDigits: d, maximumFractionDigits: d});
  }
  function deltaChip(cur, prev, prevLabel, partial) {
    if (partial) { return '<span class="mm-d">month in progress</span>'; }
    if (cur === null || prev === null || prev === undefined || !(prev > 0)) { return ''; }
    var pct = (cur - prev) / prev * 100;
    return '<span class="mm-d">' + (pct >= 0 ? '\u25b2 ' : '\u25bc ') + Math.abs(pct).toFixed(1) + '% vs ' +
           esc(prevLabel.slice(0, 3)) + '</span>';
  }
  function barChart(title, vals, labels, sel, dec) {
    var n = vals.length, W = 170, H = 104, base = H - 20, top = 18;
    var mx = Math.max.apply(null, vals.map(function (v) { return v > 0 ? v : 0; }).concat([0]));
    var bw = Math.min(38, (W - (n + 1) * 10) / n), gap = (W - n * bw) / (n + 1), out = '';
    for (var i = 0; i < n; i++) {
      var h = (mx > 0 && vals[i] > 0) ? vals[i] / mx * (base - top) : 0, x = gap + i * (bw + gap), y = base - h;
      out += '<g class="bar" data-i="' + i + '" style="cursor:pointer">' +
        '<rect x="' + x + '" y="' + (h > 0 ? y : base - 2) + '" width="' + bw + '" height="' + (h > 0 ? h : 2) + '" rx="4" ' +
        'fill="' + (i === sel ? BRAND : '#b9cdc5') + '"/>' +
        '<text x="' + (x + bw / 2) + '" y="' + ((h > 0 ? y : base - 2) - 4) + '" text-anchor="middle" font-size="10.5" ' +
        'font-weight="700" fill="' + (i === sel ? BRAND : '#6a7f77') + '">' + nf(vals[i], dec) + '</text>' +
        '<text x="' + (x + bw / 2) + '" y="' + (H - 5) + '" text-anchor="middle" font-size="10.5" fill="#6a7f77">' +
        esc(labels[i].slice(0, 3)) + '</text></g>';
    }
    return '<div class="mm-ch"><svg viewBox="0 0 ' + W + ' ' + H + '" width="100%" style="max-width:190px">' + out +
           '</svg><div class="mm-ct">' + esc(title) + '</div></div>';
  }
  function openMachine(u, site) {
    closeMachine();
    var months = u.months || [];
    if (!months.length) { return; }
    var sel = months.length - 1;                       // opens on the latest month
    var isKm = !!months[0].isKm, labels = months.map(function (m) { return m.label; });
    var avgUnit = isKm ? 'km/L' : 'L/hr', mainName = isKm ? 'Distance (km)' : 'HMR (hrs)';
    mm = document.createElement('div');
    mm.className = 'mm-back';
    document.body.appendChild(mm);
    function draw() {
      var m = months[sel], prev = sel > 0 ? months[sel - 1] : null;
      var main = isKm ? m.kmr : m.hmr, pmain = prev ? (isKm ? prev.kmr : prev.hmr) : null;
      var tabs = months.map(function (x, i) {
        return '<button type="button" class="mm-tab' + (i === sel ? ' on' : '') + '" data-i="' + i + '">' +
               esc(x.label) + (x.partial ? '<small>so far</small>' : '') + '</button>';
      }).join('');
      var avgSub = m.avg === null ? 'no average yet' :
                   (m.avgSrc === 'calc' ? 'estimate: ' + (isKm ? 'km \u00f7 diesel' : 'diesel \u00f7 HMR') : 'dashboard average');
      var bdBad = m.bd !== null && m.bd > 0;
      var kpis =
        '<div class="mm-kpi"><div class="mm-kl">' + mainName + '</div><div class="mm-kv">' + nf(main, isKm ? 0 : 0) + '</div>' +
          '<div class="mm-ks">' + deltaChip(main, pmain, prev ? prev.label : '', m.partial) + '</div></div>' +
        '<div class="mm-kpi"><div class="mm-kl">Diesel issued (L)</div><div class="mm-kv">' + nf(m.diesel, 0) + '</div>' +
          '<div class="mm-ks">' + deltaChip(m.diesel, prev ? prev.diesel : null, prev ? prev.label : '', m.partial) + '</div></div>' +
        '<div class="mm-kpi"><div class="mm-kl">Average (' + avgUnit + ')</div><div class="mm-kv">' + nf(m.avg, 2) + '</div>' +
          '<div class="mm-ks">' + avgSub + '</div></div>' +
        '<div class="mm-kpi"><div class="mm-kl">Breakdown (hrs)</div><div class="mm-kv' + (bdBad ? ' bad' : '') + '">' +
          nf(m.bd, 1) + '</div><div class="mm-ks">' + (bdBad ? 'machine was down' : (m.bd === null ? '' : 'no breakdown')) + '</div></div>';
      var charts =
        barChart('Diesel issued (L)', months.map(function (x) { return x.diesel; }), labels, sel, 0) +
        barChart(mainName, months.map(function (x) { return isKm ? x.kmr : x.hmr; }), labels, sel, 0) +
        barChart('Average (' + avgUnit + ')', months.map(function (x) { return x.avg; }), labels, sel, 1);
      mm.innerHTML = '<div class="mm-card" role="dialog" aria-label="' + esc(u.uid) + '">' +
        '<div class="mm-head"><div class="mm-ic" style="background:' + esc(u.color) + '">' + u.icon + '</div>' +
        '<div><div class="mm-kind">' + esc(u.kind) + ' \u00b7 ' + esc(site ? site.name : '') + '</div>' +
        '<div class="mm-uid">' + esc(u.uid) + '</div></div><button type="button" class="mm-x" aria-label="Close">\u00d7</button></div>' +
        '<div class="mm-tabs">' + tabs + '</div>' +
        '<div class="mm-kpis">' + kpis + '</div>' +
        '<div class="mm-charts">' + charts + '</div>' +
        '<div class="mm-note">Last ' + months.length + ' months in the data. Click a tab or a bar to switch month. ' +
        'An estimate is diesel issued divided by running ' + (isKm ? 'distance' : 'hours') + ', shown while the dashboard average is not ready yet.</div></div>';
      mm.querySelector('.mm-x').addEventListener('click', closeMachine);
      [].forEach.call(mm.querySelectorAll('.mm-tab, .bar'), function (el) {
        el.addEventListener('click', function () { sel = parseInt(el.getAttribute('data-i'), 10); draw(); });
      });
    }
    mm.addEventListener('click', function (e) { if (e.target === mm) { closeMachine(); } });
    draw();
  }
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape' && mm) { closeMachine(); e.preventDefault(); }
  });

  function buildSite(d) {
    var g = L.layerGroup(), n = d.units.length, mpp = mPerPx(d.lat, map.getZoom());
    var size = map.getSize(), spots = arrange(n, size.x, size.y);
    for (var idx = 0; idx < n; idx++) {
      var u = d.units[idx];
      var east = spots[idx].x * mpp, north = -spots[idx].y * mpp;
      var lat = d.lat + north / 111320;
      var lon = d.lon + east / (111320 * Math.cos(d.lat * Math.PI / 180));
      L.polyline([[d.lat, d.lon], [lat, lon]], {color: '#ffffff', weight: 1.6, opacity: 0.75,
                  dashArray: '4 5', interactive: false}).addTo(g);
      var icon = L.divIcon({
        className: 'mk-wrap',
        html: '<div class="mk"><div class="ic" style="background:' + esc(u.color) + '">' + u.icon + '</div>' +
              '<div class="cap">' + esc(u.short) + '</div></div>',
        iconSize: [124, 64], iconAnchor: [62, 20], popupAnchor: [0, -16]
      });
      var mk = L.marker([lat, lon], {icon: icon, riseOnHover: true}).addTo(g);
      if (u.months && u.months.length) {
        mk.on('click', (function (unit) { return function () { openMachine(unit, d); }; })(u));
      } else {
        mk.bindPopup(unitPopup(u));                       // no monthly figures available: small popup
      }
    }
    // the site itself: the red pin in the middle with its name underneath
    L.marker([d.lat, d.lon], {icon: dotIcon, interactive: false, zIndexOffset: 400}).addTo(g);
    var w = widthOf(d.name);
    L.marker([d.lat, d.lon], {icon: L.divIcon({className: 'lbl', html: '<span>' + esc(d.name) + '</span>',
                              iconSize: [w, LABEL_H], iconAnchor: [w / 2, -9]}),
                              interactive: false, zIndexOffset: 400}).addTo(g);
    return g;
  }

  function sitePanelHtml(d) {
    var counts = {}, order = [];
    d.units.forEach(function (u) {
      if (!counts[u.kind]) { counts[u.kind] = {n: 0, icon: u.icon, color: u.color}; order.push(u.kind); }
      counts[u.kind].n++;
    });
    var chips = order.map(function (k) {
      return '<span class="chip"><i style="background:' + esc(counts[k].color) + '">' + counts[k].icon + '</i>' +
             esc(k) + ' \u00d7 ' + counts[k].n + '</span>';
    }).join('');
    return '<button class="back" type="button">\u2190 Back to fleet map</button>' +
           '<div class="ttl">' + esc(d.name) + '</div>' +
           '<div class="cnt">' + d.units.length + (d.units.length === 1 ? ' machine' : ' machines') + ' on site</div>' +
           chips +
           '<div class="note">Click an icon for HMR and diesel. Machines are spaced around the site pin - ' +
           'the dashboard has no GPS position for each machine.</div>';
  }

  function openSite(d) {
    if (siteMode) { return; }
    siteMode = true;
    map.closePopup();
    [lineLayer, dotLayer, labelLayer].forEach(function (g) { map.removeLayer(g); });
    if (stateLayer) { map.removeLayer(stateLayer); }
    if (tiles) { map.removeLayer(tiles); }
    map.removeControl(legend);
    useSatTiles(0);
    map.setView([d.lat, d.lon], SITE_ZOOM, {animate: false});      // SITE_ZOOM: 17 = street level, 15 = whole area
    siteLayer = buildSite(d).addTo(map);
    curSite = d; lastSiteSize = map.getSize();
    sitePanel = L.control({position: 'topright'});
    sitePanel.onAdd = function () {
      var div = L.DomUtil.create('div', 'sitepanel' + (map.getSize().x < 520 ? ' compact' : ''));
      div.innerHTML = sitePanelHtml(d);
      L.DomEvent.disableClickPropagation(div);
      L.DomEvent.disableScrollPropagation(div);
      div.querySelector('.back').addEventListener('click', closeSite);
      return div;
    };
    sitePanel.addTo(map);
  }

  function closeSite() {
    if (!siteMode) { return; }
    siteMode = false; curSite = null; closeMachine();
    map.closePopup();
    if (siteLayer) { map.removeLayer(siteLayer); siteLayer = null; }
    if (sitePanel) { map.removeControl(sitePanel); sitePanel = null; }
    if (siteTiles) { map.removeLayer(siteTiles); siteTiles = null; }
    if (tiles) { tiles.addTo(map); }
    legend.addTo(map);
    [lineLayer, dotLayer, labelLayer].forEach(function (g) { g.addTo(map); });
    if (stateLayer) { stateLayer.addTo(map); stateLayer.bringToBack(); }
    fit();
  }

  function relayoutSite() {                  // map box changed size: spread the machine icons again
    if (!siteMode || !curSite) { return; }
    var sz = map.getSize();
    if (lastSiteSize && sz.x === lastSiteSize.x && sz.y === lastSiteSize.y) { return; }
    lastSiteSize = sz;
    map.setView([curSite.lat, curSite.lon], map.getZoom(), {animate: false});
    if (siteLayer) { map.removeLayer(siteLayer); }
    siteLayer = buildSite(curSite).addTo(map);
  }

  function fit() {
    map.invalidateSize();
    if (siteMode) { relayoutSite(); return; }
    if (DATA.length === 1) {
      map.setView([DATA[0].lat, DATA[0].lon], 7, {animate: false});
    } else {
      var b = L.latLngBounds(DATA.map(function (d) { return [d.lat, d.lon]; }));
      map.fitBounds(b, {paddingTopLeft: [80, 60], paddingBottomRight: [80, 40], maxZoom: 8, animate: false});
    }
    layout();
  }

  // =====================================================================
  //  FULL SCREEN button (under the zoom buttons). Uses the browser's full-screen mode; if the page
  //  does not allow that, the map frame is stretched over the whole window instead. Esc exits.
  // =====================================================================
  var ICON_EXPAND = '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="#2c3e36" stroke-width="2" ' +
      'stroke-linecap="round" stroke-linejoin="round"><path d="M2 6V2h4M10 2h4v4M14 10v4h-4M6 14H2v-4"/></svg>';
  var ICON_COMPRESS = '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="#2c3e36" stroke-width="2" ' +
      'stroke-linecap="round" stroke-linejoin="round"><path d="M6 2v4H2M14 6h-4V2M10 14v-4h4M2 10h4v4"/></svg>';
  var fsBtn = null, pseudoFull = false, pseudoCss = '';
  function isFull() {
    return !!(document.fullscreenElement || document.webkitFullscreenElement) || pseudoFull;
  }
  function fsUi() {
    var on = isFull();
    if (fsBtn) {
      fsBtn.innerHTML = on ? ICON_COMPRESS : ICON_EXPAND;
      fsBtn.title = on ? 'Exit full screen (Esc)' : 'Full screen';
    }
    setTimeout(function () { fit(); }, 150);        // the map box has a new size: redraw to fit it
    setTimeout(function () { fit(); }, 500);
  }
  function pseudoEnter() {
    try {
      var f = window.frameElement;
      if (!f) { return; }
      pseudoCss = f.style.cssText;
      [['position', 'fixed'], ['top', '0'], ['left', '0'], ['width', '100vw'], ['height', '100vh'],
       ['z-index', '999999'], ['background', '#fff']].forEach(function (kv) { f.style.setProperty(kv[0], kv[1], 'important'); });
      pseudoFull = true;
      fsUi();
    } catch (e) { /* the host page blocks it: nothing more we can do */ }
  }
  function enterFull() {
    var el = document.documentElement, req = el.requestFullscreen || el.webkitRequestFullscreen;
    if (req) {
      try {
        var r = req.call(el);
        if (r && r.catch) { r.catch(pseudoEnter); }
        return;
      } catch (e) { /* fall through */ }
    }
    pseudoEnter();
  }
  function exitFull() {
    if (pseudoFull) {
      try { window.frameElement.style.cssText = pseudoCss; } catch (e) { /* ignore */ }
      pseudoFull = false;
      fsUi();
      return;
    }
    var ex = document.exitFullscreen || document.webkitExitFullscreen;
    if (ex) { ex.call(document); }
  }
  var fsCtl = L.control({position: 'topleft'});
  fsCtl.onAdd = function () {
    var div = L.DomUtil.create('div', 'leaflet-bar fs-ctl');
    fsBtn = L.DomUtil.create('a', '', div);
    fsBtn.href = '#'; fsBtn.title = 'Full screen'; fsBtn.setAttribute('role', 'button');
    fsBtn.setAttribute('aria-label', 'Full screen'); fsBtn.innerHTML = ICON_EXPAND;
    L.DomEvent.disableClickPropagation(div);
    L.DomEvent.on(fsBtn, 'click', function (e) { L.DomEvent.preventDefault(e); if (isFull()) { exitFull(); } else { enterFull(); } });
    return div;
  };
  fsCtl.addTo(map);
  document.addEventListener('fullscreenchange', fsUi);
  document.addEventListener('webkitfullscreenchange', fsUi);
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && pseudoFull && !e.defaultPrevented) { exitFull(); } });

  map.on('zoomend', layout);
  window.addEventListener('resize', fit);
  fit();
  setTimeout(fit, 300);                    // the iframe finishes sizing a moment after it appears
  loadStates(0);
})();
</script></body></html>
"""


# Machine type -> icon + colour, guessed from the machine's UID name (e.g. "HAZIRA-RST - 8 - 2024").
# To change a rule or add a type, edit machine_kind() below - it is the only place.
def machine_kind(uid) -> tuple:
    """Return (type name, icon, colour) for a machine UID."""
    s = re.sub(r"[-_()/]+", " ", str(uid).lower())
    s = re.sub(r"\s+", " ", s)

    def has(*words):
        return any(re.search(r"\b" + w + r"\b", s) for w in words)

    if has("trailer"):
        return ("Trailer", "\U0001F69B", "#7c3aed")
    if has("crane"):
        return ("Crane", "\U0001F3D7\ufe0f", "#d97706")
    if has("reach", "stacker", "rst", "rsl", "rs"):
        return ("Reach stacker", "\U0001F69C", "#2563eb")
    if has("fork", "forklift", "hyster", "lift"):
        return ("Forklift", "\U0001F4E6", "#16a34a")
    if has("itv", "ech", "kalmar", "kamlar", "uch"):
        return ("Terminal tractor", "\U0001F69A", "#0891b2")
    if re.search(r"ltr|tanker|bowser", s):
        return ("Diesel bowser", "\u26FD", "#dc2626")
    if has("ton"):
        return ("Crane", "\U0001F3D7\ufe0f", "#d97706")
    if has("sany", "xcmg"):
        return ("Reach stacker", "\U0001F69C", "#2563eb")
    return ("Machine", "\u2699\ufe0f", "#64748b")


def machine_short_name(uid) -> str:
    """UID without the site prefix, for the small tag under each icon."""
    parts = str(uid).split("-", 1)
    short = parts[1].strip() if len(parts) == 2 and parts[1].strip() else str(uid)
    return re.sub(r"^\d{2}-\d{2}-", "", short)


def machine_months(df, n: int = 3, today=None) -> dict:
    """{UID: [one dict per month]} for the latest n months in the monthly summary (oldest first).

    Each month dict: label, partial (month still running), hmr, kmr, diesel, avg, avgSrc ('dash' = the
    dashboard's own average, 'calc' = worked out here), breakdown (hours).  Missing numbers are None.
    Machines that run on kilometres (trailers) get an 'isKm' flag and their average is km per litre."""
    import pandas as pd

    def num(v):
        v = pd.to_numeric(v, errors="coerce")
        return None if pd.isna(v) else float(v)

    d = df.copy()
    d["Month Start"] = pd.to_datetime(d["Month Start"])
    months = sorted(d["Month Start"].unique())[-n:]
    now = pd.Timestamp(today) if today is not None else pd.Timestamp.today()
    key = d.assign(_k=d["UID"].astype(str)).set_index(["_k", "Month Start"])
    key = key[~key.index.duplicated(keep="last")]
    out = {}
    for uid in d["UID"].astype(str).unique():
        rows = []
        for m in months:
            r = key.loc[(uid, m)] if (uid, m) in key.index else None
            get = (lambda c: num(r[c]) if (r is not None and c in r.index) else None)
            rows.append({"label": pd.Timestamp(m).strftime("%b-%Y"),
                         "partial": bool(pd.Timestamp(m).year == now.year and pd.Timestamp(m).month == now.month),
                         "hmr": get("Total HMR"), "kmr": get("Total KMR"), "diesel": get("Total Diesel Issued"),
                         "lph": get("Avg Diesel LPH"), "kmpl": get("Avg KMPL"), "bd": get("Breakdown Hours")})
        is_km = (sum((x["kmr"] or 0) for x in rows) > 0) and (sum((x["hmr"] or 0) for x in rows) == 0)
        for x in rows:
            lph, kmpl = x.pop("lph"), x.pop("kmpl")
            dsl, hmr, kmr = x["diesel"] or 0, x["hmr"] or 0, x["kmr"] or 0
            if is_km:
                avg, src = (kmpl, "dash") if (kmpl or 0) > 0 else ((kmr / dsl, "calc") if kmr > 0 and dsl > 0 else (None, None))
            else:
                avg, src = (lph, "dash") if (lph or 0) > 0 else ((dsl / hmr, "calc") if hmr > 0 and dsl > 0 else (None, None))
            x["avg"], x["avgSrc"], x["isKm"] = avg, src, is_km
        out[uid] = rows
    return out


_MACHINES_IN_HOVER = re.compile(r"Machines?:\s*(\d+)", re.I)


def _leaflet_html(points, height):
    data = []
    for p in points:
        hover = str(p.get("hover", p["Site"]))
        if p.get("machines") is not None:
            machines = int(p["machines"])
        else:                                   # older callers only put the count inside the hover text
            m = _MACHINES_IN_HOVER.search(hover)
            machines = int(m.group(1)) if m else 1
        units = []
        for u in (p.get("units") or []):
            units.append({"uid": str(u.get("uid", "")), "short": str(u.get("short", u.get("uid", ""))),
                          "kind": str(u.get("kind", "Machine")), "icon": str(u.get("icon", "\u2699\ufe0f")),
                          "color": str(u.get("color", "#64748b")),
                          "hmr": float(u.get("hmr") or 0), "diesel": float(u.get("diesel") or 0),
                          "months": list(u.get("months") or [])})
        if units:
            machines = len(units)
        data.append({"name": str(p["Site"]), "lat": float(p["Latitude"]), "lon": float(p["Longitude"]),
                     "machines": machines, "units": units})

    inline = None
    try:
        if STATE_GEOJSON_FILE.is_file():
            inline = json.loads(STATE_GEOJSON_FILE.read_text(encoding="utf-8"))
    except Exception:
        inline = None

    def dump(obj):
        return json.dumps(obj, ensure_ascii=False).replace("</", "<\\/")

    return (_LEAFLET_TEMPLATE
            .replace("__DATA__", dump(data))
            .replace("__STATE_URLS__", dump(STATE_GEOJSON_URLS))
            .replace("__STATE_INLINE__", dump(inline))
            .replace("__PIN__", PIN_COLOR)
            .replace("__BRAND__", BRAND))


def render_fleet_map(points, height=470):
    """Draw the fleet map (states + dots + names). Call inside a st.container(border=True).

    points: list of dicts with Site, Latitude, Longitude and machines (a whole number).
    """
    if MAP_MODE == "geo":
        fig = fleet_map_figure(points, height=height, mode="geo")
        st.plotly_chart(fig, config=MAP_CONFIG, **STRETCH)
        return
    import streamlit.components.v1 as components
    components.html(_leaflet_html(points, height), height=height, scrolling=False)