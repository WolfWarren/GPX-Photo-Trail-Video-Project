#!/usr/bin/env python3
"""
build_video.py

Renders an animated MP4 video of the trail: a marker traces the route
on a map, and at each photo's location the animation PAUSES and the
photo takes over almost the full frame (on a dark card background,
with its timestamp shown) for a few seconds before the trail resumes.

Photos that were taken close together on the trail crossfade directly
into each other instead of detouring back to the map in between.

Requires: matplotlib, pillow, numpy, scipy, gpxpy, and ffmpeg installed
on your system (ffmpeg must be on PATH — check with `ffmpeg -version`).

NO ARGUMENTS NEEDED — same folder convention as trail_matcher.py:

    GPX Project/
        trail_matcher.py
        build_map.py
        build_video.py
        YourTrail.gpx
        trail_matches.json     <- run trail_matcher.py first
        photos/

Run:
    python trail_matcher.py     (if you haven't already)
    python build_video.py

Output: trail_video.mp4, written next to this script.
"""

import datetime
import glob
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile

import gpxpy
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.gridspec import GridSpec
from matplotlib import patheffects
from matplotlib.colors import LinearSegmentedColormap, to_rgb
from matplotlib.patches import Circle, FancyBboxPatch, Polygon
from matplotlib.transforms import Affine2D
import numpy as np
from PIL import Image, ImageOps
from scipy.ndimage import gaussian_filter1d

try:
    import pillow_heif
    pillow_heif.register_heif_opener()  # lets PIL open .heic/.heif files transparently
except ImportError:
    pass  # HEIC photos will fail to load with a clear error if this isn't installed

try:
    import contextily as ctx
    HAVE_CONTEXTILY = True
except ImportError:
    HAVE_CONTEXTILY = False

try:
    import openpyxl
    HAVE_OPENPYXL = True
except ImportError:
    HAVE_OPENPYXL = False

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
MATCHES_FILE = os.path.join(SCRIPT_DIR, "trail_matches.json")
EXCEL_FILE = os.path.join(SCRIPT_DIR, "trail_photos.xlsx")
OUTPUT_FILE = os.path.join(SCRIPT_DIR, "trail_video.mp4")

# ---- Tunables ----------------------------------------------------------
DRAFT_MODE = False              # True = fast low-res preview render, see below.
                                 # Flip back to False for your final, full-quality render.

# ---- Draft-mode defaults. The DRAFT PREVIEW section of the Settings tab in
# trail_photos.xlsx overrides all of these, so you normally don't edit them here. ----
DRAFT_SCALE = 0.4               # fraction of the normal Video Width/Height (0.4 = 40% each way,
                                 # ~16% of the pixels). Raise it if text is too small to read.
DRAFT_FPS = 10                  # frames per second in draft (final render uses FPS below)
DRAFT_MAX_SEC = 20              # stop the draft after this many seconds of video.
                                 # None or 0 = render the whole video.
DRAFT_USE_BASEMAP = False       # True = fetch real map tiles in draft too (slower, needs internet)

FPS = 30
FIG_W, FIG_H = 12.8, 7.2       # 1280x720 at 100 dpi
TRAIL_SPEED_MPS = 25           # animated "walking" pace along the map, in meters/second
                                 # of video — NOT real hiking speed, just how fast the
                                 # trail-drawing animation moves. Higher = faster.
TRAIL_DURATION_TARGET_SEC = None  # if set, overrides TRAIL_SPEED_MPS: total seconds the
                                 # whole hike's trail-drawing animation should take
MIN_MOVE_SEC = 0.6             # a move leg is never shorter than this, even for tiny gaps
MAX_MOVE_SEC = 6.0             # ...or longer than this, even for huge gaps
CLOSE_PHOTO_SEC = 0.5          # if the trail animation between two photos would take less
                                 # than this many seconds, skip it and crossfade directly
PAUSE_SEC = 3.0                # seconds the video holds fully on each photo
FADE_SEC = 0.5                 # crossfade duration between two close-together photos
FADE_IN_SEC = 0.5              # seconds a photo takes to fade in when it's shown
FADE_OUT_SEC = 0.5             # seconds a photo takes to fade out when it's replaced
SMOOTHING = 3.0                # gaussian smoothing sigma, in GPX points (higher = smoother)
SMOOTH_POINTS = 800            # number of points on the resampled curve
USE_BASEMAP = True             # fetch real map tiles behind the trail (needs internet)
BASEMAP_PROVIDER = "CartoDB.DarkMatter"  # matches the dark theme used elsewhere
BASEMAP_ZOOM = None            # None = automatic: matched to the video size (see auto_basemap_zoom)
BASEMAP_MAX_ZOOM = {"CartoDB.DarkMatter": 20, "Esri.WorldImagery": 19, "OpenTopoMap": 17}
AUTO_MAX_TILES = 120           # automatic detail never downloads more map tiles than this
BASEMAP_STYLE_MAP = {
    "dark": "CartoDB.DarkMatter",
    "satellite": "Esri.WorldImagery",
    "topo": "OpenTopoMap",
}

def _draft_fig_size(w_in, h_in):
    """Scale a figure size (inches, 100 dpi) down by DRAFT_SCALE, keeping the
    pixel dimensions even (required by the H.264 yuv420p encoder)."""
    w_px = max(96, int(round(w_in * 100 * DRAFT_SCALE / 2)) * 2)
    h_px = max(96, int(round(h_in * 100 * DRAFT_SCALE / 2)) * 2)
    return w_px / 100, h_px / 100


COLORS = {
    "bg": "#14201A",
    "panel": "#1B2A21",
    "line": "#2C3F32",
    "sage": "#8FA687",
    "amber": "#C68B4A",
    "parchment": "#E9E2D0",
    "font": "#E9E2D0",
}
MAP_ZOOM = 1.0                  # >1 = zoom in tighter than the auto-fit framing, <1 = zoom out
MAP_PADDING_LR = 5.0            # empty space kept on EACH side (left & right) of the trail,
                                 # as a percent of the map area's width, at Map Zoom 1.0
MAP_PADDING_TB = 5.0            # same, for the top and bottom, as a percent of its height
PHOTO_SPOT_SIZE = 32            # size of the small pins marking photo locations on the map
TRAIL_LINE_WIDTH = 0.38         # percent of frame width — thickness of the "completed" trail line
TRAIL_SMOOTHING = True          # False = skip GPS-jitter smoothing, use the raw track shape
UNIT = "feet"                   # "metric" (meters) or "feet" — controls on-screen stats/labels
DEFAULT_TRAIL_FLAT_SEC = None   # fallback trail-leg seconds when a photo has no per-row
                                 # Time Before/After AND isn't in the spreadsheet at all
SHOW_TITLE = True               # show the trail name at the top of the map
TRAIL_TITLE_OVERRIDE = None     # None = use the .gpx file's own name
SHOW_ELEVATION = True           # show the elevation profile
ELEVATION_STYLE = "strip"       # "strip" (own panel below map) or "overlay" (on the map)
ELEVATION_OPACITY = 0.5         # 0 = fully see-through, 1 = fully solid (overlay style only)
ELEVATION_LOOK = "photo pins"   # "photo pins" or "soft area"
ELEVATION_MIN_RANGE = 50.0      # smallest height range shown (feet, or meters if Unit is metric)
PHOTO_FRACS = []                # where each photo sits along the trail (0-1); set when rendering
PREVIEW_SELECTOR = None         # preview_frames.py sets this: a function that picks which frames to draw
PHOTO_MAX_PX = None             # shrink photos to this many pixels (longest side) when loading, e.g. for previews
MAP_HEADING_MODE = "north"      # "north" (default), "fixed" (a number of degrees) or "auto" (best fit)
MAP_HEADING = 0.0               # degrees: the compass direction that points UP on screen (0 = north up)
SHOW_COMPASS = False
COMPASS_STYLE = "rose"          # "rose" or "minimal"
COMPASS_POSITION = "bottom-left"
COMPASS_SIZE = 7.0              # diameter, percent of frame width
SHOW_TIME = True                # show the photo's timestamp pill in the upper-right corner
ANIMATE_ZOOM = False            # True = camera starts wide and zooms in toward each photo
ZOOM_IN_SEC = 2.0               # Animate Zoom: seconds the opening zoom-in takes (the marker waits at the
                                 # start if the first leg is shorter than this); 0 = zoom during the first leg
TRAIL_EDGE_SOFTNESS = 0.0       # soft see-through edge added around the trail line, in line widths (0 = off)
TRAIL_EDGE_FADE = 2.5           # how fast the soft edge fades out (1 = evenly, higher = more see-through sooner)
ANIMATE_ZOOM_AMOUNT = 2.0       # Animate Zoom: how many times closer than the normal (Map Zoom)
                                 # view the camera gets at its tightest (1 = no zoom, 2 = twice as close)

TITLE_POSITION = "top-left"
TITLE_BACKGROUND = False
TIME_POSITION = "top-right"
TIME_BACKGROUND = False
SHOW_DISTANCE_TRACKER = "no"    # "no", "map", "photos" or "both" -- live distance-so-far counter
DISTANCE_TRACKER_DISPLAY = "text"     # "text" (text only), "bar" (progress bar only) or "bar + text"
DISTANCE_TRACKER_TEXT = "distance"    # what the text says: "distance", "of total" or "remaining"
DISTANCE_TRACKER_FONT_NAME = None     # None = the main Font Name
TRACKER_SIZE_MULT = 1.0               # distance tracker text size, as a multiple of the main FONT_SIZE
DISTANCE_TRACKER_DECIMALS = 2         # digits after the decimal point in the counter (0-3)
DISTANCE_BAR_STYLE = "pill"           # "pill" (rounded, gradient) or "ticks" (pill with distance tick marks)
DISTANCE_BAR_PERCENT = True           # show the percent complete beside the label ("bar + text")
DISTANCE_BAR_WIDTH = 25.0       # progress bar length, percent of frame width
DISTANCE_BAR_THICKNESS = 1.0    # progress bar thickness, percent of frame width
DISTANCE_TRACKER_POSITION = "top-right"
DISTANCE_TRACKER_BACKGROUND = False
TOTAL_DIST_M = 0.0              # set at render time from the trail's total length
INTRO_TEXT_POSITION = "center"
INTRO_TOP_PADDING = 0.0          # percent of frame height, extra breathing room above the
                                 # intro text block when it is positioned at the top

INTRO_LEN_SEC = 3.0              # establishing-shot length at the start of the video, 0 = off
INTRO_SHOW_NAME = True
INTRO_SHOW_DISTANCE = True
INTRO_SHOW_DATE = False
INTRO_DATE_TEXT = ""                 # typed date text; blank = worked out from the earliest photo
INTRO_FADE_IN = True
INTRO_STYLE = "map"             # "map" (wide establishing shot) or "backdrop" (solid color)
INTRO_BACKDROP_COLOR = "#000000"
EXIT_LEN_SEC = 3.0               # completed-trail length at the end of the video, 0 = off
EXIT_FADE_OUT = True

FONT_NAME = "serif"
FONT_SIZE = 1.8                  # percent of frame width

# Per-location overrides -- None means "use the main FONT_NAME/FONT_SIZE above"
TITLE_FONT_NAME = None
TIME_FONT_NAME = None
INTRO_FONT_NAME = None
# Text sizes are all multiples of the one base FONT_SIZE (percent of frame width):
TITLE_BOLD = True                     # which text is drawn in bold
INTRO_NAME_BOLD = True
INTRO_DETAILS_BOLD = False
TIME_BOLD = False
TRACKER_BOLD = False
TITLE_SIZE_MULT = 1.0
INTRO_SIZE_MULT = 1.0
TIME_SIZE_MULT = 1.0                  # photo-time caption size, as a multiple of the base Font Size
FONT_OUTLINE = True
FONT_OUTLINE_COLOR = "#14201A"
FONT_OUTLINE_SIZE = 0.27         # percent of frame width

TRACKER_SIZE = 1.4               # percent of frame width
TRACKER_COLOR = "#C68B4A"
TRACKER_OUTLINE_COLOR = "#14201A"
TRACKER_OUTLINE_PCT = 12.0        # outline thickness as a percent of the marker's size
PHOTO_SPOT_OUTLINE_COLOR = "#14201A"
PHOTO_SPOT_OUTLINE_PCT = 12.0     # outline thickness as a percent of the pin's size
PHOTO_FILL_STYLE = "pad"        # "pad" = photo always fully visible, may show a margin on
                                 # one side; "crop" = fills the frame completely, may crop
                                 # a little off the photo's edges

# Photo card layout — fractions of the figure. Since the backdrop is fully
# opaque during a photo pause, the card can use almost the entire frame.
MARGIN_SIDE = 0.01              # photo card side margin
MARGIN_TOP = 0.01                # photo card top margin
MARGIN_BOTTOM = 0.01             # photo card bottom margin
TEXT_MARGIN = 0.025             # a little extra breathing room for title/caption text
TEXT_MARGIN_X = None            # left/right margin only; None = use TEXT_MARGIN
TEXT_MARGIN_Y = None            # top/bottom margin only; None = use TEXT_MARGIN
# -------------------------------------------------------------------------


def _text_pts(multiplier):
    """Point size for a piece of text: the one base Font Size (percent of frame
    width) times that element's size multiplier."""
    return pct_to_pts(FONT_SIZE) * multiplier


def pct_to_pts(pct):
    """Convert a percent-of-frame-width value into actual matplotlib points
    (1/72 inch), using the CURRENT FIG_W — so line widths, outlines, and
    font sizes stay proportionally correct no matter what Video Width/
    Height is set to, instead of looking smaller on a bigger canvas."""
    return (pct / 100) * FIG_W * 72


def find_gpx_file():
    gpx_files = glob.glob(os.path.join(SCRIPT_DIR, "*.gpx"))
    if not gpx_files:
        sys.exit(f"ERROR: No .gpx file found in {SCRIPT_DIR}")
    return gpx_files[0]


def load_track(gpx_path):
    with open(gpx_path, "r", encoding="utf-8") as f:
        gpx = gpxpy.parse(f)
    lats, lons, eles = [], [], []
    for track in gpx.tracks:
        for segment in track.segments:
            for pt in segment.points:
                lats.append(pt.latitude)
                lons.append(pt.longitude)
                eles.append(pt.elevation if pt.elevation is not None else 0)
    name = gpx.tracks[0].name if gpx.tracks else "Trail"
    return np.array(lats), np.array(lons), np.array(eles), name


def smooth_track(lats, lons, eles):
    """Smooth GPS jitter out of the track with a Gaussian moving average
    (unless TRAIL_SMOOTHING is off, in which case the raw shape is kept),
    then resample to a denser, evenly-spaced set of points for a fluid
    animation line either way."""
    n = len(lats)
    if n < 4:
        return lats, lons, eles

    keep = [0]
    for i in range(1, n):
        if np.hypot(lats[i] - lats[keep[-1]], lons[i] - lons[keep[-1]]) > 1e-7:
            keep.append(i)
    lats, lons, eles = lats[keep], lons[keep], eles[keep]
    n = len(lats)
    if n < 4:
        return lats, lons, eles

    if TRAIL_SMOOTHING:
        lats_sm = gaussian_filter1d(lats, sigma=SMOOTHING, mode="nearest")
        lons_sm = gaussian_filter1d(lons, sigma=SMOOTHING, mode="nearest")
    else:
        lats_sm, lons_sm = lats, lons

    d = np.zeros(n)
    d[1:] = np.cumsum(np.hypot(np.diff(lats_sm), np.diff(lons_sm)))
    if d[-1] == 0:
        return lats_sm, lons_sm, eles
    u = d / d[-1]

    u_fine = np.linspace(0, 1, SMOOTH_POINTS)
    lats_fine = np.interp(u_fine, u, lats_sm)
    lons_fine = np.interp(u_fine, u, lons_sm)
    eles_fine = np.interp(u_fine, u, eles)

    return lats_fine, lons_fine, eles_fine


def resolve_photo_path(photo_path):
    """Relative photo paths are relative to the project folder; absolute ones are used as is."""
    return os.path.join(SCRIPT_DIR, photo_path)


def load_matches():
    if not os.path.isfile(MATCHES_FILE):
        sys.exit(f"ERROR: {MATCHES_FILE} not found.\nRun trail_matcher.py first.")
    with open(MATCHES_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


# Settings that were renamed: old name -> new name (so older spreadsheets keep working).
LEGACY_SETTING_NAMES = {
    "Close Photo Time": "Crossfade Cutoff Time",
    "Tracker Size": "Marker Size",
    "Tracker Color": "Marker Color",
    "Tracker Outline Color": "Marker Outline Color",
}


def load_excel_settings():
    """Read every settings tab (everything except Photos and Help) from trail_photos.xlsx (if present)
    and return a dict of {setting_name: value}. Missing sheet/file = empty
    dict, which means every setting just keeps its script default. Heading
    rows (no value, no notes) are skipped."""
    if not HAVE_OPENPYXL or not os.path.isfile(EXCEL_FILE):
        return {}
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
        settings = {}
        for sheet_name in wb.sheetnames:
            if sheet_name in ("Photos", "Help"):
                continue
            for row in wb[sheet_name].iter_rows(min_row=2, values_only=True):
                if row and row[0] and not (row[1] is None and (len(row) < 3 or row[2] is None)):
                    settings[row[0]] = row[1]
        for old_name, new_name in LEGACY_SETTING_NAMES.items():
            if old_name in settings and new_name not in settings:
                settings[new_name] = settings[old_name]
        return settings
    except Exception as e:
        print(f"NOTE: couldn't read the Settings tabs ({e}), using script defaults.")
        return {}


def apply_settings(settings):
    """Apply the Settings tab on top of this script's built-in defaults."""
    global PAUSE_SEC, FADE_IN_SEC, FADE_OUT_SEC, MAP_ZOOM, UNIT, MAP_PADDING_LR, MAP_PADDING_TB
    global DRAFT_MODE, DRAFT_SCALE, DRAFT_FPS, DRAFT_MAX_SEC, DRAFT_USE_BASEMAP
    global FPS, OUTPUT_FILE, USE_BASEMAP, BASEMAP_ZOOM, CLOSE_PHOTO_SEC, FADE_SEC
    global SHOW_TITLE, TRAIL_TITLE_OVERRIDE, SHOW_ELEVATION, SHOW_TIME, ANIMATE_ZOOM, BASEMAP_PROVIDER
    global FIG_W, FIG_H, PHOTO_SPOT_SIZE
    global MARGIN_SIDE, MARGIN_TOP, MARGIN_BOTTOM
    global TRAIL_LINE_WIDTH, TRAIL_SMOOTHING
    global INTRO_LEN_SEC, INTRO_SHOW_NAME, INTRO_SHOW_DISTANCE, INTRO_SHOW_DATE, INTRO_FADE_IN, INTRO_DATE_TEXT
    global EXIT_LEN_SEC, EXIT_FADE_OUT
    global FONT_NAME, FONT_SIZE, FONT_OUTLINE, FONT_OUTLINE_COLOR, FONT_OUTLINE_SIZE
    global TITLE_FONT_NAME, TIME_FONT_NAME, INTRO_FONT_NAME, TEXT_MARGIN, TEXT_MARGIN_X, TEXT_MARGIN_Y
    global TITLE_SIZE_MULT, INTRO_SIZE_MULT, TIME_SIZE_MULT, TRACKER_SIZE_MULT
    global TITLE_BOLD, INTRO_NAME_BOLD, INTRO_DETAILS_BOLD, TIME_BOLD, TRACKER_BOLD
    global TRACKER_SIZE, TRACKER_COLOR, TRACKER_OUTLINE_COLOR, TRACKER_OUTLINE_PCT
    global PHOTO_SPOT_OUTLINE_COLOR, PHOTO_SPOT_OUTLINE_PCT
    global PHOTO_FILL_STYLE, ELEVATION_STYLE, ELEVATION_OPACITY, ELEVATION_LOOK, ELEVATION_MIN_RANGE
    global MAP_HEADING_MODE, MAP_HEADING, SHOW_COMPASS, COMPASS_STYLE, COMPASS_POSITION, COMPASS_SIZE
    global ANIMATE_ZOOM_AMOUNT, TITLE_POSITION, TIME_POSITION, INTRO_TEXT_POSITION
    global INTRO_TOP_PADDING
    global TITLE_BACKGROUND, TIME_BACKGROUND
    global SHOW_DISTANCE_TRACKER, DISTANCE_TRACKER_DISPLAY, DISTANCE_TRACKER_TEXT, DISTANCE_TRACKER_POSITION, DISTANCE_TRACKER_BACKGROUND
    global DISTANCE_BAR_WIDTH, DISTANCE_BAR_THICKNESS, DISTANCE_BAR_STYLE, DISTANCE_BAR_PERCENT
    global DISTANCE_TRACKER_FONT_NAME, DISTANCE_TRACKER_DECIMALS
    global ZOOM_IN_SEC, TRAIL_EDGE_SOFTNESS, TRAIL_EDGE_FADE
    global INTRO_STYLE, INTRO_BACKDROP_COLOR
    global TRAIL_SPEED_MPS, TRAIL_DURATION_TARGET_SEC
    global MIN_MOVE_SEC, MAX_MOVE_SEC

    def as_float(key, current):
        val = settings.get(key)
        try:
            return float(val) if val is not None and val != "" else current
        except (TypeError, ValueError):
            print(f"NOTE: Settings tab value for '{key}' ({val!r}) isn't a number, ignoring it.")
            return current

    def as_color(key, current):
        val = settings.get(key)
        if isinstance(val, str) and val.strip():
            return val.strip()
        return current

    def as_bool(key, current):
        val = settings.get(key)
        if isinstance(val, str) and val.strip().lower() in ("yes", "no", "true", "false", "on", "off"):
            return val.strip().lower() in ("yes", "true", "on")
        return current

    # ---- frame rate + draft preview (decided first: they affect everything below) ----
    fps_val = as_float("Frame Rate", None)
    if fps_val is not None:
        if 1 <= fps_val <= 120:
            FPS = int(round(fps_val))
        else:
            print(f"NOTE: Frame Rate ({fps_val}) should be between 1 and 120 — keeping {FPS}.")
    DRAFT_MODE = as_bool("Draft Mode", DRAFT_MODE)
    draft_size = as_float("Draft Size", None)
    if draft_size is not None:
        DRAFT_SCALE = min(1.0, max(0.05, draft_size / 100))
    DRAFT_FPS = max(1, int(round(as_float("Draft Frame Rate", DRAFT_FPS))))
    draft_len = as_float("Draft Length", None)
    if draft_len is not None:
        DRAFT_MAX_SEC = draft_len if draft_len > 0 else None
    DRAFT_USE_BASEMAP = as_bool("Draft Map Tiles", DRAFT_USE_BASEMAP)

    PAUSE_SEC = as_float("Default Time Photo", PAUSE_SEC)
    FADE_SEC = as_float("Photo Crossfade", FADE_SEC)
    FADE_IN_SEC = as_float("Photo Fade In", FADE_IN_SEC)
    FADE_OUT_SEC = as_float("Photo Fade Out", FADE_OUT_SEC)
    MAP_ZOOM = as_float("Map Zoom", MAP_ZOOM)
    MAP_PADDING_LR = as_float("Map Padding Left/Right", MAP_PADDING_LR)
    MAP_PADDING_TB = as_float("Map Padding Top/Bottom", MAP_PADDING_TB)
    for _name, _val in (("Map Padding Left/Right", MAP_PADDING_LR),
                        ("Map Padding Top/Bottom", MAP_PADDING_TB)):
        if not 0 <= _val < 40:
            print(f"NOTE: {_name} should be between 0 and 40 (percent) — using 5 instead.")
            if _name.endswith("Left/Right"):
                MAP_PADDING_LR = 5.0
            else:
                MAP_PADDING_TB = 5.0
    if MAP_ZOOM <= 0:
        print("NOTE: Map Zoom must be positive — ignoring the value in the Settings tab.")
        MAP_ZOOM = 1.0

    padding_pct = as_float("Frame Padding", None)
    if padding_pct is not None:
        if 0 <= padding_pct <= 25:
            MARGIN_SIDE = MARGIN_TOP = MARGIN_BOTTOM = padding_pct / 100
        else:
            print(f"NOTE: Frame Padding ({padding_pct}) looks out of range — expected roughly "
                  f"0-25 (percent). Keeping the current margin instead.")

    TRAIL_LINE_WIDTH = as_float("Trail Line Width", TRAIL_LINE_WIDTH)
    if TRAIL_LINE_WIDTH <= 0:
        print("NOTE: Trail Line Width must be positive — ignoring the value in the Settings tab.")
        TRAIL_LINE_WIDTH = 3.5

    TRAIL_SMOOTHING = as_bool("Trail Smoothing", TRAIL_SMOOTHING)

    unit_val = settings.get("Unit")
    if isinstance(unit_val, str) and unit_val.strip().lower() in ("metric", "feet"):
        UNIT = unit_val.strip().lower()

    CLOSE_PHOTO_SEC = max(0.0, as_float("Crossfade Cutoff Time", CLOSE_PHOTO_SEC))
    detail_val = as_float("Map Detail", None)
    BASEMAP_ZOOM = int(round(detail_val)) if detail_val and detail_val > 0 else None

    # Video size: Video Width and Video Height can be typed, or one can be left BLANK and the
    # Video Shape (mobile vertical / mobile horizontal / square) fills it in.
    width_px = as_float("Video Width", None)
    height_px = as_float("Video Height", None)
    shape = None
    shape_txt = settings.get("Video Shape")
    if isinstance(shape_txt, str):
        low = shape_txt.strip().lower()
        shape = ("custom" if "custom" in low else "photos" if "photo" in low else "vertical" if "vertical" in low
                 else "horizontal" if "horizontal" in low else "3x4" if ("3x4" in low or "portrait" in low)
                 else "square" if "square" in low else None)
    ratios = {"vertical": (9, 16), "horizontal": (16, 9), "3x4": (3, 4), "square": (1, 1)}
    default_dims = {"vertical": (1080, 1920), "horizontal": (1920, 1080), "3x4": (960, 1280),
                    "square": (1080, 1080)}
    if shape == "photos":
        # The shape of the photos (width : height) as saved by trail_matcher.py — only the ratio matters.
        pr = None
        try:
            with open(MATCHES_FILE, "r", encoding="utf-8") as f:
                pr = json.load(f).get("photo_ratio")
        except Exception:
            pr = None
        if pr and len(pr) == 2 and pr[0] > 0 and pr[1] > 0:
            ratios["photos"] = (pr[0], pr[1])
            long_side = 1280
            default_dims["photos"] = ((long_side * pr[0] / pr[1], long_side) if pr[0] <= pr[1]
                                      else (long_side, long_side * pr[1] / pr[0]))
        else:
            print("NOTE: Video Shape 'photo ratio' needs a trail_matches.json from the latest "
                  "trail_matcher.py — using 3x4 instead. Run trail_matcher.py again.")
            shape = "3x4"
    have_w = bool(width_px and width_px > 0)
    have_h = bool(height_px and height_px > 0)
    if have_w and have_h:
        pass                                        # both typed: use them, the shape isn't needed
    elif have_w or have_h:
        rw, rh = ratios.get(shape, (16, 9))
        if shape is None:
            print("NOTE: only one of Video Width / Video Height is filled in and no Video Shape is "
                  "chosen — assuming a 16:9 (mobile horizontal) shape for the other.")
        elif shape == "custom":
            print("NOTE: Video Shape 'custom' uses BOTH Video Width and Video Height — only one is filled in, "
                  "so assuming a 16:9 (mobile horizontal) shape for the other.")
        if have_w:
            height_px = width_px * rh / rw
        else:
            width_px = height_px * rw / rh
    elif shape == "custom":
        print("NOTE: Video Shape 'custom' needs Video Width and Video Height typed in — using the default size.")
        width_px = height_px = None
    elif shape:
        width_px, height_px = default_dims[shape]
    else:
        width_px = height_px = None                 # nothing set: the script's default size
    if width_px and height_px:
        width_px = int(round(width_px / 2)) * 2     # video encoders need even pixel sizes
        height_px = int(round(height_px / 2)) * 2
        FIG_W, FIG_H = width_px / 100, height_px / 100

    if DRAFT_MODE:
        # Draft preview: small frames, low frame rate, optional length cap.
        FIG_W, FIG_H = _draft_fig_size(FIG_W, FIG_H)
        FPS = DRAFT_FPS
        OUTPUT_FILE = os.path.join(SCRIPT_DIR, "trail_video_draft.mp4")
        print(f"*** DRAFT MODE is ON: {int(round(DRAFT_SCALE * 100))}% size, {FPS} fps, "
              + (f"first {DRAFT_MAX_SEC:g}s only" if DRAFT_MAX_SEC else "full length")
              + ". Set Draft Mode to 'off' on the Settings tab for the real render. ***\n")

    # Photo Spot Size is entered as a percent of frame width, so the dots
    # stay visually consistent no matter what Video Width/Height is set to
    # — convert to matplotlib's marker-area units now that FIG_W is final.
    spot_pct = as_float("Photo Spot Size", None)
    if spot_pct is not None and spot_pct > 0:
        diameter_pts = (spot_pct / 100) * FIG_W * 72
        PHOTO_SPOT_SIZE = diameter_pts ** 2
    elif spot_pct is not None:
        print("NOTE: Photo Spot Size must be positive — ignoring the value in the Settings tab.")

    SHOW_TITLE = as_bool("Show Title", SHOW_TITLE)
    SHOW_ELEVATION = as_bool("Show Elevation", SHOW_ELEVATION)
    SHOW_TIME = as_bool("Show Time", SHOW_TIME)
    ANIMATE_ZOOM = as_bool("Animate Zoom", ANIMATE_ZOOM)

    style_val = settings.get("Background Style")
    tiles_wanted = True
    if isinstance(style_val, str) and style_val.strip().lower() in ("none", "plain"):
        tiles_wanted = False
    elif isinstance(style_val, str) and style_val.strip().lower() in BASEMAP_STYLE_MAP:
        BASEMAP_PROVIDER = BASEMAP_STYLE_MAP[style_val.strip().lower()]
    elif isinstance(style_val, str) and style_val.strip():
        print(f"NOTE: Background Style '{style_val}' isn't one of "
              f"{list(BASEMAP_STYLE_MAP)} — keeping the current basemap.")
    USE_BASEMAP = tiles_wanted and (not DRAFT_MODE or DRAFT_USE_BASEMAP)
    title_val = settings.get("Trail Title")
    if isinstance(title_val, str) and title_val.strip():
        TRAIL_TITLE_OVERRIDE = title_val.strip()

    COLORS["sage"] = as_color("Trail Color", COLORS["sage"])
    COLORS["amber"] = as_color("Completed Color", COLORS["amber"])
    COLORS["font"] = as_color("Font Color", COLORS["font"])
    COLORS["parchment"] = as_color("Photo Spot Color", COLORS["parchment"])
    COLORS["bg"] = as_color("Background Color", COLORS["bg"])
    COLORS["panel"] = COLORS["bg"]

    INTRO_LEN_SEC = as_float("Intro Length", INTRO_LEN_SEC)
    INTRO_SHOW_NAME = as_bool("Intro Show Trail Name", INTRO_SHOW_NAME)
    INTRO_SHOW_DISTANCE = as_bool("Intro Show Distance", INTRO_SHOW_DISTANCE)
    INTRO_SHOW_DATE = as_bool("Intro Show Date", INTRO_SHOW_DATE)
    date_val = settings.get("Intro Date")
    if isinstance(date_val, (datetime.date, datetime.datetime)):
        INTRO_DATE_TEXT = date_val.strftime("%b %d, %Y").replace(" 0", " ")
    elif date_val is None:
        INTRO_DATE_TEXT = ""
    else:
        INTRO_DATE_TEXT = str(date_val).strip()
    INTRO_FADE_IN = as_bool("Intro Fade In", INTRO_FADE_IN)
    EXIT_LEN_SEC = as_float("Exit Length", EXIT_LEN_SEC)
    EXIT_FADE_OUT = as_bool("Exit Fade Out", EXIT_FADE_OUT)

    font_val = settings.get("Font Name")
    if isinstance(font_val, str) and font_val.strip().lower() in ("serif", "sans-serif", "monospace"):
        FONT_NAME = font_val.strip().lower()
    elif isinstance(font_val, str) and font_val.strip():
        print(f"NOTE: Font Name '{font_val}' isn't 'serif', 'sans-serif', or 'monospace' — "
              f"keeping the current font.")
    TITLE_BOLD = as_bool("Title Bold", TITLE_BOLD)
    INTRO_NAME_BOLD = as_bool("Intro Name Bold", INTRO_NAME_BOLD)
    INTRO_DETAILS_BOLD = as_bool("Intro Details Bold", INTRO_DETAILS_BOLD)
    TIME_BOLD = as_bool("Time Bold", TIME_BOLD)
    TRACKER_BOLD = as_bool("Distance Tracker Bold", TRACKER_BOLD)

    margin_pct = as_float("Text Margin", TEXT_MARGIN * 100)
    if 0 <= margin_pct <= 25:
        TEXT_MARGIN = margin_pct / 100
    else:
        print(f"NOTE: Text Margin ({margin_pct}) should be between 0 and 25 (percent) — keeping {TEXT_MARGIN * 100:g}.")

    # Optional separate margins; blank = use Text Margin for that direction.
    for _name, _which in (("Text Margin Left/Right", "X"), ("Text Margin Top/Bottom", "Y")):
        _val = as_float(_name, None)
        if _val is None:
            _new = None
        elif 0 <= _val <= 25:
            _new = _val / 100
        else:
            print(f"NOTE: {_name} ({_val}) should be between 0 and 25 (percent) — using Text Margin instead.")
            _new = None
        if _which == "X":
            TEXT_MARGIN_X = _new
        else:
            TEXT_MARGIN_Y = _new

    # Text sizes can be typed as a pixel size ("24px") instead of the usual percent / multiplier.
    ref_width_px = width_px or 1280      # the Video Width the pixel sizes refer to

    def px_value(raw):
        if isinstance(raw, str) and raw.strip().lower().endswith("px"):
            try:
                return float(raw.strip()[:-2].strip())
            except ValueError:
                return None
        return None

    font_px = px_value(settings.get("Font Size"))
    if font_px is not None and font_px > 0:
        FONT_SIZE = font_px / ref_width_px * 100
    else:
        FONT_SIZE = as_float("Font Size", FONT_SIZE)
    if FONT_SIZE <= 0:
        print("NOTE: Font Size must be positive — ignoring the value in the Settings tab.")
        FONT_SIZE = 17
    FONT_OUTLINE = as_bool("Font Outline", FONT_OUTLINE)
    FONT_OUTLINE_COLOR = as_color("Font Outline Color", FONT_OUTLINE_COLOR)
    FONT_OUTLINE_SIZE = as_float("Font Outline Size", FONT_OUTLINE_SIZE)

    def as_font_name(key, current):
        val = settings.get(key)
        if isinstance(val, str) and val.strip().lower() in ("serif", "sans-serif", "monospace"):
            return val.strip().lower()
        elif isinstance(val, str) and val.strip():
            print(f"NOTE: {key} '{val}' isn't 'serif', 'sans-serif', or 'monospace' -- "
                  f"falling back to the main Font Name.")
        return current

    TITLE_FONT_NAME = as_font_name("Title Font Name", None)
    def size_mult(name, default):
        px = px_value(settings.get(name))
        if px is not None and px > 0 and FONT_SIZE > 0:
            v = (px / ref_width_px * 100) / FONT_SIZE      # an exact pixel size -> multiplier
        else:
            v = as_float(name, default)
        if not 0.1 <= v <= 6:
            print(f"NOTE: {name} ({v}) should be between 0.1 and 6 — using {default}.")
            return default
        return v
    TITLE_SIZE_MULT = size_mult("Title Size Multiplier", TITLE_SIZE_MULT)
    TIME_FONT_NAME = as_font_name("Time Font Name", None)
    TIME_SIZE_MULT = size_mult("Time Size Multiplier", TIME_SIZE_MULT)
    DISTANCE_TRACKER_FONT_NAME = as_font_name("Distance Tracker Font Name", None)
    TRACKER_SIZE_MULT = size_mult("Distance Tracker Size Multiplier", TRACKER_SIZE_MULT)
    DISTANCE_TRACKER_DECIMALS = int(min(3, max(0, round(as_float("Distance Tracker Decimals", DISTANCE_TRACKER_DECIMALS)))))
    INTRO_FONT_NAME = as_font_name("Intro Font Name", None)
    INTRO_SIZE_MULT = size_mult("Intro Size Multiplier", INTRO_SIZE_MULT)

    TRACKER_SIZE = as_float("Marker Size", TRACKER_SIZE)
    if TRACKER_SIZE <= 0:
        print("NOTE: Marker Size must be positive — ignoring the value in the Settings tab.")
        TRACKER_SIZE = 1.4
    TRACKER_COLOR = as_color("Marker Color", TRACKER_COLOR)
    TRACKER_OUTLINE_COLOR = as_color("Marker Outline Color", TRACKER_OUTLINE_COLOR)
    TRACKER_OUTLINE_PCT = min(60.0, max(0.0, as_float("Marker Outline Percent", TRACKER_OUTLINE_PCT)))
    PHOTO_SPOT_OUTLINE_COLOR = as_color("Photo Spot Outline Color", PHOTO_SPOT_OUTLINE_COLOR)
    PHOTO_SPOT_OUTLINE_PCT = min(60.0, max(0.0, as_float("Photo Spot Outline Percent", PHOTO_SPOT_OUTLINE_PCT)))

    photo_fill_val = settings.get("Photo Fill Style")
    if isinstance(photo_fill_val, str) and photo_fill_val.strip().lower() in ("crop", "pad"):
        PHOTO_FILL_STYLE = photo_fill_val.strip().lower()

    elev_style_val = settings.get("Elevation Style")
    if isinstance(elev_style_val, str) and elev_style_val.strip().lower() in ("strip", "overlay"):
        ELEVATION_STYLE = elev_style_val.strip().lower()

    ELEVATION_OPACITY = as_float("Elevation Opacity", ELEVATION_OPACITY)
    ELEVATION_OPACITY = max(0.0, min(1.0, ELEVATION_OPACITY))
    look_val = settings.get("Elevation Look")
    if isinstance(look_val, str) and look_val.strip().lower() in ("photo pins", "soft area"):
        ELEVATION_LOOK = look_val.strip().lower()
    ELEVATION_MIN_RANGE = max(0.0, as_float("Elevation Min Range", ELEVATION_MIN_RANGE))

    # Map orientation + compass
    MAP_HEADING_MODE, MAP_HEADING = "north", 0.0
    heading_val = settings.get("Map Heading")
    if isinstance(heading_val, (int, float)) and not isinstance(heading_val, bool):
        MAP_HEADING_MODE, MAP_HEADING = "fixed", ((float(heading_val) + 180) % 360) - 180
    elif isinstance(heading_val, str) and heading_val.strip():
        ht = heading_val.strip().lower().replace("°", "").replace("degrees", "").replace("deg", "").strip()
        if ht == "auto":
            MAP_HEADING_MODE = "auto"
        elif ht in ("north", "n", "north up"):
            pass
        else:
            try:
                MAP_HEADING_MODE, MAP_HEADING = "fixed", ((float(ht) + 180) % 360) - 180
            except ValueError:
                print(f"NOTE: Map Heading '{heading_val}' isn't north, auto or a number of degrees — using north up.")
    SHOW_COMPASS = as_bool("Show Compass", SHOW_COMPASS)
    cs_val = settings.get("Compass Style")
    if isinstance(cs_val, str) and cs_val.strip().lower() in ("rose", "minimal"):
        COMPASS_STYLE = cs_val.strip().lower()
    cp_val = settings.get("Compass Position")
    if isinstance(cp_val, str) and cp_val.strip():
        COMPASS_POSITION = cp_val.strip().lower()
    COMPASS_SIZE = min(30.0, max(1.0, as_float("Compass Size", COMPASS_SIZE)))

    ANIMATE_ZOOM_AMOUNT = as_float("Animate Zoom Amount", ANIMATE_ZOOM_AMOUNT)
    if ANIMATE_ZOOM_AMOUNT <= 0:
        print("NOTE: Animate Zoom Amount must be positive — ignoring the value in the Settings tab.")
        ANIMATE_ZOOM_AMOUNT = 2.0

    TITLE_POSITION = settings.get("Title Position", TITLE_POSITION) or TITLE_POSITION
    TITLE_BACKGROUND = as_bool("Title Background", TITLE_BACKGROUND)
    TIME_POSITION = settings.get("Time Position", TIME_POSITION) or TIME_POSITION
    TIME_BACKGROUND = as_bool("Time Background", TIME_BACKGROUND)

    ZOOM_IN_SEC = max(0.0, as_float("Zoom In Time", ZOOM_IN_SEC))
    TRAIL_EDGE_SOFTNESS = min(5.0, max(0.0, as_float("Trail Edge Softness", TRAIL_EDGE_SOFTNESS)))
    TRAIL_EDGE_FADE = min(8.0, max(0.5, as_float("Trail Edge Fade", TRAIL_EDGE_FADE)))

    tracker_val = settings.get("Show Distance Tracker")
    if isinstance(tracker_val, str) and tracker_val.strip():
        tv = tracker_val.strip().lower()
        if tv in ("yes", "true"):
            tv = "both"
        if tv in ("no", "false", "map", "photos", "both"):
            SHOW_DISTANCE_TRACKER = "no" if tv == "false" else tv
        else:
            print(f"NOTE: Show Distance Tracker '{tracker_val}' isn't one of no/map/photos/both — keeping '{SHOW_DISTANCE_TRACKER}'.")
    # What to show (text / bar / bar + text) and what the text says are separate settings.
    # An older sheet may still have the single "Distance Tracker Style" row; honor it if so.
    legacy_dt = settings.get("Distance Tracker Style")
    if isinstance(legacy_dt, str) and legacy_dt.strip().lower() in ("distance", "of total", "remaining", "bar", "bar + text"):
        ld = legacy_dt.strip().lower()
        if ld in ("bar", "bar + text"):
            DISTANCE_TRACKER_DISPLAY = ld
            DISTANCE_TRACKER_TEXT = "of total"
        else:
            DISTANCE_TRACKER_DISPLAY = "text"
            DISTANCE_TRACKER_TEXT = ld
    display_dt = settings.get("Distance Tracker Display")
    if isinstance(display_dt, str) and display_dt.strip():
        dd = display_dt.strip().lower()
        if dd in ("text", "text only", "bar", "bar + text"):
            DISTANCE_TRACKER_DISPLAY = "text" if dd == "text only" else dd
        else:
            print(f"NOTE: Distance Tracker Display '{display_dt}' isn't one of text/bar/bar + text — keeping '{DISTANCE_TRACKER_DISPLAY}'.")
    text_dt = settings.get("Distance Tracker Text")
    if isinstance(text_dt, str) and text_dt.strip():
        if text_dt.strip().lower() in ("distance", "of total", "remaining"):
            DISTANCE_TRACKER_TEXT = text_dt.strip().lower()
        else:
            print(f"NOTE: Distance Tracker Text '{text_dt}' isn't one of distance/of total/remaining — keeping '{DISTANCE_TRACKER_TEXT}'.")
    DISTANCE_TRACKER_POSITION = settings.get("Distance Tracker Position", DISTANCE_TRACKER_POSITION) or DISTANCE_TRACKER_POSITION
    DISTANCE_TRACKER_BACKGROUND = as_bool("Distance Tracker Background", DISTANCE_TRACKER_BACKGROUND)
    bar_style_val = settings.get("Distance Bar Style")
    if isinstance(bar_style_val, str) and bar_style_val.strip().lower() in ("pill", "ticks"):
        DISTANCE_BAR_STYLE = bar_style_val.strip().lower()
    DISTANCE_BAR_PERCENT = as_bool("Distance Bar Percent", DISTANCE_BAR_PERCENT)
    DISTANCE_BAR_WIDTH = min(90.0, max(2.0, as_float("Distance Bar Width", DISTANCE_BAR_WIDTH)))
    DISTANCE_BAR_THICKNESS = min(10.0, max(0.2, as_float("Distance Bar Thickness", DISTANCE_BAR_THICKNESS)))
    INTRO_TEXT_POSITION = settings.get("Intro Text Position", INTRO_TEXT_POSITION) or INTRO_TEXT_POSITION
    INTRO_TOP_PADDING = as_float("Intro Top Padding", INTRO_TOP_PADDING)

    style_val = settings.get("Intro Style")
    if isinstance(style_val, str) and style_val.strip().lower() in ("map", "backdrop"):
        INTRO_STYLE = style_val.strip().lower()
    INTRO_BACKDROP_COLOR = as_color("Intro Backdrop Color", INTRO_BACKDROP_COLOR)

    TRAIL_SPEED_MPS = as_float("Trail Speed", TRAIL_SPEED_MPS)
    if TRAIL_SPEED_MPS <= 0:
        print("NOTE: Trail Speed must be positive — ignoring the value in the Settings tab.")
        TRAIL_SPEED_MPS = 25
    duration_val = as_float("Trail Duration Target", None)
    TRAIL_DURATION_TARGET_SEC = duration_val if duration_val and duration_val > 0 else None

    # A blank Min / Max Leg Time on the sheet means "no limit" (that is how to get one steady speed
    # on every leg). Sheets from before this change may still carry Constant Trail Speed = on.
    if "Min Leg Time" in settings:
        v = as_float("Min Leg Time", None)
        MIN_MOVE_SEC = max(0.0, v) if v is not None else 0.0
    if "Max Leg Time" in settings:
        v = as_float("Max Leg Time", None)
        MAX_MOVE_SEC = v if (v is not None and v > 0) else float("inf")
    if as_bool("Constant Trail Speed", False):
        MIN_MOVE_SEC, MAX_MOVE_SEC = 0.0, float("inf")
    if MAX_MOVE_SEC < MIN_MOVE_SEC:
        print("NOTE: Max Leg Time is smaller than Min Leg Time — ignoring the limits.")
        MIN_MOVE_SEC, MAX_MOVE_SEC = 0.0, float("inf")


def _num(v):
    """A spreadsheet cell as a float, or None if blank / not a number."""
    if v is None or v == "":
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def load_excel_overrides():
    """Read the Photos tab of trail_photos.xlsx (if present) and return
    {photo_name: overrides}. Columns are found by their header names, so
    older sheets (Time Before / Time After / Adj Lat) still work. Anything
    left blank means 'use the default' — this only returns what was
    actually filled in. The '(end of trail)' row's Trail Time is returned
    under that name (time for the final stretch after the last photo)."""
    if not HAVE_OPENPYXL or not os.path.isfile(EXCEL_FILE):
        return {}

    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb["Photos"] if "Photos" in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}
    header = [str(c).strip().lower() if c is not None else "" for c in rows[0]]

    def find(*names):
        for nm in names:
            if nm in header:
                return header.index(nm)
        return None

    c_name = find("photo name")
    c_num = find("photo #")
    c_len = find("display length")
    c_trail = find("trail time", "time before")
    c_after = find("time after")
    c_lat = find("map lat", "adj lat")
    c_lon = find("map long", "adj long")
    if c_name is None:
        c_name = 0

    def cell(row, idx):
        return row[idx] if idx is not None and idx < len(row) else None

    overrides = {}
    for row in rows[1:]:
        name = cell(row, c_name)
        if not name:
            continue
        overrides[name] = {
            "photo_num": cell(row, c_num),
            "display_length": _num(cell(row, c_len)),
            "time_before": _num(cell(row, c_trail)),
            "time_after": _num(cell(row, c_after)),
            "adj_lat": cell(row, c_lat),
            "adj_lon": cell(row, c_lon),
        }
    return overrides


def order_photos(photos):
    """Final visit order. Automatic order is the order the matcher listed
    the photos (the order they were taken). A 'Photo #' typed on the Photos
    tab forces that photo into that slot (1 = first in the video); photos
    with no number fill the remaining slots in automatic order."""
    n = len(photos)
    slots = [None] * n
    for p in photos:
        raw = p.get("photo_num")
        if raw in (None, ""):
            continue
        try:
            num = int(round(float(raw)))
        except (TypeError, ValueError):
            print(f"NOTE: Photo # for {p['name']} ({raw!r}) isn't a number — ignoring it.")
            continue
        if not 1 <= num <= n:
            print(f"NOTE: Photo # {num} for {p['name']} is outside 1-{n} — ignoring it.")
            continue
        if slots[num - 1] is not None:
            print(f"NOTE: {p['name']} and {slots[num - 1]['name']} both want position {num} — "
                  f"keeping {slots[num - 1]['name']} there; {p['name']} goes in automatic order.")
            continue
        slots[num - 1] = p
    placed = {id(sl) for sl in slots if sl is not None}
    rest = iter([p for p in photos if id(p) not in placed])
    return [sl if sl is not None else next(rest) for sl in slots]


def nearest_fraction(lat, lon, lats, lons, hint_frac=None, window=0.12):
    """Find the fraction-along-trail of the closest point on the (smoothed)
    track to (lat, lon) — used when a spreadsheet Adj Lat/Long override
    needs to be translated back into a trail position.

    On a loop or out-and-back trail, the same coordinates can appear at
    multiple points along the track (e.g. the outbound and return legs
    pass through the same spot). Without a hint, a plain nearest-point
    search can snap to the WRONG pass — which shows up as the trail
    animation suddenly running backward to reach that photo. If hint_frac
    is given (the photo's own matched position before the override), the
    search is restricted to nearby points on the track first, and only
    falls back to a global search if nothing is close enough within that
    window."""
    n = len(lats)
    if hint_frac is not None:
        lo = max(0, int((hint_frac - window) * (n - 1)))
        hi = min(n - 1, int((hint_frac + window) * (n - 1)))
        d_local = np.hypot(lats[lo:hi + 1] - lat, lons[lo:hi + 1] - lon)
        if len(d_local) and d_local.min() < 0.0015:  # roughly ~150m in degrees, generous
            return (lo + int(np.argmin(d_local))) / max(1, n - 1)

    d = np.hypot(lats - lat, lons - lon)
    idx = int(np.argmin(d))
    return idx / max(1, n - 1)


def format_timestamp(iso_string):
    """Turn an ISO timestamp into a friendly time-only display string,
    e.g. '4:26 PM'. Returns '' if there's nothing to show."""
    if not iso_string:
        return ""
    try:
        dt = datetime.datetime.fromisoformat(iso_string)
        return dt.strftime("%-I:%M %p")
    except ValueError:
        try:
            dt = datetime.datetime.fromisoformat(iso_string)
            return dt.strftime("%I:%M %p").lstrip("0")
        except Exception:
            return ""


def latlon_to_mercator(lat, lon):
    """Convert WGS84 lat/lon (degrees) to Web Mercator x/y (meters, EPSG:3857)."""
    R = 6378137.0
    x = np.radians(lon) * R
    y = R * np.log(np.tan(np.pi / 4 + np.radians(lat) / 2))
    return x, y


def auto_basemap_zoom(tight_view_w_merc, west, south, east, north):
    """Choose the map-tile zoom level for 'Map Detail: blank' (automatic).

    The map should be at least as sharp as the video: one map pixel for every
    video pixel at the tightest view the camera reaches. That's capped by what
    the map provider offers and by AUTO_MAX_TILES (so a camera that starts very
    far out doesn't download an enormous area). Returns (zoom, tile_count, wanted_zoom)."""
    px = max(1.0, FIG_W * 100)
    wanted = int(math.ceil(math.log2(156543.03392 * px / max(tight_view_w_merc, 1.0))))
    provider_max = BASEMAP_MAX_ZOOM.get(BASEMAP_PROVIDER, 18)
    z = max(8, min(wanted, provider_max))
    x0, y0 = latlon_to_mercator(south, west)
    x1, y1 = latlon_to_mercator(north, east)
    w_m, h_m = abs(x1 - x0), abs(y1 - y0)

    def tiles(zz):
        tile_m = 40075016.686 / (2 ** zz)
        return (int(math.ceil(w_m / tile_m)) + 1) * (int(math.ceil(h_m / tile_m)) + 1)

    while z > 8 and tiles(z) > AUTO_MAX_TILES:
        z -= 1
    return z, tiles(z), wanted


def fetch_basemap(lats, lons):
    """Fetch a single static basemap tile image covering the trail's extent,
    in Web Mercator. Returns (image_array, (xmin, xmax, ymin, ymax)) or
    (None, None) if unavailable (no internet, contextily missing, etc)."""
    if not USE_BASEMAP or not HAVE_CONTEXTILY:
        return None, None

    lon_pad = (lons.max() - lons.min()) * 0.3 or 0.001
    lat_pad = (lats.max() - lats.min()) * 0.3 or 0.001
    west, east = lons.min() - lon_pad, lons.max() + lon_pad
    south, north = lats.min() - lat_pad, lats.max() + lat_pad

    tight_w = None   # width (Mercator meters) of the tightest view the camera reaches
    # Also cover the full fitted camera view (it grows on whichever axis the
    # video frame is taller/wider than the trail), at the widest zoom used,
    # plus a margin -- otherwise portrait frames show flat bars of
    # background color above and below the satellite image.
    try:
        mx0, my0 = latlon_to_mercator(lats.min(), lons.min())
        mx1, my1 = latlon_to_mercator(lats.max(), lons.max())
        cxm, cym = (mx0 + mx1) / 2, (my0 + my1) / 2
        half_w0, half_h0 = (mx1 - mx0) / 2, (my1 - my0) / 2
        rot_c = None
        if MAP_HEADING:
            tx, ty = latlon_to_mercator(lats, lons)
            rx, ry = _rotate_xy(tx, ty, MAP_HEADING, cxm, cym)
            half_w0, half_h0 = (rx.max() - rx.min()) / 2, (ry.max() - ry.min()) / 2
            rot_c = ((rx.max() + rx.min()) / 2, (ry.max() + ry.min()) / 2)
        hw = max(half_w0, 1.0) / (1 - 2 * MAP_PADDING_LR / 100)
        hh = max(half_h0, 1.0) / (1 - 2 * MAP_PADDING_TB / 100)
        aspect = get_map_panel_aspect()
        if hw / hh >= aspect:
            hh = hw / aspect
        else:
            hw = hh * aspect
        zoom_tight = MAP_ZOOM * (ANIMATE_ZOOM_AMOUNT if (ANIMATE_ZOOM and ANIMATE_ZOOM_AMOUNT > 1) else 1.0)
        tight_w = 2 * hw / max(zoom_tight, 1e-6)
        min_zoom = MAP_ZOOM * min(1.0, ANIMATE_ZOOM_AMOUNT) if ANIMATE_ZOOM else MAP_ZOOM
        min_zoom = min(min_zoom, 1.0)
        hw, hh = hw / min_zoom * 1.15, hh / min_zoom * 1.15
        if rot_c is not None:
            # a turned view can poke out in any direction: cover a square around its centre
            hw = hh = math.hypot(hw, hh)
            cxm, cym = (float(v) for v in _rotate_xy(rot_c[0], rot_c[1], -MAP_HEADING, cxm, cym))
        R = 6378137.0
        def _lon(x): return float(np.degrees(x / R))
        def _lat(y): return float(np.degrees(2 * np.arctan(np.exp(y / R)) - np.pi / 2))
        west, east = min(west, _lon(cxm - hw)), max(east, _lon(cxm + hw))
        south, north = min(south, _lat(cym - hh)), max(north, _lat(cym + hh))
    except Exception:
        pass

    try:
        provider = ctx.providers
        for part in BASEMAP_PROVIDER.split("."):
            provider = provider[part]
    except Exception as e:
        print(f"NOTE: Couldn't set up the map provider ({e}). Falling back to a plain background.")
        return None, None

    if BASEMAP_ZOOM:
        zoom_tries = [int(BASEMAP_ZOOM)]
    elif tight_w:
        z, n_tiles, wanted = auto_basemap_zoom(tight_w, west, south, east, north)
        note = "" if z >= wanted else f" (wanted {wanted}, limited by the map provider / tile cap)"
        print(f"Map Detail (automatic): zoom level {z} for a {int(FIG_W * 100)}-px-wide video, "
              f"about {n_tiles} tiles{note}.")
        zoom_tries = [z, z - 1, z - 2]      # step down if the provider lacks tiles that deep here
    else:
        zoom_tries = ["auto"]

    last_error = None
    for zt in zoom_tries:
        try:
            img, extent = ctx.bounds2img(west, south, east, north, zoom=zt, source=provider, ll=True)
            if zt != zoom_tries[0]:
                print(f"NOTE: map tiles weren't available at zoom {zoom_tries[0]} here; using {zt}.")
            return img, extent
        except Exception as e:
            last_error = e
    print(f"NOTE: Couldn't fetch basemap tiles ({last_error}). "
          f"Falling back to a plain background. Check your internet connection.")
    return None, None


def load_photo_corrected(path, max_px=None):
    """Load a photo and apply EXIF orientation correction, return as numpy array.
    max_px shrinks it so its longest side is at most that many pixels (drafts
    and storyboards don't need full-size phone photos)."""
    img = Image.open(path)
    img = ImageOps.exif_transpose(img)
    if max_px is None and DRAFT_MODE:
        max_px = 1000  # huge phone photos make every frame slow; draft doesn't need them
    if max_px:
        img.thumbnail((max_px, max_px))
    return np.array(img.convert("RGB"))


def check_ffmpeg():
    if shutil.which("ffmpeg") is None:
        sys.exit("ERROR: ffmpeg not found on PATH. Install it from https://ffmpeg.org/download.html "
                  "and make sure it's added to your system PATH, then try again.")


def print_map_fit(xs, ys, lats):
    """Explain, in one line, which side of the map is the tight one at Map
    Zoom 1.0 and how much empty space each side really ends up with. The
    padding settings are MINIMUMS: if the video's shape already leaves more
    room on a side than requested, that side's setting has no effect."""
    aspect = get_map_panel_aspect()
    if MAP_HEADING:
        xs, ys = _rotate_xy(xs, ys, MAP_HEADING, (xs.max() + xs.min()) / 2, (ys.max() + ys.min()) / 2)
    raw_w = max(xs.max() - xs.min(), 1.0)
    raw_h = max(ys.max() - ys.min(), 1.0)
    need_w = raw_w / (1 - 2 * MAP_PADDING_LR / 100)
    need_h = raw_h / (1 - 2 * MAP_PADDING_TB / 100)
    if need_w / need_h >= aspect:
        view_w, view_h, tight = need_w, need_w / aspect, "width"
    else:
        view_w, view_h, tight = need_h * aspect, need_h, "height"
    lr = (view_w - raw_w) / 2 / view_w * 100
    tb = (view_h - raw_h) / 2 / view_h * 100
    msg = (f"Map framing at Map Zoom 1.0: the {tight} is the tight side — empty space is "
           f"{lr:.1f}% on each of left/right and {tb:.1f}% on each of top/bottom.")
    if tight == "width" and tb > MAP_PADDING_TB:
        msg += (f" (Map Padding Top/Bottom = {MAP_PADDING_TB:g} has no effect: the video's "
                f"shape already leaves {tb:.1f}%.)")
    elif tight == "height" and lr > MAP_PADDING_LR:
        msg += (f" (Map Padding Left/Right = {MAP_PADDING_LR:g} has no effect: the video's "
                f"shape already leaves {lr:.1f}%.)")
    print(msg)

    # Real-world scale, so the zoom numbers mean something.
    def across(mercator_w):
        meters = mercator_w * float(np.cos(np.radians(np.mean(lats))))
        return f"{meters * 3.28084:,.0f} ft" if UNIT == "feet" else f"{meters:,.0f} m"
    start_w = view_w / MAP_ZOOM
    if ANIMATE_ZOOM:
        print(f"Animate Zoom: the camera starts showing about {across(start_w)} across and "
              f"zooms in to about {across(start_w / ANIMATE_ZOOM_AMOUNT)} across "
              f"({ANIMATE_ZOOM_AMOUNT:g}x closer).")
    elif MAP_ZOOM != 1.0:
        print(f"Map Zoom {MAP_ZOOM:g}: the view shows about {across(start_w)} across.")


def build_timeline(ordered_photos, total_dist_m, end_leg_sec=None):
    """Build a list of timeline events from photos already in their final
    visit order. Each entry in ordered_photos is a dict with at least:
    'index' (position in the photos list), 'frac', 'pause_sec'
    (or None), 'time_before' (or None), 'time_after' (or None) — the last
    two override how long the TRAIL ANIMATION runs on the way into/out of
    that photo (seconds), overriding the automatic distance-based timing.

    For the leg between two photos, photo A's 'time_after' and photo B's
    'time_before' both describe the same leg; A's time_after wins if both
    are set. Setting either one forces that leg to show trail movement
    even if the photos are close enough together to normally crossfade.

    Event kinds:
       {'kind': 'move', 'start': frac, 'end': frac, 'n': n_frames}
       {'kind': 'pause', 'frac', 'photo_i', 'n', 'fade_in', 'fade_out'}
       {'kind': 'crossfade', 'from': photo_i, 'to': photo_i, 'n': n_frames}
    """
    crossfade_frames = max(1, int(FADE_SEC * FPS))
    timeline = []

    def natural_sec(dist_m):
        """Seconds the trail animation would take for this distance, from
        Trail Speed / Trail Duration Target, before the Min/Max Leg Time clamp."""
        if TRAIL_DURATION_TARGET_SEC and total_dist_m > 0:
            speed = total_dist_m / TRAIL_DURATION_TARGET_SEC
        else:
            speed = TRAIL_SPEED_MPS
        return dist_m / speed if speed > 0 else 0

    def move_frames_for(dist_m):
        dur = natural_sec(dist_m)
        # Min/Max Leg Time now apply the same way in both modes — Duration
        # Target uses them as a sanity clamp too, so one unevenly-spaced
        # gap can't dominate the pacing.
        dur = max(MIN_MOVE_SEC, min(MAX_MOVE_SEC, dur))
        return max(1, int(round(dur * FPS))) if (MIN_MOVE_SEC == 0 and MAX_MOVE_SEC == float("inf")) else int(dur * FPS)

    prev_frac = 0.0
    for i, p in enumerate(ordered_photos):
        seg_dist = abs(p["frac"] - prev_frac) * total_dist_m

        leg_override_sec = None
        if i > 0:
            prev_after = ordered_photos[i - 1].get("time_after")
            leg_override_sec = prev_after if prev_after is not None else p.get("time_before")
        else:
            leg_override_sec = p.get("time_before")

        if leg_override_sec is not None and leg_override_sec <= 0:
            # 0 explicitly means "no trail shown here" — crossfade straight
            # from one photo to the next, same as two photos at the same spot.
            if i > 0:
                timeline.append({"kind": "crossfade", "from": ordered_photos[i - 1]["index"],
                                  "to": p["index"], "n": crossfade_frames})
                fade_in = False
                for ev in reversed(timeline):
                    if ev["kind"] == "pause":
                        ev["fade_out"] = False
                        break
            else:
                fade_in = True  # nothing to crossfade from before the first photo
        elif leg_override_sec is not None:
            # A positive Time Before/After wins over everything else — the
            # person asked for trail movement here, so show it. (Highest
            # priority: this always beats Trail Speed/Duration Target and
            # Default Time Trail alike.)
            timeline.append({"kind": "move", "start": prev_frac, "end": p["frac"],
                              "n": max(1, int(leg_override_sec * FPS))})
            fade_in = True
        elif natural_sec(seg_dist) >= CLOSE_PHOTO_SEC:
            # Time Before/After blank, and far enough apart to walk — this is
            # Trail Speed / Trail Duration Target's normal case, and always
            # wins over Default Time Trail here.
            timeline.append({"kind": "move", "start": prev_frac, "end": p["frac"],
                              "n": move_frames_for(seg_dist)})
            fade_in = True
        elif i > 0 and DEFAULT_TRAIL_FLAT_SEC is not None:
            # Close enough together that this would normally just crossfade
            # — Default Time Trail's one remaining job is to offer a flat
            # alternative here, for whenever you'd rather see a bit of trail
            # motion than an instant cut. This is the true lowest-priority
            # fallback: it never competes with Trail Speed/Duration Target.
            timeline.append({"kind": "move", "start": prev_frac, "end": p["frac"],
                              "n": max(1, int(DEFAULT_TRAIL_FLAT_SEC * FPS))})
            fade_in = True
        elif i > 0:
            timeline.append({"kind": "crossfade", "from": ordered_photos[i - 1]["index"],
                              "to": p["index"], "n": crossfade_frames})
            fade_in = False
            for ev in reversed(timeline):
                if ev["kind"] == "pause":
                    ev["fade_out"] = False
                    break
        else:
            fade_in = True

        pause_sec = p["pause_sec"] if p["pause_sec"] is not None else PAUSE_SEC
        timeline.append({"kind": "pause", "frac": p["frac"], "photo_i": p["index"],
                          "n": int(pause_sec * FPS), "fade_in": fade_in, "fade_out": True})
        prev_frac = p["frac"]

    if ordered_photos:
        trail_dist = (1.0 - prev_frac) * total_dist_m
        trailing_override = end_leg_sec if end_leg_sec is not None else ordered_photos[-1].get("time_after")
        if trailing_override is not None and trailing_override <= 0:
            pass  # 0 = no trailing trail movement at all
        elif trailing_override is not None:
            timeline.append({"kind": "move", "start": prev_frac, "end": 1.0,
                              "n": max(1, int(trailing_override * FPS))})
        elif natural_sec(trail_dist) >= CLOSE_PHOTO_SEC:
            timeline.append({"kind": "move", "start": prev_frac, "end": 1.0,
                              "n": move_frames_for(trail_dist)})

    return timeline


_panel_aspect_cache = {}


def elevation_uses_own_row():
    """True only when the elevation strip takes its own GridSpec row (i.e.
    ELEVATION_STYLE='strip'). In 'overlay' mode the map uses the full panel
    and elevation is drawn as a translucent inset on top of it instead."""
    return SHOW_ELEVATION and ELEVATION_STYLE == "strip"


def get_map_panel_aspect():
    """The map panel's true pixel width/height ratio, given the current
    figure size and whether the elevation strip is shown. This only
    depends on constant layout settings (not on any per-frame data), so
    it's computed once and cached rather than redone every frame."""
    key = (FIG_W, FIG_H, elevation_uses_own_row())
    if key in _panel_aspect_cache:
        return _panel_aspect_cache[key]

    scratch = plt.figure(figsize=(FIG_W, FIG_H), dpi=100)
    gs = GridSpec(2, 1, figure=scratch, height_ratios=[8.5, 1.5]) if elevation_uses_own_row() else GridSpec(1, 1, figure=scratch)
    ax = scratch.add_subplot(gs[0, :])
    scratch.subplots_adjust(left=MARGIN_SIDE, right=1 - MARGIN_SIDE,
                             top=1 - MARGIN_TOP,
                             bottom=MARGIN_BOTTOM, hspace=0.08)
    scratch.canvas.draw()
    bbox = ax.get_position()
    aspect = (bbox.width * FIG_W) / (bbox.height * FIG_H)
    plt.close(scratch)

    _panel_aspect_cache[key] = aspect
    return aspect


def smoothstep(t):
    """Ease-in-out curve (0 at t=0, 1 at t=1) — the 'smootherstep' variant, which
    is gentler at both ends than the classic smoothstep (no visible jolt as the
    camera starts or stops)."""
    t = max(0.0, min(1.0, t))
    return t * t * t * (t * (t * 6 - 15) + 10)


def plot_soft_line(ax, xs, ys, color, width_pts, alpha, zorder):
    """A line with an opaque core and, if Trail Edge Softness > 0, a see-through
    halo around it that fades out toward its outer edge. The halo is built from
    stacked strokes whose combined opacity follows (1 - u) ** Trail Edge Fade,
    where u runs 0 -> 1 from the core's edge to the halo's outer edge — so with
    a Fade above 1 the edges become see-through faster than an even ratio."""
    if TRAIL_EDGE_SOFTNESS > 0 and len(xs) > 1:
        # about one stroke per pixel of halo keeps the fade smooth (no visible bands)
        halo_px = TRAIL_EDGE_SOFTNESS * width_pts * 100 / 72
        n_layers = int(min(32, max(6, round(halo_px))))
        peak = 0.6 * alpha            # halo opacity right at the core's edge
        prev_target = 0.0
        for j in range(n_layers):     # outermost layer first
            r_outer = 1 - j / n_layers              # this layer's outer edge, as a fraction of the halo
            u = 1 - (j + 0.5) / n_layers            # middle of the ring it adds: 0 = core edge, 1 = outer edge
            target = peak * (1 - u) ** TRAIL_EDGE_FADE   # combined opacity wanted in this ring
            layer_alpha = 1 - (1 - target) / (1 - prev_target)
            prev_target = target
            width = width_pts * (1 + 2 * TRAIL_EDGE_SOFTNESS * r_outer)
            ax.plot(xs, ys, color=color, linewidth=width, alpha=max(layer_alpha, 0.0),
                    solid_capstyle="round", solid_joinstyle="round", zorder=zorder - 0.5)
    ax.plot(xs, ys, color=color, linewidth=width_pts, alpha=alpha, zorder=zorder)


def _rotate_xy(x, y, heading_deg, cx, cy):
    """Turn points counter-clockwise by heading_deg around (cx, cy)."""
    a = math.radians(heading_deg)
    c, sn = math.cos(a), math.sin(a)
    dx, dy = np.asarray(x, dtype=float) - cx, np.asarray(y, dtype=float) - cy
    return cx + c * dx - sn * dy, cy + sn * dx + c * dy


def best_fit_heading(xs, ys):
    """The heading (-90..+90 degrees, 1 degree steps) at which the trail fills the video frame
    largest after the Map Padding settings. Slightly prefers headings near north-up.
    Returns (heading, improvement) where improvement is the size gain over north-up (1.0 = none)."""
    aspect = get_map_panel_aspect()
    cx, cy = (xs.max() + xs.min()) / 2, (ys.max() + ys.min()) / 2

    def view_width(h):
        X, Y = _rotate_xy(xs, ys, h, cx, cy)
        need_w = max(X.max() - X.min(), 1.0) / (1 - 2 * MAP_PADDING_LR / 100)
        need_h = max(Y.max() - Y.min(), 1.0) / (1 - 2 * MAP_PADDING_TB / 100)
        return max(need_w, need_h * aspect)

    north = view_width(0.0)
    best_h, best_cost = 0.0, north
    for h in np.arange(-90.0, 90.01, 1.0):
        cost = view_width(h) * (1 + 0.002 * abs(h) / 90)
        if cost < best_cost:
            best_h, best_cost = float(h), cost
    return best_h, north / view_width(best_h)


def resolve_map_heading(xs, ys):
    """Settle the map heading for this render ('auto' works it out from the trail's shape, the
    video size and the map padding). Call once xs, ys (Mercator) are known."""
    global MAP_HEADING
    if MAP_HEADING_MODE == "auto":
        h, gain = best_fit_heading(np.asarray(xs), np.asarray(ys))
        if gain < 1.03:
            MAP_HEADING = 0.0
            print("Map Heading (auto): north up is already about the best fit.")
        else:
            MAP_HEADING = h
            print(f"Map Heading (auto): {h:+.0f} degrees (the compass direction pointing up) — the trail "
                  f"appears about {round((gain - 1) * 100)}% larger than north-up.")
    elif MAP_HEADING_MODE == "north":
        MAP_HEADING = 0.0
    return MAP_HEADING


def draw_compass(fig, alpha=1.0):
    """North indicator in a corner (Show Compass). 'rose' = four-point compass rose,
    'minimal' = an arrow with an N. It turns with the map so N always points to true north."""
    if not SHOW_COMPASS or alpha <= 0.01:
        return
    Wp, Hp = FIG_W * 100, FIG_H * 100
    r = COMPASS_SIZE / 100 * Wp / 2
    x, y, ha, va = resolve_anchor(COMPASS_POSITION)
    cx = x * Wp + (r if ha == "left" else -r if ha == "right" else 0)
    cy = y * Hp + (-r if va == "top" else r if va == "bottom" else 0)
    if va == "bottom":
        cy += _bottom_reserve_px()          # sit above the elevation panel, not on it
    a = min(alpha, 1.0)
    ang = math.radians(MAP_HEADING)
    ca, sa = math.cos(ang), math.sin(ang)
    R = lambda px, py: (cx + px * ca - py * sa, cy + px * sa + py * ca)     # turn with the map
    ax = overlay_axes(fig, zorder=29)
    amber, sage, ink = COLORS["amber"], COLORS["sage"], COLORS["font"]
    font = FONT_NAME
    if COMPASS_STYLE == "minimal":
        x0, y0 = R(0, -0.62 * r)
        x1, y1 = R(0, 0.5 * r)
        ax.plot([x0, x1], [y0, y1], color=ink, lw=max(1.5, r * 0.07), alpha=a, solid_capstyle="round", zorder=3)
        ax.add_patch(Polygon([R(0, 0.98 * r), R(-0.22 * r, 0.48 * r), R(0.22 * r, 0.48 * r)],
                             fc=ink, ec="none", alpha=a, zorder=3))
        nx, ny = R(0, 1.38 * r)
        ax.text(nx, ny, "N", color=ink, fontsize=max(6.0, r * 0.62 * 0.72), family=font, fontweight="bold",
                ha="center", va="center", alpha=a, zorder=4)
    else:
        ring = 0.72 * r
        ax.add_patch(Circle((cx, cy), ring * 1.02, fc=COLORS["bg"], ec=_mix_hex(COLORS["bg"], sage, 0.55),
                            lw=1.2, alpha=a * 0.85, zorder=1))
        for k, (deg, col) in enumerate(((0, amber), (90, sage), (180, sage), (270, sage))):
            t = math.radians(deg)
            ux, uy = -math.sin(t), math.cos(t)                    # unit vector of this point
            sx, sy = math.cos(t), math.sin(t)                     # perpendicular
            tip = R(ux * ring * 0.92, uy * ring * 0.92)
            lft = R(-sx * ring * 0.17 + ux * ring * 0.1, -sy * ring * 0.17 + uy * ring * 0.1)
            rgt = R(sx * ring * 0.17 + ux * ring * 0.1, sy * ring * 0.17 + uy * ring * 0.1)
            ax.add_patch(Polygon([tip, lft, (cx, cy), rgt], fc=col, ec="none", alpha=a * (1.0 if k == 0 else 0.75),
                                 zorder=3))
        for lab, (ux, uy) in (("N", (0, 1)), ("E", (1, 0)), ("S", (0, -1)), ("W", (-1, 0))):
            lx, ly = R(ux * r * 1.12, uy * r * 1.12)
            ax.text(lx, ly, lab, color=ink if lab == "N" else sage,
                    fontsize=max(6.0, r * (0.50 if lab == "N" else 0.36) * 0.72), family=font,
                    fontweight="bold", ha="center", va="center", alpha=a, zorder=4)
    ax.set_xlim(0, Wp)
    ax.set_ylim(0, Hp)


def _smooth_elevation(eles):
    """Elevation in the display unit (feet or meters), smoothed so GPS altitude noise doesn't look
    like hills."""
    e = np.asarray(eles, dtype=float) * (3.28084 if UNIT == "feet" else 1.0)
    win = max(5, len(e) // 30)
    win += (win + 1) % 2                      # odd window
    padded = np.pad(e, (win // 2, win // 2), mode="edge")
    return np.convolve(padded, np.ones(win) / win, mode="valid")


def draw_elevation(ax, eles, progress, idx):
    """The elevation profile, drawn into `ax` using axes fractions (0-1 both ways).
    Look 'photo pins': faint area, amber walked line, a pin for each photo (filled once
    passed), drop lines, and the current position. Look 'soft area': gradient fill under the
    walked part, a drop line and a value tag at the current position."""
    n = len(eles)
    e = _smooth_elevation(eles)
    lo, hi = float(e.min()), float(e.max())
    if hi - lo < ELEVATION_MIN_RANGE:
        c = (hi + lo) / 2
        lo, hi = c - ELEVATION_MIN_RANGE / 2, c + ELEVATION_MIN_RANGE / 2
    pad = (hi - lo) * 0.14
    lo, hi = lo - pad, hi + pad
    left, right, bottom, top = 0.075, 0.035, 0.30, 0.10
    X = lambda f: left + np.asarray(f) * (1 - left - right)
    Y = lambda v: bottom + (np.asarray(v) - lo) / (hi - lo) * (1 - bottom - top)
    frac = np.linspace(0, 1, n)
    xs_ = X(frac)
    ys_ = Y(e)
    i = min(max(idx, 0), n - 1)
    amber, sage, parch = COLORS["amber"], COLORS["sage"], COLORS["parchment"]
    walked = _mix_hex(amber, "#ffffff", 0.22)
    tick_pts = max(5.0, _text_pts(0.5))
    font = FONT_NAME
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)

    def gradient_fill(i0, i1, c_top, c_bot, a_top, a_bot):
        if i1 - i0 < 2:
            return
        xy = np.c_[xs_[i0:i1], ys_[i0:i1]]
        poly = Polygon(np.r_[[[xy[0, 0], bottom]], xy, [[xy[-1, 0], bottom]]], closed=True, fc="none", ec="none")
        ax.add_patch(poly)
        cm = LinearSegmentedColormap.from_list("elev", [c_bot, c_top])
        im = ax.imshow(np.linspace(0, 1, 96).reshape(-1, 1),
                       extent=(xy[:, 0].min(), xy[:, 0].max(), bottom, float(xy[:, 1].max()) + 0.01),
                       aspect="auto", cmap=cm, origin="lower", zorder=2)
        im.set_alpha(np.linspace(a_bot, a_top, 96).reshape(-1, 1))
        im.set_clip_path(poly)

    # faint baseline
    ax.plot([left, 1 - right], [bottom, bottom], color=_mix_hex(COLORS["bg"], sage, 0.4), lw=1, zorder=1)

    if ELEVATION_LOOK == "soft area":
        gradient_fill(i, n, sage, sage, 0.10, 0.0)
        gradient_fill(0, i + 1, _mix_hex(amber, "#ffffff", 0.25), _mix_hex(amber, "#000000", 0.3), 0.55, 0.04)
    else:
        gradient_fill(0, n, sage, sage, 0.14, 0.0)
    ax.plot(xs_[i:], ys_[i:], color=sage, lw=1.6, alpha=0.8, zorder=4, solid_capstyle="round")
    ax.plot(xs_[:i + 1], ys_[:i + 1], color=walked, lw=3.0, zorder=5, solid_capstyle="round")

    pin_pts = max(5.0, math.sqrt(max(PHOTO_SPOT_SIZE, 1.0)) * 1.15)
    if ELEVATION_LOOK == "photo pins":
        for f in PHOTO_FRACS:
            j = int(round(min(max(f, 0), 1) * (n - 1)))
            reached = f <= progress + 1e-9
            ax.plot([xs_[j], xs_[j]], [bottom, ys_[j]], color=amber if reached else sage, lw=0.8,
                    ls=(0, (2, 3)), alpha=0.7, zorder=3)
            ax.scatter([xs_[j]], [ys_[j]], s=pin_pts ** 2, zorder=7,
                       facecolor=parch if reached else COLORS["bg"],
                       edgecolor=amber if reached else sage, linewidths=1.5)
    else:
        ax.plot([xs_[i], xs_[i]], [bottom, ys_[i]], color=amber, lw=1, ls=(0, (3, 3)), alpha=0.8, zorder=3)

    dot_pts = max(6.0, (TRACKER_SIZE / 100) * FIG_W * 72 * 0.9)
    for k, a_ in ((3.4, 0.07), (2.5, 0.12), (1.8, 0.2)):
        ax.scatter([xs_[i]], [ys_[i]], s=(dot_pts * k) ** 2, color=amber, alpha=a_, linewidths=0, zorder=8)
    ax.scatter([xs_[i]], [ys_[i]], s=dot_pts ** 2, facecolor="#F4EBD8", edgecolor=amber, linewidths=2, zorder=9)

    # distance ticks under the baseline + height labels on the left
    factor, unit = _dist_units()
    total_u = TOTAL_DIST_M * factor
    if total_u > 0:
        step = _nice_interval(total_u)
        t = 0.0
        last = 0.0
        while t <= total_u + 1e-9:
            ax.text(X(t / total_u), bottom - 0.10, f"{t:g}", color=sage, fontsize=tick_pts, family=font,
                    ha="center", va="top", zorder=6)
            last = t
            t += step
        if (total_u - last) / total_u > 0.12:
            ax.text(X(1.0), bottom - 0.10, unit, color=sage, fontsize=tick_pts, family=font, ha="right",
                    va="top", zorder=6)
    ax.text(left - 0.01, float(Y(e.max())), f"{e.max():,.0f}", color=sage, fontsize=tick_pts, family=font,
            ha="right", va="center", zorder=6)
    ax.text(left - 0.01, float(Y(e.min())), f"{e.min():,.0f}", color=sage, fontsize=tick_pts, family=font,
            ha="right", va="center", zorder=6)

    if ELEVATION_LOOK == "photo pins":
        if PHOTO_FRACS:
            seen = sum(1 for f in PHOTO_FRACS if f <= progress + 1e-9)
            ax.text(1 - right, 1 - 0.04, f"photo {seen} of {len(PHOTO_FRACS)}", color=sage,
                    fontsize=tick_pts * 1.15, family=font, ha="right", va="top", zorder=6)
    else:
        ax.text(float(xs_[i]), min(0.98, float(ys_[i]) + 0.09), f"{e[i]:,.0f} {'ft' if UNIT == 'feet' else 'm'}",
                color=COLORS["font"], fontsize=tick_pts * 1.2, family=font, ha="center", va="bottom", zorder=10,
                bbox=dict(boxstyle="round,pad=0.35", fc=_mix_hex(COLORS["bg"], sage, 0.12), ec=amber, lw=1))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)


def draw_map_frame(fig, gs, lats, lons, eles, trail_name, progress,
                    basemap_img, basemap_extent, xs, ys, photo_xy, zoom_t=1.0,
                    show_corner_title=True):
    """zoom_t blends from 0 (wide/establishing view at MAP_ZOOM) to 1 (tight,
    ANIMATE_ZOOM_AMOUNT times closer, centered on the current marker position)
    — used for the animated camera pull-in when ANIMATE_ZOOM is on. When ANIMATE_ZOOM is
    off, the camera is always the static whole-trail view at MAP_ZOOM,
    regardless of zoom_t — it never pans to follow the marker.
    show_corner_title=False suppresses the small persistent corner title
    even if SHOW_TITLE is on — used during intro/exit, which have their own
    larger centered title text instead."""
    idx = min(len(lats) - 1, int(progress * (len(lats) - 1)))

    ax_map = fig.add_subplot(gs[0, :])
    ax_map.set_facecolor(COLORS["bg"])

    rot_center = None
    if MAP_HEADING:
        # Turn the whole map so the chosen direction points up (trail, pins and map imagery together).
        rot_center = ((xs.max() + xs.min()) / 2, (ys.max() + ys.min()) / 2)
        xs, ys = _rotate_xy(xs, ys, MAP_HEADING, *rot_center)
        photo_xy = [tuple(float(v) for v in _rotate_xy(px, py, MAP_HEADING, *rot_center)) for px, py in photo_xy]
    if basemap_img is not None:
        im_map = ax_map.imshow(basemap_img, extent=basemap_extent, origin="upper", zorder=1)
        if rot_center is not None:
            im_map.set_transform(Affine2D().rotate_deg_around(rot_center[0], rot_center[1], MAP_HEADING)
                                 + ax_map.transData)

    line_color = COLORS["amber"]
    trail_color = COLORS["sage"]

    tracker_diam_pts = (TRACKER_SIZE / 100) * FIG_W * 72
    tracker_s = tracker_diam_pts ** 2
    tracker_glow_s = (tracker_diam_pts * 1.65) ** 2

    plot_soft_line(ax_map, xs, ys, trail_color, pct_to_pts(TRAIL_LINE_WIDTH) * 0.7, 0.9, 2)
    plot_soft_line(ax_map, xs[:idx + 1], ys[:idx + 1], line_color, pct_to_pts(TRAIL_LINE_WIDTH), 1.0, 3)
    ax_map.scatter([xs[idx]], [ys[idx]], color=TRACKER_COLOR, s=tracker_s, zorder=5,
                    edgecolors=TRACKER_OUTLINE_COLOR, linewidths=max(0.0, tracker_diam_pts * TRACKER_OUTLINE_PCT / 100))
    ax_map.scatter([xs[idx]], [ys[idx]], color=TRACKER_COLOR, s=tracker_glow_s, zorder=4, alpha=0.3)

    for (px, py) in photo_xy:
        ax_map.scatter([px], [py], color=COLORS["parchment"], s=PHOTO_SPOT_SIZE, zorder=4,
                        alpha=0.9, edgecolors=PHOTO_SPOT_OUTLINE_COLOR, linewidths=max(0.0, math.sqrt(max(PHOTO_SPOT_SIZE, 1.0)) * PHOTO_SPOT_OUTLINE_PCT / 100))

    # Always center on the trail's TRUE bounding box (furthest north, south,
    # east, west the GPX track goes) -- never on the fetched basemap tile's
    # own extent, which can be off-center from the trail depending on how
    # the tile provider snapped/cropped the image.
    raw_half_w = (xs.max() - xs.min()) / 2
    raw_half_h = (ys.max() - ys.min()) / 2
    wide_cx = (xs.max() + xs.min()) / 2
    wide_cy = (ys.max() + ys.min()) / 2
    # Padding is a percent of the map area kept empty on EACH side of the
    # trail (left/right and top/bottom set separately).
    wide_half_w = max(raw_half_w, 1.0) / (1 - 2 * MAP_PADDING_LR / 100)
    wide_half_h = max(raw_half_h, 1.0) / (1 - 2 * MAP_PADDING_TB / 100)

    if ANIMATE_ZOOM:
        # Camera pans from the trail's overall center (wide) toward the
        # current marker position (tight), and zoom eases from the normal
        # Map Zoom view to ANIMATE_ZOOM_AMOUNT times closer, as zoom_t goes 0 -> 1.
        # Zoom is multiplicative to the eye, so interpolate it geometrically (a
        # straight-line blend of the zoom factor feels sluggish, then lurches).
        effective_zoom = MAP_ZOOM * (ANIMATE_ZOOM_AMOUNT ** zoom_t)
        cx = wide_cx + (xs[idx] - wide_cx) * zoom_t
        cy = wide_cy + (ys[idx] - wide_cy) * zoom_t
    else:
        # Static whole-trail view at a constant zoom — never follows the marker.
        effective_zoom = MAP_ZOOM
        cx, cy = wide_cx, wide_cy

    half_w = wide_half_w / effective_zoom
    half_h = wide_half_h / effective_zoom

    # Always FIT the whole trail: expand whichever axis is "short" so the
    # view matches the panel's real pixel shape. At Map Zoom = 1.0 the
    # entire GPX bounding box (plus Map Center Padding) is visible, never
    # clipped. Map Zoom > 1 is what zooms in from there.
    panel_aspect = get_map_panel_aspect()
    data_wider_than_panel = (half_w / half_h) >= panel_aspect
    if data_wider_than_panel:
        half_h = half_w / panel_aspect
    else:
        half_w = half_h * panel_aspect

    # When real map tiles are shown AND the camera is actively panning
    # (Animate Zoom pulling in toward a marker), keep the view window
    # within the actual fetched image — otherwise panning near the
    # trail's edge can reveal flat background color where there's no
    # tile imagery. Deliberately skipped for the static/wide view (the
    # normal Map Zoom case) — clamping there was pulling the frame
    # off-center instead of keeping it centered on the trail.
    if basemap_img is not None and basemap_extent is not None and ANIMATE_ZOOM and zoom_t > 0.01 and not MAP_HEADING:
        bx0, bx1, by0, by1 = basemap_extent
        if half_w * 2 <= (bx1 - bx0):
            cx = min(max(cx, bx0 + half_w), bx1 - half_w)
        else:
            cx = (bx0 + bx1) / 2
        if half_h * 2 <= (by1 - by0):
            cy = min(max(cy, by0 + half_h), by1 - half_h)
        else:
            cy = (by0 + by1) / 2

    ax_map.set_xlim(cx - half_w, cx + half_w)
    ax_map.set_ylim(cy - half_h, cy + half_h)
    # (Deliberately not calling ax_map.set_aspect("equal") here — the limits
    # above are already computed to match the panel's true aspect ratio, so
    # letting matplotlib stretch data->box naturally gives an equal-scale
    # result without it re-adding its own padding.)
    ax_map.axis("off")

    tracker_on_map = (SHOW_DISTANCE_TRACKER in ("map", "both") and show_corner_title
                      and TOTAL_DIST_M > 0)
    tracker_stacked = False
    if SHOW_TITLE and show_corner_title:
        display_title = TRAIL_TITLE_OVERRIDE or trail_name
        title_size = _text_pts(TITLE_SIZE_MULT)
        title_lines = [(display_title, title_size, TITLE_BOLD)]
        if tracker_on_map and not _bar_style() and DISTANCE_TRACKER_POSITION == TITLE_POSITION:
            title_lines.append(_tracker_line(progress * TOTAL_DIST_M))  # share the title's spot
            tracker_stacked = True
        draw_text_block(fig, title_lines, TITLE_POSITION, 1.0,
                         background=TITLE_BACKGROUND, font_name=TITLE_FONT_NAME,
                         extra_bottom_pad=_bottom_reserve_px() / (FIG_H * 100))
    if tracker_on_map and _bar_style():
        shift = 0.0
        if SHOW_TITLE and show_corner_title and DISTANCE_TRACKER_POSITION == TITLE_POSITION:
            title_size = _text_pts(TITLE_SIZE_MULT)
            shift = _line_h(title_size) + (2 * 0.018 if TITLE_BACKGROUND else 0) + 0.018
        draw_distance_bar(fig, progress * TOTAL_DIST_M, 1.0, shift=shift, map_frame=True)
    elif tracker_on_map and not tracker_stacked:
        draw_text_block(fig, [_tracker_line(progress * TOTAL_DIST_M)], DISTANCE_TRACKER_POSITION, 1.0,
                         background=DISTANCE_TRACKER_BACKGROUND, font_name=_tracker_font(),
                         extra_bottom_pad=_bottom_reserve_px() / (FIG_H * 100))

    draw_compass(fig)

    if SHOW_ELEVATION and ELEVATION_STYLE == "strip":
        ax_ele = fig.add_subplot(gs[1, :])
        ax_ele.set_facecolor(COLORS["bg"])
        ax_ele.set_xticks([])
        ax_ele.set_yticks([])
        for spine in ax_ele.spines.values():
            spine.set_visible(False)
        draw_elevation(ax_ele, eles, progress, idx)
    elif SHOW_ELEVATION and ELEVATION_STYLE == "overlay":
        # A band over the very bottom of the frame, edge to edge; Elevation Opacity sets how
        # solid its background is.
        ax_ele = fig.add_axes([0, 0, 1, 0.20], zorder=12)
        ax_ele.patch.set_facecolor(COLORS["bg"])
        ax_ele.patch.set_alpha(ELEVATION_OPACITY)
        ax_ele.set_xticks([])
        ax_ele.set_yticks([])
        for spine in ax_ele.spines.values():
            spine.set_visible(False)
        draw_elevation(ax_ele, eles, progress, idx)

    fig.subplots_adjust(left=MARGIN_SIDE, right=1 - MARGIN_SIDE,
                         top=1 - MARGIN_TOP,
                         bottom=MARGIN_BOTTOM, hspace=0.08)


def crop_image_to_aspect(img, target_aspect):
    """Center-crop a photo (numpy array) to a target width/height ratio,
    used for Photo Fill Style = 'crop'."""
    h, w = img.shape[0], img.shape[1]
    img_aspect = w / h
    if img_aspect > target_aspect:
        new_w = max(1, int(h * target_aspect))
        x0 = (w - new_w) // 2
        return img[:, x0:x0 + new_w]
    else:
        new_h = max(1, int(w / target_aspect))
        y0 = (h - new_h) // 2
        return img[y0:y0 + new_h, :]


def photo_card_geometry(img):
    """Compute (left, bottom, width, height) in figure fractions for a photo
    card. In 'pad' mode (default), this maximizes size within the available
    frame while preserving the photo's aspect ratio (may leave a margin on
    one side). In 'crop' mode, the card always fills the ENTIRE available
    frame — the photo image itself gets center-cropped elsewhere to match."""
    available_w = 1 - 2 * MARGIN_SIDE
    available_h = 1 - MARGIN_TOP - MARGIN_BOTTOM

    if PHOTO_FILL_STYLE == "crop":
        card_w, card_h = available_w, available_h
    else:
        h, w = img.shape[0], img.shape[1]
        img_aspect = w / h
        card_w = available_w
        card_h = card_w * FIG_W / (img_aspect * FIG_H)
        if card_h > available_h:
            card_h = available_h
            card_w = card_h * img_aspect * FIG_H / FIG_W

    left = (1 - card_w) / 2
    band_center = MARGIN_TOP + available_h / 2
    bottom = band_center - card_h / 2
    return left, bottom, card_w, card_h


def text_path_effects():
    """Outline effect applied to on-screen text when Font Outline is on."""
    if not FONT_OUTLINE:
        return None
    return [patheffects.withStroke(linewidth=pct_to_pts(FONT_OUTLINE_SIZE), foreground=FONT_OUTLINE_COLOR)]


def resolve_anchor(position):
    """Turn a position string like 'top-left', 'bottom-center', or 'center'
    into (x, y, ha, va) figure-fraction anchor coordinates + alignment."""
    position = (position or "top-left").strip().lower()
    if position == "center":
        v, h = "middle", "center"
    else:
        parts = position.split("-")
        v = parts[0] if len(parts) > 1 else "top"
        h = parts[1] if len(parts) > 1 else parts[0]
        if v not in ("top", "middle", "bottom"):
            v = "top"
        if h not in ("left", "center", "right"):
            h = "left"

    mx = TEXT_MARGIN if TEXT_MARGIN_X is None else TEXT_MARGIN_X     # left/right edges
    my = TEXT_MARGIN if TEXT_MARGIN_Y is None else TEXT_MARGIN_Y     # top/bottom edges
    x = mx if h == "left" else (1 - mx if h == "right" else 0.5)
    y = 1 - my if v == "top" else (my if v == "bottom" else 0.5)
    ha = "left" if h == "left" else ("right" if h == "right" else "center")
    va = "top" if v == "top" else ("bottom" if v == "bottom" else "center")
    return x, y, ha, va


def _line_h(fontsize):
    """Height of one line of text as a fraction of the frame height."""
    return fontsize * 1.14 / 72 / FIG_H


def draw_text_block(fig, lines, position, alpha, background=True, line_gap=0.018, font_name=None, extra_top_pad=0.0,
                    extra_bottom_pad=0.0):
    """Draw one or more stacked lines of text anchored at `position` (see
    resolve_anchor). Each item in `lines` is (text, fontsize, bold) or
    (text, fontsize, bold, font_name) to give that line its own font."""
    x, y, ha, va = resolve_anchor(position)
    if va == "top":
        y -= extra_top_pad
    elif va == "bottom":
        y += extra_bottom_pad
    heights = [_line_h(ln[1]) + (2 * 0.018 if background else 0) for ln in lines]
    total_h = sum(heights) + line_gap * (len(lines) - 1)

    if va == "top":
        cursor_top = y
    elif va == "bottom":
        cursor_top = y + total_h
    else:
        cursor_top = y + total_h / 2

    for line, h in zip(lines, heights):
        text, fontsize, bold = line[0], line[1], line[2]
        line_font = (line[3] if len(line) > 3 and line[3] else None) or font_name
        line_center_y = cursor_top - h / 2
        draw_pill_text(fig, x, line_center_y, text, alpha, ha=ha, va="center",
                        fontsize=fontsize, bold=bold, background=background, font_name=line_font)
        cursor_top -= h + line_gap


def draw_pill_text(fig, x, y, text, alpha, ha="left", va="top", fontsize=13, bold=False,
                    pad_x=0.018, pad_y=0.018, zorder=30, background=True, font_name=None, color=None):
    """A line of text, optionally on a translucent rounded backdrop pill.
    (x, y) is the anchor point matching (ha, va) — e.g. ha='left', va='top'
    means (x, y) is the top-left corner the text grows away from; ha/va
    'center' means x/y is that axis's center. Returns the occupied
    (left, bottom, width, height) in figure fractions (useful for stacking
    text even when background=False)."""
    if not text or alpha <= 0.01:
        return None
    a = min(alpha, 1.0)
    font_name = font_name or FONT_NAME

    # Estimate text width from character count (avoids an extra render pass)
    est_char_w = fontsize * 0.0072
    text_w = len(text) * est_char_w
    text_h = _line_h(fontsize)

    pad_x = pad_x if background else 0
    pad_y = pad_y if background else 0
    pill_w = text_w + 2 * pad_x
    pill_h = text_h + 2 * pad_y
    if ha == "left":
        pill_left = x
    elif ha == "right":
        pill_left = x - pill_w
    else:
        pill_left = x - pill_w / 2
    if va == "top":
        pill_bottom = y - pill_h
    elif va == "bottom":
        pill_bottom = y
    else:
        pill_bottom = y - pill_h / 2

    if background:
        fig.add_artist(plt.Rectangle((pill_left, pill_bottom), pill_w, pill_h,
                                      transform=fig.transFigure, facecolor=COLORS["bg"],
                                      edgecolor="none", alpha=a * 0.72, zorder=zorder))
    if ha == "left":
        text_x = pill_left + pad_x
    elif ha == "right":
        text_x = pill_left + pill_w - pad_x
    else:
        text_x = pill_left + pill_w / 2
    fig.text(text_x, pill_bottom + pill_h / 2, text, ha=ha, va="center",
              color=color or COLORS["font"], fontsize=fontsize, fontweight="bold" if bold else "normal",
              alpha=a, family=font_name, path_effects=text_path_effects(), zorder=zorder + 1)
    return pill_left, pill_bottom, pill_w, pill_h



def draw_backdrop(fig, alpha):
    """Full-figure opaque rectangle behind any photo card(s)."""
    bg_rect = plt.Rectangle((0, 0), 1, 1, transform=fig.transFigure,
                             facecolor=COLORS["bg"], edgecolor="none",
                             alpha=min(alpha, 1.0), zorder=20)
    fig.add_artist(bg_rect)


def draw_solid_backdrop(fig, color, zorder=1):
    """Full-figure solid color fill, used for Intro Style = 'backdrop'."""
    fig.patch.set_facecolor(color)
    fig.add_artist(plt.Rectangle((0, 0), 1, 1, transform=fig.transFigure,
                                  facecolor=color, edgecolor="none", zorder=zorder))


def format_total_distance(total_dist_m):
    if UNIT == "feet":
        return f"{total_dist_m * 0.000621371:.2f} mi"
    return f"{total_dist_m / 1000:.2f} km"


def distance_tracker_text(dist_m, style=None):
    """The distance-tracker label for a point dist_m meters along the trail."""
    style = style or DISTANCE_TRACKER_TEXT
    total = TOTAL_DIST_M
    dist_m = min(max(dist_m, 0.0), total) if total > 0 else max(dist_m, 0.0)
    if UNIT == "feet":
        factor, unit = 0.000621371, "mi"
    else:
        factor, unit = 0.001, "km"
    d, t = dist_m * factor, total * factor
    n = DISTANCE_TRACKER_DECIMALS
    if style == "of total":
        return f"{d:.{n}f} / {t:.{n}f} {unit}"
    if style == "remaining":
        return f"{max(t - d, 0.0):.{n}f} {unit} left"
    return f"{d:.{n}f} {unit}"


def _bar_style():
    return DISTANCE_TRACKER_DISPLAY in ("bar", "bar + text")


def _mix_hex(c1, c2, t):
    """Blend two colors: t = 0 gives c1, t = 1 gives c2 (returns an RGB tuple)."""
    a, b = to_rgb(c1), to_rgb(c2)
    return tuple(a[i] * (1 - t) + b[i] * t for i in range(3))


def overlay_axes(fig, zorder=28):
    """A transparent full-frame drawing layer measured in PIXELS (origin bottom-left), so
    shapes such as rounded bars and circles keep their true proportions."""
    ax = fig.add_axes([0, 0, 1, 1], zorder=zorder)
    ax.set_xlim(0, FIG_W * 100)
    ax.set_ylim(0, FIG_H * 100)
    ax.patch.set_alpha(0)
    ax.axis("off")
    return ax


def _dist_units():
    """(meters -> display factor, unit label) for the distance tracker."""
    return (0.000621371, "mi") if UNIT == "feet" else (0.001, "km")


def _nice_interval(total, max_ticks=6):
    for step in (0.05, 0.1, 0.25, 0.5, 1, 2, 5, 10, 20, 50, 100, 200):
        if total / step <= max_ticks:
            return step
    return total


def _bottom_reserve_px():
    """Pixels at the bottom of a MAP frame taken by the elevation panel (so corner items stay clear of it)."""
    if not SHOW_ELEVATION:
        return 0.0
    return FIG_H * 100 * (0.15 if ELEVATION_STYLE == "strip" else 0.20) + 6


def _text_width_px(text, size_pts, bold=False):
    """Rough width of a line of text in pixels (about 0.6 em per character)."""
    return len(text) * size_pts * (100 / 72) * (0.64 if bold else 0.58)


def draw_distance_bar(fig, dist_m, alpha, shift=0.0, map_frame=False):
    """Progress bar for the distance tracker. A rounded pill whose gradient fill is the share of
    the trail completed. 'bar + text' adds the distance text above it (and the percent at the
    right); the 'ticks' style adds distance tick marks beneath. `shift` moves the whole
    thing clear of a title / time caption that sits in the same spot."""
    if alpha <= 0.01 or TOTAL_DIST_M <= 0:
        return
    a = min(alpha, 1.0)
    frac = min(max(dist_m / TOTAL_DIST_M, 0.0), 1.0)
    Wp, Hp = FIG_W * 100, FIG_H * 100
    ax_x, ax_y, ha, va = resolve_anchor(DISTANCE_TRACKER_POSITION)
    x_px, y_px = ax_x * Wp, ax_y * Hp
    bar_w = DISTANCE_BAR_WIDTH / 100 * Wp
    bar_h = max(2.0, DISTANCE_BAR_THICKNESS / 100 * Wp)
    size = _tracker_size()
    px_pt = 100 / 72
    with_label = DISTANCE_TRACKER_DISPLAY == "bar + text"
    show_pct = False
    if with_label:
        # the bar is never narrower than the text above it, and the percent is only shown if it fits
        label_w = _text_width_px(distance_tracker_text(TOTAL_DIST_M), size, TRACKER_BOLD)
        bar_w = min(max(bar_w, label_w), Wp * 0.92)
        show_pct = DISTANCE_BAR_PERCENT and (label_w + _text_width_px("100%", size * 0.9) + size * px_pt * 0.8 <= bar_w)
    ticks = DISTANCE_BAR_STYLE == "ticks"
    label_h = size * px_pt * 1.3 if with_label else 0.0
    gap1 = size * px_pt * 0.55 if with_label else 0.0
    tick_pts = max(5.0, size * 0.6)
    tick_len = bar_h * 0.6 + 3
    below_h = (tick_len + 3 + tick_pts * px_pt * 1.3) if ticks else 0.0
    total_h = label_h + gap1 + bar_h + below_h

    reserve = _bottom_reserve_px() if map_frame else 0.0
    if va == "top":
        top = y_px - shift * Hp
    elif va == "bottom":
        top = y_px + shift * Hp + total_h + reserve
    else:
        top = y_px + total_h / 2
    left = x_px if ha == "left" else (x_px - bar_w if ha == "right" else x_px - bar_w / 2)
    bar_y = top - label_h - gap1 - bar_h

    ax = overlay_axes(fig)
    if DISTANCE_TRACKER_BACKGROUND:
        pad = max(10.0, bar_h)
        ax.add_patch(FancyBboxPatch((left - pad, top - total_h - pad), bar_w + 2 * pad, total_h + 2 * pad,
                                    boxstyle=f"round,pad=0,rounding_size={min(12.0, pad)}",
                                    fc=COLORS["bg"], ec="none", alpha=a * 0.72, zorder=1))
    track = _mix_hex(COLORS["bg"], COLORS["sage"], 0.30)
    ax.add_patch(FancyBboxPatch((left, bar_y), bar_w, bar_h, boxstyle=f"round,pad=0,rounding_size={bar_h / 2}",
                                fc=track, ec="none", alpha=a, zorder=2))
    fw = bar_w * frac
    if fw > 0.5:
        fill = FancyBboxPatch((left, bar_y), fw, bar_h,
                              boxstyle=f"round,pad=0,rounding_size={min(bar_h, fw) / 2}",
                              fc="none", ec="none", zorder=3)
        ax.add_patch(fill)
        cm = LinearSegmentedColormap.from_list(
            "barfill", [_mix_hex(COLORS["amber"], "#000000", 0.25), _mix_hex(COLORS["amber"], "#ffffff", 0.28)])
        im = ax.imshow(np.linspace(0, 1, 128).reshape(1, -1), extent=(left, left + fw, bar_y, bar_y + bar_h),
                       aspect="auto", cmap=cm, origin="lower", zorder=4, alpha=a)
        im.set_clip_path(fill)
    if ticks:
        factor, unit = _dist_units()
        total_u = TOTAL_DIST_M * factor
        step = _nice_interval(total_u)
        t = 0.0
        last_x = None
        while t <= total_u + 1e-9:
            tx = left + bar_w * (t / total_u)
            ax.plot([tx, tx], [bar_y - 2, bar_y - tick_len], color=COLORS["sage"], lw=1.1, alpha=a, zorder=3,
                    solid_capstyle="butt")
            draw_pill_text(fig, tx / Wp, (bar_y - tick_len - 3 - tick_pts * px_pt * 0.65) / Hp, f"{t:g}", alpha,
                           ha="center", va="center", fontsize=tick_pts, background=False,
                           font_name=_tracker_font(), color=COLORS["sage"])
            last_x = tx
            t += step
        if last_x is not None and (left + bar_w - last_x) > bar_w * 0.12:
            draw_pill_text(fig, (left + bar_w) / Wp, (bar_y - tick_len - 3 - tick_pts * px_pt * 0.65) / Hp, unit,
                           alpha, ha="right", va="center", fontsize=tick_pts, background=False,
                           font_name=_tracker_font(), color=COLORS["sage"])
    ax.set_xlim(0, Wp)          # imshow can move the limits; keep the pixel frame
    ax.set_ylim(0, Hp)

    if with_label:
        label_y = (top - label_h / 2) / Hp
        draw_pill_text(fig, left / Wp, label_y, distance_tracker_text(dist_m), alpha, ha="left", va="center",
                       fontsize=size, bold=TRACKER_BOLD, background=False, font_name=_tracker_font())
        if show_pct:
            draw_pill_text(fig, (left + bar_w) / Wp, label_y, f"{round(frac * 100)}%", alpha, ha="right",
                           va="center", fontsize=size * 0.9, background=False, font_name=_tracker_font(),
                           color=COLORS["sage"])


def _tracker_size():
    """Point size of the distance tracker's text: the main Font Size times its multiplier."""
    return _text_pts(TRACKER_SIZE_MULT)


def _tracker_font():
    """Font family for the tracker: its own setting, else the main Font Name."""
    return DISTANCE_TRACKER_FONT_NAME


def _tracker_line(dist_m):
    return (distance_tracker_text(dist_m), _tracker_size(), TRACKER_BOLD, _tracker_font())


def earliest_date_str(matches):
    """Friendly date (e.g. 'April 1, 2018') from the earliest-timestamped
    photo, or None if nothing has a timestamp."""
    timestamps = [m["timestamp"] for m in matches["matches"] if m.get("timestamp")]
    if not timestamps:
        return None
    try:
        earliest = min(datetime.datetime.fromisoformat(t) for t in timestamps)
        return earliest.strftime("%B %-d, %Y")
    except Exception:
        try:
            earliest = min(datetime.datetime.fromisoformat(t) for t in timestamps)
            return earliest.strftime("%B %d, %Y").replace(" 0", " ")
        except Exception:
            return None


def draw_intro_overlay(fig, trail_name, total_dist_m, date_str, alpha):
    """Title-card text block shown during the intro: trail name, distance,
    and date, each independently toggle-able, text only (no background
    pill, matching the persistent corner title's style)."""
    base_pts = _text_pts(INTRO_SIZE_MULT)  # same base size as the persistent corner title by default
    lines = []
    if INTRO_SHOW_NAME:
        lines.append((TRAIL_TITLE_OVERRIDE or trail_name, base_pts * (22 / 17), INTRO_NAME_BOLD))
    if INTRO_SHOW_DISTANCE:
        lines.append((format_total_distance(total_dist_m), base_pts * (14 / 17), INTRO_DETAILS_BOLD))
    if INTRO_SHOW_DATE and date_str:
        lines.append((date_str, base_pts * (14 / 17), INTRO_DETAILS_BOLD))
    if not lines:
        return

    draw_text_block(fig, lines, INTRO_TEXT_POSITION, alpha, background=False,
                     font_name=INTRO_FONT_NAME, extra_top_pad=INTRO_TOP_PADDING / 100)


def draw_fade_overlay(fig, black_alpha):
    """A solid overlay used for fading a whole frame to/from the background
    color — black_alpha=1 looks fully hidden, 0 is fully revealed."""
    if black_alpha <= 0.01:
        return
    fig.add_artist(plt.Rectangle((0, 0), 1, 1, transform=fig.transFigure,
                                  facecolor=COLORS["bg"], edgecolor="none",
                                  alpha=min(black_alpha, 1.0), zorder=100))


def draw_photo_card(fig, photo, alpha, zorder):
    """Draw one framed photo (backing card + image) at the given alpha."""
    left, bottom, card_w, card_h = photo_card_geometry(photo["img"])

    card_rect = plt.Rectangle((left - 0.01, bottom - 0.01), card_w + 0.02, card_h + 0.02,
                               transform=fig.transFigure, facecolor=COLORS["panel"],
                               edgecolor="none", alpha=min(alpha, 1.0), zorder=zorder)
    fig.add_artist(card_rect)

    img_to_show = photo["img"]
    if PHOTO_FILL_STYLE == "crop":
        target_aspect = (card_w * FIG_W) / (card_h * FIG_H)
        img_to_show = crop_image_to_aspect(img_to_show, target_aspect)

    img_ax = fig.add_axes([left, bottom, card_w, card_h], zorder=zorder + 1)
    img_ax.imshow(img_to_show, alpha=min(alpha, 1.0))
    img_ax.axis("off")

    return left, bottom, card_w, card_h


def draw_photo_overlays(fig, photo, alpha, with_caption=True):
    """Timestamp caption and/or distance tracker on a photo screen. If both
    want the same spot, they're stacked in one block instead of overlapping."""
    show_cap = SHOW_TIME and with_caption
    show_dist = SHOW_DISTANCE_TRACKER in ("photos", "both") and TOTAL_DIST_M > 0
    if show_dist and _bar_style():
        if show_cap:
            draw_caption(fig, photo["caption"], alpha)
        shift = 0.0
        if show_cap and TIME_POSITION == DISTANCE_TRACKER_POSITION:
            tsize = _text_pts(TIME_SIZE_MULT)
            shift = _line_h(tsize) + (2 * 0.018 if TIME_BACKGROUND else 0) + 0.018
        draw_distance_bar(fig, photo["frac"] * TOTAL_DIST_M, alpha, shift=shift)
        return
    if show_cap and show_dist and TIME_POSITION == DISTANCE_TRACKER_POSITION:
        time_size = _text_pts(TIME_SIZE_MULT)
        draw_text_block(fig, [(photo["caption"], time_size, TIME_BOLD),
                              _tracker_line(photo["frac"] * TOTAL_DIST_M)], TIME_POSITION, alpha,
                         background=TIME_BACKGROUND, font_name=TIME_FONT_NAME)
        return
    if show_cap:
        draw_caption(fig, photo["caption"], alpha)
    if show_dist:
        draw_text_block(fig, [_tracker_line(photo["frac"] * TOTAL_DIST_M)], DISTANCE_TRACKER_POSITION,
                         alpha, background=DISTANCE_TRACKER_BACKGROUND, font_name=_tracker_font())


def draw_caption(fig, text, alpha):
    """Timestamp shown as a small pill, overlaying the photo rather than
    taking up its own reserved strip."""
    time_size = _text_pts(TIME_SIZE_MULT)
    draw_text_block(fig, [(text, time_size, TIME_BOLD)], TIME_POSITION, alpha,
                     background=TIME_BACKGROUND, font_name=TIME_FONT_NAME)



def build_photo_list(matches, overrides, lats, lons, max_px=None):
    """Turn trail_matches.json entries + the Photos tab's overrides into the
    list of photo dicts used by the renderer (and by make_storyboard.py).
    Photos whose files can't be found are skipped with a warning."""
    photos = []
    for m in matches["matches"]:
        photo_path = resolve_photo_path(m["photo_path"])
        if not os.path.isfile(photo_path):
            print(f"WARNING: photo not found, skipping: {m['photo_path']} (looked for {photo_path})")
            continue

        ov = overrides.get(m["photo"], {})
        lat, lon = m["lat"], m["lon"]
        frac = m["fraction_along_trail"]
        if ov.get("adj_lat") is not None and ov.get("adj_lon") is not None:
            lat, lon = float(ov["adj_lat"]), float(ov["adj_lon"])
            frac = nearest_fraction(lat, lon, lats, lons, hint_frac=frac)

        photos.append({
            "index": len(photos),  # position within THIS list, used to reference back
                                     # into `photos` later — must stay in sync even if
                                     # some photos are skipped above
            "frac": frac,
            "img": load_photo_corrected(photo_path, max_px),
            "name": m["photo"],
            "caption": format_timestamp(m.get("timestamp")),
            "lat": lat, "lon": lon,
            "photo_num": ov.get("photo_num"),
            "pause_sec": ov.get("display_length"),
            "time_before": ov.get("time_before"),
            "time_after": ov.get("time_after"),
            "source": m.get("source", ""),
        })
    return photos


def render_frames(lats, lons, eles, trail_name, matches, frame_dir):
    global TOTAL_DIST_M
    TOTAL_DIST_M = float(matches["total_distance_m"])
    overrides = load_excel_overrides()
    if overrides:
        print(f"Applying overrides from {os.path.basename(EXCEL_FILE)} "
              f"({len(overrides)} photo(s) have entries)")

    photos = build_photo_list(matches, overrides, lats, lons, max_px=PHOTO_MAX_PX)

    ordered_photos = order_photos(photos)

    total_dist_m = matches["total_distance_m"]
    end_leg_sec = overrides.get("(end of trail)", {}).get("time_before")
    timeline = build_timeline(ordered_photos, total_dist_m, end_leg_sec=end_leg_sec)

    global PHOTO_FRACS
    PHOTO_FRACS = [p["frac"] for p in photos]
    xs, ys = latlon_to_mercator(lats, lons)
    resolve_map_heading(xs, ys)         # settles an 'auto' Map Heading before the map tiles are fetched
    print("Fetching basemap tiles..." if (USE_BASEMAP and HAVE_CONTEXTILY) else "Basemap disabled, using plain background.")
    basemap_img, basemap_extent = fetch_basemap(lats, lons)
    print_map_fit(xs, ys, lats)
    photo_xy = [latlon_to_mercator(np.array([p["lat"]]), np.array([p["lon"]])) for p in photos]
    photo_xy = [(px[0], py[0]) for px, py in photo_xy]

    total_frames = sum(ev["n"] for ev in timeline)
    intro_frames = max(0, int(INTRO_LEN_SEC * FPS))
    exit_frames = max(0, int(EXIT_LEN_SEC * FPS))
    total_frames += intro_frames + exit_frames

    # Animate Zoom: the opening zoom-in takes ZOOM_IN_SEC. If the first leg is
    # shorter than that, the marker waits at the start (the camera is already
    # easing in) so the zoom never has to rush.
    zoom_frames = int(round(ZOOM_IN_SEC * FPS)) if (ANIMATE_ZOOM and ZOOM_IN_SEC > 0) else 0
    first_move = next((ev for ev in timeline if ev["kind"] == "move"), None)
    zoom_stall_frames = max(0, zoom_frames - first_move["n"]) if (zoom_frames and first_move) else 0
    total_frames += zoom_stall_frames

    # Which frame is which (used by preview_frames.py to pick a few representative frames).
    plan, pos, first_mv = [], 0, True
    if intro_frames:
        plan.append(("intro", pos, intro_frames, None))
        pos += intro_frames
    for ev_ in timeline:
        n_ev = ev_["n"] + (zoom_stall_frames if (ev_["kind"] == "move" and first_mv) else 0)
        if ev_["kind"] == "move":
            first_mv = False
        plan.append((ev_["kind"], pos, n_ev, ev_.get("photo_i")))
        pos += n_ev
    if exit_frames:
        plan.append(("exit", pos, exit_frames, None))
    picks = PREVIEW_SELECTOR(plan) if PREVIEW_SELECTOR else None
    frame_i = 0
    max_frames = int(DRAFT_MAX_SEC * FPS) if (DRAFT_MODE and DRAFT_MAX_SEC and not PREVIEW_SELECTOR) else None
    if max_frames:
        total_frames = min(total_frames, max_frames)

    def new_fig():
        fig = plt.figure(figsize=(FIG_W, FIG_H), dpi=100, facecolor=COLORS["bg"])
        if elevation_uses_own_row():
            gs = GridSpec(2, 1, figure=fig, height_ratios=[8.5, 1.5])
        else:
            gs = GridSpec(1, 1, figure=fig)
        return fig, gs

    def skip_frame():
        """Preview mode: True (and move on) for frames nobody asked for, before any drawing is done."""
        nonlocal frame_i
        if picks is not None and frame_i not in picks:
            frame_i += 1
            return True
        return False

    def save(fig):
        nonlocal frame_i
        if picks is not None and frame_i not in picks:
            plt.close(fig)               # preview mode: skip the slow image render for frames nobody asked for
            frame_i += 1
            return
        fig.patch.set_facecolor(COLORS["bg"])
        fig.savefig(os.path.join(frame_dir, f"frame_{frame_i:05d}.png"), facecolor=COLORS["bg"])
        plt.close(fig)
        frame_i += 1
        if max_frames and frame_i >= max_frames:
            raise _DraftLimit()
        if frame_i % 30 == 0 or frame_i == total_frames:
            print(f"  rendered frame {frame_i}/{total_frames}")

    # ---- Intro: establishing shot of the whole trail before the first photo ----
    if intro_frames > 0:
        date_str = INTRO_DATE_TEXT or earliest_date_str(matches)
        fade_frames = max(1, int(FADE_IN_SEC * FPS)) if INTRO_FADE_IN else 0
        for k in range(intro_frames):
            if skip_frame():
                continue
            fig, gs = new_fig()
            if INTRO_STYLE == "backdrop":
                draw_solid_backdrop(fig, INTRO_BACKDROP_COLOR)
            else:
                draw_map_frame(fig, gs, lats, lons, eles, trail_name, 0.0,
                                basemap_img, basemap_extent, xs, ys, photo_xy, zoom_t=0.0,
                                show_corner_title=False)
            text_alpha = 1.0 if k >= fade_frames else k / max(1, fade_frames)
            draw_intro_overlay(fig, trail_name, total_dist_m, date_str, text_alpha)
            if INTRO_FADE_IN and k < fade_frames:
                draw_fade_overlay(fig, 1.0 - k / fade_frames)
            save(fig)

    first_move_done = False
    for event in timeline:
        kind = event["kind"]

        if kind == "move":
            n = event["n"]
            stall = zoom_stall_frames if not first_move_done else 0
            for k in range(stall + n):
                if k < stall:
                    progress = event["start"]          # waiting at the start while the zoom eases in
                else:
                    t = (k - stall) / max(1, n - 1)
                    progress = event["start"] + (event["end"] - event["start"]) * t
                if ANIMATE_ZOOM:
                    # Only the very first move (right after the intro / first
                    # photo) eases the camera in; every move after that holds
                    # a constant tight zoom while following the tracker —
                    # the zoom only lets go again during the exit.
                    if first_move_done:
                        zoom_t = 1.0
                    elif zoom_frames:
                        zoom_t = smoothstep(k / max(1, zoom_frames - 1))
                    else:
                        zoom_t = smoothstep(k / max(1, n - 1))   # Zoom In Time 0: zoom over the first leg
                else:
                    zoom_t = 1.0
                if skip_frame():
                    continue
                fig, gs = new_fig()
                draw_map_frame(fig, gs, lats, lons, eles, trail_name, progress,
                                basemap_img, basemap_extent, xs, ys, photo_xy, zoom_t=zoom_t)
                save(fig)
            first_move_done = True

        elif kind == "pause":
            n = event["n"]
            photo = photos[event["photo_i"]]
            is_last_event = (event is timeline[-1])
            fade_in_frames = max(1, int(FADE_IN_SEC * FPS))
            fade_out_frames = max(1, int(FADE_OUT_SEC * FPS))
            for k in range(n):
                if event["fade_in"] and k < fade_in_frames:
                    alpha = k / fade_in_frames
                elif event["fade_out"] and (not is_last_event) and k > n - fade_out_frames:
                    alpha = (n - k) / fade_out_frames
                else:
                    alpha = 1.0

                if skip_frame():

                    continue

                fig, gs = new_fig()
                _, bottom, _, _ = draw_photo_card(fig, photo, alpha, zorder=21)
                if alpha > 0.97:
                    draw_photo_overlays(fig, photo, alpha)
                save(fig)

        elif kind == "crossfade":
            n = event["n"]
            photo_from = photos[event["from"]]
            photo_to = photos[event["to"]]
            for k in range(n):
                t = k / max(1, n - 1)
                if skip_frame():
                    continue
                fig, gs = new_fig()
                draw_photo_card(fig, photo_from, 1.0 - t, zorder=21)
                draw_photo_card(fig, photo_to, t, zorder=23)
                # keep the distance counter on screen through the dissolve
                draw_photo_overlays(fig, photo_to if t >= 0.5 else photo_from, 1.0, with_caption=False)
                save(fig)

    # ---- Exit: fully completed trail shown at the very end ----
    if exit_frames > 0:
        fade_frames = max(1, int(FADE_OUT_SEC * FPS)) if EXIT_FADE_OUT else 0
        for k in range(exit_frames):
            t = k / max(1, exit_frames - 1)
            # If we were following the tracker at a tight zoom, ease back out
            # to the wide establishing view over the course of the exit.
            zoom_t = (1.0 - smoothstep(t)) if ANIMATE_ZOOM else 0.0
            if skip_frame():
                continue
            fig, gs = new_fig()
            draw_map_frame(fig, gs, lats, lons, eles, trail_name, 1.0,
                            basemap_img, basemap_extent, xs, ys, photo_xy, zoom_t=zoom_t,
                            show_corner_title=False)
            if EXIT_FADE_OUT and k >= exit_frames - fade_frames:
                draw_fade_overlay(fig, (k - (exit_frames - fade_frames)) / fade_frames)
            save(fig)

    return frame_i


class _DraftLimit(Exception):
    """Raised inside render_frames once DRAFT_MAX_SEC worth of frames exist."""


def encode_video(frame_dir, n_frames):
    cmd = [
        "ffmpeg", "-y",
        "-framerate", str(FPS),
        "-i", os.path.join(frame_dir, "frame_%05d.png"),
        "-c:v", "libx264",
        "-pix_fmt", "yuv420p",
        *(["-preset", "ultrafast", "-crf", "28"] if DRAFT_MODE else ["-crf", "18"]),
        OUTPUT_FILE,
    ]
    result = subprocess.run(cmd, capture_output=True, text=True)
    if result.returncode != 0:
        print(result.stderr[-2000:])
        sys.exit("ERROR: ffmpeg encoding failed. See output above.")


def main():
    check_ffmpeg()

    settings = load_excel_settings()
    if settings:
        apply_settings(settings)
        print(f"Applied Settings tab from {os.path.basename(EXCEL_FILE)}")

    gpx_path = find_gpx_file()
    lats, lons, eles, trail_name = load_track(gpx_path)
    lats, lons, eles = smooth_track(lats, lons, eles)
    matches = load_matches()

    with tempfile.TemporaryDirectory(dir=SCRIPT_DIR) as frame_dir:
        print("Rendering frames...")
        try:
            n_frames = render_frames(lats, lons, eles, trail_name, matches, frame_dir)
        except _DraftLimit:
            n_frames = int(DRAFT_MAX_SEC * FPS)
            print(f"Reached DRAFT_MAX_SEC ({DRAFT_MAX_SEC}s) -- stopping the draft here.")
        print("Encoding video with ffmpeg...")
        encode_video(frame_dir, n_frames)

    print(f"\nSaved video to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
