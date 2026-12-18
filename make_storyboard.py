#!/usr/bin/env python3
"""
make_storyboard.py — a one-page picture of your video's photo order.

Run it from the same folder as trail_matcher.py / build_video.py, after
trail_matcher.py has run. It makes photo_storyboard.png: one panel per
photo, in the order they will appear in the video (it honours the Photo #
column on the Photos tab), each showing where the photo sits on the trail
map next to the photo itself.

Use it to check the order and positions before spending time on a full
render. The map background, colors, padding and zoom follow the Settings
tab, so the panels look like the video. How many panels go across is the
"Storyboard Columns" setting.
"""

import io
import os
import sys

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.gridspec import GridSpec
import numpy as np
from PIL import Image, ImageDraw, ImageFont

import build_video as bv

PANEL_HEIGHT_PX = 360      # height of the map and photo pictures in each panel
LABEL_HEIGHT_PX = 34       # strip above each panel with its number and name
GAP_PX = 10
OUTPUT_NAME = "photo_storyboard.png"


def _font(size):
    try:
        return ImageFont.truetype(font_manager.findfont("DejaVu Sans"), size)
    except Exception:
        return ImageFont.load_default()


def _fit_into(img, box_w, box_h, bg):
    """Scale a PIL image to fit inside a box (keeping its shape), centered."""
    img = img.copy()
    img.thumbnail((box_w, box_h), Image.LANCZOS)
    canvas = Image.new("RGB", (box_w, box_h), bg)
    canvas.paste(img, ((box_w - img.width) // 2, (box_h - img.height) // 2))
    return canvas


def main():
    if not os.path.isfile(bv.MATCHES_FILE):
        print("trail_matches.json not found — run trail_matcher.py first.")
        sys.exit(1)

    # Use the Settings tab, but never in draft size (the storyboard should look like the real video).
    settings = dict(bv.load_excel_settings() or {})
    settings["Draft Mode"] = "no"
    bv.apply_settings(settings)
    try:
        columns = int(max(1, round(float(settings.get("Storyboard Columns") or 5))))
    except (TypeError, ValueError):
        columns = 5

    gpx_path = bv.find_gpx_file()
    lats, lons, eles, trail_name = bv.load_track(gpx_path)
    lats, lons, eles = bv.smooth_track(lats, lons, eles)
    xs, ys = bv.latlon_to_mercator(lats, lons)

    matches = bv.load_matches()
    bv.TOTAL_DIST_M = float(matches["total_distance_m"])
    overrides = bv.load_excel_overrides()
    photos = bv.build_photo_list(matches, overrides, lats, lons, max_px=900)
    if not photos:
        print("No photos found — check the photo paths in trail_matches.json.")
        sys.exit(1)
    ordered = bv.order_photos(photos)

    bv.PHOTO_FRACS = [p["frac"] for p in photos]
    bv.resolve_map_heading(xs, ys)        # 'auto' Map Heading needs the trail's shape before the tiles are fetched
    print("Fetching basemap tiles..." if (bv.USE_BASEMAP and bv.HAVE_CONTEXTILY) else "Using a plain map background.")
    basemap_img, basemap_extent = bv.fetch_basemap(lats, lons)
    photo_xy = [bv.latlon_to_mercator(np.array([p["lat"]]), np.array([p["lon"]])) for p in photos]
    photo_xy = [(px[0], py[0]) for px, py in photo_xy]

    bg_rgb = tuple(int(bv.COLORS["bg"].lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    map_w = int(round(PANEL_HEIGHT_PX * bv.FIG_W / bv.FIG_H))
    panels = []
    for pos, p in enumerate(ordered, start=1):
        fig = plt.figure(figsize=(bv.FIG_W, bv.FIG_H), dpi=100, facecolor=bv.COLORS["bg"])
        gs = GridSpec(2, 1, figure=fig, height_ratios=[8.5, 1.5]) if bv.elevation_uses_own_row() \
            else GridSpec(1, 1, figure=fig)
        bv.draw_map_frame(fig, gs, lats, lons, eles, trail_name, p["frac"], basemap_img,
                          basemap_extent, xs, ys, photo_xy, zoom_t=0.0, show_corner_title=False)
        # ring around this photo's pin
        ax = fig.axes[0]
        ring = (0.035 * bv.FIG_W * 72) ** 2
        hx_, hy_ = photo_xy[p["index"]]
        if bv.MAP_HEADING:
            hx_, hy_ = (float(v) for v in bv._rotate_xy(hx_, hy_, bv.MAP_HEADING,
                                                       (xs.max() + xs.min()) / 2, (ys.max() + ys.min()) / 2))
        ax.scatter([hx_], [hy_], s=ring, facecolors="none",
                   edgecolors="#ff4d4d", linewidths=2, zorder=9)
        buf = io.BytesIO()
        fig.savefig(buf, format="png", facecolor=bv.COLORS["bg"])
        plt.close(fig)
        buf.seek(0)
        map_img = _fit_into(Image.open(buf).convert("RGB"), map_w, PANEL_HEIGHT_PX, bg_rgb)
        photo_img = _fit_into(Image.fromarray(p["img"]), map_w, PANEL_HEIGHT_PX, bg_rgb)

        panel = Image.new("RGB", (map_w * 2 + GAP_PX, PANEL_HEIGHT_PX + LABEL_HEIGHT_PX), (22, 22, 22))
        panel.paste(map_img, (0, LABEL_HEIGHT_PX))
        panel.paste(photo_img, (map_w + GAP_PX, LABEL_HEIGHT_PX))
        label = f"{pos}. {p['name']}   {p['frac'] * 100:.0f}% along trail"
        if p["caption"]:
            label += f"   {p['caption']}"
        if p.get("photo_num") not in (None, ""):
            label += "   (Photo # set)"
        ImageDraw.Draw(panel).text((8, 7), label, fill=(235, 235, 235), font=_font(17))
        panels.append(panel)
        print(f"  panel {pos}/{len(ordered)}: {p['name']}")

    pw, ph = panels[0].size
    rows = (len(panels) + columns - 1) // columns
    sheet = Image.new("RGB", (columns * pw + (columns + 1) * GAP_PX, rows * ph + (rows + 1) * GAP_PX), (12, 12, 12))
    for k, panel in enumerate(panels):
        r, c = divmod(k, columns)
        sheet.paste(panel, (GAP_PX + c * (pw + GAP_PX), GAP_PX + r * (ph + GAP_PX)))

    out = os.path.join(bv.SCRIPT_DIR, OUTPUT_NAME)
    sheet.save(out)
    print(f"\nSaved storyboard to {out}")


if __name__ == "__main__":
    main()
