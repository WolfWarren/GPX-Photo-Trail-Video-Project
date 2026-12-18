#!/usr/bin/env python3
"""
preview_frames.py — a few stills of your real video design, in seconds.

Run it from the project folder (after trail_matcher.py). It draws exactly the same frames as
build_video.py — map, trail, title, distance counter or bar, elevation profile, compass, photo
screens, intro and exit — but only five of them, so you can check the look without rendering
the whole video. It uses the settings in trail_photos.xlsx (Draft Mode is ignored: the stills
are full size).

Outputs, next to this script:
    preview_1_intro.png   preview_2_map.png   preview_3_photo.png
    preview_4_photo.png   preview_5_exit.png  preview_contact_sheet.png (all five side by side)
"""

import os
import sys
import tempfile
import shutil

from matplotlib import font_manager
from PIL import Image, ImageDraw, ImageFont

import build_video as bv

PREVIEW_PHOTO_PX = 2400        # photos are shrunk to this many pixels (longest side) to keep it quick


def _font(size):
    try:
        return ImageFont.truetype(font_manager.findfont("DejaVu Sans"), size)
    except Exception:
        return ImageFont.load_default()


def main():
    settings = dict(bv.load_excel_settings() or {})
    settings["Draft Mode"] = "off"            # stills should be full size
    bv.apply_settings(settings)

    gpx_path = bv.find_gpx_file()
    lats, lons, eles, trail_name = bv.load_track(gpx_path)
    lats, lons, eles = bv.smooth_track(lats, lons, eles)
    matches = bv.load_matches()

    chosen = {}

    def pick(plan):
        """Choose one representative frame for each kind of screen."""
        intro = [p for p in plan if p[0] == "intro"]
        if intro:
            _, start, n, _ = intro[0]
            chosen["1_intro"] = start + int(n * 0.8)             # after its fade-in
        moves = [p for p in plan if p[0] == "move"]
        if moves:
            _, start, n, _ = moves[len(moves) // 2]
            chosen["2_map"] = start + n // 2
        pauses = [p for p in plan if p[0] == "pause"]
        if pauses:
            a = pauses[len(pauses) // 3]
            chosen["3_photo"] = a[1] + int(a[2] * 0.55)
            if len(pauses) > 1:
                b = pauses[(2 * len(pauses)) // 3]
                if b[1] != a[1]:
                    chosen["4_photo"] = b[1] + int(b[2] * 0.55)
        exits = [p for p in plan if p[0] == "exit"]
        if exits:
            _, start, n, _ = exits[0]
            chosen["5_exit"] = start + int(n * 0.4)
        return set(chosen.values())

    bv.PREVIEW_SELECTOR = pick
    bv.PHOTO_MAX_PX = PREVIEW_PHOTO_PX

    saved = []
    with tempfile.TemporaryDirectory(dir=bv.SCRIPT_DIR) as frame_dir:
        print("Drawing preview frames...")
        bv.render_frames(lats, lons, eles, trail_name, matches, frame_dir)
        for key in sorted(chosen):
            src = os.path.join(frame_dir, f"frame_{chosen[key]:05d}.png")
            if not os.path.isfile(src):
                continue
            kind = key.split("_", 1)[1]
            dest = os.path.join(bv.SCRIPT_DIR, f"preview_{key.split('_')[0]}_{kind}.png")
            shutil.copyfile(src, dest)
            saved.append((kind, dest))

    if not saved:
        print("No preview frames were drawn — check that trail_matches.json and the photos are in place.")
        sys.exit(1)

    # one contact sheet with everything side by side
    ims = [(k, Image.open(p).convert("RGB")) for k, p in saved]
    h = 760
    ims = [(k, im.resize((int(im.width * h / im.height), h), Image.LANCZOS)) for k, im in ims]
    pad = 12
    sheet = Image.new("RGB", (sum(im.width for _, im in ims) + pad * (len(ims) + 1), h + 2 * pad + 30), (30, 30, 30))
    draw = ImageDraw.Draw(sheet)
    x = pad
    for kind, im in ims:
        sheet.paste(im, (x, pad + 30))
        draw.text((x + 4, pad + 4), kind, fill=(235, 235, 235), font=_font(18))
        x += im.width + pad
    out = os.path.join(bv.SCRIPT_DIR, "preview_contact_sheet.png")
    sheet.save(out)
    print("\nSaved:")
    for _, p in saved:
        print("  ", p)
    print("  ", out)


if __name__ == "__main__":
    main()
