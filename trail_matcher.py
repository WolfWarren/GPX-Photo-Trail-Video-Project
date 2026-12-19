#!/usr/bin/env python3
"""
trail_matcher.py

Matches photos to points along a GPX trail.

For each photo, this tries (in order):
  1. Real GPS EXIF data, snapped to the nearest trail point — but the
     search only moves FORWARD along the trail as photos progress in
     time. This matters for out-and-back trails: the outbound and
     return legs pass through the same coordinates, so GPS alone can't
     tell which pass a photo belongs to. Chronological order can.
  2. If a photo has no GPS, it's interpolated evenly into the gap
     between its nearest GPS-tagged neighbors (in time).
  3. If NO photos have GPS at all, everything falls back to spacing
     evenly across the whole trail, same as before.

Photos are also timestamped (from EXIF DateTimeOriginal, falling back
to the GPS timestamp, then the file's modified time) and processed/
output in chronological order.

NO ARGUMENTS NEEDED. Just place your files like this:

    GPX Project/
        trail_matcher.py       <- this script
        YourTrail.gpx           <- any single .gpx file, found automatically
        photos/                 <- put all your photos in here
            IMG_0001.jpeg
            IMG_0002.heic
            ...

Then just run:
    python trail_matcher.py

Output: trail_matches.json, written next to the script.
"""

import bisect
import datetime
import glob
import json
import math
import os
import sys

import gpxpy
from PIL import Image, ExifTags

try:
    import pillow_heif
    pillow_heif.register_heif_opener()  # lets PIL open .heic/.heif files transparently
except ImportError:
    pass  # HEIC photos will fail to load with a clear error if this isn't installed

try:
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.properties import PageSetupProperties
    HAVE_OPENPYXL = True
except ImportError:
    HAVE_OPENPYXL = False

# ---- Configuration ---------------------------------------------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PHOTOS_DIR = os.path.join(SCRIPT_DIR, "photos")
OUTPUT_FILE = os.path.join(SCRIPT_DIR, "trail_matches.json")
EXCEL_FILE = os.path.join(SCRIPT_DIR, "trail_photos.xlsx")
PHOTO_EXTENSIONS = (".jpg", ".jpeg", ".png", ".heic", ".heif")
GPS_SNAP_MAX_M = 1000      # ignore a photo's GPS if it's this far (meters) from the trail
BACKTRACK_TOLERANCE_PTS = 8  # allow the forward-search cursor to look this many points
                              # behind itself, to absorb minor GPS jitter when photos are
                              # taken close together in time/place
NEARBY_SEARCH_DIST_M = 300  # on a loop/lollipop trail that passes close to the same spot
                              # more than once, prefer a good-enough match within this many
                              # meters of trail distance AHEAD of the cursor over a more
                              # exact match much further down the trail
NEARBY_ACCEPT_M = 25        # a nearby-window match only "counts" if it's this confidently
                              # close -- otherwise fall through to the full search instead
TIME_WINDOW_SEC = 180       # when the GPX has timestamps, a photo's GPS is only snapped to track
                              # points recorded within this many seconds of when it was taken
                              # (after correcting for the camera-vs-GPS clock difference). This is
                              # what tells the two passes of a loop apart.
TIME_SLACK_SEC = 300        # photos taken more than this far outside the recording are ignored
                              # by the time logic
MAX_CLOCK_MEDIAN_M = 75     # the camera/GPS clock offset is only trusted if photos land this
                              # close (median, meters) to the track at their time-matched spot
# -----------------------------------------------------------------------

GPS_IFD_TAG = 0x8825
EXIF_IFD_TAG = 0x8769
DATETIME_ORIGINAL_TAG = 0x9003
DATETIME_TAG = 0x0132


def resolve_photo_path(photo_path):
    """Relative photo paths are relative to the project folder; absolute ones are used as is."""
    return os.path.join(SCRIPT_DIR, photo_path)


def find_gpx_file():
    gpx_files = glob.glob(os.path.join(SCRIPT_DIR, "*.gpx"))
    if not gpx_files:
        sys.exit(f"ERROR: No .gpx file found in {SCRIPT_DIR}\n"
                  f"Place your trail's .gpx file in that folder and try again.")
    if len(gpx_files) > 1:
        print(f"NOTE: Multiple .gpx files found, using the first one: {os.path.basename(gpx_files[0])}")
    return gpx_files[0]


def find_photos():
    if not os.path.isdir(PHOTOS_DIR):
        sys.exit(f"ERROR: Photos folder not found: {PHOTOS_DIR}\n"
                  f"Create a 'photos' folder next to this script and put your photos in it.")

    photos = [
        os.path.join(PHOTOS_DIR, f)
        for f in sorted(os.listdir(PHOTOS_DIR))
        if f.lower().endswith(PHOTO_EXTENSIONS)
    ]

    if not photos:
        sys.exit(f"ERROR: No photos found in {PHOTOS_DIR}\n"
                  f"Supported types: {', '.join(PHOTO_EXTENSIONS)}")

    return photos


def _dms_to_decimal(dms, ref):
    d, m, s = [float(x) for x in dms]
    dec = d + m / 60 + s / 3600
    if ref in ("S", "W"):
        dec = -dec
    return dec


def read_photo_exif(photo_path):
    """Return (gps_or_None, timestamp_or_None, timestamp_source) for a photo.
    gps is (lat, lon). timestamp is a datetime. timestamp_source is one of
    'exif', 'gps', 'file_mtime', or None."""
    lat_lon = None
    timestamp = None
    ts_source = None

    try:
        img = Image.open(photo_path)
        exif = img.getexif()

        if exif:
            # ---- GPS ----
            gps_ifd = exif.get_ifd(GPS_IFD_TAG)
            if gps_ifd:
                tags = {ExifTags.GPSTAGS.get(k, k): v for k, v in gps_ifd.items()}
                if "GPSLatitude" in tags and "GPSLongitude" in tags:
                    lat = _dms_to_decimal(tags["GPSLatitude"], tags.get("GPSLatitudeRef", "N"))
                    lon = _dms_to_decimal(tags["GPSLongitude"], tags.get("GPSLongitudeRef", "E"))
                    lat_lon = (lat, lon)

            # ---- Timestamp: prefer DateTimeOriginal (camera capture time) ----
            exif_sub = exif.get_ifd(EXIF_IFD_TAG)
            raw_dt = None
            if exif_sub and DATETIME_ORIGINAL_TAG in exif_sub:
                raw_dt = exif_sub[DATETIME_ORIGINAL_TAG]
            elif DATETIME_TAG in exif:
                raw_dt = exif[DATETIME_TAG]

            if raw_dt:
                try:
                    timestamp = datetime.datetime.strptime(raw_dt, "%Y:%m:%d %H:%M:%S")
                    ts_source = "exif"
                except ValueError:
                    pass

            # fallback: GPS date/time (UTC)
            if timestamp is None and gps_ifd:
                tags = {ExifTags.GPSTAGS.get(k, k): v for k, v in gps_ifd.items()}
                if "GPSDateStamp" in tags and "GPSTimeStamp" in tags:
                    try:
                        date_part = datetime.datetime.strptime(tags["GPSDateStamp"], "%Y:%m:%d")
                        h, m_, s_ = tags["GPSTimeStamp"]
                        timestamp = date_part + datetime.timedelta(
                            hours=float(h), minutes=float(m_), seconds=float(s_))
                        ts_source = "gps"
                    except (ValueError, TypeError):
                        pass
    except Exception as e:
        print(f"NOTE: couldn't read EXIF from {os.path.basename(photo_path)} ({e})")

    if timestamp is None:
        try:
            timestamp = datetime.datetime.fromtimestamp(os.path.getmtime(photo_path))
            ts_source = "file_mtime"
        except OSError:
            pass

    return lat_lon, timestamp, ts_source


def haversine(lat1, lon1, lat2, lon2):
    R = 6371000.0
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = (math.sin(dphi / 2) ** 2
         + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2) ** 2)
    return 2 * R * math.asin(math.sqrt(a))


def load_track_points(gpx_path):
    with open(gpx_path, "r", encoding="utf-8") as f:
        gpx = gpxpy.parse(f)

    points = []
    for track in gpx.tracks:
        for segment in track.segments:
            for pt in segment.points:
                points.append((pt.latitude, pt.longitude, pt.elevation))

    if not points:
        raise ValueError(f"No track points found in {gpx_path}")

    return points


def cumulative_distances(points):
    dists = [0.0]
    for i in range(1, len(points)):
        lat1, lon1, _ = points[i - 1]
        lat2, lon2, _ = points[i]
        dists.append(dists[-1] + haversine(lat1, lon1, lat2, lon2))
    return dists


def point_at_distance(points, dists, target_dist):
    if target_dist <= dists[0]:
        return points[0]
    if target_dist >= dists[-1]:
        return points[-1]

    lo, hi = 0, len(dists) - 1
    while lo < hi - 1:
        mid = (lo + hi) // 2
        if dists[mid] <= target_dist:
            lo = mid
        else:
            hi = mid

    seg_start_d, seg_end_d = dists[lo], dists[hi]
    seg_len = seg_end_d - seg_start_d
    frac = 0.0 if seg_len == 0 else (target_dist - seg_start_d) / seg_len

    lat1, lon1, ele1 = points[lo]
    lat2, lon2, ele2 = points[hi]
    lat = lat1 + (lat2 - lat1) * frac
    lon = lon1 + (lon2 - lon1) * frac
    ele = None
    if ele1 is not None and ele2 is not None:
        ele = ele1 + (ele2 - ele1) * frac

    return (lat, lon, ele)


def snap_forward(lat, lon, points, dists, cursor_idx):
    """Find the nearest trackpoint to (lat, lon), searching only from
    (cursor_idx - BACKTRACK_TOLERANCE_PTS) onward. This is what lets an
    out-and-back trail (or a loop/lollipop that passes close to the same
    spot more than once) correctly tell one pass from another: since
    photos are processed in chronological order and the search cursor
    only moves forward, a photo taken on a later pass naturally matches
    that pass's trackpoint instead of snapping back to an earlier
    (spatially identical) one.

    This searches in two tiers: first a "nearby" window within
    NEARBY_SEARCH_DIST_M of the cursor, and only falls back to searching
    the entire rest of the trail if nothing confidently close turns up
    nearby. Without this, a plain "closest match anywhere ahead" search
    can wrongly jump PAST the correct nearby pass to grab a more
    spatially exact match on a much later pass -- which then throws off
    every photo after it, since the cursor is left far ahead of where
    it should be.

    Returns (fraction, distance_m, lat, lon, elevation, offset_m, new_cursor_idx).
    """
    search_start = max(0, cursor_idx - BACKTRACK_TOLERANCE_PTS)
    total_dist = dists[-1]
    cursor_dist = dists[search_start]

    nearby_end_idx = search_start
    for i in range(search_start, len(points)):
        if dists[i] - cursor_dist > NEARBY_SEARCH_DIST_M:
            break
        nearby_end_idx = i

    best_idx, best_d = search_start, float("inf")
    for i in range(search_start, nearby_end_idx + 1):
        plat, plon, _ = points[i]
        d = haversine(lat, lon, plat, plon)
        if d < best_d:
            best_d, best_idx = d, i

    if best_d > NEARBY_ACCEPT_M and nearby_end_idx + 1 < len(points):
        for i in range(nearby_end_idx + 1, len(points)):
            plat, plon, _ = points[i]
            d = haversine(lat, lon, plat, plon)
            if d < best_d:
                best_d, best_idx = d, i

    frac = dists[best_idx] / total_dist if total_dist else 0.0
    plat, plon, pele = points[best_idx]
    return frac, dists[best_idx], plat, plon, pele, best_d, best_idx


def load_track_times(gpx_path):
    """Per-trackpoint recording times as epoch seconds (UTC), or None if the
    GPX doesn't have usable timestamps on every point."""
    with open(gpx_path, "r", encoding="utf-8") as f:
        gpx = gpxpy.parse(f)
    secs = []
    for track in gpx.tracks:
        for segment in track.segments:
            for pt in segment.points:
                if pt.time is None:
                    return None
                t = pt.time if pt.time.tzinfo else pt.time.replace(tzinfo=datetime.timezone.utc)
                secs.append(t.timestamp())
    if len(secs) < 2 or secs[-1] - secs[0] < 60:
        return None
    if any(b < a for a, b in zip(secs, secs[1:])):
        return None
    return secs


def naive_to_epoch(dt):
    """A photo's EXIF time is local clock time with no timezone; treat its
    face value as UTC so a single offset (found later) maps it to GPX time."""
    return dt.replace(tzinfo=datetime.timezone.utc).timestamp()


def dist_at_time(t, secs, dists):
    """Distance along the trail (m) at epoch time t, clamped to the recording."""
    if t <= secs[0]:
        return dists[0]
    if t >= secs[-1]:
        return dists[-1]
    hi = bisect.bisect_left(secs, t)
    lo = hi - 1
    span = secs[hi] - secs[lo]
    frac = 0.0 if span == 0 else (t - secs[lo]) / span
    return dists[lo] + (dists[hi] - dists[lo]) * frac


def estimate_clock_offset(photo_samples, points, dists, secs):
    """Find the number of seconds to ADD to a photo's EXIF clock time to get
    GPX time (covers timezone + camera/watch clock drift). photo_samples is
    a list of (photo_epoch, lat, lon) for photos that have GPS. The offset
    that puts those photos closest to the track at their time-matched spot
    wins. Returns None if there's too little data or no offset fits well."""
    if len(photo_samples) < 2:
        return None

    def cost(offset):
        total, dlist = 0.0, []
        for pe, lat, lon in photo_samples:
            t = pe + offset
            if t < secs[0] - TIME_SLACK_SEC or t > secs[-1] + TIME_SLACK_SEC:
                d = 150.0
            else:
                plat, plon, _ = point_at_distance(points, dists, dist_at_time(t, secs, dists))
                d = haversine(lat, lon, plat, plon)
            dlist.append(d)
            total += min(d, 150.0)
        return total, dlist

    best = None
    for k in range(-56, 57):           # whole + quarter hours, -14h .. +14h
        off = k * 900
        c, _ = cost(off)
        if best is None or c < best[0]:
            best = (c, off)
    for step_off in range(-900, 901, 30):  # fine-tune for clock drift
        off = best[1] + step_off
        c, _ = cost(off)
        if c < best[0]:
            best = (c, off)

    _, dlist = cost(best[1])
    dlist.sort()
    median = dlist[len(dlist) // 2]
    if median > MAX_CLOCK_MEDIAN_M:
        return None
    return best[1]


def snap_timed(lat, lon, points, dists, secs, t_gpx, cursor_idx):
    """Like snap_forward, but only considers trackpoints recorded within
    TIME_WINDOW_SEC of when the photo was taken, so a loop's second pass
    can't be mistaken for the first (or vice versa). Same return shape as
    snap_forward, or None if no trackpoint falls in the window."""
    total_dist = dists[-1]
    lo_t, hi_t = t_gpx - TIME_WINDOW_SEC, t_gpx + TIME_WINDOW_SEC
    start = max(0, cursor_idx - BACKTRACK_TOLERANCE_PTS)
    cand = [i for i in range(start, len(points)) if lo_t <= secs[i] <= hi_t]
    if not cand:
        cand = [i for i in range(len(points)) if lo_t <= secs[i] <= hi_t]
    if not cand:
        return None
    best_idx, best_d = cand[0], float("inf")
    for i in cand:
        plat, plon, _ = points[i]
        d = haversine(lat, lon, plat, plon)
        if d < best_d:
            best_d, best_idx = d, i
    frac = dists[best_idx] / total_dist if total_dist else 0.0
    plat, plon, pele = points[best_idx]
    return frac, dists[best_idx], plat, plon, pele, best_d, best_idx


def match_photos(gpx_path, photo_paths):
    points = load_track_points(gpx_path)
    dists = cumulative_distances(points)
    total_dist = dists[-1]
    n = len(photo_paths)

    # Read EXIF (GPS + timestamp) for every photo up front
    raw = []
    for photo_path in photo_paths:
        gps, ts, ts_source = read_photo_exif(photo_path)
        raw.append({
            "photo": os.path.basename(photo_path),
            "photo_path": photo_path,
            "gps": gps,
            "timestamp": ts,
            "timestamp_source": ts_source,
        })

    # Process in chronological order — this is what makes forward-only
    # GPS snapping (and therefore correct out-and-back disambiguation) work.
    if raw and all(e["timestamp_source"] == "file_mtime" for e in raw):
        # No photo has a capture time (e.g. EXIF was stripped), so file dates
        # only reflect when the files were copied -- use the filenames instead.
        print("NOTE: no photo has an EXIF capture time -- ordering photos by filename.")
        raw.sort(key=lambda e: e["photo"].lower())
    else:
        raw.sort(key=lambda e: e["timestamp"] or datetime.datetime.max)

    # If the GPX recorded timestamps, use them: they say which pass of a
    # loop a photo belongs to, and position photos that have no GPS.
    secs = load_track_times(gpx_path)
    clock_offset = None
    if secs:
        samples = [(naive_to_epoch(e["timestamp"]), e["gps"][0], e["gps"][1])
                   for e in raw
                   if e["gps"] is not None and e["timestamp"] is not None
                   and e["timestamp_source"] == "exif"]
        clock_offset = estimate_clock_offset(samples, points, dists, secs)
        if clock_offset is None:
            print("NOTE: the GPX has timestamps but they couldn't be reliably lined up "
                  "with the photos' clocks -- using GPS + photo order only.")
        else:
            sign = "+" if clock_offset >= 0 else "-"
            h, rem = divmod(abs(int(clock_offset)), 3600)
            print(f"Using GPX timestamps: photo clock to GPX time offset {sign}{h}h {rem // 60:02d}m")

    entries = []
    any_gps = False
    cursor_idx = 0
    for e in raw:
        t_gpx = None
        if (clock_offset is not None and e["timestamp"] is not None
                and e["timestamp_source"] == "exif"):
            t = naive_to_epoch(e["timestamp"]) + clock_offset
            if secs[0] - TIME_SLACK_SEC <= t <= secs[-1] + TIME_SLACK_SEC:
                t_gpx = t

        if e["gps"] is not None:
            lat, lon = e["gps"]
            timed = (snap_timed(lat, lon, points, dists, secs, t_gpx, cursor_idx)
                     if t_gpx is not None else None)
            if timed is not None:
                frac, dist_m, snap_lat, snap_lon, ele, offset_m, new_cursor = timed
            else:
                frac, dist_m, snap_lat, snap_lon, ele, offset_m, new_cursor = snap_forward(
                    lat, lon, points, dists, cursor_idx)
            if offset_m <= GPS_SNAP_MAX_M:
                entries.append({
                    **e,
                    "fraction_along_trail": frac,
                    "distance_m": dist_m,
                    "lat": snap_lat,
                    "lon": snap_lon,
                    "elevation_m": ele,
                    "source": "gps",
                    "gps_offset_m": round(offset_m, 1),
                })
                cursor_idx = new_cursor
                any_gps = True
                continue
            else:
                e["gps_offset_m"] = round(offset_m, 1)      # keep it so the Photos tab can show how far off it was
                print(f"NOTE: {e['photo']} has GPS data but it's {offset_m:.0f}m from "
                      f"the trail (over the {GPS_SNAP_MAX_M}m limit) — treating it as "
                      f"if it has no GPS.")
        if t_gpx is not None:
            # No usable GPS: place it where the recording says you were at that time.
            t_dist = dist_at_time(t_gpx, secs, dists)
            t_lat, t_lon, t_ele = point_at_distance(points, dists, t_dist)
            entries.append({
                **e,
                "fraction_along_trail": t_dist / total_dist if total_dist else 0.0,
                "distance_m": t_dist, "lat": t_lat, "lon": t_lon, "elevation_m": t_ele,
                "source": "time",
            })
            cursor_idx = min(len(points) - 1, bisect.bisect_left(dists, t_dist))
            any_gps = True
            continue
        entries.append({**e, "fraction_along_trail": None, "source": "pending"})

    if not any_gps:
        fractions = [0.5] if n == 1 else [i / (n - 1) for i in range(n)]
        for e, frac in zip(entries, fractions):
            e["fraction_along_trail"] = frac
            e["source"] = "even_spacing"
        method = "even_spacing"
    else:
        i = 0
        while i < len(entries):
            if entries[i]["fraction_along_trail"] is not None:
                i += 1
                continue
            j = i
            while j < len(entries) and entries[j]["fraction_along_trail"] is None:
                j += 1

            start_frac = entries[i - 1]["fraction_along_trail"] if i > 0 else 0.0
            end_frac = entries[j]["fraction_along_trail"] if j < len(entries) else 1.0

            run_len = j - i
            for k in range(run_len):
                t = (k + 1) / (run_len + 1)
                entries[i + k]["fraction_along_trail"] = start_frac + (end_frac - start_frac) * t
                entries[i + k]["source"] = "interpolated"
            i = j
        method = "gps_time_assisted" if clock_offset is not None else "gps_with_interpolated_gaps"

    # Sanity check: flag placements that imply an implausible pace between
    # consecutive photos (usually a photo snapped to the wrong pass of a loop).
    prev = None
    for e in entries:
        if (prev is not None and e["timestamp_source"] == "exif"
                and prev["timestamp_source"] == "exif"):
            dt = (e["timestamp"] - prev["timestamp"]).total_seconds()
            dd = abs(e["fraction_along_trail"] - prev["fraction_along_trail"]) * total_dist
            if dt >= 30 and dd / dt > 4.0:
                print(f"NOTE: {prev['photo']} -> {e['photo']} covers {dd:.0f} m in {dt:.0f} s "
                      f"({dd / dt * 3.6:.0f} km/h) -- check these photos' positions.")
        prev = e

    results = []
    for e in entries:
        frac = e["fraction_along_trail"]
        if "distance_m" not in e:
            target_dist = frac * total_dist
            lat, lon, ele = point_at_distance(points, dists, target_dist)
            e["distance_m"] = target_dist
            e["lat"] = lat
            e["lon"] = lon
            e["elevation_m"] = ele

        results.append({
            "photo": e["photo"],
            "photo_path": os.path.relpath(e["photo_path"], SCRIPT_DIR).replace(os.sep, "/"),
            "fraction_along_trail": round(e["fraction_along_trail"], 4),
            "distance_m": round(e["distance_m"], 1),
            "lat": round(e["lat"], 6),
            "lon": round(e["lon"], 6),
            "elevation_m": round(e["elevation_m"], 2) if e["elevation_m"] is not None else None,
            "source": e["source"],
            "timestamp": e["timestamp"].isoformat() if e["timestamp"] else None,
            "timestamp_source": e["timestamp_source"],
            **({"gps_offset_m": e["gps_offset_m"]} if "gps_offset_m" in e else {}),
            **({"photo_lat": round(e["gps"][0], 6), "photo_lon": round(e["gps"][1], 6)} if e.get("gps") else {}),
        })

    lats_all = [p[0] for p in points]
    lons_all = [p[1] for p in points]

    return {
        "gpx_file": os.path.basename(gpx_path),
        "total_distance_m": round(total_dist, 1),
        "total_trackpoints": len(points),
        "num_photos": n,
        "method": method,
        "matches": results,
        "lat_min": min(lats_all), "lat_max": max(lats_all),
        "lon_min": min(lons_all), "lon_max": max(lons_all),
    }


# Settings that were renamed: old name -> new name (so values carry over from older spreadsheets).
LEGACY_SETTING_NAMES = {
    "Close Photo Time": "Crossfade Cutoff Time",
    "Tracker Size": "Marker Size",
    "Tracker Color": "Marker Color",
    "Tracker Outline Color": "Marker Outline Color",
}


def read_existing_settings(excel_path):
    """If trail_photos.xlsx already exists, pull forward whatever's on its
    Settings and Advanced tabs (colors, defaults, unit, etc.) so re-running
    the matcher (e.g. after swapping in new photos) doesn't wipe out
    customization. Values are matched by setting name, so they carry over even
    if a setting has moved between tabs. Heading rows are skipped."""
    if not HAVE_OPENPYXL or not os.path.isfile(excel_path):
        return None
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        settings = {}
        found = False
        for sheet_name in wb.sheetnames:
            if sheet_name in ("Photos", "Help"):
                continue
            found = True
            for row in wb[sheet_name].iter_rows(min_row=2, values_only=True):
                if row and row[0] and not (row[1] is None and (len(row) < 3 or row[2] is None)):
                    settings[row[0]] = row[1]
        for old_name, new_name in LEGACY_SETTING_NAMES.items():
            if old_name in settings and new_name not in settings:
                settings[new_name] = settings[old_name]
        return settings if found else None
    except Exception as e:
        print(f"NOTE: couldn't read existing Settings tabs ({e}), using defaults.")
        return None


# ---- Layout of the Settings (everyday) and Advanced (rarely needed) tabs ------------
# Each tab is a list of (HEADING, [(subheading, [setting names...]), ...]).
SETTINGS_LAYOUT = [
    ("TRAIL & TESTING", [
        ("Name (used in the on-screen title and the intro)", ["Trail Title"]),
        ("Quick Test Render", ["Draft Mode"]),
    ]),
    ("VIDEO", [
        ("Size & Speed", ["Video Shape", "Video Width", "Video Height", "Frame Rate", "Unit"]),
    ]),
    ("TRAIL ANIMATION", [
        ("Total Time", ["Trail Duration Target"]),
        ("Time Limits Per Leg (leave both blank for one steady speed)", ["Min Leg Time", "Max Leg Time"]),
        ("Skip The Trail (Cross-fade Instead)", ["Crossfade Cutoff Time"]),
    ]),
    ("PHOTOS", [
        ("How Long Each Photo Shows", ["Default Time Photo"]),
        ("Photo Fit", ["Photo Fill Style"]),
    ]),
    ("TEXT STYLE", [
        ("Font", ["Font Name", "Font Size"]),
    ]),
]

LOOK_LAYOUT = [
    ("COLORS", [
        ("All colors (type a hex code like #C68B4A)", ["Background Color", "Font Color", "Trail Color",
                                                      "Completed Color", "Marker Color", "Photo Spot Color",
                                                      "Intro Backdrop Color"]),
    ]),
    ("TRAIL & MAP LOOK", [
        ("Map Background", ["Background Style"]),
        ("Trail Line", ["Trail Line Width", "Trail Smoothing", "Trail Edge Softness", "Trail Edge Fade"]),
        ("Markers", ["Marker Size", "Photo Spot Size"]),
    ]),
    ("TITLE", [
        ("On-screen title (the name comes from Trail Title on the Settings tab)",
         ["Show Title", "Title Bold", "Title Position", "Title Background"]),
    ]),
]

FITTING_LAYOUT = [
    ("FITTING THE IMAGE", [
        ("Whole Frame", ["Frame Padding", "Text Margin", "Text Margin Left/Right", "Text Margin Top/Bottom"]),
        ("Map Fit (space around the trail)", ["Map Zoom", "Map Padding Left/Right", "Map Padding Top/Bottom"]),
    ]),
]

FADES_LAYOUT = [
    ("FADES", [
        ("Fades (photos, intro and ending)", ["Photo Fade In", "Photo Fade Out", "Photo Crossfade",
                                               "Intro Fade In", "Exit Fade Out"]),
    ]),
    ("PHOTO TIME STAMP", [
        ("Show & Style", ["Show Time", "Time Bold", "Time Position", "Time Background"]),
    ]),
]

ADDONS_LAYOUT = [
    ("ANIMATED ZOOM", [
        ("Camera Zoom-In", ["Animate Zoom", "Animate Zoom Amount", "Zoom In Time"]),
    ]),
    ("ELEVATION PROFILE", [
        ("Show & Style", ["Show Elevation", "Elevation Style", "Elevation Look", "Elevation Min Range",
                          "Elevation Opacity"]),
    ]),
    ("DISTANCE COUNTER", [
        ("Show & Wording", ["Show Distance Tracker", "Distance Tracker Display", "Distance Tracker Text",
                            "Distance Tracker Decimals", "Distance Tracker Bold"]),
        ("Position & Background", ["Distance Tracker Position", "Distance Tracker Background"]),
        ("Progress Bar", ["Distance Bar Style", "Distance Bar Width", "Distance Bar Thickness",
                          "Distance Bar Percent"]),
    ]),
    ("COMPASS", [
        ("North Indicator", ["Show Compass", "Compass Style", "Compass Position", "Compass Size"]),
    ]),
]

INTRO_LAYOUT = [
    ("INTRO & EXIT SCREENS", [
        ("Intro (start of video)", ["Intro Length", "Intro Style", "Intro Text Position",
                                     "Intro Show Trail Name", "Intro Name Bold", "Intro Show Distance", "Intro Show Date",
                                     "Intro Date", "Intro Details Bold"]),
        ("Exit (end of video)", ["Exit Length"]),
    ]),
]

STORYBOARD_LAYOUT = [
    ("STORYBOARD", [
        ("Photo order & position picture (run make_storyboard.py)", ["Storyboard Columns"]),
    ]),
]

ADVANCED_LAYOUT = [
    ("QUICK TEST DETAILS", [
        ("Draft Render Settings (Draft Mode itself is on the Settings tab)",
         ["Draft Size", "Draft Length", "Draft Frame Rate", "Draft Map Tiles"]),
    ]),
    ("TRAIL SPEED", [
        ("Pace By Speed (only used when Trail Duration Target is blank)", ["Trail Speed"]),
    ]),
    ("MAP DETAILS", [
        ("Map Sharpness", ["Map Detail"]),
        ("Map Orientation", ["Map Heading"]),
    ]),
    ("TEXT DETAILS", [
        ("Text Size Multipliers (times the Font Size on the Settings tab)",
         ["Title Size Multiplier", "Intro Size Multiplier", "Time Size Multiplier", "Distance Tracker Size Multiplier"]),
        ("Font For Each Piece Of Text", ["Title Font Name", "Intro Font Name", "Time Font Name", "Distance Tracker Font Name"]),
        ("Text Outline", ["Font Outline", "Font Outline Color", "Font Outline Size"]),
        ("Intro Spacing", ["Intro Top Padding"]),
    ]),
    ("MARKER OUTLINES", [
        ("Marker Outlines (size is a percent of the marker / pin size)",
         ["Marker Outline Color", "Marker Outline Percent", "Photo Spot Outline Color", "Photo Spot Outline Percent"]),
    ]),
]

# Tab order, tab color, and layout. Photos comes first and Help last (both built elsewhere).
TAB_LAYOUTS = [
    ("Settings", "1B2A21", SETTINGS_LAYOUT),
    ("Look & Colors", "C68B4A", LOOK_LAYOUT),
    ("Fitting", "8FA687", FITTING_LAYOUT),
    ("Fades & Time Stamp", "8FA687", FADES_LAYOUT),
    ("Add-Ons", "5E7A58", ADDONS_LAYOUT),
    ("Intro & Exit", "8FA687", INTRO_LAYOUT),
    ("Storyboard", "BFBFBF", STORYBOARD_LAYOUT),
    ("Advanced", "7F7F7F", ADVANCED_LAYOUT),
]

# What kind of value each setting holds -> its cell color and dropdown.
POSITIONS = "top-left,top-center,top-right,middle-left,center,middle-right,bottom-left,bottom-center,bottom-right"
KIND_OF = {}
# Feature switches read "on / off"; "show this?" questions read "yes / no".
ONOFF = ("Draft Mode", "Animate Zoom", "Trail Smoothing", "Font Outline", "Show Compass")
for _n in ("Draft Mode", "Draft Map Tiles", "Trail Smoothing", "Animate Zoom",
           "Show Elevation", "Intro Fade In", "Intro Show Trail Name", "Intro Show Distance", "Intro Show Date",
           "Exit Fade Out", "Show Title", "Title Background", "Show Time", "Time Background",
           "Distance Tracker Background", "Font Outline", "Title Bold", "Time Bold", "Intro Name Bold",
           "Intro Details Bold", "Distance Tracker Bold", "Show Compass", "Distance Bar Percent"):
    KIND_OF[_n] = "toggle"
for _n in ("Time Position", "Intro Text Position", "Title Position", "Distance Tracker Position", "Compass Position"):
    KIND_OF[_n] = "position"
for _n in ("Intro Backdrop Color", "Font Color", "Trail Color", "Completed Color", "Background Color",
           "Marker Color", "Photo Spot Color", "Font Outline Color", "Marker Outline Color",
           "Photo Spot Outline Color"):
    KIND_OF[_n] = "color"
for _n in ("Photo Fade In", "Photo Fade Out", "Photo Crossfade", "Default Time Photo", "Crossfade Cutoff Time",
           "Zoom In Time", "Intro Length", "Exit Length", "Min Leg Time", "Max Leg Time",
           "Trail Duration Target", "Draft Length"):
    KIND_OF[_n] = "seconds"
CHOICES = {
    "Video Shape": "3x4,photo ratio,mobile vertical (9:16),mobile horizontal (16:9),square (1:1),custom",
    "Unit": "metric,feet",
    "Background Style": "dark,satellite,topo,none",
    "Elevation Style": "strip,overlay",
    "Photo Fill Style": "pad,crop",
    "Intro Style": "map,backdrop",
    "Show Distance Tracker": "no,map,photos,both",
    "Distance Tracker Display": "text,bar,bar + text",
    "Distance Tracker Text": "distance,of total,remaining",
    "Map Heading": "north,auto",
    "Distance Bar Style": "pill,ticks",
    "Elevation Look": "photo pins,soft area",
    "Compass Style": "rose,minimal",
    "Font Name": "serif,sans-serif,monospace",
    "Title Font Name": "serif,sans-serif,monospace",
    "Intro Font Name": "serif,sans-serif,monospace",
    "Time Font Name": "serif,sans-serif,monospace",
    "Distance Tracker Font Name": "serif,sans-serif,monospace",
}
for _n in CHOICES:
    KIND_OF[_n] = "choice"
KIND_OF["Trail Title"] = "text"
KIND_OF["Intro Date"] = "text"
# anything not listed above is a plain number (sizes, percents, multipliers...)

KIND_FILL = {"toggle": "D9EAD3", "position": "CFE2F3", "color": "FFF2CC", "seconds": "E1D5E7",
             "number": "FCE5CD", "choice": "D0E0E3", "text": "FFFFFF"}
KIND_LEGEND = [("toggle", "Yes / No  or  On / Off"), ("position", "Position on the screen"), ("color", "Color (hex code)"),
               ("seconds", "Time in seconds"), ("number", "Size / amount (number)"),
               ("choice", "Pick from a list"), ("text", "Free text")]


def oriented_size(path):
    """(width, height) of a photo as it is DISPLAYED (EXIF rotation applied). Only the file
    header is read, so this is fast."""
    with Image.open(path) as img:
        w, h = img.size
        try:
            if img.getexif().get(0x0112) in (5, 6, 7, 8):
                w, h = h, w
        except Exception:
            pass
    return w, h


def compute_photo_ratio(matches):
    """The shape (width : height as small whole numbers, e.g. [3, 4]) shared by most of the
    photos — it's about the ratio, never the pixel size. Photos of the same shape but different
    pixel sizes count together. Returns None if no photo can be read."""
    from collections import Counter
    from fractions import Fraction
    ratios = []
    for m in matches:
        try:
            w, h = oriented_size(resolve_photo_path(m["photo_path"]))
            if w > 0 and h > 0:
                ratios.append(w / h)
        except Exception as e:
            print(f"WARNING: couldn't read photo size for {m['photo_path']} ({e})")
    if not ratios:
        return None
    buckets = Counter(round(r, 2) for r in ratios)
    best = max(buckets.values())
    # tie between shapes: prefer the one with the tallest (smallest width/height) ratio
    chosen = min(b for b, n in buckets.items() if n == best)
    members = sorted(r for r in ratios if round(r, 2) == chosen)
    typical = members[len(members) // 2]
    frac = Fraction(typical).limit_denominator(20)
    return [frac.numerator, frac.denominator]


def write_auto_trail_times(wb, result):
    """Write the Auto Trail Time and Speed formulas using build_video.py's timing rules.
    Leg distances come from the builder's own (smoothed) track and are kept in a hidden
    column. They are fixed when written: re-ordering photos or moving Map Lat/Long
    afterwards does not update them."""
    import build_video as bv     # imported fresh, so these are the builder's built-in defaults

    cells = {}
    for sheet in wb.worksheets:
        if sheet.title not in ("Photos", "Help"):
            for row in sheet.iter_rows(min_row=2):
                if row[0].value:
                    cells[row[0].value] = f"'{sheet.title}'!$B${row[0].row}"

    def cell(name):
        return cells.get(name, "$XFD$1")          # a missing setting reads as blank

    def half_even(x):                             # same rounding as Python's round()
        return f"IF(MOD({x},1)=0.5,2*ROUND(({x})/2,0),ROUND({x},0))"

    def is_on(name):
        c = cell(name)
        return f'OR({c}&""="on",{c}&""="yes",{c}&""="true")'

    # Where the builder will place each photo: it re-snaps Map Lat/Long to its smoothed track
    smoothing = cells.get("Trail Smoothing")
    if smoothing:
        title, addr = smoothing.split("!")
        value = str(wb[title.strip("'")][addr.replace("$", "")].value).strip().lower()
        bv.TRAIL_SMOOTHING = value not in ("off", "no", "false")
    lats, lons, eles, _ = bv.load_track(os.path.join(SCRIPT_DIR, result["gpx_file"]))
    lats, lons, eles = bv.smooth_track(lats, lons, eles)
    total_m = result["total_distance_m"]
    ws = wb["Photos"]
    legs, prev = [], 0.0
    for row, m in enumerate(result["matches"], start=2):
        assert ws.cell(row, 1).value == m["photo"], "Photos tab doesn't match trail_matches.json"
        frac = m["fraction_along_trail"]
        lat, lon = ws.cell(row, 9).value, ws.cell(row, 10).value     # Map Lat / Map Long
        if lat is not None and lon is not None:
            frac = bv.nearest_fraction(float(lat), float(lon), lats, lons, hint_frac=frac)
        legs.append(abs(frac - prev) * total_m)
        prev = frac
    legs.append((1.0 - prev) * total_m)

    fr, dfr = cell("Frame Rate"), cell("Draft Frame Rate")
    draft_value = f"IF(ISNUMBER({dfr}),{dfr},{bv.DRAFT_FPS})"
    fps = (f"IF({is_on('Draft Mode')},MAX(1,{half_even(draft_value)}),"
           f"IF(AND(ISNUMBER({fr}),N({fr})>=1,N({fr})<=120),{half_even(f'N({fr})')},{bv.FPS}))")
    td, ts, cut = cell("Trail Duration Target"), cell("Trail Speed"), cell("Crossfade Cutoff Time")
    speed = (f"IF(AND(ISNUMBER({td}),N({td})>0),{total_m}/N({td}),"       # meters per second
             f"IF(AND(ISNUMBER({ts}),N({ts})>0),N({ts}),{bv.TRAIL_SPEED_MPS}))")
    close = f"IF(ISNUMBER({cut}),MAX(0,N({cut})),{bv.CLOSE_PHOTO_SEC})"
    mn_c, mx_c = cell("Min Leg Time"), cell("Max Leg Time")
    mn = f"IF(ISNUMBER({mn_c}),MAX(0,N({mn_c})),0)"
    mx = f"IF(AND(ISNUMBER({mx_c}),N({mx_c})>0),N({mx_c}),1E+99)"
    unlimited = f"OR({is_on('Constant Trail Speed')},{mx}<{mn},AND({mn}=0,{mx}=1E+99))"

    last_row = len(legs) + 1
    ws.cell(1, 15, "Builder Leg (m)")
    ws.column_dimensions["O"].hidden = True
    for row, leg in enumerate(legs, start=2):
        ws.cell(row, 15, leg)
        d = f"$O{row}"
        natural = f"{d}/{speed}"
        frames = (f"IF({unlimited},MAX(1,{half_even(f'({natural})*{fps}')}),"
                  f"INT(MAX({mn},MIN({mx},{natural}))*{fps}))")
        skipped = '"cross-fade"' if 2 < row < last_row else '"no trail"'
        flat = bv.DEFAULT_TRAIL_FLAT_SEC
        if flat is not None and 2 < row < last_row:
            skipped = f"MAX(1,INT({flat}*{fps}))/{fps}"
        ws.cell(row, 5).value = f"=IF({natural}<{close},{skipped},{frames}/{fps})"
        typed = f"$D{row}"
        used = (f"IF(ISNUMBER({typed}),IF(N({typed})<=0,0,MAX(1,INT(N({typed})*{fps}))/{fps}),"
                f"N($E{row}))")
        ws.cell(row, 6).value = f'=IF({used}=0,"",({d}/0.3048)/{used})'


def write_excel(result, excel_path):
    """Write a pre-filled, human-editable spreadsheet alongside the JSON.

    Photos tab — one row per photo:
      - Photo #        optional manual order: type a number to force this
                        photo into that position in the video (1 = first).
                        Blank = automatic order (the order photos were taken).
      - Display Length optional seconds to hold on this photo (blank = the
                        Settings tab's default photo time)
      - Trail Time     optional seconds the trail animation takes to reach
                        this photo from the previous one. Blank = automatic
                        (Trail Speed / Trail Duration Target); 0 = cross-fade
                        straight from the previous photo.
      - Distance       reference: real-world distance from the previous photo
      - Time/Date      reference: when the photo was taken
      - Map Lat/Long   where this photo sits on the trail map — pre-filled;
                        edit to nudge its pin.
    The last row, (end of trail), has its own Trail Time for the final
    stretch after the last photo.

    Settings tab — global defaults and style, preserved across re-runs of
    this script so swapping in new photos doesn't reset your customization.
    """
    if not HAVE_OPENPYXL:
        print("NOTE: openpyxl isn't installed, so trail_photos.xlsx wasn't created. "
              "Run: pip install openpyxl")
        return

    existing_settings = read_existing_settings(excel_path) or {}
    unit = existing_settings.get("Unit", "feet")
    if not isinstance(unit, str) or unit.lower() not in ("metric", "feet"):
        unit = "feet"

    def fmt_dist(meters):
        if unit.lower() == "feet":
            return round(meters * 3.28084, 1)
        return round(meters, 1)

    dist_unit_label = "ft" if unit.lower() == "feet" else "m"

    # Real-world size of the trail's bounding area (for the Settings tab)
    map_width_m = haversine(result["lat_min"], result["lon_min"], result["lat_min"], result["lon_max"])
    map_height_m = haversine(result["lat_min"], result["lon_min"], result["lat_max"], result["lon_min"])

    # Pixel dimensions of each matched photo (for the Settings tab)
    photo_dims = []
    for m in result["matches"]:
        try:
            w_, h_ = oriented_size(resolve_photo_path(m["photo_path"]))
            photo_dims.append((m["photo"], w_, h_))
        except Exception as e:
            print(f"WARNING: couldn't read photo size for {m['photo_path']} ({e})")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Photos"

    header_fill = PatternFill(start_color="1B2A21", end_color="1B2A21", fill_type="solid")
    header_font = Font(color="E9E2D0", bold=True)

    dist_label = "Distance (ft)" if unit.lower() == "feet" else "Distance (m)"
    off_label = "Off Trail (ft)" if unit.lower() == "feet" else "Off Trail (m)"
    headers = ["Photo Name", "Photo #", "Display Length", "Trail Time", "Auto Trail Time (s)",
               "Speed (ft/s)", dist_label, "Time/Date", "Map Lat", "Map Long",
               "Photo Lat", "Photo Long", "Match", off_label]
    ws.append(headers)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    ws.cell(row=1, column=2).comment = Comment(
        "Optional. Type a number to force this photo into that position in the video "
        "(1 = first). Leave blank to keep the automatic order (the order the photos were "
        "taken). Other photos fill the remaining positions.", "trail_matcher")
    ws.cell(row=1, column=3).comment = Comment(
        "Optional. Seconds to hold on this photo. Blank = Default Time Photo on the "
        "Settings tab.", "trail_matcher")
    ws.cell(row=1, column=4).comment = Comment(
        "Optional. Seconds the trail animation takes to get TO this photo from the "
        "previous one. Blank = automatic (Trail Speed / Trail Duration Target). "
        "0 = no trail, cross-fade straight from the previous photo. The (end of trail) "
        "row sets the final stretch after the last photo.", "trail_matcher")
    ws.cell(row=1, column=5).comment = Comment(
        "Information only (a formula). The seconds the trail animation WILL take to get to this "
        "photo when Trail Time is blank, worked out from Trail Speed / Trail Duration Target, "
        "Min and Max Leg Time on the Settings tab. "
        "Shows 'cross-fade' (or 'no trail' for the first photo / the end) when the leg is "
        "shorter than Crossfade Cutoff Time. Based on the photos in the order listed here.",
        "trail_matcher")
    ws.cell(row=1, column=6).comment = Comment(
        "Information only (a formula). The speed that results: leg distance divided by the "
        "time used (Trail Time if you typed one, otherwise Auto Trail Time), in feet per "
        "second, measured along the track the video draws.", "trail_matcher")
    ws.cell(row=1, column=11).comment = Comment(
        "Information only. The photo's own GPS location as saved by the camera (blank if it had none). "
        "Map Lat / Map Long are where the photo was PLACED on the trail.", "trail_matcher")
    ws.cell(row=1, column=13).comment = Comment(
        "Information only. How the photo was placed on the trail: GPS (its GPS location snapped to the "
        "trail), Time (no usable GPS, so placed by when it was taken versus the .gpx timestamps), "
        "Interpolated (placed between its neighbours by time) or Even spacing (no GPS or time to go on).",
        "trail_matcher")
    ws.cell(row=1, column=14).comment = Comment(
        "Information only. How far the photo's GPS location was from the trail. Large numbers mean the "
        "photo was taken well off the trail, or the GPS was inaccurate.", "trail_matcher")
    ws.cell(row=1, column=9).comment = Comment(
        "Where this photo sits on the trail map. Pre-filled; edit Map Lat / Map Long "
        "to nudge the photo's pin (it snaps to the nearest point on the trail).",
        "trail_matcher")

    prev_dist_m = 0.0  # cumulative trail distance of the previous row (0 = trail start)
    for m in result["matches"]:
        ts_display = ""
        if m["timestamp"]:
            try:
                dt = datetime.datetime.fromisoformat(m["timestamp"])
                ts_display = dt.strftime("%Y-%m-%d %H:%M:%S")
            except ValueError:
                ts_display = m["timestamp"]

        leg_dist_m = abs(m["distance_m"] - prev_dist_m)
        prev_dist_m = m["distance_m"]

        ws.append([
            m["photo"],
            None,                    # Photo #     (blank = automatic order)
            None,                    # Display Length
            None,                    # Trail Time  (blank = automatic)
            None,                    # Auto Trail Time (formula, filled in below)
            None,                    # Speed (formula, filled in below)
            fmt_dist(leg_dist_m),
            ts_display,
            m["lat"],
            m["lon"],
            m.get("photo_lat"),
            m.get("photo_lon"),
            {"gps": "GPS", "time": "Time (no usable GPS)", "interpolated": "Interpolated",
             "even_spacing": "Even spacing"}.get(m["source"], m["source"]),
            fmt_dist(m["gps_offset_m"]) if "gps_offset_m" in m else None,
        ])

    # Extra row: how much trail comes after the last matched photo. Its Trail
    # Time cell (blank = automatic) sets the final stretch to the trail's end.
    last_dist_m = max((m["distance_m"] for m in result["matches"]), default=0.0)
    distance_after_m = max(0.0, result["total_distance_m"] - last_dist_m)
    ws.append(["(end of trail)", None, None, None, None, None, fmt_dist(distance_after_m),
               None, None, None, None, None, None, None])
    end_row = ws.max_row
    for col in (1, 7):
        ws.cell(row=end_row, column=col).font = Font(italic=True, color="8FA687")

    widths = [24, 9, 14, 12, 20, 13, 14, 19, 11, 11, 11, 11, 20, 14]
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w

    # ---- Settings tabs: one tab per group of settings ----
    default_settings = [
        ("Video Shape", "mobile vertical (9:16)", "Pick 3x4, photo ratio (the shape of your photos), mobile vertical (9:16), mobile horizontal (16:9), "
                               "square, or custom. Except for custom, it fills in whichever of Video Width / Video Height you "
                               "leave BLANK (so type just one size). 'custom' uses the Video Width AND Video Height you type "
                               "(both). If you type both, the shape isn't used either way. The Live result column shows the "
                               "size you'll get."),
        ("Video Width", "", "Output video width in pixels (e.g. 1080 or 1920). Leave it blank to let "
                              "Video Shape work it out from the height."),
        ("Video Height", 1920, "Output video height in pixels (e.g. 1920 or 1080). Leave it blank to let "
                              "Video Shape work it out from the width (the usual way)."),
        ("Frame Rate", 30, "Frames per second of the final video (24, 30 or 60 are typical). "
                            "Higher = smoother but slower to render."),
        ("Unit", "feet", "'feet' (miles on screen) or 'metric' (meters / kilometers)"),
        ("Frame Padding", 0, "Percent margin around photos and the map (0-10 typical). "
                                "Smaller = content fills more of the frame."),


        ("Draft Mode", "off", "'on' = make a quick, small, low-frame-rate preview instead of the "
                              "real video (saved as trail_video_draft.mp4, so your real video "
                              "is never overwritten). Set back to 'off' for the final render. "
                              "Its size, length and frame rate are on the Advanced tab."),
        ("Draft Size", 40, "Percent of Video Width/Height used for a draft (smaller = faster). "
                            "Text gets hard to read below about 50."),
        ("Draft Frame Rate", 10, "Frames per second used for a draft (lower = faster)."),
        ("Draft Length", 0, "Stop the draft after this many seconds of video. 0 = render the "
                              "whole video."),
        ("Draft Map Tiles", "yes", "'yes' = also download real map pictures in a draft (slower, "
                                   "needs internet). 'no' = plain background."),

        ("Storyboard Columns", 5, "How many photos across the storyboard picture (run make_storyboard.py "
                                   "to create it: one panel per photo showing where it sits on the "
                                   "trail map next to the photo, in the order they will appear in the "
                                   "video)."),
        ("Background Style", "satellite", "'dark' (default street map), 'satellite' (aerial photos), "
                                      "'topo' (topographic/contour map), or 'none' (plain color, "
                                      "no map pictures, no internet needed)"),
        ("Map Detail", "", "How sharp the map pictures are. Blank = automatic: matched to your "
                           "Video Width so the map is as sharp as the video (limited by what the map "
                           "provider offers, and by a cap on how many tiles it will download). To force "
                           "a level instead, enter a map zoom level, about 10-19 (higher = sharper "
                           "but a bigger, slower download)."),
        ("Map Zoom", 1.0, "1.0 = the whole trail fits in view, with the padding below. "
                           "2.0 = twice as close (sees half as much), 0.5 = twice as far. "
                           "With Animate Zoom on, this is the starting (wide) view."),
        ("Map Padding Left/Right", 5.0, "Empty space kept on EACH side (left and right) of the "
                                         "trail, as a percent of the map's width, when Map Zoom "
                                         "is 1.0. Raise it for more room around the trail. This is a "
                                         "MINIMUM: if the video's shape already leaves more room "
                                         "on the left and right, it has no effect."),
        ("Map Padding Top/Bottom", 5.0, "Same, for the top and bottom of the trail, as a percent "
                                         "of the map's height. Also a minimum — in a tall video the "
                                         "trail is usually width-limited, so this rarely matters "
                                         "unless raised above the natural gap."),
        ("Animate Zoom", "off", "'on' = camera starts wide and zooms in toward each photo "
                                 "as the trail animates, instead of a fixed zoom the whole time"),
        ("Animate Zoom Amount", 2.0, "How many times closer than the normal view (Map Zoom) the "
                                      "camera gets at its tightest, when Animate Zoom is 'yes'. "
                                      "1 = no zoom, 2 = twice as close (sees half as much), "
                                      "3 = three times as close. The render prints the real "
                                      "distance this works out to."),
        ("Zoom In Time", 2.0, "Animate Zoom: seconds the opening zoom-in takes. If the first stretch "
                               "of trail is shorter than this, the marker waits at the start while "
                               "the camera finishes easing in, so the zoom never rushes. 0 = zoom "
                               "during the first stretch of trail only (can feel abrupt)."),

        ("Trail Line Width", 0.75, "Thickness of the trail line, as a percent of frame width "
                                    "(scales correctly with Video Width/Height). The "
                                    "not-yet-walked portion is automatically a bit thinner."),
        ("Trail Smoothing", "on", "'on' = smooth out GPS jitter for a cleaner curve "
                                   "(recommended). 'off' = show the raw, choppier GPS track "
                                   "exactly as recorded."),
        ("Trail Edge Softness", 0, "Adds a soft, see-through edge around the solid trail line. "
                                    "0 = off (crisp line). 1 = the soft edge on each side is as "
                                    "thick as the line itself, 2 = twice as thick. Try 1.5."),
        ("Trail Edge Fade", 2.5, "How the soft edge fades out (only used if Trail Edge Softness is "
                                  "above 0). 1 = fades evenly. Higher = the outer part becomes "
                                  "see-through much sooner, leaving only a faint glow hugging the "
                                  "line. Try 2-3."),
        ("Marker Size", 1.5, "Size of the moving position marker, as a percent of frame width"),
        ("Photo Spot Size", 1.5, "Size of the photo location pins on the map, as a percent "
                                  "of frame width (~0.6 default; try 1.5-2.5 for noticeably bigger dots)"),

        ("Trail Speed", "", "Only used when Trail Duration Target is blank: how fast the trail animation moves, in "
                             "METERS of trail per second of video (always meters, regardless of the Unit setting). Applies to every leg "
                             "whose 'Trail Time' on the Photos tab is blank."),
        ("Trail Duration Target", 24, "Total seconds the trail-drawing animation takes across the whole hike (e.g. 24), no matter "
                                       "how long the trail really is. This is the main pacing control. Leave it blank to "
                                       "pace by Trail Speed instead."),
        ("Min Leg Time", 0.5, "No leg between two photos animates faster than this many seconds, however close the photos are. "
                               "Leave it BLANK for no minimum."),
        ("Max Leg Time", 8.0, "No leg between two photos animates slower than this many seconds, however far apart they are. "
                               "Leave it BLANK for no maximum. With BOTH Min and Max blank, every leg moves at the same "
                               "speed (a photo's own Trail Time still overrides it)."),
        ("Crossfade Cutoff Time", 0.2, "The cutoff for going back to the map. If the trail animation to the next photo would take "
                                         "less than this many seconds (worked out from Trail Duration Target or Trail Speed), "
                                         "the video does NOT show the trail: it cross-fades straight from one photo to the "
                                         "next. Raise it to cross-fade more often; 0 = always show the trail. A photo's own "
                                         "'Trail Time' on the Photos tab overrides this."),
        ("Default Time Photo", 2.0, "Seconds to hold on a photo when its Display Length on the "
                                     "Photos tab is blank"),
        ("Photo Fade In", 0.3, "Seconds a photo takes to fade in when it's shown"),
        ("Photo Fade Out", 0.3, "Seconds a photo takes to fade out when it's replaced"),
        ("Photo Crossfade", 0.3, "Seconds the cross-dissolve lasts between two photos shown "
                                  "back to back with no trail animation between them"),
        ("Photo Fill Style", "crop", "'pad' = the photo always fits fully on screen, may show a "
                                     "thin margin on one side if its shape doesn't match the video "
                                     "frame. 'crop' = photo fills the frame completely edge-to-edge, "
                                     "may crop a little off its sides or top/bottom."),

        ("Intro Length", 2, "Seconds to show an establishing shot of the whole trail at "
                               "the very start of the video, before the first photo. "
                               "0 = no intro."),
        ("Intro Fade In", "yes", "'yes' = intro fades in from black. 'no' = it's visible "
                                  "immediately — useful if your first photo is right at the "
                                  "trailhead, so viewers still see the whole trail shape "
                                  "before the photos start."),
        ("Intro Style", "backdrop", "'map' = intro shows the wide trail establishing shot (default). "
                                "'backdrop' = intro is just a plain solid color behind the text, "
                                "no map."),
        ("Intro Backdrop Color", "#000000", "Background color when Intro Style is 'backdrop'"),

        ("Intro Text Position", "center", "Where the intro's name/distance/date block sits — "
                                           "same options as Title Position"),
        ("Intro Show Trail Name", "yes", "'yes' or 'no' — show the trail name during the intro. The name is "
                                          "the Trail Title at the top of the Settings tab (blank = the .gpx "
                                          "file's own name)."),
        ("Intro Name Bold", "yes", "'yes' = the trail name on the intro screen is bold (the heading look), "
                                    "'no' = regular weight."),
        ("Intro Show Distance", "yes", "'yes' or 'no' — show the total trail distance during the intro"),
        ("Intro Show Date", "no", "'yes' or 'no' — show a date line during the intro. The date is worked out from "
                                   "the earliest photo's timestamp unless you type one in Intro Date."),
        ("Intro Date", "", "Type the date text to show on the intro (for example Aug 16, 2026, or Summer 2026). "
                           "Leave it blank to use the date of the earliest photo. Only shown if Intro Show Date is 'yes'."),
        ("Intro Details Bold", "yes", "'yes' = the distance and date lines on the intro screen are bold, "
                                      "'no' = regular weight."),
        ("Exit Length", 1.5, "Seconds to show the fully-completed trail at the very end of "
                              "the video, after the last photo. 0 = no exit."),
        ("Exit Fade Out", "yes", "'yes' = the ending fades to black. 'no' = it stays visible "
                                  "right up to the last frame — useful if your last photo "
                                  "isn't at the very end of the trail, so viewers still see "
                                  "the completed route."),


        ("Show Elevation", "no", "'yes' or 'no' — show the elevation profile"),
        ("Elevation Style", "strip", "'strip' = elevation shown in its own panel below the map "
                                     "(default). 'overlay' = elevation drawn on top of the "
                                     "bottom of the map itself, giving the map more room."),
        ("Elevation Look", "photo pins", "How the elevation profile is drawn. 'photo pins' = the profile with a pin for each "
                                          "photo (filled once passed) and dotted drop lines, plus 'photo 7 of 11'. "
                                          "'soft area' = a soft gradient under the walked part, with a drop line and a "
                                          "tag showing the current elevation."),
        ("Elevation Min Range", 50, "The smallest height range the profile shows (feet, or meters if Unit is metric). "
                                    "On a nearly flat trail this stops GPS noise from looking like hills."),
        ("Elevation Opacity", 0.5, "0 = fully transparent (see-through), 1 = fully opaque "
                                    "(solid). Only affects 'overlay' style."),


        ("Font Name", "serif", "'serif', 'sans-serif', or 'monospace' — font family for all on-screen text"),
        ("Font Size", 5.0, "The one base text size, as a percent of frame width (scales correctly "
                            "with Video Width/Height). Every piece of text — title, intro, photo "
                            "time, distance tracker — is this size times its own Size Multiplier "
                            "(on the Advanced tab), so changing this one number resizes all of it. "
                            "You can also type an exact pixel size, like 24px — the Effective size "
                            "column shows what you get."),
        ("Font Color", "#E9E2D0", "Color of on-screen text (title, timestamps, labels)"),
        ("Text Margin", 2.5, "How far text sits from the edges of the frame, as a percent of the frame's "
                              "width (left/right edges) and height (top/bottom edges). Raise it, e.g. to "
                              "8 or more, to keep text clear of app buttons and captions that sit over "
                              "the edges of a phone video."),
        ("Text Margin Left/Right", "", "Optional. Like Text Margin, but only for the LEFT and RIGHT edges "
                                       "(percent of the frame's width). Leave blank to use Text Margin."),
        ("Text Margin Top/Bottom", "", "Optional. Like Text Margin, but only for the TOP and BOTTOM edges "
                                       "(percent of the frame's height). Leave blank to use Text Margin. "
                                       "For a Facebook/Instagram Reel, about 14-16 here keeps text clear of the "
                                       "app's buttons while Left/Right can stay small (e.g. 6)."),

        ("Show Title", "no", "'yes' or 'no' — show the trail name at the top of the map. The name is "
                               "the Trail Title at the top of the Settings tab."),
        ("Title Bold", "yes", "'yes' = the on-screen title is drawn in bold, 'no' = regular weight."),
        ("Trail Title", "", "The trail name shown in the on-screen title and in the intro. "
                             "Blank = use the name stored in the .gpx file."),
        ("Title Position", "top-left", "Where the trail name sits: combine top/middle/bottom "
                                        "with left/center/right (e.g. 'top-left', 'bottom-center'), "
                                        "or just 'center' for dead center."),
        ("Title Background", "no", "'yes' = translucent pill behind the title text. 'no' = "
                                    "just the text, transparent, overlaying the map directly."),


        ("Show Time", "no", "'yes' or 'no' — show the photo's time in the upper-right corner"),
        ("Time Bold", "no", "'yes' = the photo time text is drawn in bold, 'no' = regular weight."),
        ("Time Position", "top-right", "Where the photo's time sits — same options as Title Position"),
        ("Time Background", "no", "'yes' = translucent pill behind the time text. 'no' = "
                                   "just the text, transparent, overlaying the photo directly."),


        ("Show Distance Tracker", "map", "A live counter of how far along the trail you are. 'no' = off, "
                                         "'map' = only on the map screens (hidden while photos are "
                                         "showing), 'photos' = only on the photo screens, 'both' = on "
                                         "every screen."),
        ("Distance Tracker Display", "text", "What the tracker looks like: 'text' = text only, "
                                              "'bar' = a progress bar only (fills as the trail is "
                                              "walked: 0.76 of 1.91 mi = 40% filled), 'bar + text' = "
                                              "the bar with text above it."),
        ("Distance Tracker Text", "distance", "What the text says (used by 'text' and 'bar + text'): "
                                               "'distance' = distance so far (0.76 mi), 'of total' = "
                                               "0.76 / 1.91 mi, 'remaining' = 1.15 mi left. Miles if "
                                               "Unit is feet, kilometers if metric."),
        ("Distance Tracker Decimals", 1, "How many digits after the decimal point: 0 = 1 mi, 1 = 0.8 mi, "
                                          "2 = 0.76 mi. Maximum 3."),
        ("Distance Tracker Bold", "no", "'yes' = the distance counter text is bold, 'no' = regular weight."),
        ("Distance Tracker Position", "top-right", "Where the counter sits — same options as Title "
                                                    "Position. If it shares a spot with the title or a "
                                                    "photo's time, it's stacked underneath."),
        ("Distance Tracker Background", "no", "'yes' = translucent pill behind the counter. 'no' = "
                                               "just the text."),
        ("Distance Bar Style", "pill", "'pill' = a rounded bar with a soft gradient fill. 'ticks' = the same bar with distance "
                                        "tick marks and numbers underneath (every 0.5, 1, 2 ... miles or km, whatever "
                                        "suits the trail)."),
        ("Distance Bar Width", 25, "Length of the progress bar, as a percent of frame width "
                                    "(only used by the 'bar' styles)."),
        ("Distance Bar Thickness", 1.0, "Thickness of the progress bar, as a percent of frame "
                                         "width (only used by the 'bar' styles)."),

        ("Distance Bar Percent", "yes", "'yes' = show the percent complete at the right end of the text line above the "
                                         "bar (only with 'bar + text')."),
        ("Distance Tracker Size Multiplier", 1, "Text size as a multiple of Font Size: 1.0 = the same size, "
                                                    "1.5 = half again as big, 0.6 = 60%. You can also type an exact pixel size, like 24px."),
        ("Distance Tracker Font Name", "", "'serif', 'sans-serif', or 'monospace'. Blank = use the main Font Name."),

        ("Background Color", "#14201A", "Overall background color"),

        ("Trail Color", "#39FF14", "Color of the not-yet-walked part of the trail line"),
        ("Completed Color", "#C68B4A", "Color of the walked/completed part of the trail line"),
        ("Marker Color", "#C68B4A", "Color of the moving position marker"),
        ("Photo Spot Color", "#E9E2D0", "Color of the small pins marking photo locations"),


        ("Intro Size Multiplier", 1.0, "Intro text size as a multiple of Font Size: 1.0 = the same size, "
                                         "1.5 = half again as big, 0.6 = 60%. You can also type an exact pixel size, like 24px."),
        ("Title Size Multiplier", 1.0, "Title text size as a multiple of Font Size: 1.0 = the same size, "
                                         "1.5 = half again as big, 0.6 = 60%. You can also type an exact pixel size, like 24px."),
        ("Time Size Multiplier", 1.0, "Photo-time text size as a multiple of Font Size: 1.0 = the same "
                                        "size, 0.6 = 60% (default), 1.5 = half again as big. You can also type an exact pixel size, like 24px."),
        ("Intro Font Name", "", "'serif', 'sans-serif', or 'monospace'. Blank = use the main Font Name."),
        ("Title Font Name", "", "'serif', 'sans-serif', or 'monospace'. Blank = use the main Font Name."),
        ("Time Font Name", "", "'serif', 'sans-serif', or 'monospace'. Blank = use the main Font Name."),
        ("Intro Top Padding", 0, "Percent of frame height — extra breathing room added "
                                    "above the intro text block when Intro Text Position is "
                                    "set to a 'top' option (e.g. 'top-left', 'top-center')."),
        ("Font Outline", "on", "'on' or 'off' — a thin outline around text, helps it stay "
                                "readable over busy map/photo backgrounds"),
        ("Font Outline Color", "#14201A", "Color of the text outline (only used if Font Outline is 'yes')"),
        ("Font Outline Size", 0.25, "Thickness of the text outline, as a percent of frame "
                                     "width (only used if Font Outline is 'yes')"),
        ("Marker Outline Color", "#14201A", "Color of the thin outline around the position marker"),
        ("Marker Outline Percent", 12, "Thickness of the outline around the position marker, as a percent of the marker's "
                                         "own size. 10-15 is the usual look; 0 = no outline."),
        ("Photo Spot Outline Color", "#14201A", "Color of the thin outline around the photo location pins"),
        ("Photo Spot Outline Percent", 12, "Thickness of the outline around the photo location pins, as a percent of the pin's "
                                             "own size. 10-15 is the usual look; 0 = no outline."),
        ("Show Compass", "off", "'on' = draw a north indicator in a corner of the map screens. It turns with the map so N "
                                 "always points to true north."),
        ("Compass Style", "rose", "'rose' = a four-point compass rose with N, E, S, W. 'minimal' = an arrow with an N."),
        ("Compass Position", "bottom-left", "Which corner (or edge) the compass sits in. Pick a spot that isn't used by the title, "
                                              "the photo time or the distance counter."),
        ("Compass Size", 7, "Compass width as a percent of the frame width."),
        ("Map Heading", "north", "Which way the map faces. 'north' = the normal north-up map. 'auto' = turn the map to "
                                  "the angle where the trail fills your video frame biggest (uses your video size and "
                                  "the Map Padding settings). Turn on the compass to show which way is north. "
                                  "(Advanced: you can also type degrees here, e.g. 90 = east up.)"),
    ]

    defs = {r[0]: (r[1], r[2]) for r in default_settings if r[0] != "SECTION"}
    placed = [n for _, _, lay in TAB_LAYOUTS for _, subs in lay for _, names in subs for n in names]
    assert sorted(placed) == sorted(defs), (set(placed) ^ set(defs))

    major_fill = PatternFill(start_color="1B2A21", end_color="1B2A21", fill_type="solid")
    major_font = Font(color="E9E2D0", bold=True, size=12)
    sub_fill = PatternFill(start_color="C9D3C5", end_color="C9D3C5", fill_type="solid")
    sub_font = Font(color="1B2A21", bold=True)
    thin = Side(style="thin", color="BFBFBF")

    row_of = {}   # setting name -> (sheet title, row)

    def build_settings_sheet(title, tab_color, layout):
        sheet = wb.create_sheet(title)
        sheet.sheet_properties.tabColor = tab_color
        sheet.append(["Setting", "Value", "What it does", "Live result (info)"])
        for col in range(1, 5):
            cell = sheet.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left")
        for major, subs in layout:
            sheet.append([major, None, None, None])
            r = sheet.max_row
            for col in range(1, 5):
                sheet.cell(row=r, column=col).fill = major_fill
                sheet.cell(row=r, column=col).font = major_font
            sheet.row_dimensions[r].height = 22
            for sub, names in subs:
                sheet.append(["   " + sub, None, None, None])
                r = sheet.max_row
                for col in range(1, 5):
                    sheet.cell(row=r, column=col).fill = sub_fill
                    sheet.cell(row=r, column=col).font = sub_font
                for name in names:
                    default_val, note = defs[name]
                    value = existing_settings.get(name, default_val)
                    if name in ONOFF and isinstance(value, str) and value.strip().lower() in ("yes", "no"):
                        value = "on" if value.strip().lower() == "yes" else "off"
                    sheet.append([name, value, note])
                    r = sheet.max_row
                    row_of[name] = (title, r)
                    kind = KIND_OF.get(name, "number")
                    vcell = sheet.cell(row=r, column=2)
                    vcell.fill = PatternFill(start_color=KIND_FILL[kind], end_color=KIND_FILL[kind], fill_type="solid")
                    vcell.alignment = Alignment(horizontal="center", vertical="center")
                    vcell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                    sheet.cell(row=r, column=1).alignment = Alignment(indent=2, vertical="center")
                    sheet.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="center")
                    if name in ONOFF:
                        options = "on,off"
                    else:
                        options = {"toggle": "yes,no", "position": POSITIONS}.get(kind) or CHOICES.get(name)
                    if options:
                        dv = DataValidation(type="list", formula1=f'"{options}"', allow_blank=True,
                                            showErrorMessage=True,
                                            errorStyle="warning" if name == "Map Heading" else "stop",
                                            errorTitle="Pick from the list",
                                            error=("Choose north or auto (or a number of degrees). Keep it anyway?"
                                                   if name == "Map Heading"
                                                   else "Choose one of: " + options.replace(",", ", ")))
                        sheet.add_data_validation(dv)
                        dv.add(vcell)
        # color key (to the right of the table)
        sheet.cell(row=1, column=6, value="Value colors").font = Font(bold=True)
        for i, (kind, label) in enumerate(KIND_LEGEND, start=2):
            c = sheet.cell(row=i, column=6, value=label)
            c.fill = PatternFill(start_color=KIND_FILL[kind], end_color=KIND_FILL[kind], fill_type="solid")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        sheet.column_dimensions["A"].width = 34
        sheet.column_dimensions["B"].width = 22
        sheet.column_dimensions["C"].width = 70
        sheet.column_dimensions["D"].width = 28
        sheet.column_dimensions["E"].width = 3
        sheet.column_dimensions["F"].width = 28
        sheet.freeze_panes = "A2"      # keep the column headings visible while scrolling
        sheet.page_setup.orientation = "landscape"       # printing / PDF: one page wide
        sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        return sheet

    sheets_by_title = {}
    for title, tab_color, layout in TAB_LAYOUTS:
        sheets_by_title[title] = build_settings_sheet(title, tab_color, layout)
    ws2 = sheets_by_title["Settings"]

    def ref(name):
        title, rr_ = row_of[name]
        return f"'{title}'!$B${rr_}"

    # Informational only — always freshly computed, never carried forward
    # from a previous run, so these stay accurate as photos/trail change.
    ws2.append(["REFERENCE (read-only, for information)", None, None, None])
    r = ws2.max_row
    for col in range(1, 5):
        ws2.cell(row=r, column=col).fill = major_fill
        ws2.cell(row=r, column=col).font = major_font
    ws2.row_dimensions[r].height = 22
    ref_start_row = r + 1
    ws2.append(["Trail Length (ft)", round(result["total_distance_m"] * 3.28084, 1),
                "Total length of the trail in feet (always feet) — used by the live formulas on the Photos tab"])
    trail_len_ref = f"'Settings'!$B${ws2.max_row}"
    photo_ratio = result.get("photo_ratio") or [3, 4]
    ws2.append(["Photo Ratio Width", photo_ratio[0],
                "The photos' shape, width part (e.g. 3 in 3 : 4). Used by the 'photo ratio' Video Shape. It is the "
                "shape most photos share (the Widest Photo and Tallest Photo rows below show their sizes)"])
    prw_cell = f"'Settings'!$B${ws2.max_row}"
    ws2.append(["Photo Ratio Height", photo_ratio[1], "The photos' shape, height part (e.g. 4 in 3 : 4)"])
    prh_cell = f"'Settings'!$B${ws2.max_row}"
    ws2.append(["Video Width Used (px)", None, "The width your video will actually be (Video Width, or worked out from Video Height and Video Shape)"])
    wu_row = ws2.max_row
    ws2.append(["Video Height Used (px)", None, "The height your video will actually be"])
    hu_row = ws2.max_row

    widest_photo = max(photo_dims, key=lambda p: p[1], default=None) if photo_dims else None
    tallest_photo = max(photo_dims, key=lambda p: p[2], default=None) if photo_dims else None
    if widest_photo:
        ws2.append(["Widest Photo", f"{widest_photo[1]} x {widest_photo[2]} px",
                    f"From {widest_photo[0]} — width x height in pixels"])
    if tallest_photo:
        ws2.append(["Tallest Photo", f"{tallest_photo[1]} x {tallest_photo[2]} px",
                    f"From {tallest_photo[0]} — width x height in pixels"])

    # Expressed the same way as photo dimensions (W x H) so it's directly
    # comparable when picking Video Width/Height to match the trail's shape.
    map_scale = 200 / max(map_width_m, map_height_m, 1e-6)  # normalize to a friendly number range
    map_w_norm = round(map_width_m * map_scale)
    map_h_norm = round(map_height_m * map_scale)
    ws2.append(["Trail Map Ratio", f"{map_w_norm} x {map_h_norm}",
                f"Proportional width x height of the trail's bounding area "
                f"(actual size: {fmt_dist(map_width_m)} x {fmt_dist(map_height_m)} {dist_unit_label}) "
                f"— match this shape in Video Width/Height to minimize empty map space"])
    for rr in range(ref_start_row, ws2.max_row + 1):
        ws2.cell(row=rr, column=3).alignment = Alignment(wrap_text=True, vertical="center")


    # Video size actually used: mirrors the logic in build_video.py (typed value wins; a blank is
    # filled from the other one using Video Shape; both blank = the shape's default size).
    W, H, S = ref("Video Width"), ref("Video Height"), ref("Video Shape")
    vert = f'ISNUMBER(SEARCH("vertical",{S}))'
    hor = f'ISNUMBER(SEARCH("horizontal",{S}))'
    sq = f'ISNUMBER(SEARCH("square",{S}))'
    port = f'ISNUMBER(SEARCH("3x4",{S}))'
    phot = f'ISNUMBER(SEARCH("photo",{S}))'
    rw = f'IF({phot},{prw_cell},IF({vert},9,IF({port},3,IF({sq},1,16))))'
    rh = f'IF({phot},{prh_cell},IF({vert},16,IF({port},4,IF({sq},1,9))))'
    dw = (f'IF({phot},IF({prw_cell}<={prh_cell},1280*{prw_cell}/{prh_cell},1280),'
          f'IF({vert},1080,IF({port},960,IF({sq},1080,IF({hor},1920,1280)))))')
    dh = (f'IF({phot},IF({prw_cell}<={prh_cell},1280,1280*{prh_cell}/{prw_cell}),'
          f'IF({vert},1920,IF({port},1280,IF({sq},1080,IF({hor},1080,720)))))')
    ws2.cell(row=wu_row, column=2).value = (
        f'=ROUND(IF(ISNUMBER({W}),{W},IF(ISNUMBER({H}),{H}*{rw}/{rh},{dw}))/2,0)*2')
    ws2.cell(row=hu_row, column=2).value = (
        f'=ROUND(IF(ISNUMBER({H}),{H},IF(ISNUMBER({W}),{W}*{rh}/{rw},{dh}))/2,0)*2')
    for rr in (wu_row, hu_row):
        ws2.cell(row=rr, column=3).alignment = Alignment(wrap_text=True, vertical="center")
        ws2.cell(row=rr, column=2).alignment = Alignment(horizontal="right")
    wu_cell, hu_cell = f"'Settings'!$B${wu_row}", f"'Settings'!$B${hu_row}"
    vs_title, vs_row = row_of["Video Shape"]
    cell = sheets_by_title[vs_title].cell(row=vs_row, column=4)
    cell.value = (f'=IF(ISNUMBER(SEARCH("custom",{S})),IF(AND(ISNUMBER({W}),ISNUMBER({H})),"custom size",'
                  f'"custom needs both Width and Height"),IF(AND(ISNUMBER({W}),ISNUMBER({H})),'
                  f'"both typed, shape not used",IF({S}="","no shape chosen","fills the blank")))&": "&{wu_cell}&" x "&{hu_cell}')
    cell.font = Font(italic=True, color="5E7A58")

    # Live "Live result" for text sizes: Excel works out the real text height in pixels from
    # the Font Size, each Size Multiplier and the video width, so people can see what they'll
    # get (or type a pixel size like 24px and see it confirmed).
    fcell = ref("Font Size")
    base_px = f'IF(ISNUMBER({fcell}),{fcell}/100*{wu_cell},VALUE(SUBSTITUTE(LOWER({fcell}),"px","")))'
    title_fs, row_fs = row_of["Font Size"]
    cell = sheets_by_title[title_fs].cell(row=row_fs, column=4)
    cell.value = f'=IFERROR(ROUND({base_px},0)&" px tall, at "&{wu_cell}&" px wide","check the value")'
    cell.font = Font(italic=True, color="5E7A58")
    for nm in ("Title Size Multiplier", "Intro Size Multiplier", "Time Size Multiplier",
               "Distance Tracker Size Multiplier"):
        title, r = row_of[nm]
        c = f"B{r}"
        cell = sheets_by_title[title].cell(row=r, column=4)
        cell.value = (f'=IF({c}="","(blank = default)",IFERROR(ROUND(IF(ISNUMBER({c}),{c}*{base_px},'
                      f'VALUE(SUBSTITUTE(LOWER({c}),"px",""))),0)&" px tall","check the value"))')
        cell.font = Font(italic=True, color="5E7A58")

    # Photos tab: "Auto Trail Time" and "Speed" columns (formulas follow build_video.py)
    write_auto_trail_times(wb, result)
    first_row, last_row = 2, ws.max_row
    gray = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    for rr in range(first_row, last_row + 1):
        ws.cell(row=rr, column=5).number_format = "0.00"
        ws.cell(row=rr, column=6).number_format = "0.0"
        for col in (5, 6):
            ws.cell(row=rr, column=col).fill = gray
            ws.cell(row=rr, column=col).font = Font(italic=True, color="5E7A58")
            ws.cell(row=rr, column=col).alignment = Alignment(horizontal="center")

    # Photos tab: tint the cells people type into, using the same type colors
    for rr in range(2, ws.max_row + 1):
        for col, kind in ((2, "number"), (3, "seconds"), (4, "seconds")):
            ws.cell(row=rr, column=col).fill = PatternFill(
                start_color=KIND_FILL[kind], end_color=KIND_FILL[kind], fill_type="solid")
    for rr in range(2, ws.max_row + 1):
        for col in (11, 12, 13, 14):          # Photo Lat / Long, Match, Off Trail: information only
            ws.cell(row=rr, column=col).fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
            ws.cell(row=rr, column=col).font = Font(italic=True, color="5E7A58")
    ws.freeze_panes = "B2"       # keep the headings and the photo names visible

    # ---- Help tab ----
    ws3 = wb.create_sheet("Help")
    help_lines = [
        ("HOW TO USE THIS SPREADSHEET", True),
        ("1. Run trail_matcher.py (it builds this file). Run it again whenever you add, remove or rename photos or the .gpx.", False),
        ("2. Edit the Photos tab and the settings tabs, save, close Excel, then run build_video.py to make the video.", False),
        ("3. Changing Settings never needs trail_matcher.py to be re-run — just run build_video.py again.", False),
        ("", False),
        ("THE TABS", True),
        ("Photos — one row per photo. Everything except the name is optional; blank means automatic.", False),
        ("Settings — the main options: Trail Title, video size and shape, Draft Mode, trail animation speed and limits, how long photos show, font.", False),
        ("Look & Colors — all colors (first), the trail line and markers, the map background, and the on-screen title.", False),
        ("Fitting — padding and margins: how the map and text sit inside the frame.", False),
        ("Fades & Time Stamp — fades for photos, intro and ending, and the photo time text.", False),
        ("Add-Ons — optional extras: animated zoom, elevation profile, distance counter, compass.", False),
        ("Intro & Exit — the opening and closing screens.", False),
        ("Storyboard — settings for make_storyboard.py.", False),
        ("Advanced — rarely needed fine-tuning: draft render details, text size multipliers, a font for each piece of text, outlines, map sharpness, map heading (turn the map).", False),
        ("", False),
        ("CELL COLORS (on every settings tab)", True),
        ("Green = yes/no or on/off.   Blue = a position on the screen.   Yellow = a color (hex code like #C68B4A).   Purple = time in seconds.", False),
        ("Orange = a size or amount (a number).   Teal = pick from a list.   White = free text.", False),
        ("Cells with a small arrow offer a drop-down list of the choices.", False),
        ("The Live result column shows what Excel works out from your entries (for example the video size or the text height in pixels).", False),
        ("", False),
        ("VIDEO SIZE", True),
        ("Pick a Video Shape (3x4, photo ratio, mobile vertical 9:16, mobile horizontal 16:9 or square) and type just ONE of Video Width / Video Height — the shape fills in the blank one. If you type both, the shape isn’t used.", False),
        ("", False),
        ("PHOTOS TAB", True),
        ("Photos are listed in the order they were taken.", False),
        ("Photo #  —  type a number to force a photo into that position in the video (1 = first). Other photos fill the gaps in order.", False),
        ("Display Length  —  seconds to hold on that photo.", False),
        ("Trail Time  —  seconds the trail animation takes to reach that photo. Blank = automatic.", False),
        ("      To FORCE a cross-fade (no trail) from the previous photo, even if it's far away: type 0.", False),
        ("      To FORCE the trail to animate, even if the photos are close together: type the number of seconds (e.g. 2).", False),
        ("      Blank rows follow the Settings tab: legs that would animate for less than Crossfade Cutoff Time cross-fade instead.", False),
        ("Auto Trail Time (s) and Speed (ft/s)  —  grey, information only. They show what the Settings produce for each leg right now (Trail Duration Target, Min/Max Leg Time, Crossfade Cutoff Time) and the resulting speed. They update as you change Settings. They assume the photos are in the order listed here.", False),
        ("Map Lat / Map Long  —  where the photo's pin sits on the trail; edit to nudge it.", False),
        ("Photo Lat / Photo Long, Match and Off Trail (grey, information only)  —  the photo's own GPS location, how it was placed (GPS, Time, Interpolated or Even spacing), and how far its GPS was from the trail.", False),
        ("The (end of trail) row's Trail Time sets the final stretch after the last photo.", False),
        ("", False),
        ("TEXT SIZES", True),
        ("Font Size (Settings tab, under TEXT STYLE) is the one base size. Title, Intro, Time and Distance Tracker each have a Size Multiplier on the Advanced tab: 1.0 = the base size, 1.5 = half again as big, 0.6 = 60%.", False),
        ("The Effective size column next to those rows shows the real text height in pixels at your Video Width. You can also type an exact pixel size, like 24px, in any of them.", False),
        ("", False),
        ("QUICK TESTING", True),
        ("Set Draft Mode to on (Settings tab, under VIDEO) for a fast, small preview (trail_video_draft.mp4). Set it back to off for the final video. Its size, length and frame rate are on the Advanced tab.", False),
        ("Run make_storyboard.py for a one-page picture of every photo's position and order.", False),
    ]
    for text, bold in help_lines:
        ws3.append([text])
        if bold:
            ws3.cell(row=ws3.max_row, column=1).font = Font(bold=True, color="C68B4A")
    ws3.column_dimensions["A"].width = 130

    wb.save(excel_path)
    print(f"Saved editable spreadsheet to {excel_path}")


def main():
    gpx_path = find_gpx_file()
    photo_paths = find_photos()

    result = match_photos(gpx_path, photo_paths)
    result["photo_ratio"] = compute_photo_ratio(result["matches"])   # shape of the photos, e.g. [3, 4]

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2)

    write_excel(result, EXCEL_FILE)

    n_gps = sum(1 for m in result["matches"] if m["source"] == "gps")
    n_interp = sum(1 for m in result["matches"] if m["source"] == "interpolated")
    n_time = sum(1 for m in result["matches"] if m["source"] == "time")
    n_even = sum(1 for m in result["matches"] if m["source"] == "even_spacing")
    n_mtime = sum(1 for m in result["matches"] if m["timestamp_source"] == "file_mtime")

    print(f"Trail: {result['gpx_file']}")
    print(f"Total distance: {result['total_distance_m']} m ({result['total_distance_m']/1609.34:.2f} mi)")
    print(f"Trackpoints: {result['total_trackpoints']}")
    print(f"Photos matched: {result['num_photos']} "
          f"({n_gps} by GPS, {n_time} by recording time, {n_interp} interpolated, "
          f"{n_even} evenly spaced)")
    if n_mtime:
        print(f"NOTE: {n_mtime} photo(s) had no EXIF timestamp — used the file's "
              f"modified date instead, which may not reflect when the photo was taken.")
    print()

    for m in result["matches"]:
        tag = {"gps": "[GPS]", "time": "[time]", "interpolated": "[interp]",
               "even_spacing": "[even]"}[m["source"]]
        extra = f"  (off trail by {m['gps_offset_m']}m)" if "gps_offset_m" in m else ""
        ts = m["timestamp"].replace("T", " ") if m["timestamp"] else "no timestamp"
        print(f"  {tag:9s} {m['photo']:22s} {m['distance_m']:>7.1f} m "
              f"({m['fraction_along_trail']*100:5.1f}%)  {ts}{extra}")

    print(f"\nSaved matches to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
