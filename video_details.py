#!/usr/bin/env python3
"""
video_details.py

Create an Excel report of the video timeline that build_video.py will render.
The script imports build_video.py and reuses its settings, photo-ordering,
and timeline functions. It does not render video frames or modify project files
other than writing video_details.xlsx.
"""

from __future__ import annotations

import importlib.util
import json
import math
import sys
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    raise SystemExit(
        "ERROR: openpyxl is required. Install the project's requirements "
        "in the same Python environment used for build_video.py."
    ) from exc


PROJECT_DIR = Path(__file__).resolve().parent
# Prefer the exact builder version supplied for this report. Fall back to the
# conventional filename only when the versioned file is not present.
VERSIONED_BUILDER_PATH = PROJECT_DIR / "build_video (35).py"
STANDARD_BUILDER_PATH = PROJECT_DIR / "build_video.py"
BUILDER_PATH = (
    VERSIONED_BUILDER_PATH
    if VERSIONED_BUILDER_PATH.is_file()
    else STANDARD_BUILDER_PATH
)
MATCHES_PATH = PROJECT_DIR / "trail_matches.json"
EXCEL_PATH = PROJECT_DIR / "trail_photos.xlsx"
OUTPUT_PATH = PROJECT_DIR / "video_details.xlsx"


def load_builder():
    """Import the real video builder without calling its main() render workflow."""
    if not BUILDER_PATH.is_file():
        raise FileNotFoundError(
            "Could not find build_video (35).py or build_video.py beside video_details.py."
        )

    spec = importlib.util.spec_from_file_location("_gpx_video_builder", BUILDER_PATH)
    if spec is None or spec.loader is None:
        raise RuntimeError("Could not load build_video.py.")

    builder = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = builder
    try:
        spec.loader.exec_module(builder)
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            f"Could not import build_video.py because a dependency is missing: "
            f"{exc.name}. Run this script with the same Python interpreter "
            f"you use for the video project."
        ) from exc
    return builder


def resolve_photo_path(raw_path: str) -> Path:
    path = Path(raw_path)
    return path if path.is_absolute() else PROJECT_DIR / path


def make_photo_records(builder, matches, overrides, lats, lons):
    """
    Recreate the metadata-only portion of build_video.build_photo_list().
    Images are not opened; only their existence is checked.
    """
    photos = []
    missing = []

    for match in matches.get("matches", []):
        photo_name = match.get("photo", "")
        raw_path = match.get("photo_path", "")
        if not raw_path:
            missing.append(f"{photo_name or '(unnamed photo)'}: no photo_path in JSON")
            continue

        resolved_path = resolve_photo_path(raw_path)
        if not resolved_path.is_file():
            missing.append(f"{photo_name}: {raw_path}")
            continue

        override = overrides.get(photo_name, {})
        fraction = match["fraction_along_trail"]

        # Match build_video.build_photo_list(): edited map coordinates are
        # translated back to a position on the smoothed GPX track.
        if override.get("adj_lat") is not None and override.get("adj_lon") is not None:
            fraction = builder.nearest_fraction(
                float(override["adj_lat"]),
                float(override["adj_lon"]),
                lats,
                lons,
                hint_frac=fraction,
            )

        photos.append({
            "index": len(photos),
            "frac": fraction,
            "name": photo_name,
            "photo_num": override.get("photo_num"),
            "pause_sec": override.get("display_length"),
            "time_before": override.get("time_before"),
            "time_after": override.get("time_after"),
        })

    return photos, missing


def event_rows(builder, timeline, ordered_photos, total_distance_m):
    """Translate the builder's actual timeline events into readable rows."""
    by_index = {photo["index"]: photo for photo in ordered_photos}
    rows = []

    intro_frames = max(0, int(builder.INTRO_LEN_SEC * builder.FPS))
    exit_frames = max(0, int(builder.EXIT_LEN_SEC * builder.FPS))

    if intro_frames:
        fade_note = (
            f"Intro fade-in is included in these frames "
            f"({builder.FADE_IN_SEC:g} sec setting)."
            if builder.INTRO_FADE_IN else
            "No intro fade-in."
        )
        rows.append({
            "type": "Intro",
            "photo_number": "",
            "photo": "",
            "description": f"{builder.INTRO_STYLE.title()} intro screen",
            "frames": intro_frames,
            "notes": fade_note,
        })

    zoom_frames = (
        int(round(builder.ZOOM_IN_SEC * builder.FPS))
        if builder.ANIMATE_ZOOM and builder.ZOOM_IN_SEC > 0 else 0
    )
    first_move = next((event for event in timeline if event["kind"] == "move"), None)
    zoom_stall_frames = (
        max(0, zoom_frames - first_move["n"])
        if zoom_frames and first_move else 0
    )
    first_move_pending = True

    for event in timeline:
        kind = event["kind"]

        if kind == "move":
            if first_move_pending and zoom_stall_frames:
                rows.append({
                    "type": "Opening zoom hold",
                    "photo_number": "",
                    "photo": "",
                    "description": "Marker waits at the start while the camera zooms in",
                    "frames": zoom_stall_frames,
                    "notes": "Extra frames added by build_video.py before the first trail movement.",
                })

            distance_m = abs(event["end"] - event["start"]) * total_distance_m
            rows.append({
                "type": "Trail movement",
                "photo_number": "",
                "photo": "",
                "description": (
                    f"Trail progress {event['start']:.4f} to {event['end']:.4f}"
                ),
                "frames": event["n"],
                "notes": f"Approx. {distance_m:,.1f} m of route animation.",
            })
            first_move_pending = False

        elif kind == "pause":
            photo = by_index.get(event["photo_i"], {})
            position = ordered_photos.index(photo) + 1 if photo else ""
            fade_parts = []
            if event.get("fade_in"):
                fade_parts.append("fade-in included")
            if event.get("fade_out") and event is not timeline[-1]:
                fade_parts.append("fade-out included")
            elif not event.get("fade_out"):
                fade_parts.append("fade-out disabled before crossfade")
            else:
                fade_parts.append("no fade-out on final photo pause")

            rows.append({
                "type": "Photo display",
                "photo_number": position,
                "photo": photo.get("name", ""),
                "description": f"Display photo {position}" if position else "Display photo",
                "frames": event["n"],
                "notes": (
                    "; ".join(fade_parts)
                    + ". Fade frames are part of this display duration, not extra time."
                ),
            })

        elif kind == "crossfade":
            source = by_index.get(event["from"], {})
            destination = by_index.get(event["to"], {})
            source_pos = ordered_photos.index(source) + 1 if source else ""
            destination_pos = ordered_photos.index(destination) + 1 if destination else ""
            rows.append({
                "type": "Crossfade",
                "photo_number": f"{source_pos} → {destination_pos}",
                "photo": f"{source.get('name', '')} → {destination.get('name', '')}",
                "description": "Source photo fades out while destination photo fades in",
                "frames": event["n"],
                "notes": (
                    "A dedicated overlapping dissolve. Its frames are additional "
                    "timeline time; the preceding photo pause does not also fade out."
                ),
            })

    if exit_frames:
        fade_note = (
            f"Exit fade-out is included in these frames "
            f"({builder.FADE_OUT_SEC:g} sec setting)."
            if builder.EXIT_FADE_OUT else
            "No exit fade-out."
        )
        rows.append({
            "type": "Exit",
            "photo_number": "",
            "photo": "",
            "description": "Completed-trail ending screen",
            "frames": exit_frames,
            "notes": fade_note,
        })

    return rows


def add_timing_columns(rows, fps, frame_limit=None):
    """Add cumulative frame/time columns; optionally clip to a draft frame cap."""
    result = []
    elapsed_frames = 0

    for source in rows:
        if frame_limit is not None and elapsed_frames >= frame_limit:
            break

        row = dict(source)
        planned_frames = int(row["frames"])
        included_frames = planned_frames
        status = "Full segment"

        if frame_limit is not None:
            remaining = frame_limit - elapsed_frames
            if included_frames > remaining:
                included_frames = remaining
                status = "Truncated by Draft Length"
            elif included_frames == remaining:
                status = "Ends at Draft Length limit"

        if included_frames <= 0:
            break

        start_frame = elapsed_frames + 1
        end_frame = elapsed_frames + included_frames
        row.update({
            "planned_frames": planned_frames,
            "frames": included_frames,
            "duration": included_frames / fps,
            "start_frame": start_frame,
            "end_frame": end_frame,
            "start_time": elapsed_frames / fps,
            "end_time": (elapsed_frames + included_frames) / fps,
            "status": status,
        })
        if included_frames < planned_frames:
            row["notes"] += (
                f" Only {included_frames} of {planned_frames} planned frames "
                "are included because the draft length limit was reached."
            )
        result.append(row)
        elapsed_frames += included_frames

    return result, elapsed_frames


def style_sheet(ws, widths=None):
    header_fill = PatternFill("solid", fgColor="26372D")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False

    if widths:
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
    else:
        for column_cells in ws.columns:
            letter = get_column_letter(column_cells[0].column)
            max_len = max(
                (len(str(cell.value)) for cell in column_cells if cell.value is not None),
                default=10,
            )
            ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 48)


def write_timeline_sheet(wb, title, rows, fps):
    ws = wb.create_sheet(title)
    headers = [
        "Sequence", "Segment", "Video Photo #", "Photo Filename",
        "Description", "Frames", "FPS", "Duration (sec)",
        "Start Frame", "End Frame", "Start Time (sec)", "End Time (sec)",
        "Status", "Notes",
    ]
    ws.append(headers)

    for sequence, row in enumerate(rows, 1):
        ws.append([
            sequence, row["type"], row.get("photo_number", ""), row.get("photo", ""),
            row.get("description", ""), row["frames"], fps, row["duration"],
            row["start_frame"], row["end_frame"], row["start_time"],
            row["end_time"], row["status"], row["notes"],
        ])

    for row in ws.iter_rows(min_row=2):
        row[7].number_format = "0.00"
        row[10].number_format = "0.00"
        row[11].number_format = "0.00"
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    style_sheet(ws, {
        "A": 9, "B": 20, "C": 16, "D": 28, "E": 46, "F": 11, "G": 9,
        "H": 15, "I": 13, "J": 13, "K": 16, "L": 16, "M": 24, "N": 66,
    })
    ws.row_dimensions[1].height = 32
    return ws


def write_summary(wb, builder, planned_rows, output_rows, planned_frames,
                  output_frames, ordered_photos, missing, workbook_settings):
    ws = wb.create_sheet("Summary", 0)
    ws.append(["Video Timeline Summary", "Value"])
    fps = builder.FPS
    summary = [
        ("Project", builder.TRAIL_TITLE_OVERRIDE or "From GPX track"),
        ("Video mode", "Draft" if builder.DRAFT_MODE else "Final"),
        ("Effective frame rate", fps),
        ("Photos included in timeline", len(ordered_photos)),
        ("Missing photos skipped", len(missing)),
        ("Planned total frames", planned_frames),
        ("Planned duration (seconds)", planned_frames / fps),
        ("Frames in current output mode", output_frames),
        ("Current output duration (seconds)", output_frames / fps),
        ("Intro frames", sum(r["frames"] for r in planned_rows if r["type"] == "Intro")),
        ("Photo display frames", sum(r["frames"] for r in planned_rows if r["type"] == "Photo display")),
        ("Trail movement frames", sum(r["frames"] for r in planned_rows if r["type"] == "Trail movement")),
        ("Opening zoom hold frames", sum(r["frames"] for r in planned_rows if r["type"] == "Opening zoom hold")),
        ("Crossfade frames", sum(r["frames"] for r in planned_rows if r["type"] == "Crossfade")),
        ("Exit frames", sum(r["frames"] for r in planned_rows if r["type"] == "Exit")),
        ("Draft length cap (seconds)", builder.DRAFT_MAX_SEC if builder.DRAFT_MODE else "Not applicable"),
    ]
    for item in summary:
        ws.append(list(item))

    ws.append([])
    ws.append(["Important interpretation notes", ""])
    notes = [
        f"This report uses {BUILDER_PATH.name}'s own settings loader, photo ordering, and build_timeline() function. It does not render video.",
        "Photo fade-in and fade-out effects are included within the photo display frames. They are not added as separate timeline segments.",
        "A crossfade is a separate segment in which two photos overlap. The crossfade frames add to total video duration.",
        "Auto Trail Time (s), Speed (ft/s), and Distance (ft) are workbook-calculated reference values. The builder calculates its own leg timing from the matched positions and active settings; see Trail Leg Analysis for the comparison.",
        "The builder recognizes the workbook setting 'Crossfade Cutoff Time' as a legacy name for 'Close Photo Time'.",
        f"The timeline reflects the active {BUILDER_PATH.name} code and effective settings, not necessarily every calculated/helper value displayed in Excel.",
    ]
    for note in notes:
        ws.append([note, ""])

    if missing:
        ws.append([])
        ws.append(["Missing photos skipped by the report", ""])
        for item in missing:
            ws.append([item, ""])

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for r in range(2, 2 + len(summary)):
        if ws.cell(r, 1).value in ("Planned duration (seconds)", "Current output duration (seconds)"):
            ws.cell(r, 2).number_format = "0.00"
    style_sheet(ws, {"A": 58, "B": 28})
    ws.freeze_panes = "A2"
    return ws


def write_settings_sheet(wb, builder, workbook_settings):
    ws = wb.create_sheet("Effective Settings")
    ws.append(["Setting", "Value in trail_photos.xlsx", "Effective value used by builder", "Notes"])

    # Some builder versions do not expose every optional setting as a
    # module-level constant. Keep the report compatible with those versions
    # instead of aborting while writing this informational worksheet.
    def builder_setting(attribute):
        return getattr(builder, attribute, "Not exposed by this builder version")

    effective = {
        "Frame Rate": builder_setting("FPS"),
        "Draft Mode": builder_setting("DRAFT_MODE"),
        "Draft Frame Rate": builder_setting("DRAFT_FPS"),
        "Draft Length": builder_setting("DRAFT_MAX_SEC"),
        "Default Time Photo": builder_setting("PAUSE_SEC"),
        "Photo Crossfade": builder_setting("FADE_SEC"),
        "Photo Fade In": builder_setting("FADE_IN_SEC"),
        "Photo Fade Out": builder_setting("FADE_OUT_SEC"),
        "Intro Length": builder_setting("INTRO_LEN_SEC"),
        "Intro Fade In": builder_setting("INTRO_FADE_IN"),
        "Exit Length": builder_setting("EXIT_LEN_SEC"),
        "Exit Fade Out": builder_setting("EXIT_FADE_OUT"),
        "Trail Duration Target": builder_setting("TRAIL_DURATION_TARGET_SEC"),
        "Trail Speed": builder_setting("TRAIL_SPEED_MPS"),
        "Min Leg Time": builder_setting("MIN_MOVE_SEC"),
        "Max Leg Time": builder_setting("MAX_MOVE_SEC"),
        "Close Photo Time": builder_setting("CLOSE_PHOTO_SEC"),
        "Constant Trail Speed": builder_setting("CONSTANT_SPEED"),
        "Animate Zoom": builder_setting("ANIMATE_ZOOM"),
        "Zoom In Time": builder_setting("ZOOM_IN_SEC"),
    }

    notes = {
        "Frame Rate": "Effective FPS. Draft Mode replaces the normal frame rate with Draft Frame Rate.",
        "Crossfade Cutoff Time": "Recognized by the builder as a legacy name for Close Photo Time.",
        "Auto Trail Time (s)": "Photos-tab calculated value; not consumed by build_video.py.",
        "Speed (ft/s)": "Photos-tab value; not consumed by build_video.py.",
        "Distance (ft)": "Photos-tab value; not consumed by build_video.py.",
        "Close Photo Time": "Builder setting that determines when a short leg becomes a direct crossfade.",
    }

    for name, value in workbook_settings.items():
        ws.append([name, value, effective.get(name, ""), notes.get(name, "")])

    # Show effective values even if a setting did not appear in the workbook.
    existing = set(workbook_settings)
    for name, value in effective.items():
        if name not in existing:
            ws.append([name, "", value, "Effective value from build_video.py defaults or settings application."])

    style_sheet(ws, {"A": 34, "B": 30, "C": 34, "D": 76})
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    return ws


def write_photo_inputs_sheet(wb):
    ws = wb.create_sheet("Photo Inputs")
    if not EXCEL_PATH.is_file():
        ws.append(["trail_photos.xlsx was not found."])
        return ws

    source_wb = load_workbook(EXCEL_PATH, data_only=True, read_only=True)
    if "Photos" not in source_wb.sheetnames:
        ws.append(["Photos sheet was not found in trail_photos.xlsx."])
        return ws

    source_ws = source_wb["Photos"]
    headers = [cell.value for cell in source_ws[1]]
    ws.append(headers)

    for values in source_ws.iter_rows(min_row=2, values_only=True):
        ws.append(list(values))

    style_sheet(ws)
    source_wb.close()
    return ws



def load_photo_input_map():
    """Read cached Photos-tab values, including Auto Trail Time (s)."""
    if not EXCEL_PATH.is_file():
        return {}
    source_wb = load_workbook(EXCEL_PATH, data_only=True, read_only=True)
    try:
        if "Photos" not in source_wb.sheetnames:
            return {}
        ws = source_wb["Photos"]
        rows = ws.iter_rows(values_only=True)
        headers = next(rows, ())
        indexes = {str(value).strip().lower(): i for i, value in enumerate(headers) if value is not None}
        name_i = indexes.get("photo name", 0)
        auto_i = indexes.get("auto trail time (s)")
        distance_i = indexes.get("distance (ft)")
        speed_i = indexes.get("speed (ft/s)")
        result = {}
        for row in rows:
            if name_i >= len(row) or not row[name_i]:
                continue
            name = str(row[name_i]).strip()
            result[name.casefold()] = {
                "auto_time": row[auto_i] if auto_i is not None and auto_i < len(row) else None,
                "distance_ft": row[distance_i] if distance_i is not None and distance_i < len(row) else None,
                "speed_ft_s": row[speed_i] if speed_i is not None and speed_i < len(row) else None,
            }
        return result
    finally:
        source_wb.close()


def write_trail_leg_analysis(wb, builder, ordered_photos, timeline, total_distance_m, photo_inputs, end_leg_sec=None):
    """Compare workbook-calculated values with the exact builder timeline events."""
    ws = wb.create_sheet("Trail Leg Analysis")
    headers = [
        "Leg", "From", "To", "Distance (ft)", "Auto Trail Time (s)",
        "Builder Calculated Time (s)", "Builder Limit-Applied Time (s)",
        "Manual Override (s)", "Builder Decision", "Movement Frames",
        "Actual Movement Duration (sec)", "Crossfade Duration (sec)", "Difference vs Auto (sec)",
        "Explanation",
    ]
    ws.append(headers)

    def number(value):
        try:
            return float(value) if value not in (None, "") else None
        except (TypeError, ValueError):
            return None

    def find_event(start, end, destination_index=None):
        for event in timeline:
            if event["kind"] == "move" and abs(event["start"] - start) < 1e-9 and abs(event["end"] - end) < 1e-9:
                return event
            if event["kind"] == "crossfade" and destination_index is not None and event["to"] == destination_index:
                return event
        return None

    legs = []
    previous_frac = 0.0
    previous_photo = None
    for i, photo in enumerate(ordered_photos):
        distance_m = abs(photo["frac"] - previous_frac) * total_distance_m
        override = (previous_photo or {}).get("time_after")
        if override is None:
            override = photo.get("time_before")
        event = find_event(previous_frac, photo["frac"], photo["index"])
        legs.append((f"{i + 1}", previous_photo.get("name", "Trail start") if previous_photo else "Trail start", photo["name"], distance_m, photo, override, event))
        previous_frac = photo["frac"]
        previous_photo = photo

    if ordered_photos:
        trailing_override = end_leg_sec if end_leg_sec is not None else ordered_photos[-1].get("time_after")
        distance_m = abs(1.0 - previous_frac) * total_distance_m
        event = find_event(previous_frac, 1.0, None)
        legs.append(("Final", ordered_photos[-1]["name"], "End of trail", distance_m, None, trailing_override, event))

    for leg_no, from_name, to_name, distance_m, destination, override, event in legs:
        raw_sec = None
        if builder.TRAIL_DURATION_TARGET_SEC and total_distance_m > 0:
            speed_mps = total_distance_m / builder.TRAIL_DURATION_TARGET_SEC
        else:
            speed_mps = builder.TRAIL_SPEED_MPS
        if speed_mps and speed_mps > 0:
            raw_sec = distance_m / speed_mps

        clamped_sec = None
        if raw_sec is not None:
            clamped_sec = max(builder.MIN_MOVE_SEC, min(builder.MAX_MOVE_SEC, raw_sec))

        auto = photo_inputs.get(str(to_name).casefold(), {}) if destination else {}
        auto_value = auto.get("auto_time")
        decision = "No trail movement"
        movement_frames = 0
        movement_duration = 0.0
        crossfade_duration = 0.0
        explanation = ""

        if override is not None:
            if override <= 0:
                decision = "Manual override: crossfade/no movement"
                if event and event["kind"] == "crossfade":
                    crossfade_duration = event["n"] / builder.FPS
                explanation = "A Time Before/Time After value overrides automatic timing."
            elif event and event["kind"] == "move":
                decision = "Manual movement override"
                movement_frames = event["n"]
                movement_duration = movement_frames / builder.FPS
                explanation = "Positive manual override takes priority over calculated timing and limits."
        elif event and event["kind"] == "move":
            decision = "Automatic movement"
            movement_frames = event["n"]
            movement_duration = movement_frames / builder.FPS
            explanation = "Builder applies its min/max limits, then converts the result to frames."
            if clamped_sec is not None and abs(clamped_sec - raw_sec) > 1e-9:
                decision = "Automatic movement (min/max limited)"
        elif event and event["kind"] == "crossfade":
            decision = "Automatic crossfade"
            crossfade_duration = event["n"] / builder.FPS
            explanation = f"Calculated time is below the builder's {builder.CLOSE_PHOTO_SEC:g} sec crossfade cutoff."
        elif event is None:
            explanation = "No corresponding movement/crossfade event was found in the builder timeline."

        if override is None and event and event["kind"] == "move" and clamped_sec is not None:
            applied_time = clamped_sec
        elif override is not None and override > 0:
            applied_time = override
        else:
            applied_time = None

        difference = movement_duration - number(auto_value) if number(auto_value) is not None and event and event["kind"] == "move" else None
        ws.append([
            leg_no, from_name, to_name, distance_m * 3.280839895, auto_value, raw_sec,
            clamped_sec, override, decision, movement_frames, movement_duration,
            crossfade_duration, difference, explanation,
        ])

    for row in ws.iter_rows(min_row=2):
        for idx in (3, 4, 5, 6, 7, 10, 11, 12):
            row[idx].number_format = "0.000"
        row[8].alignment = Alignment(vertical="top", wrap_text=True)
        row[13].alignment = Alignment(vertical="top", wrap_text=True)
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    style_sheet(ws, {
        "A": 10, "B": 28, "C": 28, "D": 15, "E": 20, "F": 23,
        "G": 25, "H": 19, "I": 36, "J": 15, "K": 23, "L": 22,
        "M": 22, "N": 76,
    })
    ws.row_dimensions[1].height = 36
    return ws

def main():
    if not MATCHES_PATH.is_file():
        raise SystemExit(
            f"ERROR: {MATCHES_PATH.name} not found. Run trail_matcher.py first."
        )
    if not EXCEL_PATH.is_file():
        raise SystemExit(
            f"ERROR: {EXCEL_PATH.name} not found beside video_details.py."
        )

    builder = load_builder()

    settings = builder.load_excel_settings()
    if settings:
        builder.apply_settings(settings)

    with MATCHES_PATH.open("r", encoding="utf-8") as handle:
        matches = json.load(handle)

    overrides = builder.load_excel_overrides()
    gpx_path = builder.find_gpx_file()
    lats, lons, eles, _trail_name = builder.load_track(gpx_path)
    lats, lons, eles = builder.smooth_track(lats, lons, eles)

    photos, missing = make_photo_records(builder, matches, overrides, lats, lons)
    if not photos:
        raise SystemExit(
            "ERROR: No usable photos were found. Check trail_matches.json photo paths "
            "and the project photos folder."
        )

    ordered_photos = builder.order_photos(photos)
    end_leg_sec = overrides.get("(end of trail)", {}).get("time_before")
    timeline = builder.build_timeline(
        ordered_photos,
        matches["total_distance_m"],
        end_leg_sec=end_leg_sec,
    )

    planned_rows = event_rows(
        builder, timeline, ordered_photos, matches["total_distance_m"]
    )
    planned_rows, planned_frames = add_timing_columns(
        planned_rows, builder.FPS
    )

    frame_limit = None
    if builder.DRAFT_MODE and builder.DRAFT_MAX_SEC:
        frame_limit = int(builder.DRAFT_MAX_SEC * builder.FPS)

    output_rows, output_frames = add_timing_columns(
        event_rows(builder, timeline, ordered_photos, matches["total_distance_m"]),
        builder.FPS,
        frame_limit=frame_limit,
    )

    workbook_settings = settings
    wb = Workbook()
    wb.remove(wb.active)

    write_summary(
        wb, builder, planned_rows, output_rows, planned_frames,
        output_frames, ordered_photos, missing, workbook_settings,
    )
    write_timeline_sheet(wb, "Planned Timeline", planned_rows, builder.FPS)
    write_timeline_sheet(wb, "Output Timeline", output_rows, builder.FPS)
    write_settings_sheet(wb, builder, workbook_settings)
    write_photo_inputs_sheet(wb)
    write_trail_leg_analysis(
        wb, builder, ordered_photos, timeline, matches["total_distance_m"],
        load_photo_input_map(), end_leg_sec=end_leg_sec,
    )

    wb.save(OUTPUT_PATH)
    print(f"Created: {OUTPUT_PATH}")
    print(
        f"Planned: {planned_frames:,} frames / {planned_frames / builder.FPS:.2f} sec "
        f"at {builder.FPS} FPS"
    )
    print(
        f"Output mode: {output_frames:,} frames / {output_frames / builder.FPS:.2f} sec"
    )
    if missing:
        print(f"WARNING: {len(missing)} photo(s) were missing and excluded. See Summary sheet.")
    print("No video frames were rendered and no existing project files were modified.")


if __name__ == "__main__":
    main()
