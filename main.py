"""
COMP 467 - Project 4: Baselight/Xytech marks -> MongoDB -> video shots, XLS, Vimeo

SETUP
    - MongoDB running at mongodb://localhost:27017/   (database "proj4")
    - ffmpeg and ffprobe on your PATH
    - pip install pymongo ffmpeg-python openpyxl Pillow PyVimeo
    - vimeo_config.py with your Vimeo client_id / client_secret / access_token

EVERY RUN
    Reloads both text files into MongoDB (collections "Baselight" and "Xytech")
    and writes output.csv (the proj1 report: Show Location, Frames to Fix).

FLAGS
    --baselight FILE   Baselight export   (default: Baselight_export_fall2026_proj4.txt)
    --xytech FILE      Xytech workorder   (default: Xytech_fall2026_proj4.txt)
    --process VIDEO    Find marks inside the video, add 4 s handles, convert to
                       timecode -> process_output.csv
    --thumbnails       96x74 PNG of each shot's middle marked frame -> thumbnails/
    --render           Render each shot (with handles) to H.264 -> renders/
    --upload           Render each shot and upload it to Vimeo (implies --render)
    --watermark        Burn the Baselight path (top) and Xytech path (bottom) into
                       each rendered clip -> renders/*_wm.mp4 (implies --render;
                       with --upload, the watermarked clips are what get posted)
    --vimeo-report [CSV]  List every video on your Vimeo account -> vimeo_videos.csv
                       (or the name you give): Title, URI, Public Link, Status,
                       Upload Status, Transcode Status. Does not need --process.
    -o, --output XLS   .xlsx report: "Shots" sheet (+ thumbnails if --thumbnails)
                       and "Proj1 Report" sheet
    --thumbnails, --render, --upload, --watermark and --output all require --process.

EXAMPLES
    # Load the database and write output.csv only
    python main.py
    python main.py --baselight Baselight_export_fall2026_proj4.txt --xytech Xytech_fall2026_proj4.txt

    # Process the trailer -> process_output.csv
    python main.py --process FS_Winter2021_Acosta_KChaja_v2.mov

    # XLS report with thumbnails
    python main.py --process FS_Winter2021_Acosta_KChaja_v2.mov --thumbnails --output report.xlsx

    # Thumbnails only (PNGs, no XLS)
    python main.py --process FS_Winter2021_Acosta_KChaja_v2.mov --thumbnails

    # Render the shots locally (check them before uploading)
    python main.py --process FS_Winter2021_Acosta_KChaja_v2.mov --render

    # Render watermarked clips locally
    python main.py --process FS_Winter2021_Acosta_KChaja_v2.mov --watermark

    # Render and upload to Vimeo (running again uploads duplicate copies)
    python main.py --process FS_Winter2021_Acosta_KChaja_v2.mov --upload

    # Watermark and post to Vimeo (step 11)
    python main.py --process FS_Winter2021_Acosta_KChaja_v2.mov --watermark --upload

    # CSV of every video on the Vimeo account (step 12)
    python main.py --vimeo-report
    python main.py --vimeo-report my_videos.csv

    # Everything
    python main.py --process FS_Winter2021_Acosta_KChaja_v2.mov --thumbnails --watermark --upload --output report.xlsx --vimeo-report

OUTPUTS
    output.csv                       proj1 report (all matched Xytech locations)
    process_output.csv               one row per shot: marks, handles, timecodes,
                                     thumbnail frame, rendered clip, Vimeo URI
    report.xlsx                      from --output
    thumbnails/frame_NNNNN.png       from --thumbnails
    renders/<folder>_<start>-<end>.mp4      from --render / --upload
    renders/<folder>_<start>-<end>_wm.mp4   from --watermark
    vimeo_videos.csv                 from --vimeo-report

NOTES
    - Handles are 4 seconds (4 x fps frames), clamped to the start/end of the video.
    - Marks in the same Baselight folder whose handle ranges overlap or touch are
      merged into one shot.
    - Rendered clips carry their source starting timecode.
    - Watermark font: Arial on Windows/macOS, DejaVu Sans on Linux, else ffmpeg's default.
    - Vimeo "Status" is the API's overall state (available, uploading, transcoding,
      ...); Upload Status and Transcode Status are the in_progress/complete/error
      values for each stage. Right after --upload, new videos may still show
      transcoding - run --vimeo-report again a few minutes later.

"""

import argparse
import csv
import os
from collections import defaultdict
from fractions import Fraction
from pymongo import MongoClient
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
import vimeo_config
import ffmpeg
import vimeo

def parse_baselight(path):
	"""Return a mapping of Baselight paths to their frame numbers."""
	locations = defaultdict(set)

	with open(path, encoding="utf-8") as baselight_file:
		for line in baselight_file:
			fields = line.split()
			if len(fields) < 2:
				continue

			location = fields[0]
			locations[location].update(
				int(frame) for frame in fields[1:] if frame.isdigit()
			)

	return locations


def parse_xytech_records(path):
	"""Return Xytech locations together with their workorder metadata."""
	workorder = None
	locations = []
	metadata = {}
	notes = []
	in_location_section = False
	in_notes_section = False

	with open(path, encoding="utf-8") as xytech_file:
		for line in xytech_file:
			value = line.strip()
			if value.startswith("Xytech Workorder "):
				workorder = int(value.rsplit(" ", 1)[1])
			elif value == "Location:":
				in_location_section = True
			elif value.startswith("Notes:"):
				in_notes_section = True
				note = value.partition(":")[2].strip()
				if note:
					notes.append(note)
			elif in_notes_section:
				if value:
					notes.append(value)
			elif in_location_section and value:
				locations.append(value)
			elif ":" in value:
				key, _, field_value = value.partition(":")
				metadata[key.strip()] = field_value.strip()

	if workorder is None:
		raise ValueError(f"No Xytech workorder found in {path}")

	return [
		{
			"Workorder": workorder,
			"Location": location,
			"LocationOrder": location_order,
			"MatchKey": production_suffix(location),
			**metadata,
			"Notes": " ".join(notes),
		}
		for location_order, location in enumerate(locations)
	]


def production_suffix(path):
	"""Return the shared folder path after either filesystem root."""
	for marker in ("/production/", "/baselightfilesystem1/"):
		if marker in path:
			return path.split(marker, 1)[1].rstrip("/")
	return None


def group_frames(frames):
	"""Format sorted frame numbers as single values and consecutive ranges."""
	ordered_frames = sorted(set(frames))
	if not ordered_frames:
		return ""

	groups = []
	start = previous = ordered_frames[0]
	for frame in ordered_frames[1:]:
		if frame != previous + 1:
			groups.append(str(start) if start == previous else f"{start}-{previous}")
			start = frame
		previous = frame

	groups.append(str(start) if start == previous else f"{start}-{previous}")
	return ", ".join(groups)


def get_video_timing(video_path):
	"""Read the clip frame rate, duration, and starting timecode with ffprobe."""
	try:
		probe = ffmpeg.probe(video_path)
	except ffmpeg.Error as error:
		message = error.stderr.decode(errors="replace").strip() if error.stderr else str(error)
		raise SystemExit(f"ffprobe could not read {video_path}: {message}") from error
	video_stream = next(
		(stream for stream in probe["streams"] if stream.get("codec_type") == "video"),
		None,
	)
	if video_stream is None:
		raise ValueError(f"No video stream found in {video_path}")

	rate_value = video_stream.get("avg_frame_rate") or video_stream.get("r_frame_rate")
	try:
		frame_rate = Fraction(rate_value)
	except (TypeError, ValueError, ZeroDivisionError) as error:
		raise ValueError(f"Could not determine frame rate for {video_path}") from error
	if frame_rate <= 0 or frame_rate.denominator != 1:
		raise ValueError("Timecode conversion requires an integer frame rate.")
	fps = frame_rate.numerator

	total_frames = int(video_stream.get("nb_frames") or 0)
	if total_frames <= 0:
		duration = video_stream.get("duration") or probe.get("format", {}).get("duration")
		if duration is None:
			raise ValueError(f"Could not determine video duration for {video_path}")
		total_frames = round(Fraction(duration) * frame_rate)

	start_timecode = next(
		(
			stream.get("tags", {}).get("timecode")
			for stream in probe["streams"]
			if stream.get("tags", {}).get("timecode")
		),
		"00:00:00:00",
	)
	return fps, total_frames, start_timecode


def timecode_to_frames(timecode, fps):
	"""Convert non-drop-frame HH:MM:SS:FF timecode to an absolute frame count."""
	if ";" in timecode:
		raise ValueError("Drop-frame timecode is not supported.")
	parts = [int(part) for part in timecode.split(":")]
	if len(parts) != 4:
		raise ValueError(f"Invalid timecode: {timecode}")
	hours, minutes, seconds, frames = parts
	if minutes > 59 or seconds > 59 or frames >= fps:
		raise ValueError(f"Invalid timecode for {fps} fps: {timecode}")
	return ((hours * 60 + minutes) * 60 + seconds) * fps + frames


def frames_to_timecode(frame_count, fps):
	"""Convert an absolute frame count to non-drop-frame HH:MM:SS:FF timecode."""
	total_seconds, frames = divmod(frame_count, fps)
	hours, remainder = divmod(total_seconds, 3600)
	minutes, seconds = divmod(remainder, 60)
	return f"{hours:02d}:{minutes:02d}:{seconds:02d}:{frames:02d}"


def find_frame_ranges(frames, total_frames):
	"""Group marked frames that fall within the video duration."""
	valid_frames = sorted({frame for frame in frames if 0 <= frame < total_frames})
	if not valid_frames:
		return []

	ranges = []
	start = previous = valid_frames[0]
	for frame in valid_frames[1:]:
		if frame != previous + 1:
			ranges.append((start, previous))
			start = frame
		previous = frame
	ranges.append((start, previous))
	return ranges


def build_shots(mark_runs, handle_frames, total_frames):
	"""Pad mark runs with handles, merging runs whose handle ranges overlap or touch."""
	shots = []
	for mark_start, mark_end in mark_runs:
		handle_start = max(0, mark_start - handle_frames)
		handle_end = min(total_frames - 1, mark_end + handle_frames)
		if shots and handle_start <= shots[-1]["handle_end"] + 1:
			shot = shots[-1]
			shot["mark_end"] = mark_end
			shot["handle_end"] = max(shot["handle_end"], handle_end)
			shot["mark_runs"].append((mark_start, mark_end))
		else:
			shots.append(
				{
					"mark_start": mark_start,
					"mark_end": mark_end,
					"handle_start": handle_start,
					"handle_end": handle_end,
					"mark_runs": [(mark_start, mark_end)],
				}
			)
	return shots


def middle_marked_frame(runs):
	"""Return the middle frame actually listed in the Baselight export for these runs."""
	marked = [frame for start, end in runs for frame in range(start, end + 1)]
	return marked[(len(marked) - 1) // 2]


def format_runs(runs):
	"""Format (start, end) pairs like '67-70, 155'."""
	return ", ".join(str(start) if start == end else f"{start}-{end}" for start, end in runs)


def process_video(database, video_path):
	"""Create handle ranges and timecodes for database marks within a video."""
	fps, total_frames, start_timecode = get_video_timing(video_path)
	timecode_offset = timecode_to_frames(start_timecode, fps)
	handle_frames = 4 * fps

	locations_by_key = defaultdict(list)
	for record in database["Xytech"].find(
		{"MatchKey": {"$exists": True, "$ne": None}},
		{"Location": 1, "MatchKey": 1},
	):
		locations_by_key[record["MatchKey"]].append(record["Location"])

	rows = []
	for record in database["Baselight"].find({}, {"Folder": 1, "Frames": 1, "MatchKey": 1}):
		mark_runs = find_frame_ranges(record["Frames"], total_frames)
		for shot in build_shots(mark_runs, handle_frames, total_frames):
			thumb_frame = middle_marked_frame(shot["mark_runs"])
			xytech_locations = locations_by_key.get(record.get("MatchKey"), [""])
			for xytech_location in xytech_locations:
				rows.append(
					{
						"xytech": xytech_location,
						"baselight": record["Folder"],
						"marks": format_runs(shot["mark_runs"]),
						"mark_start": shot["mark_start"],
						"mark_end": shot["mark_end"],
						"handle_start": shot["handle_start"],
						"handle_end": shot["handle_end"],
						"mark_tc_in": frames_to_timecode(timecode_offset + shot["mark_start"], fps),
						"mark_tc_out": frames_to_timecode(timecode_offset + shot["mark_end"], fps),
						"tc_in": frames_to_timecode(timecode_offset + shot["handle_start"], fps),
						"tc_out": frames_to_timecode(timecode_offset + shot["handle_end"], fps),
						"thumb_frame": thumb_frame,
						"thumb_tc": frames_to_timecode(timecode_offset + thumb_frame, fps),
					}
				)
	return rows


def make_thumbnails(video_path, rows, folder):
	"""Save a 96x74 PNG of each row's thumbnail frame and record its path on the row."""
	fps, _, _ = get_video_timing(video_path)
	os.makedirs(folder, exist_ok=True)
	made = set()  # rows for several Xytech locations can share one frame
	for row in rows:
		path = os.path.join(folder, f"frame_{row['thumb_frame']:05d}.png")
		if path not in made:
			made.add(path)
			try:
				(
					ffmpeg.input(video_path, ss=row["thumb_frame"] / fps)
					.filter("scale", THUMB_SIZE[0], THUMB_SIZE[1])
					.output(path, vframes=1)
					.overwrite_output()
					.run(quiet=True)
				)
			except ffmpeg.Error as error:
				message = error.stderr.decode(errors="replace").strip() if error.stderr else str(error)
				raise SystemExit(f"ffmpeg could not make {path}: {message}") from error
		row["thumb_path"] = path


def clip_name(row):
	"""File-safe clip name, e.g. dogman_reel1_partA_1920x1080_00000-00251."""
	folder = production_suffix(row["baselight"]) or os.path.basename(row["baselight"])
	return f"{folder.replace('/', '_')}_{row['handle_start']:05d}-{row['handle_end']:05d}"


def find_font():
	"""Return a TrueType font path for drawtext, or None to let ffmpeg pick a default."""
	for font in WATERMARK_FONTS:
		if os.path.exists(font):
			return font
	return None


def add_watermark(video, top_text, bottom_text, frame_height):
	"""Burn the Baselight path into the top and the Xytech path into the bottom."""
	style = {
		"fontsize": max(12, frame_height // 30),  # 36 px at 1080p
		"fontcolor": "white",
		"box": 1,
		"boxcolor": "black@0.6",
		"boxborderw": 10,
		"x": "(w-text_w)/2",
	}
	font = find_font()
	if font:
		style["fontfile"] = font
	margin = frame_height // 30
	video = video.drawtext(text=top_text, y=margin, **style)
	return video.drawtext(text=bottom_text, y=f"h-text_h-{margin}", **style)


def make_clips(video_path, rows, folder, watermark=False):
	"""Render each shot's handle range to an H.264 .mp4 and record its path on the row."""
	fps, _, _ = get_video_timing(video_path)
	probe = ffmpeg.probe(video_path)
	video_stream = next(s for s in probe["streams"] if s.get("codec_type") == "video")
	has_audio = any(s.get("codec_type") == "audio" for s in probe["streams"])
	os.makedirs(folder, exist_ok=True)
	made = set()  # rows for several Xytech locations can share one shot
	for row in rows:
		suffix = "_wm" if watermark else ""
		path = os.path.join(folder, clip_name(row) + suffix + ".mp4")
		if path not in made:
			made.add(path)
			frame_count = row["handle_end"] - row["handle_start"] + 1
			print(f"Rendering {path} ({frame_count} frames)")
			source = ffmpeg.input(video_path, ss=row["handle_start"] / fps)
			video = source.video
			if watermark:
				video = add_watermark(
					video, row["baselight"], row["xytech"], int(video_stream["height"])
				)
			streams = [video, source.audio] if has_audio else [video]
			try:
				(
					ffmpeg.output(
						*streams,
						path,
						vcodec="libx264",
						preset="veryfast",
						crf=18,
						pix_fmt="yuv420p",
						acodec="aac",
						audio_bitrate="192k",
						t=frame_count / fps,
						timecode=row["tc_in"],  # clip starts at its own source timecode
						**{"frames:v": frame_count},
					)
					.overwrite_output()
					.run(quiet=True)
				)
			except ffmpeg.Error as error:
				message = error.stderr.decode(errors="replace").strip() if error.stderr else str(error)
				raise SystemExit(f"ffmpeg could not render {path}: {message}") from error
		row["clip_path"] = path


def vimeo_client():
	"""Create an authenticated Vimeo client from vimeo_config.py."""
	config = vimeo_config.vimeo_config()
	return vimeo.VimeoClient(
		token=config["access_token"],
		key=config["client_id"],
		secret=config["client_secret"],
	)


def upload_clips(rows):
	"""Upload each rendered clip to Vimeo once and record its video URI on the row."""
	client = vimeo_client()
	uploaded = {}
	for row in rows:
		path = row["clip_path"]
		if path not in uploaded:
			print(f"Uploading {path} to Vimeo")
			try:
				uploaded[path] = client.upload(
					path,
					data={
						"name": f"{clip_name(row)} ({row['tc_in']} - {row['tc_out']})",
						"description": (
							f"Baselight: {row['baselight']}\n"
							f"Xytech: {row['xytech']}\n"
							f"Frames to fix: {row['marks']}"
						),
					},
				)
			except Exception as error:
				raise SystemExit(f"Vimeo upload failed for {path}: {error}") from error
		row["vimeo_uri"] = uploaded[path]


def fetch_vimeo_videos(client):
	"""Return every video on the account, following Vimeo's paging."""
	videos = []
	url = "/me/videos"
	params = {
		"fields": "name,uri,link,status,upload.status,transcode.status",
		"per_page": 100,
	}
	while url:
		response = client.get(url, params=params)
		if response.status_code != 200:
			raise SystemExit(
				f"Vimeo API error {response.status_code} on {url}: {response.text[:300]}"
			)
		page = response.json()
		videos.extend(page.get("data", []))
		url = (page.get("paging") or {}).get("next")
		params = None  # the "next" link already carries the query string
	return videos


def write_vimeo_report(path, videos):
	"""Write Title, URI, Public link and Status for each Vimeo video."""
	with open(path, "w", newline="", encoding="utf-8") as report_file:
		writer = csv.writer(report_file)
		writer.writerow(
			["Title", "URI", "Public Link", "Status", "Upload Status", "Transcode Status"]
		)
		for video in videos:
			writer.writerow(
				[
					video.get("name", ""),
					video.get("uri", ""),
					video.get("link", ""),
					video.get("status", ""),
					(video.get("upload") or {}).get("status", ""),
					(video.get("transcode") or {}).get("status", ""),
				]
			)


def populate_database(database, baselight_records, xytech_records):
	"""Replace the project collections and index their lookup fields."""
	baselight_collection = database["Baselight"]
	xytech_collection = database["Xytech"]
	baselight_collection.delete_many({})
	xytech_collection.delete_many({})
	baselight_collection.create_index("Folder", unique=True)
	baselight_collection.create_index("MatchKey")
	xytech_collection.create_index([("Workorder", 1), ("Location", 1)], unique=True)
	xytech_collection.create_index("MatchKey")
	if baselight_records:
		baselight_collection.insert_many(baselight_records)
	if xytech_records:
		xytech_collection.insert_many(xytech_records)


def create_report(database):
	"""Join workorder locations to Baselight frames using MongoDB."""
	matched_locations = database["Xytech"].aggregate(
		[
			{"$match": {"MatchKey": {"$exists": True, "$ne": None}}},
			{
				"$lookup": {
					"from": "Baselight",
					"localField": "MatchKey",
					"foreignField": "MatchKey",
					"as": "baselight",
				}
			},
			{"$unwind": "$baselight"},
			{"$sort": {"LocationOrder": 1}},
			{
				"$project": {
					"_id": 0,
					"Location": 1,
					"Frames": "$baselight.Frames",
				}
			},
		]
	)
	return [
		(record["Location"], group_frames(record["Frames"]))
		for record in matched_locations
	]


baselight_file = "Baselight_export_fall2026_proj4.txt"
xytech_file = "Xytech_fall2026_proj4.txt"
MONGO_URI = "mongodb://localhost:27017/"
REPORT_CSV = "output.csv"
PROCESS_CSV = "process_output.csv"
VIMEO_CSV = "vimeo_videos.csv"
THUMB_DIR = "thumbnails"
THUMB_SIZE = (96, 74)
RENDER_DIR = "renders"
WATERMARK_FONTS = (
	"C:/Windows/Fonts/arial.ttf",  # Windows
	"/System/Library/Fonts/Supplemental/Arial.ttf",  # macOS
	"/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",  # Linux
)

# Range-row key -> column header for the --process report.
PROCESS_COLUMNS = {
	"xytech": "Xytech Location",
	"baselight": "Baselight Folder",
	"marks": "Frames to Fix",
	"mark_start": "Mark Start Frame",
	"mark_end": "Mark End Frame",
	"handle_start": "Handle Start Frame",
	"handle_end": "Handle End Frame",
	"mark_tc_in": "Mark Start Timecode",
	"mark_tc_out": "Mark End Timecode",
	"tc_in": "Handle Start Timecode",
	"tc_out": "Handle End Timecode",
	"thumb_frame": "Thumbnail Frame",
	"thumb_tc": "Thumbnail Timecode",
	"clip_path": "Rendered Clip",
	"vimeo_uri": "Vimeo URI",
}


def write_process_csv(path, rows):
	"""Write range rows (dicts) with human-readable column headers."""
	with open(path, "w", newline="", encoding="utf-8") as report_file:
		writer = csv.DictWriter(
			report_file, fieldnames=list(PROCESS_COLUMNS), extrasaction="ignore"
		)
		writer.writerow(PROCESS_COLUMNS)
		writer.writerows(rows)


def write_xls(path, process_rows, report_rows):
	"""Write the shot list (marks inside the video) plus the proj1 report to .xlsx."""
	workbook = Workbook()
	shots_sheet = workbook.active
	shots_sheet.title = "Shots"
	shots_sheet.append(
		[
			"Show Location",
			"Baselight Folder",
			"Frames to Fix",
			"Frame Range (with handles)",
			"Timecode Range",
			"Thumbnail Frame",
		]
	)
	has_thumbnails = any(row.get("thumb_path") for row in process_rows)
	if has_thumbnails:
		shots_sheet.cell(row=1, column=7, value="Thumbnail")
	for row in process_rows:
		shots_sheet.append(
			[
				row["xytech"],
				row["baselight"],
				row["marks"],
				f'{row["handle_start"]}-{row["handle_end"]}',
				f'{row["tc_in"]} - {row["tc_out"]}',
				f'{row["thumb_frame"]} ({row["thumb_tc"]})',
			]
		)
		if row.get("thumb_path"):
			excel_row = shots_sheet.max_row
			shots_sheet.add_image(XLImage(row["thumb_path"]), f"G{excel_row}")
			# 74 px tall image -> ~56 pt row, plus a little padding.
			shots_sheet.row_dimensions[excel_row].height = THUMB_SIZE[1] * 0.75 + 4

	report_sheet = workbook.create_sheet("Proj1 Report")
	report_sheet.append(["Show Location", "Frames to Fix"])
	for location, frames in report_rows:
		report_sheet.append([location, frames])

	for sheet in (shots_sheet, report_sheet):
		for cell in sheet[1]:
			cell.font = Font(bold=True)
		sheet.freeze_panes = "A2"
		for column in sheet.columns:
			width = max(len(str(cell.value or "")) for cell in column)
			sheet.column_dimensions[get_column_letter(column[0].column)].width = min(width + 2, 80)

	if has_thumbnails:
		# ~7 px per character width; 96 px image.
		shots_sheet.column_dimensions["G"].width = THUMB_SIZE[0] / 7 + 2
	workbook.save(path)


def main():
	parser = argparse.ArgumentParser(
		description="Load Baselight/Xytech data and optionally process marks for a video."
	)
	parser.add_argument("--baselight", default=baselight_file)
	parser.add_argument("--xytech", default=xytech_file)
	parser.add_argument("--process", metavar="VIDEO", help="Process marks for this video file.")
	parser.add_argument(
		"--thumbnails",
		action="store_true",
		help="Save a 96x74 thumbnail of each shot's middle marked frame to ./thumbnails "
		"(embedded in the XLS when --output is used).",
	)
	parser.add_argument(
		"--render",
		action="store_true",
		help="Render each shot (with handles) to ./renders as .mp4.",
	)
	parser.add_argument(
		"--upload",
		action="store_true",
		help="Render each shot and upload it to Vimeo (implies --render).",
	)
	parser.add_argument(
		"--watermark",
		action="store_true",
		help="Burn the Baselight path (top) and Xytech path (bottom) into rendered clips "
		"(implies --render; combine with --upload to post watermarked clips).",
	)
	parser.add_argument(
		"--vimeo-report",
		nargs="?",
		const=VIMEO_CSV,
		metavar="CSV",
		help=f"Write every video on the Vimeo account to a CSV (default name: {VIMEO_CSV}).",
	)
	parser.add_argument(
		"-o", "--output", metavar="XLS", help="Path for the XLS report (used with --process)."
	)
	args = parser.parse_args()
	if args.output and not args.process:
		parser.error("--output requires --process <video>")
	for flag in ("thumbnails", "render", "upload", "watermark"):
		if getattr(args, flag) and not args.process:
			parser.error(f"--{flag} requires --process <video>")
	if args.output and not args.output.lower().endswith(".xlsx"):
		args.output += ".xlsx"

	baselight_records = [
		{
			"Folder": folder,
			"Frames": sorted(frames),
			"MatchKey": production_suffix(folder),
		}
		for folder, frames in parse_baselight(args.baselight).items()
	]
	xytech_records = parse_xytech_records(args.xytech)

	with MongoClient(MONGO_URI) as client:
		database = client["proj4"]
		populate_database(database, baselight_records, xytech_records)
		report_rows = create_report(database)
		process_rows = process_video(database, args.process) if args.process else None

	if args.thumbnails:
		make_thumbnails(args.process, process_rows, THUMB_DIR)

	if args.render or args.upload or args.watermark:
		make_clips(args.process, process_rows, RENDER_DIR, watermark=args.watermark)

	if args.upload:
		upload_clips(process_rows)

	with open(REPORT_CSV, "w", newline="", encoding="utf-8") as report_file:
		writer = csv.writer(report_file)
		writer.writerow(["Show Location", "Frames to Fix"])
		writer.writerows(report_rows)

	if process_rows is not None:
		write_process_csv(PROCESS_CSV, process_rows)

	if args.output:
		write_xls(args.output, process_rows, report_rows)

	if args.vimeo_report:
		videos = fetch_vimeo_videos(vimeo_client())
		write_vimeo_report(args.vimeo_report, videos)
		print(f"Wrote {len(videos)} Vimeo videos to {args.vimeo_report}")


if __name__ == "__main__":
	main()
