"""
AON (Asign Object Number) generation for the Discover artwork dataset.

    Setup : .venv/bin/python -m pip install opencv-python-headless openpyxl
    Run   : python generate_aon.py

AON = UUID5(NAMESPACE, identity string). The identity string follows the layout
published in the Dev staging "AON data readiness report"; this is our own
implementation, not a copy of theirs:

    title|type|year|artist
        [|height_cm|width_cm]                                      if a size is known
        [|medium|surface|signature|inscription|shape|depth_cm||]   if any is filled
        [|signature location|inscription text|edition no|edition size]
        [|photo:<sha256>]                                          only on a metadata collision

Discover has no signature, inscription, shape or edition fields, so those slots
stay blank and the last metadata block is never added.
"""

import base64
import hashlib
import json
import re
import sys
import time
import unicodedata
import urllib.request
import uuid
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import cv2
import numpy as np
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "batcave_objects.json"
OUTPUT_DIR = BASE_DIR / "output"
EXCEL_FILE = OUTPUT_DIR / "discover_aon_results.xlsx"
SUMMARY_FILE = OUTPUT_DIR / "generation_summary.txt"

AON_NAMESPACE = uuid.UUID("b50247c4-538d-4900-b3b6-4b83d24f8b95")

# Fixed limits (not based on today's date, so results never depend on the run date).
MIN_YEAR, MAX_YEAR = 1000, 2100

DOWNLOAD_ATTEMPTS = 3
DOWNLOAD_TIMEOUT_SECONDS = 30
DOWNLOAD_WORKERS = 8

STATUS_METADATA = "GENERATED_FROM_METADATA"
STATUS_METADATA_IMAGE = "GENERATED_FROM_METADATA_AND_IMAGE"
STATUS_MISSING = "MISSING_REQUIRED_METADATA"
STATUS_IMAGE_FAILED = "IMAGE_PROCESSING_FAILED"

# (header, key in the result row, column width)
EXCEL_COLUMNS = [
    ("MongoDB _id", "_id", 27),
    ("Object ID", "objectId", 27),
    ("Artwork Title", "title", 38),
    ("Artist Name", "artist", 26),
    ("Category / Type", "category", 17),
    ("Year", "year", 9),
    ("Dimensions", "dimensions", 26),
    ("Medium", "medium", 30),
    ("Surface", "surface", 22),
    ("Featured Image URL", "image_url", 50),
    ("Generated AON", "aon", 39),
    ("Metadata Identity Key", "metadata_key", 70),
    ("Image SHA-256 Fingerprint", "fingerprint", 67),
    ("Processing Status", "status", 38),
    ("Missing Fields / Error Reason", "reason", 45),
]


# ---------------------------------------------------------------- normalisation

def normalise_text(value):
    """Trim, collapse whitespace and casefold. Null/empty/missing becomes ''."""
    if value is None:
        return ""
    text = unicodedata.normalize("NFC", str(value))
    text = text.replace("|", "/")  # '|' separates the identity fields
    return " ".join(text.split()).casefold()


def normalise_year(value):
    """Return a 4-digit year as text, or '' when it is missing or not a real year."""
    match = re.fullmatch(r"(\d{4})(\.0+)?", normalise_text(value))
    if match and MIN_YEAR <= int(match.group(1)) <= MAX_YEAR:
        return match.group(1)
    return ""


def to_cm(number, unit):
    """Convert to cm at 2 decimals without trailing zeros: 14 in -> '35.56'."""
    centimetres = float(number) * (2.54 if unit == "in" else 1)
    return f"{centimetres:.2f}".rstrip("0").rstrip(".")


def normalise_dimensions(value):
    """
    Return (height_cm, width_cm, depth_cm) as text.

    A plain size such as '14 x 20 in', '7.5"x10.5" inches' or
    '9 x 12 in (22.9 x 30.5 cm)' is converted to cm, reading H x W x D and using
    the first size when the same one is repeated in another unit.

    Anything else ('9 x 6 in each', '18 in dia', '12 x 12' without a unit) is not
    guessed at: its cleaned-up text goes in the height slot, so the difference
    still counts towards the identity.
    """
    text = normalise_text(value)
    if not text:
        return "", "", ""

    text = text.replace("√ó", "x").replace("×", "x")  # '√ó' is a mis-encoded '×'
    text = re.sub(r'"|(?<![a-z])(inches|inch|nches|in)(?![a-z])', " in ", text)
    text = re.sub(r"(?<![a-z])cms?(?![a-z])", " cm ", text)
    text = re.sub(r"(?<![a-z])diameter(?![a-z])", " dia ", text)
    text = re.sub(r"(?<=[\d\s])x(?=[\d\s.])", " x ", text)
    text = re.sub(r"\bin(\s+in)+\b", "in", " ".join(text.split()))

    number = r"(\d+(?:\.\d+)?)"
    for unit, other in (("in", "cm"), ("cm", "in")):
        size = rf"{number}(?: {unit})? x {number}(?: {unit})?(?: x {number})? {unit}"
        restated = rf"[\d.]+(?: {other})? x [\d.]+(?: {other})?(?: x [\d.]+)? {other}"
        match = re.fullmatch(rf"{size}(?: ?/ ?{restated}| ?\( ?{restated} ?\))?", text)
        if match:
            height, width, depth = match.groups()
            return to_cm(height, unit), to_cm(width, unit), to_cm(depth, unit) if depth else ""

    return text, "", ""


# --------------------------------------------------------------------- identity

def get_artist_name(record):
    """Top-level artistName, falling back to artistData.name."""
    name = record.get("artistName")
    if normalise_text(name):
        return name
    return (record.get("artistData") or {}).get("name")


def find_missing_fields(record):
    """List the required identity fields this record does not have."""
    missing = []
    if not normalise_text(record.get("title")):
        missing.append("title")
    if not normalise_text(record.get("category")):
        missing.append("category/type")
    if not normalise_year(record.get("year")):
        raw_year = normalise_text(record.get("year"))
        missing.append(f"creation year (invalid value: {raw_year})" if raw_year else "creation year")
    if not normalise_text(get_artist_name(record)):
        missing.append("artist name")
    return missing


def build_metadata_key(record):
    """Build the canonical identity string, always in the same field order."""
    height, width, depth = normalise_dimensions(record.get("dimensions"))
    medium = normalise_text(record.get("medium"))
    surface = normalise_text(record.get("surface"))

    parts = [
        normalise_text(record.get("title")),
        normalise_text(record.get("category")),
        normalise_year(record.get("year")),
        normalise_text(get_artist_name(record)),
    ]
    if height or width:
        parts += [height, width]
    if medium or surface or depth:
        signature = inscription = shape = ""  # not in the Discover schema
        parts += [medium, surface, signature, inscription, shape, depth, "", ""]
    return "|".join(parts)


def generate_aon(metadata_key, fingerprint=""):
    """UUID5 of the metadata key, plus the image fingerprint when one is needed."""
    identity = f"{metadata_key}|photo:{fingerprint}" if fingerprint else metadata_key
    return str(uuid.uuid5(AON_NAMESPACE, identity))


# ----------------------------------------------------------------------- images

def read_image_bytes(url):
    """Return the raw image bytes from an http(s) URL or an embedded data: URI."""
    if url.startswith("data:"):
        header, _, payload = url.partition(",")
        if not header.endswith(";base64"):
            raise ValueError("unsupported data URI")
        return base64.b64decode(payload)
    if not url.startswith(("http://", "https://")):
        raise ValueError("featured image URL is missing or not http(s)")

    for attempt in range(1, DOWNLOAD_ATTEMPTS + 1):
        try:
            request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(request, timeout=DOWNLOAD_TIMEOUT_SECONDS) as response:
                return response.read()
        except Exception:
            if attempt == DOWNLOAD_ATTEMPTS:
                raise
            time.sleep(attempt)


def fingerprint_image(image_bytes):
    """
    SHA-256 of the decoded pixels, so file metadata does not affect it.

    Preprocessing: EXIF rotation applied, 8-bit, 3 channels, RGB order. The size is
    hashed too, so differently shaped images can never share a byte stream.
    """
    if not image_bytes:
        raise ValueError("image is empty")
    image = cv2.imdecode(np.frombuffer(image_bytes, dtype=np.uint8), cv2.IMREAD_COLOR)
    if image is None:
        raise ValueError("OpenCV could not decode the image")
    image = cv2.cvtColor(image, cv2.COLOR_BGR2RGB)
    height, width = image.shape[:2]
    return hashlib.sha256(f"{height}x{width}:".encode() + image.tobytes()).hexdigest()


def process_image(url):
    """Return (fingerprint, error); exactly one of them is filled."""
    try:
        return fingerprint_image(read_image_bytes(url or "")), ""
    except Exception as error:
        return "", f"{type(error).__name__}: {error}"


# --------------------------------------------------------------------- pipeline

def load_records(path):
    records = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(records, list):
        raise ValueError(f"{path.name} must contain a list of records")
    return records


def process_records(records):
    """Return (one result row per input record in input order, collision group count)."""
    rows = []
    groups = defaultdict(list)  # metadata key -> rows sharing it

    for record in records:
        missing = find_missing_fields(record)
        row = {
            "_id": record.get("_id"),
            "objectId": record.get("objectId"),
            "title": record.get("title"),
            "artist": get_artist_name(record),
            "category": record.get("category"),
            "year": record.get("year"),
            "dimensions": record.get("dimensions"),
            "medium": record.get("medium"),
            "surface": record.get("surface"),
            "image_url": record.get("featuredImage"),
            "aon": "",
            "metadata_key": "",
            "fingerprint": "",
            "status": STATUS_MISSING,
            "reason": "Missing: " + ", ".join(missing) if missing else "",
        }
        rows.append(row)
        if not missing:
            row["metadata_key"] = build_metadata_key(record)
            groups[row["metadata_key"]].append(row)

    collisions = [group for group in groups.values() if len(group) > 1]
    colliding_rows = [row for group in collisions for row in group]

    for group in groups.values():
        if len(group) == 1:
            group[0]["aon"] = generate_aon(group[0]["metadata_key"])
            group[0]["status"] = STATUS_METADATA

    print(f"Fingerprinting {len(colliding_rows)} images from {len(collisions)} collision groups...")
    with ThreadPoolExecutor(max_workers=DOWNLOAD_WORKERS) as pool:
        results = pool.map(process_image, [row["image_url"] for row in colliding_rows])
        for row, (fingerprint, error) in zip(colliding_rows, results):
            if fingerprint:
                row["fingerprint"] = fingerprint
                row["aon"] = generate_aon(row["metadata_key"], fingerprint)
                row["status"] = STATUS_METADATA_IMAGE
            else:
                row["status"] = STATUS_IMAGE_FAILED
                row["reason"] = f"Image required for metadata collision but failed: {error}"

    return rows, len(collisions)


# ---------------------------------------------------------------------- outputs

def excel_value(value):
    """Make a value safe for one Excel cell."""
    if not isinstance(value, str):
        return value
    if value.startswith("data:"):  # embedded images exceed Excel's cell size limit
        return f"{value[:40]}... [embedded image, {len(value)} characters, see source JSON]"
    return ILLEGAL_CHARACTERS_RE.sub("", value)[:32767]


def write_excel(rows, path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Discover AONs"

    sheet.append([header for header, _, _ in EXCEL_COLUMNS])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3864")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[1].height = 32

    for row_number, row in enumerate(rows, start=2):
        for column_number, (_, key, _) in enumerate(EXCEL_COLUMNS, start=1):
            cell = sheet.cell(row_number, column_number, excel_value(row[key]))
            if cell.data_type == "f":  # text starting with '=' is not a formula
                cell.data_type = "s"

    for index, (_, _, width) in enumerate(EXCEL_COLUMNS, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    workbook.save(path)


def build_summary(rows, collision_groups):
    statuses = Counter(row["status"] for row in rows)
    aons = [row["aon"] for row in rows if row["aon"]]
    unique_aons = len(set(aons))
    image_successes = statuses[STATUS_METADATA_IMAGE]
    image_failures = statuses[STATUS_IMAGE_FAILED]
    without_aon = len(rows) - len(aons)

    missing_fields = Counter()
    for row in rows:
        if row["status"] == STATUS_MISSING:
            for field in row["reason"].removeprefix("Missing: ").split(", "):
                missing_fields[field] += 1

    lines = [
        "AON GENERATION SUMMARY - DISCOVER",
        "=" * 50,
        f"Input file:                           {INPUT_FILE.name}",
        f"Total input records:                  {len(rows)}",
        "",
        f"Successfully generated AONs:          {len(aons)}",
        f"  from metadata only:                 {statuses[STATUS_METADATA]}",
        f"  from metadata + image fingerprint:  {image_successes}",
        f"Records missing required metadata:    {statuses[STATUS_MISSING]}",
        *[f"  {field}: {count}" for field, count in missing_fields.most_common()],
        "  (a record can be missing more than one field)",
        "",
        f"Metadata collision groups:            {collision_groups}",
        f"Records requiring image fingerprint:  {image_successes + image_failures}",
        f"Successful image fingerprints:        {image_successes}",
        f"Image processing failures:            {image_failures}",
        "",
        f"Unique generated AONs:                {unique_aons}",
        f"Duplicate generated AON count:        {len(aons) - unique_aons}",
        "  (generated AONs minus unique AONs: records whose metadata and",
        "   processed image are both identical)",
        "",
        "Overall processing status:            "
        + (f"COMPLETED - {without_aon} records without an AON" if without_aon else "COMPLETED"),
        "",
        "This is an AON generation report, not a duplicate-resolution report.",
    ]
    return "\n".join(lines) + "\n"


def main():
    records = load_records(INPUT_FILE)
    print(f"Read {len(records)} records from {INPUT_FILE.name}")

    rows, collision_groups = process_records(records)

    OUTPUT_DIR.mkdir(exist_ok=True)
    write_excel(rows, EXCEL_FILE)
    summary = build_summary(rows, collision_groups)
    SUMMARY_FILE.write_text(summary, encoding="utf-8")

    print(f"\n{summary}\nExcel:   {EXCEL_FILE}\nSummary: {SUMMARY_FILE}")


if __name__ == "__main__":
    sys.exit(main())
