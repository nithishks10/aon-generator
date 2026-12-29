"""
Download, validate and fingerprint the images of the Primary dataset.
This script does NOT generate AONs and does not touch the registry.

    Test : python process_primary_images.py --limit 20
    Full : python process_primary_images.py

Safe to stop (Ctrl+C) and re-run: images already validated are skipped, and only
missing or failed ones are tried again.

Downloads use the existing rclone connection "asign_drive". rclone handles the
login itself; this script never reads or prints credentials.

Record statuses:
    IMAGE_READY                 valid image, ready for later metadata processing
    PENDING_INSUFFICIENT_DATA   no link, failed download or unreadable image: no AON
    NOT_PROCESSED_YET           has a link, but this image has not been tried yet

Primary has no permanent record ID. temp_record_key is a hash of the row's content:
it survives sorting the sheet, but changes if the row is edited. It is not a source ID.
"""

import argparse
import csv
import hashlib
import json
import os
import re
import subprocess
import sys
import threading
import time
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed

sys.dont_write_bytecode = True  # keep the project folder free of __pycache__

import cv2
import numpy as np
from openpyxl import load_workbook

import generate_aon as generator

WORKBOOK_FILE = generator.BASE_DIR / "Primary data.xlsx"
IMAGE_COLUMN = "High Res Image"
RCLONE_REMOTE = "asign_drive:"

IMAGE_DIR = generator.OUTPUT_DIR / "primary_images"
MANIFEST_FILE = generator.OUTPUT_DIR / "primary_image_manifest.json"
FAILURES_FILE = generator.OUTPUT_DIR / "primary_image_failures.csv"
REPORT_FILE = generator.OUTPUT_DIR / "primary_image_report.txt"

DOWNLOAD_WORKERS = 12
DOWNLOAD_ATTEMPTS = 3
DOWNLOAD_TIMEOUT_SECONDS = 300
SAVE_EVERY = 100
STOP_AFTER_FAILURES_IN_A_ROW = 40  # e.g. no network or expired login
SMALL_IMAGE_PIXELS = 300

READY = "IMAGE_READY"
PENDING = "PENDING_INSUFFICIENT_DATA"
NOT_PROCESSED = "NOT_PROCESSED_YET"

VALID = "VALID"
DOWNLOAD_FAILED = "DOWNLOAD_FAILED"
INVALID_IMAGE = "INVALID_IMAGE"

# Decoding a large image needs a lot of memory, so only a few run at once.
decode_slots = threading.Semaphore(3)


# --------------------------------------------------------------------- workbook

def get_drive_id(cell_value):
    """Drive file ID from a plain link or a =HYPERLINK("link","label") formula."""
    text = str(cell_value or "")
    formula = re.match(r'\s*=\s*HYPERLINK\(\s*"([^"]+)"', text, re.IGNORECASE)
    link = formula.group(1) if formula else text
    if "drive.google.com" not in link:
        return None
    match = re.search(r"(?:/d/|[?&]id=)([A-Za-z0-9_][A-Za-z0-9_-]{19,})", link)
    return match.group(1) if match else None


def read_primary_records():
    """One dictionary per workbook row, linked to its image by Drive file ID."""
    workbook = load_workbook(WORKBOOK_FILE, read_only=True)
    rows = workbook.active.iter_rows(values_only=True)
    header = next(rows)
    image_column = header.index(IMAGE_COLUMN)

    records = []
    times_seen = Counter()
    for row_number, row in enumerate(rows, start=2):
        if all(value is None or not str(value).strip() for value in row):
            continue
        content = json.dumps([None if value is None else str(value) for value in row], ensure_ascii=False)
        content_hash = hashlib.sha256(content.encode("utf-8")).hexdigest()[:20]
        times_seen[content_hash] += 1  # tells exact copies of a row apart

        link = row[image_column]
        drive_id = get_drive_id(link)
        has_link = bool(link and str(link).strip())
        records.append({
            "temp_record_key": f"tmp-{content_hash}-{times_seen[content_hash]}",
            "workbook_row": row_number,
            "title": str(row[header.index("Artwork Title")] or ""),
            "artist_name": str(row[header.index("Artist Name")] or ""),
            "drive_file_id": drive_id,
            "link_problem": None if drive_id else "UNRECOGNISED_LINK" if has_link else "NO_IMAGE_LINK",
        })
    workbook.close()
    return records


# --------------------------------------------------------------------- download

def check_rclone():
    """Stop early if rclone or the connection is not available."""
    try:
        remotes = subprocess.run(["rclone", "listremotes"], capture_output=True, text=True, timeout=30)
    except FileNotFoundError:
        sys.exit("rclone is not installed")
    if RCLONE_REMOTE not in remotes.stdout.split():
        sys.exit(f"The rclone connection {RCLONE_REMOTE} is not set up on this computer")


def describe_rclone_error(message):
    """A short reason. The full message is not kept, as it could hold private links."""
    known = [
        ("notfound", "file not found, or not shared with this account"),
        ("cannotdownload", "downloading is disabled for this file"),
        ("insufficientfilepermissions", "no permission to open this file"),
        ("ratelimitexceeded", "Google rate limit"),
        ("quotaexceeded", "Google download quota"),
        ("invalid_grant", "the rclone login has expired"),
        ("couldn't fetch token", "the rclone login has expired"),
        ("no such host", "no network"),
        ("timeout", "network timeout"),
    ]
    lowered = message.lower()
    return next((reason for text, reason in known if text in lowered), "rclone could not download the file")


def download(drive_id, path):
    """Download one file by its Drive ID. Returns an error reason, or '' if it worked."""
    error = ""
    for attempt in range(1, DOWNLOAD_ATTEMPTS + 1):
        try:
            result = subprocess.run(
                ["rclone", "backend", "copyid", RCLONE_REMOTE, drive_id, str(path), "--retries", "1"],
                capture_output=True, text=True, timeout=DOWNLOAD_TIMEOUT_SECONDS,
            )
            if result.returncode == 0 and path.exists():
                return ""
            error = describe_rclone_error(result.stderr)
        except subprocess.TimeoutExpired:
            error = "network timeout"
        if error.startswith("file not found"):
            break  # trying again will not help
        if attempt < DOWNLOAD_ATTEMPTS:
            time.sleep(2 * attempt)
    return error


# ------------------------------------------------------------------- validation

def detect_file_type(data):
    """File type from the first bytes, never from the file name."""
    if data[:3] == b"\xff\xd8\xff":
        return "jpg"
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "webp"
    if data[:4] in (b"II*\x00", b"MM\x00*"):
        return "tif"
    if data[:2] == b"BM":
        return "bmp"
    if data[:3] == b"GIF":
        return "gif"
    if data[4:8] == b"ftyp":
        return "heic_or_video"
    if data[:4] == b"%PDF":
        return "pdf"
    if b"<html" in data[:2000].lower():
        return "html"
    return "unknown"


def validate_image(path):
    """Decode with OpenCV and fingerprint with the function used for Discover."""
    data = path.read_bytes()
    details = {
        "file_type": detect_file_type(data),
        "file_bytes": len(data),
        "file_sha256": hashlib.sha256(data).hexdigest(),
    }
    try:
        with decode_slots:
            fingerprint = generator.fingerprint_image(data)
            height, width = cv2.imdecode(np.frombuffer(data, np.uint8), cv2.IMREAD_COLOR).shape[:2]
    except Exception as error:
        return {"status": INVALID_IMAGE, "error": f"{type(error).__name__}: {error}"[:200], **details}
    return {
        "status": VALID, "error": None, "width": width, "height": height,
        "image_sha256": fingerprint, **details,
    }


def process_image(drive_id):
    """Download (if needed) and validate one image."""
    path = IMAGE_DIR / drive_id
    if not path.exists():  # it exists if a previous run stopped before validating it
        error = download(drive_id, path)
        if error:
            return {"status": DOWNLOAD_FAILED, "error": error}
    result = validate_image(path)
    if result["status"] == VALID:
        final_path = path.with_name(f"{drive_id}.{result['file_type']}")
        os.replace(path, final_path)
        result["file"] = final_path.name
    else:
        path.unlink()  # so that the next run downloads it again
    return result


def is_done(image):
    """True if this image was validated before and its file is still in place."""
    if not image or image["status"] != VALID:
        return False
    path = IMAGE_DIR / image["file"]
    return path.exists() and path.stat().st_size == image["file_bytes"]


# --------------------------------------------------------------------- manifest

def load_images():
    """Results of earlier runs, by Drive file ID."""
    if not MANIFEST_FILE.exists():
        return {}
    return json.loads(MANIFEST_FILE.read_text(encoding="utf-8"))["images"]


def apply_image_results(records, images):
    """Set each record's status from the result of its image."""
    for record in records:
        image = images.get(record["drive_file_id"]) if record["drive_file_id"] else None
        if record["link_problem"]:
            record["image_status"], record["reason"] = PENDING, record["link_problem"]
        elif image is None:
            record["image_status"], record["reason"] = NOT_PROCESSED, None
        elif image["status"] == VALID:
            record["image_status"], record["reason"] = READY, None
        else:
            record["image_status"], record["reason"] = PENDING, image["status"]
        record["image_file"] = image.get("file") if image else None
        record["image_sha256"] = image.get("image_sha256") if image else None


def save_manifest(records, images, workbook_hash):
    """Write to a temporary file first, so an interruption cannot damage it."""
    apply_image_results(records, images)
    manifest = {
        "dataset": "Primary",
        "workbook": WORKBOOK_FILE.name,
        "workbook_sha256": workbook_hash,
        "note": "workbook_row and temp_record_key are temporary references, not source IDs. "
                "Different image_sha256 values do not prove that two artworks are different.",
        "images": dict(sorted(images.items())),
        "records": records,
    }
    temporary = MANIFEST_FILE.with_suffix(".tmp")
    temporary.write_text(json.dumps(manifest, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    os.replace(temporary, MANIFEST_FILE)


# ---------------------------------------------------------------------- outputs

def write_failures(records, images):
    """Records whose image could not be downloaded or read (missing links are not failures)."""
    failed = [record for record in records if record["reason"] in (DOWNLOAD_FAILED, INVALID_IMAGE)]
    with FAILURES_FILE.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.writer(file)
        writer.writerow(["workbook_row", "temp_record_key", "title", "artist_name",
                         "drive_file_id", "problem", "details", "file_type"])
        for record in failed:
            image = images[record["drive_file_id"]]
            writer.writerow([
                record["workbook_row"], record["temp_record_key"], record["title"], record["artist_name"],
                record["drive_file_id"], image["status"], image["error"], image.get("file_type", ""),
            ])


def find_duplicates(records, images, field):
    """Groups of different Drive files with the same hash, as lists of workbook rows."""
    rows_by_id = defaultdict(list)
    for record in records:
        rows_by_id[record["drive_file_id"]].append(record["workbook_row"])
    groups = defaultdict(list)
    for drive_id, image in images.items():
        if image["status"] == VALID and drive_id in rows_by_id:
            groups[image[field]].append(drive_id)
    return sorted(
        sorted(row for drive_id in ids for row in rows_by_id[drive_id])
        for ids in groups.values() if len(ids) > 1
    )


def build_report(records, images):
    statuses = Counter(record["image_status"] for record in records)
    reasons = Counter(record["reason"] for record in records)
    linked = [record for record in records if record["drive_file_id"]]
    linked_ids = {record["drive_file_id"] for record in linked}
    used = {drive_id: image for drive_id, image in images.items() if drive_id in linked_ids}
    files = Counter(image["status"] for image in used.values())
    valid = [image for image in used.values() if image["status"] == VALID]
    file_types = Counter(image["file_type"] for image in valid)
    same_file = find_duplicates(records, images, "file_sha256")
    same_pixels = find_duplicates(records, images, "image_sha256")

    lines = [
        "PRIMARY IMAGE PROCESSING REPORT",
        "=" * 56,
        "Records",
        f"  Total Primary records:                 {len(records)}",
        f"  With an image link:                    {len(records) - reasons['NO_IMAGE_LINK']}",
        f"  Without an image link:                 {reasons['NO_IMAGE_LINK']}",
        f"  With a link that is not a Drive file:  {reasons['UNRECOGNISED_LINK']}",
        "",
        f"  {READY}:                           {statuses[READY]}",
        f"  {PENDING}:             {statuses[PENDING]}",
        f"    no image link:                       {reasons['NO_IMAGE_LINK']}",
        f"    link not recognised:                 {reasons['UNRECOGNISED_LINK']}",
        f"    download failed:                     {reasons[DOWNLOAD_FAILED]}",
        f"    invalid or unreadable image:         {reasons[INVALID_IMAGE]}",
        f"  {NOT_PROCESSED}:                     {statuses[NOT_PROCESSED]}",
        "",
        "Image files (some records share one file)",
        f"  Different Drive files linked:          {len(linked_ids)}",
        f"  Successful downloads:                  {files[VALID] + files[INVALID_IMAGE]}",
        f"  Failed downloads:                      {files[DOWNLOAD_FAILED]}",
        f"  Invalid or unreadable:                 {files[INVALID_IMAGE]}",
        f"  Validated and fingerprinted:           {files[VALID]}",
        f"  Not processed yet:                     {len(linked_ids) - len(used)}",
    ]
    if valid:
        widths = sorted(image["width"] for image in valid)
        heights = sorted(image["height"] for image in valid)
        small = sum(min(image["width"], image["height"]) < SMALL_IMAGE_PIXELS for image in valid)
        lines += [
            "",
            "Validated images",
            f"  File types:                            "
            + ", ".join(f"{name} {count}" for name, count in file_types.most_common()),
            f"  Width  (min / median / max):           {widths[0]} / {widths[len(widths) // 2]} / {widths[-1]}",
            f"  Height (min / median / max):           {heights[0]} / {heights[len(heights) // 2]} / {heights[-1]}",
            f"  Shorter side under {SMALL_IMAGE_PIXELS} pixels:         {small}",
            f"  Total size:                            {sum(i['file_bytes'] for i in valid) / 1e9:.2f} GB",
        ]
    lines += [
        "",
        "Duplicate hashes between different Drive files (for investigation only)",
        f"  Groups with identical files:           {len(same_file)}",
        f"  Groups with identical pixels:          {len(same_pixels)}",
        *[f"    workbook rows {', '.join(map(str, rows))}" for rows in same_pixels],
        "",
        "Different SHA-256 values do not prove that two images show different artworks.",
        "No AONs were generated.",
    ]
    return "\n".join(lines) + "\n"


# ------------------------------------------------------------------------- main

def run_images(todo, records, images, workbook_hash):
    """Process images in parallel, saving progress regularly. Returns False if stopped early."""
    failures_in_a_row = 0
    pool = ThreadPoolExecutor(max_workers=DOWNLOAD_WORKERS)
    futures = {pool.submit(process_image, drive_id): drive_id for drive_id in todo}
    try:
        for done, future in enumerate(as_completed(futures), start=1):
            result = future.result()
            images[futures[future]] = result
            failures_in_a_row = failures_in_a_row + 1 if result["status"] == DOWNLOAD_FAILED else 0
            if done % SAVE_EVERY == 0:
                save_manifest(records, images, workbook_hash)
                print(f"  {done}/{len(todo)}", flush=True)
            if failures_in_a_row >= STOP_AFTER_FAILURES_IN_A_ROW:
                print(f"Stopped: {failures_in_a_row} downloads failed in a row ({result['error']})")
                return False
        return True
    finally:
        pool.shutdown(wait=True, cancel_futures=True)
        save_manifest(records, images, workbook_hash)


def main():
    parser = argparse.ArgumentParser(description="Download and validate the Primary images (no AONs)")
    parser.add_argument("--limit", type=int, help="only process this many images, spread across the sheet")
    limit = parser.parse_args().limit

    workbook_hash = hashlib.sha256(WORKBOOK_FILE.read_bytes()).hexdigest()
    records = read_primary_records()
    images = load_images()
    drive_ids = list(dict.fromkeys(r["drive_file_id"] for r in records if r["drive_file_id"]))
    if limit and limit < len(drive_ids):
        drive_ids = [drive_ids[index * len(drive_ids) // limit] for index in range(limit)]
    todo = [drive_id for drive_id in drive_ids if not is_done(images.get(drive_id))]
    print(f"{len(records)} records, {len(drive_ids)} images selected, "
          f"{len(drive_ids) - len(todo)} already validated, {len(todo)} to process", flush=True)

    IMAGE_DIR.mkdir(parents=True, exist_ok=True)
    finished = True
    if todo:
        check_rclone()
        finished = run_images(todo, records, images, workbook_hash)
    save_manifest(records, images, workbook_hash)

    write_failures(records, images)
    report = build_report(records, images)
    REPORT_FILE.write_text(report, encoding="utf-8")
    print(f"\n{report}\nReport:   {REPORT_FILE}\nManifest: {MANIFEST_FILE}\nFailures: {FAILURES_FILE}")
    return 0 if finished else 1


if __name__ == "__main__":
    sys.exit(main())
