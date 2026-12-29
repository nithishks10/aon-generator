"""
Shared local AON registry. This phase imports Discover only.

    Build / re-run : python build_registry.py
    Validate only  : python build_registry.py --validate   (no downloads, registry not written)

The Discover AONs are COPIED from output/discover_aon_results.xlsx, never regenerated.
Re-running is safe: registered entries are kept, and only missing supplementary
fingerprints (images that failed last time) are tried again.

Two fields must not be confused:
    aon_identity_string    the exact text hashed by UUID5 to make the AON (frozen)
    metadata_identity_key  the metadata part only, used to match future records

An image fingerprint is part of the AON only when image_fingerprint_origin is
AON_GENERATION. With ADDED_LATER it is supplementary, for comparison only.
"""

import hashlib
import json
import os
import sys
import uuid
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone

sys.dont_write_bytecode = True  # keep the project folder free of __pycache__

import cv2
from openpyxl import load_workbook

import generate_aon as generator

REGISTRY_FILE = generator.OUTPUT_DIR / "aon_registry.json"
VALIDATION_FILE = generator.OUTPUT_DIR / "registry_validation.txt"
SOURCE_FILES = [generator.INPUT_FILE, generator.EXCEL_FILE, generator.SUMMARY_FILE]

DISCOVER = "Discover"
EXPECTED_DISCOVER_ENTRIES = 2037  # the approved Discover result

ORIGIN_AON = "AON_GENERATION"
ORIGIN_LATER = "ADDED_LATER"

# The only fields that may ever change after registration (from empty to filled).
FINGERPRINT_FIELDS = {"image_sha256", "image_fingerprint_origin", "image_fingerprint_error"}

IMAGE_WORKERS = 8


# ---------------------------------------------------------------- registry file

def load_registry():
    """Read the registry, or start an empty one. A damaged file raises an error."""
    if not REGISTRY_FILE.exists():
        return {
            "registry_version": 1,
            "aon_namespace": str(generator.AON_NAMESPACE),
            "image_fingerprint_method": f"SHA-256 of decoded RGB pixels, OpenCV {cv2.__version__}",
            "entries": [],
        }
    registry = json.loads(REGISTRY_FILE.read_text(encoding="utf-8"))
    if registry["aon_namespace"] != str(generator.AON_NAMESPACE):
        raise ValueError("The registry was built with a different UUID5 namespace")
    return registry


def save_registry(registry):
    """Write to a temporary file first, so an interruption cannot damage the registry."""
    temporary = REGISTRY_FILE.with_suffix(".tmp")
    temporary.write_text(json.dumps(registry, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(temporary, REGISTRY_FILE)


def source_key(entry):
    return entry["source_dataset"], entry["source_id"]


def is_valid_source_id(source_id):
    """False for None, empty or whitespace-only. IDs are never made up from row numbers."""
    return source_id is not None and str(source_id).strip() != ""


def frozen_fields(entry):
    """Everything except the supplementary fingerprint fields and the timestamp."""
    ignored = FINGERPRINT_FIELDS | {"registered_at"}
    return {name: value for name, value in entry.items() if name not in ignored}


def add_entry(registry, by_source, entry):
    """Add an entry. Returns False if already registered; never overwrites."""
    if not is_valid_source_id(entry["source_id"]):
        raise ValueError(f"INVALID_SOURCE_ID: {entry['source_dataset']} entry has no source ID")
    existing = by_source.get(source_key(entry))
    if existing is None:
        registry["entries"].append(entry)
        by_source[source_key(entry)] = entry
        return True
    if frozen_fields(existing) != frozen_fields(entry):
        raise ValueError(f"{source_key(entry)} is already registered with different values")
    return False


# -------------------------------------------------------------- Discover import

def read_discover_results():
    """Return the Excel rows that have an AON, as dictionaries keyed by header."""
    workbook = load_workbook(generator.EXCEL_FILE, read_only=True)
    rows = workbook.active.iter_rows(values_only=True)
    header = next(rows)
    results = [dict(zip(header, row)) for row in rows]
    workbook.close()
    return [row for row in results if row["Generated AON"]]


def make_discover_entry(row, record, registered_at):
    """AON, key and fingerprint come from the workbook; descriptive fields from the JSON."""
    metadata_key = row["Metadata Identity Key"]
    fingerprint = row["Image SHA-256 Fingerprint"]
    return {
        "aon": row["Generated AON"],
        "source_dataset": DISCOVER,
        "source_id": row["MongoDB _id"],
        "source_object_id": row["Object ID"],
        "title": record["title"],
        "artist_name": generator.get_artist_name(record),
        "category": record["category"],
        "creation_year": record["year"],
        "aon_identity_string": f"{metadata_key}|photo:{fingerprint}" if fingerprint else metadata_key,
        "metadata_identity_key": metadata_key,
        "image_sha256": fingerprint,
        "image_fingerprint_origin": ORIGIN_AON if fingerprint else None,
        "image_fingerprint_error": None,
        "registered_at": registered_at,
    }


def import_discover(registry, rows, records_by_id):
    """Register every Discover AON not registered yet. Returns the number added."""
    registered_at = datetime.now(timezone.utc).isoformat(timespec="seconds")
    by_source = {source_key(entry): entry for entry in registry["entries"]}
    added = 0
    for row in rows:
        entry = make_discover_entry(row, records_by_id[row["MongoDB _id"]], registered_at)
        added += add_entry(registry, by_source, entry)
    return added


def add_supplementary_fingerprints(registry, records_by_id):
    """Fill in missing Discover fingerprints. The AON is not touched, even on failure."""
    todo = [
        entry for entry in registry["entries"]
        if entry["source_dataset"] == DISCOVER and not entry["image_sha256"]
    ]
    print(f"Adding supplementary fingerprints for {len(todo)} records...")
    urls = [records_by_id[entry["source_id"]].get("featuredImage") for entry in todo]
    with ThreadPoolExecutor(max_workers=IMAGE_WORKERS) as pool:
        for done, (entry, (fingerprint, error)) in enumerate(
            zip(todo, pool.map(generator.process_image, urls)), start=1
        ):
            entry["image_sha256"] = fingerprint or None
            entry["image_fingerprint_origin"] = ORIGIN_LATER if fingerprint else None
            entry["image_fingerprint_error"] = error or None
            if done % 250 == 0:
                print(f"  {done}/{len(todo)}", flush=True)


# ------------------------------------------------- rules for future records

def resolve_record(entries, dataset, source_id, metadata_key, fingerprint):
    """
    Decide what to do with an incoming record. Returns (status, aon, related_aons)
    and changes nothing. Not used by the Discover import.

            INVALID_SOURCE_ID         source ID is None, empty or whitespace
    Case A  ALREADY_REGISTERED        same dataset and source ID: its AON, always
            MISSING_REQUIRED_METADATA no metadata key could be built
    Case D  NEW_AON                   new metadata: a new UUID5 AON
            PENDING_INSUFFICIENT_DATA same metadata, but the incoming record or ANY
                                      registered candidate has no fingerprint
    Case B  MATCHED_EXISTING_AON      same metadata, image matches exactly one AON
    Case C  PENDING_DUPLICATE_REVIEW  same metadata, image matches no AON, or more
                                      than one AON: no AON is chosen, for RK

    The source ID is checked before the Case A lookup, so a missing ID can never
    match a registered record.

    Case E (same artwork, different metadata) cannot be seen here: it comes out as
    NEW_AON and is left to RK's duplicate-resolution workflow.
    """
    if not is_valid_source_id(source_id):
        return "INVALID_SOURCE_ID", None, []

    for entry in entries:
        if source_key(entry) == (dataset, source_id):
            return "ALREADY_REGISTERED", entry["aon"], [entry["aon"]]

    if not metadata_key:
        return "MISSING_REQUIRED_METADATA", None, []

    matches = [entry for entry in entries if entry["metadata_identity_key"] == metadata_key]
    if not matches:
        return "NEW_AON", generator.generate_aon(metadata_key), []

    related = sorted({entry["aon"] for entry in matches})
    if not fingerprint or any(not entry["image_sha256"] for entry in matches):
        return "PENDING_INSUFFICIENT_DATA", None, related

    same_image = {entry["aon"] for entry in matches if entry["image_sha256"] == fingerprint}
    if len(same_image) == 1:
        return "MATCHED_EXISTING_AON", same_image.pop(), related
    return "PENDING_DUPLICATE_REVIEW", None, related


# ------------------------------------------------------------------- validation

def hash_files(paths):
    return {path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in paths}


def only_fingerprints_filled(before, after):
    """True if an entry is unchanged, apart from an empty fingerprint being filled."""
    if before["image_sha256"]:
        return before == after
    return (
        frozen_fields(before) == frozen_fields(after)
        and before["registered_at"] == after["registered_at"]
    )


def validate(rows, records_by_id, entries_before, source_hashes):
    """Check the saved registry against the workbook. Returns (report text, all passed)."""
    registry = load_registry()  # what is really on disk
    entries = [entry for entry in registry["entries"] if entry["source_dataset"] == DISCOVER]
    by_source = {source_key(entry): entry for entry in registry["entries"]}
    pairs = [(row, by_source.get((DISCOVER, row["MongoDB _id"]), {})) for row in rows]
    original = [(row, entry) for row, entry in pairs if row["Image SHA-256 Fingerprint"]]
    metadata_only = [entry for row, entry in pairs if not row["Image SHA-256 Fingerprint"]]

    second_import = json.loads(json.dumps(registry))
    added_again = import_discover(second_import, rows, records_by_id)

    checks = [
        (f"Exactly {EXPECTED_DISCOVER_ENTRIES} Discover entries, as in the workbook",
         len(entries) == len(rows) == EXPECTED_DISCOVER_ENTRIES),
        ("Every AON equals the original workbook value",
         all(entry.get("aon") == row["Generated AON"] for row, entry in pairs)),
        ("Every MongoDB _id and objectId is preserved",
         all(
             entry.get("source_object_id") == row["Object ID"]
             == records_by_id[row["MongoDB _id"]]["objectId"]
             for row, entry in pairs
         )),
        ("Every metadata identity key equals the original workbook value",
         all(entry.get("metadata_identity_key") == row["Metadata Identity Key"] for row, entry in pairs)),
        ("Every stored identity string still explains its AON (UUID5 proof)",
         all(
             str(uuid.uuid5(generator.AON_NAMESPACE, entry["aon_identity_string"])) == entry["aon"]
             for entry in entries
         )),
        ("No source record is registered twice", len(by_source) == len(registry["entries"])),
        ("No entry that existed before this run was overwritten",
         all(only_fingerprints_filled(old, by_source.get(source_key(old), {})) for old in entries_before)),
        ("Original image fingerprints are preserved",
         all(
             entry.get("image_sha256") == row["Image SHA-256 Fingerprint"]
             and entry["image_fingerprint_origin"] == ORIGIN_AON
             for row, entry in original
         )),
        ("Supplementary fingerprints are not part of any AON",
         all(
             entry.get("image_fingerprint_origin") != ORIGIN_AON
             and entry.get("aon_identity_string") == entry.get("metadata_identity_key")
             for entry in metadata_only
         )),
        ("Importing again adds and changes nothing", added_again == 0 and second_import == registry),
        ("Source JSON, workbook and summary were not modified", hash_files(SOURCE_FILES) == source_hashes),
    ]

    passed = all(result for _, result in checks)
    origins = Counter(entry["image_fingerprint_origin"] for entry in entries)
    failures = [entry for entry in entries if entry["image_fingerprint_error"]]
    lines = [
        "AON REGISTRY VALIDATION - DISCOVER",
        "=" * 50,
        f"Registry entries:                       {len(entries)}",
        f"Unique AONs:                            {len({entry['aon'] for entry in entries})}",
        f"Unique source IDs:                      {len({entry['source_id'] for entry in entries})}",
        f"Fingerprints used in the AON:           {origins[ORIGIN_AON]}",
        f"Supplementary fingerprints added later: {origins[ORIGIN_LATER]}",
        f"Image processing failures:              {len(failures)}",
        f"Entries still without a fingerprint:    {origins[None]}",
        "",
        "Checks",
        *[f"  [{'PASS' if result else 'FAIL'}] {name}" for name, result in checks],
        "",
        f"Overall: {'PASSED' if passed else 'FAILED'}",
    ]
    if failures:
        lines += ["", "Image failures (AON kept, tried again on the next run)"]
        lines += [
            f"  {entry['source_id']}  {entry['title']}: {entry['image_fingerprint_error']}"
            for entry in failures
        ]
    return "\n".join(lines) + "\n", passed


# ------------------------------------------------------------------------- main

def main():
    validate_only = sys.argv[1:] == ["--validate"]
    if sys.argv[1:] and not validate_only:
        sys.exit("Usage: python build_registry.py [--validate]")
    if validate_only and not REGISTRY_FILE.exists():
        sys.exit("There is no registry yet. Run: python build_registry.py")

    source_hashes = hash_files(SOURCE_FILES)
    rows = read_discover_results()
    records_by_id = {record["_id"]: record for record in generator.load_records(generator.INPUT_FILE)}
    registry = load_registry()
    entries_before = json.loads(json.dumps(registry["entries"]))

    if not validate_only:
        added = import_discover(registry, rows, records_by_id)
        print(f"Imported {added} new entries, {len(entries_before)} were already registered")
        save_registry(registry)  # the AONs are safe before any image is downloaded
        add_supplementary_fingerprints(registry, records_by_id)
        save_registry(registry)

    report, passed = validate(rows, records_by_id, entries_before, source_hashes)
    VALIDATION_FILE.write_text(report, encoding="utf-8")
    print(f"\n{report}\nRegistry:   {REGISTRY_FILE}\nValidation: {VALIDATION_FILE}")
    return 0 if passed else 1


if __name__ == "__main__":
    sys.exit(main())
