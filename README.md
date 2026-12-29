# AON Generator

Deterministic generation of Asign Object Numbers (AONs) from artwork metadata, with a local registry that keeps issued AONs stable.

This document is the technical handover for the project. It describes what the code does today. Work that is planned but not implemented is marked as such.

## Contents

1. [Project overview](#1-project-overview)
2. [Architecture and workflow](#2-architecture-and-workflow)
3. [AON generation methodology](#3-aon-generation-methodology)
4. [Discover implementation](#4-discover-implementation)
5. [Registry architecture](#5-registry-architecture)
6. [Primary image-processing pipeline](#6-primary-image-processing-pipeline)
7. [Installation and setup](#7-installation-and-setup)
8. [Execution commands](#8-execution-commands)
9. [Testing and validation](#9-testing-and-validation)
10. [Current project status](#10-current-project-status)
11. [Important rules and limitations](#11-important-rules-and-limitations)
12. [Repository contents and exclusions](#12-repository-contents-and-exclusions)

## 1. Project overview

An **AON (Asign Object Number)** is an identifier for an artwork. It is derived from details of the artwork itself, such as title, type, year and artist, and not from database IDs or record numbers.

**Why UUID5.** UUID version 5 hashes a fixed namespace together with a text value. The same namespace and text always give the same UUID, so an AON can be recomputed and verified at any time. No random values or timestamps are involved.

**Why a shared registry.** Metadata alone does not always separate two artworks, so an image fingerprint is sometimes added to the hashed text. Whether it is needed depends on which other records are known. If datasets were processed independently, adding a new dataset could change an AON that had already been issued. The registry prevents this by recording every issued AON permanently.

**Source datasets.** Four are intended to share the registry:

| Dataset | State in this repository |
|---|---|
| Discover | AONs generated and registered |
| Primary | Image download and validation only; no AONs |
| Auction | Not implemented |
| Inventory | Not implemented |

This is an independent implementation. It follows the identity-string layout described in the Dev staging AON report and is not a copy of the staging source code.

## 2. Architecture and workflow

The general flow is:

Source dataset → Metadata extraction → Normalisation → Identity key → UUID5 → Registry → Matching and status resolution

```mermaid
flowchart TD
    subgraph discover [Discover: implemented]
        A[batcave_objects.json] --> B[Extract and normalise metadata]
        B --> C{Required fields present?}
        C -- No --> D[MISSING_REQUIRED_METADATA, no AON]
        C -- Yes --> E[Metadata identity key]
        E --> F{Key shared by several records?}
        F -- No --> G[UUID5 of the key]
        F -- Yes --> H[UUID5 of the key plus image fingerprint]
        G --> I[discover_aon_results.xlsx]
        H --> I
        I --> J[build_registry.py copies the AONs]
        J --> K[(aon_registry.json)]
    end

    subgraph primary [Primary images: implemented, no AONs]
        P[Primary data.xlsx] --> Q[Drive file ID per record]
        Q --> R[rclone download]
        R --> S[OpenCV validation and SHA-256]
        S --> T[primary_image_manifest.json]
    end

    subgraph future [Future datasets: not connected yet]
        X[Incoming record] -.-> Y[resolve_record]
        Y -.-> Z[Status, and an AON where allowed]
    end

    K -.-> Y
    T -.-> X
```

Solid arrows are implemented. Dotted arrows are not: `resolve_record()` exists and is tested, but no script calls it for a real dataset yet.

The Primary image workflow is separate on purpose. It prepares and checks images so that they are ready when Primary metadata processing is built. It does not read or write the registry.

## 3. AON generation methodology

### 3.1 Namespace

```
b50247c4-538d-4900-b3b6-4b83d24f8b95
```

Defined as `AON_NAMESPACE` in `generate_aon.py`. It must never change: a different namespace would give every artwork a different AON. `build_registry.py` refuses to load a registry built with another namespace.

### 3.2 Metadata fields

| Field | Requirement | Discover source field |
|---|---|---|
| Title | Required | `title` |
| Type | Required | `category` |
| Creation year | Required | `year` |
| Artist name | Required | `artistName`, falling back to `artistData.name` |
| Height, width, depth | Optional | `dimensions` |
| Medium | Optional | `medium` |
| Surface | Optional | `surface` |
| Signature, inscription, shape | Optional | Not in Discover; the positions stay blank |
| Signature location, inscription text, edition number, edition size | Optional | Not in Discover; the block is never written |

The last two rows are part of the staging layout. The current code reserves the positions for signature, inscription and shape, but has **no code to fill them**, and does not write the final block at all. A dataset that has these fields needs its own key-building logic.

### 3.3 Normalisation

**Text:** Unicode NFC, trimmed, repeated whitespace collapsed, and casefolded. The character `|` becomes `/` because `|` separates the fields. Empty and missing values become an empty string. Spelling is not corrected: `Watercolor` and `Watercolour` remain different.

**Year:** a single four-digit year from 1000 to 2100. Anything else counts as missing, including ranges and circa dates.

**Dimensions:** read as height x width x depth, converted to centimetres and rounded to two decimals.

| Input | Height | Width | Depth |
|---|---|---|---|
| `14 x 20 in` | 35.56 | 50.8 | |
| `10 x 12 x 2 in` | 25.4 | 30.48 | 5.08 |
| `9 x 12 in (22.9 x 30.5 cm)` | 22.86 | 30.48 | |
| `9 x 6 in each` | `9 x 6 in each` | | |
| `12 x 12` (no unit) | `12 x 12` | | |

Sizes that cannot be read safely are not guessed. Their cleaned-up text is kept in the height position, so the difference still counts. The height-first order is an assumption, because the source does not state it.

### 3.4 Identity string

Fields are joined with `|` in a fixed order. Blocks in brackets are added only when they contain a value:

```
title|type|year|artist
    [|height_cm|width_cm]
    [|medium|surface|signature|inscription|shape|depth_cm||]
    [|photo:<image fingerprint>]
```

Example with invented data:

```
Identity string: example title|painting|2020|example artist|35.56|50.8|oil|canvas||||||
AON:             aeb0d987-9ced-562d-a726-7c5dcb92871c
```

The two empty positions at the end of the medium block come from the staging layout and must be kept, because removing them would change every AON that uses the block.

### 3.5 Conditional image fingerprinting

For Discover, records were grouped by identical metadata key:

- **Key used by one record:** the AON is made from the metadata alone.
- **Key shared by several records:** every record in the group gets `|photo:<fingerprint>` added before hashing.
- **Same metadata and same fingerprint:** the records receive the same AON.
- **Fingerprint needed but the image fails:** no AON, status `IMAGE_PROCESSING_FAILED`.

### 3.6 Image fingerprint

`fingerprint_image()` in `generate_aon.py` is used for every dataset:

1. Decode the image with OpenCV (`IMREAD_COLOR`): 8 bits per channel, three channels, EXIF rotation applied, transparency dropped.
2. Convert from BGR to RGB order.
3. Take the SHA-256 of the text `<height>x<width>:` followed by the raw pixel bytes.

**This is an exact pixel fingerprint, not a measure of visual similarity.** File name and embedded metadata have no effect, but a different crop, resolution, compression level or colour adjustment normally gives a completely different value.

- Equal fingerprints mean the decoded pixels are identical.
- Different fingerprints do **not** prove that two images show different artworks.

Decoding can also differ between OpenCV versions. Use the version listed in [section 7](#7-installation-and-setup) when comparing with existing fingerprints.

## 4. Discover implementation

**Input:** `batcave_objects.json`, a list of records.

| Result of the completed run | Records |
|---|---|
| Input records | 3,100 |
| AONs generated | 2,037 |
| Made from metadata only | 1,841 |
| Made from metadata and image fingerprint | 196 (71 groups) |
| Without an AON: required metadata missing | 1,063 |
| Image processing failures | 0 |
| Unique AONs | 2,036 |

Two records share one AON because their metadata and image pixels are both identical.

**Missing metadata.** Values are never invented. Records without a required field stay in the output with the status `MISSING_REQUIRED_METADATA` and a list of what is missing. A record can miss several fields: 889 had no usable year, 200 had no type and 30 had no artist.

**Outputs**

| File | Content |
|---|---|
| `output/discover_aon_results.xlsx` | One row per input record: source IDs, metadata, AON, metadata key, fingerprint, status and reason |
| `output/generation_summary.txt` | Totals for the run |

**These are approved, frozen results.** Do not regenerate them casually. The metadata-only AONs would come out the same from the same input, but the other 196 depend on images being downloaded again. An image that has since been replaced online would produce a different AON.

## 5. Registry architecture

The registry is a single JSON file, `output/aon_registry.json`. It currently holds the 2,037 Discover records. `build_registry.py` **copies** the AONs from the Discover workbook and never recalculates them.

### 5.1 Entry fields

| Field | Meaning |
|---|---|
| `aon` | The issued AON |
| `source_dataset`, `source_id` | Together identify the source record. For Discover, `source_id` is the MongoDB `_id` |
| `source_object_id` | The original `objectId`, for traceability |
| `title`, `artist_name`, `category`, `creation_year` | Original values, for reading only |
| `aon_identity_string` | The exact text hashed to make the AON, including the photo part if used |
| `metadata_identity_key` | The metadata part only, used to match new records |
| `image_sha256` | Image fingerprint |
| `image_fingerprint_origin` | `AON_GENERATION` or `ADDED_LATER` |
| `image_fingerprint_error` | Reason if fingerprinting failed |
| `registered_at` | UTC time of registration |

Source IDs are stored for traceability only. They are never part of the hashed text.

**Fingerprint origin**

- `AON_GENERATION` (196 entries): the fingerprint is part of the AON.
- `ADDED_LATER` (1,841 entries): the fingerprint was added for future comparison and has no effect on the AON.

### 5.2 How AONs are kept frozen

- `add_entry()` never overwrites. An identical entry is left alone; one with different values raises an error and stops the import.
- After registration, only an empty fingerprint may be filled in.
- The file is written to a temporary file and then swapped in, so an interruption cannot leave it half-written.
- A damaged registry file raises an error and is not replaced with an empty one.

Keep a backup of the registry. Once other datasets are added, it will be the only record of which AON was issued first.

### 5.3 Resolving new records

`resolve_record(entries, dataset, source_id, metadata_key, fingerprint)` returns `(status, aon, related_aons)`. It only decides: it does not change or save the registry. The checks run in this order, and the first that applies decides the result:

| Order | Condition | Status | AON returned |
|---|---|---|---|
| 1 | Source ID is `None`, empty or only whitespace | `INVALID_SOURCE_ID` | None |
| 2 | Same dataset and source ID already registered | `ALREADY_REGISTERED` | The registered AON |
| 3 | No metadata key could be built | `MISSING_REQUIRED_METADATA` | None |
| 4 | Metadata key not in the registry | `NEW_AON` | A new AON, from metadata only |
| 5 | Key found, but the new record or any matching entry has no fingerprint | `PENDING_INSUFFICIENT_DATA` | None |
| 6 | Key found, and the fingerprint matches exactly one AON | `MATCHED_EXISTING_AON` | The existing AON |
| 7 | Key found, and the fingerprint matches no AON or more than one | `PENDING_DUPLICATE_REVIEW` | None |

`related_aons` lists the AONs already registered for the same metadata, to support a review.

**Safety fixes already made**

- **Missing source IDs.** Two records without an ID could previously be taken for the same record. They are now rejected before any lookup, and `add_entry()` refuses to register them.
- **Ambiguous image matches.** An AON could previously be reused although another candidate had no fingerprint. Any missing fingerprint among the candidates now leads to `PENDING_INSUFFICIENT_DATA`.

## 6. Primary image-processing pipeline

`process_primary_images.py` downloads, validates and fingerprints the images linked in the `High Res Image` column of `Primary data.xlsx`. **It does not generate AONs and does not use the registry.**

**Access.** The images are on Google Drive and are not public. Downloads go through an rclone connection that must be named `asign_drive`. Each developer sets up their own authorised access. rclone manages the login; the script does not read or print credentials, and neither credentials nor rclone configuration belong in Git.

**Processing**

1. Read the Drive file ID from each link. Plain links and `HYPERLINK` formulas are both supported.
2. Download each different file once, even if several records link to it. Up to 12 downloads run in parallel.
3. Decode the file with OpenCV. A login page, PDF or damaged file that cannot be decoded is recorded as invalid.
4. Record the width, height, file type (from the file's first bytes), file size, file SHA-256 and image fingerprint.

**Retries.** Each download is tried up to three times. A "file not found" answer is not retried in the same run. The run stops by itself after 40 failed downloads in a row, which usually means the network or login has a problem.

**Record statuses**

| Status | Meaning |
|---|---|
| `IMAGE_READY` | Valid image, ready for later metadata processing |
| `PENDING_INSUFFICIENT_DATA` | No image link, unrecognised link, failed download or invalid image |
| `NOT_PROCESSED_YET` | Has a link, but the image has not been tried yet |

**Outputs, all in `output/`**

| File | Content |
|---|---|
| `primary_images/` | Validated images, named by Drive file ID |
| `primary_image_manifest.json` | Progress, image details and the link between records and images |
| `primary_image_failures.csv` | Failed downloads and invalid images |
| `primary_image_report.txt` | Totals, sizes, file types and identical images |

**Stopping and restarting.** Press Ctrl+C to stop. Progress is saved every 100 images and again on stopping. Run the same command to continue: validated images are skipped, and failed or invalid ones are tried again. Up to 12 images that were in progress may be downloaded again. After Ctrl+C the manifest is current, but the report and failure list are only refreshed by the next run that finishes.

**Record reference.** Primary has no permanent record ID. The manifest uses `temp_record_key`, a hash of the row's content. It survives sorting the sheet but changes when the row is edited. It is **not** a source ID and must not be used as one in the registry.

## 7. Installation and setup

Developed and tested with **Python 3.12**.

```bash
git clone <repository-url>
cd <repository-folder>

python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install opencv-python-headless==5.1.0.95 numpy==2.6.0 openpyxl==3.1.5
```

These are the versions used for the existing results. There is no `requirements.txt` yet.

**Local files.** These are not in Git and must be obtained separately:

| File | Needed for |
|---|---|
| `batcave_objects.json` | Registry build and validation; Discover generation |
| `output/discover_aon_results.xlsx` | Registry build and validation |
| `output/generation_summary.txt` | Registry build and validation |
| `output/aon_registry.json` | Registry validation and all future matching |
| `Primary data.xlsx` | Primary image processing |
| `output/primary_images/` and `output/primary_image_manifest.json` | Optional: continue the existing image progress |

Use the existing registry file instead of building a new one, so that everyone works from the same reference.

**rclone, for Primary images only.** Install [rclone](https://rclone.org/install/) (version 1.76.0 was used), then:

```bash
rclone config        # create a Google Drive connection named asign_drive
rclone listremotes   # the list must include asign_drive:
```

Sign in with an account that has access to the image files. Read-only access is enough.

## 8. Execution commands

Run all commands from the project folder with the virtual environment active.

| Task | Command |
|---|---|
| Run the unit tests | `python -m unittest test_build_registry -v` |
| Validate the registry | `python build_registry.py --validate` |
| Build the Discover registry, or re-run it safely | `python build_registry.py` |
| Test with 20 Primary images | `python process_primary_images.py --limit 20` |
| Run or continue all Primary images | `python process_primary_images.py` |

- `--validate` does not download anything or change the registry. It does rewrite `output/registry_validation.txt`.
- `--limit` selects images spread evenly across the sheet. Repeating the same command selects the same images and skips those already validated.

> **Warning:** `python generate_aon.py` overwrites `output/discover_aon_results.xlsx` and `output/generation_summary.txt` without asking. The Discover results are approved and frozen. Do not run it in a folder that contains them.

## 9. Testing and validation

### 9.1 Unit tests

`test_build_registry.py` contains 12 tests, all passing. They use in-memory data only and need no dataset, registry or network.

| Area | What is tested |
|---|---|
| Source records | A registered record always returns its original AON, even if its metadata or image changed |
| | The same ID in another dataset is a different record |
| | Missing source IDs are rejected |
| | Missing source IDs cannot be registered |
| Metadata | Missing required metadata gives no AON |
| | New metadata gives the expected UUID5 |
| Fingerprints | No incoming fingerprint: pending |
| | A match is pending when any candidate has no fingerprint |
| | One matching AON is reused |
| | Two records sharing one AON still match |
| | A different fingerprint goes to review |
| | A fingerprint matching two AONs is not reused |

The tests cover the registry rules. There are no automated tests in this repository for `generate_aon.py` or `process_primary_images.py`.

### 9.2 Registry validation

`python build_registry.py --validate` compares the registry with the Discover workbook and source file. The approved registry passes all 11 checks:

1. It has exactly 2,037 Discover entries, as in the workbook.
2. Every AON equals the workbook value.
3. Every MongoDB `_id` and `objectId` is preserved.
4. Every metadata key equals the workbook value.
5. Every stored identity string reproduces its AON through UUID5.
6. No source record is registered twice.
7. No entry that existed before the run was overwritten.
8. The original image fingerprints are preserved.
9. Fingerprints added later are not part of any AON.
10. Importing again adds and changes nothing.
11. The source JSON, workbook and summary were not modified.

The command exits with code 0 if all checks pass and 1 if any fails. Except for checks 6 and 7, the checks cover Discover data only, so they need extending when another dataset is registered.

## 10. Current project status

**Completed**

- Discover AON generation
- Shared registry, with all 2,037 Discover records
- Registry resolver safety fixes
- Resolver unit tests
- Initial Primary image access test: 20 of 20 images downloaded and validated

**In progress: Primary image download and validation**

The full run was started and then stopped on purpose. Last recorded progress, 29 December 2026:

| | Count |
|---|---|
| Different image files linked | 8,973 |
| Downloaded and validated | 2,235 |
| Remaining | 6,738 |
| Recorded download failures | 0 |
| Invalid images | 0 |
| Records without an image link | 778 of 9,757 |

These are historical figures, not a live status. The progress files are excluded from Git, so a fresh clone starts from zero unless they are shared separately.

**Pending**

- Obtain an artwork Type field for Primary. The workbook has none, and Type is required, so no Primary AON is possible yet.
- Obtain permanent source IDs for Primary.
- Complete the Primary image validation.
- Decide and document how Primary diameters are mapped. The identity layout has no diameter position.
- Implement and test Primary AON generation, only after the metadata requirements are resolved.

**Also to be decided before Primary generation**

- Whether signature and edition are part of Primary AONs. Primary has both, Discover has neither, so a Primary record that uses them will not match a Discover key.
- How to treat year ranges and circa dates, which the current year rule does not accept.

## 11. Important rules and limitations

### 11.1 Enforced by the current code

| Rule | Where |
|---|---|
| The registry copies Discover AONs and does not regenerate them | `import_discover()` |
| An existing registry entry is never overwritten | `add_entry()` |
| Missing source IDs are rejected | `resolve_record()`, `add_entry()` |
| MongoDB IDs, legacy ACNs and row numbers are never part of the identity | `build_metadata_key()` |
| No AON without all required metadata | `find_missing_fields()`, `resolve_record()` |
| Same metadata with a conflicting fingerprint never gets a second AON automatically | `resolve_record()` |
| Primary records without a valid image are marked pending | `process_primary_images.py` |

The project uses no DINOv3, DINOv2, CLIP, embeddings, Qdrant or other ML matching, and none should be added to this generator.

### 11.2 Must be enforced by a future Primary pipeline

These rules are agreed, but no code enforces them yet:

- **No Primary AON without a valid image.** `resolve_record()` does **not** check this: it returns `NEW_AON` for new metadata even without a fingerprint. The Primary pipeline must keep every record that is not `IMAGE_READY` pending before calling it.
- **No row number or `temp_record_key` as a source ID.** The code rejects blank IDs, but cannot recognise an unsuitable one.
- **Placeholder values such as `N/A` or `TBC` must be treated as missing.** The current text normalisation accepts them as real values.
- **Every new AON must be registered before the next record is resolved.** Otherwise two new records with the same metadata would both be reported as new.

### 11.3 Known limitations

- **Same artwork, different metadata.** This is not detected. A different spelling, medium or size gives a different key and a separate AON. Resolving it belongs to RK's separate duplicate-resolution workflow, as do records marked `PENDING_DUPLICATE_REVIEW`.
- **Same artwork, different photo.** The fingerprint is exact, so a new photo of the same artwork goes to review and is not matched.
- **Repeats inside a new dataset.** Discover gave every record in a repeated-metadata group its own photo-based AON. Under the registry rules, the first record gets a metadata-only AON and later ones with a different image go to review. The result therefore depends on processing order.
- **No general registration step.** `build_registry.py` imports Discover only. Registering and saving records from other datasets still has to be written.

## 12. Repository contents and exclusions

| Tracked file | Purpose |
|---|---|
| `generate_aon.py` | Normalisation, identity string, UUID5, image fingerprint and the Discover run |
| `build_registry.py` | Discover import, registry file handling, `resolve_record()` and registry validation |
| `process_primary_images.py` | Primary image download, validation, progress and reporting |
| `test_build_registry.py` | Unit tests for the registry rules |
| `README.md` | This document |
| `.gitignore` | Keeps data, results and credentials out of Git |

| Excluded from Git | Reason |
|---|---|
| Datasets and spreadsheets | Business data, not source code |
| Everything in `output/`: results, registry, reports | Contains artwork records and issued AONs; shared separately |
| Downloaded images and progress files | Large, private, and specific to one computer |
| `.env`, rclone configuration, keys and other credentials | Must never be shared through Git |
| Virtual environments and Python cache files | Recreated during installation |
| Backups, temporary and system files | Not part of the project |
