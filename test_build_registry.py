"""
Tests for the registry matching rules. In-memory data only: no real registry, no network.

    Run: python -m unittest test_build_registry -v
"""

import sys
import unittest
import uuid

sys.dont_write_bytecode = True

import build_registry
from build_registry import resolve_record

KEY = "untitled|painting|2020|test artist"
MISSING_IDS = [None, "", "   ", "\t\n"]


def entry(source_id, aon, fingerprint, key=KEY):
    return {
        "aon": aon,
        "source_dataset": "Discover",
        "source_id": source_id,
        "metadata_identity_key": key,
        "image_sha256": fingerprint,
    }


class SourceIdTests(unittest.TestCase):
    def test_registered_record_returns_its_original_aon(self):
        entries = [entry("id-1", "AON-1", "image-1")]
        for key, fingerprint in [(KEY, "image-1"), ("edited|key", "other"), ("", ""), (KEY, None)]:
            with self.subTest(key=key, fingerprint=fingerprint):
                result = resolve_record(entries, "Discover", "id-1", key, fingerprint)
                self.assertEqual(result, ("ALREADY_REGISTERED", "AON-1", ["AON-1"]))

    def test_same_id_in_another_dataset_is_another_record(self):
        entries = [entry("id-1", "AON-1", "image-1")]
        self.assertEqual(resolve_record(entries, "Auction", "id-1", "new|key", "x")[0], "NEW_AON")

    def test_missing_source_id_is_rejected(self):
        for source_id in MISSING_IDS:
            # Even a bad registry entry with the same missing ID must not match.
            entries = [entry(source_id, "AON-1", "image-1")]
            for key in (KEY, "new|key", ""):
                with self.subTest(source_id=source_id, key=key):
                    result = resolve_record(entries, "Discover", source_id, key, "image-1")
                    self.assertEqual(result, ("INVALID_SOURCE_ID", None, []))

    def test_missing_source_id_cannot_be_registered(self):
        for source_id in MISSING_IDS:
            with self.subTest(source_id=source_id):
                registry, by_source = {"entries": []}, {}
                with self.assertRaisesRegex(ValueError, "INVALID_SOURCE_ID"):
                    build_registry.add_entry(registry, by_source, entry(source_id, "AON-1", "image-1"))
                self.assertEqual((registry, by_source), ({"entries": []}, {}))


class MatchingTests(unittest.TestCase):
    def resolve(self, entries, fingerprint, key=KEY):
        return resolve_record(entries, "Auction", "new-id", key, fingerprint)

    def test_missing_required_metadata(self):
        self.assertEqual(self.resolve([], "image-1", key=""), ("MISSING_REQUIRED_METADATA", None, []))

    def test_new_metadata_returns_new_aon(self):
        entries = [entry("id-1", "AON-1", "image-1", key="another|key")]
        expected = str(uuid.uuid5(uuid.UUID("b50247c4-538d-4900-b3b6-4b83d24f8b95"), KEY))
        for fingerprint in ("image-1", None):
            with self.subTest(fingerprint=fingerprint):
                self.assertEqual(self.resolve(entries, fingerprint), ("NEW_AON", expected, []))

    def test_no_incoming_fingerprint_is_pending(self):
        entries = [entry("id-1", "AON-1", "image-1")]
        for fingerprint in (None, ""):
            with self.subTest(fingerprint=fingerprint):
                self.assertEqual(
                    self.resolve(entries, fingerprint), ("PENDING_INSUFFICIENT_DATA", None, ["AON-1"])
                )

    def test_match_is_pending_when_any_candidate_has_no_fingerprint(self):
        matching = entry("id-1", "AON-1", "image-1")
        for other_aon in ("AON-2", "AON-1"):
            unknown = entry("id-2", other_aon, None)
            for entries in ([matching, unknown], [unknown, matching]):
                with self.subTest(other_aon=other_aon, first=entries[0]["source_id"]):
                    status, aon, _ = self.resolve(entries, "image-1")
                    self.assertEqual((status, aon), ("PENDING_INSUFFICIENT_DATA", None))

    def test_one_matching_aon_is_reused(self):
        entries = [entry("id-1", "AON-1", "image-1"), entry("id-2", "AON-2", "image-2")]
        self.assertEqual(
            self.resolve(entries, "image-2"), ("MATCHED_EXISTING_AON", "AON-2", ["AON-1", "AON-2"])
        )

    def test_two_records_sharing_one_aon_still_match(self):
        entries = [entry("id-1", "AON-1", "image-1"), entry("id-2", "AON-1", "image-1")]
        self.assertEqual(self.resolve(entries, "image-1"), ("MATCHED_EXISTING_AON", "AON-1", ["AON-1"]))

    def test_different_fingerprint_goes_to_review(self):
        entries = [entry("id-1", "AON-1", "image-1"), entry("id-2", "AON-2", "image-2")]
        self.assertEqual(
            self.resolve(entries, "image-3"), ("PENDING_DUPLICATE_REVIEW", None, ["AON-1", "AON-2"])
        )

    def test_fingerprint_matching_two_aons_is_not_reused(self):
        entries = [entry("id-1", "AON-1", "image-1"), entry("id-2", "AON-2", "image-1")]
        self.assertEqual(
            self.resolve(entries, "image-1"), ("PENDING_DUPLICATE_REVIEW", None, ["AON-1", "AON-2"])
        )


if __name__ == "__main__":
    unittest.main()
