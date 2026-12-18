from __future__ import annotations

import unittest

from size_sheet_preview.extraction import (
    build_companion_sheet,
    build_extracted_sheet,
    find_boundary_row,
    find_style_number,
    find_style_numbers,
    normalize_style,
    parse_annotated_csv,
    read_compact_grid,
)


def _base_rows() -> list[tuple[int, list[str]]]:
    return [(1, ["款号", "YP639", ""]), (3, ["尺寸", "10", "20"]), (4, ["裁床要求"])]


def _build_extracted(rows=None, companion=None, extra_sheets=None):
    return build_extracted_sheet(
        alias="尺寸&工艺",
        source_name="fallback.xlsx",
        parsed_rows=_base_rows() if rows is None else rows,
        boundary_row=4,
        revision="1",
        merged_cells_count=2,
        image_count=1,
        companion=companion,
        extra_sheets=extra_sheets,
    )


class ExtractionTests(unittest.TestCase):
    def test_style_normalization_removes_filename_separator(self) -> None:
        self.assertEqual(normalize_style("HZ5078-跃志生产工艺单"), "HZ5078")

    def test_numeric_style_number_is_supported(self) -> None:
        self.assertEqual(normalize_style("2021"), "2021")
        self.assertEqual(normalize_style("2021--加色制单2026.5.25.xlsx"), "2021")

    def test_alpha_style_wins_over_leading_date(self) -> None:
        self.assertEqual(normalize_style("2025.05.16--YD403跃志生产工艺单.xlsx"), "YD403")

    def test_multiple_style_numbers_are_detected(self) -> None:
        rows = [(1, ["款号", "YSW409/YSW416/YSW418"])]
        self.assertEqual(find_style_numbers(rows, "fallback.xlsx"), ["YSW409", "YSW416", "YSW418"])
        with self.assertRaisesRegex(ValueError, "Multiple style numbers found"):
            find_style_number(rows, "fallback.xlsx")

    def test_concatenated_style_tokens_are_rejected(self) -> None:
        with self.assertRaisesRegex(ValueError, "Concatenated style token"):
            find_style_numbers([(1, ["款号", "YSW409YSW416"])], "fallback.xlsx")
        with self.assertRaisesRegex(ValueError, "Concatenated style token"):
            find_style_numbers([], "YSW409YSW416尺寸表.xlsx")

    def test_parse_annotated_csv_preserves_multiline_cell(self) -> None:
        value = '[row=1] 款号,YP639,\n[row=2] 说明,"第一行\n第二行",\n[row=3] 裁床要求,,\n'
        rows = parse_annotated_csv(value)
        self.assertEqual(rows[1], (2, ["说明", "第一行\n第二行", ""]))
        self.assertEqual(find_boundary_row(rows, "裁床要求"), 3)

    def test_build_sheet_uses_boundary_minus_one_and_keeps_blank_rows(self) -> None:
        rows = [(1, ["款号", "YP639", ""]), (3, ["尺寸", "10", "20"]), (4, ["裁床要求"])]
        extracted = build_extracted_sheet(
            alias="尺寸&工艺",
            source_name="fallback.xlsx",
            parsed_rows=rows,
            boundary_row=4,
            revision="1",
            merged_cells_count=2,
            image_count=1,
        )
        self.assertEqual(extracted.style_no, "YP639")
        self.assertEqual(extracted.copy_range, "A1:C3")
        self.assertEqual(extracted.rows[1], ["", "", ""])
        self.assertNotIn("A4", extracted.cells)


class CompanionSheetTests(unittest.TestCase):
    def test_build_companion_trims_trailing_blank_rows_and_columns(self) -> None:
        parsed = [
            (1, ["尺码", "A", "B", ""]),
            (2, ["S", "1", "2", ""]),
            (5, ["M", "3", "4", ""]),
            (6, ["", "", "", ""]),
        ]
        companion = build_companion_sheet(title="尺码表", parsed_rows=parsed)
        self.assertEqual(companion.copy_range, "A1:C5")
        self.assertEqual(
            companion.rows,
            [["尺码", "A", "B"], ["S", "1", "2"], ["", "", ""], ["", "", ""], ["M", "3", "4"]],
        )
        self.assertEqual(companion.rows[-1][-1], "4")
        self.assertTrue(companion.content_hash)

    def test_build_companion_represents_blank_tab_as_empty_compact_range(self) -> None:
        companion = build_companion_sheet(title="尺码表", parsed_rows=[(1, ["", ""])])
        self.assertEqual(companion.title, "尺码表")
        self.assertEqual(companion.copy_range, "")
        self.assertEqual(companion.rows, [])
        self.assertTrue(companion.content_hash)
        again = build_companion_sheet(title="尺码表", parsed_rows=[])
        self.assertEqual(again.content_hash, companion.content_hash)

    def test_content_hash_changes_when_companion_present_or_edited(self) -> None:
        without = _build_extracted()
        companion = build_companion_sheet(title="尺码表", parsed_rows=[(1, ["尺码", "A"])])
        with_companion = _build_extracted(companion=companion)
        edited = build_companion_sheet(title="尺码表", parsed_rows=[(1, ["尺码", "B"])])
        with_edited = _build_extracted(companion=edited)
        blank = build_companion_sheet(title="尺码表", parsed_rows=[])
        with_blank = _build_extracted(companion=blank)
        self.assertNotEqual(without.content_hash, with_companion.content_hash)
        self.assertNotEqual(with_companion.content_hash, with_edited.content_hash)
        # Even a content-free identified tab changes the hash so a companion
        # that appears (or disappears) flips the extraction hash.
        self.assertNotEqual(without.content_hash, with_blank.content_hash)
        self.assertNotEqual(with_blank.content_hash, with_companion.content_hash)
        self.assertEqual(_build_extracted().content_hash, _build_extracted().content_hash)

    def test_companion_hash_tracks_verifiable_counts_not_ids(self) -> None:
        """Preview compare relies on the extraction hash, so a companion image
        or merged-cell count change must flip it. Counts enter the hash, never
        volatile image ids."""
        parsed = [(1, ["尺码", "A"]), (2, ["胸围", "1"])]
        baseline = build_companion_sheet(
            title="尺码表", parsed_rows=parsed, merged_cells_count=2, image_count=1
        )
        same_again = build_companion_sheet(
            title="尺码表", parsed_rows=parsed, merged_cells_count=2, image_count=1
        )
        self.assertEqual(baseline.content_hash, same_again.content_hash)
        image_added = build_companion_sheet(
            title="尺码表", parsed_rows=parsed, merged_cells_count=2, image_count=2
        )
        merge_changed = build_companion_sheet(
            title="尺码表", parsed_rows=parsed, merged_cells_count=3, image_count=1
        )
        self.assertNotEqual(baseline.content_hash, image_added.content_hash)
        self.assertNotEqual(baseline.content_hash, merge_changed.content_hash)
        with_counts = _build_extracted(companion=baseline)
        with_more_images = _build_extracted(companion=image_added)
        self.assertNotEqual(with_counts.content_hash, with_more_images.content_hash)

    def test_extra_sheets_flip_hash_only_when_present(self) -> None:
        """Empty extras keep the legacy hash byte-identical; any listed extra
        tab changes it, and editing that tab's content changes it again."""
        base = _build_extracted()
        legacy = _build_extracted(extra_sheets=[])
        self.assertEqual(base.content_hash, legacy.content_hash)
        extra = build_companion_sheet(
            title="尺寸&工艺退改前",
            parsed_rows=[(1, ["尺码", "S"]), (2, ["胸围", "88"])],
            merged_cells_count=1,
            image_count=0,
        )
        with_extra = _build_extracted(extra_sheets=[extra])
        self.assertNotEqual(base.content_hash, with_extra.content_hash)
        self.assertEqual(
            _build_extracted(extra_sheets=[extra]).content_hash, with_extra.content_hash
        )
        edited = build_companion_sheet(
            title="尺寸&工艺退改前",
            parsed_rows=[(1, ["尺码", "S"]), (2, ["胸围", "90"])],
            merged_cells_count=1,
            image_count=0,
        )
        self.assertNotEqual(
            with_extra.content_hash, _build_extracted(extra_sheets=[edited]).content_hash
        )
        # Removing the extra tab returns the legacy hash exactly.
        self.assertEqual(_build_extracted(extra_sheets=[]).content_hash, base.content_hash)

    def test_extra_sheets_enter_verifiable_counts_in_hash(self) -> None:
        parsed = [(1, ["尺码", "S"])]
        baseline = build_companion_sheet(title="退改前尺寸", parsed_rows=parsed)
        more_images = build_companion_sheet(
            title="退改前尺寸(图)", parsed_rows=parsed, merged_cells_count=0, image_count=1
        )
        self.assertNotEqual(
            _build_extracted(extra_sheets=[baseline]).content_hash,
            _build_extracted(extra_sheets=[more_images]).content_hash,
        )
        self.assertNotEqual(
            _build_extracted(extra_sheets=[baseline]).content_hash,
            _build_extracted(extra_sheets=[baseline, more_images]).content_hash,
        )

    def test_duplicate_retained_titles_are_rejected(self) -> None:
        companion = build_companion_sheet(title="尺寸表", parsed_rows=[(1, ["尺码", "A"])])
        extra = build_companion_sheet(title="尺寸表", parsed_rows=[(1, ["尺码", "B"])])
        with self.assertRaisesRegex(ValueError, "share the normalized title"):
            _build_extracted(companion=companion, extra_sheets=[extra])
        duplicate_extra = build_companion_sheet(title="尺寸&工艺", parsed_rows=[(1, ["尺码", "C"])])
        with self.assertRaisesRegex(ValueError, "share the normalized title"):
            _build_extracted(extra_sheets=[duplicate_extra])

    def test_read_compact_grid_requires_explicit_annotated_csv_string(self) -> None:
        fetched: list[str] = []

        def fetch_range(a1_range: str) -> dict:
            fetched.append(a1_range)
            return {"has_more": False, "annotated_csv": ""}

        companion = read_compact_grid(
            fetch_range=fetch_range,
            title="尺码表",
            row_count=2,
            column_count=3,
            description="test companion",
        )
        self.assertEqual(fetched, ["A1:C2"])
        self.assertEqual(companion.copy_range, "")
        self.assertEqual(companion.rows, [])

        def missing_key(a1_range: str) -> dict:
            return {"has_more": False}

        with self.assertRaisesRegex(ValueError, "annotated_csv"):
            read_compact_grid(
                fetch_range=missing_key,
                title="尺码表",
                row_count=2,
                column_count=3,
                description="test companion",
            )

        def truncated(a1_range: str) -> dict:
            return {"has_more": True, "annotated_csv": ""}

        with self.assertRaisesRegex(ValueError, "truncated"):
            read_compact_grid(
                fetch_range=truncated,
                title="尺码表",
                row_count=2,
                column_count=3,
                description="test companion",
            )

    def test_read_compact_grid_rejects_nonempty_payload_without_row_records(self) -> None:
        """Only an explicit empty string is blank. Garbage, whitespace or an
        API error body must not look like an empty companion and prune it."""
        for payload in (
            "not an annotated grid",
            " ",
            "\n",
            '{"error": "invalid range"}',
            "[row=1]missing separator space",
        ):
            with self.subTest(payload=payload):
                with self.assertRaisesRegex(ValueError, "without any parsable row records"):
                    read_compact_grid(
                        fetch_range=lambda _range, value=payload: {
                            "has_more": False,
                            "annotated_csv": value,
                        },
                        title="尺码表",
                        row_count=2,
                        column_count=3,
                        description="test companion",
                    )

    def test_read_compact_grid_rejects_out_of_range_row_markers(self) -> None:
        for marker, expected in ((0, "0"), (3, "3"), (999, "999")):
            with self.subTest(marker=marker):
                with self.assertRaisesRegex(
                    ValueError, rf"unexpected absolute row marker {expected} outside 1-2"
                ):
                    read_compact_grid(
                        fetch_range=lambda _range, row=marker: {
                            "has_more": False,
                            "annotated_csv": f"[row={row}] 尺码,A\n",
                        },
                        title="尺码表",
                        row_count=2,
                        column_count=3,
                        description="test companion",
                    )

    def test_read_compact_grid_rejects_markers_outside_requested_chunk(self) -> None:
        """A marker that is valid for the tab but outside the requested A1
        range indicates a shifted/partial response and must fail closed."""
        fetched: list[str] = []

        def fetch_range(a1_range: str) -> dict:
            fetched.append(a1_range)
            return {"has_more": False, "annotated_csv": "[row=3] 尺码,A\n"}

        with self.assertRaisesRegex(
            ValueError, "unexpected absolute row marker 3 outside 1-2"
        ):
            read_compact_grid(
                fetch_range=fetch_range,
                title="尺码表",
                row_count=5,
                column_count=3,
                description="test companion",
                chunk_size=2,
            )
        self.assertEqual(fetched, ["A1:C2"])

    def test_read_compact_grid_rejects_duplicate_or_out_of_order_markers(self) -> None:
        for payload in (
            "[row=1] 尺码,A\n[row=1] 尺码,B\n",
            "[row=2] 尺码,A\n[row=1] 尺码,B\n",
        ):
            with self.subTest(payload=payload):
                with self.assertRaisesRegex(
                    ValueError, "duplicate or out-of-order absolute row marker"
                ):
                    read_compact_grid(
                        fetch_range=lambda _range, value=payload: {
                            "has_more": False,
                            "annotated_csv": value,
                        },
                        title="尺码表",
                        row_count=2,
                        column_count=3,
                        description="test companion",
                    )

    def test_read_compact_grid_keeps_sparse_rows_across_chunks(self) -> None:
        """Valid sparse chunks may omit entirely blank rows; absolute markers
        keep their original positions across chunk boundaries."""
        payloads = {
            "A1:C2": "[row=1] 尺码,A,B\n",
            "A3:C4": "[row=3] S,1,2\n",
            "A5:C5": "[row=5] M,3,4\n",
        }
        fetched: list[str] = []

        def fetch_range(a1_range: str) -> dict:
            fetched.append(a1_range)
            return {"has_more": False, "annotated_csv": payloads[a1_range]}

        companion = read_compact_grid(
            fetch_range=fetch_range,
            title="尺码表",
            row_count=5,
            column_count=3,
            description="test companion",
            chunk_size=2,
        )
        self.assertEqual(fetched, ["A1:C2", "A3:C4", "A5:C5"])
        self.assertEqual(companion.copy_range, "A1:C5")
        self.assertEqual(
            companion.rows,
            [
                ["尺码", "A", "B"],
                ["", "", ""],
                ["S", "1", "2"],
                ["", "", ""],
                ["M", "3", "4"],
            ],
        )

    def test_read_compact_grid_accepts_recorded_blank_rows_and_blank_chunks(self) -> None:
        """A recorded row of blank cells is real data, and an explicitly empty
        later chunk stays a legitimate blank page."""
        payloads = {"A1:C2": "[row=1] ,,\n[row=2] ,,\n", "A3:C4": ""}
        companion = read_compact_grid(
            fetch_range=lambda a1_range: {
                "has_more": False,
                "annotated_csv": payloads[a1_range],
            },
            title="尺码表",
            row_count=4,
            column_count=3,
            description="test companion",
            chunk_size=2,
        )
        self.assertEqual(companion.copy_range, "")
        self.assertEqual(companion.rows, [])


    def test_build_cropped_extra_excludes_boundary_and_below(self) -> None:
        parsed = [
            (1, ["款号", "AR0024S27"]),
            (5, ["样衣说明", ""]),
            (7, ["裁床要求"]),
            (11, ["", "以下为退改前工艺，仅作留档"]),
        ]
        extra = build_companion_sheet(
            title="尺寸&工艺",
            parsed_rows=parsed,
            merged_cells_count=4,
            image_count=2,
            boundary_row=7,
        )
        self.assertEqual(extra.boundary_row, 7)
        self.assertEqual(extra.copy_range, "A1:B5")
        self.assertEqual(len(extra.rows), 5)
        self.assertEqual(extra.rows[4], ["样衣说明", ""])
        # The boundary row and the retained-for-reference note below it are
        # both gone.
        self.assertNotIn("裁床要求", [cell for row in extra.rows for cell in row])
        # Whole-tab merge/image totals cannot be attributed to the cropped
        # rows, so they are neither stored nor hashed.
        self.assertEqual(extra.merged_cells_count, 0)
        self.assertEqual(extra.image_count, 0)
        self.assertEqual(
            extra.content_hash,
            build_companion_sheet(
                title="尺寸&工艺",
                parsed_rows=parsed[:2],
                boundary_row=7,
            ).content_hash,
        )

    def test_cropped_extra_hash_ignores_rows_below_boundary(self) -> None:
        above = [(1, ["尺码", "S"]), (2, ["胸围", "88"])]
        below = [(1, ["尺码", "S"]), (2, ["胸围", "88"]), (5, ["裁床要求"]), (6, ["旧备注"])]
        cropped_above = build_companion_sheet(
            title="尺寸&工艺", parsed_rows=above, boundary_row=5
        )
        cropped_below = build_companion_sheet(
            title="尺寸&工艺", parsed_rows=below, boundary_row=5
        )
        self.assertEqual(cropped_above.content_hash, cropped_below.content_hash)

    def test_read_compact_grid_crops_before_boundary_and_stops_reading(self) -> None:
        payloads = {
            "A1:C3": "[row=1] 款号,AR0024S27,\n[row=2] 尺码,S,M\n[row=3] 裁床要求,,\n",
        }
        fetched: list[str] = []

        def fetch_range(a1_range: str) -> dict:
            fetched.append(a1_range)
            return {"has_more": False, "annotated_csv": payloads[a1_range]}

        extra = read_compact_grid(
            fetch_range=fetch_range,
            title="尺寸&工艺",
            row_count=100,
            column_count=3,
            description="test extra",
            chunk_size=3,
            crop_at_boundary_label="裁床要求",
        )
        self.assertEqual(fetched, ["A1:C3"])
        self.assertEqual(extra.boundary_row, 3)
        self.assertEqual(extra.copy_range, "A1:C2")
        self.assertEqual(extra.rows, [["款号", "AR0024S27", ""], ["尺码", "S", "M"]])

    def test_read_compact_grid_crop_without_boundary_fails_closed(self) -> None:
        with self.assertRaisesRegex(ValueError, "missing from the compact grid read"):
            read_compact_grid(
                fetch_range=lambda _range: {
                    "has_more": False,
                    "annotated_csv": "[row=1] 尺码,S\n",
                },
                title="旧尺寸页",
                row_count=1,
                column_count=2,
                description="test extra",
                crop_at_boundary_label="裁床要求",
            )

    def test_read_compact_grid_crop_boundary_in_first_row_is_empty(self) -> None:
        extra = read_compact_grid(
            fetch_range=lambda _range: {
                "has_more": False,
                "annotated_csv": "[row=1] 裁床要求,\n[row=2] 内容,保留\n",
            },
            title="尺寸&工艺",
            row_count=2,
            column_count=2,
            description="test extra",
            crop_at_boundary_label="裁床要求",
        )
        self.assertEqual(extra.boundary_row, 1)
        self.assertEqual(extra.copy_range, "")
        self.assertEqual(extra.rows, [])

    def test_read_compact_grid_without_crop_keeps_legacy_hash(self) -> None:
        """The companion path must keep its exact pre-change snapshot/hash."""
        payload = "[row=1] 尺码,A\n"
        legacy = read_compact_grid(
            fetch_range=lambda _range: {"has_more": False, "annotated_csv": payload},
            title="尺码表",
            row_count=1,
            column_count=2,
            description="test companion",
            merged_cells_count=2,
            image_count=1,
        )
        direct = build_companion_sheet(
            title="尺码表",
            parsed_rows=[(1, ["尺码", "A"])],
            merged_cells_count=2,
            image_count=1,
        )
        self.assertIsNone(legacy.boundary_row)
        self.assertEqual(legacy.copy_range, direct.copy_range)
        self.assertEqual(legacy.content_hash, direct.content_hash)


if __name__ == "__main__":
    unittest.main()
