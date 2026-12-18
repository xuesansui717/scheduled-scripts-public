from __future__ import annotations

from dataclasses import asdict
from datetime import date
import unittest

from size_sheet_preview.extraction import build_companion_sheet, build_extracted_sheet
from size_sheet_preview.sheet_naming import (
    ROLE_COMPANION,
    ROLE_EXTRA,
    ROLE_PRIMARY,
    assess_sheet_naming,
    extract_content_date,
    naming_uncertainty_records,
    parse_metadata_date,
    parse_title_date,
)


def _extracted(
    *,
    alias: str,
    companion_title: str | None = None,
    extra_titles: list[str] | None = None,
    style_no: str = "AR0024S27",
    companion_index: int | None = None,
    extra_indices: list[int] | None = None,
) -> dict:
    companion = None
    if companion_title:
        companion = {"title": companion_title, "copy_range": "A1:B2", "image_count": 0}
        if companion_index is not None:
            companion["index"] = companion_index
    extras = []
    for position, title in enumerate(extra_titles or []):
        payload = {"title": title, "copy_range": "A1:B6", "boundary_row": 7}
        if extra_indices is not None:
            payload["index"] = extra_indices[position]
        extras.append(payload)
    return {
        "style_no": style_no,
        "alias": alias,
        "boundary_row": 12,
        "copy_range": "A1:P11",
        "companion": companion,
        "extra_sheets": extras,
    }


def _date_rows(*dates: tuple[str, str]) -> list[list[str]]:
    """One labelled date cell per pair: ``(label, date text)``."""
    return [[label, value] for label, value in dates]


class TitleDateParsingTests(unittest.TestCase):
    def test_supported_date_formats_normalize_to_one_date(self) -> None:
        for title in (
            "2026-12-01退改更新尺寸表",
            "尺寸表2026.12.1",
            "2025/10/15尺寸",
            "2026年12月1日退改",
            "２０２６－１２－０１尺寸表",
        ):
            with self.subTest(title=title):
                self.assertIsNotNone(parse_title_date(title))
        self.assertEqual(parse_title_date("2026-12-01退改更新尺寸表"), date(2026, 12, 1))
        self.assertEqual(parse_title_date("尺寸表2026.12.1"), date(2026, 12, 1))
        self.assertEqual(parse_title_date("2025/10/15尺寸"), date(2025, 10, 15))
        self.assertEqual(parse_title_date("2026年12月1日退改"), date(2026, 12, 1))

    def test_single_digit_month_and_day_are_supported(self) -> None:
        self.assertEqual(parse_title_date("2026.1.13"), date(2026, 1, 13))
        self.assertEqual(parse_title_date("2026年1月3日"), date(2026, 1, 3))

    def test_first_date_wins_when_title_has_several(self) -> None:
        self.assertEqual(
            parse_title_date("2026-01-05首单 2026-12-01退改更新尺寸表"),
            date(2026, 1, 5),
        )

    def test_year_month_without_day_is_not_a_title_date(self) -> None:
        self.assertIsNone(parse_title_date("2026年12月尺寸表"))
        self.assertIsNone(parse_title_date("2026-12"))

    def test_invalid_calendar_date_is_skipped(self) -> None:
        self.assertIsNone(parse_title_date("2026-02-30尺寸表"))
        self.assertEqual(
            parse_title_date("2026-02-30尺寸表 2026-03-01更新"),
            date(2026, 3, 1),
        )


class ContentDateExtractionTests(unittest.TestCase):
    def test_labelled_date_in_the_next_cell_is_used(self) -> None:
        result = extract_content_date(_date_rows(("制单日期", "2026/10/15")))
        self.assertEqual(result.page_date, date(2026, 10, 15))
        self.assertEqual(result.reason, "")
        self.assertEqual(result.raw_dates, ("2026/10/15",))

    def test_labelled_date_inside_one_cell_is_used(self) -> None:
        result = extract_content_date([["更新日期：2026年12月1日"]])
        self.assertEqual(result.page_date, date(2026, 12, 1))

    def test_label_cell_may_have_the_value_below_it(self) -> None:
        result = extract_content_date([["日期", ""], ["2026.1.13", ""]])
        self.assertEqual(result.page_date, date(2026, 1, 13))

    def test_plain_complete_date_cell_is_used(self) -> None:
        result = extract_content_date([["款号", "AR0024S27"], ["备注", "2026-10-15"]])
        self.assertEqual(result.page_date, date(2026, 10, 15))

    def test_no_date_returns_a_precise_reason(self) -> None:
        result = extract_content_date([["款号", "AR0024S27"], ["胸围", "90"]])
        self.assertIsNone(result.page_date)
        self.assertEqual(result.reason, "无任何日期")
        self.assertEqual(result.raw_dates, ())

    def test_multiple_labelled_dates_are_contradictory(self) -> None:
        result = extract_content_date(
            _date_rows(("制单日期", "2026/10/15"), ("修改日期", "2026/12/01"))
        )
        self.assertIsNone(result.page_date)
        self.assertIn("页内多处日期矛盾", result.reason)
        self.assertEqual(result.raw_dates, ("2026/10/15", "2026/12/01"))

    def test_multiple_unlabelled_dates_are_contradictory(self) -> None:
        result = extract_content_date([["2026-10-15"], ["2026-12-01"]])
        self.assertIsNone(result.page_date)
        self.assertIn("页内多处日期矛盾", result.reason)

    def test_same_date_written_twice_is_not_contradictory(self) -> None:
        result = extract_content_date(
            _date_rows(("制单日期", "2026/10/15"), ("修改日期", "2026年10月15日"))
        )
        self.assertEqual(result.page_date, date(2026, 10, 15))
        self.assertEqual(len(result.raw_dates), 2)

    def test_invalid_calendar_date_is_ignored(self) -> None:
        result = extract_content_date([["日期", "2026-02-30 2026-03-01"]])
        self.assertEqual(result.page_date, date(2026, 3, 1))


class MetadataClueParsingTests(unittest.TestCase):
    def test_epoch_seconds_and_milliseconds_use_beijing_calendar_date(self) -> None:
        # 1796082600 is 2026-11-30 23:50 UTC, i.e. already 2026-12-01 in Beijing.
        self.assertEqual(parse_metadata_date("1796082600"), date(2026, 12, 1))
        self.assertEqual(parse_metadata_date("1796082600000"), date(2026, 12, 1))

    def test_iso_text_uses_beijing_date(self) -> None:
        self.assertEqual(parse_metadata_date("2026-12-01T16:30:00+00:00"), date(2026, 12, 2))
        self.assertEqual(parse_metadata_date("2026-12-01 09:30:00"), date(2026, 12, 1))
        self.assertEqual(parse_metadata_date("2026-12-01Z"), date(2026, 12, 1))

    def test_missing_or_garbage_metadata_is_none(self) -> None:
        self.assertIsNone(parse_metadata_date(""))
        self.assertIsNone(parse_metadata_date(None))
        self.assertIsNone(parse_metadata_date("not-a-date"))


class NamingAssessmentTests(unittest.TestCase):
    def test_all_pages_dated_are_renamed_in_tab_order(self) -> None:
        extracted = _extracted(
            alias="2026-09-16退改2更新尺寸表",
            extra_titles=[
                "退改前首单尺寸，资料保留无需参考",
                "退改1-尺寸&工艺-2026.1.13",
            ],
        )
        assessment = assess_sheet_naming(
            extracted,
            page_rows={
                "退改前首单尺寸，资料保留无需参考": _date_rows(("制单日期", "2025/12/24")),
                "退改1-尺寸&工艺-2026.1.13": [["款号", "AR0024S27"]],
                "2026-09-16退改2更新尺寸表": [["款号", "AR0024S27"]],
            },
        )
        self.assertTrue(assessment.is_certain)
        assert assessment.plan is not None
        self.assertEqual(
            [page.target_title for page in assessment.plan.pages],
            ["尺寸表1.0-2025.12.24", "尺寸表2.0-2026.01.13", "尺寸表3.0-2026.09.16"],
        )
        self.assertEqual(assessment.plan.pages[-1].role, ROLE_PRIMARY)

    def test_title_date_wins_over_a_content_date(self) -> None:
        extracted = _extracted(alias="2026-12-01更新尺寸表")
        assessment = assess_sheet_naming(
            extracted,
            page_rows={"2026-12-01更新尺寸表": _date_rows(("修改日期", "2026/11/01"))},
        )
        assert assessment.plan is not None
        self.assertEqual(assessment.plan.pages[0].target_title, "尺寸表1.0-2026.12.01")
        self.assertEqual(assessment.pages[0].date_source, "title")

    def test_content_date_makes_an_undated_title_determinable(self) -> None:
        extracted = _extracted(alias="退改更新尺寸表")
        assessment = assess_sheet_naming(
            extracted,
            page_rows={"退改更新尺寸表": _date_rows(("制单日期", "2026.10.15"))},
        )
        assert assessment.plan is not None
        self.assertEqual(assessment.plan.pages[0].target_title, "尺寸表1.0-2026.10.15")
        self.assertEqual(assessment.pages[0].date_source, "content")

    def test_single_page_without_any_date_uses_modified_date(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(alias="尺寸表"),
            page_rows={"尺寸表": [["款号", "AR0024S27"]]},
            created_time="1785744240",  # 2026-08-03 in Beijing
            modified_time="1796975150",  # 2026-12-11 in Beijing
        )
        assert assessment.plan is not None
        self.assertEqual(assessment.plan.target_titles, ("尺寸表1.0-2026.12.11",))
        self.assertEqual(assessment.pages[0].date_source, "modified")

    def test_undated_extra_and_primary_use_created_and_modified_dates(self) -> None:
        extracted = _extracted(alias="尺寸表", extra_titles=["首单尺寸"])
        assessment = assess_sheet_naming(
            extracted,
            page_rows={
                "首单尺寸": [["款号", "AR0024S27"]],
                "尺寸表": [["款号", "AR0024S27"]],
            },
            created_time="1785744240",
            modified_time="1796975150",
        )
        assert assessment.plan is not None
        self.assertEqual(
            assessment.plan.target_titles,
            ("尺寸表1.0-2026.08.03", "尺寸表2.0-2026.12.11"),
        )
        self.assertEqual(
            [page.date_source for page in assessment.pages], ["created", "modified"]
        )

    def test_undated_middle_page_has_no_date(self) -> None:
        extracted = _extracted(
            alias="尺寸表", extra_titles=["首单尺寸", "退改尺寸"]
        )
        assessment = assess_sheet_naming(
            extracted,
            created_time="1785744240",
            modified_time="1796975150",
        )
        assert assessment.plan is not None
        self.assertEqual(
            assessment.plan.target_titles,
            ("尺寸表1.0-2026.08.03", "尺寸表2.0", "尺寸表3.0-2026.12.11"),
        )
        self.assertEqual(
            [page.date_source for page in assessment.pages], ["created", "", "modified"]
        )

    def test_middle_page_title_date_is_used(self) -> None:
        extracted = _extracted(
            alias="尺寸表", extra_titles=["首单尺寸", "2026-01-13退改尺寸"]
        )
        assessment = assess_sheet_naming(
            extracted,
            created_time="1785744240",
            modified_time="1796975150",
        )
        assert assessment.plan is not None
        self.assertEqual(
            assessment.plan.target_titles,
            ("尺寸表1.0-2026.08.03", "尺寸表2.0-2026.01.13", "尺寸表3.0-2026.12.11"),
        )
        self.assertEqual(assessment.pages[1].date_source, "title")

    def test_missing_metadata_still_names_pages_without_dates(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(alias="尺寸表", extra_titles=["首单尺寸"]),
            page_rows={
                "首单尺寸": [["款号", "AR0024S27"]],
                "尺寸表": [["款号", "AR0024S27"]],
            },
        )
        assert assessment.plan is not None
        self.assertEqual(
            assessment.plan.target_titles, ("尺寸表1.0", "尺寸表2.0")
        )
        self.assertEqual([page.date_source for page in assessment.pages], ["", ""])
        self.assertEqual(assessment.uncertainties, ())

    def test_content_date_contradiction_falls_back_to_the_position(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(alias="尺寸表", extra_titles=["尺寸&工艺"]),
            page_rows={
                "尺寸&工艺": _date_rows(
                    ("制单日期", "2026/10/15"), ("修改日期", "2026/12/01")
                )
            },
            created_time="1785744240",
            modified_time="1796975150",
        )
        assert assessment.plan is not None
        self.assertEqual(
            assessment.plan.target_titles,
            ("尺寸表1.0-2026.08.03", "尺寸表2.0-2026.12.11"),
        )
        self.assertIn("页内多处日期矛盾", assessment.pages[0].content_reason)
        self.assertEqual(assessment.pages[0].date_source, "created")

    def test_tab_order_and_confirmed_dates_contradict_is_uncertain(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(
                alias="2026-09-16更新尺寸表",
                extra_titles=["尺寸A", "尺寸B"],
            ),
            page_rows={
                "尺寸A": _date_rows(("日期", "2026/05/01")),
                "尺寸B": _date_rows(("日期", "2026/04/01")),
            },
        )
        self.assertIsNone(assessment.plan)
        self.assertEqual(len(assessment.uncertainties), 2)
        for issue in assessment.uncertainties:
            self.assertIn("页签顺序与确认日期先后矛盾", issue.reason)

    def test_duplicate_non_primary_dates_are_ordered_by_tabs(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(
                alias="2026-09-16退改2更新尺寸表",
                extra_titles=["尺寸&工艺", "尺码表"],
            ),
            page_rows={
                "尺寸&工艺": _date_rows(("制单日期", "2026/01/13")),
                "尺码表": _date_rows(("日期", "2026.1.13")),
            },
        )
        assert assessment.plan is not None
        self.assertEqual(
            assessment.plan.target_titles,
            (
                "尺寸表1.0-2026.01.13",
                "尺寸表2.0-2026.01.13",
                "尺寸表3.0-2026.09.16",
            ),
        )

    def test_non_primary_date_after_the_primary_date_is_uncertain(self) -> None:
        extracted = _extracted(
            alias="2026-09-16退改2更新尺寸表",
            extra_titles=["尺寸&工艺"],
        )
        assessment = assess_sheet_naming(
            extracted,
            page_rows={"尺寸&工艺": _date_rows(("制单日期", "2026/10/01"))},
        )
        self.assertIsNone(assessment.plan)
        self.assertIn("晚于主表确认日期", assessment.uncertainties[0].reason)

    def test_middle_date_after_primary_modified_fallback_is_uncertain(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(
                alias="尺寸表",
                extra_titles=["首单尺寸", "2026-07-01退改尺寸"],
            ),
            created_time="1785744240",  # 2026-08-03
            modified_time="2026-06-01",
        )
        self.assertIsNone(assessment.plan)
        self.assertEqual(len(assessment.uncertainties), 1)
        self.assertEqual(
            assessment.uncertainties[0].page.source_title, "2026-07-01退改尺寸"
        )
        self.assertIn("主表修改日期兜底值", assessment.uncertainties[0].reason)

    def test_primary_sharing_a_date_with_a_non_primary_page_is_ordered_last(self) -> None:
        extracted = _extracted(
            alias="2026-12/01更新尺寸表".replace("/", "-"),
            companion_title="尺码表",
        )
        assessment = assess_sheet_naming(
            extracted,
            page_rows={"尺码表": _date_rows(("日期", "2026/12/01"))},
        )
        assert assessment.plan is not None
        self.assertEqual(
            [page.target_title for page in assessment.plan.pages],
            ["尺寸表1.0-2026.12.01", "尺寸表2.0-2026.12.01"],
        )
        self.assertEqual(assessment.plan.pages[-1].role, ROLE_PRIMARY)

    def test_target_titles_never_contain_a_slash(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(alias="2026-12-01退改更新尺寸表", companion_title="尺码表"),
            page_rows={"尺码表": _date_rows(("日期", "2026.11.24"))},
        )
        assert assessment.plan is not None
        self.assertEqual(
            assessment.plan.target_titles,
            ("尺寸表1.0-2026.11.24", "尺寸表2.0-2026.12.01"),
        )
        for title in assessment.plan.target_titles:
            self.assertNotIn("/", title)

    def test_single_page_with_title_date_still_uses_version_one(self) -> None:
        assessment = assess_sheet_naming(_extracted(alias="尺寸表2026.1.13"))
        assert assessment.plan is not None
        self.assertEqual(assessment.plan.target_titles, ("尺寸表1.0-2026.01.13",))

    def test_assessment_does_not_mutate_the_extracted_payload(self) -> None:
        extracted = _extracted(
            alias="2026-12-01更新尺寸表",
            extra_titles=["尺寸&工艺"],
        )
        before = dict(extracted)
        assess_sheet_naming(
            extracted,
            page_rows={"尺寸&工艺": _date_rows(("日期", "2026/01/05"))},
        )
        self.assertEqual(extracted, before)


class UncertaintyRecordTests(unittest.TestCase):
    def test_record_fields_and_clues_are_stable(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(
                alias="2026-01-01更新尺寸表",
                extra_titles=["尺寸&工艺"],
                style_no="AR0024S27",
            ),
            page_rows={"尺寸&工艺": _date_rows(("制单日期", "2026/02/01"))},
        )
        records = naming_uncertainty_records(
            assessment,
            source_token="source-token",
            created_time="1785744240",  # 2026-08-03 in Beijing
            modified_time="1796975150",  # 2026-12-11 in Beijing
        )
        self.assertEqual(len(records), 1)
        record = records[0]
        self.assertEqual(
            set(record),
            {
                "style_no",
                "source_token",
                "source_sheet",
                "role",
                "uncertainty_reason",
                "clues",
                "suggestion",
                "status",
            },
        )
        self.assertEqual(record["style_no"], "AR0024S27")
        self.assertEqual(record["source_token"], "source-token")
        self.assertEqual(record["source_sheet"], "尺寸&工艺")
        self.assertEqual(record["role"], "额外页")
        self.assertEqual(record["status"], "待确认")
        self.assertEqual(
            set(record["clues"]),
            {
                "sheet_title",
                "content_dates",
                "source_created_date",
                "source_modified_date",
            },
        )
        self.assertEqual(record["clues"]["sheet_title"], "尺寸&工艺")
        self.assertEqual(record["clues"]["content_dates"], ["2026/02/01"])
        self.assertEqual(record["clues"]["source_created_date"], "2026/08/03")
        self.assertEqual(record["clues"]["source_modified_date"], "2026/12/11")
        self.assertIn("晚于主表确认日期", record["uncertainty_reason"])
        self.assertIn("晚于主表", record["suggestion"])

    def test_tab_order_contradiction_records_include_dates(self) -> None:
        assessment = assess_sheet_naming(
            _extracted(
                alias="2026-09-16更新尺寸表",
                extra_titles=["尺寸A", "尺寸B"],
            ),
            page_rows={
                "尺寸A": _date_rows(("日期", "2026/05/01")),
                "尺寸B": _date_rows(("日期", "2026/04/01")),
            },
        )
        records = naming_uncertainty_records(assessment, source_token="src")
        self.assertEqual(len(records), 2)
        self.assertIn("页签顺序与确认日期先后矛盾", records[0]["uncertainty_reason"])
        self.assertEqual(records[0]["clues"]["content_dates"], ["2026/05/01"])
        self.assertEqual(records[1]["clues"]["content_dates"], ["2026/04/01"])
        self.assertIn("版本顺序", records[0]["suggestion"])


class NamingDoesNotChangeExtractionHashTests(unittest.TestCase):
    def test_plan_derivation_leaves_the_extraction_hash_untouched(self) -> None:
        def build() -> object:
            companion = build_companion_sheet(
                title="尺码表",
                parsed_rows=[(1, ["尺码", "S"]), (2, ["胸围", "90"])],
            )
            extra = build_companion_sheet(
                title="尺寸&工艺",
                parsed_rows=[(1, ["款号", "AR0024S27"]), (2, ["胸围", "100"])],
                boundary_row=3,
            )
            return build_extracted_sheet(
                alias="2026-12-01退改更新尺寸表",
                source_name="AR0024S27",
                parsed_rows=[(1, ["款号", "AR0024S27"]), (2, ["胸围", "98"]), (3, ["裁床要求"])],
                boundary_row=3,
                revision="9",
                merged_cells_count=0,
                image_count=0,
                companion=companion,
                extra_sheets=[extra],
            )

        without_plan = build()
        payload = asdict(without_plan)
        assessment = assess_sheet_naming(
            payload,
            page_rows={
                "尺码表": _date_rows(("日期", "2026/12/01")),
                "尺寸&工艺": _date_rows(("制单日期", "2026/08/03")),
            },
        )
        self.assertTrue(assessment.is_certain)
        rebuilt = build()
        self.assertEqual(without_plan.content_hash, rebuilt.content_hash)
        # The assessment never mutates the extracted payload that carries the hash.
        self.assertEqual(payload["alias"], "2026-12-01退改更新尺寸表")
        self.assertEqual(
            [sheet["title"] for sheet in payload["extra_sheets"]], ["尺寸&工艺"]
        )


if __name__ == "__main__":
    unittest.main()
