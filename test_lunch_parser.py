from __future__ import annotations

import datetime as dt
import unittest

from calendar_exporter import (
    build_batch_tag,
    build_event_description,
    build_event_subject,
    build_event_uid,
    build_group_tag,
    classify_lunch_match,
    extract_group_from_body,
    generate_ics_content,
    matches_delete_filter,
)
from lunch_parser import LunchSlot, _clean_menu_text, _parse_time_range


class TestLunchScheduler(unittest.TestCase):
    def test_parse_time_range_variants(self) -> None:
        self.assertEqual(_parse_time_range("11:30～12:15"), (dt.time(11, 30), dt.time(12, 15)))
        self.assertEqual(_parse_time_range("12:15~13:00"), (dt.time(12, 15), dt.time(13, 0)))
        self.assertEqual(_parse_time_range("12:45-14:00"), (dt.time(12, 45), dt.time(14, 0)))
        self.assertIsNone(_parse_time_range("休み"))

    def test_clean_menu_text(self) -> None:
        raw = ["(cid:30)(cid:26)", "ミックスフライ", "・カニクリームコロッケ・しそささみフライ", "・うずらのスコッチエッグ"]
        cleaned = _clean_menu_text(raw)
        self.assertNotIn("cid:", cleaned)
        self.assertTrue(cleaned.startswith("ミックスフライ"))
        self.assertIn("カニクリームコロッケ", cleaned)
        self.assertEqual(_clean_menu_text(["(cid:31)", "X"]), "")

    def test_ics_defaults_free_and_tags(self) -> None:
        slot = LunchSlot(
            date=dt.date(2027, 1, 5),
            start_time=dt.time(12, 15),
            end_time=dt.time(13, 0),
            group="テストグループ",
            menu="テストメニュー",
            menu_detail="・副菜A",
        )
        uid1 = build_event_uid(slot)
        uid2 = build_event_uid(slot)
        self.assertEqual(uid1, uid2)

        subj = build_event_subject(slot, "社食：{menu}")
        self.assertEqual(subj, "社食：テストメニュー")

        ics = generate_ics_content([slot], reminder_minutes=10)
        self.assertIn("BEGIN:VCALENDAR", ics)
        self.assertIn("BEGIN:VTIMEZONE", ics)
        self.assertIn("TZID:Asia/Tokyo", ics)
        self.assertIn("DTSTART;TZID=Asia/Tokyo:20270105T121500", ics)
        self.assertIn("DTEND;TZID=Asia/Tokyo:20270105T130000", ics)
        self.assertIn("TRANSP:TRANSPARENT", ics)
        self.assertIn("X-MICROSOFT-CDO-BUSYSTATUS:FREE", ics)
        self.assertIn("CATEGORIES:社食,社食-2027-01", ics)
        self.assertIn("TRIGGER:-PT10M", ics)
        self.assertIn(f"UID:{uid1}", ics)
        self.assertIn("END:VCALENDAR", ics)

        for ln in ics.split("\r\n"):
            self.assertLessEqual(len(ln.encode("utf-8")), 75)

    def test_bulk_delete_tag_and_fallback_matching(self) -> None:
        slot_a = LunchSlot(dt.date(2027, 1, 5), dt.time(12, 15), dt.time(13, 0), "グループA", "カレー")
        slot_b = LunchSlot(dt.date(2027, 1, 6), dt.time(11, 30), dt.time(12, 15), "グループB", "丼")
        slot_feb = LunchSlot(dt.date(2027, 2, 1), dt.time(12, 15), dt.time(13, 0), "グループA", "パスタ")

        body_a = build_event_description(slot_a)
        body_b = build_event_description(slot_b)
        body_feb = build_event_description(slot_feb)
        body_v1 = "メニュー：カレー\nグループ：グループA\n時間帯：12:15～13:00\n\n[ID:lunch-0123456789abcdef01234567]"
        body_normal = "通常の打ち合わせ予定"

        self.assertIn(build_batch_tag(2027, 1), body_a)
        self.assertIn(build_group_tag("グループA"), body_a)
        self.assertEqual(extract_group_from_body(body_a), "グループA")
        self.assertEqual(extract_group_from_body(body_v1), "グループA")

        self.assertTrue(matches_delete_filter(body_a, 2027, 1, group_filter=None))
        self.assertTrue(matches_delete_filter(body_b, 2027, 1, group_filter=None))
        self.assertFalse(matches_delete_filter(body_feb, 2027, 1, group_filter=None))
        self.assertFalse(matches_delete_filter(body_normal, 2027, 1, group_filter=None))

        self.assertTrue(matches_delete_filter(body_a, 2027, 1, group_filter="グループA"))
        self.assertFalse(matches_delete_filter(body_b, 2027, 1, group_filter="グループA"))

        # classify_lunch_match のフォールバック検証
        self.assertEqual(classify_lunch_match(body_a, "社食", 2027, 1), "タグ一致")
        self.assertEqual(classify_lunch_match(body_v1, "", 2027, 1, include_loose_match=True), "旧ID一致")
        self.assertIsNone(classify_lunch_match(body_v1, "", 2027, 1, include_loose_match=False))
        self.assertEqual(
            classify_lunch_match("", "社食", 2027, 1, include_loose_match=True, body_read_failed=True),
            "カテゴリ一致(本文読取不可)",
        )
        self.assertIsNone(classify_lunch_match(body_normal, "", 2027, 1, include_loose_match=True))


if __name__ == "__main__":
    unittest.main(verbosity=2)
