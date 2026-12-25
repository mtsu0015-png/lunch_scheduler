from __future__ import annotations

import calendar
import datetime as dt
import hashlib
import re
from dataclasses import dataclass
from typing import List, Optional, Tuple

from lunch_parser import LunchSlot

# RFC 5545 準拠: 日本標準時 (Asia/Tokyo, 夏時間なし)
_VTIMEZONE_TOKYO = [
    "BEGIN:VTIMEZONE",
    "TZID:Asia/Tokyo",
    "BEGIN:STANDARD",
    "DTSTART:19700101T000000",
    "TZOFFSETFROM:+0900",
    "TZOFFSETTO:+0900",
    "TZNAME:JST",
    "END:STANDARD",
    "END:VTIMEZONE",
]

_GROUP_TAG_RE = re.compile(r"\[Group:([^\]]+)\]")
_BATCH_PREFIX = "LunchScheduler"
_CATEGORY_BASE = "社食"


@dataclass
class OutlookEventRecord:
    entry_id: str
    store_id: str
    start_str: str
    end_str: str
    group: str
    subject: str
    body: str


def build_batch_tag(year: int, month: int) -> str:
    """一括削除・検索用の年月タグ"""
    return f"[{_BATCH_PREFIX}:{year:04d}-{month:02d}]"


def build_group_tag(group: str) -> str:
    return f"[Group:{group}]"


def build_event_uid(slot: LunchSlot) -> str:
    """同じ月の再登録・再インポートで重複を防ぎやすい固定 UID"""
    seed = f"{slot.date.isoformat()}|{slot.start_time.isoformat()}|{slot.end_time.isoformat()}|{slot.group}"
    digest = hashlib.sha256(seed.encode("utf-8")).hexdigest()[:24]
    return f"lunch-{digest}@local.scheduler"


def build_uid_tag(slot: LunchSlot) -> str:
    return f"[ID:{build_event_uid(slot)}]"


def extract_group_from_body(body: str) -> str:
    m = _GROUP_TAG_RE.search(body or "")
    return m.group(1).strip() if m else "不明"


def matches_delete_filter(
    body: str,
    year: int,
    month: int,
    group_filter: Optional[str] = None,
) -> bool:
    """指定された年月（および任意グループ）の本ツール登録予定かどうか判定する"""
    text = body or ""
    batch_tag = build_batch_tag(year, month)
    if batch_tag not in text:
        return False
    if group_filter and group_filter.strip():
        return build_group_tag(group_filter.strip()) in text
    return True


def _escape_ics_text(text: str) -> str:
    return (
        (text or "")
        .replace("\\", "\\\\")
        .replace(";", r"\;")
        .replace(",", r"\,")
        .replace("\r\n", r"\n")
        .replace("\n", r"\n")
        .replace("\r", r"\n")
    )


def _fold_ics_line(line: str, limit: int = 75) -> str:
    """RFC 5545 の 75 オクテット折り返し（UTF-8 文字境界を壊さない）"""
    raw = line.encode("utf-8")
    if len(raw) <= limit:
        return line
    chunks: List[str] = []
    cur = bytearray()
    for ch in line:
        ch_b = ch.encode("utf-8")
        max_len = limit if not chunks else limit - 1
        if len(cur) + len(ch_b) > max_len and cur:
            chunks.append(cur.decode("utf-8"))
            cur = bytearray(ch_b)
        else:
            cur.extend(ch_b)
    if cur:
        chunks.append(cur.decode("utf-8"))
    return "\r\n ".join(chunks)


def build_event_subject(slot: LunchSlot, title_template: str) -> str:
    tpl = (title_template or "社食：{menu}").strip()
    try:
        return tpl.format(
            menu=slot.menu,
            group=slot.group,
            time=slot.time_range_str,
            date=slot.date.strftime("%m/%d"),
        )
    except Exception:
        return f"社食：{slot.menu}"


def build_event_description(
    slot: LunchSlot,
    extra_note: str = "",
    include_tags: bool = True,
) -> str:
    lines = [f"メニュー：{slot.menu}"]
    if slot.menu_detail:
        lines.append(slot.menu_detail)
    lines.append(f"グループ：{slot.group}")
    lines.append(f"時間帯：{slot.time_range_str}")
    if extra_note.strip():
        lines.append("")
        lines.append(extra_note.strip())
    if include_tags:
        lines.append("")
        lines.append(build_batch_tag(slot.date.year, slot.date.month))
        lines.append(build_group_tag(slot.group))
        lines.append(build_uid_tag(slot))
    return "\n".join(lines)


def generate_ics_content(
    slots: List[LunchSlot],
    title_template: str = "社食：{menu}",
    cal_name: str = "社食スケジュール",
    reminder_minutes: Optional[int] = 10,
    show_as_free: bool = True,  # 既定値：空き時間
    location: str = "",
    extra_note: str = "※リアルタイムでの状況確認は、Teamsでご確認ください。",
) -> str:
    now_utc = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines: List[str] = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//LunchScheduler//JP",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        f"X-WR-CALNAME:{_escape_ics_text(cal_name)}",
        "X-WR-TIMEZONE:Asia/Tokyo",
    ]
    lines.extend(_VTIMEZONE_TOKYO)

    transp = "TRANSPARENT" if show_as_free else "OPAQUE"
    ms_busy = "FREE" if show_as_free else "BUSY"

    for slot in slots:
        subject = build_event_subject(slot, title_template)
        description = build_event_description(slot, extra_note=extra_note, include_tags=True)
        dt_start = slot.start_dt.strftime("%Y%m%dT%H%M%S")
        dt_end = slot.end_dt.strftime("%Y%m%dT%H%M%S")
        uid = build_event_uid(slot)
        month_cat = f"{_CATEGORY_BASE}-{slot.date.year:04d}-{slot.date.month:02d}"

        lines.extend([
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{now_utc}",
            f"DTSTART;TZID=Asia/Tokyo:{dt_start}",
            f"DTEND;TZID=Asia/Tokyo:{dt_end}",
            f"SUMMARY:{_escape_ics_text(subject)}",
            f"DESCRIPTION:{_escape_ics_text(description)}",
            f"CATEGORIES:{_escape_ics_text(_CATEGORY_BASE)},{_escape_ics_text(month_cat)}",
        ])
        if location.strip():
            lines.append(f"LOCATION:{_escape_ics_text(location.strip())}")
        lines.extend([
            f"TRANSP:{transp}",
            f"X-MICROSOFT-CDO-BUSYSTATUS:{ms_busy}",
            "STATUS:CONFIRMED",
        ])
        if reminder_minutes is not None and reminder_minutes >= 0:
            lines.extend([
                "BEGIN:VALARM",
                f"TRIGGER:-PT{int(reminder_minutes)}M",
                "ACTION:DISPLAY",
                f"DESCRIPTION:{_escape_ics_text(subject)}",
                "END:VALARM",
            ])
        lines.append("END:VEVENT")

    lines.append("END:VCALENDAR")
    folded = [_fold_ics_line(ln) for ln in lines]
    return "\r\n".join(folded) + "\r\n"


def save_ics_file(
    output_path: str,
    slots: List[LunchSlot],
    title_template: str = "社食：{menu}",
    cal_name: str = "社食スケジュール",
    reminder_minutes: Optional[int] = 10,
    show_as_free: bool = True,
    location: str = "",
    extra_note: str = "※リアルタイムでの状況確認は、Teamsでご確認ください。",
) -> str:
    content = generate_ics_content(
        slots=slots,
        title_template=title_template,
        cal_name=cal_name,
        reminder_minutes=reminder_minutes,
        show_as_free=show_as_free,
        location=location,
        extra_note=extra_note,
    )
    with open(output_path, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    return output_path


def _connect_classic_outlook():
    """クラシック版 Outlook for Windows（COM API）へ接続する"""
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "クラシック版 Outlook 連携モジュール（pywin32）が利用できません。"
        ) from exc

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        calendar_folder = namespace.GetDefaultFolder(9)  # olFolderCalendar = 9
        return outlook, namespace, calendar_folder
    except Exception as exc:
        raise RuntimeError(
            "クラシック版 Outlook に接続できませんでした。\n"
            "「新しい Outlook for Windows」や Web 版では直接操作に非対応のため、"
            ".ics ファイル経由での登録をご利用ください。"
        ) from exc


def _iter_calendar_items_for_month(calendar_folder, year: int, month: int):
    """
    ロケールに依存せず対象月の予定（非定期 Appointment）を走査する。
    Items.Sort("[Start]", True) で降順に走査し、対象月より2か月以上古くなったら打ち切る。
    """
    last_day = calendar.monthrange(year, month)[1]
    min_date = dt.date(year, month, 1) - dt.timedelta(days=2)
    max_date = dt.date(year, month, last_day) + dt.timedelta(days=2)

    items = calendar_folder.Items
    items.IncludeRecurrences = False
    try:
        items.Sort("[Start]", True)
    except Exception:
        pass

    count = getattr(items, "Count", 0)
    for idx in range(1, count + 1):
        try:
            item = items.Item(idx)
            # 26 = olAppointment
            if getattr(item, "Class", None) != 26:
                continue
            st_dt = getattr(item, "Start", None)
            if st_dt is None:
                continue
            item_date = dt.date(st_dt.year, st_dt.month, st_dt.day)
            if item_date > max_date:
                continue
            if item_date < min_date:
                # 降順ソート済みのためこれ以上古いものは打ち切り
                break
            if st_dt.year == year and st_dt.month == month:
                yield item
        except Exception:
            continue


def register_to_classic_outlook(
    slots: List[LunchSlot],
    title_template: str = "社食：{menu}",
    reminder_minutes: Optional[int] = 10,
    show_as_free: bool = True,  # 既定値：空き時間 (olFree = 0)
    location: str = "",
    extra_note: str = "※リアルタイムでの状況確認は、Teamsでご確認ください。",
    category: str = _CATEGORY_BASE,
) -> Tuple[int, int]:
    """
    クラシック版 Outlook for Windows（COM API）へ直接予定を一括登録する。
    Outlook と Teams は同じ予定表を共有しているため、Teams にも自動反映される。
    戻り値: (登録件数, 重複スキップ件数)
    """
    outlook, _namespace, calendar_folder = _connect_classic_outlook()

    # 対象となる年月を収集し、既存予定の重複チェックキーを作る
    target_months = sorted({(s.date.year, s.date.month) for s in slots})
    existing_uids = set()
    existing_fallback_keys = set()

    for y, m in target_months:
        for item in _iter_calendar_items_for_month(calendar_folder, y, m):
            try:
                body_txt = getattr(item, "Body", "") or ""
                has_tool_id = False
                if "[ID:" in body_txt:
                    for line in body_txt.splitlines():
                        s_line = line.strip()
                        if s_line.startswith("[ID:") and s_line.endswith("]"):
                            existing_uids.add(s_line)
                            has_tool_id = True
                # 本ツール以外の既存予定（タグなし）のみ日時+件名で重複抑止する
                if not has_tool_id:
                    st_dt = getattr(item, "Start", None)
                    subj = getattr(item, "Subject", "") or ""
                    if st_dt is not None:
                        existing_fallback_keys.add(
                            f"{st_dt.year:04d}-{st_dt.month:02d}-{st_dt.day:02d} "
                            f"{st_dt.hour:02d}:{st_dt.minute:02d}|{subj}"
                        )
            except Exception:
                continue

    added = 0
    skipped = 0
    for slot in slots:
        subject = build_event_subject(slot, title_template)
        uid_tag = build_uid_tag(slot)
        fallback_key = f"{slot.date.isoformat()} {slot.start_time.strftime('%H:%M')}|{subject}"
        if uid_tag in existing_uids or fallback_key in existing_fallback_keys:
            skipped += 1
            continue

        appt = outlook.CreateItem(1)  # olAppointmentItem = 1
        appt.Subject = subject
        # 文字列で渡すことで pywin32 の naive datetime UTC +9時間ズレを回避
        appt.Start = slot.start_dt.strftime("%Y/%m/%d %H:%M")
        appt.End = slot.end_dt.strftime("%Y/%m/%d %H:%M")
        appt.Body = build_event_description(slot, extra_note=extra_note, include_tags=True)
        if location.strip():
            appt.Location = location.strip()
        if category.strip():
            appt.Categories = category.strip()
        appt.BusyStatus = 0 if show_as_free else 2  # 0=olFree(空き時間), 2=olBusy(予定あり)
        if reminder_minutes is not None and reminder_minutes >= 0:
            appt.ReminderSet = True
            appt.ReminderMinutesBeforeStart = int(reminder_minutes)
        else:
            appt.ReminderSet = False
        appt.Save()
        existing_uids.add(uid_tag)
        added += 1

    return added, skipped


def find_registered_in_classic_outlook(
    year: int,
    month: int,
    group_filter: Optional[str] = None,
) -> List[OutlookEventRecord]:
    """クラシック版 Outlook から本ツールが登録した対象月の予定を検索する"""
    _outlook, _namespace, calendar_folder = _connect_classic_outlook()
    records: List[OutlookEventRecord] = []

    for item in _iter_calendar_items_for_month(calendar_folder, year, month):
        try:
            body_txt = getattr(item, "Body", "") or ""
            if not matches_delete_filter(body_txt, year, month, group_filter=group_filter):
                continue
            st_dt = getattr(item, "Start", None)
            et_dt = getattr(item, "End", None)
            start_str = (
                f"{st_dt.month}/{st_dt.day} {st_dt.hour:02d}:{st_dt.minute:02d}" if st_dt else ""
            )
            end_str = f"{et_dt.hour:02d}:{et_dt.minute:02d}" if et_dt else ""
            records.append(
                OutlookEventRecord(
                    entry_id=getattr(item, "EntryID", "") or "",
                    store_id=getattr(calendar_folder, "StoreID", "") or "",
                    start_str=start_str,
                    end_str=end_str,
                    group=extract_group_from_body(body_txt),
                    subject=getattr(item, "Subject", "") or "",
                    body=body_txt,
                )
            )
        except Exception:
            continue

    records.sort(key=lambda r: (r.start_str, r.group, r.subject))
    return records


def delete_records_from_classic_outlook(records: List[OutlookEventRecord]) -> Tuple[int, int]:
    """
    指定した OutlookEventRecord の予定を一括削除する。
    EntryID 経由で削除するため、イテレーション中の削除によるスキップが発生しない。
    戻り値: (削除成功件数, 削除失敗件数)
    """
    _outlook, namespace, _calendar_folder = _connect_classic_outlook()
    deleted = 0
    failed = 0
    for rec in records:
        if not rec.entry_id:
            failed += 1
            continue
        try:
            if rec.store_id:
                item = namespace.GetItemFromID(rec.entry_id, rec.store_id)
            else:
                item = namespace.GetItemFromID(rec.entry_id)
            item.Delete()
            deleted += 1
        except Exception:
            failed += 1
    return deleted, failed
