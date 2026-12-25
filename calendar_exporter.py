from __future__ import annotations

import calendar
import datetime as dt
import hashlib
import re
from dataclasses import dataclass, field
from typing import List, Optional, Set, Tuple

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
_GROUP_LABEL_RE = re.compile(r"グループ[：:]\s*(.+)")
_BATCH_PREFIX = "LunchScheduler"
_CATEGORY_BASE = "社食"
_OLD_ID_PREFIX = "[ID:lunch-"


@dataclass
class OutlookEventRecord:
    entry_id: str
    store_id: str
    start_str: str
    end_str: str
    group: str
    subject: str
    body: str
    calendar_name: str = ""
    match_reason: str = "タグ一致"


@dataclass
class OutlookSearchResult:
    records: List[OutlookEventRecord] = field(default_factory=list)
    searched_calendars: List[str] = field(default_factory=list)
    total_items_in_month: int = 0
    subject_hint_count: int = 0
    read_errors: int = 0
    error_samples: List[str] = field(default_factory=list)
    methods_used: List[str] = field(default_factory=list)


def build_batch_tag(year: int, month: int) -> str:
    """一括削除・検索用の年月タグ"""
    return f"[{_BATCH_PREFIX}:{year:04d}-{month:02d}]"


def build_group_tag(group: str) -> str:
    return f"[Group:{group}]"


def build_month_category(year: int, month: int) -> str:
    return f"{_CATEGORY_BASE}-{year:04d}-{month:02d}"


def build_event_uid(slot: LunchSlot) -> str:
    """同じ月の再登録・再インポートで重複を防ぎやすい固定 UID"""
    seed = f"{slot.date.isoformat()}|{slot.start_time.isoformat()}|{slot.end_time.isoformat()}|{slot.group}"
    digest = hashlib.sha256(seed.encode("utf-8")).hexdigest()[:24]
    return f"lunch-{digest}@local.scheduler"


def build_uid_tag(slot: LunchSlot) -> str:
    return f"[ID:{build_event_uid(slot)}]"


def extract_group_from_body(body: str) -> str:
    text = body or ""
    m = _GROUP_TAG_RE.search(text)
    if m:
        return m.group(1).strip()
    for line in text.splitlines():
        m2 = _GROUP_LABEL_RE.match(line.strip())
        if m2:
            return m2.group(1).strip()
    return "不明"


def _categories_list(categories_str: str) -> List[str]:
    if not categories_str:
        return []
    parts = re.split(r"[,;、]", categories_str)
    return [p.strip() for p in parts if p.strip()]


def matches_delete_filter(
    body: str,
    year: int,
    month: int,
    group_filter: Optional[str] = None,
) -> bool:
    """指定された年月（および任意グループ）の本ツール登録予定かどうか判定する（タグ一致）"""
    text = body or ""
    batch_tag = build_batch_tag(year, month)
    if batch_tag not in text:
        return False
    if group_filter and group_filter.strip():
        gf = group_filter.strip()
        return build_group_tag(gf) in text or extract_group_from_body(text) == gf
    return True


def classify_lunch_match(
    body: str,
    categories_str: str,
    year: int,
    month: int,
    group_filter: Optional[str] = None,
    include_loose_match: bool = True,
    body_read_failed: bool = False,
) -> Optional[str]:
    """
    予定が削除対象の社食予定かを判定し、一致理由文字列を返す（非該当なら None）。
    """
    gf = group_filter.strip() if group_filter and group_filter.strip() else None
    text = body or ""
    cats = _categories_list(categories_str)
    month_cat = build_month_category(year, month)

    # 1. 最優先: v2 以降の年月タグ一致
    if matches_delete_filter(text, year, month, group_filter=gf):
        return "タグ一致"

    if not include_loose_match:
        return None

    # 2. 旧版（v1）またはタグ行が崩れた予定の ID プレフィックス一致
    if _OLD_ID_PREFIX in text:
        if gf is None or extract_group_from_body(text) == gf:
            return "旧ID一致"

    # 3. カテゴリ「社食」または「社食-YYYY-MM」一致
    if month_cat in cats or _CATEGORY_BASE in cats:
        if gf is None:
            return "カテゴリ一致(本文読取不可)" if body_read_failed else "カテゴリ一致(社食)"
        if not body_read_failed and (
            build_group_tag(gf) in text or extract_group_from_body(text) == gf
        ):
            return "カテゴリ一致(社食)"

    return None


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
        month_cat = build_month_category(slot.date.year, slot.date.month)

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


def _folder_display_label(folder, store_name: str = "") -> str:
    name = getattr(folder, "Name", "") or "予定表"
    if not store_name:
        try:
            parent = getattr(folder, "Parent", None)
            if parent is not None:
                store_name = getattr(parent, "Name", "") or ""
        except Exception:
            store_name = ""
    if store_name and store_name != name:
        return f"{name} ({store_name})"
    return name


def _iter_calendar_folders(
    namespace,
    default_calendar,
    include_all_calendars: bool = True,
) -> List[Tuple[object, str, str]]:
    """
    検索対象の予定表フォルダ一覧 [(folder, label, store_id), ...] を返す。
    既定の予定表を先頭に入れ、include_all_calendars=True の場合は
    全アカウント・サブ予定表フォルダも再帰的に収集する。
    """
    results: List[Tuple[object, str, str]] = []
    seen_ids: Set[str] = set()

    def _add_folder(folder, store_name: str = ""):
        try:
            if getattr(folder, "DefaultItemType", 1) != 1:  # 1 = olAppointmentItem
                return
            eid = getattr(folder, "EntryID", "") or ""
            sid = getattr(folder, "StoreID", "") or ""
            key = eid or f"{sid}:{getattr(folder, 'Name', '')}"
            if key in seen_ids:
                return
            seen_ids.add(key)
            results.append((folder, _folder_display_label(folder, store_name), sid))
        except Exception:
            return

    default_store_name = ""
    try:
        def_store = getattr(default_calendar, "Store", None)
        if def_store is not None:
            default_store_name = getattr(def_store, "DisplayName", "") or ""
    except Exception:
        default_store_name = ""
    _add_folder(default_calendar, default_store_name)

    if not include_all_calendars:
        return results

    def _walk(folder, store_name: str, depth: int):
        if depth > 4:
            return
        try:
            subfolders = getattr(folder, "Folders", None)
            if subfolders is None:
                return
            cnt = getattr(subfolders, "Count", 0)
            for idx in range(1, cnt + 1):
                try:
                    sub = subfolders.Item(idx)
                    if getattr(sub, "DefaultItemType", None) == 1:
                        _add_folder(sub, store_name)
                    _walk(sub, store_name, depth + 1)
                except Exception:
                    continue
        except Exception:
            return

    try:
        stores = getattr(namespace, "Stores", None)
        if stores is not None:
            s_cnt = getattr(stores, "Count", 0)
            for s_idx in range(1, s_cnt + 1):
                try:
                    store = stores.Item(s_idx)
                    # 2 = olExchangePublicFolder は膨大な可能性があるためスキップ
                    if getattr(store, "ExchangeStoreType", None) == 2:
                        continue
                    s_name = getattr(store, "DisplayName", "") or ""
                    root = store.GetRootFolder()
                    _walk(root, s_name, 0)
                except Exception:
                    continue
    except Exception:
        pass

    return results


def _collect_month_items(
    calendar_folder,
    year: int,
    month: int,
) -> Tuple[List[object], str, int, List[str]]:
    """
    対象月の予定（非定期 Appointment）を確実に収集する。
    ※Sort() 失敗時の早期 break で全件取りこぼす旧版の不具合を解消済み。
    戻り値: (month_items, method_used, read_errors, error_samples)
    """
    last_day = calendar.monthrange(year, month)[1]
    min_dt = dt.datetime(year, month, 1) - dt.timedelta(days=2)
    max_dt = dt.datetime(year, month, last_day, 23, 59) + dt.timedelta(days=2)

    read_errors = 0
    error_samples: List[str] = []

    def _record_err(exc: Exception):
        nonlocal read_errors
        read_errors += 1
        if len(error_samples) < 3:
            error_samples.append(f"{type(exc).__name__}: {exc}")

    items = calendar_folder.Items
    try:
        items.IncludeRecurrences = False
    except Exception:
        pass

    raw_count = 0
    try:
        raw_count = int(getattr(items, "Count", 0))
    except Exception as exc:
        _record_err(exc)

    if raw_count == 0:
        return [], "空フォルダ", read_errors, error_samples

    # 1. DASL フィルタ（ロケール非依存・高速）
    candidate_items = None
    method_used = "全件走査"
    try:
        dasl_filter = (
            '@SQL="urn:schemas:calendar:dtstart" >= \''
            f"{min_dt.strftime('%Y-%m-%d %H:%M')}' AND "
            '"urn:schemas:calendar:dtstart" <= \''
            f"{max_dt.strftime('%Y-%m-%d %H:%M')}'"
        )
        restricted = items.Restrict(dasl_filter)
        r_count = int(getattr(restricted, "Count", 0))
        if r_count > 0:
            candidate_items = restricted
            method_used = "DASL"
    except Exception:
        candidate_items = None

    # 2. DASL が空または失敗した場合は全件を早期 break なしで走査（取りこぼしゼロ）
    if candidate_items is None:
        candidate_items = items
        method_used = "全件走査"

    matched: List[object] = []
    c_count = int(getattr(candidate_items, "Count", 0))
    for idx in range(1, c_count + 1):
        try:
            item = candidate_items.Item(idx)
            # 26 = olAppointment
            if getattr(item, "Class", None) != 26:
                continue
            st_dt = getattr(item, "Start", None)
            if st_dt is None:
                continue
            if st_dt.year == year and st_dt.month == month:
                matched.append(item)
        except Exception as exc:
            _record_err(exc)
            continue

    return matched, method_used, read_errors, error_samples


def register_to_classic_outlook(
    slots: List[LunchSlot],
    title_template: str = "社食：{menu}",
    reminder_minutes: Optional[int] = 10,
    show_as_free: bool = True,  # 既定値：空き時間 (olFree = 0)
    location: str = "",
    extra_note: str = "※リアルタイムでの状況確認は、Teamsでご確認ください。",
    category: str = _CATEGORY_BASE,
) -> Tuple[int, int, str]:
    """
    クラシック版 Outlook for Windows（COM API）へ直接予定を一括登録する。
    Outlook と Teams は同じ予定表を共有しているため、Teams にも自動反映される。
    戻り値: (登録件数, 重複スキップ件数, 登録先カレンダー名)
    """
    outlook, _namespace, calendar_folder = _connect_classic_outlook()
    cal_label = _folder_display_label(calendar_folder)

    target_months = sorted({(s.date.year, s.date.month) for s in slots})
    existing_uids = set()
    existing_fallback_keys = set()

    for y, m in target_months:
        month_items, _method, _errs, _samples = _collect_month_items(calendar_folder, y, m)
        for item in month_items:
            try:
                body_txt = getattr(item, "Body", "") or ""
            except Exception:
                body_txt = ""
            has_tool_id = False
            if "[ID:" in body_txt:
                for line in body_txt.splitlines():
                    s_line = line.strip()
                    if s_line.startswith("[ID:") and s_line.endswith("]"):
                        existing_uids.add(s_line)
                        has_tool_id = True
            # 本ツール以外の既存予定（タグなし）のみ日時+件名で重複抑止する
            if not has_tool_id:
                try:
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

    return added, skipped, cal_label


def search_registered_in_classic_outlook(
    year: int,
    month: int,
    group_filter: Optional[str] = None,
    include_all_calendars: bool = True,
    include_loose_match: bool = True,
) -> OutlookSearchResult:
    """
    クラシック版 Outlook から本ツールが登録した対象月の予定を診断情報付きで検索する。
    """
    _outlook, namespace, default_calendar = _connect_classic_outlook()
    folders = _iter_calendar_folders(
        namespace,
        default_calendar,
        include_all_calendars=include_all_calendars,
    )

    result = OutlookSearchResult()
    seen_entry_ids: Set[str] = set()
    methods_set: Set[str] = set()

    for folder, cal_label, store_id in folders:
        result.searched_calendars.append(cal_label)
        month_items, method_used, errs, samples = _collect_month_items(folder, year, month)
        methods_set.add(method_used)
        result.read_errors += errs
        for s in samples:
            if len(result.error_samples) < 3:
                result.error_samples.append(s)

        result.total_items_in_month += len(month_items)

        for item in month_items:
            try:
                subj = getattr(item, "Subject", "") or ""
            except Exception:
                subj = ""
            if "社食" in subj:
                result.subject_hint_count += 1

            try:
                cats_str = getattr(item, "Categories", "") or ""
            except Exception:
                cats_str = ""

            body_txt = ""
            body_read_failed = False
            try:
                body_txt = getattr(item, "Body", "") or ""
            except Exception as exc:
                body_read_failed = True
                result.read_errors += 1
                if len(result.error_samples) < 3:
                    result.error_samples.append(f"Body読取不可 ({type(exc).__name__}): {exc}")

            reason = classify_lunch_match(
                body=body_txt,
                categories_str=cats_str,
                year=year,
                month=month,
                group_filter=group_filter,
                include_loose_match=include_loose_match,
                body_read_failed=body_read_failed,
            )
            if not reason:
                continue

            try:
                entry_id = getattr(item, "EntryID", "") or ""
                if entry_id and entry_id in seen_entry_ids:
                    continue
                if entry_id:
                    seen_entry_ids.add(entry_id)

                st_dt = getattr(item, "Start", None)
                et_dt = getattr(item, "End", None)
                start_str = (
                    f"{st_dt.month:02d}/{st_dt.day:02d} {st_dt.hour:02d}:{st_dt.minute:02d}"
                    if st_dt
                    else ""
                )
                end_str = f"{et_dt.hour:02d}:{et_dt.minute:02d}" if et_dt else ""
                result.records.append(
                    OutlookEventRecord(
                        entry_id=entry_id,
                        store_id=store_id,
                        start_str=start_str,
                        end_str=end_str,
                        group=extract_group_from_body(body_txt),
                        subject=subj,
                        body=body_txt,
                        calendar_name=cal_label,
                        match_reason=reason,
                    )
                )
            except Exception as exc:
                result.read_errors += 1
                if len(result.error_samples) < 3:
                    result.error_samples.append(f"{type(exc).__name__}: {exc}")
                continue

    result.methods_used = sorted(methods_set)
    result.records.sort(key=lambda r: (r.start_str, r.calendar_name, r.group, r.subject))
    return result


def find_registered_in_classic_outlook(
    year: int,
    month: int,
    group_filter: Optional[str] = None,
) -> List[OutlookEventRecord]:
    """後方互換ヘルパー"""
    return search_registered_in_classic_outlook(year, month, group_filter=group_filter).records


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
