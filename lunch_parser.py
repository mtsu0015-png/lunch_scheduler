from __future__ import annotations

import calendar
import datetime as dt
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

import pdfplumber


@dataclass
class LunchSlot:
    date: dt.date
    start_time: dt.time
    end_time: dt.time
    group: str
    menu: str
    menu_detail: str = ""

    @property
    def start_dt(self) -> dt.datetime:
        return dt.datetime.combine(self.date, self.start_time)

    @property
    def end_dt(self) -> dt.datetime:
        return dt.datetime.combine(self.date, self.end_time)

    @property
    def time_range_str(self) -> str:
        return f"{self.start_time.strftime('%H:%M')}～{self.end_time.strftime('%H:%M')}"


@dataclass
class ParsedScheduleData:
    year: int
    month: int
    groups: List[str]
    slots_by_group: Dict[str, List[LunchSlot]]
    menus_by_date: Dict[dt.date, str]
    warnings: List[str]
    all_schedule_dates: List[dt.date] = field(default_factory=list)
    excluded_dates_by_group: Dict[str, List[dt.date]] = field(default_factory=dict)


_CID_RE = re.compile(r"\(cid:\d+\)")
_TIME_RE = re.compile(r"(\d{1,2})\s*:\s*(\d{2})\s*[～〜~\-－–—]\s*(\d{1,2})\s*:\s*(\d{2})")
_YEAR_MONTH_RE = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月")
_DAY_NUM_RE = re.compile(r"^\s*(\d{1,2})(?:\s|$|\D)")
_DOT_CHARS = ("●", "•", "⚫", "⬤", "◉", "■")
_WEEKDAY_CHARS = {"月": 0, "火": 1, "水": 2, "木": 3, "金": 4}


def _nfkc(text: str) -> str:
    return unicodedata.normalize("NFKC", text or "")


def _clean_group_name(raw: str) -> str:
    s = _nfkc(raw).replace("\n", " ").replace("\r", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _parse_time_range(cell_text: str) -> Optional[Tuple[dt.time, dt.time]]:
    norm = _nfkc(cell_text)
    m = _TIME_RE.search(norm)
    if not m:
        return None
    h1, m1, h2, m2 = (int(x) for x in m.groups())
    if not (0 <= h1 <= 23 and 0 <= m1 <= 59 and 0 <= h2 <= 23 and 0 <= m2 <= 59):
        return None
    return (dt.time(h1, m1), dt.time(h2, m2))


def _has_dot(cell_text: str) -> bool:
    return any(ch in (cell_text or "") for ch in _DOT_CHARS)


def _median_positive(diffs: List[float]) -> Optional[float]:
    pos = sorted(d for d in diffs if d > 10.0)
    if not pos:
        return None
    return pos[len(pos) // 2]


def _cluster_positions(values: List[float], tol: float = 3.0) -> List[float]:
    if not values:
        return []
    vals = sorted(values)
    groups: List[List[float]] = [[vals[0]]]
    for v in vals[1:]:
        if abs(v - groups[-1][-1]) <= tol:
            groups[-1].append(v)
        else:
            groups.append([v])
    return [sum(g) / len(g) for g in groups]


def _clean_menu_text(lines: List[str]) -> str:
    """
    献立セル内の文字列を整形する。
    - (cid:XX) などの文字化けトークンを除去
    - 単独の日付数字や休業印（X, x, ×）を除去
    - 行を自然に連結し、中黒箇条書き（・...）は改行区切りで残す
    """
    cleaned_lines: List[str] = []
    for raw in lines:
        s = _CID_RE.sub("", raw)
        s = s.replace("\u3000", " ")
        s = re.sub(r"\s+", " ", s).strip()
        if not s:
            continue
        if re.fullmatch(r"[\d/／\-－.]+", s):
            continue
        if re.fullmatch(r"[Xx×✕✖休]+", s):
            continue
        cleaned_lines.append(s)

    if not cleaned_lines:
        return ""

    out_parts: List[str] = []
    for line in cleaned_lines:
        if not out_parts:
            out_parts.append(line)
        elif line.startswith("・") or line.startswith("•"):
            out_parts.append("\n" + line)
        elif out_parts[-1].endswith(("の", "と", "・", "、")):
            out_parts.append(line)
        else:
            out_parts.append(" " + line)
    return "".join(out_parts).strip()


def parse_schedule_pdf(
    schedule_pdf_path: str,
) -> Tuple[int, int, List[str], Dict[str, List[Tuple[dt.date, dt.time, dt.time]]], List[dt.date], List[str]]:
    """
    利用スケジュールPDFを解析する。
    ● が入っている時間帯のみを採用し、空欄の日・時間帯は除外する。
    戻り値: (year, month, groups, {group: [(date, start_time, end_time), ...]}, all_schedule_dates, warnings)
    """
    warnings: List[str] = []
    groups_order: List[str] = []
    slots_by_group: Dict[str, List[Tuple[dt.date, dt.time, dt.time]]] = {}
    all_dates_set: Set[dt.date] = set()
    year: Optional[int] = None
    month: Optional[int] = None

    with pdfplumber.open(schedule_pdf_path) as pdf:
        full_text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        m_ym = _YEAR_MONTH_RE.search(_nfkc(full_text))
        if m_ym:
            year = int(m_ym.group(1))
            month = int(m_ym.group(2))
        else:
            raise ValueError("利用スケジュールPDFから「YYYY年M月」を読み取れませんでした。")

        if not (1 <= month <= 12):
            raise ValueError(f"利用スケジュールPDFの月が不正です: {month}")

        max_day = calendar.monthrange(year, month)[1]

        for page in pdf.pages:
            tables = page.extract_tables() or []
            for table in tables:
                if len(table) < 3:
                    continue

                time_row_idx = None
                for ri in range(min(3, len(table))):
                    time_hits = sum(1 for cell in table[ri] if cell and _parse_time_range(cell))
                    if time_hits >= 2:
                        time_row_idx = ri
                        break
                if time_row_idx is None or time_row_idx == 0:
                    continue

                day_row = table[time_row_idx - 1]
                time_row = table[time_row_idx]

                col_map: Dict[int, Tuple[int, dt.time, dt.time]] = {}
                cur_day: Optional[int] = None
                max_cols = max(len(day_row), len(time_row))
                for ci in range(1, max_cols):
                    h_cell = day_row[ci] if ci < len(day_row) else None
                    if h_cell is not None and h_cell.strip():
                        h_norm = _nfkc(h_cell).strip()
                        m_day = _DAY_NUM_RE.match(h_norm)
                        if m_day:
                            d_val = int(m_day.group(1))
                            cur_day = d_val if 1 <= d_val <= max_day else None
                        else:
                            cur_day = None
                    t_cell = time_row[ci] if ci < len(time_row) else None
                    t_range = _parse_time_range(t_cell or "")
                    if cur_day is not None and t_range is not None:
                        col_map[ci] = (cur_day, t_range[0], t_range[1])
                        all_dates_set.add(dt.date(year, month, cur_day))

                if not col_map:
                    continue

                for row in table[time_row_idx + 1:]:
                    if not row:
                        continue
                    grp_raw = row[0] or ""
                    grp = _clean_group_name(grp_raw)
                    if not grp or grp in ("グループ", "備考", "注意事項"):
                        continue
                    if grp not in slots_by_group:
                        groups_order.append(grp)
                        slots_by_group[grp] = []

                    for ci, (day, st, et) in col_map.items():
                        val = row[ci] if ci < len(row) else ""
                        # ● があるセルのみ追加（空欄は除外）
                        if _has_dot(val or ""):
                            d_obj = dt.date(year, month, day)
                            entry = (d_obj, st, et)
                            if entry not in slots_by_group[grp]:
                                slots_by_group[grp].append(entry)

    for grp in groups_order:
        slots_by_group[grp].sort(key=lambda x: (x[0], x[1], x[2]))

    if not groups_order:
        warnings.append("利用スケジュールPDFからグループ・時間帯表を検出できませんでした。")

    return year, month, groups_order, slots_by_group, sorted(all_dates_set), warnings


def parse_menu_pdf(menu_pdf_path: str, year: int, month: int) -> Tuple[Dict[dt.date, str], List[str]]:
    """
    献立表PDF（月〜金×週のカレンダー表）を解析する。
    PDF内部の数字フォントが (cid:XX) に文字化けしていても影響を受けないよう、
    曜日見出し（月〜金）・罫線座標と calendar.monthcalendar(year, month) を突き合わせて日付を特定する。
    """
    warnings: List[str] = []
    menus_by_date: Dict[dt.date, str] = {}

    cal = calendar.Calendar(firstweekday=calendar.MONDAY)
    weekday_weeks: List[List[Optional[int]]] = []
    for wk in cal.monthdatescalendar(year, month):
        mon_to_fri = [d.day if d.month == month else None for d in wk[:5]]
        if any(d is not None for d in mon_to_fri):
            weekday_weeks.append(mon_to_fri)

    with pdfplumber.open(menu_pdf_path) as pdf:
        page = pdf.pages[0]
        words = page.extract_words(keep_blank_chars=False, use_text_flow=False)

        header_candidates: List[dict] = [
            w for w in words if w["text"].strip() in _WEEKDAY_CHARS and w["top"] < page.height * 0.45
        ]
        header_row: List[dict] = []
        best_count = 0
        for cand in header_candidates:
            row = [w for w in header_candidates if abs(w["top"] - cand["top"]) < 10.0]
            uniq_days = {w["text"].strip() for w in row}
            if len(uniq_days) > best_count:
                best_count = len(uniq_days)
                header_row = row

        weekday_centers: Dict[int, float] = {}
        header_bottom = 0.0
        if best_count >= 5:
            for w in header_row:
                wd = _WEEKDAY_CHARS[w["text"].strip()]
                weekday_centers[wd] = (w["x0"] + w["x1"]) / 2.0
            header_bottom = max(w["bottom"] for w in header_row)
        else:
            warnings.append("献立表PDFの曜日ヘッダーを完全検出できなかったため、均等分割で推定しました。")
            col_w = page.width / 5.0
            for wd in range(5):
                weekday_centers[wd] = col_w * (wd + 0.5)
            header_bottom = page.height * 0.22

        v_raw = [
            (l["x0"] + l["x1"]) / 2.0
            for l in page.lines
            if abs(l["x0"] - l["x1"]) < 2.5 and abs(l["top"] - l["bottom"]) > page.height * 0.08
        ]
        h_raw = [
            (l["top"] + l["bottom"]) / 2.0
            for l in page.lines
            if abs(l["top"] - l["bottom"]) < 2.5 and abs(l["x0"] - l["x1"]) > page.width * 0.08
        ]
        v_lines = _cluster_positions(v_raw, tol=3.0)
        h_lines = [y for y in _cluster_positions(h_raw, tol=3.0) if y > header_bottom]

        col_widths = [weekday_centers[i + 1] - weekday_centers[i] for i in range(4)]
        col_step = _median_positive(col_widths) or (page.width / 5.0)
        if len(v_lines) >= 4:
            if len(v_lines) == 4:
                col_bounds = [v_lines[0] - col_step] + v_lines + [v_lines[-1] + col_step]
            elif len(v_lines) >= 6:
                col_bounds = v_lines[:6]
            else:
                col_bounds = [weekday_centers[0] - col_step / 2.0] + [
                    (weekday_centers[i] + weekday_centers[i + 1]) / 2.0 for i in range(4)
                ] + [weekday_centers[4] + col_step / 2.0]
        else:
            col_bounds = [weekday_centers[0] - col_step / 2.0] + [
                (weekday_centers[i] + weekday_centers[i + 1]) / 2.0 for i in range(4)
            ] + [weekday_centers[4] + col_step / 2.0]

        n_weeks = len(weekday_weeks)
        if len(h_lines) >= 2:
            row_step = _median_positive([h_lines[i + 1] - h_lines[i] for i in range(len(h_lines) - 1)])
        else:
            row_step = None
        if not row_step:
            row_step = (page.height - header_bottom) / max(n_weeks, 1)

        if len(h_lines) == n_weeks + 1:
            row_bounds = h_lines
        elif len(h_lines) == n_weeks - 1:
            row_bounds = [h_lines[0] - row_step] + h_lines + [h_lines[-1] + row_step]
        elif len(h_lines) == n_weeks:
            if (h_lines[0] - header_bottom) > row_step * 0.6:
                row_bounds = [h_lines[0] - row_step] + h_lines
            else:
                row_bounds = h_lines + [h_lines[-1] + row_step]
        else:
            warnings.append(
                f"献立表PDFの横罫線数({len(h_lines)})が週数({n_weeks})と一致しないため、行位置を自動補完しました。"
            )
            top_start = header_bottom + 2.0
            if h_lines:
                top_cand = h_lines[0]
                while top_cand - row_step >= header_bottom - 5.0:
                    top_cand -= row_step
                top_start = top_cand
            row_bounds = [top_start + row_step * i for i in range(n_weeks + 1)]

        grid_words: Dict[Tuple[int, int], List[dict]] = {}
        for w in words:
            yc = (w["top"] + w["bottom"]) / 2.0
            xc = (w["x0"] + w["x1"]) / 2.0
            if yc < row_bounds[0] or yc > row_bounds[-1]:
                continue
            col_idx = None
            for ci in range(5):
                if col_bounds[ci] <= xc < col_bounds[ci + 1]:
                    col_idx = ci
                    break
            row_idx = None
            for ri in range(n_weeks):
                if row_bounds[ri] <= yc < row_bounds[ri + 1]:
                    row_idx = ri
                    break
            if col_idx is not None and row_idx is not None:
                grid_words.setdefault((row_idx, col_idx), []).append(w)

        for ri in range(n_weeks):
            for ci in range(5):
                day_num = weekday_weeks[ri][ci]
                if day_num is None:
                    continue
                cell_words = grid_words.get((ri, ci), [])
                if not cell_words:
                    continue

                cell_words.sort(key=lambda x: (x["top"], x["x0"]))
                line_groups: List[List[dict]] = []
                for w in cell_words:
                    if not line_groups or abs(w["top"] - line_groups[-1][0]["top"]) > 6.5:
                        line_groups.append([w])
                    else:
                        line_groups[-1].append(w)

                raw_lines = []
                for lg in line_groups:
                    lg.sort(key=lambda x: x["x0"])
                    raw_lines.append("".join(item["text"] for item in lg))

                menu_str = _clean_menu_text(raw_lines)
                if menu_str:
                    menus_by_date[dt.date(year, month, day_num)] = menu_str

    return menus_by_date, warnings


def parse_both_pdfs(menu_pdf_path: str, schedule_pdf_path: str) -> ParsedScheduleData:
    year, month, groups, raw_slots, all_schedule_dates, sched_warnings = parse_schedule_pdf(schedule_pdf_path)
    menus_by_date, menu_warnings = parse_menu_pdf(menu_pdf_path, year, month)
    warnings = sched_warnings + menu_warnings

    slots_by_group: Dict[str, List[LunchSlot]] = {}
    excluded_dates_by_group: Dict[str, List[dt.date]] = {}
    missing_dates: Set[dt.date] = set()
    all_dates_set = set(all_schedule_dates)

    for grp in groups:
        grp_slots: List[LunchSlot] = []
        active_dates: Set[dt.date] = set()
        for d_obj, st, et in raw_slots.get(grp, []):
            active_dates.add(d_obj)
            raw_menu = menus_by_date.get(d_obj, "")
            if not raw_menu:
                missing_dates.add(d_obj)
            if "\n" in raw_menu:
                first_line, rest = raw_menu.split("\n", 1)
                summary_menu = first_line.strip()
                detail_menu = rest.strip()
            else:
                summary_menu = raw_menu
                detail_menu = ""
            grp_slots.append(
                LunchSlot(
                    date=d_obj,
                    start_time=st,
                    end_time=et,
                    group=grp,
                    menu=summary_menu or "（献立未取得）",
                    menu_detail=detail_menu,
                )
            )
        slots_by_group[grp] = grp_slots
        excluded_dates_by_group[grp] = sorted(all_dates_set - active_dates)

    for d_obj in sorted(missing_dates):
        warnings.append(f"{d_obj.month}/{d_obj.day} は利用予定がありますが献立テキストが見つかりませんでした。")

    return ParsedScheduleData(
        year=year,
        month=month,
        groups=groups,
        slots_by_group=slots_by_group,
        menus_by_date=menus_by_date,
        warnings=warnings,
        all_schedule_dates=all_schedule_dates,
        excluded_dates_by_group=excluded_dates_by_group,
    )
