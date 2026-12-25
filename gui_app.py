from __future__ import annotations

import datetime as dt
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional

from calendar_exporter import (
    OutlookEventRecord,
    build_batch_tag,
    delete_records_from_classic_outlook,
    register_to_classic_outlook,
    save_ics_file,
    search_registered_in_classic_outlook,
)
from lunch_parser import LunchSlot, ParsedScheduleData, parse_both_pdfs

WEEKDAY_JA = ["月", "火", "水", "木", "金", "土", "日"]
REMINDER_OPTIONS = {
    "なし": None,
    "5分前": 5,
    "10分前": 10,
    "15分前": 15,
    "30分前": 30,
}


class BulkDeleteDialog(tk.Toplevel):
    """登録済み社食予定の一括削除（取り消し）ダイアログ"""

    def __init__(
        self,
        parent: "LunchSchedulerApp",
        default_year: int,
        default_month: int,
        available_groups: List[str],
        default_group: str,
    ) -> None:
        super().__init__(parent)
        self.parent = parent
        self.title("登録済み予定の一括削除（取り消し）")
        self.geometry("880x610")
        self.minsize(720, 500)
        self.transient(parent)
        self.grab_set()

        self.found_records: List[OutlookEventRecord] = []

        self.year_var = tk.StringVar(value=str(default_year))
        self.month_var = tk.StringVar(value=str(default_month))
        self.scope_var = tk.StringVar(value="all")  # "all" or "group"
        self.group_var = tk.StringVar(value=default_group)
        self.include_all_cals_var = tk.BooleanVar(value=True)
        self.include_loose_var = tk.BooleanVar(value=True)
        self.available_groups = available_groups

        self._build_ui()
        self._update_tag_preview()

    def _build_ui(self) -> None:
        # 1. 検索条件
        cond_frame = ttk.LabelFrame(self, text="削除対象の条件", padding=10)
        cond_frame.pack(fill=tk.X, padx=10, pady=(10, 5))

        row1 = ttk.Frame(cond_frame)
        row1.pack(fill=tk.X, pady=2)
        ttk.Label(row1, text="対象年月:").pack(side=tk.LEFT)
        year_spin = ttk.Spinbox(row1, from_=2024, to=2035, textvariable=self.year_var, width=6)
        year_spin.pack(side=tk.LEFT, padx=(6, 2))
        ttk.Label(row1, text="年").pack(side=tk.LEFT)
        month_spin = ttk.Spinbox(row1, from_=1, to=12, textvariable=self.month_var, width=4)
        month_spin.pack(side=tk.LEFT, padx=(6, 2))
        ttk.Label(row1, text="月").pack(side=tk.LEFT, padx=(0, 14))

        self.year_var.trace_add("write", lambda *_: self._update_tag_preview())
        self.month_var.trace_add("write", lambda *_: self._update_tag_preview())

        ttk.Button(row1, text="クラシック Outlook から対象を検索", command=self._search).pack(side=tk.LEFT)

        row2 = ttk.Frame(cond_frame)
        row2.pack(fill=tk.X, pady=(6, 2))
        ttk.Radiobutton(
            row2,
            text="この月の社食予定をすべて削除（グループを間違えた場合など）",
            variable=self.scope_var,
            value="all",
        ).pack(side=tk.LEFT, padx=(0, 12))

        row3 = ttk.Frame(cond_frame)
        row3.pack(fill=tk.X, pady=2)
        ttk.Radiobutton(
            row3,
            text="指定グループのみ削除:",
            variable=self.scope_var,
            value="group",
        ).pack(side=tk.LEFT)
        combo = ttk.Combobox(
            row3,
            textvariable=self.group_var,
            values=self.available_groups,
            width=26,
        )
        combo.pack(side=tk.LEFT, padx=6)

        row4 = ttk.Frame(cond_frame)
        row4.pack(fill=tk.X, pady=(6, 0))
        ttk.Checkbutton(
            row4,
            text="全カレンダーを検索（サブ予定表・別アカウント含む）",
            variable=self.include_all_cals_var,
        ).pack(side=tk.LEFT, padx=(0, 16))
        ttk.Checkbutton(
            row4,
            text="旧版・本文読取不可の予定も含める（カテゴリ「社食」/旧ID一致）",
            variable=self.include_loose_var,
        ).pack(side=tk.LEFT)

        # 2. 検索結果プレビュー
        res_frame = ttk.LabelFrame(self, text="削除候補の予定一覧（クラシック Outlook）", padding=8)
        res_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        cols = ("start", "calendar", "group", "reason", "subject")
        self.tree = ttk.Treeview(res_frame, columns=cols, show="headings", selectmode="none")
        self.tree.heading("start", text="日時")
        self.tree.heading("calendar", text="カレンダー")
        self.tree.heading("group", text="グループ")
        self.tree.heading("reason", text="一致条件")
        self.tree.heading("subject", text="予定タイトル")
        self.tree.column("start", width=130, anchor=tk.CENTER)
        self.tree.column("calendar", width=170, anchor=tk.W)
        self.tree.column("group", width=130, anchor=tk.W)
        self.tree.column("reason", width=115, anchor=tk.CENTER)
        self.tree.column("subject", width=270, anchor=tk.W)

        y_scroll = ttk.Scrollbar(res_frame, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(res_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.tree.grid(row=0, column=0, sticky=tk.NSEW)
        y_scroll.grid(row=0, column=1, sticky=tk.NS)
        x_scroll.grid(row=1, column=0, sticky=tk.EW)
        res_frame.rowconfigure(0, weight=1)
        res_frame.columnconfigure(0, weight=1)

        btn_row = ttk.Frame(self, padding=(10, 2, 10, 4))
        btn_row.pack(fill=tk.X)
        self.delete_btn = ttk.Button(
            btn_row,
            text="一覧の予定を一括削除する",
            command=self._execute_delete,
            state=tk.DISABLED,
        )
        self.delete_btn.pack(side=tk.LEFT, padx=(0, 10))
        self.status_var = tk.StringVar(value="「対象を検索」を押して削除候補を確認してください。")
        ttk.Label(btn_row, textvariable=self.status_var).pack(side=tk.LEFT)

        self.diag_var = tk.StringVar(value="")
        ttk.Label(self, textvariable=self.diag_var, foreground="#555555", justify=tk.LEFT).pack(
            anchor=tk.W, padx=12, pady=(0, 4)
        )

        # 3. 新しい Outlook / Web / Teams 向けの取り消し案内
        new_outlook_frame = ttk.LabelFrame(
            self,
            text="新しい Outlook / Web版 / Teams（.ics 取込）で間違えた場合",
            padding=8,
        )
        new_outlook_frame.pack(fill=tk.X, padx=10, pady=(2, 10))

        self.tag_info_var = tk.StringVar()
        ttk.Label(new_outlook_frame, textvariable=self.tag_info_var, justify=tk.LEFT).pack(
            anchor=tk.W, pady=(0, 6)
        )
        copy_row = ttk.Frame(new_outlook_frame)
        copy_row.pack(fill=tk.X)
        self.tag_var = tk.StringVar()
        ttk.Entry(copy_row, textvariable=self.tag_var, state="readonly", width=30).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(copy_row, text="検索タグをコピー", command=self._copy_tag).pack(side=tk.LEFT)

    def _get_year_month(self) -> Optional[tuple[int, int]]:
        try:
            y = int(self.year_var.get())
            m = int(self.month_var.get())
            if not (2000 <= y <= 2100 and 1 <= m <= 12):
                raise ValueError
            return y, m
        except ValueError:
            messagebox.showwarning("入力エラー", "対象年月を正しく入力してください（例: 2027年1月）。", parent=self)
            return None

    def _update_tag_preview(self) -> None:
        try:
            y = int(self.year_var.get())
            m = int(self.month_var.get())
            if 1 <= m <= 12:
                tag = build_batch_tag(y, m)
            else:
                tag = "[LunchScheduler:YYYY-MM]"
        except ValueError:
            tag = "[LunchScheduler:YYYY-MM]"
        self.tag_var.set(tag)
        self.tag_info_var.set(
            "① 専用カレンダー（例：「社食スケジュール」）に取り込んだ場合：カレンダーを削除するだけで一括消去できます。\n"
            "② メイン予定表に取り込んだ場合：クラシック版は「表示→ビューの変更→一覧」で検索後に全選択(Ctrl+A)→Delete。\n"
            "　 新しい Outlook / Web版は下のタグで検索し、Ctrl を押しながら複数選択して削除してください。"
        )

    def _copy_tag(self) -> None:
        tag = self.tag_var.get()
        self.clipboard_clear()
        self.clipboard_append(tag)
        self.status_var.set(f"検索タグをコピーしました: {tag}")

    def _search(self) -> None:
        if sys.platform != "win32":
            messagebox.showinfo(
                "非対応環境",
                "クラシック Outlook からの直接検索・削除は Windows 上でのみ利用できます。\n"
                "下の「検索タグ」を使って Outlook / Teams から削除してください。",
                parent=self,
            )
            return
        ym = self._get_year_month()
        if not ym:
            return
        y, m = ym
        grp_filter = self.group_var.get().strip() if self.scope_var.get() == "group" else None
        if self.scope_var.get() == "group" and not grp_filter:
            messagebox.showwarning("入力不足", "グループ名を選択または入力してください。", parent=self)
            return

        self.tree.delete(*self.tree.get_children())
        self.found_records = []
        self.delete_btn.config(state=tk.DISABLED)
        self.diag_var.set("検索中...")
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            res = search_registered_in_classic_outlook(
                y,
                m,
                group_filter=grp_filter,
                include_all_calendars=self.include_all_cals_var.get(),
                include_loose_match=self.include_loose_var.get(),
            )
            self.found_records = res.records
            for i, rec in enumerate(res.records):
                time_disp = f"{rec.start_str}～{rec.end_str}" if rec.end_str else rec.start_str
                self.tree.insert(
                    "",
                    tk.END,
                    iid=str(i),
                    values=(time_disp, rec.calendar_name, rec.group, rec.match_reason, rec.subject),
                )

            cal_count = len(res.searched_calendars)
            cal_names = "、".join(res.searched_calendars[:4])
            if cal_count > 4:
                cal_names += f" ほか{cal_count - 4}件"
            methods_str = "/".join(res.methods_used) if res.methods_used else "-"
            diag_lines = [
                f"診断: 検索カレンダー {cal_count}件 ({cal_names}) / {y}年{m}月の全予定 {res.total_items_in_month}件 / 方式: {methods_str} / 読取エラー: {res.read_errors}件"
            ]
            if res.error_samples:
                diag_lines.append("エラー例: " + " | ".join(res.error_samples[:2]))
            if not res.records:
                if res.total_items_in_month == 0:
                    diag_lines.append(
                        f"ヒント: {y}年{m}月の予定が0件です。まだクラシック Outlook に登録されていないか、新しい Outlook / Web版側に入っている可能性があります。"
                    )
                elif res.subject_hint_count > 0:
                    diag_lines.append(
                        f"ヒント: 件名に「社食」を含む予定が {res.subject_hint_count}件 ありますがタグ/カテゴリが一致しませんでした。Outlook 側でご確認ください。"
                    )
            self.diag_var.set("\n".join(diag_lines))

            if res.records:
                self.status_var.set(f"{len(res.records)} 件の対象予定が見つかりました。")
                self.delete_btn.config(state=tk.NORMAL)
            else:
                self.status_var.set("該当する社食予定は見つかりませんでした。")
        except Exception as exc:
            self.status_var.set("検索に失敗しました。")
            self.diag_var.set("")
            messagebox.showerror("Outlook 検索エラー", str(exc), parent=self)
        finally:
            self.config(cursor="")

    def _execute_delete(self) -> None:
        if not self.found_records:
            return
        count = len(self.found_records)
        confirm = messagebox.askyesno(
            "一括削除の確認",
            f"一覧に表示されている {count} 件の社食予定を Outlook から完全に削除します。\n"
            "（Teams の予定表からも自動で消えます）\n\n本当に削除しますか？",
            icon=messagebox.WARNING,
            parent=self,
        )
        if not confirm:
            return

        self.config(cursor="watch")
        self.update_idletasks()
        try:
            deleted, failed = delete_records_from_classic_outlook(self.found_records)
            self.found_records = []
            self.tree.delete(*self.tree.get_children())
            self.delete_btn.config(state=tk.DISABLED)
            self.status_var.set(f"削除完了: {deleted} 件（失敗: {failed} 件）")
            messagebox.showinfo(
                "一括削除完了",
                f"削除完了: {deleted} 件\n失敗: {failed} 件\n（Teams 予定表にも同期されます）",
                parent=self,
            )
        except Exception as exc:
            messagebox.showerror("一括削除エラー", str(exc), parent=self)
        finally:
            self.config(cursor="")


class LunchSchedulerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("社食スケジュール一括登録ツール (Outlook / Teams)")
        self.geometry("1060x740")
        self.minsize(900, 600)

        self.parsed: Optional[ParsedScheduleData] = None
        self.current_slots: List[LunchSlot] = []
        self.excluded_indices: set[int] = set()

        self._build_ui()

    def _build_ui(self) -> None:
        # --- 1. PDF選択エリア ---
        top_frame = ttk.LabelFrame(self, text="1. 毎月届く社食案内PDFを2つ選択", padding=10)
        top_frame.pack(fill=tk.X, padx=10, pady=(10, 5))

        self.menu_pdf_var = tk.StringVar()
        self.sched_pdf_var = tk.StringVar()

        ttk.Label(top_frame, text="献立表 PDF:").grid(row=0, column=0, sticky=tk.W, pady=3)
        ttk.Entry(top_frame, textvariable=self.menu_pdf_var).grid(
            row=0, column=1, sticky=tk.EW, padx=6, pady=3
        )
        ttk.Button(top_frame, text="参照...", command=self._browse_menu).grid(row=0, column=2, pady=3)

        ttk.Label(top_frame, text="利用スケジュール PDF:").grid(row=1, column=0, sticky=tk.W, pady=3)
        ttk.Entry(top_frame, textvariable=self.sched_pdf_var).grid(
            row=1, column=1, sticky=tk.EW, padx=6, pady=3
        )
        ttk.Button(top_frame, text="参照...", command=self._browse_schedule).grid(row=1, column=2, pady=3)

        load_row = ttk.Frame(top_frame)
        load_row.grid(row=2, column=0, columnspan=3, sticky=tk.W, pady=(6, 0))
        self.load_btn = ttk.Button(load_row, text="PDFを読み込んでプレビュー", command=self._start_load)
        self.load_btn.pack(side=tk.LEFT, padx=(0, 10))
        self.status_var = tk.StringVar(value="2つのPDFを選択して「PDFを読み込んでプレビュー」を押してください。")
        ttk.Label(load_row, textvariable=self.status_var).pack(side=tk.LEFT)

        top_frame.columnconfigure(1, weight=1)

        # --- 2. グループ・登録オプション ---
        opt_frame = ttk.LabelFrame(self, text="2. 所属グループと登録設定", padding=10)
        opt_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(opt_frame, text="所属グループ:").grid(row=0, column=0, sticky=tk.W, padx=(0, 4), pady=3)
        self.group_var = tk.StringVar()
        self.group_combo = ttk.Combobox(opt_frame, textvariable=self.group_var, state="readonly", width=26)
        self.group_combo.grid(row=0, column=1, sticky=tk.W, padx=(0, 16), pady=3)
        self.group_combo.bind("<<ComboboxSelected>>", self._on_group_changed)

        ttk.Label(opt_frame, text="予定タイトル:").grid(row=0, column=2, sticky=tk.W, padx=(0, 4), pady=3)
        self.title_tpl_var = tk.StringVar(value="社食：{menu}")
        ttk.Entry(opt_frame, textvariable=self.title_tpl_var, width=28).grid(
            row=0, column=3, sticky=tk.EW, padx=(0, 10), pady=3
        )
        ttk.Label(opt_frame, text="（※ {menu} {group} {time} 使用可）").grid(
            row=0, column=4, sticky=tk.W, pady=3
        )

        ttk.Label(opt_frame, text="通知:").grid(row=1, column=0, sticky=tk.W, padx=(0, 4), pady=3)
        self.reminder_var = tk.StringVar(value="10分前")
        ttk.Combobox(
            opt_frame,
            textvariable=self.reminder_var,
            values=list(REMINDER_OPTIONS.keys()),
            state="readonly",
            width=12,
        ).grid(row=1, column=1, sticky=tk.W, pady=3)

        ttk.Label(opt_frame, text="場所（任意）:").grid(row=1, column=2, sticky=tk.W, padx=(0, 4), pady=3)
        self.location_var = tk.StringVar(value="")
        ttk.Entry(opt_frame, textvariable=self.location_var, width=28).grid(
            row=1, column=3, sticky=tk.EW, padx=(0, 10), pady=3
        )

        # 予定の表示は既定で「空き時間」
        self.free_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            opt_frame,
            text="予定の表示を「空き時間」として登録（既定）",
            variable=self.free_var,
        ).grid(row=1, column=4, sticky=tk.W, pady=3)

        opt_frame.columnconfigure(3, weight=1)

        # --- 3. プレビュー一覧 ---
        list_frame = ttk.LabelFrame(
            self,
            text="3. 登録予定プレビュー（●のある時間帯のみ表示・空欄の日は自動除外 / ダブルクリックで登録ON・OFF切替）",
            padding=8,
        )
        list_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        columns = ("enabled", "date", "time", "show_as", "menu", "detail")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", selectmode="browse")
        self.tree.heading("enabled", text="登録")
        self.tree.heading("date", text="日付")
        self.tree.heading("time", text="時間帯")
        self.tree.heading("show_as", text="表示")
        self.tree.heading("menu", text="献立メニュー")
        self.tree.heading("detail", text="補足・内訳")

        self.tree.column("enabled", width=50, anchor=tk.CENTER)
        self.tree.column("date", width=105, anchor=tk.CENTER)
        self.tree.column("time", width=115, anchor=tk.CENTER)
        self.tree.column("show_as", width=75, anchor=tk.CENTER)
        self.tree.column("menu", width=310, anchor=tk.W)
        self.tree.column("detail", width=320, anchor=tk.W)

        y_scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(list_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky=tk.NSEW)
        y_scroll.grid(row=0, column=1, sticky=tk.NS)
        x_scroll.grid(row=1, column=0, sticky=tk.EW)
        list_frame.rowconfigure(0, weight=1)
        list_frame.columnconfigure(0, weight=1)

        self.tree.bind("<Double-1>", self._toggle_row)
        self.free_var.trace_add("write", lambda *_: self._refresh_show_as_column())

        # --- 4. 登録・削除ボタン ---
        act_frame = ttk.Frame(self, padding=(10, 4, 10, 10))
        act_frame.pack(fill=tk.X)

        self.register_btn = ttk.Button(
            act_frame,
            text="OutlookもしくはTeamsに一括登録",
            command=self._register_outlook_or_teams,
            state=tk.DISABLED,
        )
        self.register_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.ics_btn = ttk.Button(
            act_frame,
            text=".ics で保存（新しいOutlook / Web / Teams用）",
            command=self._export_ics,
            state=tk.DISABLED,
        )
        self.ics_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.delete_btn = ttk.Button(
            act_frame,
            text="登録済みを一括削除（取り消し）",
            command=self._open_bulk_delete_dialog,
        )
        self.delete_btn.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(act_frame, text="手順・注意事項", command=self._show_help).pack(side=tk.RIGHT)

    def _browse_menu(self) -> None:
        path = filedialog.askopenfilename(
            title="献立表 PDF を選択", filetypes=[("PDFファイル (*.pdf)", "*.pdf")]
        )
        if path:
            self.menu_pdf_var.set(path)

    def _browse_schedule(self) -> None:
        path = filedialog.askopenfilename(
            title="利用スケジュール PDF を選択", filetypes=[("PDFファイル (*.pdf)", "*.pdf")]
        )
        if path:
            self.sched_pdf_var.set(path)

    def _start_load(self) -> None:
        menu_path = self.menu_pdf_var.get().strip()
        sched_path = self.sched_pdf_var.get().strip()
        if not menu_path or not sched_path:
            messagebox.showwarning("入力不足", "「献立表 PDF」と「利用スケジュール PDF」の両方を選択してください。")
            return
        if not os.path.isfile(menu_path) or not os.path.isfile(sched_path):
            messagebox.showerror("ファイルエラー", "指定されたPDFファイルが見つかりません。")
            return

        self.load_btn.config(state=tk.DISABLED)
        self.register_btn.config(state=tk.DISABLED)
        self.ics_btn.config(state=tk.DISABLED)
        self.status_var.set("PDFを解析中...")
        self.tree.delete(*self.tree.get_children())

        t = threading.Thread(target=self._worker_load, args=(menu_path, sched_path), daemon=True)
        t.start()

    def _worker_load(self, menu_path: str, sched_path: str) -> None:
        try:
            data = parse_both_pdfs(menu_path, sched_path)
            self.after(0, self._on_load_success, data)
        except Exception as exc:
            self.after(0, self._on_load_error, str(exc))

    def _on_load_success(self, data: ParsedScheduleData) -> None:
        self.parsed = data
        self.load_btn.config(state=tk.NORMAL)

        if not data.groups:
            self.status_var.set("グループ・利用スケジュールを検出できませんでした。")
            messagebox.showwarning("解析結果", "\n".join(data.warnings) or "予定が見つかりませんでした。")
            return

        self.group_combo["values"] = data.groups
        self.group_var.set(data.groups[0])
        self._refresh_table()

        self.register_btn.config(state=tk.NORMAL)
        self.ics_btn.config(state=tk.NORMAL)

        if data.warnings:
            messagebox.showwarning("読み込み時の注意", "\n".join(data.warnings))

    def _on_load_error(self, message: str) -> None:
        self.load_btn.config(state=tk.NORMAL)
        self.status_var.set("読み込みに失敗しました。")
        messagebox.showerror("読み込みエラー", message)

    def _on_group_changed(self, _event=None) -> None:
        self._refresh_table()

    def _refresh_table(self) -> None:
        self.tree.delete(*self.tree.get_children())
        self.excluded_indices.clear()
        if not self.parsed:
            self.current_slots = []
            return
        grp = self.group_var.get()
        self.current_slots = list(self.parsed.slots_by_group.get(grp, []))
        show_as_label = "空き時間" if self.free_var.get() else "予定あり"

        for idx, s in enumerate(self.current_slots):
            wd = WEEKDAY_JA[s.date.weekday()]
            date_str = f"{s.date.month}/{s.date.day}({wd})"
            detail_disp = s.menu_detail.replace("\n", " ")
            self.tree.insert(
                "",
                tk.END,
                iid=str(idx),
                values=("✓", date_str, s.time_range_str, show_as_label, s.menu, detail_disp),
            )

        excluded_days = len(self.parsed.excluded_dates_by_group.get(grp, []))
        msg = (
            f"{self.parsed.year}年{self.parsed.month}月 / {grp}："
            f"利用可能 {len(self.current_slots)} 件（空欄で除外 {excluded_days} 日）"
        )
        if self.parsed.warnings:
            msg += f" ※注意 {len(self.parsed.warnings)} 件"
        self.status_var.set(msg)

    def _refresh_show_as_column(self) -> None:
        show_as_label = "空き時間" if self.free_var.get() else "予定あり"
        for iid in self.tree.get_children():
            vals = list(self.tree.item(iid, "values"))
            vals[3] = show_as_label
            self.tree.item(iid, values=vals)

    def _toggle_row(self, _event=None) -> None:
        selected = self.tree.selection()
        if not selected:
            return
        iid = selected[0]
        idx = int(iid)
        vals = list(self.tree.item(iid, "values"))
        if idx in self.excluded_indices:
            self.excluded_indices.remove(idx)
            vals[0] = "✓"
        else:
            self.excluded_indices.add(idx)
            vals[0] = "×"
        self.tree.item(iid, values=vals)

    def _selected_slots(self) -> List[LunchSlot]:
        return [s for i, s in enumerate(self.current_slots) if i not in self.excluded_indices]

    def _register_outlook_or_teams(self) -> None:
        slots = self._selected_slots()
        if not slots or not self.parsed:
            messagebox.showwarning("対象なし", "登録対象の予定がありません。")
            return

        grp = self.group_var.get()
        show_as_text = "空き時間" if self.free_var.get() else "予定あり"
        confirm = messagebox.askyesno(
            "一括登録の確認",
            f"以下の内容で Outlook / Teams の予定表に一括登録します。\n\n"
            f"・対象月：{self.parsed.year}年{self.parsed.month}月\n"
            f"・グループ：{grp}\n"
            f"・登録件数：{len(slots)} 件（空欄の日は除外済み）\n"
            f"・予定の表示：{show_as_text}\n\n"
            "※Outlook と Teams は同じ予定表を共有しているため、両方に反映されます。\n"
            "よろしいですか？",
        )
        if not confirm:
            return

        if sys.platform != "win32":
            self._offer_ics_fallback("Windows 以外の環境のため、.ics ファイル出力に切り替えます。")
            return

        self.config(cursor="watch")
        self.update_idletasks()
        try:
            added, skipped, cal_label = register_to_classic_outlook(
                slots=slots,
                title_template=self.title_tpl_var.get(),
                reminder_minutes=REMINDER_OPTIONS.get(self.reminder_var.get()),
                show_as_free=self.free_var.get(),
                location=self.location_var.get(),
            )
            messagebox.showinfo(
                "一括登録完了",
                f"Outlook / Teams 予定表への一括登録が完了しました。\n"
                f"登録先カレンダー: {cal_label}\n"
                f"新規登録: {added} 件 / 重複スキップ: {skipped} 件\n"
                f"予定の表示: {show_as_text}\n\n"
                "※間違えた場合は「登録済みを一括削除（取り消し）」ボタンでまとめて削除できます。",
            )
        except Exception as exc:
            self._offer_ics_fallback(str(exc))
        finally:
            self.config(cursor="")

    def _offer_ics_fallback(self, reason: str) -> None:
        use_ics = messagebox.askyesno(
            ".ics ファイルで登録しますか？",
            f"{reason}\n\n"
            "代わりに、新しい Outlook / Web版 / Teams に取り込める\n"
            "「.ics ファイル」を保存しますか？",
        )
        if use_ics:
            self._export_ics()

    def _export_ics(self) -> None:
        slots = self._selected_slots()
        if not slots or not self.parsed:
            messagebox.showwarning("対象なし", "登録対象の予定がありません。")
            return
        grp = self.group_var.get()
        safe_grp = grp.replace(" ", "_").replace("/", "_")
        default_name = f"lunch_{self.parsed.year}{self.parsed.month:02d}_{safe_grp}.ics"
        batch_tag = build_batch_tag(self.parsed.year, self.parsed.month)

        save_path = filedialog.asksaveasfilename(
            title=".ics ファイルを保存",
            initialfile=default_name,
            defaultextension=".ics",
            filetypes=[("iCalendar ファイル (*.ics)", "*.ics")],
        )
        if not save_path:
            return

        show_as_text = "空き時間" if self.free_var.get() else "予定あり"
        try:
            save_ics_file(
                output_path=save_path,
                slots=slots,
                title_template=self.title_tpl_var.get(),
                cal_name=f"社食スケジュール ({self.parsed.year}年{self.parsed.month}月 {grp})",
                reminder_minutes=REMINDER_OPTIONS.get(self.reminder_var.get()),
                show_as_free=self.free_var.get(),
                location=self.location_var.get(),
            )
            messagebox.showinfo(
                "保存完了",
                f"{len(slots)} 件（{show_as_text}）を .ics ファイルに保存しました。\n{save_path}\n\n"
                "【新しい Outlook / Web版 / Teams での取り込み手順】\n"
                "予定表 →「予定表を追加」→「ファイルからアップロード」→ .ics を選択して「インポート」\n\n"
                "【間違えたときに一括削除しやすくするコツ】\n"
                "・「社食スケジュール」等の専用カレンダーに取り込むと、カレンダー削除で一括消去できます。\n"
                f"・メイン予定表に取り込んだ場合は、検索欄に {batch_tag} と入力して削除できます。",
            )
        except Exception as exc:
            messagebox.showerror("保存エラー", str(exc))

    def _open_bulk_delete_dialog(self) -> None:
        if self.parsed:
            y, m = self.parsed.year, self.parsed.month
            groups = list(self.parsed.groups)
            grp = self.group_var.get()
        else:
            today = dt.date.today()
            y, m = today.year, today.month
            groups = []
            grp = ""
        BulkDeleteDialog(self, y, m, groups, grp)

    def _show_help(self) -> None:
        messagebox.showinfo(
            "使い方・取り込み手順・取り消し方法",
            "Microsoft Teams と Outlook は同じ予定表を共有しているため、\n"
            "Outlook に登録すると Teams のカレンダーにも自動で反映されます。\n\n"
            "■ 一括登録（既定の表示：空き時間）\n"
            "・クラシック Outlook for Windows：「OutlookもしくはTeamsに一括登録」ボタンでそのまま追加できます。\n"
            "・新しい Outlook / Web版 / Mac版：「.ics で保存」後、\n"
            "　予定表 →「予定表を追加」→「ファイルからアップロード」からインポートしてください。\n"
            "（※新しい Outlook は .ics のダブルクリックでは開きません）\n\n"
            "■ 間違えた場合の一括削除\n"
            "・「登録済みを一括削除（取り消し）」ボタンで対象年月を指定すると、\n"
            "　全カレンダーから社食予定を検索して一括削除できます（クラシック Outlook）。\n"
            "・新しい Outlook / Web版では、専用カレンダー削除または検索タグ\n"
            "　「[LunchScheduler:YYYY-MM]」での検索削除が利用できます。",
        )


if __name__ == "__main__":
    app = LunchSchedulerApp()
    app.mainloop()
