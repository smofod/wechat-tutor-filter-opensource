# -*- coding: utf-8 -*-
"""
微信家教单子智能筛选器（桌面版）

数据来源：直接读取微信本地数据库导出的消息快照（无需屏幕识别 / OCR / 窗口操作）
- 支持单条群消息自动拆单（No.xxx 等格式）
- 本地规则筛选（学段、科目、广州行政区及商圈识别、性别限制、最低时薪、屏蔽词）
- 命中单子看板 + 桌面右下角弹窗提醒 + 手动粘贴批量测试
"""

from __future__ import annotations

# ============ Windows 高 DPI 感知 ============
# 旧版通过 wechat_listener -> uiautomation 间接把进程设成了 PER_MONITOR_DPI_AWARE，
# 删掉屏幕识别功能后这条链断了，进程退回 DPI UNAWARE：
# Windows 会把整个窗口当位图按 125% 拉伸，界面文字发虚。
# 必须在 import tkinter 之前设置，否则 Tk 已按虚拟化 DPI 完成初始化。
import ctypes as _ctypes

try:
    _ctypes.windll.shcore.SetProcessDpiAwareness(2)  # PER_MONITOR_DPI_AWARE
except Exception:
    try:
        _ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

import functools
import json
import os
import platform
import queue
import re as _re_mod
import csv
import subprocess
import sys
import threading
import time
import traceback
import tkinter as tk
import zipfile
from datetime import datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Dict, List, Tuple

from cities_data import (
    get_all_provinces,
    get_city_districts,
    get_province_cities,
    get_province_for_city,
)
from filter_engine import (
    GRADE_STAGE_OPTIONS,
    FilterConfig,
    detect_district_and_area,
    evaluate_order,
    get_order_address_sort_key,
    get_order_grade_sort_key,
    get_order_rate_sort_key,
    get_order_subject_sort_key,
    parse_keyword_string,
)
from notifier import (
    format_batch_wecom_summary,
    format_order_wecom_card,
    push_wecom_messages_async,
    send_wecom_markdown,
    show_desktop_toast,
)
from parser import TutorOrder, extract_order_id_from_text, parse_hourly_rate, split_and_parse_orders
from storage import OrderStore, is_similar_norm, is_similar_order, make_dedup_key, precompute_order_norm
from xlsx_exporter import write_styled_xlsx


APP_VERSION = "1.7.17"  # 打包后写进标题栏和日志，方便确认对方用的是哪一版

# ── 筛选下拉的「固定项」──────────────────────────────────────────────
# 这几个下拉永远列出这些选项，跟当前有没有单子、有没有存档完全无关。
# 数据里出现了表外的新值（比如某个新科目、某个新群名），会自动追加在后面。
FIXED_SUBJECT_OPTIONS = (
    "数学", "英语", "语文", "物理", "化学", "生物", "地理", "历史",
    "政治", "道法", "科学", "奥数", "全科", "作业", "口语", "编程", "钢琴", "美术", "其他",
)

FIXED_GRADE_OPTIONS = (
    "初中及以下", "高中及以下", "幼小/学前",
    "小学(全部)", "一年级", "二年级", "三年级", "四年级", "五年级", "六年级",
    "初中(全部)", "初一", "初二", "初三",
    "高中(全部)", "高一", "高二", "高三",
    "其他/未标明",
)

FIXED_RATE_OPTIONS = (
    "200元/时以上", "150-200元/时", "120-150元/时", "100-120元/时",
    "80-100元/时", "80元以下", "自报价/未标明",
)

# 年级聚合项 → 实际命中的标准年级标签集合（用于计数与匹配）
_PRIMARY_GRADES = {"一年级", "二年级", "三年级", "四年级", "五年级", "六年级", "小学"}
_MIDDLE_GRADES = {"初一", "初二", "初三", "初中"}
_HIGH_GRADES = {"高一", "高二", "高三", "高中"}
GRADE_AGGREGATE_MAP = {
    "初中及以下": {"幼小/学前"} | _PRIMARY_GRADES | _MIDDLE_GRADES,
    "高中及以下": {"幼小/学前"} | _PRIMARY_GRADES | _MIDDLE_GRADES | _HIGH_GRADES,
    "小学(全部)": set(_PRIMARY_GRADES),
    "初中(全部)": set(_MIDDLE_GRADES),
    "高中(全部)": set(_HIGH_GRADES),
}

# 解析器会吐出裸「小学 / 初中 / 高中」，统一归到对应的聚合项，避免下拉里出现重复语义
_GRADE_LABEL_ALIAS = {"小学": "小学(全部)", "初中": "初中(全部)", "高中": "高中(全部)"}

APP_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
CONFIG_PATH = APP_DIR / "config.json"
ORDERS_STORE_PATH = APP_DIR / "orders_store.json"
APP_ICON_PATH = APP_DIR / "app_icon.ico"

# 读取范围（天）：家教单时效短，默认只看最近 30 天
# 0 = 全部历史；-1 = 今天（只算今天 0 点以后，不是「最近 24 小时」）
_MSG_DAYS_TODAY = -1
_MSG_DAYS_LABELS = {
    _MSG_DAYS_TODAY: "今天",
    3: "最近 3 天",
    7: "最近 7 天",
    15: "最近 15 天",
    30: "最近 30 天",
    0: "全部历史",
}
_MSG_DAYS_BY_LABEL = {v: k for k, v in _MSG_DAYS_LABELS.items()}
_MSG_DAYS_CUSTOM = "自定义…"
_MSG_DAYS_MANAGE = "管理自定义…"

# ============ 微信本地消息（免屏幕读取） ============
# 快照由 wechat_sync 生成。路径按「程序所在目录 → 打包资源 → 开发目录」自动定位，
# 微信数据目录与家教群也都由它自动探测，因此可以直接分享给别人用。
#
# 可选：程序目录下放一个 wechat_paths.json 可覆盖自动探测（本机多账号时才需要）
#   {"db_dir": "...\\db_storage", "data_dir": "...", "group_keyword": "家教"}
_paths_cfg = APP_DIR / "wechat_paths.json"
if _paths_cfg.exists():
    try:
        _pc = json.loads(_paths_cfg.read_text(encoding="utf-8"))
        for _key, _env in (
            ("db_dir", "WX_DB_DIR"),
            ("data_dir", "WX_DATA_DIR"),
            ("group_keyword", "WX_GROUP_KEYWORD"),
        ):
            if _pc.get(_key):
                os.environ.setdefault(_env, str(_pc[_key]))
    except Exception:  # noqa: BLE001
        pass

try:
    import wechat_sync as _wechat_sync
except Exception:  # noqa: BLE001
    _wechat_sync = None


def _snapshot_candidates() -> "tuple[Path, ...]":
    """本地消息快照的候选路径（新→旧）。"""
    if _wechat_sync is not None:
        return tuple(_wechat_sync.snapshot_paths())
    return (
        APP_DIR / "out_jiajiao" / "messages.js",
        APP_DIR / "wechat-export" / "out_jiajiao" / "messages.js",
    )

def _fmt_ts(ts) -> str:
    """时间戳 → 「12-02 00:00」这种短格式；异常值不抛异常。"""
    try:
        return datetime.fromtimestamp(int(ts)).strftime("%m-%d %H:%M")
    except (ValueError, OSError, OverflowError, TypeError):
        return "未知时间"


SAMPLE_MESSAGE = """这些都还需要简历哦！适当打折也可以接受，大家快发发！

No.648（秋季+寒假的专职单）（回）
「科目」初二数学，男
「地址」南沙东涌镇 鱼窝头美的云筑
「情况」基础中上
「要求」男女不限，专职老师
「时间」每周末一次课，时间段协商，每次400/2小时，可另外报价；应聘需自报简历、空余时间段、报价；家长说寒假也要继续上课，到时候另外协商频率与时间

No.647
「科目」初二数学，女
「地址」黄埔区珠江嘉园13栋
「情况」基础中等
「要求」有经验，女大学生
「时费」每周六下午3-5点，每次220/2小时

No.646（回）
「科目」五年级作业全科，女
「地址」西场地铁出来+骑单车5分钟
「情况」学习不太自觉，平时82-95不等
「要求」有经验，负责，女大学生，严格一点
「时费」每周一三五晚上7-9点（如需其他时间段也可备注），140/2小时，可另外报价；应聘需自报简历、空余时间段、报价

No.644（回）
「科目」贝赛斯国际学校，一年级，数学和英语，男
「地址」海珠区万胜围附近
「情况」英语和数学基础比较好，主要问题是有时比较粗心，不喜欢读题
「要求」男女不限，有经验，英语口语好一点
「时间」一周4-6次，看老师时间，每次200-240/2小时，带简历报价，也可另外报价

No.643（寒假单）
「科目」初二数学，女
「地址」黄埔区时代香树里
「情况」基础提升
「要求」有经验，女大学生
「时费」寒假10次课，时间段协商，220/2小时

No.642（回）
「科目」初三：数，化，英，语（后两门要求不高，能带着练习就好），男
「地址」越秀区东风广场
「情况」基础中等
「要求」男大学生，有经验
「时费」每周日上午9-13点，360/4小时，可另外报价

No.641
「科目」4岁，男宝宝，英语启蒙+陪玩
「地址」天河区猎德附近
「情况」尽可能全英对话，陪4岁孩子玩，或一部分中文，看情况来
「要求」女大学生，有经验，英语口语好一点，心思纯正
「时费」一周2-3次，周中晚上7.30-8.30协商，应聘自报简历、空余时间段、报价

No.640（回）
「科目」四年级KET，男
「地址」奥林匹克花园
「情况」基础一般，学习K
「要求」男女不限，有经验
「时费」每周四晚上，200-240/2小时；应聘自报简历、报价
"""


class DotCheckbutton(tk.Frame):
    """现代圆点式勾选控件（支持日间/夜间主题自适应与 BooleanVar 双向同步）。"""

    def __init__(self, parent: tk.Misc, text: str, variable: tk.BooleanVar) -> None:
        super().__init__(parent, bg="#FFFFFF", cursor="hand2")
        self.variable = variable
        self._bg = "#FFFFFF"
        self._fg = "#0F172A"
        self._ring_off = "#94A3B8"
        self._accent = "#2563EB"

        self.canvas = tk.Canvas(self, width=18, height=18, bg=self._bg, highlightthickness=0, bd=0, cursor="hand2")
        self.canvas.pack(side=tk.LEFT, padx=(0, 6))

        self.label = tk.Label(
            self,
            text=text,
            bg=self._bg,
            fg=self._fg,
            font=("Microsoft YaHei UI", 10),
            cursor="hand2",
            anchor="w",
        )
        self.label.pack(side=tk.LEFT, fill=tk.X)

        for w in (self, self.canvas, self.label):
            w.bind("<Button-1>", self._toggle)

        self.variable.trace_add("write", lambda *_: self._redraw())
        self._redraw()

    def _toggle(self, _event=None) -> None:
        self.variable.set(not bool(self.variable.get()))

    def apply_colors(self, bg: str, fg: str, ring_off: str, accent: str) -> None:
        self._bg = bg
        self._fg = fg
        self._ring_off = ring_off
        self._accent = accent
        self.configure(bg=bg)
        self.canvas.configure(bg=bg)
        self.label.configure(bg=bg, fg=fg)
        self._redraw()

    def _redraw(self) -> None:
        self.canvas.delete("all")
        checked = bool(self.variable.get())
        if checked:
            # 选中：实心主题色圆环 + 清晰居中圆点
            self.canvas.create_oval(2, 2, 16, 16, outline=self._accent, width=2, fill=self._bg)
            self.canvas.create_oval(5, 5, 13, 13, outline="", fill=self._accent)
        else:
            # 未选中：柔和空心圆圈
            self.canvas.create_oval(2, 2, 16, 16, outline=self._ring_off, width=1.6, fill=self._bg)


class MultiSelectDropdown(ttk.Button):
    """现代多选打钩下拉控件：点击弹出复选框菜单，支持实时多选、全选/清空、滚轮滚动与日夜间主题。"""

    def __init__(
        self,
        parent: tk.Misc,
        title: str,
        on_change,
        get_palette,
        on_add_item=None,
        on_delete_item=None,
    ) -> None:
        self.title = title
        self._on_change = on_change
        self._get_palette = get_palette
        self._on_add_item = on_add_item
        self._on_delete_item = on_delete_item
        self._items: List[str] = []
        self._selected: set[str] = set()
        self._hints: Dict[str, int] = {}
        self._popup: tk.Toplevel | None = None
        self._root_click_bind_id: str | None = None
        super().__init__(parent, text=f"{title} ▾", command=self._toggle_popup)

    def set_options(self, options: List[str], hints: Dict[str, int] | None = None) -> None:
        """hints: 选项 → 当前看板命中条数，仅作展示，不影响选中值。"""
        self._items = list(options)
        self._hints = dict(hints or {})
        self._selected = {x for x in self._selected if x in self._items}
        self._update_button_text()

    def get_selected(self) -> set[str]:
        return set(self._selected)

    def set_selected(self, items) -> None:
        self._selected = {x for x in items if x in self._items}
        self._update_button_text()

    def clear_selection(self) -> None:
        self._selected.clear()
        self._update_button_text()
        self._close_popup()

    def _update_button_text(self) -> None:
        n = len(self._selected)
        if n == 0:
            self.configure(text=f"{self.title} ▾", style="TButton")
        elif n == 1:
            only = next(iter(self._selected))
            short = only[:6] + ("…" if len(only) > 6 else "")
            self.configure(text=f"{self.title}:{short} ▾", style="SortAsc.TButton")
        else:
            self.configure(text=f"{self.title}:已选{n}项 ▾", style="SortAsc.TButton")

    def _toggle_popup(self) -> None:
        if self._popup is not None:
            self._close_popup()
            return
        self._open_popup()

    def _close_popup(self, _event=None) -> None:
        if self._root_click_bind_id is not None:
            try:
                self.winfo_toplevel().unbind("<Button-1>", self._root_click_bind_id)
            except Exception:
                pass
            self._root_click_bind_id = None
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None

    def _open_popup(self) -> None:
        self._close_popup()
        p = self._get_palette()
        pop = tk.Toplevel(self)
        pop.overrideredirect(True)
        pop.attributes("-topmost", True)
        self._popup = pop

        outer = tk.Frame(pop, bg=p["card_bg"], highlightbackground=p["accent"], highlightthickness=1.5)
        outer.pack(fill=tk.BOTH, expand=True)

        # 顶部快捷栏：全选 / 清空 / 完成
        bar = tk.Frame(outer, bg=p["heading_bg"], padx=6, pady=4)
        bar.pack(fill=tk.X)
        var_map: Dict[str, tk.BooleanVar] = {}

        def _sync_from_vars() -> None:
            self._selected = {opt for opt, v in var_map.items() if v.get()}
            self._update_button_text()
            self._on_change()

        def _select_all() -> None:
            for v in var_map.values():
                v.set(True)
            _sync_from_vars()

        def _clear_all() -> None:
            for v in var_map.values():
                v.set(False)
            _sync_from_vars()

        for txt, cmd in (("全选", _select_all), ("清空", _clear_all), ("完成", self._close_popup)):
            tk.Button(
                bar,
                text=txt,
                bg=p["btn_bg"],
                fg=p["text"],
                activebackground=p["btn_active"],
                activeforeground=p["text"],
                relief="flat",
                font=("Microsoft YaHei UI", 9),
                padx=8,
                pady=2,
                cursor="hand2",
                command=cmd,
            ).pack(side=tk.LEFT if txt != "完成" else tk.RIGHT, padx=(0, 4) if txt != "完成" else (4, 0))

        # 选项列表区（超过 10 项自动带滚动条）
        list_holder = tk.Frame(outer, bg=p["card_bg"])
        list_holder.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

        if not self._items:
            tk.Label(
                list_holder,
                text="（当前列表暂无可选项）",
                bg=p["card_bg"],
                fg=p["muted"],
                font=("Microsoft YaHei UI", 9),
                padx=12,
                pady=8,
            ).pack()
        else:
            use_scroll = len(self._items) > 10
            if use_scroll:
                canvas = tk.Canvas(list_holder, bg=p["card_bg"], highlightthickness=0, bd=0, width=210, height=280)
                vsb = ttk.Scrollbar(list_holder, orient=tk.VERTICAL, command=canvas.yview)
                canvas.configure(yscrollcommand=vsb.set)
                vsb.pack(side=tk.RIGHT, fill=tk.Y)
                canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
                inner = tk.Frame(canvas, bg=p["card_bg"])
                win_id = canvas.create_window((0, 0), window=inner, anchor="nw")
                inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
                canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win_id, width=e.width))
                canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))
                container = inner
            else:
                container = list_holder

            for opt in self._items:
                bv = tk.BooleanVar(value=(opt in self._selected))
                var_map[opt] = bv
                row_f = tk.Frame(container, bg=p["card_bg"])
                row_f.pack(fill=tk.X, anchor="w")
                cb = tk.Checkbutton(
                    row_f,
                    text=f" {opt}",
                    variable=bv,
                    command=_sync_from_vars,
                    bg=p["card_bg"],
                    fg=p["text"],
                    selectcolor=p["input_bg"],
                    activebackground=p["btn_active"],
                    activeforeground=p["text"],
                    font=("Microsoft YaHei UI", 10),
                    anchor="w",
                    padx=8,
                    pady=3,
                    cursor="hand2",
                )
                cb.pack(side=tk.LEFT, fill=tk.X, expand=True)
                if self._on_delete_item is not None:
                    del_btn = tk.Button(
                        row_f,
                        text="×",
                        bg=p["card_bg"],
                        fg=p["muted"],
                        activebackground=p["danger_bg"],
                        activeforeground=p["danger_fg"],
                        relief="flat",
                        bd=0,
                        font=("Microsoft YaHei UI", 10, "bold"),
                        padx=6,
                        cursor="hand2",
                        command=lambda item=opt: self._handle_delete_item(item),
                    )
                    del_btn.pack(side=tk.RIGHT)
                hint = self._hints.get(opt)
                if hint is not None:
                    tk.Label(
                        row_f,
                        text=(f"{hint} 条" if hint else "无单"),
                        bg=p["card_bg"],
                        fg=p["muted"],
                        font=("Microsoft YaHei UI", 8),
                        padx=6,
                    ).pack(side=tk.RIGHT)
                if use_scroll:
                    cb.bind("<MouseWheel>", lambda e, c=canvas: c.yview_scroll(int(-1 * (e.delta / 120)), "units"))

        # 若支持自定义添加常用词，底部显示带提示文字的输入框 + 醒目亮绿「＋ 添加常用词」按钮
        if self._on_add_item is not None:
            tk.Frame(outer, bg=p["border"], height=1).pack(fill=tk.X, pady=(2, 0))
            add_hdr = tk.Label(
                outer,
                text="➕ 添加专属常用词（永久保存）：",
                bg=p["heading_bg"],
                fg=p["tab_sel_fg"],
                font=("Microsoft YaHei UI", 9, "bold"),
                anchor="w",
                padx=8,
                pady=3,
            )
            add_hdr.pack(fill=tk.X)

            add_bar = tk.Frame(outer, bg=p["heading_bg"], padx=8, pady=6)
            add_bar.pack(fill=tk.X)
            placeholder = "输入新词后点添加..."
            add_var = tk.StringVar(value=placeholder)
            add_entry = tk.Entry(
                add_bar,
                textvariable=add_var,
                bg=p["input_bg"],
                fg=p["muted"],
                insertbackground=p["text"],
                relief="solid",
                bd=1,
                font=("Microsoft YaHei UI", 10),
                width=16,
            )
            add_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4, padx=(0, 6))

            def _on_focus_in(_e=None) -> None:
                if add_var.get() == placeholder:
                    add_var.set("")
                    add_entry.configure(fg=p["text"])

            def _on_focus_out(_e=None) -> None:
                if not add_var.get().strip():
                    add_var.set(placeholder)
                    add_entry.configure(fg=p["muted"])

            add_entry.bind("<FocusIn>", _on_focus_in)
            add_entry.bind("<FocusOut>", _on_focus_out)

            def _do_add(_event=None) -> None:
                word = add_var.get().strip()
                if not word or word == placeholder:
                    return
                self._on_add_item(word)
                self._open_popup()

            add_entry.bind("<Return>", _do_add)
            tk.Button(
                add_bar,
                text="＋ 添加",
                bg="#059669",
                fg="#FFFFFF",
                activebackground="#047857",
                activeforeground="#FFFFFF",
                relief="flat",
                font=("Microsoft YaHei UI", 10, "bold"),
                padx=12,
                pady=4,
                cursor="hand2",
                command=_do_add,
            ).pack(side=tk.RIGHT)

        pop.update_idletasks()
        self.update_idletasks()
        bx = self.winfo_rootx()
        by = self.winfo_rooty() + self.winfo_height() + 4
        pw = max(220 if self._on_add_item else 180, pop.winfo_reqwidth())
        ph = pop.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        px = max(8, min(bx, sw - pw - 12))
        py = max(8, min(by, sh - ph - 48))
        pop.geometry(f"+{px}+{py}")
        pop.lift()
        pop.bind("<Escape>", self._close_popup)
        # 延迟 120ms 绑定主窗口外部点击关闭，彻底避免 Windows 下 FocusOut 误关弹窗
        self.after(120, self._bind_outside_click)

    def _bind_outside_click(self) -> None:
        if self._popup is None:
            return
        try:
            top = self.winfo_toplevel()
            self._root_click_bind_id = top.bind("<Button-1>", self._on_outside_click, add="+")
        except Exception:
            pass

    def _on_outside_click(self, event: tk.Event) -> None:
        if self._popup is None:
            return
        try:
            x, y = event.x_root, event.y_root
            px, py = self._popup.winfo_rootx(), self._popup.winfo_rooty()
            pw, ph = self._popup.winfo_width(), self._popup.winfo_height()
            if px <= x <= px + pw and py <= y <= py + ph:
                return
            bx, by = self.winfo_rootx(), self.winfo_rooty()
            bw, bh = self.winfo_width(), self.winfo_height()
            if bx <= x <= bx + bw and by <= y <= by + bh:
                return
            self._close_popup()
        except Exception:
            self._close_popup()

    def _handle_delete_item(self, item: str) -> None:
        if self._on_delete_item is not None:
            self._on_delete_item(item)
            self._open_popup()


class SchemeDropdown(ttk.Button):
    """方案下拉选择菜单：点击展开所有方案，支持一键切换、删除多余方案、底部自定义添加新方案。"""

    def __init__(
        self,
        parent: tk.Misc,
        get_palette,
        on_select,
        on_add,
        on_delete,
    ) -> None:
        self._get_palette = get_palette
        self._on_select = on_select
        self._on_add = on_add
        self._on_delete = on_delete
        self._scheme_list: List[str] = []
        self._saved_names: set[str] = set()
        self._active: str = "方案一"
        self._popup: tk.Toplevel | None = None
        self._root_click_bind_id: str | None = None
        super().__init__(parent, text="📁 方案一 ▾", style="SortAsc.TButton", command=self._toggle_popup)

    def update_state(self, scheme_list: List[str], active: str, saved_names: set[str]) -> None:
        self._scheme_list = list(scheme_list)
        self._active = active
        self._saved_names = set(saved_names)
        mark = "✓" if active in self._saved_names else ""
        self.configure(text=f"📁 {active}{mark} ▾")

    def _toggle_popup(self) -> None:
        if self._popup is not None:
            self._close_popup()
        else:
            self._open_popup()

    def _close_popup(self, _event=None) -> None:
        if self._root_click_bind_id is not None:
            try:
                self.winfo_toplevel().unbind("<Button-1>", self._root_click_bind_id)
            except Exception:
                pass
            self._root_click_bind_id = None
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None

    def _open_popup(self) -> None:
        self._close_popup()
        p = self._get_palette()
        pop = tk.Toplevel(self)
        pop.overrideredirect(True)
        pop.attributes("-topmost", True)
        self._popup = pop

        outer = tk.Frame(pop, bg=p["card_bg"], highlightbackground=p["accent"], highlightthickness=1.5)
        outer.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            outer,
            text="选择方案（点击切换，× 删除）：",
            bg=p["heading_bg"],
            fg=p["tab_sel_fg"],
            font=("Microsoft YaHei UI", 9, "bold"),
            anchor="w",
            padx=10,
            pady=5,
        ).pack(fill=tk.X)

        list_holder = tk.Frame(outer, bg=p["card_bg"], padx=4, pady=4)
        list_holder.pack(fill=tk.BOTH, expand=True)

        for name in self._scheme_list:
            is_cur = name == self._active
            is_saved = name in self._saved_names
            row_f = tk.Frame(list_holder, bg=p["sel_bg"] if is_cur else p["card_bg"])
            row_f.pack(fill=tk.X, pady=1)

            prefix = "● " if is_cur else "   "
            suffix = " ✓" if is_saved else ""
            tk.Button(
                row_f,
                text=f"{prefix}{name}{suffix}",
                bg=p["sel_bg"] if is_cur else p["card_bg"],
                fg=p["sel_fg"] if is_cur else p["text"],
                activebackground=p["btn_active"],
                activeforeground=p["text"],
                relief="flat",
                bd=0,
                anchor="w",
                font=("Microsoft YaHei UI", 10, "bold" if is_cur else "normal"),
                padx=8,
                pady=4,
                cursor="hand2",
                command=lambda n=name: self._pick(n),
            ).pack(side=tk.LEFT, fill=tk.X, expand=True)

            if len(self._scheme_list) > 1:
                tk.Button(
                    row_f,
                    text="×",
                    bg=p["sel_bg"] if is_cur else p["card_bg"],
                    fg=p["muted"],
                    activebackground=p["danger_bg"],
                    activeforeground=p["danger_fg"],
                    relief="flat",
                    bd=0,
                    font=("Microsoft YaHei UI", 10, "bold"),
                    padx=7,
                    cursor="hand2",
                    command=lambda n=name: self._remove(n),
                ).pack(side=tk.RIGHT)

        # 底部添加新方案栏
        tk.Frame(outer, bg=p["border"], height=1).pack(fill=tk.X, pady=(2, 0))
        add_bar = tk.Frame(outer, bg=p["heading_bg"], padx=8, pady=6)
        add_bar.pack(fill=tk.X)
        placeholder = "新方案名（可留空自动命名）"
        add_var = tk.StringVar(value=placeholder)
        add_entry = tk.Entry(
            add_bar,
            textvariable=add_var,
            bg=p["input_bg"],
            fg=p["muted"],
            insertbackground=p["text"],
            relief="solid",
            bd=1,
            font=("Microsoft YaHei UI", 9),
            width=18,
        )
        add_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=3, padx=(0, 6))

        def _fi(_e=None) -> None:
            if add_var.get() == placeholder:
                add_var.set("")
                add_entry.configure(fg=p["text"])

        def _fo(_e=None) -> None:
            if not add_var.get().strip():
                add_var.set(placeholder)
                add_entry.configure(fg=p["muted"])

        add_entry.bind("<FocusIn>", _fi)
        add_entry.bind("<FocusOut>", _fo)

        def _do_add(_e=None) -> None:
            raw = add_var.get().strip()
            name = "" if raw == placeholder else raw
            self._on_add(name)
            self._open_popup()

        add_entry.bind("<Return>", _do_add)
        tk.Button(
            add_bar,
            text="＋ 添加",
            bg="#059669",
            fg="#FFFFFF",
            activebackground="#047857",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Microsoft YaHei UI", 9, "bold"),
            padx=10,
            pady=3,
            cursor="hand2",
            command=_do_add,
        ).pack(side=tk.RIGHT)

        pop.update_idletasks()
        self.update_idletasks()
        bx = self.winfo_rootx()
        by = self.winfo_rooty() + self.winfo_height() + 4
        pw = max(240, pop.winfo_reqwidth())
        ph = pop.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        pop.geometry(f"+{max(8, min(bx, sw - pw - 12))}+{max(8, min(by, sh - ph - 48))}")
        pop.lift()
        pop.bind("<Escape>", self._close_popup)
        self.after(120, self._bind_outside_click)

    def _pick(self, name: str) -> None:
        self._close_popup()
        self._on_select(name)

    def _remove(self, name: str) -> None:
        self._on_delete(name)
        self._open_popup()

    def _bind_outside_click(self) -> None:
        if self._popup is None:
            return
        try:
            self._root_click_bind_id = self.winfo_toplevel().bind("<Button-1>", self._on_outside_click, add="+")
        except Exception:
            pass

    def _on_outside_click(self, event: tk.Event) -> None:
        if self._popup is None:
            return
        try:
            x, y = event.x_root, event.y_root
            px, py = self._popup.winfo_rootx(), self._popup.winfo_rooty()
            pw, ph = self._popup.winfo_width(), self._popup.winfo_height()
            if px <= x <= px + pw and py <= y <= py + ph:
                return
            bx, by = self.winfo_rootx(), self.winfo_rooty()
            bw, bh = self.winfo_width(), self.winfo_height()
            if bx <= x <= bx + bw and by <= y <= by + bh:
                return
            self._close_popup()
        except Exception:
            self._close_popup()


class WatchIntervalDropdown(ttk.Button):
    """蹲单间隔下拉菜单：支持内置预设、自定义秒数添加，以及每条自定义间隔右侧一键 × 删除。"""

    def __init__(
        self,
        parent: tk.Misc,
        get_palette,
        format_label,
        on_select,
        on_add,
        on_delete,
        on_open=None,
    ) -> None:
        self._get_palette = get_palette
        self._format_label = format_label
        self._on_select = on_select
        self._on_add = on_add
        self._on_delete = on_delete
        self._on_open = on_open
        self._presets: List[Tuple[str, int]] = []
        self._custom_secs: List[int] = []
        self._current_sec: int = 0
        self._popup: tk.Toplevel | None = None
        self._root_click_bind_id: str | None = None
        super().__init__(parent, text="智能(15/30秒) ▾", command=self._toggle_popup)

    def update_state(
        self,
        presets: List[Tuple[str, int]],
        custom_secs: List[int],
        current_sec: int,
    ) -> None:
        self._presets = list(presets)
        preset_vals = {v for _, v in self._presets}
        self._custom_secs = sorted({int(s) for s in custom_secs if isinstance(s, int) and s >= 3 and s not in preset_vals})
        self._current_sec = int(current_sec)
        self.configure(text=f"{self._format_label(self._current_sec)} ▾")

    def _toggle_popup(self) -> None:
        if self._popup is not None:
            self._close_popup()
        else:
            self._open_popup()

    def _close_popup(self, _event=None) -> None:
        if self._root_click_bind_id is not None:
            try:
                self.winfo_toplevel().unbind("<Button-1>", self._root_click_bind_id)
            except Exception:
                pass
            self._root_click_bind_id = None
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None

    def _open_popup(self) -> None:
        self._close_popup()
        if self._on_open is not None:
            try:
                self._on_open()
            except Exception:
                pass
        p = self._get_palette()
        pop = tk.Toplevel(self)
        pop.overrideredirect(True)
        pop.attributes("-topmost", True)
        self._popup = pop

        outer = tk.Frame(pop, bg=p["card_bg"], highlightbackground=p["accent"], highlightthickness=1.5)
        outer.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            outer,
            text="选择蹲单间隔（自定义项可点 × 删除）：",
            bg=p["heading_bg"],
            fg=p["tab_sel_fg"],
            font=("Microsoft YaHei UI", 9, "bold"),
            anchor="w",
            padx=10,
            pady=5,
        ).pack(fill=tk.X)

        list_holder = tk.Frame(outer, bg=p["card_bg"], padx=4, pady=4)
        list_holder.pack(fill=tk.BOTH, expand=True)

        for lbl, sec in self._presets:
            is_cur = sec == self._current_sec
            row_f = tk.Frame(list_holder, bg=p["sel_bg"] if is_cur else p["card_bg"])
            row_f.pack(fill=tk.X, pady=1)
            prefix = "● " if is_cur else "   "
            tk.Button(
                row_f,
                text=f"{prefix}{lbl}",
                bg=p["sel_bg"] if is_cur else p["card_bg"],
                fg=p["sel_fg"] if is_cur else p["text"],
                activebackground=p["btn_active"],
                activeforeground=p["text"],
                relief="flat",
                bd=0,
                anchor="w",
                font=("Microsoft YaHei UI", 9, "bold" if is_cur else "normal"),
                padx=8,
                pady=3,
                cursor="hand2",
                command=lambda s=sec: self._pick(s),
            ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        if self._custom_secs:
            tk.Frame(list_holder, bg=p["border"], height=1).pack(fill=tk.X, pady=(4, 3))
            for sec in self._custom_secs:
                is_cur = sec == self._current_sec
                row_f = tk.Frame(list_holder, bg=p["sel_bg"] if is_cur else p["card_bg"])
                row_f.pack(fill=tk.X, pady=1)
                prefix = "● " if is_cur else "   "
                lbl = self._format_label(sec)
                tk.Button(
                    row_f,
                    text=f"{prefix}{lbl}",
                    bg=p["sel_bg"] if is_cur else p["card_bg"],
                    fg=p["sel_fg"] if is_cur else p["text"],
                    activebackground=p["btn_active"],
                    activeforeground=p["text"],
                    relief="flat",
                    bd=0,
                    anchor="w",
                    font=("Microsoft YaHei UI", 9, "bold" if is_cur else "normal"),
                    padx=8,
                    pady=3,
                    cursor="hand2",
                    command=lambda s=sec: self._pick(s),
                ).pack(side=tk.LEFT, fill=tk.X, expand=True)

                tk.Button(
                    row_f,
                    text="×",
                    bg=p["sel_bg"] if is_cur else p["card_bg"],
                    fg=p["muted"],
                    activebackground=p["danger_bg"],
                    activeforeground=p["danger_fg"],
                    relief="flat",
                    bd=0,
                    font=("Microsoft YaHei UI", 10, "bold"),
                    padx=8,
                    cursor="hand2",
                    command=lambda s=sec: self._remove(s),
                ).pack(side=tk.RIGHT)

        # 底部自定义秒数输入栏
        tk.Frame(outer, bg=p["border"], height=1).pack(fill=tk.X, pady=(2, 0))
        add_bar = tk.Frame(outer, bg=p["heading_bg"], padx=8, pady=6)
        add_bar.pack(fill=tk.X)
        placeholder = "自定义秒数 (3-3600)"
        add_var = tk.StringVar(value=placeholder)
        add_entry = tk.Entry(
            add_bar,
            textvariable=add_var,
            bg=p["input_bg"],
            fg=p["muted"],
            insertbackground=p["text"],
            relief="solid",
            bd=1,
            font=("Microsoft YaHei UI", 9),
            width=16,
        )
        add_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=3, padx=(0, 6))

        err_var = tk.StringVar(value="")
        err_lbl = tk.Label(
            outer,
            textvariable=err_var,
            bg=p["heading_bg"],
            fg="#EF4444",
            font=("Microsoft YaHei UI", 8),
            anchor="w",
            padx=8,
        )

        def _fi(_e=None) -> None:
            if add_var.get() == placeholder:
                add_var.set("")
                add_entry.configure(fg=p["text"])

        def _fo(_e=None) -> None:
            if not add_var.get().strip():
                add_var.set(placeholder)
                add_entry.configure(fg=p["muted"])

        add_entry.bind("<FocusIn>", _fi)
        add_entry.bind("<FocusOut>", _fo)

        def _do_add(_e=None) -> None:
            raw = add_var.get().strip()
            if raw == placeholder or not raw.isdigit() or not (3 <= int(raw) <= 3600):
                err_var.set("请输入 3–3600 之间的整数秒数")
                err_lbl.pack(fill=tk.X, pady=(0, 4))
                return
            sec = int(raw)
            self._close_popup()
            self._on_add(sec)

        add_entry.bind("<Return>", _do_add)
        tk.Button(
            add_bar,
            text="＋ 添加",
            bg="#059669",
            fg="#FFFFFF",
            activebackground="#047857",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Microsoft YaHei UI", 9, "bold"),
            padx=10,
            pady=3,
            cursor="hand2",
            command=_do_add,
        ).pack(side=tk.RIGHT)

        pop.update_idletasks()
        self.update_idletasks()
        bx = self.winfo_rootx()
        by = self.winfo_rooty() + self.winfo_height() + 4
        pw = max(230, pop.winfo_reqwidth())
        ph = pop.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        pop.geometry(f"+{max(8, min(bx, sw - pw - 12))}+{max(8, min(by, sh - ph - 48))}")
        pop.lift()
        pop.bind("<Escape>", self._close_popup)
        self.after(120, self._bind_outside_click)

    def _pick(self, sec: int) -> None:
        self._close_popup()
        self._on_select(sec)

    def _remove(self, sec: int) -> None:
        self._on_delete(sec)
        self._open_popup()

    def _bind_outside_click(self) -> None:
        if self._popup is None:
            return
        try:
            self._root_click_bind_id = self.winfo_toplevel().bind("<Button-1>", self._on_outside_click, add="+")
        except Exception:
            pass

    def _on_outside_click(self, event: tk.Event) -> None:
        if self._popup is None:
            return
        try:
            x, y = event.x_root, event.y_root
            px, py = self._popup.winfo_rootx(), self._popup.winfo_rooty()
            pw, ph = self._popup.winfo_width(), self._popup.winfo_height()
            if px <= x <= px + pw and py <= y <= py + ph:
                return
            bx, by = self.winfo_rootx(), self.winfo_rooty()
            bw, bh = self.winfo_width(), self.winfo_height()
            if bx <= x <= bx + bw and by <= y <= by + bh:
                return
            self._close_popup()
        except Exception:
            self._close_popup()


class ProvinceDropdown(ttk.Button):
    """省份/直辖市下拉选择器（先选省份，再联动城市与行政区）。"""

    def __init__(
        self,
        parent: tk.Widget,
        current_province: str,
        get_palette,
        on_select,
    ) -> None:
        self._province = current_province or "广东"
        self._get_palette = get_palette
        self._on_select = on_select
        self._all_provinces = get_all_provinces()
        self._popup: tk.Toplevel | None = None
        self._root_click_bind_id: str | None = None
        super().__init__(parent, text=f"🗺️ {self._province} ▾", style="SortAsc.TButton", command=self._toggle_popup)

    def set_province(self, province: str) -> None:
        self._province = (province or "广东").strip()
        self.configure(text=f"🗺️ {self._province} ▾")

    def get_province(self) -> str:
        return self._province

    def _toggle_popup(self) -> None:
        if self._popup is not None:
            self._close_popup()
            return
        self._open_popup()

    def _close_popup(self, _event=None) -> None:
        if self._root_click_bind_id is not None:
            try:
                self.winfo_toplevel().unbind("<Button-1>", self._root_click_bind_id)
            except Exception:
                pass
            self._root_click_bind_id = None
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None

    def _open_popup(self) -> None:
        self._close_popup()
        p = self._get_palette()
        pop = tk.Toplevel(self)
        pop.overrideredirect(True)
        pop.attributes("-topmost", True)
        self._popup = pop

        outer = tk.Frame(pop, bg=p["card_bg"], highlightbackground=p["accent"], highlightthickness=1.5)
        outer.pack(fill=tk.BOTH, expand=True)

        top_bar = tk.Frame(outer, bg=p["heading_bg"], padx=8, pady=6)
        top_bar.pack(fill=tk.X)
        tk.Label(
            top_bar,
            text="🔍",
            bg=p["heading_bg"],
            fg=p["muted"],
            font=("Microsoft YaHei UI", 10),
        ).pack(side=tk.LEFT, padx=(0, 4))

        placeholder = "搜索省份（如 浙江 / 四川 / 北京）"
        search_var = tk.StringVar(value=placeholder)
        search_entry = tk.Entry(
            top_bar,
            textvariable=search_var,
            bg=p["input_bg"],
            fg=p["muted"],
            insertbackground=p["text"],
            relief="solid",
            bd=1,
            font=("Microsoft YaHei UI", 9),
            width=24,
        )
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=3)

        grid_wrap = tk.Frame(outer, bg=p["card_bg"], padx=6, pady=6)
        grid_wrap.pack(fill=tk.BOTH, expand=True)

        current_matches: List[str] = []

        def _render_provinces(keyword: str = "") -> None:
            for child in grid_wrap.winfo_children():
                child.destroy()
            kw = keyword.strip()
            if kw == placeholder:
                kw = ""
            for suf in ("省", "市", "自治区"):
                if kw.endswith(suf) and len(kw) > len(suf):
                    kw = kw[: -len(suf)]
                    break
            matched = [pr for pr in self._all_provinces if not kw or kw in pr]
            current_matches[:] = matched

            if not matched:
                tk.Label(
                    grid_wrap,
                    text="未找到匹配省份",
                    bg=p["card_bg"],
                    fg=p["muted"],
                    font=("Microsoft YaHei UI", 9),
                    pady=12,
                ).pack(fill=tk.X)
                return

            cols = 4
            for idx, pname in enumerate(matched):
                is_cur = pname == self._province
                tk.Button(
                    grid_wrap,
                    text=pname,
                    bg=p["accent"] if is_cur else p["btn_bg"],
                    fg="#FFFFFF" if is_cur else p["text"],
                    activebackground=p["accent"],
                    activeforeground="#FFFFFF",
                    relief="flat",
                    bd=0,
                    font=("Microsoft YaHei UI", 9, "bold" if is_cur else "normal"),
                    width=7,
                    pady=4,
                    cursor="hand2",
                    command=lambda pr=pname: self._pick(pr),
                ).grid(row=idx // cols, column=idx % cols, padx=3, pady=3, sticky="ew")

        def _fi(_e=None) -> None:
            if search_var.get() == placeholder:
                search_var.set("")
                search_entry.configure(fg=p["text"])

        def _fo(_e=None) -> None:
            if not search_var.get().strip():
                search_var.set(placeholder)
                search_entry.configure(fg=p["muted"])

        search_entry.bind("<FocusIn>", _fi)
        search_entry.bind("<FocusOut>", _fo)
        search_entry.bind("<KeyRelease>", lambda _e: _render_provinces(search_var.get()))
        search_entry.bind("<Return>", lambda _e: self._pick(current_matches[0]) if current_matches else None)

        _render_provinces("")

        pop.update_idletasks()
        self.update_idletasks()
        bx = self.winfo_rootx()
        by = self.winfo_rooty() + self.winfo_height() + 4
        pw = max(296, pop.winfo_reqwidth())
        ph = pop.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        pop.geometry(f"+{max(8, min(bx, sw - pw - 12))}+{max(8, min(by, sh - ph - 48))}")
        pop.lift()
        pop.bind("<Escape>", self._close_popup)
        self.after(120, self._bind_outside_click)

    def _pick(self, province: str) -> None:
        self._close_popup()
        self.set_province(province)
        self._on_select(province)

    def _bind_outside_click(self) -> None:
        if self._popup is None:
            return
        try:
            self._root_click_bind_id = self.winfo_toplevel().bind("<Button-1>", self._on_outside_click, add="+")
        except Exception:
            pass

    def _on_outside_click(self, event: tk.Event) -> None:
        if self._popup is None:
            return
        try:
            x, y = event.x_root, event.y_root
            px, py = self._popup.winfo_rootx(), self._popup.winfo_rooty()
            pw, ph = self._popup.winfo_width(), self._popup.winfo_height()
            if px <= x <= px + pw and py <= y <= py + ph:
                return
            bx, by = self.winfo_rootx(), self.winfo_rooty()
            bw, bh = self.winfo_width(), self.winfo_height()
            if bx <= x <= bx + bw and by <= y <= by + bh:
                return
            self._close_popup()
        except Exception:
            self._close_popup()


class CityDropdown(ttk.Button):
    """城市下拉选择器：只显示当前所选省份下辖的城市（联动行政区筛选）。"""

    def __init__(
        self,
        parent: tk.Widget,
        current_province: str,
        current_city: str,
        get_palette,
        on_select,
    ) -> None:
        self._province = current_province or "广东"
        self._city = current_city or "广州"
        self._cities = get_province_cities(self._province) or [self._city]
        self._get_palette = get_palette
        self._on_select = on_select
        self._popup: tk.Toplevel | None = None
        self._root_click_bind_id: str | None = None
        super().__init__(parent, text=f"🏙️ {self._city} ▾", style="SortAsc.TButton", command=self._toggle_popup)

    def set_province_and_city(self, province: str, city: str) -> None:
        self._province = (province or "广东").strip()
        self._cities = get_province_cities(self._province) or [city or "广州"]
        self._city = city if city in self._cities else self._cities[0]
        self.configure(text=f"🏙️ {self._city} ▾")

    def set_city(self, city: str) -> None:
        self._city = (city or "广州").strip()
        self.configure(text=f"🏙️ {self._city} ▾")

    def get_city(self) -> str:
        return self._city

    def _toggle_popup(self) -> None:
        if self._popup is not None:
            self._close_popup()
            return
        self._open_popup()

    def _close_popup(self, _event=None) -> None:
        if self._root_click_bind_id is not None:
            try:
                self.winfo_toplevel().unbind("<Button-1>", self._root_click_bind_id)
            except Exception:
                pass
            self._root_click_bind_id = None
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None

    def _open_popup(self) -> None:
        self._close_popup()
        p = self._get_palette()
        pop = tk.Toplevel(self)
        pop.overrideredirect(True)
        pop.attributes("-topmost", True)
        self._popup = pop

        outer = tk.Frame(pop, bg=p["card_bg"], highlightbackground=p["accent"], highlightthickness=1.5)
        outer.pack(fill=tk.BOTH, expand=True)

        hdr = tk.Label(
            outer,
            text=f"📍 {self._province} 下辖城市（共 {len(self._cities)} 个）",
            bg=p["heading_bg"],
            fg=p["muted"],
            font=("Microsoft YaHei UI", 8, "bold"),
            anchor="w",
            padx=8,
            pady=5,
        )
        hdr.pack(fill=tk.X)

        grid_wrap = tk.Frame(outer, bg=p["card_bg"], padx=6, pady=6)
        grid_wrap.pack(fill=tk.BOTH, expand=True)

        cols = min(4, max(1, len(self._cities)))
        for idx, cname in enumerate(self._cities):
            is_cur = cname == self._city
            tk.Button(
                grid_wrap,
                text=cname,
                bg=p["accent"] if is_cur else p["btn_bg"],
                fg="#FFFFFF" if is_cur else p["text"],
                activebackground=p["accent"],
                activeforeground="#FFFFFF",
                relief="flat",
                bd=0,
                font=("Microsoft YaHei UI", 9, "bold" if is_cur else "normal"),
                width=7,
                pady=4,
                cursor="hand2",
                command=lambda c=cname: self._pick(c),
            ).grid(row=idx // cols, column=idx % cols, padx=3, pady=3, sticky="ew")

        pop.update_idletasks()
        self.update_idletasks()
        bx = self.winfo_rootx()
        by = self.winfo_rooty() + self.winfo_height() + 4
        pw = max(180, pop.winfo_reqwidth())
        ph = pop.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        pop.geometry(f"+{max(8, min(bx, sw - pw - 12))}+{max(8, min(by, sh - ph - 48))}")
        pop.lift()
        pop.bind("<Escape>", self._close_popup)
        self.after(120, self._bind_outside_click)

    def _pick(self, city: str) -> None:
        self._close_popup()
        self.set_city(city)
        self._on_select(city)

    def _bind_outside_click(self) -> None:
        if self._popup is None:
            return
        try:
            self._root_click_bind_id = self.winfo_toplevel().bind("<Button-1>", self._on_outside_click, add="+")
        except Exception:
            pass

    def _on_outside_click(self, event: tk.Event) -> None:
        if self._popup is None:
            return
        try:
            x, y = event.x_root, event.y_root
            px, py = self._popup.winfo_rootx(), self._popup.winfo_rooty()
            pw, ph = self._popup.winfo_width(), self._popup.winfo_height()
            if px <= x <= px + pw and py <= y <= py + ph:
                return
            bx, by = self.winfo_rootx(), self.winfo_rooty()
            bw, bh = self.winfo_width(), self.winfo_height()
            if bx <= x <= bx + bw and by <= y <= by + bh:
                return
            self._close_popup()
        except Exception:
            self._close_popup()


class TutorFilterApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"微信家教单子智能筛选器 v{APP_VERSION}")
        if APP_ICON_PATH.exists():
            try:
                self.root.iconbitmap(default=str(APP_ICON_PATH))
            except Exception:
                pass
        self._fit_window()
        self._local_refresh_running: bool = False
        self._local_refresh_cancelled: bool = False
        self._local_import_running: bool = False
        self._local_import_cancel_event = threading.Event()
        self.root.bind("<Escape>", self._on_root_escape, add="+")

        self.config = FilterConfig.load(CONFIG_PATH)
        self.store = OrderStore(ORDERS_STORE_PATH)
        self.store.load()
        if self.store.load_error:
            # 延后弹出，先让主窗口画出来，避免弹窗背后一片空白
            self.root.after(600, self._warn_store_load_error)
        self.matched_orders: Dict[str, TutorOrder] = {}  # tree_iid -> TutorOrder
        self.matched_notes: Dict[str, List[str]] = {}  # tree_iid -> notes
        # 本次蹲单真正新读到的单子的去重键。颜色不再区分新旧（统一按重点关键词上色），
        # 这个集合只用来让「新到但不符合当前筛选」的单子垫底显示、而不是被隐藏。
        self._watch_arrived: set = set()
        # 蹲单新到、但还没被「💾 保存蹲单记录」收进记录里的单子。
        # 保存后就把这段清空，避免同一条单子被存进两份记录。
        self._watch_pending_save: List[Tuple[TutorOrder, List[str]]] = []
        # 本次蹲单从开始到现在的起止时刻，写记录时用来说明「蹲了多久」
        self._watch_started_at: float = 0.0
        # 当前有没有设筛选栏/排序。只影响状态栏要不要报「命中 N 条」，与行颜色无关。
        self._filters_active = False
        self._watch_running = False
        self._watch_stop = threading.Event()
        self._watch_thread: Optional[threading.Thread] = None
        self._watch_watermark = 0.0        # 上次成功检查的时刻（秒）
        # 「历史分界线」：点过「清空列表」之后，蹲单只读这个时刻之后的消息。
        # 否则下一轮回看 10 分钟时，刚被清掉的单子会原样再长回来。
        self._watch_floor_ts = float(getattr(self.store, "history_floor_ts", 0.0) or 0.0)
        self._watch_session_new = 0        # 本次蹲单累计新增单数
        self._watch_session_hit = 0        # 本次蹲单累计命中数
        self._watch_round_new = 0          # 本轮新增
        self._watch_round_hit = 0          # 本轮命中
        self._watch_fail_streak = 0
        self._watch_next_at = 0.0
        self._watch_import_pending = False
        self.fav_orders: Dict[str, Tuple[str, TutorOrder, List[str]]] = {}  # fav_iid -> (dedup_key, order, notes)
        self.sort_factors: List[Tuple[str, bool]] = []  # [(mode, descending), ...] 按点击先后叠加多因子排序
        self.sort_buttons: Dict[str, ttk.Button] = {}
        self._sort_btn_labels: Dict[str, str] = {
            "smart": "🧠 智能",
            "keyword": "🔥 关键词",
            "source_group": "👥 来源群",
            "address": "📍 区/地址",
            "rate": "💰 时薪",
            "subject": "📚 科目",
            "grade": "🎓 年级",
            "time": "🕒 时间",
        }
        self.event_queue: "queue.Queue[Tuple[str, object]]" = queue.Queue()
        self._last_clipboard: str = ""
        self._archive_sessions_map: Dict[str, dict] = {}
        self._archive_orders_map: Dict[str, Tuple[TutorOrder, List[str]]] = {}
        self._archive_sort_col: str = "session_no"
        self._archive_sort_desc: bool = True
        self._cell_popup: tk.Toplevel | None = None
        self._inline_apply_after_id: str | None = None
        self._hover_key: Tuple[int, str, str] | None = None
        self._hover_after_id: str | None = None
        self._dot_checks: List[DotCheckbutton] = []

        self._setup_style()
        self._build_ui()
        # 不再按系统时间自动切换，默认夜间模式并记住用户手动切换的选择
        self._apply_theme(self.config.theme_mode if self.config.theme_mode in ("light", "dark") else "dark")
        self._load_config_to_form()
        self._restore_saved_orders()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(200, self._process_queue)
        self.root.after(1200, self._poll_clipboard)
        self.root.after(500, self._maybe_show_welcome_guide)

        self._append_log(f"程序已启动（v{APP_VERSION}，本地消息模式，不读取屏幕）。")
        self._append_log("点「📲 导入微信本地消息」即可从微信数据库快照拆单筛选；新消息点「🔄 刷新快照」。")
        # 界面建完才知道内容真实需求宽度：高 DPI（125%/150%）下字体变大，窗口要跟着加宽
        self._fit_window_to_content()

    def _fit_window(self) -> None:
        """按屏幕大小决定初始窗口，避免小屏或高缩放下窗口超出屏幕。"""
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        w = min(1320, max(960, sw - 80))
        h = min(820, max(600, sh - 120))
        self._win_box = (w, h, sw, sh)
        self.root.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}")
        # 最小尺寸不能超过屏幕，否则小屏上拉不到底
        self.root.minsize(min(1080, w), min(680, h))

    def _fit_window_to_content(self) -> None:
        """内容明显比窗口宽时（高 DPI 字体放大）把窗口加宽，屏幕放不下就顶到屏幕边。

        只在高 DPI 明显放不下时才加宽：普通 100% 缩放下内容本来就会自己压缩，
        贸然加宽反而破坏用户熟悉的 1320 布局。
        """
        try:
            self.root.update_idletasks()
            need_w = self.root.winfo_reqwidth()
            w, h, sw, sh = self._win_box
            if need_w <= int(w * 1.15):
                return
            want = min(need_w + 4, max(w, sw - 40))
            if want > w + 2:
                self._win_box = (want, h, sw, sh)
                self.root.geometry(
                    f"{want}x{h}+{max(0, (sw - want) // 2)}+{max(0, (sh - h) // 3)}"
                )
        except Exception:  # noqa: BLE001
            pass

    def _setup_style(self) -> None:
        self.style = ttk.Style(self.root)
        try:
            self.style.theme_use("clam")
        except Exception:
            pass
        self.root.option_add("*Font", ("Microsoft YaHei UI", 10))

    def _get_palette(self, mode: str) -> Dict[str, str]:
        if mode == "dark":
            return {
                "page_bg": "#0B1120",
                "card_bg": "#1E293B",
                "input_bg": "#0F172A",
                "border": "#334155",
                "text": "#F1F5F9",
                "subtext": "#CBD5E1",
                "muted": "#94A3B8",
                "header_bg": "#020617",
                "badge_bg": "#1E293B",
                "tab_bg": "#0F172A",
                "tab_fg": "#94A3B8",
                "tab_sel_fg": "#60A5FA",
                "btn_bg": "#1E293B",
                "btn_active": "#334155",
                "accent": "#3B82F6",
                "accent_active": "#2563EB",
                "danger_bg": "#450A0A",
                "danger_fg": "#FCA5A5",
                "danger_border": "#7F1D1D",
                "odd_row": "#162032",
                "even_row": "#1E293B",
                "sel_bg": "#1D4ED8",
                "sel_fg": "#FFFFFF",
                "hl_bg": "#451A03",
                "hl_fg": "#FDE047",
                "heading_bg": "#0F172A",
                "heading_fg": "#E2E8F0",
                "scroll_bg": "#475569",
                "scroll_trough": "#0F172A",
                "text_bg": "#0F172A",
                "text_fg": "#E2E8F0",
                "pb_trough": "#334155",
            }
        return {
            "page_bg": "#F1F5F9",
            "card_bg": "#FFFFFF",
            "input_bg": "#F8FAFC",
            "border": "#E2E8F0",
            "text": "#0F172A",
            "subtext": "#334155",
            "muted": "#64748B",
            "header_bg": "#0F172A",
            "badge_bg": "#1E293B",
            "tab_bg": "#E2E8F0",
            "tab_fg": "#475569",
            "tab_sel_fg": "#2563EB",
            "btn_bg": "#FFFFFF",
            "btn_active": "#F1F5F9",
            "accent": "#2563EB",
            "accent_active": "#1D4ED8",
            "danger_bg": "#FEF2F2",
            "danger_fg": "#DC2626",
            "danger_border": "#FECACA",
            "odd_row": "#F8FAFC",
            "even_row": "#FFFFFF",
            "sel_bg": "#DBEAFE",
            "sel_fg": "#1E3A8A",
            "hl_bg": "#FEF3C7",
            "hl_fg": "#B45309",
            "heading_bg": "#F8FAFC",
            "heading_fg": "#334155",
            "scroll_bg": "#CBD5E1",
            "scroll_trough": "#F1F5F9",
            "text_bg": "#F8FAFC",
            "text_fg": "#0F172A",
            "pb_trough": "#E2E8F0",
        }

    def _apply_theme(self, mode: str) -> None:
        mode = "dark" if mode == "dark" else "light"
        self.config.theme_mode = mode
        p = self._get_palette(mode)
        style = self.style
        body_font = ("Microsoft YaHei UI", 10)
        bold_font = ("Microsoft YaHei UI", 10, "bold")
        section_font = ("Microsoft YaHei UI", 11, "bold")
        table_font = ("Microsoft YaHei UI", 11)
        table_head_font = ("Microsoft YaHei UI", 10, "bold")
        muted_font = ("Microsoft YaHei UI", 8)

        self.root.configure(bg=p["page_bg"])
        style.configure(".", background=p["page_bg"], foreground=p["text"], font=body_font)
        style.configure("TFrame", background=p["page_bg"])
        style.configure("Card.TFrame", background=p["card_bg"])
        style.configure("TPanedwindow", background=p["page_bg"])
        style.configure("Sash", sashthickness=7, background=p["border"])

        style.configure(
            "TLabelframe",
            background=p["card_bg"],
            bordercolor=p["border"],
            borderwidth=1,
            relief="solid",
        )
        style.configure(
            "TLabelframe.Label",
            background=p["card_bg"],
            foreground=p["text"],
            font=section_font,
        )
        style.configure("TLabel", background=p["card_bg"], foreground=p["text"], font=body_font)
        style.configure("Muted.TLabel", background=p["card_bg"], foreground=p["muted"], font=muted_font)
        style.configure("TCheckbutton", background=p["card_bg"], foreground=p["text"], font=body_font)
        style.map("TCheckbutton", background=[("active", p["card_bg"])])

        style.configure(
            "TEntry",
            fieldbackground=p["input_bg"],
            foreground=p["text"],
            insertcolor=p["text"],
            bordercolor=p["border"],
            lightcolor=p["accent"],
            darkcolor=p["border"],
            padding=(8, 6),
            font=body_font,
        )
        style.configure(
            "TCombobox",
            fieldbackground=p["input_bg"],
            background=p["border"],
            foreground=p["text"],
            bordercolor=p["border"],
            padding=(8, 6),
            font=body_font,
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", p["input_bg"])],
            foreground=[("readonly", p["text"])],
        )
        style.configure(
            "TSpinbox",
            fieldbackground=p["input_bg"],
            foreground=p["text"],
            bordercolor=p["border"],
            padding=(6, 4),
            font=body_font,
        )

        style.configure(
            "TButton",
            background=p["btn_bg"],
            foreground=p["text"],
            bordercolor=p["border"],
            borderwidth=1,
            padding=(12, 6),
            font=body_font,
        )
        style.map(
            "TButton",
            background=[("active", p["btn_active"]), ("pressed", p["border"]), ("disabled", p["input_bg"])],
            foreground=[("disabled", p["muted"])],
        )
        style.configure(
            "Accent.TButton",
            background=p["accent"],
            foreground="#FFFFFF",
            bordercolor=p["accent"],
            borderwidth=1,
            padding=(14, 7),
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.map(
            "Accent.TButton",
            background=[("active", p["accent_active"]), ("pressed", p["accent_active"])],
        )
        style.configure(
            "Danger.TButton",
            background=p["danger_bg"],
            foreground=p["danger_fg"],
            bordercolor=p["danger_border"],
            borderwidth=1,
            padding=(12, 6),
            font=body_font,
        )
        style.map("Danger.TButton", background=[("active", p["danger_border"])])
        style.configure(
            "SortAsc.TButton",
            background="#2563EB",
            foreground="#FFFFFF",
            bordercolor="#1D4ED8",
            borderwidth=1,
            padding=(10, 6),
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.map("SortAsc.TButton", background=[("active", "#1D4ED8"), ("pressed", "#1E40AF")])
        style.configure(
            "SortDesc.TButton",
            background="#D97706",
            foreground="#FFFFFF",
            bordercolor="#B45309",
            borderwidth=1,
            padding=(10, 6),
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.map("SortDesc.TButton", background=[("active", "#B45309"), ("pressed", "#92400E")])
        style.configure(
            "Refresh.TButton",
            background="#059669",
            foreground="#FFFFFF",
            bordercolor="#047857",
            borderwidth=1,
            padding=(12, 7),
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.map("Refresh.TButton", background=[("active", "#047857"), ("pressed", "#065F46")])
        # 手机推送按钮：开启=醒目翠绿，未开启=醒目橙黄，和弹窗内开关卡片颜色保持一致
        style.configure(
            "WeComOn.TButton",
            background="#10B981",
            foreground="#FFFFFF",
            bordercolor="#059669",
            borderwidth=1,
            padding=(12, 7),
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.map("WeComOn.TButton", background=[("active", "#059669"), ("pressed", "#047857")])
        style.configure(
            "WeComOff.TButton",
            background="#D97706",
            foreground="#FFFFFF",
            bordercolor="#B45309",
            borderwidth=1,
            padding=(12, 7),
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.map("WeComOff.TButton", background=[("active", "#B45309"), ("pressed", "#92400E")])

        style.configure("TNotebook", background=p["page_bg"], borderwidth=0, tabmargins=(2, 4, 2, 0))
        style.configure(
            "TNotebook.Tab",
            background=p["tab_bg"],
            foreground=p["tab_fg"],
            padding=(14, 9),
            borderwidth=0,
            font=body_font,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", p["card_bg"]), ("active", p["btn_active"])],
            foreground=[("selected", p["tab_sel_fg"]), ("active", p["text"])],
            font=[("selected", ("Microsoft YaHei UI", 10, "bold"))],
        )

        style.configure(
            "Treeview",
            background=p["card_bg"],
            fieldbackground=p["card_bg"],
            foreground=p["text"],
            rowheight=36,
            bordercolor=p["border"],
            borderwidth=1,
            font=table_font,
        )
        style.map(
            "Treeview",
            background=[("selected", p["sel_bg"])],
            foreground=[("selected", p["sel_fg"])],
        )
        style.configure(
            "Treeview.Heading",
            background=p["heading_bg"],
            foreground=p["heading_fg"],
            bordercolor=p["border"],
            borderwidth=1,
            padding=(8, 8),
            font=table_head_font,
            relief="flat",
        )
        style.map("Treeview.Heading", background=[("active", p["btn_active"])])

        style.configure(
            "Vertical.TScrollbar",
            background=p["scroll_bg"],
            troughcolor=p["scroll_trough"],
            bordercolor=p["scroll_trough"],
            arrowcolor=p["muted"],
            width=10,
        )
        style.map("Vertical.TScrollbar", background=[("active", p["muted"])])

        # 更新原生 tk 控件颜色
        if hasattr(self, "top_header"):
            self.top_header.configure(bg=p["header_bg"])
            self.header_title_lbl.configure(bg=p["header_bg"])
            self.header_sub_lbl.configure(bg=p["header_bg"])
            self.header_badge_lbl.configure(bg=p["badge_bg"])
            self.theme_toggle_btn.configure(
                text="☀️ 日间模式" if mode == "dark" else "🌙 夜间模式",
                bg=p["badge_bg"],
                fg="#FDE047" if mode == "dark" else "#E2E8F0",
                activebackground=p["border"],
                activeforeground="#FFFFFF",
            )
            if hasattr(self, "guide_open_btn"):
                self.guide_open_btn.configure(
                    bg="#F59E0B",
                    fg="#0F172A",
                    activebackground="#D97706",
                    activeforeground="#FFFFFF",
                    highlightbackground="#FDE047",
                    highlightcolor="#FDE047",
                )
        if hasattr(self, "left_canvas"):
            self.left_canvas.configure(bg=p["page_bg"])

        hl_palettes = (
            {
                "hl_5": ("#7F1D1D", "#FEF08A", ("Microsoft YaHei UI", 11, "bold")),
                "hl_4": ("#7C2D12", "#FDBA74", ("Microsoft YaHei UI", 11, "bold")),
                "hl_3": ("#5C3409", "#FDE047", ("Microsoft YaHei UI", 11, "bold")),
                "hl_2": ("#3B2F12", "#FEF9C3", ("Microsoft YaHei UI", 11)),
                # 最浅一档原来是橄榄绿底色 + 黄绿字，暗色主题下看着发绿，被误认成"还有绿色"。
                # 改成暖棕底 + 沙黄字，五个档位统一在黄/琥珀色系里，不再有任何绿味。
                "hl_1": ("#2C2416", "#E9DFB0", ("Microsoft YaHei UI", 11)),
            }
            if mode == "dark"
            else {
                "hl_5": ("#FCA5A5", "#7F1D1D", ("Microsoft YaHei UI", 11, "bold")),
                "hl_4": ("#FDBA74", "#7C2D12", ("Microsoft YaHei UI", 11, "bold")),
                "hl_3": ("#FDE047", "#713F12", ("Microsoft YaHei UI", 11, "bold")),
                "hl_2": ("#FEF3C7", "#92400E", ("Microsoft YaHei UI", 11)),
                "hl_1": ("#FEFCE8", "#A16207", ("Microsoft YaHei UI", 11)),
            }
        )
        for tv in ("tree", "fav_tree", "archive_sess_tree", "archive_order_tree"):
            widget = getattr(self, tv, None)
            if widget is not None:
                widget.tag_configure("odd", background=p["odd_row"], foreground=p["text"])
                widget.tag_configure("even", background=p["even_row"], foreground=p["text"])
                # 垫底段：不符合当前筛选/被规则挡下的新单。灰色、不上重点色，
                # 否则「颜色最深」会出现在列表最下面，看着像排序坏了。
                widget.tag_configure(
                    "tail",
                    background=p["even_row"],
                    foreground=p["muted"],
                    font=("Microsoft YaHei UI", 10),
                )
                widget.tag_configure(
                    "applied",
                    background=p["odd_row"],
                    foreground=p["muted"],
                    font=("Microsoft YaHei UI", 10, "overstrike"),
                )
                widget.tag_configure(
                    "highlight",
                    background=p["hl_bg"],
                    foreground=p["hl_fg"],
                    font=("Microsoft YaHei UI", 11, "bold"),
                )
                # 收藏：紫色。和「关键词黄」不同，一眼能分出来是哪一种状态。
                fav_bg, fav_fg = (
                    ("#3B0764", "#E9D5FF") if mode == "dark" else ("#EDE9FE", "#5B21B6")
                )
                widget.tag_configure(
                    "fav",
                    background=fav_bg,
                    foreground=fav_fg,
                    font=("Microsoft YaHei UI", 11, "bold"),
                )
                for tag_name, (bg_c, fg_c, fnt) in hl_palettes.items():
                    widget.tag_configure(tag_name, background=bg_c, foreground=fg_c, font=fnt)

        for txt_attr in (
            "detail_text", "fav_detail_text", "archive_detail_text",
            "manual_input", "manual_output", "log_text",
        ):
            tw = getattr(self, txt_attr, None)
            if tw is not None:
                tw.configure(
                    bg=p["text_bg"],
                    fg=p["text_fg"],
                    insertbackground=p["text_fg"],
                )

        for dc in self._dot_checks:
            dc.apply_colors(p["card_bg"], p["text"], p["muted"], p["accent"])

    def _make_dot_check(self, parent: tk.Misc, text: str, variable: tk.BooleanVar) -> DotCheckbutton:
        dc = DotCheckbutton(parent, text=text, variable=variable)
        self._dot_checks.append(dc)
        return dc

    def _toggle_theme_mode(self) -> None:
        new_mode = "light" if self.config.theme_mode == "dark" else "dark"
        self._apply_theme(new_mode)
        self.config.save(CONFIG_PATH)

    def _build_ui(self) -> None:
        # ==================== 顶部品牌栏 ====================
        top_header = tk.Frame(self.root, bg="#0F172A", height=56)
        top_header.pack(fill=tk.X, side=tk.TOP)
        top_header.pack_propagate(False)
        self.top_header = top_header

        self.header_title_lbl = tk.Label(
            top_header,
            text="🎓  微信家教单子智能筛选器",
            bg="#0F172A",
            fg="#F8FAFC",
            font=("Microsoft YaHei UI", 14, "bold"),
        )
        self.header_title_lbl.pack(side=tk.LEFT, padx=16)

        self.header_sub_lbl = tk.Label(
            top_header,
            text="本地消息导入 · 分区排序 · 自动存档 · 收藏夹",
            bg="#0F172A",
            fg="#94A3B8",
            font=("Microsoft YaHei UI", 8),
        )
        self.header_sub_lbl.pack(side=tk.LEFT, padx=(6, 0), pady=(4, 0))

        self.header_badge_var = tk.StringVar(value="● 就绪")
        self.header_badge_lbl = tk.Label(
            top_header,
            textvariable=self.header_badge_var,
            bg="#1E293B",
            fg="#38BDF8",
            font=("Microsoft YaHei UI", 10, "bold"),
            padx=12,
            pady=4,
        )
        self.header_badge_lbl.pack(side=tk.RIGHT, padx=(6, 16), pady=10)

        self.theme_toggle_btn = tk.Button(
            top_header,
            text="🌙 夜间模式",
            bg="#1E293B",
            fg="#E2E8F0",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            font=("Microsoft YaHei UI", 10, "bold"),
            relief="flat",
            bd=0,
            padx=12,
            pady=4,
            cursor="hand2",
            command=self._toggle_theme_mode,
        )
        self.theme_toggle_btn.pack(side=tk.RIGHT, padx=6, pady=10)

        self.guide_open_btn = tk.Button(
            top_header,
            text="📖 使用说明（必看）",
            bg="#F59E0B",
            fg="#0F172A",
            activebackground="#D97706",
            activeforeground="#FFFFFF",
            highlightbackground="#FDE047",
            highlightcolor="#FDE047",
            highlightthickness=2,
            font=("Microsoft YaHei UI", 10, "bold"),
            relief="flat",
            bd=0,
            padx=16,
            pady=5,
            cursor="hand2",
            command=lambda: self._open_quick_guide_dialog(from_startup=False),
        )
        self.guide_open_btn.pack(side=tk.RIGHT, padx=(8, 4), pady=8)

        # ==================== 统一大界面：全宽多标签工作区 ====================
        right_notebook = ttk.Notebook(self.root)
        right_notebook.pack(fill=tk.BOTH, expand=True, padx=12, pady=(8, 12))
        self.notebook = right_notebook
        self.notebook.bind("<<NotebookTabChanged>>", self._close_cell_popup)

        # 保留后台通知/AI开关变量（AI开关同步放在「🤖 AI 设置」页）
        self.toast_var = tk.BooleanVar(value=True)
        self.sound_var = tk.BooleanVar(value=True)
        self.enable_ai_var = tk.BooleanVar(value=False)

        # --- Tab 1: 命中单子（统一主界面） ---
        tab_matched = ttk.Frame(right_notebook, style="Card.TFrame", padding=10)
        right_notebook.add(tab_matched, text="✅ 命中单子 (0)")
        self.tab_matched_index = 0

        # 第 1 行：左侧统计 + 常用操作，最右侧放「导入微信本地消息 / 刷新快照」
        top_bar = ttk.Frame(tab_matched, style="Card.TFrame")
        top_bar.pack(fill=tk.X, pady=(0, 8))

        self.match_count_var = tk.StringVar(value="当前命中 0 条单子")
        ttk.Label(
            top_bar,
            textvariable=self.match_count_var,
            font=("Microsoft YaHei UI", 13, "bold"),
            foreground="#0F766E",
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Button(top_bar, text="⭐ 收藏 / 取消", command=self._toggle_selected_favorite).pack(
            side=tk.LEFT, padx=(0, 6)
        )
        ttk.Button(top_bar, text="📋 复制原文", command=self._copy_selected_order).pack(
            side=tk.LEFT, padx=(0, 6)
        )
        ttk.Button(top_bar, text="🧹 一键去重", command=self._dedup_matched_orders).pack(
            side=tk.LEFT, padx=(0, 6)
        )
        ttk.Button(top_bar, text="🧹 清理过期单", command=self._open_prune_old_dialog).pack(
            side=tk.LEFT, padx=(0, 6)
        )
        ttk.Button(top_bar, text="📤 导出", command=self._export_current_view).pack(
            side=tk.LEFT, padx=(0, 6)
        )
        ttk.Button(top_bar, text="🗑️ 清空列表", style="Danger.TButton", command=self._clear_matched_list).pack(
            side=tk.LEFT, padx=(0, 8)
        )

        # 右侧常驻快捷区（收起筛选栏后依然可用）：折叠按钮 + 隐藏已投递 + 快捷搜单
        self._bars_collapsed = False
        self.collapse_bars_btn = ttk.Button(
            top_bar,
            text="🔼 收起筛选栏",
            command=self._toggle_collapsible_bars,
        )
        self.collapse_bars_btn.pack(side=tk.RIGHT, padx=(6, 0))

        self.hide_applied_var = tk.BooleanVar(value=False)
        self._make_dot_check(top_bar, "隐藏已投递", self.hide_applied_var).pack(side=tk.RIGHT, padx=(6, 4))
        self.hide_applied_var.trace_add("write", lambda *_: self._apply_current_sort())

        self._quick_search_after_id: str | None = None
        self.quick_search_var = tk.StringVar(value="")
        ttk.Button(top_bar, text="×", width=2, command=self._clear_quick_search).pack(side=tk.RIGHT, padx=(2, 4))
        quick_search_entry = ttk.Entry(top_bar, textvariable=self.quick_search_var, width=16)
        quick_search_entry.pack(side=tk.RIGHT, padx=(2, 0))
        quick_search_entry.bind("<KeyRelease>", lambda _e: self._schedule_quick_search())
        quick_search_entry.bind("<Return>", lambda _e: self._apply_current_sort())
        ttk.Label(top_bar, text="🔍 搜单:").pack(side=tk.RIGHT, padx=(8, 2))

        # 可一键收起/展开的 5 行工具栏容器
        self.collapsible_bars_frame = ttk.Frame(tab_matched, style="Card.TFrame")
        self.collapsible_bars_frame.pack(fill=tk.X)

        # 第 1.5 行：本地消息区（读取范围 + 群管理 / 刷新 / 导入）
        # 全部靠左排：以前这三个按钮 pack 在右侧，窗口不够宽（1366/125% 缩放）时
        # 会被挤出窗口右边缘，用户只看到半个「👥 群管…」，等于没有这个功能。
        local_bar = ttk.Frame(self.collapsible_bars_frame, style="Card.TFrame")
        local_bar.pack(fill=tk.X, pady=(0, 8))

        # 读取范围：只抓最近 N 天的群消息（旧消息在 SQL 层就被过滤，不解压、不解析）
        ttk.Label(local_bar, text="读取范围", style="Muted.TLabel").pack(side=tk.LEFT)
        self._msg_days_custom: Dict[int, str] = {}
        # 恢复上次保存的自定义天数（可在「管理自定义…」里删掉）
        for _d in getattr(self.config, "custom_msg_days", []) or []:
            try:
                _d = int(_d)
            except (TypeError, ValueError):
                continue
            if _d > 0 and _d not in _MSG_DAYS_LABELS:
                self._msg_days_custom[_d] = f"自定义 {_d} 天"
        self.msg_days_var = tk.StringVar(value=self._msg_days_label(self._msg_days_config_days()))
        self.msg_days_box = ttk.Combobox(
            local_bar,
            textvariable=self.msg_days_var,
            width=13,
            state="readonly",
            values=self._msg_days_choices(),
        )
        self.msg_days_box.pack(side=tk.LEFT, padx=(6, 8))
        self.msg_days_box.bind("<<ComboboxSelected>>", lambda _e: self._on_msg_days_changed())

        # 三个动作按钮紧跟在范围后面、统一靠左：窗口再窄也不会被挤出屏幕。
        # 群管理：列出本机所有群 + 每个群最近一条消息时间，手动勾选要读的群。
        # 关键词匹配不上时（群名不带「家教」、或匹配到的是老群）全靠这个入口。
        self.group_mgr_btn = ttk.Button(
            local_bar, text="👥 群管理", command=self._open_group_manager
        )
        self.group_mgr_btn.pack(side=tk.LEFT, padx=(0, 6))
        self.local_refresh_btn = ttk.Button(
            local_bar,
            text="🔄 刷新快照",
            style="Refresh.TButton",
            command=self._refresh_local_wechat,
        )
        self.local_refresh_btn.pack(side=tk.LEFT, padx=(0, 6))
        self.local_import_btn = ttk.Button(
            local_bar,
            text="📲 导入微信本地消息",
            style="Accent.TButton",
            command=self._import_local_wechat,
        )
        self.local_import_btn.pack(side=tk.LEFT)

        # 蹲单：点一下开始定时轮询，只读「新增」那一小段，不重解全部历史。
        # 单独一行，避免和上面的按钮一起被挤到窗口外。
        watch_bar = ttk.Frame(self.collapsible_bars_frame, style="Card.TFrame")
        watch_bar.pack(fill=tk.X, pady=(0, 8))
        self.watch_btn = ttk.Button(
            watch_bar,
            text="▶ 开始蹲单",
            style="Accent.TButton",
            command=self._toggle_watch,
        )
        self.watch_btn.pack(side=tk.LEFT)
        # 蹲单记录：把「这次蹲到、还没存过」的新单存成一条记录，
        # 事后能在「📂 导入记录」里像普通导入一样点开回看。
        self.watch_save_btn = ttk.Button(
            watch_bar,
            text="💾 保存蹲单记录",
            command=self._save_watch_record,
        )
        self.watch_save_btn.pack(side=tk.LEFT, padx=(6, 0))
        self.wecom_btn = ttk.Button(
            watch_bar,
            text="📲 手机推送",
            command=self._open_wecom_settings_dialog,
        )
        self.wecom_btn.pack(side=tk.LEFT, padx=(6, 0))
        self._refresh_wecom_btn_label()

        # 蹲单轮询间隔：默认智能模式（高峰 10-12 / 14-17 点 15 秒，其余 30 秒），也可手动切换固定秒数/自定义
        ttk.Label(watch_bar, text="间隔:", style="Muted.TLabel").pack(side=tk.LEFT, padx=(10, 4))
        self._watch_interval_presets: List[Tuple[str, int]] = [
            ("智能(15/30秒)", 0),
            ("5秒", 5),
            ("15秒", 15),
            ("30秒", 30),
            ("1分钟", 60),
            ("2分钟", 120),
            ("5分钟", 300),
        ]
        raw_wi = getattr(self.config, "watch_interval_sec", 0)
        init_wi = int(raw_wi) if isinstance(raw_wi, int) and raw_wi >= 0 else 0
        self._watch_interval_setting = init_wi
        self._WATCH_INTERVAL = self._get_effective_watch_interval()
        preset_vals = {v for _, v in self._watch_interval_presets}
        saved_custom_wi = [
            int(s)
            for s in (getattr(self.config, "custom_watch_intervals", []) or [])
            if isinstance(s, int) and 3 <= s <= 3600 and s not in preset_vals
        ]
        if init_wi >= 3 and init_wi not in preset_vals and init_wi not in saved_custom_wi:
            saved_custom_wi.append(init_wi)
        self.config.custom_watch_intervals = sorted(set(saved_custom_wi))

        self._watch_interval_tip: tk.Toplevel | None = None
        self.watch_interval_cb = WatchIntervalDropdown(
            watch_bar,
            get_palette=lambda: self._get_palette(self.config.theme_mode),
            format_label=self._format_watch_interval_label,
            on_select=self._apply_watch_interval,
            on_add=self._on_add_custom_watch_interval,
            on_delete=self._on_delete_custom_watch_interval,
            on_open=self._hide_watch_interval_tooltip,
        )
        self.watch_interval_cb.update_state(
            self._watch_interval_presets,
            self.config.custom_watch_intervals,
            init_wi,
        )
        self.watch_interval_cb.pack(side=tk.LEFT)
        self.watch_interval_cb.bind("<Enter>", self._show_watch_interval_tooltip)
        self.watch_interval_cb.bind("<Leave>", self._hide_watch_interval_tooltip)
        self.watch_interval_cb.bind("<ButtonPress-1>", self._hide_watch_interval_tooltip)

        self.watch_status_var = tk.StringVar(value="● 蹲单已停止")
        ttk.Label(
            watch_bar,
            textvariable=self.watch_status_var,
            foreground="#0F766E",
            font=("Microsoft YaHei UI", 9),
        ).pack(side=tk.LEFT, padx=(10, 0))

        # 这行提示同时承担「范围已生效」的反馈：把具体时间点直接写出来，
        # 否则选完下拉框看不出任何变化，容易被当成「没反应」。
        # 单独一行：和按钮挤在一行时，窄屏（1366/125%）上会被截断成「只读 12-0…」
        hint_bar = ttk.Frame(self.collapsible_bars_frame, style="Card.TFrame")
        hint_bar.pack(fill=tk.X, pady=(0, 8))
        self.range_hint_var = tk.StringVar(value="")
        ttk.Label(
            hint_bar,
            textvariable=self.range_hint_var,
            foreground="#D97706",
            font=("Microsoft YaHei UI", 9),
        ).pack(side=tk.LEFT, padx=(0, 12))
        self._update_range_hint()

        self.local_info_var = tk.StringVar(value="")
        ttk.Label(
            hint_bar,
            textvariable=self.local_info_var,
            style="Muted.TLabel",
        ).pack(side=tk.LEFT)
        self._update_local_info()

        ttk.Separator(tab_matched, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 8))

        # 第 2 行：重点关键词 / 屏蔽词 / 性别 + 右侧剪贴板开关
        kw_bar = ttk.Frame(self.collapsible_bars_frame, style="Card.TFrame")
        kw_bar.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(kw_bar, text="🔥 重点关键词:").pack(side=tk.LEFT)
        self.highlight_kw_var = tk.StringVar()
        hl_entry = ttk.Entry(kw_bar, textvariable=self.highlight_kw_var, width=18)
        hl_entry.pack(side=tk.LEFT, padx=(4, 4))
        hl_entry.bind("<Return>", lambda _e: self._apply_inline_rules())
        hl_entry.bind("<KeyRelease>", lambda _e: self._schedule_inline_apply())

        self._preset_highlight_words: List[str] = list(self.config.preset_highlight_words or ["地铁", "急单", "长期"])
        self.highlight_preset_ms = MultiSelectDropdown(
            kw_bar,
            "⭐ 常用重点",
            self._on_highlight_preset_change,
            lambda: self._get_palette(self.config.theme_mode),
            on_add_item=self._add_preset_highlight_word,
            on_delete_item=self._delete_preset_highlight_word,
        )
        self.highlight_preset_ms.set_options(self._preset_highlight_words)
        self.highlight_preset_ms.pack(side=tk.LEFT, padx=(0, 4))
        self.weight_btn = ttk.Button(
            kw_bar,
            text="⚖️ 权重",
            command=self._open_highlight_weight_dialog,
        )
        self.weight_btn.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Label(kw_bar, text="🚫 屏蔽词:").pack(side=tk.LEFT)
        self.exclude_kw_var = tk.StringVar()
        ex_entry = ttk.Entry(kw_bar, textvariable=self.exclude_kw_var, width=20)
        ex_entry.pack(side=tk.LEFT, padx=(4, 4))
        ex_entry.bind("<Return>", lambda _e: self._apply_inline_rules())
        ex_entry.bind("<KeyRelease>", lambda _e: self._schedule_inline_apply())

        self._preset_exclude_words: List[str] = list(
            self.config.preset_exclude_words
            or [
                "专职老师", "在职老师", "985", "211", "92", "双一流",
                "研究生", "硕士", "住家", "陪玩", "机构", "全职",
            ]
        )
        self.exclude_preset_ms = MultiSelectDropdown(
            kw_bar,
            "🚫 常用屏蔽",
            self._on_exclude_preset_change,
            lambda: self._get_palette(self.config.theme_mode),
            on_add_item=self._add_preset_exclude_word,
            on_delete_item=self._delete_preset_exclude_word,
        )
        self.exclude_preset_ms.set_options(self._preset_exclude_words)
        self.exclude_preset_ms.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Label(kw_bar, text="👤 性别:").pack(side=tk.LEFT)
        self.gender_var = tk.StringVar(value="不限")
        gender_cb = ttk.Combobox(
            kw_bar,
            textvariable=self.gender_var,
            values=["不限", "男", "女"],
            state="readonly",
            width=6,
        )
        gender_cb.pack(side=tk.LEFT, padx=(4, 8))
        gender_cb.bind("<<ComboboxSelected>>", lambda _e: self._apply_inline_rules())

        self.clip_watch_var = tk.BooleanVar(value=False)
        self._make_dot_check(kw_bar, text="剪贴板自动筛", variable=self.clip_watch_var).pack(side=tk.RIGHT)

        # 多维度三态组合排序栏（第1下蓝色正序↑ · 第2下橙色倒序↓ · 第3下恢复默认，可多因子叠加）
        sort_bar = ttk.Frame(self.collapsible_bars_frame, style="Card.TFrame")
        sort_bar.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(sort_bar, text="排序：", foreground="#475569").pack(side=tk.LEFT)
        for idx_s, mode_key in enumerate(("smart", "keyword", "source_group", "address", "rate", "subject", "grade", "time")):
            btn = ttk.Button(
                sort_bar,
                text=self._sort_btn_labels[mode_key],
                command=lambda m=mode_key: self._set_sort_mode(m),
            )
            btn.pack(side=tk.LEFT, padx=(2 if idx_s == 0 else 0, 3))
            self.sort_buttons[mode_key] = btn
        self.sort_reset_btn = ttk.Button(
            sort_bar,
            text="↺ 重置",
            command=self._reset_sort_factors,
        )
        self.sort_reset_btn.pack(side=tk.LEFT, padx=(3, 8))
        self.sort_status_var = tk.StringVar(value="当前：默认顺序（点按钮可叠加排序）")
        ttk.Label(sort_bar, textvariable=self.sort_status_var, foreground="#0369A1").pack(side=tk.LEFT)

        # 动态多选打钩筛选栏（先选省份 -> 再选该省城市 -> 自动切换该城市下辖行政区）
        filter_bar = ttk.Frame(self.collapsible_bars_frame, style="Card.TFrame")
        filter_bar.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(filter_bar, text="多选筛选：", foreground="#475569").pack(side=tk.LEFT)

        get_pal = lambda: self._get_palette(self.config.theme_mode)
        init_city = self.config.selected_city or "广州"
        init_prov = get_province_for_city(init_city)
        self.province_dropdown = ProvinceDropdown(
            filter_bar,
            current_province=init_prov,
            get_palette=get_pal,
            on_select=self._on_province_change,
        )
        self.province_dropdown.pack(side=tk.LEFT, padx=(2, 4))

        self.city_dropdown = CityDropdown(
            filter_bar,
            current_province=init_prov,
            current_city=init_city,
            get_palette=get_pal,
            on_select=self._on_city_change,
        )
        self.city_dropdown.pack(side=tk.LEFT, padx=(0, 5))

        self.view_district_ms = MultiSelectDropdown(filter_bar, "行政区", self._apply_current_sort, get_pal)
        self.view_district_ms.set_options(["线上/网课", "其他/未标明"] + get_city_districts(init_city))
        self.view_district_ms.pack(side=tk.LEFT, padx=(0, 5))

        self.view_group_ms = MultiSelectDropdown(
            filter_bar,
            "来源群",
            self._apply_current_sort,
            get_pal,
            on_delete_item=self._delete_known_group,
        )
        self.view_group_ms.pack(side=tk.LEFT, padx=(0, 5))

        self.view_subject_ms = MultiSelectDropdown(filter_bar, "科目", self._apply_current_sort, get_pal)
        self.view_subject_ms.set_options(list(FIXED_SUBJECT_OPTIONS))
        self.view_subject_ms.pack(side=tk.LEFT, padx=(0, 5))

        self.view_grade_ms = MultiSelectDropdown(filter_bar, "年级", self._apply_current_sort, get_pal)
        self.view_grade_ms.set_options(list(FIXED_GRADE_OPTIONS))
        self.view_grade_ms.pack(side=tk.LEFT, padx=(0, 5))

        self.view_rate_ms = MultiSelectDropdown(filter_bar, "时薪", self._apply_current_sort, get_pal)
        self.view_rate_ms.set_options(list(FIXED_RATE_OPTIONS))
        self.view_rate_ms.pack(side=tk.LEFT, padx=(0, 6))

        # 时间范围筛选（快捷预设 + 自定义近 N 天输入）
        ttk.Label(filter_bar, text="时间:").pack(side=tk.LEFT, padx=(2, 2))
        self.view_time_preset_var = tk.StringVar(value="全部时间")
        self.view_time_cb = ttk.Combobox(
            filter_bar,
            textvariable=self.view_time_preset_var,
            values=["全部时间", "当天", "近3天", "近一周", "近15天", "近30天"],
            state="readonly",
            width=8,
        )
        self.view_time_cb.pack(side=tk.LEFT, padx=(0, 4))
        self.view_time_cb.bind("<<ComboboxSelected>>", self._on_view_time_preset_change)

        ttk.Label(filter_bar, text="近").pack(side=tk.LEFT)
        self.view_days_var = tk.StringVar(value="")
        view_days_entry = ttk.Entry(filter_bar, textvariable=self.view_days_var, width=4)
        view_days_entry.pack(side=tk.LEFT, padx=(2, 2))
        view_days_entry.bind("<KeyRelease>", self._on_view_custom_days_change)
        view_days_entry.bind("<Return>", self._on_view_custom_days_change)
        ttk.Label(filter_bar, text="天").pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(filter_bar, text="↺ 重置筛选", command=self._reset_view_filters).pack(side=tk.LEFT, padx=(2, 0))

        # 第 5 行：方案下拉管理栏（点下拉展开所有方案，支持增删切换）
        scheme_bar = ttk.Frame(self.collapsible_bars_frame, style="Card.TFrame")
        scheme_bar.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(scheme_bar, text="方案：", foreground="#475569").pack(side=tk.LEFT)

        self._scheme_names: List[str] = list(
            self.config.scheme_order or ["方案一", "方案二", "方案三", "方案四", "方案五"]
        )
        self.scheme_dropdown = SchemeDropdown(
            scheme_bar,
            get_palette=lambda: self._get_palette(self.config.theme_mode),
            on_select=self._switch_scheme,
            on_add=self._add_new_scheme,
            on_delete=self._delete_scheme,
        )
        self.scheme_dropdown.pack(side=tk.LEFT, padx=(2, 8))

        ttk.Button(
            scheme_bar,
            text="💾 保存到当前方案",
            style="Accent.TButton",
            command=self._save_current_scheme,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            scheme_bar,
            text="🧹 清空当前方案",
            style="Danger.TButton",
            command=self._clear_current_scheme,
        ).pack(side=tk.LEFT, padx=(0, 10))
        self.scheme_hint_var = tk.StringVar(value="当前：方案一（下次启动自动加载）")
        ttk.Label(scheme_bar, textvariable=self.scheme_hint_var, style="Muted.TLabel").pack(side=tk.LEFT)

        split_matched = ttk.PanedWindow(tab_matched, orient=tk.VERTICAL)
        split_matched.pack(fill=tk.BOTH, expand=True)
        self.split_matched = split_matched

        # 表格
        tree_frame = ttk.Frame(split_matched)
        split_matched.add(tree_frame, weight=3)

        cols = ("seq", "source_group", "order_id", "district", "address", "subject", "rate", "req", "time")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings", selectmode="browse")
        headers = {
            "seq": ("序号", 44),
            "source_group": ("来源群", 115),
            "order_id": ("编号", 88),
            "district": ("行政区", 68),
            "address": ("详细地址", 165),
            "subject": ("科目 / 年级", 165),
            "rate": ("估算时薪", 92),
            "req": ("要求", 125),
            "time": ("时间", 76),
        }
        for c, (text, w) in headers.items():
            self.tree.heading(c, text=text, anchor="center")
            self.tree.column(c, width=w, anchor="center")
        self.tree.tag_configure("odd", background="#F8FAFC")
        self.tree.tag_configure("even", background="#FFFFFF")
        self.tree.tag_configure("highlight", background="#FEF3C7", foreground="#B45309", font=("Microsoft YaHei UI", 9, "bold"))

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Button-3>", self._on_tree_right_click)
        self._bind_tree_hover(self.tree)
        # 再点一次已选中的行 = 取消选中。必须 add="+"：上面的 hover 已经用
        # <ButtonPress-1> 绑过「关掉悬浮单元格」，不加 "+" 会把它顶掉。
        self.tree.bind("<Button-1>", self._on_tree_click, add="+")
        # 键盘浏览：↑ / ↓ 选上一条、下一条，回车不用鼠标
        self.tree.bind("<Up>", lambda _e: self._move_tree_selection(-1))
        self.tree.bind("<Down>", lambda _e: self._move_tree_selection(1))
        # 焦点在按钮/空白处时方向键也管用；输入框、下拉框、原文区里不抢（见 _on_arrow_key）
        self.root.bind("<Up>", self._on_arrow_key, add="+")
        self.root.bind("<Down>", self._on_arrow_key, add="+")

        # 原文详情区
        detail_frame = ttk.LabelFrame(split_matched, text="选中单子完整原文（↑ ↓ 切换上一条 / 下一条）", padding=6)
        split_matched.add(detail_frame, weight=2)

        self.detail_text = scrolledtext.ScrolledText(
            detail_frame,
            wrap=tk.WORD,
            height=9,
            font=("Microsoft YaHei UI", 11),
            bg="#F8FAFC",
            fg="#0F172A",
            relief="flat",
            padx=12,
            pady=10,
            spacing1=5,
            spacing2=3,
        )
        self.detail_text.pack(fill=tk.BOTH, expand=True)
        self.detail_text.tag_configure("kw_hit", background="#FDE047", foreground="#DC2626", font=("Microsoft YaHei UI", 11, "bold"))
        self.detail_text.configure(state=tk.DISABLED)

        # --- Tab 2: ⭐ 收藏 ---
        tab_fav = ttk.Frame(right_notebook, style="Card.TFrame", padding=10)
        right_notebook.add(tab_fav, text="⭐ 收藏 (0)")
        self.tab_fav_index = 1

        fav_top = ttk.Frame(tab_fav, style="Card.TFrame")
        fav_top.pack(fill=tk.X, pady=(0, 8))

        self.fav_count_var = tk.StringVar(value="已收藏 0 条意向单子（永久保存，关窗重开不丢失）")
        ttk.Label(
            fav_top,
            textvariable=self.fav_count_var,
            font=("Microsoft YaHei UI", 13, "bold"),
            foreground="#D97706",
        ).pack(side=tk.LEFT)

        ttk.Button(fav_top, text="❌ 取消收藏", command=self._remove_selected_favorite).pack(side=tk.RIGHT)
        ttk.Button(fav_top, text="📋 复制选中单子原文", command=self._copy_selected_favorite).pack(
            side=tk.RIGHT, padx=(0, 6)
        )

        split_fav = ttk.PanedWindow(tab_fav, orient=tk.VERTICAL)
        split_fav.pack(fill=tk.BOTH, expand=True)

        fav_tree_frame = ttk.Frame(split_fav)
        split_fav.add(fav_tree_frame, weight=3)

        self.fav_tree = ttk.Treeview(fav_tree_frame, columns=cols, show="headings", selectmode="browse")
        for c, (text, w) in headers.items():
            self.fav_tree.heading(c, text=text, anchor="center")
            self.fav_tree.column(c, width=w, anchor="center")
        self.fav_tree.tag_configure("highlight", background="#FEF3C7", foreground="#B45309", font=("Microsoft YaHei UI", 9, "bold"))

        fav_vsb = ttk.Scrollbar(fav_tree_frame, orient="vertical", command=self.fav_tree.yview)
        self.fav_tree.configure(yscrollcommand=fav_vsb.set)
        self.fav_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        fav_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.fav_tree.bind("<<TreeviewSelect>>", self._on_fav_tree_select)
        self._bind_tree_hover(self.fav_tree)

        fav_detail_frame = ttk.LabelFrame(split_fav, text="收藏单子完整原文", padding=6)
        split_fav.add(fav_detail_frame, weight=2)
        self.fav_detail_text = scrolledtext.ScrolledText(
            fav_detail_frame,
            wrap=tk.WORD,
            height=9,
            font=("Microsoft YaHei UI", 11),
            relief="flat",
            padx=12,
            pady=10,
            spacing1=5,
            spacing2=3,
        )
        self.fav_detail_text.pack(fill=tk.BOTH, expand=True)
        self.fav_detail_text.tag_configure("kw_hit", background="#FDE047", foreground="#DC2626", font=("Microsoft YaHei UI", 11, "bold"))
        self.fav_detail_text.configure(state=tk.DISABLED)

        # --- Tab 3: 📂 导入记录 ---
        tab_archive = ttk.Frame(right_notebook, style="Card.TFrame", padding=10)
        right_notebook.add(tab_archive, text="📂 导入记录 (0)")
        self.tab_archive_index = 2

        arc_top = ttk.Frame(tab_archive, style="Card.TFrame")
        arc_top.pack(fill=tk.X, pady=(0, 8))
        self.archive_count_var = tk.StringVar(value="共 0 条记录（导入 0 · 蹲单 0）")
        ttk.Label(
            arc_top,
            textvariable=self.archive_count_var,
            font=("Microsoft YaHei UI", 9, "bold"),
            foreground="#0369A1",
        ).pack(side=tk.LEFT)
        ttk.Button(arc_top, text="🧹 清空全部", style="Danger.TButton", command=self._clear_all_archives).pack(
            side=tk.RIGHT
        )
        ttk.Button(arc_top, text="🧹 删0命中存档", command=self._delete_zero_matched_archives).pack(
            side=tk.RIGHT, padx=(0, 6)
        )
        ttk.Button(arc_top, text="🗑️ 删选中", command=self._delete_selected_archive).pack(
            side=tk.RIGHT, padx=(0, 6)
        )
        ttk.Button(arc_top, text="📋 复制该单原文", command=self._copy_selected_archive_order).pack(
            side=tk.RIGHT, padx=(0, 6)
        )
        ttk.Button(arc_top, text="⭐ 收藏该单", style="Accent.TButton", command=self._favorite_selected_archive_order).pack(
            side=tk.RIGHT, padx=(0, 6)
        )
        # 把整条记录的单子放回首页，用首页的筛选栏重新过一遍
        ttk.Button(arc_top, text="⬆ 放回首页", command=self._restore_selected_archive_sessions).pack(
            side=tk.RIGHT, padx=(0, 6)
        )

        arc_pane = ttk.PanedWindow(tab_archive, orient=tk.VERTICAL)
        arc_pane.pack(fill=tk.BOTH, expand=True)

        # 上区：历次导入记录表（支持 Ctrl / Shift 多选批量删除）
        sess_frame = ttk.LabelFrame(
            arc_pane,
            text="历次记录（点击查看当次单子；Ctrl / Shift 可多选；选中后点「⬆ 放回首页」可放回列表重新筛选）",
            padding=5,
        )
        arc_pane.add(sess_frame, weight=2)
        sess_cols = ("session_no", "finished_at", "pages", "duration", "matched_count")
        self.archive_sess_tree = ttk.Treeview(
            sess_frame, columns=sess_cols, show="headings", selectmode="extended", height=5
        )
        self._archive_col_titles = {
            "session_no": "记录",
            "finished_at": "保存时间",
            "pages": "单子条数",
            "duration": "耗时",
            "matched_count": "本次命中单数",
        }
        for c, w in (
            ("session_no", 120),
            ("finished_at", 175),
            ("pages", 100),
            ("duration", 95),
            ("matched_count", 125),
        ):
            self.archive_sess_tree.heading(
                c,
                text=self._archive_col_titles[c],
                command=lambda col=c: self._sort_archive_by_col(col),
            )
            self.archive_sess_tree.column(c, width=w, anchor="w")
        sess_vsb = ttk.Scrollbar(sess_frame, orient="vertical", command=self.archive_sess_tree.yview)
        self.archive_sess_tree.configure(yscrollcommand=sess_vsb.set)
        self.archive_sess_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sess_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.archive_sess_tree.bind("<<TreeviewSelect>>", self._on_archive_session_select)

        # 中区：该次导入命中的单子表
        arc_ord_frame = ttk.LabelFrame(arc_pane, text="该次导入命中的单子", padding=5)
        arc_pane.add(arc_ord_frame, weight=3)
        self.archive_order_tree = ttk.Treeview(arc_ord_frame, columns=cols, show="headings", selectmode="browse", height=6)
        for c, (text, w) in headers.items():
            self.archive_order_tree.heading(c, text=text, anchor="center")
            self.archive_order_tree.column(c, width=w, anchor="center")
        ao_vsb = ttk.Scrollbar(arc_ord_frame, orient="vertical", command=self.archive_order_tree.yview)
        self.archive_order_tree.configure(yscrollcommand=ao_vsb.set)
        self.archive_order_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ao_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.archive_order_tree.bind("<<TreeviewSelect>>", self._on_archive_order_select)
        self.archive_order_tree.bind("<Button-3>", self._on_archive_order_right_click)
        self._bind_tree_hover(self.archive_order_tree)

        # 下区：单子原文
        arc_det_frame = ttk.LabelFrame(arc_pane, text="选中单子完整原文", padding=5)
        arc_pane.add(arc_det_frame, weight=2)
        self.archive_detail_text = scrolledtext.ScrolledText(
            arc_det_frame, wrap=tk.WORD, height=6, font=("Microsoft YaHei UI", 10)
        )
        self.archive_detail_text.pack(fill=tk.BOTH, expand=True)
        self.archive_detail_text.configure(state=tk.DISABLED)

        # --- Tab 4: 手动测试 ---
        tab_manual = ttk.Frame(right_notebook, style="Card.TFrame", padding=10)
        right_notebook.add(tab_manual, text="🧪 手动测试")

        # 本页只放一个快捷入口；导入/刷新按钮已移到左侧顶部
        local_bar = ttk.Frame(tab_manual, style="Card.TFrame")
        local_bar.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(
            local_bar,
            text="🔍 按规则筛选看板",
            command=lambda: self._refilter_matched_orders(switch_tab=True),
        ).pack(side=tk.LEFT)
        ttk.Label(
            local_bar,
            text="（导入微信消息请用左侧「📲 导入微信本地消息」）",
            style="Muted.TLabel",
        ).pack(side=tk.LEFT, padx=(8, 0))

        manual_btn_bar = ttk.Frame(tab_manual, style="Card.TFrame")
        manual_btn_bar.pack(fill=tk.X, pady=(0, 8))

        ttk.Button(
            manual_btn_bar,
            text="⚡ 立即拆单并筛选",
            style="Accent.TButton",
            command=self._run_manual_filter,
        ).pack(side=tk.LEFT)
        ttk.Button(
            manual_btn_bar,
            text="📥 载入示例群消息",
            command=self._load_sample_to_manual,
        ).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(
            manual_btn_bar,
            text="📋 从剪贴板粘贴并筛选",
            command=self._paste_and_filter,
        ).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(
            manual_btn_bar,
            text="清空输入",
            command=lambda: self.manual_input.delete("1.0", tk.END),
        ).pack(side=tk.RIGHT)

        manual_pane = ttk.PanedWindow(tab_manual, orient=tk.VERTICAL)
        manual_pane.pack(fill=tk.BOTH, expand=True)

        in_frame = ttk.LabelFrame(manual_pane, text="粘贴微信群里的家教消息（支持一次粘贴多条单子）", padding=5)
        manual_pane.add(in_frame, weight=1)
        self.manual_input = scrolledtext.ScrolledText(in_frame, wrap=tk.WORD, height=11)
        self.manual_input.pack(fill=tk.BOTH, expand=True)

        out_frame = ttk.LabelFrame(manual_pane, text="筛选结果预览（显示命中项 & 被过滤原因）", padding=5)
        manual_pane.add(out_frame, weight=1)
        self.manual_output = scrolledtext.ScrolledText(out_frame, wrap=tk.WORD, height=12)
        self.manual_output.pack(fill=tk.BOTH, expand=True)
        self.manual_output.tag_configure("pass", foreground="#0F766E", font=("Microsoft YaHei UI", 9, "bold"))
        self.manual_output.tag_configure("fail", foreground="#B91C1C")
        self.manual_output.tag_configure("meta", foreground="#475569")

        # --- Tab 5: 日志 ---
        tab_log = ttk.Frame(right_notebook, style="Card.TFrame", padding=10)
        right_notebook.add(tab_log, text="📜 日志")

        # 出错时不用再去文件夹里翻日志：点一下就把环境+日志+配置摘要打成一个 zip
        log_bar = ttk.Frame(tab_log, style="Card.TFrame")
        log_bar.pack(fill=tk.X, pady=(0, 6))
        # 先放右侧按钮再放左侧说明：pack 先到先得宽度，反过来的话窄窗口会把按钮挤掉
        ttk.Button(
            log_bar, text="📋 一键诊断", style="Accent.TButton", command=self._make_diag_bundle
        ).pack(side=tk.RIGHT)
        ttk.Button(
            log_bar, text="📂 打开程序目录", command=self._open_app_dir
        ).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Label(
            log_bar,
            text="出错时点右边「一键诊断」，把生成的 zip 发出去即可（不含聊天内容）",
            style="Muted.TLabel",
        ).pack(side=tk.LEFT)

        self.log_text = scrolledtext.ScrolledText(
            tab_log, wrap=tk.WORD, state=tk.DISABLED, bg="#F8FAFC", fg="#334155", relief="flat", padx=8, pady=8
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

    # ==================== 一键诊断 ====================

    @staticmethod
    def _diag_mask(text: object) -> str:
        """脱敏：微信号和 Windows 用户名都不该出现在要发出去的包里。"""
        s = str(text)
        s = _re_mod.sub(r"wxid_[A-Za-z0-9_\-]+", "wxid_***", s)
        s = _re_mod.sub(r"(?i)([\\/]Users[\\/])[^\\/\r\n]+", r"\1***", s)
        return s

    @staticmethod
    def _tail_text(text: str, max_lines: int) -> str:
        lines = text.splitlines()
        if len(lines) <= max_lines:
            return text
        return f"……（前 {len(lines) - max_lines} 行省略）\n" + "\n".join(lines[-max_lines:])

    @staticmethod
    def _load_snapshot_json(raw: str) -> dict:
        """快照是 `window.WX_DATA = {...}`，后面可能还有别的内容。

        直接 json.loads 整段会报 Extra data，所以只解析第一个 JSON 值。
        """
        m = _re_mod.search(r"window\.WX_DATA\s*=\s*", raw)
        start = m.end() if m else 0
        while start < len(raw) and raw[start] in " \t\r\n":
            start += 1
        data, _ = json.JSONDecoder().raw_decode(raw, start)
        return data

    def _diag_report(self) -> str:
        """拼一份人也能看懂、我也能据此定位的环境与状态摘要。"""
        lines: List[str] = []
        add = lines.append
        add("微信家教筛选器 · 诊断信息")
        add("=" * 46)
        add(f"生成时间：{datetime.now():%Y-%m-%d %H:%M:%S}")
        add(f"程序版本：v{APP_VERSION}")
        add(f"运行方式：{'打包 exe' if getattr(sys, 'frozen', False) else '源码运行'}")
        add(f"Python：{sys.version.split()[0]}")
        add(f"操作系统：{platform.platform()} / {platform.machine()}")
        add(f"程序目录：{self._diag_mask(APP_DIR)}")
        try:
            writable = "是" if _app_dir_writable() else "否（可能装在 Program Files，配置存不下来）"
        except Exception:  # noqa: BLE001
            writable = "未知"
        add(f"程序目录可写：{writable}")

        add("")
        add("【读取范围】")
        try:
            days = self._msg_days_config_days()
            cutoff = self._msg_cutoff_ts()
            phrase = self._msg_days_phrase(days)
            add(f"当前选择：{phrase}")
            add(f"起点时间：{_fmt_ts(cutoff) if cutoff else '不设起点（全部历史）'}")
        except Exception as exc:  # noqa: BLE001
            add(f"读取范围：读取失败（{type(exc).__name__}: {exc}）")

        add("")
        add("【微信与数据】")
        procs: list = []
        if _wechat_sync is not None:
            try:
                procs = _wechat_sync.wechat_processes()
            except Exception:  # noqa: BLE001
                procs = []
        if procs:
            detail = "、".join(f"PID {p}（{m // 1024}MB）" for p, m in procs)
            add(f"Weixin.exe 进程：{len(procs)} 个 → {detail}")
        else:
            add("Weixin.exe 进程：未检测到（或查询失败）")

        ddir = _wechat_sync.data_dir() if _wechat_sync is not None else APP_DIR / "data"
        add(f"数据目录：{self._diag_mask(ddir)}")
        keys = ddir / "all_keys.json"
        if keys.exists():
            add(f"密钥文件：存在（{keys.stat().st_size} 字节）")
            try:
                data = json.loads(keys.read_text(encoding="utf-8"))
                db_dir = data.get("_db_dir")
                if db_dir:
                    add(f"微信数据目录：{self._diag_mask(db_dir)}")
            except Exception:  # noqa: BLE001
                add("密钥文件：内容无法解析")
        else:
            add("密钥文件：不存在（还没成功取过密钥）")

        dec = ddir / "decrypted"
        n_db = sum(1 for p in dec.rglob("*.db")) if dec.exists() else 0
        add(f"已解密数据库：{n_db} 个")

        # 新鲜度：库里最后写入 vs 读到的最后一条。差得多就是「有新消息没读到」。
        fresh = _wechat_sync.last_freshness() if _wechat_sync is not None else {}
        if fresh:
            add(
                f"数据新鲜度：库里最后写入 {_fmt_ts(fresh.get('src') or 0)}，"
                f"读到的最后一条 {_fmt_ts(fresh.get('newest') or 0)}"
                f"（差 {int(fresh.get('gap_days') or 0)} 天）"
            )
            add(
                f"消息库：{int(fresh.get('dbs') or 0)} 个，"
                f"跨库合并的群：{int(fresh.get('merged') or 0)} 个"
            )
            add(f"本次读取的账号目录：{self._diag_mask(str(fresh.get('db_dir') or '未知'))}")

        snap = next((p for p in _snapshot_candidates() if p.exists()), None)
        if snap is None:
            add("消息快照：不存在（还没成功刷新过）")
        else:
            add(f"消息快照：{self._diag_mask(snap)}（{snap.stat().st_size / 1048576:.1f}MB）")
            try:
                raw = snap.read_text(encoding="utf-8", errors="replace")
                data = self._load_snapshot_json(raw)
                sessions = data.get("sessions") or []
                total = 0
                tmin = tmax = None
                for s in sessions:
                    msgs = s.get("msgs") or []
                    total += len(msgs)
                    for msg in msgs:
                        if isinstance(msg, (list, tuple)) and msg:
                            ts = msg[0]
                        elif isinstance(msg, dict):
                            ts = msg.get("t")
                        else:
                            continue
                        if isinstance(ts, (int, float)):
                            ts = int(ts)
                            tmin = ts if tmin is None else min(tmin, ts)
                            tmax = ts if tmax is None else max(tmax, ts)
                add(f"快照内容：{len(sessions)} 个群 / {total} 条消息")
                if tmin is not None and tmax is not None:
                    add(f"消息时间范围：{_fmt_ts(tmin)} ~ {_fmt_ts(tmax)}")
                add(f"快照生成时间：{data.get('generated') or '未知'}")
            except Exception as exc:  # noqa: BLE001
                add(f"快照解析失败：{type(exc).__name__}: {exc}")

        add("")
        add("【配置摘要】（不含任何密钥）")
        try:
            c = self.config

            def _join_kw(value: object) -> str:
                if isinstance(value, (list, tuple)):
                    return ", ".join(str(x) for x in value) or "（空）"
                return str(value).strip() or "（空）"

            add(f"重点关键词：{_join_kw(c.highlight_keywords)}")
            add(f"屏蔽词：{_join_kw(c.exclude_keywords)}")
            add(f"性别：{c.my_gender}")
            add(f"自定义天数：{list(getattr(c, 'custom_msg_days', []) or [])}")
        except Exception as exc:  # noqa: BLE001
            add(f"配置摘要读取失败：{type(exc).__name__}: {exc}")

        fail = _wechat_sync.last_failure() if _wechat_sync is not None else {}
        if fail:
            add("")
            add("【最近一次失败】")
            add(f"类型：{fail.get('kind')}")
            if fail.get("code"):
                add(f"错误码：{fail['code']}")
            if fail.get("newest"):
                add(f"库里最新一条：{_fmt_ts(fail['newest'])}")
            if fail.get("cutoff"):
                add(f"本次起点：{_fmt_ts(fail['cutoff'])}")

        return "\n".join(lines) + "\n"

    def _make_diag_bundle(self) -> None:
        """把环境信息 + 界面日志 + 配置摘要打成一个 zip，放到桌面。"""
        try:
            desktop = Path(os.path.expanduser("~")) / "Desktop"
            target_dir = desktop if desktop.exists() else APP_DIR
            out = target_dir / f"微信家教筛选器-诊断包-{datetime.now():%m%d-%H%M}.zip"

            with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
                z.writestr("诊断信息.txt", self._diag_report())

                try:
                    ui_log = self.log_text.get("1.0", tk.END).strip()
                except Exception:  # noqa: BLE001
                    ui_log = ""
                if ui_log:
                    z.writestr("界面日志.txt", self._tail_text(ui_log, 600))

                for name in ("debug.log", "selftest.log"):
                    p = APP_DIR / name
                    if p.exists():
                        try:
                            z.writestr(name, self._tail_text(p.read_text(encoding="utf-8", errors="replace"), 800))
                        except OSError:
                            continue

                try:
                    cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
                    for k in list(cfg):
                        name = str(k).lower()
                        # 只抹掉真正的凭据；别把 highlight_keywords 这种关键词字段误伤
                        if name in ("api_key", "apikey", "token", "secret", "password", "passphrase") or name.endswith(
                            ("_key", "_token", "_secret", "_password", "_passphrase")
                        ):
                            cfg[k] = "***"
                    z.writestr("config.json", json.dumps(cfg, ensure_ascii=False, indent=2))
                except (OSError, ValueError):
                    pass

            try:
                self.root.clipboard_clear()
                self.root.clipboard_append(str(out))
            except tk.TclError:
                pass
            self._append_log(f"已生成诊断包：{out}")

            opened = False
            if desktop.exists():
                try:
                    os.startfile(str(target_dir))  # noqa: S606
                    opened = True
                except OSError:
                    opened = False
            tip = "路径已复制到剪贴板，直接发出去就行。" if not opened else "已同时打开所在文件夹。"
            messagebox.showinfo(
                "诊断包已生成",
                f"已保存到：\n{out}\n\n"
                f"{tip}\n"
                "包内只有运行环境、流程日志和配置摘要，不含聊天内容和密钥。",
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(
                "诊断包生成失败",
                f"没能生成诊断包：{exc}\n\n"
                "可以先手动把程序目录下的 debug.log 发出去，效果差不多。",
            )

    def _open_app_dir(self) -> None:
        try:
            os.startfile(str(APP_DIR))  # noqa: S606
        except OSError as exc:
            messagebox.showwarning("打不开目录", f"{APP_DIR}\n\n{exc}")

    # ==================== 配置读写 ====================

    def _load_config_to_form(self) -> None:
        c = self.config
        self.highlight_kw_var.set(", ".join(c.highlight_keywords))
        self.highlight_preset_ms.set_selected([w for w in c.highlight_keywords if w in self._preset_highlight_words])
        if hasattr(self, "msg_days_var"):
            self._show_msg_days(self._msg_days_config_days())
        self.gender_var.set(c.my_gender if c.my_gender in ("不限", "男", "女") else "不限")
        self.exclude_kw_var.set(", ".join(c.exclude_keywords))
        self.exclude_preset_ms.set_selected([w for w in c.exclude_keywords if w in self._preset_exclude_words])
        self.toast_var.set(c.enable_toast)
        self.sound_var.set(c.enable_sound)
        self.clip_watch_var.set(c.enable_clipboard_watch)

    def _open_highlight_weight_dialog(self) -> None:
        """弹窗让用户手动调整每个重点关键词的权重（1~10）并实时显示占比百分比。"""
        self._save_form_to_config(silent=True)
        # 优先显示当前已启用的重点关键词，并附上常用重点词方便预先配好权重
        words: List[str] = []
        for w in list(self.config.highlight_keywords) + list(self._preset_highlight_words):
            if w and w not in words:
                words.append(w)
        if not words:
            messagebox.showinfo("提示", "请先添加或输入至少一个重点关键词，再设置权重。")
            return

        p = self._get_palette(self.config.theme_mode)
        dlg = tk.Toplevel(self.root)
        dlg.withdraw()
        dlg.title("⚖️ 重点关键词权重设置")
        dlg.configure(bg=p["card_bg"])
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        body = tk.Frame(dlg, bg=p["card_bg"], padx=18, pady=14)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            body,
            text="设置各重点关键词的权重（1~10，数值越大越靠前，相同数值即同等占比）：",
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X, pady=(0, 10))

        grid_f = tk.Frame(body, bg=p["card_bg"])
        grid_f.pack(fill=tk.X, pady=(0, 12))

        weight_vars: Dict[str, tk.IntVar] = {}
        pct_labels: Dict[str, tk.Label] = {}

        def _refresh_pcts(*_args) -> None:
            vals = {}
            for k, v in weight_vars.items():
                try:
                    n = max(1, min(10, int(v.get())))
                except Exception:
                    n = 5
                vals[k] = n
            total = sum(vals.values()) or 1
            for k, n in vals.items():
                pct_labels[k].configure(text=f"占比 {n * 100.0 / total:.0f}%")

        active_set = set(self.config.highlight_keywords)
        for r_idx, w in enumerate(words):
            init_w = max(1, min(10, int(self.config.highlight_weights.get(w, 5))))
            iv = tk.IntVar(value=init_w)
            weight_vars[w] = iv

            tag_txt = f"🔥 {w}" if w in active_set else f"   {w} (未启用)"
            tk.Label(
                grid_f,
                text=tag_txt,
                bg=p["card_bg"],
                fg=p["text"] if w in active_set else p["muted"],
                font=("Microsoft YaHei UI", 10, "bold" if w in active_set else "normal"),
                anchor="w",
                width=16,
            ).grid(row=r_idx, column=0, sticky="w", pady=4)

            sp = ttk.Spinbox(grid_f, from_=1, to=10, textvariable=iv, width=5, command=_refresh_pcts)
            sp.grid(row=r_idx, column=1, padx=(6, 10), pady=4)
            sp.bind("<KeyRelease>", _refresh_pcts)

            pl = tk.Label(
                grid_f,
                text="",
                bg=p["card_bg"],
                fg=p["tab_sel_fg"],
                font=("Microsoft YaHei UI", 9, "bold"),
                width=10,
                anchor="w",
            )
            pl.grid(row=r_idx, column=2, sticky="w", pady=4)
            pct_labels[w] = pl

        _refresh_pcts()

        btn_row = tk.Frame(body, bg=p["card_bg"])
        btn_row.pack(fill=tk.X, pady=(4, 0))

        def _set_equal() -> None:
            for v in weight_vars.values():
                v.set(5)
            _refresh_pcts()

        def _do_save() -> None:
            new_w: Dict[str, int] = dict(self.config.highlight_weights or {})
            for k, v in weight_vars.items():
                try:
                    new_w[k] = max(1, min(10, int(v.get())))
                except Exception:
                    new_w[k] = 5
            self.config.highlight_weights = new_w
            self.config.save(CONFIG_PATH)
            self._apply_current_sort()
            self._append_log("已更新重点关键词权重：" + "，".join(f"{k}={new_w[k]}" for k in words))
            dlg.destroy()

        ttk.Button(btn_row, text="↺ 全部同等权重", command=_set_equal).pack(side=tk.LEFT)
        ttk.Button(btn_row, text="取消", command=dlg.destroy).pack(side=tk.RIGHT)
        ttk.Button(btn_row, text="💾 保存并应用", style="Accent.TButton", command=_do_save).pack(
            side=tk.RIGHT, padx=(0, 8)
        )

        dlg.bind("<Escape>", lambda _e: dlg.destroy())
        dlg.update_idletasks()
        self.weight_btn.update_idletasks()
        dw, dh = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        px = max(12, min(self.weight_btn.winfo_rootx(), sw - dw - 16))
        py = max(12, min(self.weight_btn.winfo_rooty() + self.weight_btn.winfo_height() + 6, sh - dh - 48))
        dlg.geometry(f"+{px}+{py}")
        dlg.deiconify()
        dlg.lift()

    def _add_preset_highlight_word(self, word: str) -> None:
        w = word.strip()
        if not w:
            return
        if w not in self._preset_highlight_words:
            self._preset_highlight_words.append(w)
            self.config.preset_highlight_words = list(self._preset_highlight_words)
            self.highlight_preset_ms.set_options(self._preset_highlight_words)
        sel = self.highlight_preset_ms.get_selected()
        sel.add(w)
        self.highlight_preset_ms.set_selected(sel)
        self._on_highlight_preset_change()

    def _delete_preset_highlight_word(self, word: str) -> None:
        self._preset_highlight_words = [x for x in self._preset_highlight_words if x != word]
        self.config.preset_highlight_words = list(self._preset_highlight_words)
        self.highlight_preset_ms.set_options(self._preset_highlight_words)
        cur = [x for x in parse_keyword_string(self.highlight_kw_var.get()) if x != word]
        self.highlight_kw_var.set(", ".join(cur))
        self._apply_inline_rules()

    def _add_preset_exclude_word(self, word: str) -> None:
        w = word.strip()
        if not w:
            return
        if w not in self._preset_exclude_words:
            self._preset_exclude_words.append(w)
            self.config.preset_exclude_words = list(self._preset_exclude_words)
            self.exclude_preset_ms.set_options(self._preset_exclude_words)
        sel = self.exclude_preset_ms.get_selected()
        sel.add(w)
        self.exclude_preset_ms.set_selected(sel)
        self._on_exclude_preset_change()

    def _delete_preset_exclude_word(self, word: str) -> None:
        self._preset_exclude_words = [x for x in self._preset_exclude_words if x != word]
        self.config.preset_exclude_words = list(self._preset_exclude_words)
        self.exclude_preset_ms.set_options(self._preset_exclude_words)
        cur = [x for x in parse_keyword_string(self.exclude_kw_var.get()) if x != word]
        self.exclude_kw_var.set(", ".join(cur))
        self._apply_inline_rules()

    def _on_highlight_preset_change(self) -> None:
        """在「常用重点 ▾」里打钩/取消时，自动同步到重点关键词输入框并立刻高亮刷新。"""
        preset_set = set(self._preset_highlight_words)
        current_words = parse_keyword_string(self.highlight_kw_var.get())
        custom_only = [w for w in current_words if w not in preset_set]
        picked_presets = [w for w in self._preset_highlight_words if w in self.highlight_preset_ms.get_selected()]
        merged = picked_presets + custom_only
        self.highlight_kw_var.set(", ".join(merged))
        self._apply_inline_rules()

    def _on_exclude_preset_change(self) -> None:
        """在「常用屏蔽 ▾」里打钩/取消时，自动同步到屏蔽词输入框并立刻生效。"""
        preset_set = set(self._preset_exclude_words)
        current_words = parse_keyword_string(self.exclude_kw_var.get())
        custom_only = [w for w in current_words if w not in preset_set]
        picked_presets = [w for w in self._preset_exclude_words if w in self.exclude_preset_ms.get_selected()]
        merged = picked_presets + custom_only
        self.exclude_kw_var.set(", ".join(merged))
        self._apply_inline_rules()

    def _schedule_inline_apply(self) -> None:
        """手打关键词/屏蔽词后自动防抖生效，无需手动点应用按钮。"""
        if self._inline_apply_after_id is not None:
            try:
                self.root.after_cancel(self._inline_apply_after_id)
            except Exception:
                pass
        self._inline_apply_after_id = self.root.after(350, self._apply_inline_rules)

    def _apply_inline_rules(self) -> None:
        """主界面修改重点关键词/屏蔽词/性别后，立刻保存并实时刷新高亮与列表筛选。"""
        self._inline_apply_after_id = None
        self._save_form_to_config(silent=True)
        self.highlight_preset_ms.set_selected(
            [w for w in self.config.highlight_keywords if w in self._preset_highlight_words]
        )
        self.exclude_preset_ms.set_selected(
            [w for w in self.config.exclude_keywords if w in self._preset_exclude_words]
        )
        self._apply_current_sort()

    def _rule_signature(self) -> Tuple[object, ...]:
        """规则指纹：只有这几个字段变了，才需要把看板整表重算一遍。"""
        c = self.config
        return (
            tuple(c.exclude_keywords or ()),
            c.my_gender or "",
            c.grade_stage or "",
            tuple(c.custom_grades or ()),
            tuple(c.subjects or ()),
            tuple(c.locations or ()),
            tuple(c.exclude_locations or ()),
            float(c.min_hourly_rate or 0),
            bool(c.include_unknown_rate),
            bool(c.enable_gz_area_alias),
        )

    def _rule_ok_map(self) -> Dict[str, bool]:
        """看板每条单子是否通过当前规则（屏蔽词/性别/年级/时薪）。

        规则变了就整表重算，没变就复用缓存——排序每刷新一次都要用，
        不能每次都跑几百次正则。
        """
        sig = self._rule_signature()
        cache: Dict[str, bool] = getattr(self, "_rule_ok_cache", None) or {}
        if sig != getattr(self, "_rule_sig", None):
            cache = {}
            self._rule_sig = sig
        for iid, order in list(self.matched_orders.items()):
            if iid in cache:
                continue
            try:
                ok, _notes = evaluate_order(order, self.config)
            except Exception:  # noqa: BLE001
                ok = True
            cache[iid] = ok
        # 删单多了清一次，别让缓存无限涨
        if len(cache) > len(self.matched_orders) + 300:
            cache = {k: v for k, v in cache.items() if k in self.matched_orders}
        self._rule_ok_cache = cache
        return cache

    def _save_form_to_config(self, silent: bool = False) -> bool:
        # 左侧重复筛选已合并到主界面多选筛选，导入时不设隐藏的区域/学段/科目/时薪门槛
        self.config.grade_stage = "不限"
        self.config.subjects = []
        self.config.locations = []
        self.config.exclude_locations = []
        self.config.enable_gz_area_alias = True
        self.config.min_hourly_rate = 0.0
        self.config.include_unknown_rate = True
        self.config.highlight_keywords = parse_keyword_string(self.highlight_kw_var.get())
        self.config.my_gender = self.gender_var.get() or "不限"
        self.config.exclude_keywords = parse_keyword_string(self.exclude_kw_var.get())
        self.config.enable_toast = bool(self.toast_var.get())
        self.config.enable_sound = bool(self.sound_var.get())
        self.config.enable_clipboard_watch = bool(self.clip_watch_var.get())
        self.config.msg_days = self._msg_days_value()
        self.config.save(CONFIG_PATH)
        self._refresh_all_highlights()

        self._append_log(
            f"规则已保存：重点词={'无' if not self.config.highlight_keywords else ','.join(self.config.highlight_keywords)} | "
            f"屏蔽词={'无' if not self.config.exclude_keywords else ','.join(self.config.exclude_keywords)} | "
            f"性别={self.config.my_gender}"
        )
        if not silent:
            messagebox.showinfo("保存成功", "设置已保存并生效！")
        return True

    # ==================== 剪贴板自动筛选 ====================

    def _poll_clipboard(self) -> None:
        if self.clip_watch_var.get():
            try:
                clip = self.root.clipboard_get()
            except Exception:
                clip = ""
            if clip and clip != self._last_clipboard:
                self._last_clipboard = clip
                if any(k in clip for k in ("「科目」", "「地址」", "No.", "NO.", "【科目】")):
                    self._handle_incoming_messages("剪贴板", [clip], is_first_scan=False)
        self.root.after(1500, self._poll_clipboard)

    # ==================== 事件队列消费 ====================

    def _process_queue(self) -> None:
        try:
            while True:
                kind, payload = self.event_queue.get_nowait()
                if kind == "log":
                    self._append_log(str(payload))
                elif kind == "local_import_done":
                    ok_li, err_li, data_li = payload  # type: ignore[misc]
                    self._render_local_import(ok_li, err_li, data_li)
                elif kind == "watch_ready":
                    # 解密导出已完成，回主线程解析入库（Tk 变量不能跨线程读）
                    if self._watch_running:
                        self._watch_import_pending = True
                        self._import_local_wechat(from_watch=True)
                    else:
                        if hasattr(self, "_watch_round_done"):
                            self._watch_round_done.set()
                elif kind == "watch_error":
                    self._append_log(f"蹲单本轮出错：{payload}")
                elif kind == "watch_idle":
                    # 这一轮库里没有比起点更新的消息（可能微信没开），保持水位线不动
                    self._watch_round_new = 0
                    self._watch_round_hit = 0
                    self._watch_next_at = time.time() + self._get_effective_watch_interval()
                    self._update_watch_status()
                elif kind == "watch_fatal":
                    self._append_log(f"蹲单已自动停止：{payload}")
                    self._stop_watch()
                elif kind == "local_refresh_log":
                    self._append_log(str(payload))
                elif kind == "gm_loaded":
                    ok_g, data_g = payload  # type: ignore[misc]
                    self._gm_render(ok_g, data_g)
                elif kind == "local_refresh_done":
                    ok_rf, msg_rf = payload  # type: ignore[misc]
                    self._local_refresh_running = False
                    was_cancelled = self._local_refresh_cancelled
                    self._local_refresh_cancelled = False
                    self.local_refresh_btn.configure(state=tk.NORMAL, text="🔄 刷新快照")
                    self._update_local_info()
                    if was_cancelled:
                        self.header_badge_var.set("● 已取消刷新")
                        self.manual_output.insert(tk.END, "\n⏹️ 已按 Esc 键退出刷新快照。\n", "meta")
                        self._append_log("已按 Esc 键退出刷新快照。")
                    elif ok_rf:
                        self.header_badge_var.set("● 就绪")
                        self._append_log("微信消息快照已更新，开始导入…")
                        self._import_local_wechat()
                        self.root.after(400, self._warn_if_stale)
                    else:
                        self.header_badge_var.set("● 就绪")
                        self.manual_output.insert(tk.END, f"\n刷新失败：{msg_rf}\n", "fail")
                        self._append_log(f"刷新快照失败：{msg_rf}")
                        self._explain_refresh_failure(msg_rf)
        except queue.Empty:
            pass
        self.root.after(250, self._process_queue)

    def _handle_incoming_messages(
        self, source_group: str, messages: List[str], is_first_scan: bool
    ) -> None:
        newly_matched: List[Tuple[TutorOrder, List[str]]] = []
        total_parsed = 0
        filtered_out = 0
        skipped_dup = 0
        seen_changed = False

        for msg in messages:
            orders = split_and_parse_orders(msg, source_group=source_group)
            for order in orders:
                if self.store.has_seen(order):
                    skipped_dup += 1
                    continue
                self.store.mark_seen(order)
                seen_changed = True
                total_parsed += 1
                matched, notes = evaluate_order(order, self.config)
                if matched:
                    # 批量导入：这里不逐条落盘，循环结束后统一保存一次
                    self.store.add_matched(order, notes, save=False)
                    newly_matched.append((order, notes))
                    self._insert_matched_order(order, notes)
                else:
                    filtered_out += 1

        # 一轮只写一次盘：命中单已经在内存里，seen_keys 也要一并落盘，
        # 否则下次导入会把这一轮已经跳过的重复单重新算一遍。
        if seen_changed:
            self.store.save()

        if total_parsed > 0 or skipped_dup > 0:
            self._append_log(
                f"「{source_group}」新单 {total_parsed} 条（✅命中 {len(newly_matched)}，❌过滤 {filtered_out}）"
                + (f"，跳过重复 {skipped_dup} 条" if skipped_dup else "")
                + "。"
            )

        if not newly_matched:
            return

        if self.config.enable_toast:
            if is_first_scan or len(newly_matched) > 1:
                preview_lines = [
                    f"· {o.order_id} | {o.subject_raw[:16]} | {o.address_raw[:14]} | {o.rate_display}"
                    for o, _ in newly_matched[:3]
                ]
                extra = f"\n…等共 {len(newly_matched)} 条，点击查看详情" if len(newly_matched) > 3 else ""
                show_desktop_toast(
                    self.root,
                    title=f"发现 {len(newly_matched)} 条符合条件的家教单！",
                    body="\n".join(preview_lines) + extra,
                    on_click=self._bring_to_front,
                    play_sound=self.config.enable_sound,
                )
            else:
                o, _ = newly_matched[0]
                show_desktop_toast(
                    self.root,
                    title=f"新家教单命中：{o.order_id}（{o.rate_display}）",
                    body=f"科目：{o.subject_raw}\n地址：{o.address_raw}\n要求：{o.requirement_raw}",
                    on_click=self._bring_to_front,
                    play_sound=self.config.enable_sound,
                )
        if newly_matched:
            self._auto_push_new_orders_to_wecom([o for o, _ in newly_matched], from_watch=False)

    def _find_highlight_hits(self, order: TutorOrder) -> List[str]:
        kws = [k.strip() for k in self.config.highlight_keywords if k.strip()]
        if not kws:
            return []
        haystack = f"{order.address_raw}\n{order.subject_raw}\n{order.raw_text}"
        hits: List[str] = []
        for k in kws:
            if k == "近地铁":
                if any(m in haystack for m in ("近地铁", "地铁口", "地铁站", "地铁")):
                    hits.append(k)
            elif k in haystack:
                hits.append(k)
        return hits

    def _has_active_filters(self) -> bool:
        """现在到底有没有设筛选栏（多选）或排序组合——只用于状态栏的统计口径。

        设了的话状态栏报「本轮 +N 命中 M」；没设的话「命中」恒等于「新增」，
        报出来没信息，就只报新增数。
        与行颜色无关：颜色只看有没有命中重点关键词。
        """
        def _sel(name: str) -> set:
            w = getattr(self, name, None)
            try:
                return set(w.get_selected()) if w is not None else set()
            except Exception:  # noqa: BLE001
                return set()

        try:
            # 视图多选筛选：行政区 / 来源群 / 科目 / 年级 / 时薪
            if _sel("view_district_ms") or _sel("view_group_ms"):
                return True
            if _sel("view_subject_ms") or _sel("view_grade_ms"):
                return True
            if _sel("view_rate_ms"):
                return True
            # 排序偏好：设过任何排序因子也算（排序本身就是「我想要什么样的单」）。
            # 但「🕒 时间」不算——那是默认顺序，不是筛选偏好，拿它当偏好会让人人都「命中」。
            if any(m != "time" for m, _d in (getattr(self, "sort_factors", None) or [])):
                return True
        except Exception:  # noqa: BLE001
            return False
        return False

    def _refresh_filters_active(self) -> bool:
        """把「有没有偏好」算一次存起来：着色时逐行调用，不能每次都去读控件。"""
        self._filters_active = self._has_active_filters()
        return self._filters_active

    def _view_filters_selected(self) -> bool:
        """筛选栏里的多选（行政区 / 来源群 / 科目 / 年级 / 时薪）有没有选中项。"""
        for name in ("view_district_ms", "view_group_ms", "view_subject_ms",
                     "view_grade_ms", "view_rate_ms"):
            w = getattr(self, name, None)
            try:
                if w is not None and w.get_selected():
                    return True
            except Exception:  # noqa: BLE001
                pass
        return False

    def _any_view_filter_on(self) -> bool:
        """筛选栏 / 搜单 / 隐藏已投递 / 时间范围，只要有一项在生效就返回 True。

        这几项都会让「不符合的行被隐藏」，所以判断要不要隐藏时必须一起算上。
        注意：**排序因子不算**——排序只是换个顺序，不是筛选条件。
        以前这里借用了 _has_active_filters（它把排序也算进去），结果一开「智能排序」
        就把屏蔽词/性别不通过的单子全塞到垫底段，看起来像「按批次分组」。
        """
        try:
            if self._view_filters_selected():
                return True
            if (self.quick_search_var.get() or "").strip():
                return True
            if self.hide_applied_var.get():
                return True
            if (self.view_days_var.get() or "").strip().isdigit():
                return True
        except Exception:  # noqa: BLE001
            return False
        return False

    def _is_watch_arrived(self, order: TutorOrder) -> bool:
        """这条单子是不是「本次蹲单真正新读到的」。"""
        try:
            return make_dedup_key(order) in self._watch_arrived
        except Exception:  # noqa: BLE001
            return False

    def _row_tag_for(self, order: TutorOrder) -> str:
        """主表行着色（优先级：收藏紫 > 重点关键词暖色 > 斑马纹）。

        蹲单新到不再单独上色：新单和历史单用同一把尺子——命中重点关键词就显示
        黄色（深浅看命中个数与各词权重），没命中就是普通斑马纹。
        这样「有颜色」始终只等于「这条里出现了我关心的词」，不会因为
        「是不是刚蹲到的」再多出一层含义。
        """
        try:
            if self.store.is_favorite(order):
                return "fav"
        except Exception:  # noqa: BLE001
            pass
        return self._get_highlight_tag(order)

    def _get_highlight_tag(self, order: TutorOrder) -> str:
        """
        根据命中的重点关键词数量与权重总分返回 5 档渐变颜色标签（hl_5 最深最显眼 → hl_1 最浅）：
        - 命中关键词越多颜色越深越显眼；
        - 同数量关键词时，权重越高颜色越深、权重越低颜色越浅。
        """
        hits = self._find_highlight_hits(order)
        if not hits:
            return ""
        cnt = len(hits)
        w_sum = self._compute_highlight_weight_score(order)

        if cnt >= 3 or (cnt == 2 and w_sum >= 14):
            return "hl_5"
        if cnt == 2:
            return "hl_4" if w_sum >= 8 else "hl_3"
        # cnt == 1：按该关键词自身权重分 4 档深浅（9~10 -> hl_4, 7~8 -> hl_3, 4~6 -> hl_2, 1~3 -> hl_1）
        if w_sum >= 9:
            return "hl_4"
        if w_sum >= 7:
            return "hl_3"
        if w_sum >= 4:
            return "hl_2"
        return "hl_1"

    def _highlight_level(self, order: TutorOrder) -> int:
        """把行颜色换算成 0~5 的深浅档位（0 = 没命中重点词，5 = 最深）。

        排序必须用这个档位、而不是只用权重和：颜色是「命中个数 + 权重」一起算的，
        只看权重和会出现「3 个低权重词（最深）排在 1 个高权重词（较浅）下面」，
        屏幕上就成了「上面的颜色比下面的浅」。
        """
        return {
            "hl_5": 5, "hl_4": 4, "hl_3": 3, "hl_2": 2, "hl_1": 1,
        }.get(self._get_highlight_tag(order), 0)

    def _apply_text_highlights(self, text_widget: scrolledtext.ScrolledText) -> None:
        # 清除旧关键词高亮标签，不同关键词在正文里也用不同配色区分
        for tag in ("kw_hit", "kw_c0", "kw_c1", "kw_c2", "kw_c3", "kw_c4"):
            text_widget.tag_remove(tag, "1.0", tk.END)
        kw_colors = (
            ("#FCA5A5", "#7F1D1D"),
            ("#FDBA74", "#7C2D12"),
            ("#FDE047", "#713F12"),
            ("#7DD3FC", "#0C4A6E"),
            ("#C4B5FD", "#4C1D95"),
        )
        for idx, (bg_c, fg_c) in enumerate(kw_colors):
            text_widget.tag_configure(
                f"kw_c{idx}", background=bg_c, foreground=fg_c, font=("Microsoft YaHei UI", 11, "bold")
            )
        kws = [k.strip() for k in self.config.highlight_keywords if k.strip()]
        for idx, kw in enumerate(kws):
            tag_name = f"kw_c{idx % len(kw_colors)}"
            targets = ("近地铁", "地铁口", "地铁站", "地铁") if kw == "近地铁" else (kw,)
            for t in targets:
                start = "1.0"
                while True:
                    pos = text_widget.search(t, start, stopindex=tk.END)
                    if not pos:
                        break
                    end = f"{pos}+{len(t)}c"
                    text_widget.tag_add(tag_name, pos, end)
                    start = end

    @staticmethod
    def _clean_source_group(raw: str) -> str:
        s = (raw or "").strip()
        for suf in ("(AI历史)", "(历史)", "(新消息)"):
            if s.endswith(suf):
                s = s[: -len(suf)].strip()
        return s or "未标明"

    def _refresh_all_highlights(self) -> None:
        self._refresh_filters_active()
        for idx, (iid, order) in enumerate(self.matched_orders.items()):
            if self.store.is_applied(order):
                self.tree.item(iid, tags=("applied",))
                continue
            hl_tag = self._row_tag_for(order)
            self.tree.item(iid, tags=(hl_tag,) if hl_tag else (("odd",) if idx % 2 == 1 else ("even",)))
        self._refresh_favorites_tree()

    @staticmethod
    def _resolve_order_id(order: TutorOrder) -> str:
        """自动从原文提取真实单号；若原文确实没有单号则清晰显示「无编号」而非误导性的「单#x」。"""
        oid = (order.order_id or "").strip()
        if not oid or oid.startswith("单#") or oid == "单条消息":
            real_id = extract_order_id_from_text(order.raw_text)
            if real_id:
                order.order_id = real_id
                return real_id
            return "无编号"
        return oid

    def _build_order_row_values(self, seq_num: int, order: TutorOrder, force_star: bool = False) -> Tuple[str, ...]:
        city = self.config.selected_city or "广州"
        _, district_label, _, _ = detect_district_and_area(order.address_raw, order.raw_text, city=city)
        real_oid = self._resolve_order_id(order)
        prefix = ""
        if self.store.is_applied(order):
            prefix += "✅"
        if force_star or self.store.is_favorite(order):
            prefix += "⭐"
        oid_disp = f"{prefix} {real_oid}" if prefix else real_oid
        return (
            str(seq_num),
            self._clean_source_group(order.source_group),
            oid_disp,
            district_label,
            order.address_raw or "(见原文)",
            order.subject_raw or "(见原文)",
            order.rate_display,
            order.requirement_raw or "-",
            order.captured_at,
        )

    def _insert_matched_order(
        self,
        order: TutorOrder,
        notes: List[str],
        auto_sort: bool = True,
        update_count: bool = True,
    ) -> str:
        hl_tag = self._row_tag_for(order)
        iid = self.tree.insert(
            "",
            tk.END,
            values=self._build_order_row_values(len(self.matched_orders) + 1, order),
            tags=(hl_tag,) if hl_tag else (),
        )
        self.matched_orders[iid] = order
        self.matched_notes[iid] = list(notes)
        if auto_sort:
            self._refresh_view_filter_options()
            self._apply_current_sort()
        if update_count:
            self._update_match_count()
        return iid

    def _on_province_change(self, new_province: str) -> None:
        """切换省份：城市下拉立刻更新为该省下辖城市，并默认选中该省首城，联动刷新行政区。"""
        prov = (new_province or "广东").strip()
        cities = get_province_cities(prov)
        if not cities:
            return
        self.province_dropdown.set_province(prov)
        first_city = cities[0]
        self.city_dropdown.set_province_and_city(prov, first_city)
        self._on_city_change(first_city)

    def _on_city_change(self, new_city: str) -> None:
        """切换城市：更新行政区下拉选项为该城市下辖区，清空旧城市已选区，重算表格行政区列并保存。"""
        city = (new_city or "广州").strip()
        prov = get_province_for_city(city)
        self.config.selected_city = city
        self.province_dropdown.set_province(prov)
        self.city_dropdown.set_province_and_city(prov, city)
        self.view_district_ms.clear_selection()
        self._refresh_tree_district_column()
        self._refresh_view_filter_options()
        self._apply_current_sort()
        self.config.save(CONFIG_PATH)
        dists = get_city_districts(city)
        self._append_log(f"已切换地区为「{prov} · {city}」，行政区筛选已更新为该市下辖 {len(dists)} 个区域。")

    def _refresh_tree_district_column(self) -> None:
        """按当前所选城市重新识别并刷新看板每一行的「行政区」列。"""
        city = self.config.selected_city or "广州"
        for iid, order in list(self.matched_orders.items()):
            if not self.tree.exists(iid):
                continue
            _, dist_label, _, _ = detect_district_and_area(order.address_raw, order.raw_text, city=city)
            vals = list(self.tree.item(iid, "values"))
            if len(vals) >= 4 and vals[3] != dist_label:
                vals[3] = dist_label
                self.tree.item(iid, values=vals)

    def _capture_current_scheme_dict(self) -> dict:
        """收集当前界面的全部筛选与排序配置为一个方案字典。"""
        return {
            "selected_city": self.config.selected_city or "广州",
            "highlight_keywords": list(self.config.highlight_keywords),
            "highlight_weights": dict(self.config.highlight_weights or {}),
            "exclude_keywords": list(self.config.exclude_keywords),
            "my_gender": self.config.my_gender,
            "view_groups": sorted(self.view_group_ms.get_selected()),
            "view_districts": sorted(self.view_district_ms.get_selected()),
            "view_subjects": sorted(self.view_subject_ms.get_selected()),
            "view_grades": sorted(self.view_grade_ms.get_selected()),
            "view_rates": sorted(self.view_rate_ms.get_selected()),
            "view_days": (self.view_days_var.get() or "").strip(),
            "sort_factors": [[m, bool(d)] for m, d in self.sort_factors],
        }

    def _apply_scheme_dict(self, data: dict) -> None:
        """将一个方案字典完整应用到界面并立即重新筛选、高亮和排序。"""
        hl = list(data.get("highlight_keywords", []))
        ex = list(data.get("exclude_keywords", []))
        gender = str(data.get("my_gender") or "不限")
        if gender not in ("不限", "男", "女"):
            gender = "不限"

        self.config.highlight_keywords = hl
        if isinstance(data.get("highlight_weights"), dict):
            self.config.highlight_weights = dict(data["highlight_weights"])
        self.config.exclude_keywords = ex
        self.config.my_gender = gender

        self.highlight_kw_var.set(", ".join(hl))
        self.highlight_preset_ms.set_selected([w for w in hl if w in self._preset_highlight_words])
        self.exclude_kw_var.set(", ".join(ex))
        self.exclude_preset_ms.set_selected([w for w in ex if w in self._preset_exclude_words])
        self.gender_var.set(gender)

        scheme_city = str(data.get("selected_city") or "").strip()
        if scheme_city and get_city_districts(scheme_city):
            prov = get_province_for_city(scheme_city)
            if scheme_city != self.config.selected_city:
                self.config.selected_city = scheme_city
                self.province_dropdown.set_province(prov)
                self.city_dropdown.set_province_and_city(prov, scheme_city)
                self._refresh_tree_district_column()
            self.view_district_ms.set_options(["线上/网课", "其他/未标明"] + get_city_districts(scheme_city))
        else:
            self.view_district_ms.set_options(["线上/网课", "其他/未标明"] + get_city_districts(self.config.selected_city or "广州"))

        self.view_group_ms.set_selected(data.get("view_groups", []))
        self.view_district_ms.set_selected(data.get("view_districts", []))
        self.view_subject_ms.set_selected(data.get("view_subjects", []))
        self.view_grade_ms.set_selected(data.get("view_grades", []))
        self.view_rate_ms.set_selected(data.get("view_rates", []))

        raw_d = str(data.get("view_days") or "").strip()
        self.view_days_var.set(raw_d)
        rev_map = {"": "全部时间", "1": "当天", "3": "近3天", "7": "近一周", "15": "近15天", "30": "近30天"}
        self.view_time_preset_var.set(rev_map.get(raw_d, f"近{raw_d}天" if raw_d.isdigit() else "全部时间"))

        valid_modes = set(self._sort_btn_labels.keys())
        self.sort_factors = [
            (str(item[0]), bool(item[1]))
            for item in data.get("sort_factors", [])
            if isinstance(item, (list, tuple)) and len(item) == 2 and str(item[0]) in valid_modes
        ]
        self._refresh_sort_labels()
        self._refresh_all_highlights()
        self._apply_current_sort()

    def _refresh_scheme_buttons(self) -> None:
        if not self._scheme_names:
            self._scheme_names = ["方案一"]
        active = self.config.active_scheme if self.config.active_scheme in self._scheme_names else self._scheme_names[0]
        self.config.active_scheme = active
        saved_map = self.config.schemes or {}
        saved_names = {k for k, v in saved_map.items() if v}
        self.scheme_dropdown.update_state(self._scheme_names, active, saved_names)
        status = "已保存，下次启动自动加载" if active in saved_names else "尚未保存，选好条件后点「💾 保存到当前方案」"
        self.scheme_hint_var.set(f"当前：{active}（{status}）")

    def _add_new_scheme(self, custom_name: str = "") -> None:
        """添加新方案（留空时自动命名为 方案六、方案七...）并立即切换过去。"""
        name = (custom_name or "").strip()
        if not name:
            cn_nums = ("一", "二", "三", "四", "五", "六", "七", "八", "九", "十")
            idx = len(self._scheme_names) + 1
            while True:
                cand = f"方案{cn_nums[idx - 1]}" if idx <= len(cn_nums) else f"方案{idx}"
                if cand not in self._scheme_names:
                    name = cand
                    break
                idx += 1
        if name not in self._scheme_names:
            self._scheme_names.append(name)
            self.config.scheme_order = list(self._scheme_names)
        self._switch_scheme(name)

    def _delete_scheme(self, name: str) -> None:
        """删除多余方案（至少保留 1 个方案）。"""
        if len(self._scheme_names) <= 1:
            return
        self._scheme_names = [x for x in self._scheme_names if x != name]
        self.config.scheme_order = list(self._scheme_names)
        if isinstance(self.config.schemes, dict):
            self.config.schemes.pop(name, None)
        if self.config.active_scheme == name:
            self._switch_scheme(self._scheme_names[0])
        else:
            self.config.save(CONFIG_PATH)
            self._refresh_scheme_buttons()
        self._append_log(f"已删除方案「{name}」。")

    def _switch_scheme(self, name: str) -> None:
        """点击方案一~方案五：立即切换到该方案并设为下次启动默认方案。"""
        self.config.active_scheme = name
        saved = (self.config.schemes or {}).get(name)
        if saved:
            self._apply_scheme_dict(saved)
            self._append_log(f"已切换到「{name}」并应用其筛选与排序条件。")
        else:
            # 空方案：重置筛选和排序方便用户全新配置
            self._apply_scheme_dict({})
            self._append_log(f"已切换到空白「{name}」，选好条件后点「💾 保存到当前方案」即可保存。")
        self.config.save(CONFIG_PATH)
        self._refresh_scheme_buttons()

    def _clear_current_scheme(self) -> None:
        """一键清空当前方案的所有筛选条件、关键词、屏蔽词、性别、时间与排序，并从已保存方案中移除。"""
        active = self.config.active_scheme if self.config.active_scheme in self._scheme_names else "方案一"
        if isinstance(self.config.schemes, dict):
            self.config.schemes.pop(active, None)
        self.config.saved_view_groups = []
        self.config.saved_view_districts = []
        self.config.saved_view_subjects = []
        self.config.saved_view_grades = []
        self.config.saved_view_rates = []
        self.config.saved_view_days = ""
        self.config.saved_sort_factors = []
        self._apply_scheme_dict({})
        self.config.save(CONFIG_PATH)
        self._refresh_scheme_buttons()
        self._append_log(f"已清空「{active}」的全部筛选条件与排序。")

    def _save_current_scheme(self) -> None:
        """一键保存当前全部筛选条件与排序到当前选中的方案（方案一~方案五），下次打开自动加载。"""
        self._save_form_to_config(silent=True)
        active = self.config.active_scheme if self.config.active_scheme in self._scheme_names else "方案一"
        self.config.active_scheme = active
        if not isinstance(self.config.schemes, dict):
            self.config.schemes = {}
        scheme_data = self._capture_current_scheme_dict()
        self.config.schemes[active] = scheme_data

        # 同步兼容字段
        self.config.saved_view_groups = scheme_data["view_groups"]
        self.config.saved_view_districts = scheme_data["view_districts"]
        self.config.saved_view_subjects = scheme_data["view_subjects"]
        self.config.saved_view_grades = scheme_data["view_grades"]
        self.config.saved_view_rates = scheme_data["view_rates"]
        self.config.saved_view_days = scheme_data["view_days"]
        self.config.saved_sort_factors = scheme_data["sort_factors"]
        self.config.save(CONFIG_PATH)
        self._refresh_scheme_buttons()

        summary_parts = []
        if scheme_data.get("selected_city"):
            summary_parts.append(f"城市：{scheme_data['selected_city']}")
        if scheme_data["highlight_keywords"]:
            summary_parts.append(f"重点词：{'、'.join(scheme_data['highlight_keywords'])}")
        if scheme_data["exclude_keywords"]:
            summary_parts.append(f"屏蔽词：{'、'.join(scheme_data['exclude_keywords'])}")
        if scheme_data["my_gender"] != "不限":
            summary_parts.append(f"性别：{scheme_data['my_gender']}")
        if scheme_data["view_districts"]:
            summary_parts.append(f"行政区：{'、'.join(scheme_data['view_districts'])}")
        if scheme_data["view_subjects"]:
            summary_parts.append(f"科目：{'、'.join(scheme_data['view_subjects'])}")
        if scheme_data["view_grades"]:
            summary_parts.append(f"年级：{'、'.join(scheme_data['view_grades'])}")
        if scheme_data["view_rates"]:
            summary_parts.append(f"时薪：{'、'.join(scheme_data['view_rates'])}")
        if scheme_data["view_days"]:
            summary_parts.append(f"时间：近{scheme_data['view_days']}天")
        if self.sort_factors:
            sort_txt = " → ".join(
                f"{self._sort_btn_labels.get(m, m)}{'↓' if d else '↑'}" for m, d in self.sort_factors
            )
            summary_parts.append(f"排序：{sort_txt}")

        detail = "\n".join(f"· {x}" for x in summary_parts) if summary_parts else "· （全部默认不限）"
        self._append_log(f"已保存当前配置到「{active}」。")
        messagebox.showinfo(
            f"「{active}」已保存",
            f"已保存到【{active}】（下次启动默认加载）：\n\n{detail}",
        )

    def _restore_saved_scheme(self) -> None:
        """启动时自动加载上次激活的方案（方案一~方案五），兼容旧版单方案配置自动迁移到方案一。"""
        c = self.config
        if not isinstance(c.schemes, dict):
            c.schemes = {}
        # 兼容旧版单方案：如果 schemes 为空但旧字段有内容，自动迁入「方案一」
        if not c.schemes and any(
            (
                c.saved_view_groups,
                c.saved_view_districts,
                c.saved_view_subjects,
                c.saved_view_grades,
                c.saved_view_rates,
                c.saved_view_days,
                c.saved_sort_factors,
            )
        ):
            c.schemes["方案一"] = {
                "highlight_keywords": list(c.highlight_keywords),
                "highlight_weights": dict(c.highlight_weights or {}),
                "exclude_keywords": list(c.exclude_keywords),
                "my_gender": c.my_gender,
                "view_groups": list(c.saved_view_groups),
                "view_districts": list(c.saved_view_districts),
                "view_subjects": list(c.saved_view_subjects),
                "view_grades": list(c.saved_view_grades),
                "view_rates": list(c.saved_view_rates),
                "view_days": str(c.saved_view_days or ""),
                "sort_factors": list(c.saved_sort_factors),
            }
            c.active_scheme = "方案一"

        active = c.active_scheme if c.active_scheme in self._scheme_names else "方案一"
        c.active_scheme = active
        if active in c.schemes:
            self._apply_scheme_dict(c.schemes[active])
        elif c.saved_sort_factors:
            # 方案还没保存过，但排序按钮点过：照样把排序恢复回来
            valid_modes = set(self._sort_btn_labels.keys())
            self.sort_factors = [
                (str(item[0]), bool(item[1]))
                for item in c.saved_sort_factors
                if isinstance(item, (list, tuple)) and len(item) == 2 and str(item[0]) in valid_modes
            ]
            self._refresh_sort_labels()
            self._apply_current_sort()
        self._refresh_scheme_buttons()

    def _restore_saved_orders(self) -> None:
        """启动时自动恢复上次保存的单子与收藏夹（快速批量加载，仅对疑似旧版合单的长文本做拆单检查）。"""
        resplit_changed = False
        new_matched: Dict[str, Tuple[TutorOrder, List[str]]] = {}
        for old_key, (order, notes) in list(self.store.matched.items()):
            # 仅对长度超过 450 字且多行的疑似旧版合单记录做拆单检查，避免每次启动全量重复解析数千条单子
            if len(order.raw_text) > 450 and order.raw_text.count("\n") >= 8:
                sub_orders = split_and_parse_orders(order.raw_text, source_group=order.source_group)
                if len(sub_orders) >= 2:
                    resplit_changed = True
                    for sub in sub_orders:
                        sub.captured_at = order.captured_at
                        k = make_dedup_key(sub)
                        if k not in new_matched:
                            new_matched[k] = (sub, list(notes))
                    continue
            new_matched[old_key] = (order, notes)

        if resplit_changed:
            self.store.replace_matched(new_matched)

        # 批量插入表格：跳过逐行刷新计数，并直接用已存键查收藏/已投递状态，大幅缩短启动时间
        fav_keys = set(self.store.favorites.keys())
        applied_keys = set(self.store.applied_keys)
        city = self.config.selected_city or "广州"
        tree_insert = self.tree.insert
        rate_upgraded = False
        seq = 0
        for dedup_key, (order, notes) in self.store.matched.items():
            seq += 1
            if order.max_hourly_rate is None:
                low_r, high_r, disp_r = parse_hourly_rate(order.time_fee_raw, order.raw_text)
                if low_r is not None:
                    order.min_hourly_rate = low_r
                    order.max_hourly_rate = high_r
                    order.rate_display = disp_r
                    rate_upgraded = True
            is_app = dedup_key in applied_keys
            row_tag = "applied" if is_app else self._get_highlight_tag(order)
            _, district_label, _, _ = detect_district_and_area(order.address_raw, order.raw_text, city=city)
            real_oid = self._resolve_order_id(order)
            prefix = ("✅" if is_app else "") + ("⭐" if (dedup_key in fav_keys) else "")
            oid_disp = f"{prefix} {real_oid}" if prefix else real_oid
            vals = (
                str(seq),
                self._clean_source_group(order.source_group),
                oid_disp,
                district_label,
                order.address_raw or "(见原文)",
                order.subject_raw or "(见原文)",
                order.rate_display,
                order.requirement_raw or "-",
                order.captured_at,
            )
            iid = tree_insert("", tk.END, values=vals, tags=(row_tag,) if row_tag else ())
            self.matched_orders[iid] = order
            self.matched_notes[iid] = list(notes)

        if rate_upgraded:
            self.store.save()
        self._refresh_view_filter_options()
        self._restore_saved_scheme()
        if self.matched_orders and not (self.config.schemes or {}).get(self.config.active_scheme):
            self._apply_current_sort()
        self._update_match_count()
        self._refresh_favorites_tree()
        self._refresh_archive_tree()
        if self.store.matched or self.store.favorites or self.store.scan_sessions:
            self._append_log(
                f"已自动恢复历史记录：{len(self.store.matched)} 条已命中单子、"
                f"{len(self.store.favorites)} 条收藏单子、{len(self.store.scan_sessions)} 次导入存档。"
            )

    @staticmethod
    def _parse_duration_seconds(dur: str) -> int:
        s = (dur or "").strip()
        total = 0
        import re as _re
        m_min = _re.search(r"(\d+)\s*分", s)
        m_sec = _re.search(r"(\d+)\s*秒", s)
        if m_min:
            total += int(m_min.group(1)) * 60
        if m_sec:
            total += int(m_sec.group(1))
        return total

    def _sort_archive_by_col(self, col: str) -> None:
        """点击表头排序：点一下正序(▲)，再点一下倒序(▼)。"""
        if self._archive_sort_col == col:
            self._archive_sort_desc = not self._archive_sort_desc
        else:
            self._archive_sort_col = col
            self._archive_sort_desc = False
        self._refresh_archive_tree()

    def _refresh_archive_tree(self) -> None:
        for iid in self.archive_sess_tree.get_children():
            self.archive_sess_tree.delete(iid)
        self._archive_sessions_map.clear()

        # 更新表头 ▲ / ▼ 排序指示箭头
        for c, base_title in self._archive_col_titles.items():
            if c == self._archive_sort_col:
                arrow = " ▼" if self._archive_sort_desc else " ▲"
                self.archive_sess_tree.heading(c, text=f"{base_title}{arrow}")
            else:
                self.archive_sess_tree.heading(c, text=base_title)

        col = self._archive_sort_col
        if col == "finished_at":
            key_fn = lambda s: (str(s.get("finished_at", "")), int(s.get("session_no", 0)))
        elif col == "pages":
            key_fn = lambda s: (int(s.get("pages_scanned", 0)), int(s.get("session_no", 0)))
        elif col == "duration":
            key_fn = lambda s: (self._parse_duration_seconds(str(s.get("duration_str", ""))), int(s.get("session_no", 0)))
        elif col == "matched_count":
            key_fn = lambda s: (int(s.get("matched_count", 0)), int(s.get("session_no", 0)))
        else:
            key_fn = lambda s: int(s.get("session_no", 0))

        sessions = sorted(
            self.store.scan_sessions,
            key=key_fn,
            reverse=self._archive_sort_desc,
        )
        first_iid = None
        for s in sessions:
            no = int(s.get("session_no", 0))
            # 蹲单记录和导入记录共用这张表：蹲单的标「蹲单 #N」，一眼能分开
            label = f"蹲单 #{no}" if str(s.get("kind", "")) == "watch" else f"第 {no} 次导入"
            iid = self.archive_sess_tree.insert(
                "",
                tk.END,
                values=(
                    label,
                    s.get("finished_at", ""),
                    f"{s.get('pages_scanned', 0)} 条",
                    s.get("duration_str", "-"),
                    f"{s.get('matched_count', 0)} 条",
                ),
            )
            self._archive_sessions_map[iid] = s
            if first_iid is None:
                first_iid = iid

        cnt = len(sessions)
        watch_cnt = sum(1 for s in sessions if str(s.get("kind", "")) == "watch")
        self.archive_count_var.set(
            f"共 {cnt} 条记录（导入 {cnt - watch_cnt} · 蹲单 {watch_cnt}）"
        )
        self.notebook.tab(self.tab_archive_index, text=f"📂 导入记录 ({cnt})")

        if first_iid is not None:
            self.archive_sess_tree.selection_set(first_iid)
            self._on_archive_session_select()
        else:
            for iid in self.archive_order_tree.get_children():
                self.archive_order_tree.delete(iid)
            self._archive_orders_map.clear()

    def _on_archive_session_select(self, _event=None) -> None:
        for iid in self.archive_order_tree.get_children():
            self.archive_order_tree.delete(iid)
        self._archive_orders_map.clear()
        self.archive_detail_text.configure(state=tk.NORMAL)
        self.archive_detail_text.delete("1.0", tk.END)
        self.archive_detail_text.configure(state=tk.DISABLED)

        sel = self.archive_sess_tree.selection()
        if not sel:
            return
        sess = self._archive_sessions_map.get(sel[0])
        if not sess:
            return

        orders = self.store.get_session_orders(sess)
        if not orders and int(sess.get("matched_count", 0) or 0) > 0:
            # 旧版本存下的记录只留了索引没留单子内容，清空列表后就还原不出来。
            # 与其让人对着空表格以为记录坏了，不如把原因写清楚。
            self.archive_detail_text.configure(state=tk.NORMAL)
            self.archive_detail_text.insert(
                tk.END,
                "这条记录是旧版本存的：只留了单子的索引，没有留内容。\n"
                "当时一清空主列表，记录里的单子就跟着找不回来了。\n\n"
                "新版（v1.7.2 起）清空列表、删除单子、清理过期单，\n"
                "都会先把记录还引用着的单子转存一份，记录不会再变空。",
            )
            self.archive_detail_text.configure(state=tk.DISABLED)
        orders.sort(key=lambda item: get_order_address_sort_key(item[0]))
        for idx, (order, notes) in enumerate(orders, 1):
            iid = self.archive_order_tree.insert(
                "",
                tk.END,
                values=self._build_order_row_values(idx, order),
            )
            self._archive_orders_map[iid] = (order, notes)

    def _on_archive_order_select(self, _event=None) -> None:
        sel = self.archive_order_tree.selection()
        if not sel:
            return
        entry = self._archive_orders_map.get(sel[0])
        if not entry:
            return
        order, _ = entry
        self.archive_detail_text.configure(state=tk.NORMAL)
        self.archive_detail_text.delete("1.0", tk.END)
        self.archive_detail_text.insert(tk.END, order.raw_text)
        self.archive_detail_text.configure(state=tk.DISABLED)

    def _favorite_selected_archive_order(self) -> None:
        sel = self.archive_order_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在「该次导入命中的单子」中选中一条单子。")
            return
        entry = self._archive_orders_map.get(sel[0])
        if not entry:
            return
        order, notes = entry
        is_fav = self.store.toggle_favorite(order, notes)
        self._refresh_favorites_tree()
        self._refresh_matched_fav_stars()
        self._retag_order_rows(order)
        self._on_archive_session_select()
        self._append_log(f"{'⭐ 已收藏' if is_fav else '已取消收藏'}：{order.order_id}")

    def _copy_selected_archive_order(self) -> None:
        sel = self.archive_order_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先选中一条单子。")
            return
        entry = self._archive_orders_map.get(sel[0])
        if not entry:
            return
        order, _ = entry
        self.root.clipboard_clear()
        self.root.clipboard_append(order.raw_text)
        self._last_clipboard = order.raw_text
        self._append_log(f"已复制存档单子 {order.order_id} 原文到剪贴板。")

    # ---------- 导入记录 → 放回首页 ----------

    def _archive_session_label(self, sess: dict) -> str:
        no = int(sess.get("session_no", 0) or 0)
        return f"蹲单 #{no}" if str(sess.get("kind", "")) == "watch" else f"第 {no} 次导入"

    def _restore_selected_archive_sessions(self) -> None:
        """把「历次记录」里选中的记录（可多选）的单子整批放回首页。"""
        sessions = [
            self._archive_sessions_map[iid]
            for iid in self.archive_sess_tree.selection()
            if iid in self._archive_sessions_map
        ]
        if not sessions:
            messagebox.showinfo(
                "提示", "请先在「历次记录」里选中一条记录（按住 Ctrl / Shift 可多选）。"
            )
            return

        pairs: List[Tuple[TutorOrder, List[str]]] = []
        seen: set[str] = set()
        for sess in sessions:
            for order, notes in self.store.get_session_orders(sess):
                try:
                    k = make_dedup_key(order)
                except Exception:  # noqa: BLE001
                    continue
                if k in seen:
                    continue
                seen.add(k)
                pairs.append((order, notes))

        if len(sessions) == 1:
            origin = self._archive_session_label(sessions[0])
        else:
            origin = f"选中的 {len(sessions)} 条记录"

        if not pairs and all(int(s.get("matched_count", 0) or 0) <= 0 for s in sessions):
            messagebox.showinfo(
                "没有可放回的单子",
                f"{origin} 这次没有新增单子（拆出来的都是以前导入过的），记录里是空的。\n\n"
                "想重新筛历史单子，选一条「本次命中单数」大于 0 的记录再点「⬆ 放回首页」。",
            )
            return

        self._restore_orders_to_matched(pairs, origin)

    def _restore_orders_to_matched(self, pairs: List[Tuple[TutorOrder, List[str]]], origin: str) -> None:
        """把存档里的单子放回「✅ 命中单子」首页：去重、入库、落盘、跳到首页。"""
        if not pairs:
            messagebox.showinfo(
                "没法放回",
                f"{origin} 里没有可放回的单子。\n\n"
                "旧版本（v1.7.2 之前）存的记录只留了单子索引、没留内容，\n"
                "当时清空列表后单子就找不回来了，这类记录放不回去。",
            )
            return

        existing: set[str] = set()
        for o in self.matched_orders.values():
            try:
                existing.add(make_dedup_key(o))
            except Exception:  # noqa: BLE001
                pass

        to_add: List[Tuple[TutorOrder, List[str]]] = []
        seen: set[str] = set()
        rule_blocked = 0
        for order, notes in pairs:
            try:
                k = make_dedup_key(order)
            except Exception:  # noqa: BLE001
                continue
            if k in existing or k in seen:
                continue
            # 放回首页也要过一遍当前规则（屏蔽词/性别/年级/时薪）。
            # 否则「放回」就成了绕过屏蔽词的后门：屏蔽了 985，放回后照样回到看板。
            ok_now, notes_now = evaluate_order(order, self.config)
            if not ok_now:
                rule_blocked += 1
                continue
            seen.add(k)
            to_add.append((order, notes_now))
        skipped = len(pairs) - len(to_add) - rule_blocked

        if not to_add:
            if rule_blocked and not skipped:
                messagebox.showinfo(
                    "都放不回来",
                    f"{origin} 的 {rule_blocked} 条单子都不符合当前规则"
                    "（屏蔽词 / 性别 / 年级 / 时薪），没有可放回的。\n\n"
                    "想放回的话，先去左边把对应的屏蔽词删掉、或把性别改成「不限」，再试一次。",
                )
            else:
                messagebox.showinfo(
                    "不用放回",
                    f"{origin} 的 {len(pairs)} 条单子已经都在首页列表里了，没有需要补的。",
                )
            return

        # 筛选栏正生效时，放回后不符合条件的会被藏起来，先问清楚要哪种
        if self._any_view_filter_on():
            ans = messagebox.askyesnocancel(
                "放回首页确认",
                f"准备把 {origin} 的 {len(to_add)} 条单子放回首页。\n\n"
                "当前筛选栏有条件在生效，不符合条件的单子会被隐藏。\n\n"
                "· 点【是】：先清空筛选栏（行政区 / 来源群 / 科目 / 年级 / 时薪 / 时间 / 搜单），全部显示\n"
                "· 点【否】：保留当前筛选，只显示符合条件的那部分\n"
                "· 点【取消】：不放回",
            )
            if ans is None:
                return
            if ans:
                self._reset_view_filters()
                if (self.quick_search_var.get() or "").strip():
                    self.quick_search_var.set("")
                if self.hide_applied_var.get():
                    self.hide_applied_var.set(False)

        new_iids: List[str] = []
        try:
            # 一次可能放回上千条，先换成忙碌光标，别让人以为卡死了
            self.root.config(cursor="watch")
            self.root.update_idletasks()
        except Exception:  # noqa: BLE001
            pass
        try:
            for order, notes in to_add:
                iid = self._insert_matched_order(order, notes, auto_sort=False, update_count=False)
                if iid:
                    new_iids.append(iid)
                try:
                    k = make_dedup_key(order)
                    self.store.matched[k] = (order, list(notes))
                    self.store.seen_keys.add(k)
                except Exception:  # noqa: BLE001
                    pass
        finally:
            try:
                self.root.config(cursor="")
            except Exception:  # noqa: BLE001
                pass
        try:
            self.store.save()
        except Exception as exc:  # noqa: BLE001
            self._append_log(f"⚠️ 放回首页落盘失败：{exc}")

        self._refresh_view_filter_options()
        self._apply_current_sort()
        self._update_match_count()
        self.notebook.select(self.tab_matched_index)

        # 选中第一条真正显示出来的放回单，省得用户自己去翻
        visible_rows = set(self.tree.get_children())
        for iid in new_iids:
            if iid in visible_rows:
                try:
                    self.tree.selection_set(iid)
                    self.tree.focus(iid)
                    self.tree.see(iid)
                    self._tree_anchor = iid
                    self._on_tree_select()
                except Exception:  # noqa: BLE001
                    pass
                break

        visible = len(visible_rows)
        total = len(self.matched_orders)
        msg = f"已把 {origin} 的 {len(to_add)} 条单子放回首页"
        if skipped:
            msg += f"（{skipped} 条本来就在列表里，已跳过）"
        if rule_blocked:
            msg += f"（{rule_blocked} 条不符合当前规则，没放回）"
        if visible < total:
            msg += f"。当前筛选下显示 {visible} / {total} 条，清掉筛选条件可看全部"
        self._append_log(msg)
        messagebox.showinfo("放回首页完成", msg + "。")

    def _on_archive_order_right_click(self, event: tk.Event) -> None:
        """存档单子右键菜单：放回首页（这一条）/ 复制 / 收藏。"""
        iid = self.archive_order_tree.identify_row(event.y)
        entry = self._archive_orders_map.get(iid) if iid else None
        if not entry:
            return
        self.archive_order_tree.selection_set(iid)
        self.archive_order_tree.focus(iid)
        self._on_archive_order_select()
        order, notes = entry
        p = self._get_palette(self.config.theme_mode)
        menu = tk.Menu(
            self.root,
            tearoff=0,
            bg=p["card_bg"],
            fg=p["text"],
            activebackground=p["accent"],
            activeforeground="#FFFFFF",
            font=("Microsoft YaHei UI", 10),
        )
        menu.add_command(
            label="⬆ 放回首页（这一条）",
            command=lambda o=order, n=notes: self._restore_orders_to_matched([(o, n)], "选中的这条单子"),
        )
        menu.add_command(label="📋 复制该单原文", command=self._copy_selected_archive_order)
        menu.add_command(
            label="⭐ 取消收藏" if self.store.is_favorite(order) else "⭐ 收藏该单",
            command=self._favorite_selected_archive_order,
        )
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _delete_selected_archive(self) -> None:
        sel = self.archive_sess_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在「历次导入记录」里选中要删除的存档（按住 Ctrl 或 Shift 可多选）。")
            return
        nos = set()
        for iid in sel:
            sess = self._archive_sessions_map.get(iid)
            if sess:
                nos.add(int(sess.get("session_no", 0)))
        if not nos:
            return
        tip = (
            f"确定删除「第 {next(iter(nos))} 次导入」的存档记录吗？（不影响收藏夹）"
            if len(nos) == 1
            else f"确定批量删除选中的 {len(nos)} 条导入存档记录吗？（不影响收藏夹）"
        )
        if messagebox.askyesno("批量删除存档", tip):
            self.store.delete_scan_sessions(nos)
            self._refresh_archive_tree()
            self._append_log(f"已批量删除 {len(nos)} 条导入存档。")

    def _delete_zero_matched_archives(self) -> None:
        zero_cnt = sum(1 for s in self.store.scan_sessions if int(s.get("matched_count", 0)) == 0)
        if zero_cnt == 0:
            messagebox.showinfo("提示", "当前没有命中数为 0 的空存档。")
            return
        if messagebox.askyesno(
            "删除 0 命中存档",
            f"确定一键删除全部 {zero_cnt} 条「本次命中 0 条」的空导入存档吗？",
        ):
            removed = self.store.delete_zero_matched_sessions()
            self._refresh_archive_tree()
            self._append_log(f"已一键删除 {removed} 条 0 命中的空导入存档。")

    def _clear_all_archives(self) -> None:
        total = len(self.store.scan_sessions)
        if total == 0:
            messagebox.showinfo("提示", "当前没有可清空的导入存档。")
            return
        if messagebox.askyesno(
            "清空全部存档",
            f"确定一键清空全部 {total} 条导入存档记录吗？（不会影响「⭐ 收藏」和「✅ 命中单子」）",
        ):
            self.store.clear_all_scan_sessions()
            self._refresh_archive_tree()
            self._append_log(f"已一键清空全部 {total} 条导入存档。")

    def _refresh_favorites_tree(self) -> None:
        for iid in self.fav_tree.get_children():
            self.fav_tree.delete(iid)
        self.fav_orders.clear()

        items = sorted(
            self.store.favorites.items(),
            key=lambda kv: get_order_address_sort_key(kv[1][0]),
        )
        for idx, (key, (order, notes)) in enumerate(items, 1):
            hl_tag = self._get_highlight_tag(order)
            iid = self.fav_tree.insert(
                "",
                tk.END,
                values=self._build_order_row_values(idx, order, force_star=True),
                tags=(hl_tag,) if hl_tag else (),
            )
            self.fav_orders[iid] = (key, order, notes)

        cnt = len(self.fav_orders)
        self.fav_count_var.set(f"已收藏 {cnt} 条意向单子（永久保存，关窗重开不丢失）")
        self.notebook.tab(self.tab_fav_index, text=f"⭐ 收藏 ({cnt})")

    def _refresh_matched_fav_stars(self) -> None:
        for iid, order in self.matched_orders.items():
            vals = list(self.tree.item(iid, "values"))
            if len(vals) >= 3:
                vals[2] = f"⭐ {order.order_id}" if self.store.is_favorite(order) else order.order_id
                self.tree.item(iid, values=vals)

    def _toggle_selected_favorite(self) -> None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在列表中点击选中一条单子再收藏。")
            return
        iid = sel[0]
        order = self.matched_orders.get(iid)
        notes = self.matched_notes.get(iid, [])
        if not order:
            return
        is_fav = self.store.toggle_favorite(order, notes)
        self._refresh_matched_fav_stars()
        self._refresh_favorites_tree()
        self._retag_order_rows(order)
        self._append_log(f"{'⭐ 已收藏' if is_fav else '已取消收藏'}：{order.order_id}（{order.address_raw[:16]}）")

    def _retag_order_rows(self, order: TutorOrder) -> None:
        """某条单子的收藏/投递状态变了：把主表里对应的行重新上色（不动排序）。"""
        try:
            key = make_dedup_key(order)
        except Exception:  # noqa: BLE001
            return
        for iid, o in self.matched_orders.items():
            try:
                if make_dedup_key(o) != key:
                    continue
                if self.store.is_applied(o):
                    self.tree.item(iid, tags=("applied",))
                else:
                    tag = self._row_tag_for(o)
                    if tag:
                        self.tree.item(iid, tags=(tag,))
                    else:
                        odd = self.tree.index(iid) % 2 == 1
                        self.tree.item(iid, tags=("odd",) if odd else ("even",))
            except Exception:  # noqa: BLE001
                continue

    def _on_fav_tree_select(self, _event=None) -> None:
        sel = self.fav_tree.selection()
        if not sel:
            return
        entry = self.fav_orders.get(sel[0])
        if not entry:
            return
        _, order, _ = entry
        self.fav_detail_text.configure(state=tk.NORMAL)
        self.fav_detail_text.delete("1.0", tk.END)
        header = f"【⭐ 已收藏 | 来源：{order.source_group or '监听'} | 估算时薪：{order.rate_display}】\n\n"
        self.fav_detail_text.insert(tk.END, header + order.raw_text)
        self._apply_text_highlights(self.fav_detail_text)
        self.fav_detail_text.configure(state=tk.DISABLED)

    def _copy_selected_favorite(self) -> None:
        sel = self.fav_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在收藏列表中点击选中一条单子。")
            return
        entry = self.fav_orders.get(sel[0])
        if not entry:
            return
        _, order, _ = entry
        self.root.clipboard_clear()
        self.root.clipboard_append(order.raw_text)
        self._last_clipboard = order.raw_text
        self._append_log(f"已复制收藏单子 {order.order_id} 原文到剪贴板。")

    def _remove_selected_favorite(self) -> None:
        sel = self.fav_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在收藏列表中点击选中要取消收藏的单子。")
            return
        entry = self.fav_orders.get(sel[0])
        if not entry:
            return
        key, order, _ = entry
        self.store.remove_favorite(key)
        self._refresh_favorites_tree()
        self._refresh_matched_fav_stars()
        self.fav_detail_text.configure(state=tk.NORMAL)
        self.fav_detail_text.delete("1.0", tk.END)
        self.fav_detail_text.configure(state=tk.DISABLED)
        self._append_log(f"已取消收藏：{order.order_id}")

    @staticmethod
    def _format_duration(seconds: float) -> str:
        sec = max(0, int(round(seconds)))
        if sec < 60:
            return f"{sec}秒"
        mins, rem = divmod(sec, 60)
        return f"{mins}分{rem:02d}秒"

    def _persist_sort_factors(self) -> None:
        """把当前排序立刻写进配置。

        以前排序只在点「💾 保存到当前方案」时才落盘，重启后悄悄回到「按时间」，
        用户会以为智能排序根本没生效。点一下按钮就记住，才符合直觉。
        """
        try:
            data = [[str(m), bool(d)] for m, d in self.sort_factors]
            self.config.saved_sort_factors = data
            active = self.config.active_scheme
            if (
                active
                and active in self._scheme_names
                and isinstance(self.config.schemes, dict)
                and isinstance(self.config.schemes.get(active), dict)
            ):
                self.config.schemes[active]["sort_factors"] = data
            self.config.save(CONFIG_PATH)
        except Exception:  # noqa: BLE001
            pass

    def _set_sort_mode(self, mode: str) -> None:
        """三态切换 + 多因子叠加：第1下正序(蓝↑) → 第2下倒序(橙↓) → 第3下取消恢复默认。

        「🕒 时间」和其他按钮完全同一套：正序=旧→新，倒序=新→旧，
        第三下取消后回到默认顺序（也是最新在上，但按钮熄灭、不再算作排序因子）。
        """
        for idx, (m, desc) in enumerate(self.sort_factors):
            if m == mode:
                if not desc:
                    self.sort_factors[idx] = (m, True)
                else:
                    self.sort_factors.pop(idx)
                break
        else:
            self.sort_factors.append((mode, False))
        self._refresh_sort_labels()
        self._apply_current_sort()
        self._persist_sort_factors()

    def _reset_sort_factors(self) -> None:
        self.sort_factors.clear()
        self._refresh_sort_labels()
        self._apply_current_sort()
        self._persist_sort_factors()

    def _compute_highlight_weight_score(self, order: TutorOrder) -> float:
        """按用户设置的各重点关键词权重（默认 5）计算该单子的重点关键词总权重分。"""
        hits = self._find_highlight_hits(order)
        if not hits:
            return 0.0
        weights = self.config.highlight_weights or {}
        return float(sum(max(1, min(10, int(weights.get(k, 5)))) for k in hits))

    @staticmethod
    @functools.lru_cache(maxsize=8192)
    def _compute_base_smart_score(
        subject_raw: str,
        requirement_raw: str,
        raw_head: str,
        max_hourly_rate: float | None,
    ) -> float:
        """缓存单子固有智能基础分（非985/211偏好 + 数学偏好 + 低年级偏好 + 时薪分），排序提速 2~3 倍。"""
        score = 0.0
        req_and_raw = f"{requirement_raw}\n{raw_head}"
        subj_src = f"{subject_raw} {raw_head[:80]}"

        elite_kws = (
            "985", "211", "双一流", "C9", "中大", "中山大学", "华工", "华南理工",
            "暨大", "暨南大学", "华师", "华南师大", "重点大学", "名校", "研究生", "硕士", "博士",
        )
        score += -35.0 if any(k in req_and_raw for k in elite_kws) else 15.0

        if any(k in subj_src for k in ("数学", "奥数")):
            score += 18.0
            if not any(k in subject_raw for k in ("英语", "语文", "物理", "化学", "全科")):
                score += 4.0

        grade_text = f"{subject_raw} {raw_head[:60]}"
        if any(k in grade_text for k in ("幼儿园", "幼小衔接", "学前", "一年级", "二年级", "三年级", "1年级", "2年级", "3年级")):
            score += 18.0
        elif any(k in grade_text for k in ("四年级", "五年级", "六年级", "4年级", "5年级", "6年级")):
            score += 14.0
        elif "小学" in grade_text:
            score += 15.0
        elif any(k in grade_text for k in ("初一", "七年级", "7年级")):
            score += 9.0
        elif any(k in grade_text for k in ("初二", "八年级", "8年级")):
            score += 6.0
        elif any(k in grade_text for k in ("初三", "九年级", "9年级", "中考")):
            score += 3.0
        elif "初中" in grade_text:
            score += 6.0
        elif any(k in grade_text for k in ("高一", "高二", "高三", "高中", "高考")):
            score -= 5.0

        if max_hourly_rate is not None:
            score += min(25.0, float(max_hourly_rate) / 10.0)
        return score

    def _compute_smart_score(self, order: TutorOrder) -> float:
        """
        结合用户的专属偏好计算每条单子的智能排序综合得分（固有部分已 LRU 缓存）：
        1. 学历不要求 985/211 优先；2. 时薪越高越靠前；3. 年级越低越靠前；
        4. 科目偏数学优先；5. 发布时间越新越靠前；6. 叠加特别标出关键词与性别匹配。
        """
        score = self._compute_base_smart_score(
            order.subject_raw or "",
            order.requirement_raw or "",
            (order.raw_text or "")[:240],
            order.max_hourly_rate,
        )
        # 叠加动态重点关键词权重分
        score += self._compute_highlight_weight_score(order) * 6.0

        # 发布时间越接近现在越靠前（最高 +18 分，按距今小时数平滑衰减）
        t_tuple = self._time_sort_key(order.captured_at)
        if t_tuple[0] > 0:
            try:
                order_dt = datetime(t_tuple[0], t_tuple[1], t_tuple[2], t_tuple[3], t_tuple[4])
                hours_ago = max(0.0, (datetime.now() - order_dt).total_seconds() / 3600.0)
                if hours_ago <= 24.0:
                    score += 18.0 - (hours_ago / 24.0) * 4.0
                elif hours_ago <= 72.0:
                    score += 14.0 - ((hours_ago - 24.0) / 48.0) * 6.0
                elif hours_ago <= 168.0:
                    score += 8.0 - ((hours_ago - 72.0) / 96.0) * 6.0
                else:
                    score += max(0.0, 2.0 - (hours_ago - 168.0) / 168.0)
            except Exception:
                pass

        hay = f"{order.address_raw}\n{order.requirement_raw}\n{(order.raw_text or '')[:200]}"
        # 性别匹配度
        if self.config.my_gender == "男":
            if any(k in hay for k in ("男大学生", "男老师", "限男")):
                score += 8.0
            elif "男女不限" in hay:
                score += 3.0
        elif self.config.my_gender == "女":
            if any(k in hay for k in ("女大学生", "女老师", "限女")):
                score += 8.0
            elif "男女不限" in hay:
                score += 3.0

        return score

    def _refresh_sort_labels(self) -> None:
        circled = ("①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧")
        active_map: Dict[str, Tuple[int, bool]] = {
            m: (idx, desc) for idx, (m, desc) in enumerate(self.sort_factors)
        }
        multi = len(self.sort_factors) > 1
        for mode_key, btn in self.sort_buttons.items():
            base = self._sort_btn_labels[mode_key]
            if mode_key in active_map:
                order_idx, desc = active_map[mode_key]
                prefix = circled[order_idx] if (multi and order_idx < len(circled)) else ""
                arrow = "↓" if desc else "↑"
                btn.configure(
                    text=f"{prefix}{base}{arrow}",
                    style="SortDesc.TButton" if desc else "SortAsc.TButton",
                )
            else:
                btn.configure(text=base, style="TButton")

        if not self.sort_factors:
            # 一个排序按钮都没点：列表按默认顺序（时间倒序，最新在上）。
            # 这里刻意不把「🕒 时间」点亮——否则它跟「时间↑（正序）」长得一样，
            # 用户分不清现在是「没排序」还是「按正序排」，也看不出第三下取消有没有生效。
            self.sort_status_var.set("当前：默认顺序（最新在上）· 点按钮可叠加排序")
        else:
            parts = [
                f"{i + 1}.{self._sort_btn_labels[m]}{'↓' if d else '↑'}"
                for i, (m, d) in enumerate(self.sort_factors)
            ]
            self.sort_status_var.set("当前：" + " → ".join(parts))

    @staticmethod
    @functools.lru_cache(maxsize=4096)
    def _time_sort_key(captured_at: str) -> Tuple[int, int, int, int, int]:
        """将 '12-07 15:30' / '2026-12-07 15:30' / '23:45:12' 统一解析为可精确比较的时间元组（带缓存）。"""
        s = (captured_at or "").strip()
        if not s:
            return (0, 0, 0, 0, 0)
        m_full = _re_mod.search(r"(\d{4})-(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})", s)
        if m_full:
            return (int(m_full.group(1)), int(m_full.group(2)), int(m_full.group(3)), int(m_full.group(4)), int(m_full.group(5)))
        now = datetime.now()
        m_md = _re_mod.search(r"(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})", s)
        if m_md:
            mo, dy = int(m_md.group(1)), int(m_md.group(2))
            yr = now.year - 1 if (mo, dy) > (now.month, now.day) else now.year
            return (yr, mo, dy, int(m_md.group(3)), int(m_md.group(4)))
        m_hm = _re_mod.search(r"(\d{1,2}):(\d{2})", s)
        if m_hm:
            return (now.year, now.month, now.day, int(m_hm.group(1)), int(m_hm.group(2)))
        return (0, 0, 0, 0, 0)

    @staticmethod
    @functools.lru_cache(maxsize=4096)
    def _extract_subject_tags_cached(subject_raw: str, raw_head: str) -> Tuple[str, ...]:
        src = f"{subject_raw} {raw_head}"
        canon = (
            "数学", "英语", "语文", "物理", "化学", "生物", "地理", "历史",
            "政治", "道法", "科学", "奥数", "全科", "作业", "口语", "编程", "钢琴", "美术",
        )
        found = tuple(c for c in canon if c in src)
        return found if found else ("其他",)

    @classmethod
    def _extract_subject_tags(cls, order: TutorOrder) -> List[str]:
        """从单子的科目字段提取标准科目列表，用于动态下拉筛选（带缓存）。"""
        return list(cls._extract_subject_tags_cached(order.subject_raw or "", (order.raw_text or "")[:80]))

    @staticmethod
    @functools.lru_cache(maxsize=4096)
    def _extract_grade_labels_cached(subject_raw: str, raw_head: str) -> Tuple[str, ...]:
        src = f"{subject_raw} {raw_head}"
        # 去掉“期中考/期中考试”，防止误命中“中考→初三”
        clean_src = _re_mod.sub(r"期中考试?", "", src)
        # 去掉“职高二年级/职高一年级/职高三年级”里的“X年级”误判
        clean_src = clean_src.replace("职高一年级", "高一").replace("职高二年级", "高二").replace("职高三年级", "高三")

        rules = (
            (("幼儿园", "幼小衔接", "幼升小", "学前", "小班", "中班", "大班"), "幼小/学前"),
            (("高一", "10年级", "职高一"), "高一"),
            (("高二", "11年级", "职高二"), "高二"),
            (("高三", "12年级", "高考", "职高三"), "高三"),
            (("初一", "七年级", "7年级"), "初一"),
            (("初二", "八年级", "8年级"), "初二"),
            (("初三", "九年级", "9年级", "中考"), "初三"),
            (("一年级", "1年级", "小一"), "一年级"),
            (("二年级", "2年级", "小二"), "二年级"),
            (("三年级", "3年级", "小三"), "三年级"),
            (("四年级", "4年级", "小四"), "四年级"),
            (("五年级", "5年级", "小五"), "五年级"),
            (("六年级", "6年级", "小六"), "六年级"),
        )
        found: List[str] = []
        for kws, label in rules:
            if any(k in clean_src for k in kws):
                found.append(label)
        if not found:
            if "小学" in clean_src:
                found.append("小学")
            if "初中" in clean_src:
                found.append("初中")
            if "高中" in clean_src:
                found.append("高中")
        return tuple(found) if found else ("其他/未标明",)

    @classmethod
    def _extract_grade_labels(cls, order: TutorOrder) -> List[str]:
        """提取单子的所有标准年级标签（带缓存）。"""
        return list(cls._extract_grade_labels_cached(order.subject_raw or "", (order.raw_text or "")[:180]))

    @staticmethod
    def _extract_rate_bucket(order: TutorOrder) -> str:
        """按实际家教时薪分布区间归类，用于动态时薪下拉筛选。"""
        r = order.max_hourly_rate
        if r is None:
            return "自报价/未标明"
        if r < 80:
            return "80元以下"
        if r < 100:
            return "80-100元/时"
        if r < 120:
            return "100-120元/时"
        if r < 150:
            return "120-150元/时"
        if r < 200:
            return "150-200元/时"
        return "200元/时以上"

    def _archive_source_groups(self) -> set:
        """存档池里出现过的来源群（缓存，按存档条数失效）。

        科目 / 年级 / 时薪 已有固定项，不再依赖存档；只有群名必须从数据里攒。
        """
        n = len(self.store.archive_orders)
        cache = getattr(self, "_archive_group_cache", None)
        if cache is not None and cache.get("n") == n:
            return cache["group"]
        groups: set = set()
        for order in self.store.iter_archive_orders():
            g = self._clean_source_group(order.source_group)
            if g:
                groups.add(g)
        self._archive_group_cache = {"n": n, "group": groups}
        return groups

    def _cleanup_stale_groups(self) -> None:
        """启动时清理「超过 30 天没出现过」的来源群名。

        基准取「上次运行日期」而不是今天：万一用户一个月没开程序，
        上次见过的群不会被当成过期清掉。
        """
        cfg = self.config
        today = datetime.now().date()
        known = list(getattr(cfg, "known_source_groups", None) or [])
        seen = dict(getattr(cfg, "group_last_seen", None) or {})
        raw_last = (getattr(cfg, "last_run_date", "") or "").strip()
        try:
            last_run = datetime.fromisoformat(raw_last).date() if raw_last else today
        except ValueError:
            last_run = today
        cutoff = (last_run - timedelta(days=30)).isoformat()
        keep = [g for g in known if (seen.get(g) or last_run.isoformat()) >= cutoff]
        removed = len(known) - len(keep)
        cfg.known_source_groups = keep
        cfg.group_last_seen = {g: d for g, d in seen.items() if g in keep}
        cfg.last_run_date = today.isoformat()
        try:
            cfg.save(CONFIG_PATH)
        except Exception:
            pass
        if removed:
            try:
                self._append_log(f"已自动清理 {removed} 个 30 天没出现过的来源群名。")
            except Exception:
                pass

    def _delete_known_group(self, group_name: str) -> None:
        """从「来源群」下拉里永久删掉一个群名（只删记忆，不动任何单子）。"""
        cfg = self.config
        cfg.known_source_groups = [
            g for g in (getattr(cfg, "known_source_groups", None) or []) if g != group_name
        ]
        seen = dict(getattr(cfg, "group_last_seen", None) or {})
        seen.pop(group_name, None)
        cfg.group_last_seen = seen
        try:
            cfg.save(CONFIG_PATH)
        except Exception:
            pass
        self._refresh_view_filter_options()
        self._apply_current_sort()
        # 若还有单，refresh 会把它重新加回来（说明这个群确实在用）
        if group_name in self.view_group_ms._items:
            try:
                self._append_log(f"「{group_name}」还有单子，群名已保留。")
            except Exception:
                pass
        else:
            try:
                self._append_log(f"已从来源群下拉里移除「{group_name}」。")
            except Exception:
                pass

    def _refresh_view_filter_options(self) -> None:
        """刷新筛选下拉：年级 / 科目 / 时薪 是固定项，永远可选。

        固定项与「当前有没有单子、有没有存档」完全无关——列表清空、存档清空，
        照样能在下拉里勾选。数据里出现表外的新值（新科目、新年级写法）自动追加。
        来源群没法凭空预设，改为看板 + 存档 + config 历史记忆三路合并。
        """
        group_counts: Dict[str, int] = {}
        subject_counts: Dict[str, int] = {}
        grade_counts: Dict[str, int] = {}
        rate_counts: Dict[str, int] = {}

        for order in self.matched_orders.values():
            g = self._clean_source_group(order.source_group)
            if g:
                group_counts[g] = group_counts.get(g, 0) + 1
            for s in set(self._extract_subject_tags(order)):
                subject_counts[s] = subject_counts.get(s, 0) + 1
            labels = set(self._extract_grade_labels(order))
            for label in labels:
                key = _GRADE_LABEL_ALIAS.get(label, label)
                if key in GRADE_AGGREGATE_MAP:
                    continue  # 裸「小学/初中/高中」归聚合项，由下面统一计数
                grade_counts[key] = grade_counts.get(key, 0) + 1
            for agg, members in GRADE_AGGREGATE_MAP.items():
                if labels & members:
                    grade_counts[agg] = grade_counts.get(agg, 0) + 1
            rb = self._extract_rate_bucket(order)
            rate_counts[rb] = rate_counts.get(rb, 0) + 1

        # 固定项打底，表外新值追加在后面（保证一个都不丢）
        subj_vals = list(FIXED_SUBJECT_OPTIONS)
        for s in sorted(subject_counts):
            if s not in FIXED_SUBJECT_OPTIONS:
                subj_vals.append(s)

        grade_vals = list(FIXED_GRADE_OPTIONS)
        for g in sorted(grade_counts):
            if g not in FIXED_GRADE_OPTIONS:
                grade_vals.append(g)

        rate_vals = list(FIXED_RATE_OPTIONS)
        for rb in sorted(rate_counts):
            if rb not in FIXED_RATE_OPTIONS:
                rate_vals.append(rb)

        # 来源群：看板统计 + 存档 + 历史记忆三路合并。
        # 群名没法像科目那样预设，所以把见过的群永久记进 config，
        # 清空列表、清空存档之后仍然能选。
        if not getattr(self, "_group_cleanup_done", False):
            self._group_cleanup_done = True
            self._cleanup_stale_groups()

        arc_groups = self._archive_source_groups() if self.store.archive_orders else set()
        known_groups = set(getattr(self.config, "known_source_groups", None) or [])
        group_pool = set(group_counts) | arc_groups | known_groups

        # 只有「真的有单」的群才刷新最后出现日期；纯记忆的群保持原日期，
        # 这样 30 天没单的群才会被 _cleanup_stale_groups 清掉。
        active_groups = set(group_counts) | arc_groups
        today_str = datetime.now().date().isoformat()
        seen = dict(getattr(self.config, "group_last_seen", None) or {})
        for g in active_groups:
            seen[g] = today_str
        for g in group_pool:
            seen.setdefault(g, today_str)
        seen = {g: seen[g] for g in group_pool}

        if group_pool != known_groups or seen != (getattr(self.config, "group_last_seen", None) or {}):
            try:
                self.config.known_source_groups = sorted(group_pool)
                self.config.group_last_seen = seen
                save_cfg = getattr(self.config, "save", None)
                if callable(save_cfg):
                    save_cfg(CONFIG_PATH)
            except Exception:
                pass  # 记忆失败不影响筛选本身
        group_vals = sorted(group_pool)

        city = self.config.selected_city or "广州"
        dist_vals = ["线上/网课", "其他/未标明"] + get_city_districts(city)

        self.view_group_ms.set_options(group_vals, group_counts)
        self.view_district_ms.set_options(dist_vals)
        self.view_subject_ms.set_options(subj_vals, subject_counts)
        self.view_grade_ms.set_options(grade_vals, grade_counts)
        self.view_rate_ms.set_options(rate_vals, rate_counts)

    def _on_view_time_preset_change(self, _event=None) -> None:
        preset_map = {"全部时间": "", "当天": "1", "近3天": "3", "近一周": "7", "近15天": "15", "近30天": "30"}
        self.view_days_var.set(preset_map.get(self.view_time_preset_var.get(), ""))
        self._apply_current_sort()

    def _on_view_custom_days_change(self, _event=None) -> None:
        raw = self.view_days_var.get().strip()
        rev_map = {"": "全部时间", "1": "当天", "3": "近3天", "7": "近一周", "15": "近15天", "30": "近30天"}
        self.view_time_preset_var.set(rev_map.get(raw, f"近{raw}天" if raw.isdigit() else "全部时间"))
        self._apply_current_sort()

    def _reset_view_filters(self) -> None:
        for ms in (
            self.view_group_ms,
            self.view_district_ms,
            self.view_subject_ms,
            self.view_grade_ms,
            self.view_rate_ms,
        ):
            ms.clear_selection()
        self.view_time_preset_var.set("全部时间")
        self.view_days_var.set("")
        self._apply_current_sort()

    def _toggle_collapsible_bars(self) -> None:
        """一键收起/展开上方 5 行工具与筛选栏，给表格腾出更多阅读空间。"""
        if self._bars_collapsed:
            self.collapsible_bars_frame.pack(fill=tk.X, before=self.split_matched)
            self._bars_collapsed = False
            self.collapse_bars_btn.configure(text="🔼 收起筛选栏")
        else:
            self.collapsible_bars_frame.pack_forget()
            self._bars_collapsed = True
            self.collapse_bars_btn.configure(text="🔽 展开筛选栏")

    def _schedule_quick_search(self) -> None:
        if self._quick_search_after_id is not None:
            try:
                self.root.after_cancel(self._quick_search_after_id)
            except Exception:
                pass
        self._quick_search_after_id = self.root.after(200, self._apply_current_sort)

    def _clear_quick_search(self) -> None:
        if self.quick_search_var.get():
            self.quick_search_var.set("")
            self._apply_current_sort()

    def _on_tree_right_click(self, event: tk.Event) -> None:
        """表格右键快捷菜单：复制原文 / 标记已投递 / 收藏 / 删除此单。"""
        iid = self.tree.identify_row(event.y)
        if not iid or iid not in self.matched_orders:
            return
        self.tree.selection_set(iid)
        self.tree.focus(iid)
        self._on_tree_select()
        order = self.matched_orders[iid]

        p = self._get_palette(self.config.theme_mode)
        menu = tk.Menu(
            self.root,
            tearoff=0,
            bg=p["card_bg"],
            fg=p["text"],
            activebackground=p["accent"],
            activeforeground="#FFFFFF",
            font=("Microsoft YaHei UI", 10),
        )
        is_app = self.store.is_applied(order)
        is_fav = self.store.is_favorite(order)
        menu.add_command(label="📋 复制该单原文", command=self._copy_selected_order)
        menu.add_command(
            label="📲 推送此单到手机",
            command=lambda o=order: self._push_single_order_to_wecom(o),
        )
        menu.add_command(
            label="↩️ 取消「已投递」标记" if is_app else "✅ 标记为「已投递」",
            command=lambda i=iid: self._toggle_order_applied(i),
        )
        menu.add_command(
            label="☆ 取消收藏" if is_fav else "⭐ 收藏此单",
            command=self._toggle_selected_favorite,
        )
        tags = self.tree.item(iid, "tags")
        tag_list = tags if isinstance(tags, (list, tuple)) else str(tags).split()
        if "tail" in tag_list:
            menu.add_command(
                label="❓ 为什么是灰色（诊断）",
                command=lambda i=iid: self._show_gray_reason(i),
            )
        menu.add_separator()
        menu.add_command(label="🗑️ 删除此单", command=lambda i=iid: self._delete_single_order(i))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _toggle_order_applied(self, iid: str) -> None:
        order = self.matched_orders.get(iid)
        if not order:
            return
        now_applied = self.store.toggle_applied(order)
        vals = list(self.tree.item(iid, "values"))
        seq_num = int(vals[0]) if vals and str(vals[0]).isdigit() else 1
        self.tree.item(iid, values=self._build_order_row_values(seq_num, order))
        if now_applied:
            self.tree.item(iid, tags=("applied",))
            self._append_log(f"已标记「{self._resolve_order_id(order)}」为已投递。")
        else:
            hl_tag = self._row_tag_for(order)
            self.tree.item(iid, tags=(hl_tag,) if hl_tag else ("even",))
            self._append_log(f"已取消「{self._resolve_order_id(order)}」的已投递标记。")
        if self.hide_applied_var.get():
            self._apply_current_sort()

    def _delete_single_order(self, iid: str) -> None:
        order = self.matched_orders.get(iid)
        if not order:
            return
        # 删除没有回收站（也不能撤销），所以先把关键信息摆出来让用户核对一遍。
        # 默认按钮放在「否」上：手滑按回车不会真删。
        lines = ["确定删除这条单子吗？", ""]
        lines.append(f"单号：{self._resolve_order_id(order)}")
        if order.subject_raw:
            lines.append(f"科目：{order.subject_raw}")
        if order.address_raw:
            lines.append(f"地址：{order.address_raw}")
        if order.source_group:
            lines.append(f"来源：{self._clean_source_group(order.source_group)}")
        if order.captured_at:
            lines.append(f"时间：{order.captured_at}")
        lines.append("")
        if self.store.is_favorite(order):
            lines.append("· 这条已收藏，删掉后仍会留在「⭐ 收藏」里。")
            lines.append("  想彻底清掉，请先去收藏页取消收藏再删。")
        lines.append("· 删掉后不会再被蹲单重新导入。")
        lines.append("· 此操作不能撤销。")
        if not messagebox.askyesno(
            "删除单子确认", "\n".join(lines), icon="warning", default="no"
        ):
            return
        key = make_dedup_key(order)
        self.store.remove_matched_key(key)
        self.matched_orders.pop(iid, None)
        self.matched_notes.pop(iid, None)
        if self.tree.exists(iid):
            self.tree.delete(iid)
        self._apply_current_sort()
        self._append_log(f"已删除单子「{self._resolve_order_id(order)}」。")

    def _count_orders_older_than(self, days: int) -> List[str]:
        """返回普通列表中超过 days 天且未收藏的单子去重键列表。"""
        now_date = datetime.now().date()
        fav_keys = set(self.store.favorites.keys())
        old_keys: List[str] = []
        for k, (order, _) in self.store.matched.items():
            if k in fav_keys:
                continue
            t = self._time_sort_key(order.captured_at)
            if t[0] <= 0:
                continue
            try:
                od = datetime(t[0], t[1], t[2]).date()
                if (now_date - od).days >= days:
                    old_keys.append(k)
            except Exception:
                continue
        return old_keys

    def _prune_old_orders_by_days(self, days: int) -> int:
        old_keys = set(self._count_orders_older_than(days))
        if not old_keys:
            return 0
        removed = self.store.remove_matched_keys(old_keys)
        if removed > 0:
            for iid, order in list(self.matched_orders.items()):
                if make_dedup_key(order) in old_keys:
                    self.matched_orders.pop(iid, None)
                    self.matched_notes.pop(iid, None)
                    if self.tree.exists(iid):
                        self.tree.delete(iid)
            self._refresh_view_filter_options()
            self._apply_current_sort()
            self._append_log(f"已清理 {removed} 条超过 {days} 天的旧单（收藏夹单子已自动保留）。")
        return removed

    def _open_prune_old_dialog(self) -> None:
        """弹窗让用户一键清理 7天/15天/30天或自定义天数前的过期旧单（自动保留收藏夹）。"""
        p = self._get_palette(self.config.theme_mode)
        dlg = tk.Toplevel(self.root)
        dlg.title("🧹 清理过期旧单")
        dlg.configure(bg=p["card_bg"])
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        body = tk.Frame(dlg, bg=p["card_bg"], padx=18, pady=16)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            body,
            text="选择要清理多少天之前的旧单？（收藏夹单子会自动保留）",
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X, pady=(0, 10))

        def _do_prune(d_val: int) -> None:
            cnt = len(self._count_orders_older_than(d_val))
            if cnt == 0:
                messagebox.showinfo("无需清理", f"当前列表中没有超过 {d_val} 天的可清理旧单。", parent=dlg)
                return
            if not messagebox.askyesno(
                "确认清理",
                f"将从列表中清理 {cnt} 条超过 {d_val} 天的旧单（⭐ 收藏夹单子不受影响）。\n确定继续吗？",
                parent=dlg,
            ):
                return
            removed = self._prune_old_orders_by_days(d_val)
            dlg.destroy()
            messagebox.showinfo("清理完成", f"已成功清理 {removed} 条过期旧单，列表与启动速度已优化！", parent=self.root)

        preset_row = tk.Frame(body, bg=p["card_bg"])
        preset_row.pack(fill=tk.X, pady=(0, 12))
        for d_opt in (7, 15, 30):
            c_n = len(self._count_orders_older_than(d_opt))
            ttk.Button(
                preset_row,
                text=f"清理 {d_opt} 天前（{c_n} 条）",
                command=lambda v=d_opt: _do_prune(v),
            ).pack(side=tk.LEFT, padx=(0, 8))

        custom_row = tk.Frame(body, bg=p["card_bg"])
        custom_row.pack(fill=tk.X, pady=(0, 6))
        tk.Label(custom_row, text="自定义：清理", bg=p["card_bg"], fg=p["text"], font=("Microsoft YaHei UI", 9)).pack(side=tk.LEFT)
        c_var = tk.StringVar(value="15")
        ttk.Entry(custom_row, textvariable=c_var, width=6, justify="center").pack(side=tk.LEFT, padx=6)
        tk.Label(custom_row, text="天前的旧单", bg=p["card_bg"], fg=p["text"], font=("Microsoft YaHei UI", 9)).pack(side=tk.LEFT, padx=(0, 8))

        def _do_custom() -> None:
            raw = c_var.get().strip()
            if not raw.isdigit() or int(raw) <= 0:
                messagebox.showwarning("格式错误", "请输入大于 0 的整数天数。", parent=dlg)
                return
            _do_prune(int(raw))

        ttk.Button(custom_row, text="立即清理", style="Danger.TButton", command=_do_custom).pack(side=tk.LEFT)
        ttk.Button(custom_row, text="取消", command=dlg.destroy).pack(side=tk.RIGHT)

        dlg.update_idletasks()
        px = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_reqwidth()) // 2
        py = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_reqheight()) // 2
        dlg.geometry(f"+{max(40, px)}+{max(40, py)}")

    def _matches_view_filters(self, order: TutorOrder) -> bool:
        # 隐藏已投递过滤
        if self.hide_applied_var.get() and self.store.is_applied(order):
            return False

        # 快捷搜单过滤（支持空格分隔多关键词 AND 搜索：搜单号/来源群/地址/科目/原文）
        q_raw = (self.quick_search_var.get() or "").strip()
        if q_raw:
            hay = f"{order.order_id} {order.source_group} {order.address_raw} {order.subject_raw} {order.raw_text}".lower()
            for tok in q_raw.lower().split():
                if tok not in hay:
                    return False

        # 注意：屏蔽词 / 性别 / 年级 / 时薪这些「规则」不在这里判。
        # 规则由 _rule_ok_map() 单独把关（在 _apply_current_sort 里先执行），
        # 这样即使筛选栏一个条件都没选，屏蔽词和性别也照样生效。
        g_sel = self.view_group_ms.get_selected()
        if g_sel and self._clean_source_group(order.source_group) not in g_sel:
            return False

        d_sel = self.view_district_ms.get_selected()
        if d_sel:
            city = self.config.selected_city or "广州"
            _, dist_label, _, _ = detect_district_and_area(order.address_raw, order.raw_text, city=city)
            if dist_label not in d_sel:
                return False

        s_sel = self.view_subject_ms.get_selected()
        if s_sel:
            if not (set(self._extract_subject_tags(order)) & s_sel):
                return False

        gr_sel = self.view_grade_ms.get_selected()
        if gr_sel:
            actual_grades = set(self._extract_grade_labels(order))
            allowed: set[str] = set()
            for item in gr_sel:
                members = GRADE_AGGREGATE_MAP.get(item)
                if members is not None:
                    allowed |= members
                else:
                    allowed.add(item)
            if not (actual_grades & allowed):
                return False

        r_sel = self.view_rate_ms.get_selected()
        if r_sel and self._extract_rate_bucket(order) not in r_sel:
            return False

        # 时间天数筛选（当天=1，近3天=3，近一周=7，或自定义任意正整数 N）
        days_raw = (self.view_days_var.get() or "").strip()
        if days_raw.isdigit():
            days_n = int(days_raw)
            if days_n > 0:
                t_tuple = self._time_sort_key(order.captured_at)
                if t_tuple[0] <= 0:
                    return False
                try:
                    order_date = datetime(t_tuple[0], t_tuple[1], t_tuple[2]).date()
                    diff_days = (datetime.now().date() - order_date).days
                    if diff_days < 0 or diff_days >= days_n:
                        return False
                except Exception:
                    return False

        return True

    def _explain_view_filter_miss(self, order: TutorOrder) -> List[str]:
        """逐条列出这条单子「不符合当前筛选」的具体原因，给灰色行的诊断用。"""
        reasons: List[str] = []
        try:
            if self.hide_applied_var.get() and self.store.is_applied(order):
                reasons.append("已标记「已投递」，而你勾了「隐藏已投递」")

            q = (self.quick_search_var.get() or "").strip()
            if q:
                hay = f"{order.order_id} {order.source_group} {order.address_raw} {order.subject_raw} {order.raw_text}".lower()
                miss = [t for t in q.lower().split() if t not in hay]
                if miss:
                    reasons.append(f"搜单关键词没匹配上：{'、'.join(miss)}")

            g_sel = self.view_group_ms.get_selected()
            if g_sel:
                g = self._clean_source_group(order.source_group)
                if g not in g_sel:
                    reasons.append(f"来源群是「{g}」，不在勾选的群里")

            d_sel = self.view_district_ms.get_selected()
            if d_sel:
                city = self.config.selected_city or "广州"
                _, dist_label, _, _ = detect_district_and_area(order.address_raw, order.raw_text, city=city)
                if dist_label not in d_sel:
                    reasons.append(f"行政区是「{dist_label}」，不在勾选的区里")

            s_sel = self.view_subject_ms.get_selected()
            if s_sel:
                tags = set(self._extract_subject_tags(order))
                if not (tags & s_sel):
                    reasons.append(f"科目是「{'、'.join(sorted(tags)) or '未标明'}」，不在勾选的科目里")

            gr_sel = self.view_grade_ms.get_selected()
            if gr_sel:
                labels = set(self._extract_grade_labels(order))
                allowed: set[str] = set()
                for item in gr_sel:
                    members = GRADE_AGGREGATE_MAP.get(item)
                    allowed |= members if members is not None else {item}
                if not (labels & allowed):
                    reasons.append(f"年级是「{'、'.join(sorted(labels))}」，不在勾选的年级里")

            r_sel = self.view_rate_ms.get_selected()
            if r_sel:
                rb = self._extract_rate_bucket(order)
                if rb not in r_sel:
                    reasons.append(f"时薪档是「{rb}」，不在勾选的时薪里")

            days_raw = (self.view_days_var.get() or "").strip()
            if days_raw.isdigit() and int(days_raw) > 0:
                n = int(days_raw)
                t = self._time_sort_key(order.captured_at)
                if t[0] <= 0:
                    reasons.append("没有可用的发布时间，被时间筛选排除")
                else:
                    od = datetime(t[0], t[1], t[2]).date()
                    diff = (datetime.now().date() - od).days
                    if diff < 0 or diff >= n:
                        reasons.append(f"发布时间是 {od}，超出「近 {n} 天」范围")
        except Exception as exc:  # noqa: BLE001
            reasons.append(f"诊断过程出错：{exc}")
        return reasons

    def _show_gray_reason(self, iid: str) -> None:
        """右键灰色行 → 弹出具体是哪一条筛选条件把它挡在垫底段。"""
        order = self.matched_orders.get(iid)
        if order is None:
            return
        reasons = self._explain_view_filter_miss(order)
        if not reasons:
            body = (
                "没查出具体的筛选条件不符。\n\n"
                "可能是这条单刚被蹲单抓到时的旧状态，重新勾一下筛选就会恢复。"
            )
        else:
            body = "这条单不符合下面这些条件，所以被灰色垫底：\n\n" + "\n".join(
                f"  {i}. {r}" for i, r in enumerate(reasons, 1)
            )
        messagebox.showinfo(
            "❓ 为什么是灰色",
            f"单号：{order.order_id or '(无)'}\n来源群：{self._clean_source_group(order.source_group)}\n\n{body}",
            parent=self.root,
        )

    def _apply_current_sort(self) -> None:
        """按多因子组合排序 + 动态下拉筛选（无损隐藏不匹配行），并自动刷新序号 1, 2, 3..."""
        self._refresh_filters_active()
        items = list(self.matched_orders.items())

        # 默认排序：一个排序按钮都没点时，按「时间倒序」——最新发的排最上面。
        # 蹲到的新单本来就该出现在第一屏，不用翻到几百行下面去找。
        total_factors = len(self.sort_factors)
        if not total_factors:
            items.sort(
                key=lambda kv: self._time_sort_key(kv[1].captured_at), reverse=True
            )

        # 从最后一个次要因子倒序依次稳定排序到第一主要因子
        for f_idx in range(total_factors - 1, -1, -1):
            mode, rev = self.sort_factors[f_idx]
            has_next_factor = f_idx < total_factors - 1

            if mode == "smart":
                if has_next_factor:
                    # 后面还有别的排序因子时，用「颜色深浅档位」当第一层，
                    # 保证深色永远压在浅色上面，次要因子只在同档位内部决定先后。
                    items.sort(key=lambda kv: self._highlight_level(kv[1]), reverse=not rev)
                else:
                    items.sort(
                        key=lambda kv: (
                            self._highlight_level(kv[1]),
                            self._compute_highlight_weight_score(kv[1]),
                            round(self._compute_smart_score(kv[1]), 1),
                        ),
                        reverse=not rev,
                    )
            elif mode == "keyword":
                if not rev:
                    items.sort(
                        key=lambda kv: (
                            0 if self._find_highlight_hits(kv[1]) else 1,
                            -self._compute_highlight_weight_score(kv[1]),
                        )
                    )
                else:
                    items.sort(
                        key=lambda kv: (
                            1 if self._find_highlight_hits(kv[1]) else 0,
                            self._compute_highlight_weight_score(kv[1]),
                        )
                    )
            elif mode == "source_group":
                items.sort(key=lambda kv: self._clean_source_group(kv[1].source_group), reverse=rev)
            elif mode == "address":
                city = self.config.selected_city or "广州"
                if has_next_factor:
                    items.sort(
                        key=lambda kv: detect_district_and_area(kv[1].address_raw, kv[1].raw_text, city=city)[:2],
                        reverse=rev,
                    )
                else:
                    items.sort(key=lambda kv: get_order_address_sort_key(kv[1], city=city), reverse=rev)
            elif mode == "rate":
                def _rate_key(kv, _rev=rev):
                    o = kv[1]
                    if o.max_hourly_rate is None:
                        return (1, 0.0)
                    val = float(o.max_hourly_rate)
                    return (0, val if _rev else -val)

                items.sort(key=_rate_key)
            elif mode == "subject":
                if has_next_factor:
                    items.sort(key=lambda kv: get_order_subject_sort_key(kv[1])[0], reverse=rev)
                else:
                    items.sort(key=lambda kv: get_order_subject_sort_key(kv[1]), reverse=rev)
            elif mode == "grade":
                if has_next_factor:
                    items.sort(key=lambda kv: get_order_grade_sort_key(kv[1])[0], reverse=rev)
                else:
                    items.sort(key=lambda kv: get_order_grade_sort_key(kv[1]), reverse=rev)
            elif mode == "time":
                # 正序(desc=False)=旧→新，倒序(desc=True)=新→旧，跟其他按钮的箭头含义一致
                items.sort(key=lambda kv: self._time_sort_key(kv[1].captured_at), reverse=rev)

        visible_idx = 0
        # 蹲单新到、但不符合当前筛选条件的单子：不隐藏，普通色垫底。
        # 它们和命中单一样是「正经单子」，能收藏/复制/右键/导出。
        #
        # 关键：只有「筛选栏真的选了东西」时才垫底 / 隐藏。
        # 排序因子（智能 / 关键词 / 时薪…）不算筛选——否则一开智能排序，
        # 屏蔽词、性别不通过的单子就被整体塞到垫底段，看起来像「按批次分组」。
        filters_on = self._any_view_filter_on()
        # 规则（屏蔽词 / 性别 / 年级 / 时薪）实时生效：不符的单子直接藏起来，但**不删除**。
        # 这样「开了屏蔽词立刻看不到、关掉又回来」，单子一条都不会丢。
        rule_map = self._rule_ok_map()
        hidden_by_rule = 0
        tail_rows: List[Tuple[str, TutorOrder]] = []
        for iid, order in items:
            try:
                if not rule_map.get(iid, True):
                    self.tree.detach(iid)
                    hidden_by_rule += 1
                    continue
                if filters_on and not self._matches_view_filters(order):
                    if self._is_watch_arrived(order):
                        tail_rows.append((iid, order))
                    else:
                        self.tree.detach(iid)
                    continue
                self.tree.move(iid, "", visible_idx)
                vals = list(self.tree.item(iid, "values"))
                if vals:
                    vals[0] = str(visible_idx + 1)
                    self.tree.item(iid, values=vals)
                if self.store.is_applied(order):
                    self.tree.item(iid, tags=("applied",))
                elif self.store.is_favorite(order):
                    # 收藏优先显示紫色：收藏是我主动做的标记，比「新到」更该一眼看到
                    self.tree.item(iid, tags=("fav",))
                else:
                    hl_tag = self._row_tag_for(order)
                    if hl_tag:
                        self.tree.item(iid, tags=(hl_tag,))
                    else:
                        self.tree.item(iid, tags=("odd",) if visible_idx % 2 == 1 else ("even",))
                visible_idx += 1
            except Exception:
                pass
        # 垫底段：序号接着往下排（不再显示「—」），保证「导进来几条就有几个编号」。
        # 顺序直接沿用上面那轮排序的结果——tail_rows 是按 items 的顺序收集的，
        # 这里绝不能再用时间重排一次，否则垫底段会变成「一批一批」的样子，
        # 看起来就像智能排序只排了每批内部、批次之间又拼起来。
        for iid, order in tail_rows:
            try:
                self.tree.move(iid, "", visible_idx)
                vals = list(self.tree.item(iid, "values"))
                if vals:
                    vals[0] = str(visible_idx + 1)
                    self.tree.item(iid, values=vals)
                if self.store.is_applied(order):
                    tags: Tuple[str, ...] = ("applied",)
                elif self.store.is_favorite(order):
                    tags = ("fav",)
                else:
                    # 垫底段统一灰色：它们是不符合筛选/被规则挡下的单子，
                    # 不再按重点词染色，避免"最深的颜色跑到列表最下面"。
                    tags = ("tail",)
                self.tree.item(iid, tags=tags)
                visible_idx += 1
            except Exception:
                pass
        self._last_tail_count = len(tail_rows)
        self._last_rule_hidden = hidden_by_rule
        # 垫底段变化时把原因写进日志，方便事后查「为什么这条是灰色」
        if tail_rows:
            sig = tuple(sorted(i for i, _ in tail_rows))
            if getattr(self, "_tail_log_sig", None) != sig:
                self._tail_log_sig = sig
                try:
                    for _iid, _order in tail_rows[:5]:
                        _why = self._explain_view_filter_miss(_order)
                        self._append_log(
                            f"灰色垫底 {_order.order_id or '(无单号)'}："
                            + ("；".join(_why) if _why else "未发现不符的筛选条件")
                        )
                except Exception:  # noqa: BLE001
                    pass
        else:
            self._tail_log_sig = None
        self._update_match_count()

    def _update_match_count(self) -> None:
        total = len(self.matched_orders)
        visible = len(self.tree.get_children())
        tail_n = int(getattr(self, "_last_tail_count", 0) or 0)
        tail_hint = f"，其中 {tail_n} 条不符筛选（灰色垫底）" if tail_n > 0 else ""
        rule_n = int(getattr(self, "_last_rule_hidden", 0) or 0)
        rule_hint = f" · 🚫 {rule_n} 条被屏蔽词/性别等规则挡住" if rule_n > 0 else ""
        if visible < total:
            self.match_count_var.set(f"当前显示 {visible} / 共 {total} 条单子{tail_hint}{rule_hint}")
        else:
            self.match_count_var.set(f"当前命中 {total} 条单子{rule_hint}")
        self.notebook.tab(self.tab_matched_index, text=f"✅ 命中单子 ({visible})")

    def _bind_tree_hover(self, tree: ttk.Treeview) -> None:
        tree.bind("<Motion>", lambda e, t=tree: self._on_tree_hover_motion(e, t))
        tree.bind("<Leave>", self._close_cell_popup)
        tree.bind("<ButtonPress-1>", self._close_cell_popup)
        tree.bind("<MouseWheel>", self._close_cell_popup)

    def _close_cell_popup(self, _event=None) -> None:
        if self._hover_after_id is not None:
            try:
                self.root.after_cancel(self._hover_after_id)
            except Exception:
                pass
            self._hover_after_id = None
        self._hover_key = None
        if self._cell_popup is not None:
            try:
                self._cell_popup.destroy()
            except Exception:
                pass
            self._cell_popup = None

    def _on_tree_hover_motion(self, event: tk.Event, tree: ttk.Treeview) -> None:
        """鼠标悬停在任意单元格上自动显示完整内容，移开自动消失。"""
        region = tree.identify("region", event.x, event.y)
        if region != "cell":
            self._close_cell_popup()
            return
        row_iid = tree.identify_row(event.y)
        col_id = tree.identify_column(event.x)
        if not row_iid or not col_id:
            self._close_cell_popup()
            return

        key = (id(tree), row_iid, col_id)
        if key == self._hover_key:
            return

        self._close_cell_popup()
        self._hover_key = key
        rx, ry = event.x_root, event.y_root
        self._hover_after_id = self.root.after(
            180, lambda: self._show_hover_tooltip(tree, row_iid, col_id, rx, ry)
        )

    def _show_hover_tooltip(
        self, tree: ttk.Treeview, row_iid: str, col_id: str, x_root: int, y_root: int
    ) -> None:
        self._hover_after_id = None
        if not tree.exists(row_iid):
            return
        try:
            col_idx = int(col_id.lstrip("#")) - 1
        except ValueError:
            return
        cols = tree["columns"]
        if col_idx < 0 or col_idx >= len(cols):
            return

        vals = tree.item(row_iid, "values")
        if col_idx >= len(vals):
            return
        col_key = cols[col_idx]
        # 优先从原始 TutorOrder 对象读取未截断的完整内容，确保悬停永远看全
        order_obj = None
        if tree is self.tree:
            order_obj = self.matched_orders.get(row_iid)
        elif tree is self.fav_tree:
            fav_entry = self.fav_orders.get(row_iid)
            order_obj = fav_entry[1] if fav_entry else None
        elif tree is self.archive_order_tree:
            arc_entry = self._archive_orders_map.get(row_iid)
            order_obj = arc_entry[0] if arc_entry else None

        if order_obj is not None:
            field_lookup = {
                "source_group": self._clean_source_group(order_obj.source_group),
                "order_id": self._resolve_order_id(order_obj),
                "address": order_obj.address_raw or "(见原文)",
                "subject": order_obj.subject_raw or "(见原文)",
                "rate": order_obj.rate_display,
                "req": order_obj.requirement_raw or "-",
                "time": order_obj.captured_at,
            }
            full_val = str(field_lookup.get(col_key, vals[col_idx])).strip()
        else:
            full_val = str(vals[col_idx]).strip()
        if not full_val or full_val == "-":
            return

        col_title = tree.heading(col_key, "text") or col_key
        p = self._get_palette(self.config.theme_mode)

        popup = tk.Toplevel(self.root)
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        self._cell_popup = popup

        outer = tk.Frame(popup, bg=p["card_bg"], highlightbackground=p["accent"], highlightthickness=1.5)
        outer.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            outer,
            text=f"【{col_title}】",
            bg=p["heading_bg"],
            fg=p["tab_sel_fg"],
            font=("Microsoft YaHei UI", 9, "bold"),
            anchor="w",
            padx=10,
            pady=4,
        ).pack(fill=tk.X)

        tk.Label(
            outer,
            text=full_val,
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 11),
            justify=tk.LEFT,
            anchor="w",
            wraplength=440,
            padx=12,
            pady=8,
        ).pack(fill=tk.BOTH, expand=True)

        popup.update_idletasks()
        pw, ph = popup.winfo_reqwidth(), popup.winfo_reqheight()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        px = min(x_root + 16, sw - pw - 16)
        py = min(y_root + 20, sh - ph - 48)
        popup.geometry(f"+{max(8, px)}+{max(8, py)}")

    def _on_tree_click(self, event: tk.Event) -> str | None:
        """单击选中，再单击同一条 → 取消选中。

        Tk 默认是「点已选中的行仍然保持选中」，蓝底会一直盖在行的颜色上，
        看关键词深浅的时候很碍事。而且它内部对「取消选中之后再点回来」处理有问题
        （selection_remove 后默认点击不再选中），所以两个方向都自己接管，
        整行点击一律 return "break"，不依赖默认行为。
        """
        try:
            iid = self.tree.identify_row(event.y)
            if not iid:
                return None  # 表头 / 分隔线 / 空白区：交回默认（还能拖列宽）
            if iid in self.tree.selection():
                self.tree.selection_remove(iid)
                self.tree.focus("")
            else:
                self.tree.selection_set(iid)
                self.tree.focus(iid)
            self._tree_anchor = iid  # 记住位置：取消选中后按方向键仍从这一条继续
            self.tree.focus_set()  # 键盘焦点留在表格上，方向键照样能用
            return "break"
        except tk.TclError:
            return None

    def _move_tree_selection(self, step: int) -> str:
        """↑ / ↓ 选中上一条、下一条（键盘浏览，不用鼠标点）。

        step = -1 上一条，+1 下一条。到顶/到底就停住不循环。
        选中后自动滚动到可见区域，右侧原文跟着换。
        """
        try:
            rows = list(self.tree.get_children(""))
        except tk.TclError:
            return "break"
        if not rows:
            return "break"

        anchor = self.tree.focus()
        if anchor not in rows:
            sel = self.tree.selection()
            anchor = sel[0] if sel and sel[0] in rows else getattr(self, "_tree_anchor", None)
        if anchor in rows:
            idx = rows.index(anchor) + step
        else:
            idx = 0 if step > 0 else len(rows) - 1
        idx = max(0, min(len(rows) - 1, idx))

        iid = rows[idx]
        self._tree_anchor = iid
        self.tree.selection_set(iid)
        self.tree.focus(iid)
        self.tree.see(iid)
        self._on_tree_select()  # 选中项没变时不会触发 <<TreeviewSelect>>，这里兜底刷新原文
        return "break"

    def _on_arrow_key(self, event: tk.Event) -> str | None:
        """方向键全局兜底：焦点不在输入框里时，↑/↓ 也能切换单子。"""
        w = self.root.focus_get()
        if w is None:
            pass
        elif w is self.tree:
            return None  # 表格自己绑过，已经处理
        elif isinstance(
            w,
            (
                tk.Entry, tk.Text, tk.Listbox, tk.Spinbox, tk.Scale,
                ttk.Entry, ttk.Combobox, ttk.Spinbox, ttk.Scale, ttk.Treeview,
            ),
        ):
            return None  # 输入框 / 原文区 / 下拉框 / 其他列表：方向键留给它们
        step = -1 if str(event.keysym).lower() == "up" else 1
        return self._move_tree_selection(step)

    def _on_tree_select(self, _event=None) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        order = self.matched_orders.get(sel[0])
        if not order:
            return
        self._tree_anchor = sel[0]  # 方向键的起点
        self.detail_text.configure(state=tk.NORMAL)
        self.detail_text.delete("1.0", tk.END)
        header = f"【来源：{order.source_group or '手动/监听'} | 捕获时间：{order.captured_at} | 估算时薪：{order.rate_display}】\n\n"
        self.detail_text.insert(tk.END, header + order.raw_text)
        self._apply_text_highlights(self.detail_text)
        self.detail_text.configure(state=tk.DISABLED)

    def _export_current_view(self) -> None:
        """把表格里当前显示的单子导出为排版美观的 Excel (.xlsx) 或 CSV 文件。

        默认导出 .xlsx：自动设置每列舒适宽度、合理行高、深色表头、斑马纹、冻结首行与筛选箭头，
        时间与编号以文本写入（绝不再出现 ###### 或原文把行撑成半屏高）。
        """
        iids = self.tree.get_children()
        if not iids:
            messagebox.showinfo("没有可导出的单子", "当前列表是空的，先导入一些单子再导出。", parent=self.root)
            return

        default_name = f"家教单_{datetime.now():%Y%m%d_%H%M}.xlsx"
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title=f"导出当前 {len(iids)} 条单子",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[
                ("Excel 表格（推荐，排版美观）", "*.xlsx"),
                ("CSV 文件（纯文本）", "*.csv"),
                ("所有文件", "*.*"),
            ],
        )
        if not path:
            return

        headers = ["序号", "来源群", "编号", "行政区", "详细地址", "科目/年级", "估算时薪", "要求", "时间", "原文"]
        col_widths = [7, 18, 16, 12, 28, 24, 15, 26, 16, 56]
        center_cols = (0, 1, 2, 3, 6, 8)
        rows: List[List[str]] = []
        is_csv = str(path).lower().endswith(".csv")

        for iid in iids:
            vals = list(self.tree.item(iid, "values"))
            vals = (vals + [""] * 9)[:9]
            order = self.matched_orders.get(iid)
            raw = (order.raw_text if order is not None else "").replace("\r\n", "\n").strip()
            if is_csv:
                # CSV 无法存列宽与行高，把多行原文压成单行避免 Excel 打开被撑成半屏高
                raw = " | ".join(ln.strip() for ln in raw.splitlines() if ln.strip())
            rows.append([str(v) for v in vals] + [raw])

        try:
            if is_csv:
                with open(path, "w", encoding="utf-8-sig", newline="") as f:
                    writer = csv.writer(f)
                    writer.writerow(headers)
                    writer.writerows(rows)
            else:
                write_styled_xlsx(
                    path=path,
                    headers=headers,
                    rows=rows,
                    col_widths=col_widths,
                    center_cols=center_cols,
                    sheet_name="家教单",
                )
        except Exception as exc:  # noqa: BLE001
            self._append_log(f"❌ 导出失败：{exc}")
            messagebox.showerror("导出失败", f"写文件时出错：\n{exc}", parent=self.root)
            return

        self._append_log(f"📤 已导出 {len(iids)} 条单子到：{path}")
        messagebox.showinfo(
            "导出完成",
            f"已导出 {len(iids)} 条单子到：\n{path}\n\n用 Excel 或 WPS 双击打开即可（已自动调好列宽与行高）。",
            parent=self.root,
        )

    def _copy_selected_order(self) -> None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在列表中点击选中一条单子。")
            return
        order = self.matched_orders.get(sel[0])
        if not order:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(order.raw_text)
        self._last_clipboard = order.raw_text
        self._append_log(f"已复制 {order.order_id} 原文到剪贴板。")

    def _dedup_matched_orders(self) -> None:
        """
        对看板上所有单子执行跨群一键去重（保留最新发布的那一条，删掉旧重复单，不影响收藏与存档）：
        1. 同真实单号去重（如不同群发的同一个 YS9125 / GZ4580 / 260786）；
        2. 同地址+科目+时薪/要求的内容相似度去重（即使换了单号也能识别）。
        """
        if not self.matched_orders:
            messagebox.showinfo("提示", "当前「✅ 命中单子」列表里还没有单子。")
            return

        import re as _re

        total_before = len(self.matched_orders)
        # 按发布时间从新到旧排序，确保优先保留最新的一条
        ordered_items = sorted(
            list(self.matched_orders.items()),
            key=lambda kv: self._time_sort_key(kv[1].captured_at),
            reverse=True,
        )

        def _addr_bucket(o: TutorOrder) -> str:
            base = _re.sub(r"[\s,，。、；;：:！？!?\-—~～（）()「」【】\[\]·]+", "", (o.address_raw or o.raw_text or "")).lower()
            return base[:4]

        seen_keys: set[str] = set()
        kept_buckets: Dict[str, List[TutorOrder]] = {}
        new_store_matched: Dict[str, Tuple[TutorOrder, List[str]]] = {}
        to_remove: List[str] = []

        for iid, order in ordered_items:
            self._resolve_order_id(order)
            dk = make_dedup_key(order)
            if dk in seen_keys:
                to_remove.append(iid)
                continue
            b = _addr_bucket(order)
            near = kept_buckets.get(b)
            if near and any(is_similar_order(order, ex) for ex in near):
                to_remove.append(iid)
                continue

            seen_keys.add(dk)
            kept_buckets.setdefault(b, []).append(order)
            notes = list(self.matched_notes.get(iid, []))
            new_store_matched[dk] = (order, notes)

        for iid in to_remove:
            try:
                self.tree.delete(iid)
            except Exception:
                pass
            self.matched_orders.pop(iid, None)
            self.matched_notes.pop(iid, None)

        self.store.replace_matched(new_store_matched)
        self._refresh_view_filter_options()
        self._apply_current_sort()
        self._update_match_count()

        removed = len(to_remove)
        kept = len(self.matched_orders)
        msg = (
            f"一键去重完成！共检查 {total_before} 条单子：\n"
            f"✅ 保留 {kept} 条独立单子\n"
            f"🧹 已清理 {removed} 条跨群/重发重复单（已优先保留最新发布的一条）"
        )
        self._append_log(f"一键去重：检查 {total_before} 条 → 保留 {kept} 条，清理重复 {removed} 条。")
        messagebox.showinfo("一键去重完成", msg)

    def _refilter_matched_orders(self, switch_tab: bool = False) -> None:
        """用当前左侧表单里填写的所有条件，对看板上已有的全部单子（含本地导入）重新筛选一遍。"""
        if not self._save_form_to_config(silent=True):
            return
        if not self.matched_orders:
            messagebox.showinfo("提示", "当前「✅ 命中单子」列表里还没有单子可筛选。")
            return

        total_before = len(self.matched_orders)
        kept = 0
        removed = 0
        to_remove: List[Tuple[str, TutorOrder]] = []

        for iid, order in list(self.matched_orders.items()):
            ok, notes = evaluate_order(order, self.config)
            if ok:
                kept += 1
                self.matched_notes[iid] = list(notes)
                k = make_dedup_key(order)
                self.store.matched[k] = (order, list(notes))
            else:
                removed += 1
                to_remove.append((iid, order))

        for iid, order in to_remove:
            try:
                self.tree.delete(iid)
            except Exception:
                pass
            self.matched_orders.pop(iid, None)
            self.matched_notes.pop(iid, None)
            # 走 store 的删除接口：导入记录还引用着的单子会先转存一份，记录不会变空
            self.store.remove_matched_key(make_dedup_key(order))

        self.store.save()
        self._refresh_view_filter_options()
        self._apply_current_sort()
        self._update_match_count()
        if switch_tab:
            self.notebook.select(self.tab_matched_index)

        msg = f"规则筛选完成！共检查 {total_before} 条单子：✅ 保留 {kept} 条符合条件，❌ 筛除 {removed} 条不符合条件。"
        self._append_log(msg)
        messagebox.showinfo("按规则筛选完成", msg)

    def _clear_matched_list(self) -> None:
        if not self.matched_orders and not self.store.seen_keys:
            return
        ans = messagebox.askyesnocancel(
            "清空列表确认",
            "是否同时清空「去重记忆」？（不会影响「⭐ 我的收藏」）\n\n"
            "· 点【是】：清空列表 + 清空去重记忆（以后再点「导入微信本地消息」会重新识别历史单子）\n"
            "· 点【否】：仅清空当前列表（保留去重记忆，以后导入会跳过已扫过的单子）\n"
            "· 点【取消】：不清空\n\n"
            "不管选哪个，「蹲单」都只读这一刻之后的新消息，\n"
            "不会把刚清掉的单子再塞回来。",
        )
        if ans is None:
            return
        # 把「现在」记成历史分界线：蹲单的回看窗口不会越过它
        floor_ts = time.time()
        self._watch_floor_ts = floor_ts
        for iid in list(self.matched_orders.keys()):
            try:
                self.tree.delete(iid)
            except Exception:
                pass
        self.matched_orders.clear()
        self.matched_notes.clear()
        self._watch_arrived.clear()
        # 列表空了，蹲单计数也归零，免得显示「本次 12 条」但一条都看不到
        self._watch_round_new = 0
        self._watch_round_hit = 0
        self._watch_session_new = 0
        self._watch_session_hit = 0
        self.store.clear_matched(clear_seen_history=bool(ans), floor_ts=floor_ts)
        self._refresh_view_filter_options()
        self._update_watch_status()
        self.detail_text.configure(state=tk.NORMAL)
        self.detail_text.delete("1.0", tk.END)
        self.detail_text.configure(state=tk.DISABLED)
        self._update_match_count()
        self._append_log("已清空筛选列表（收藏夹已保留）。")

    # ==================== 手动粘贴筛选 / 规则测试 ====================

    # ==================== 微信本地消息导入（免屏幕读取） ====================

    def _local_msg_file(self) -> Path | None:
        for p in _snapshot_candidates():
            if p.exists():
                return p
        return None

    def _msg_days_config_days(self) -> int:
        """配置里保存的读取天数（异常值兜底 30）。"""
        try:
            days = int(getattr(self.config, "msg_days", 30))
        except (TypeError, ValueError):
            return 30
        if days in _MSG_DAYS_LABELS:
            return days
        # 曾经是预设、后来被移除的（如 90 天）→ 回到默认 30 天，不留成「自定义 90 天」
        try:
            saved_custom = {int(d) for d in getattr(self.config, "custom_msg_days", []) or []}
        except (TypeError, ValueError):
            saved_custom = set()
        return days if days in saved_custom else 30

    def _msg_days_label(self, days: int) -> str:
        """天数 → 下拉框显示文字；非预设值生成「自定义 N 天」并记住。"""
        label = _MSG_DAYS_LABELS.get(days)
        if label:
            return label
        return self._msg_days_custom.setdefault(days, f"自定义 {days} 天")

    def _msg_days_choices(self) -> list[str]:
        """下拉选项：预设 → 已用过的自定义 → 「自定义…」「管理自定义…」。"""
        extra = [self._msg_days_custom[d] for d in sorted(self._msg_days_custom)]
        return list(_MSG_DAYS_LABELS.values()) + extra + [_MSG_DAYS_CUSTOM, _MSG_DAYS_MANAGE]

    def _show_msg_days(self, days: int) -> None:
        """只更新下拉框显示（不写配置）。"""
        # 先登记标签，再生成选项，否则新自定义值不会出现在下拉列表里
        label = self._msg_days_label(days)
        self.msg_days_box.configure(values=self._msg_days_choices())
        self.msg_days_var.set(label)
        self._update_range_hint()

    def _pinned_groups(self) -> list[dict]:
        """手动选定的群（存在 wechat_paths.json 里，没选过就是空）。"""
        if _wechat_sync is None:
            return []
        try:
            return _wechat_sync.pinned_groups()
        except Exception:  # noqa: BLE001
            return []

    def _update_range_hint(self) -> None:
        """把当前范围换算成具体时间点显示出来，让「选了到底有没有生效」一眼可见。"""
        if not hasattr(self, "range_hint_var"):
            return
        try:
            ts = self._msg_cutoff_ts()
        except Exception:  # noqa: BLE001
            ts = 0
        pinned = self._pinned_groups()
        if pinned:
            when = (
                f"只读 {datetime.fromtimestamp(ts):%m-%d %H:%M} 之后"
                if ts else "全部历史"
            )
            self.range_hint_var.set(f"💡 {when} · 已选 {len(pinned)} 个群")
            return
        if ts:
            self.range_hint_var.set(
                f"💡 只读 {datetime.fromtimestamp(ts):%m-%d %H:%M} 之后的消息"
                "（天数越长单数越多、越慢，建议 ≤15 天）"
            )
        else:
            self.range_hint_var.set("💡 全部历史：单子最全，但最慢，建议只在补单时用")

    # ==================== 群管理 ====================

    def _open_group_manager(self) -> None:
        """列出本机微信所有群 + 最近消息时间，手动勾选要读的群。

        关键词匹配不上（群名不带「家教」）或匹配到的是老群时，靠这个入口纠正。
        """
        if _wechat_sync is None:
            messagebox.showerror("缺少同步模块", "未找到 wechat_sync.py，无法读取群列表。")
            return
        old = getattr(self, "_gm_win", None)
        try:
            if old is not None and old.winfo_exists():
                old.deiconify()
                old.lift()
                old.focus_force()
                return
        except tk.TclError:
            pass

        win = tk.Toplevel(self.root)
        self._gm_win = win
        self._gm_rows = {}
        win.title("群管理 · 选择要读取的群")
        win.transient(self.root)
        win.geometry("820x560")
        win.minsize(680, 420)

        ttk.Label(
            win,
            text="下面列出本机微信里的所有群，以及每个群最近一条消息的时间。\n"
                 "勾选你要读的群 →「只读选中的群」。之后刷新就只读这些群，不再看群名关键词。",
            justify=tk.LEFT,
            font=("Microsoft YaHei UI", 9),
            padding=(14, 12, 14, 4),
        ).pack(fill=tk.X)

        kw_bar = ttk.Frame(win, padding=(14, 6, 14, 4))
        kw_bar.pack(fill=tk.X)
        ttk.Label(kw_bar, text="群名关键词").pack(side=tk.LEFT)
        self._gm_kw_var = tk.StringVar(value="家教")
        kw_entry = ttk.Entry(kw_bar, textvariable=self._gm_kw_var, width=16)
        kw_entry.pack(side=tk.LEFT, padx=(6, 6))
        kw_entry.bind("<Return>", lambda _e: self._gm_select_by_keyword())
        ttk.Button(kw_bar, text="按关键词勾选", command=self._gm_select_by_keyword).pack(side=tk.LEFT)
        ttk.Button(kw_bar, text="全选", command=self._gm_select_all).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(kw_bar, text="全不选", command=self._gm_select_none).pack(side=tk.LEFT, padx=(6, 0))

        # 先 pack 底部（side=BOTTOM），再 pack 表格：否则表格 expand 会把按钮挤到窗口外
        self._gm_status_var = tk.StringVar(
            value="正在读取群列表…（首次要先解密微信数据库，可能要十几秒）"
        )
        ttk.Label(
            win, textvariable=self._gm_status_var, style="Muted.TLabel",
            wraplength=780, justify=tk.LEFT, padding=(14, 6, 14, 10),
        ).pack(side=tk.BOTTOM, fill=tk.X)

        btns = ttk.Frame(win, padding=(14, 6, 14, 0))
        btns.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(btns, text="✅ 只读选中的群", style="Accent.TButton",
                   command=self._gm_save).pack(side=tk.RIGHT)
        ttk.Button(btns, text="🔄 恢复自动匹配", command=self._gm_reset).pack(
            side=tk.RIGHT, padx=(0, 6))
        ttk.Button(btns, text="取消", command=self._gm_close).pack(side=tk.RIGHT, padx=(0, 6))

        body = ttk.Frame(win, padding=(14, 4, 14, 4))
        body.pack(fill=tk.BOTH, expand=True)
        tree = ttk.Treeview(
            body, columns=("pick", "name", "last", "count"),
            show="headings", selectmode="extended",
        )
        tree.heading("pick", text="")
        tree.heading("name", text="群名")
        tree.heading("last", text="最近一条消息")
        tree.heading("count", text="范围内条数")
        tree.column("pick", width=38, anchor=tk.CENTER, stretch=False)
        tree.column("name", width=400, anchor=tk.W)
        tree.column("last", width=140, anchor=tk.CENTER)
        tree.column("count", width=90, anchor=tk.E)
        vsb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        tree.tag_configure("dead", foreground="#94A3B8")
        # 默认的单击是「只保留这一行，其他全取消」，用来勾群会误清空。
        # 改成点一下只切换这一行，其他行的勾选不受影响。
        tree.bind("<Button-1>", self._gm_on_click)
        tree.bind("<<TreeviewSelect>>", lambda _e: self._gm_sync_marks())
        self._gm_tree = tree
        self._gm_stat_text = ""

        days = self._msg_days_value()
        cutoff = self._msg_cutoff_ts()

        def _work() -> None:
            try:
                ok, data = _wechat_sync.list_groups(
                    lambda _s: None, days=days, cutoff_ts=cutoff
                )
            except Exception as exc:  # noqa: BLE001
                ok, data = False, f"{type(exc).__name__}: {exc}"
            self.event_queue.put(("gm_loaded", (ok, data)))

        threading.Thread(target=_work, daemon=True).start()

    def _gm_close(self) -> None:
        win = getattr(self, "_gm_win", None)
        try:
            if win is not None and win.winfo_exists():
                win.destroy()
        except tk.TclError:
            pass
        self._gm_win = None

    def _gm_on_click(self, event) -> str | None:
        """单击 = 切换这一行的勾选，不影响其他行。

        返回 "break" 是为了拦掉 Tk 默认的「只保留这一行」行为；
        按住 Shift / Ctrl 时仍然交回默认，方便一次划一大片。
        """
        tree = getattr(self, "_gm_tree", None)
        if tree is None:
            return None
        if event.state & 0x0005:  # Shift(0x1) / Control(0x4)：保留原生的范围选择
            return None
        if tree.identify_region(event.x, event.y) not in ("tree", "cell"):
            return None
        iid = tree.identify_row(event.y)
        if not iid:
            return None
        if iid in tree.selection():
            tree.selection_remove(iid)
        else:
            tree.selection_add(iid)
        tree.focus(iid)
        return "break"

    def _gm_sync_marks(self) -> None:
        """把「☑/☐」跟当前选择同步：选择是唯一真相，勾选符号只是它的显示。"""
        tree = getattr(self, "_gm_tree", None)
        if tree is None:
            return
        try:
            sel = set(tree.selection())
            for iid in tree.get_children():
                tree.set(iid, "pick", "☑" if iid in sel else "☐")
            self._gm_status_var.set(
                f"已勾选 {len(sel)} 个群 · {getattr(self, '_gm_stat_text', '')}"
            )
        except tk.TclError:
            pass

    def _gm_render(self, ok: bool, data) -> None:
        """把后台读到的群列表填进表格（在主线程调用）。"""
        tree = getattr(self, "_gm_tree", None)
        win = getattr(self, "_gm_win", None)
        try:
            if tree is None or win is None or not win.winfo_exists():
                return
        except tk.TclError:
            return
        tree.delete(*tree.get_children())
        if not ok:
            self._gm_status_var.set(f"读取群列表失败：{data}")
            return
        groups = data if isinstance(data, list) else []
        pinned = {g["id"] for g in self._pinned_groups()}
        self._gm_rows = {g["id"]: g for g in groups}
        active = 0
        for g in groups:
            last = (
                datetime.fromtimestamp(g["last"]).strftime("%Y-%m-%d %H:%M")
                if g.get("last") else "—"
            )
            cnt = int(g.get("count") or 0)
            if cnt:
                active += 1
            tag = "" if cnt else "dead"
            tree.insert("", tk.END, iid=g["id"],
                        values=("☐", g.get("name") or g["id"], last, cnt),
                        tags=(tag,) if tag else ())
        # 先备好底稿文案：勾选数量由 _gm_sync_marks 拼在前面
        self._gm_stat_text = (
            f"共 {len(groups)} 个群，其中 {active} 个在所选范围内有消息"
            "（点一下群名即可勾选/取消，灰色=范围内没消息）"
        )
        if pinned:
            tree.selection_set([i for i in pinned if i in self._gm_rows])
        else:
            # 没手动选过：先把关键词命中的群勾上，方便确认匹配对不对
            kw = self._gm_kw_var.get().strip()
            if kw:
                tree.selection_set([
                    g["id"] for g in groups if kw in str(g.get("name") or "")
                ])
        self._gm_sync_marks()

    def _gm_select_by_keyword(self) -> None:
        tree = getattr(self, "_gm_tree", None)
        if tree is None:
            return
        kw = self._gm_kw_var.get().strip()
        if not kw:
            self._gm_status_var.set("先在左边填一个关键词，例如「家教」「兼职」。")
            return
        ids = [i for i in tree.get_children() if kw in str(tree.set(i, "name"))]
        tree.selection_set(ids)
        self._gm_sync_marks()

    def _gm_select_all(self) -> None:
        tree = getattr(self, "_gm_tree", None)
        if tree is not None:
            tree.selection_set(tree.get_children())
            self._gm_sync_marks()

    def _gm_select_none(self) -> None:
        tree = getattr(self, "_gm_tree", None)
        if tree is None:
            return
        sel = tree.selection()
        if sel:
            tree.selection_remove(*sel)
        self._gm_sync_marks()

    def _gm_save(self) -> None:
        tree = getattr(self, "_gm_tree", None)
        if tree is None:
            return
        ids = list(tree.selection())
        if not ids:
            if messagebox.askyesno(
                "一个群都没选",
                "当前没有勾选任何群。\n\n要改成「按群名关键词自动匹配」吗？",
            ):
                self._gm_reset()
            return
        rows = getattr(self, "_gm_rows", {})
        groups = [
            {"id": i, "name": (rows.get(i) or {}).get("name") or i} for i in ids
        ]
        try:
            where = _wechat_sync.save_pinned_groups(groups)
        except OSError as exc:
            messagebox.showerror("保存失败", f"写不进配置文件：{exc}")
            return
        self._update_range_hint()
        self._append_log(f"[配置] 已选定 {len(groups)} 个群，写入 {where}")
        messagebox.showinfo(
            "已保存",
            f"以后只读取这 {len(groups)} 个群。\n点「🔄 刷新快照」立即生效。",
        )
        self._gm_close()

    def _gm_reset(self) -> None:
        try:
            _wechat_sync.save_pinned_groups(None)
        except OSError as exc:
            messagebox.showerror("保存失败", f"写不进配置文件：{exc}")
            return
        self._update_range_hint()
        self._append_log("[配置] 已恢复按群名关键词自动匹配")
        self._gm_close()


    @staticmethod
    def _msg_days_phrase(days: int) -> str:
        """把天数说成人话，用于日志。"""
        if days == _MSG_DAYS_TODAY:
            return "今天（只读今天 0 点以后的消息）"
        return f"最近 {days} 天" if days > 0 else "全部历史"

    def _apply_msg_days(self, days: int) -> None:
        """应用新的读取天数：刷新下拉选项 + 显示 + 落盘。"""
        days = int(days)
        # 只有「自定义天数」需要夹到 1–3650；0（全部历史）和 -1（今天）要原样保留
        if days not in _MSG_DAYS_LABELS:
            days = max(1, min(3650, days))
        if days not in _MSG_DAYS_LABELS:
            saved = [d for d in getattr(self.config, "custom_msg_days", []) or [] if d != days]
            saved.append(days)
            self.config.custom_msg_days = sorted({int(d) for d in saved})
        self._show_msg_days(days)
        self.config.msg_days = days
        self.config.save(CONFIG_PATH)
        self._append_log(
            f"读取范围已设为{self._msg_days_phrase(days)}（下次刷新/导入生效，旧消息不再解析）"
        )

    def _delete_custom_msg_days(self, days: int) -> None:
        """删掉一个自定义天数（从下拉列表和配置里都去掉）。"""
        days = int(days)
        # 必须在移除之前判断：移除后配置值会归一化成 30，就分不清删的是不是当前值了
        was_current = self._msg_days_config_days() == days
        self._msg_days_custom.pop(days, None)
        self.config.custom_msg_days = [
            d for d in getattr(self.config, "custom_msg_days", []) or [] if int(d) != days
        ]
        if was_current:
            # 正在用的那个被删掉：回到默认 30 天，避免配置指向一个不存在的选项
            self.config.msg_days = 30
            self.config.save(CONFIG_PATH)
            self._show_msg_days(30)
            self._append_log(f"已删除「自定义 {days} 天」，读取范围回到最近 30 天")
        else:
            self.config.save(CONFIG_PATH)
            self._show_msg_days(self._msg_days_config_days())
            self._append_log(f"已删除「自定义 {days} 天」")

    def _msg_days_value(self) -> int:
        """当前「读取范围」对应的天数（0 = 全部历史）。"""
        label = self.msg_days_var.get()
        if label in (_MSG_DAYS_CUSTOM, _MSG_DAYS_MANAGE):
            return self._msg_days_config_days()
        if label in _MSG_DAYS_BY_LABEL:
            return _MSG_DAYS_BY_LABEL[label]
        for d, lab in self._msg_days_custom.items():
            if lab == label:
                return d
        return 30

    # ==================== 蹲单：定时轮询新消息 ====================

    # 轮询间隔（秒）：默认智能模式（高峰 10-12 / 14-17 点 15 秒，其余 30 秒），也可手动选固定秒数。
    _WATCH_INTERVAL = max(3.0, float(os.environ.get("WX_WATCH_INTERVAL", "15") or "15"))
    _WATCH_LOOKBACK = 600     # 每轮回看多少秒：兜住微信写库延迟与消息乱序
    _WATCH_MAX_FAILS = 3      # 连续失败几次后自动停止

    @staticmethod
    def _is_peak_watch_hour(now_dt: datetime | None = None) -> bool:
        """判断当前是否处于家教群发单高峰期：10:00–12:00 或 14:00–17:00。"""
        h = (now_dt or datetime.now()).hour
        return (10 <= h < 12) or (14 <= h < 17)

    def _get_effective_watch_interval(self, now_dt: datetime | None = None) -> float:
        """返回当前实际生效的蹲单间隔秒数（智能模式下随时间段自动在 15s / 30s 间切换）。"""
        setting = int(getattr(self, "_watch_interval_setting", 0) or 0)
        if setting == 0:
            sec = 15.0 if self._is_peak_watch_hour(now_dt) else 30.0
            self._WATCH_INTERVAL = sec
            return sec
        sec = float(max(3, setting))
        self._WATCH_INTERVAL = sec
        return sec

    def _format_watch_interval_label(self, sec: int) -> str:
        for lbl, v in self._watch_interval_presets:
            if v == sec:
                return lbl
        if sec % 60 == 0:
            return f"自定义 {sec // 60}分钟"
        return f"自定义 {sec}秒"

    def _refresh_watch_interval_dropdown(self) -> None:
        self.watch_interval_cb.update_state(
            self._watch_interval_presets,
            getattr(self.config, "custom_watch_intervals", []) or [],
            self._watch_interval_setting,
        )

    def _apply_watch_interval(self, sec: int) -> None:
        sec = 0 if int(sec) == 0 else max(3, min(3600, int(sec)))
        self._watch_interval_setting = sec
        eff = self._get_effective_watch_interval()
        self.config.watch_interval_sec = sec
        self.config.save(CONFIG_PATH)
        self._refresh_watch_interval_dropdown()
        if self._watch_running:
            self._watch_next_at = min(self._watch_next_at, time.time() + eff)
            self._update_watch_status()
        if sec == 0:
            stage = "高峰期 15 秒" if self._is_peak_watch_hour() else "常规时段 30 秒"
            self._append_log(f"蹲单间隔已设为「智能模式」（10-12点/14-17点 15秒，其余 30秒；当前：{stage}）。")
        else:
            self._append_log(f"蹲单轮询间隔已设为：每 {sec} 秒检查一次。")

    def _on_add_custom_watch_interval(self, sec: int) -> None:
        sec = max(3, min(3600, int(sec)))
        preset_vals = {v for _, v in self._watch_interval_presets}
        if sec not in preset_vals:
            cur_list = list(getattr(self.config, "custom_watch_intervals", []) or [])
            if sec not in cur_list:
                cur_list.append(sec)
                self.config.custom_watch_intervals = sorted(set(cur_list))
        self._apply_watch_interval(sec)

    def _on_delete_custom_watch_interval(self, sec: int) -> None:
        sec = int(sec)
        cur_list = [
            int(s)
            for s in (getattr(self.config, "custom_watch_intervals", []) or [])
            if int(s) != sec
        ]
        self.config.custom_watch_intervals = sorted(set(cur_list))
        was_active = self._watch_interval_setting == sec
        if was_active:
            self._watch_interval_setting = 0
            eff = self._get_effective_watch_interval()
            self.config.watch_interval_sec = 0
            if self._watch_running:
                self._watch_next_at = min(self._watch_next_at, time.time() + eff)
                self._update_watch_status()
        self.config.save(CONFIG_PATH)
        self._refresh_watch_interval_dropdown()
        if was_active:
            self._append_log(f"已删除自定义蹲单间隔 {sec}秒，已自动切回「智能(15/30秒)」。")
        else:
            self._append_log(f"已删除自定义蹲单间隔：{sec}秒。")

    def _show_watch_interval_tooltip(self, _event=None) -> None:
        """鼠标悬停在「间隔」下拉按钮上时，弹出说明高峰期 15 秒与其余时段 30 秒的悬浮提示。"""
        if getattr(self.watch_interval_cb, "_popup", None) is not None:
            return
        self._hide_watch_interval_tooltip()
        p = self._get_palette(self.config.theme_mode)
        tip = tk.Toplevel(self.root)
        tip.overrideredirect(True)
        tip.attributes("-topmost", True)
        self._watch_interval_tip = tip

        outer = tk.Frame(tip, bg=p["card_bg"], highlightbackground=p["accent"], highlightthickness=1.5, padx=10, pady=8)
        outer.pack(fill=tk.BOTH, expand=True)

        is_peak = self._is_peak_watch_hour()
        cur_stage = "当前正处于【高峰期 · 15秒/次】" if is_peak else "当前正处于【非高峰期 · 30秒/次】"
        msg = (
            "🧠 智能(15/30秒) 蹲单节奏说明：\n"
            "· 高峰期（15 秒/次）：10:00–12:00、14:00–17:00（中介集中派单）\n"
            "· 低峰/常规期（30 秒/次）：其余时段（如 00:00–10:00、12:00–14:00、17:00–24:00）\n"
            f"· {cur_stage}（跨时段自动切换，也可手动改选固定秒数）"
        )
        tk.Label(
            outer,
            text=msg,
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 9),
            justify=tk.LEFT,
            anchor="w",
        ).pack()

        tip.update_idletasks()
        self.watch_interval_cb.update_idletasks()
        bx = self.watch_interval_cb.winfo_rootx()
        by = self.watch_interval_cb.winfo_rooty() + self.watch_interval_cb.winfo_height() + 4
        pw, ph = tip.winfo_reqwidth(), tip.winfo_reqheight()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        tip.geometry(f"+{max(8, min(bx, sw - pw - 12))}+{max(8, min(by, sh - ph - 48))}")
        tip.lift()

    def _hide_watch_interval_tooltip(self, _event=None) -> None:
        tip = getattr(self, "_watch_interval_tip", None)
        if tip is not None:
            try:
                tip.destroy()
            except Exception:
                pass
            self._watch_interval_tip = None

    def _toggle_watch(self) -> None:
        if self._watch_running:
            self._stop_watch()
        else:
            self._start_watch()

    def _start_watch(self) -> None:
        if self._local_import_running or self._local_refresh_running:
            messagebox.showinfo("正在忙", "当前有导入或刷新任务在跑，等它完成后再开始蹲单。")
            return
        if not self._save_form_to_config(silent=True):
            return
        # 每次启动分配独立的 stop_evt，彻底杜绝快速“停止→再开始”时旧线程复活造成双线程并发
        if hasattr(self, "_watch_stop") and self._watch_stop is not None:
            self._watch_stop.set()
        stop_evt = threading.Event()
        self._watch_stop = stop_evt
        self._watch_round_done = threading.Event()
        self._watch_round_done.set()

        self._watch_running = True
        self._watch_import_pending = False
        self._watch_fail_streak = 0
        self._watch_session_new = 0
        self._watch_session_hit = 0
        self._watch_round_new = 0
        self._watch_round_hit = 0
        # 水位线从「现在」起算；每轮回看 10 分钟，不依赖消息里的最大时间
        eff = self._get_effective_watch_interval()
        self._watch_watermark = time.time()
        self._watch_started_at = time.time()
        self._watch_next_at = time.time() + eff
        try:
            self.watch_btn.configure(text="■ 停止蹲单", style="Danger.TButton")
        except Exception:
            pass
        if getattr(self, "_watch_interval_setting", 0) == 0:
            stage = "高峰15秒" if self._is_peak_watch_hour() else "常规30秒"
            self._append_log(
                f"已开始蹲单（智能节奏：当前{stage}，高峰 10-12/14-17 点自动切 15 秒，其余 30 秒），"
                "只读新增消息，已有的单子不受影响。"
            )
        else:
            self._append_log(
                f"已开始蹲单：每 {eff:g} 秒检查一次，只读新增消息，"
                "已有的单子不受影响。"
            )
        self._update_watch_status()
        self._watch_thread = threading.Thread(target=self._watch_loop, args=(stop_evt,), daemon=True)
        self._watch_thread.start()
        self.root.after(1000, self._watch_status_tick)

    def _stop_watch(self) -> None:
        was_running = self._watch_running
        self._watch_running = False
        if hasattr(self, "_watch_stop") and self._watch_stop is not None:
            self._watch_stop.set()
        if hasattr(self, "_watch_round_done") and self._watch_round_done is not None:
            self._watch_round_done.set()
        try:
            self.watch_btn.configure(text="▶ 开始蹲单", style="Accent.TButton")
        except Exception:
            pass
        if was_running:
            if self._refresh_filters_active():
                tail = f"，其中 {self._watch_session_hit} 条符合筛选条件"
            else:
                tail = "（未设筛选条件，全部计入新增）"
            self._append_log(
                f"已停止蹲单。本次共新增 {self._watch_session_new} 条单子{tail}。"
            )
            if self._watch_pending_save:
                self._append_log(
                    f"提示：还有 {len(self._watch_pending_save)} 条蹲到的单子没存成记录，"
                    "想要留档就点「💾 保存蹲单记录」。"
                )
        self._update_watch_status()

    def _save_watch_record(self) -> None:
        """把「蹲到、但还没存过」的新单写成一条「蹲单记录」。

        和「📂 导入记录」共用同一套存档结构（kind="watch"），所以点开这条记录
        一样能看到当时那批单子的原文、能收藏、能复制。
        存完就把待存清单清空，同一条单子不会被存进两条记录。
        """
        pending = list(self._watch_pending_save)
        if not pending:
            messagebox.showinfo(
                "没有可保存的单子",
                "本次蹲单还没有新读到的单子。\n\n"
                "等蹲到新单之后，再点「💾 保存蹲单记录」。\n"
                "（已经存过的单子不会重复保存）",
                parent=self.root,
            )
            return
        dur = max(0.0, time.time() - self._watch_started_at) if self._watch_started_at else 0.0
        try:
            session = self.store.add_scan_session(
                pages_scanned=len(pending),
                duration_str=self._format_duration(dur) if dur >= 1 else "-",
                matched_items=pending,
                kind="watch",
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("保存失败", f"写记录时出错：{exc}", parent=self.root)
            return
        self._watch_pending_save.clear()
        self._refresh_archive_tree()
        self._append_log(
            f"💾 已保存蹲单记录（第 {session['session_no']} 条，共 {len(pending)} 条单子）。"
            "在「📂 导入记录」里点开就能回看这批单子。"
        )
        messagebox.showinfo(
            "已保存蹲单记录",
            f"已把这次蹲到的 {len(pending)} 条单子存成一条记录。\n\n"
            "在右侧「📂 导入记录」里，标题为「蹲单」的那一条就是它，\n"
            "点开能看到全部单子和原文。",
            parent=self.root,
        )

    def _watch_loop(self, stop_evt: threading.Event) -> None:
        """后台线程：只负责「解压导出新增消息」，解析入库交回主线程，并等待主线程导入完成再进下一轮。"""
        while not stop_evt.is_set():
            if stop_evt.wait(self._get_effective_watch_interval()):
                break
            if stop_evt.is_set() or not self._watch_running:
                break
            # 等上一轮主线程导入彻底结束（最多等 60 秒），杜绝两轮同时读写快照文件撞车
            round_done = getattr(self, "_watch_round_done", None)
            if round_done is not None and not round_done.is_set():
                waited = 0.0
                while not round_done.is_set() and not stop_evt.is_set() and waited < 60.0:
                    time.sleep(0.25)
                    waited += 0.25
                if stop_evt.is_set() or not self._watch_running:
                    break
            try:
                self._watch_round(stop_evt)
            except Exception as exc:  # noqa: BLE001
                self._watch_fail_streak += 1
                self.event_queue.put(("watch_error", f"{exc}"[:160]))
                if self._watch_fail_streak >= self._WATCH_MAX_FAILS:
                    self.event_queue.put(
                        ("watch_fatal", f"连续 {self._WATCH_MAX_FAILS} 次失败，已自动停止")
                    )
                    break

    def _watch_round(self, stop_evt: threading.Event) -> None:
        # 回看 10 分钟兜住微信写库延迟；但绝不回看「清空列表」那一刻之前——
        # 否则刚清空的单子会在下一轮又长回来。
        cutoff = int(max(self._watch_watermark - self._WATCH_LOOKBACK, self._watch_floor_ts))
        ok, msg = _wechat_sync.refresh(
            lambda s: None,
            should_cancel=stop_evt.is_set,
            days=0,
            cutoff_ts=cutoff,
        )
        if stop_evt.is_set():
            return
        if not ok:
            fail = _wechat_sync.last_failure()
            kind = str(fail.get("kind") or "")
            if kind in ("empty_range", "clock_skew"):
                # 库里还没有比起点更新的消息：这不是故障，只是这一轮没新单。
                # 微信没开时本地库根本不更新，也会走到这里——所以绝不能算失败，
                # 更不能推进水位线，否则微信重新打开后那段消息会被永久跳过。
                self._watch_fail_streak = 0
                self.event_queue.put(("watch_idle", None))
                return
            raise RuntimeError(str(msg)[:120])
        self._watch_fail_streak = 0
        if hasattr(self, "_watch_round_done") and self._watch_round_done is not None:
            self._watch_round_done.clear()
        self.event_queue.put(("watch_ready", None))

    def _watch_status_tick(self) -> None:
        if not self._watch_running:
            return
        self._update_watch_status()
        self.root.after(1000, self._watch_status_tick)

    def _update_watch_status(self) -> None:
        var = getattr(self, "watch_status_var", None)
        if var is None:
            return
        if not self._watch_running:
            var.set("● 蹲单已停止")
            return
        nxt = max(0, int(self._watch_next_at - time.time()))
        active = self._refresh_filters_active()
        if active:
            detail = (
                f"本轮 +{self._watch_round_new} 命中 {self._watch_round_hit}"
                f" · 本次 {self._watch_session_new} / 命中 {self._watch_session_hit}"
            )
        else:
            # 没设筛选条件时不报「命中」：这时候条条都算命中，说了等于没说
            detail = f"本轮 +{self._watch_round_new} · 本次 {self._watch_session_new}（未设筛选条件）"
        var.set(f"● 蹲单中 · {detail} · 下次 {nxt} 秒后")

    def _msg_cutoff_ts(self) -> int:
        """按当前读取范围算出时间下界（秒级时间戳），0 表示不限制。"""
        if self._watch_import_pending:
            # 蹲单这一轮：固定回看 10 分钟（兜住写库延迟），不受「读取范围」下拉影响；
            # 但以「清空列表」时刻为硬下界——刚清掉的单子不该再被读回来。
            return int(max(self._watch_watermark - self._WATCH_LOOKBACK, self._watch_floor_ts))
        days = self._msg_days_value()
        if days == _MSG_DAYS_TODAY:
            # 「今天」= 本地时间今天 0 点，不是「最近 24 小时」
            return int(datetime.now().replace(hour=0, minute=0, second=0, microsecond=0).timestamp())
        return int(time.time()) - days * 86400 if days > 0 else 0

    def _ask_custom_days(self, cur: int) -> int | None:
        """弹窗输入自定义天数；返回天数，取消返回 None。"""
        p = self._get_palette(self.config.theme_mode)
        dlg = tk.Toplevel(self.root)
        dlg.withdraw()
        dlg.title("自定义读取范围")
        dlg.configure(bg=p["card_bg"])
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        body = tk.Frame(dlg, bg=p["card_bg"], padx=18, pady=16)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            body,
            text="只读取最近多少天的群消息？",
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            body,
            text="1–3650 天；读取天数越长单数越多、等待时间越久，\n建议只读取不超过 15 天的单子。",
            bg=p["card_bg"],
            fg=p["muted"],
            font=("Microsoft YaHei UI", 9),
            anchor="w",
            justify="left",
        ).pack(fill=tk.X, pady=(4, 10))

        val_var = tk.StringVar(value=str(cur if cur > 0 else 30))
        entry = ttk.Entry(body, textvariable=val_var, width=14, justify="center")
        entry.pack(fill=tk.X, pady=(0, 14))

        out = {"days": None}

        def _ok(_event=None) -> None:
            raw = val_var.get().strip()
            if not raw.isdigit() or not (1 <= int(raw) <= 3650):
                messagebox.showwarning("天数不对", "请输入 1–3650 之间的整数天数。", parent=dlg)
                return
            out["days"] = int(raw)
            dlg.destroy()

        btn_row = tk.Frame(body, bg=p["card_bg"])
        btn_row.pack(fill=tk.X)
        ttk.Button(btn_row, text="取消", command=dlg.destroy).pack(side=tk.RIGHT)
        ttk.Button(btn_row, text="确定", style="Accent.TButton", command=_ok).pack(
            side=tk.RIGHT, padx=(0, 8)
        )

        entry.bind("<Return>", _ok)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())

        dlg.update_idletasks()
        self.msg_days_box.update_idletasks()
        dw, dh = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        px = max(12, min(self.msg_days_box.winfo_rootx(), sw - dw - 16))
        py = max(
            12,
            min(self.msg_days_box.winfo_rooty() + self.msg_days_box.winfo_height() + 6, sh - dh - 48),
        )
        dlg.geometry(f"+{px}+{py}")
        dlg.deiconify()
        dlg.lift()
        entry.focus_set()
        entry.select_range(0, tk.END)
        self.root.wait_window(dlg)
        return out["days"]

    def _open_custom_days_manager(self) -> None:
        """管理已设过的自定义天数：可逐个删除。"""
        p = self._get_palette(self.config.theme_mode)
        dlg = tk.Toplevel(self.root)
        dlg.withdraw()
        dlg.title("管理自定义天数")
        dlg.configure(bg=p["card_bg"])
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        body = tk.Frame(dlg, bg=p["card_bg"], padx=18, pady=16)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            body,
            text="已设过的自定义天数",
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            body,
            text="点「删除」即可从下拉列表里去掉。\n"
            "如果删的正是当前在用的那个，读取范围会回到「最近 30 天」。",
            bg=p["card_bg"],
            fg=p["muted"],
            font=("Microsoft YaHei UI", 9),
            anchor="w",
            justify="left",
        ).pack(fill=tk.X, pady=(4, 10))

        rows_host = tk.Frame(body, bg=p["card_bg"])
        rows_host.pack(fill=tk.BOTH, expand=True)

        def _render() -> None:
            for w in rows_host.winfo_children():
                w.destroy()
            days_list = sorted(self._msg_days_custom)
            if not days_list:
                tk.Label(
                    rows_host,
                    text="还没有自定义天数。\n选下拉框里的「自定义…」可以新增一个。",
                    bg=p["card_bg"],
                    fg=p["muted"],
                    font=("Microsoft YaHei UI", 9),
                    anchor="w",
                    justify="left",
                ).pack(anchor="w", pady=6)
            else:
                for d in days_list:
                    row = tk.Frame(rows_host, bg=p["card_bg"])
                    row.pack(fill=tk.X, pady=2)
                    tk.Label(
                        row,
                        text=f"自定义 {d} 天",
                        bg=p["card_bg"],
                        fg=p["text"],
                        font=("Microsoft YaHei UI", 10),
                        anchor="w",
                    ).pack(side=tk.LEFT)
                    ttk.Button(
                        row,
                        text="删除",
                        width=6,
                        style="Danger.TButton",
                        command=lambda dd=d: (self._delete_custom_msg_days(dd), _render()),
                    ).pack(side=tk.RIGHT)
            dlg.update_idletasks()

        btn_row = tk.Frame(body, bg=p["card_bg"])
        btn_row.pack(fill=tk.X, pady=(12, 0))
        ttk.Button(btn_row, text="关闭", command=dlg.destroy).pack(side=tk.RIGHT)

        _render()
        dlg.bind("<Escape>", lambda _e: dlg.destroy())

        dlg.update_idletasks()
        self.msg_days_box.update_idletasks()
        dw, dh = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        px = max(12, min(self.msg_days_box.winfo_rootx(), sw - dw - 16))
        py = max(
            12,
            min(self.msg_days_box.winfo_rooty() + self.msg_days_box.winfo_height() + 6, sh - dh - 48),
        )
        dlg.geometry(f"+{px}+{py}")
        dlg.deiconify()
        dlg.lift()
        self.root.wait_window(dlg)

    def _on_msg_days_changed(self) -> None:
        if self.msg_days_var.get() == _MSG_DAYS_MANAGE:
            self._open_custom_days_manager()
            # 管理完（可能删掉了当前值）把显示同步回真实配置
            self._show_msg_days(self._msg_days_config_days())
            return
        if self.msg_days_var.get() == _MSG_DAYS_CUSTOM:
            cur = self._msg_days_config_days()
            days = self._ask_custom_days(cur)
            if not days:
                # 取消：退回当前配置对应的显示，不留下「自定义…」这个假值
                self._show_msg_days(cur)
                return
            self._apply_msg_days(int(days))
            return
        days = self._msg_days_value()
        self.config.msg_days = days
        self.config.save(CONFIG_PATH)
        self._update_range_hint()
        if days > 0:
            self._append_log(
                f"读取范围已设为{self._msg_days_phrase(days)}（下次刷新/导入生效，旧消息不再解析）"
            )
        elif days == _MSG_DAYS_TODAY:
            self._append_log(
                "读取范围已设为今天（只读今天 0 点以后的消息；下次刷新/导入生效）"
            )
        else:
            self._append_log("读取范围已设为全部历史（群消息很多时会明显变慢）")

    def _update_local_info(self) -> None:
        """在按钮旁显示快照的新鲜度。"""
        p = self._local_msg_file()
        if p is None:
            self.local_info_var.set("未找到本地消息快照")
            return
        try:
            st = p.stat()
            ts = datetime.fromtimestamp(st.st_mtime).strftime("%m-%d %H:%M")
            self.local_info_var.set(f"快照 {st.st_size / 1024 / 1024:.0f} MB · {ts}")
        except Exception:
            self.local_info_var.set("")

    def _import_local_wechat(self, from_watch: bool = False) -> None:
        """直接读微信数据库导出的本地消息，拆单 + 规则筛选，秒出结果。"""
        # quiet：蹲单自动触发的导入。不弹窗、不清空日志面板、不动按钮，
        # 否则每分钟闪一次，用户根本没法用。
        quiet = bool(from_watch or self._watch_import_pending)
        self._active_import_from_watch = quiet

        def _abort_watch_round() -> None:
            """蹲单这一轮没法导入：清掉 pending、唤醒下一轮等待并安排下次计时。"""
            self._watch_import_pending = False
            self._active_import_from_watch = False
            if hasattr(self, "_watch_round_done") and self._watch_round_done is not None:
                self._watch_round_done.set()
            if self._watch_running:
                self._watch_next_at = time.time() + self._get_effective_watch_interval()
                self._update_watch_status()

        # 与「刷新快照」互斥：两个流程都会写看板，同时跑会产生重复单子
        if self._local_refresh_running:
            if quiet:
                _abort_watch_round()
                return
            messagebox.showinfo("正在刷新快照", "刷新还没结束，完成后会自动导入，请稍候。")
            return
        if self._local_import_running:
            if quiet:
                _abort_watch_round()
                return
            messagebox.showinfo("正在读取", "上一次读取还没结束，请稍候（按 Esc 可取消）。")
            return
        if not quiet and not self._save_form_to_config(silent=True):
            return
        path = self._local_msg_file()
        if path is None:
            if quiet:
                _abort_watch_round()
                return
            messagebox.showerror(
                "找不到本地消息快照",
                "未找到微信消息导出文件：\n"
                + "\n".join(str(p) for p in _snapshot_candidates())
                + "\n\n请先点「🔄 刷新快照」从微信数据库重新抓取。",
            )
            return

        self._local_import_running = True
        self._local_import_cancel_event.clear()
        cancel_evt = self._local_import_cancel_event
        if not quiet:
            self.local_import_btn.configure(state=tk.DISABLED, text="📲 正在读取…(按Esc退出)")
            self.header_badge_var.set("📲 正在读取消息… 按 Esc 可随时退出")
            self._append_log("正在读取本地消息快照…（如电脑卡顿，可随时按键盘左上角 Esc 键退出）")
            self.manual_output.delete("1.0", tk.END)
        self.manual_output.insert(
            tk.END,
            f"正在读取本地微信消息…\n{path}\n"
            "💡 提示：如电脑配置较低或卡顿，可随时按键盘左上角【Esc】键立即退出读取。\n",
            "meta",
        )

        cfg = self.config
        # 时间窗在主线程算好再传进线程：Tk 变量不能跨线程读
        cutoff_ts = self._msg_cutoff_ts()
        self._last_import_cutoff = cutoff_ts
        # 线程内只读；所有写库/写界面统一回主线程（建桶放到后台线程，避免点击瞬间卡住界面）
        seen_keys = set(self.store.seen_keys)
        existing_orders = [e for e, _ in self.store.matched.values()]

        _strip_addr_prefix = _re_mod.compile(
            r"^(?:[\u4e00-\u9fff]{2,3}省)?(?:[\u4e00-\u9fff]{2,3}市)?(?:[\u4e00-\u9fff]{2,3}区)?"
        )
        _punct_trans = str.maketrans("", "", " \t\r\n，,。、；;：:！？!?（）()【】[]·-—~～#")

        def _bucket(o: TutorOrder) -> str:
            """去掉省/市/区前缀后的核心地址前 3 字 + 科目首 2 字精细分桶，彻底避免几百单挤在同一桶里做 O(N²) 比对。"""
            base = (o.address_raw or o.raw_text or "").translate(_punct_trans)
            base = _strip_addr_prefix.sub("", base)
            subj = (o.subject_raw or "").translate(_punct_trans)[:2]
            return f"{base[:3]}|{subj}"

        def _worker() -> None:
            start_ts = time.time()
            # 在后台线程内预计算旧单特征并建桶
            buckets: Dict[str, List[Tuple[str, str, str, str, str, str]]] = {}
            for e in existing_orders:
                b_key = _bucket(e)
                lst = buckets.setdefault(b_key, [])
                if len(lst) < 40:
                    lst.append(precompute_order_norm(e))

            try:
                raw = path.read_text(encoding="utf-8")
                body = raw[raw.index("=") + 1:].rstrip().rstrip(";")
                data = json.loads(body)
            except Exception as exc:  # noqa: BLE001
                self.event_queue.put(("local_import_done", (False, f"读取快照失败：{exc}", None)))
                return

            stats = {
                "sessions": 0, "messages": 0, "parsed": 0,
                "dup_batch": 0, "dup_known": 0, "filtered": 0, "skipped_old": 0,
                "time_min": None, "time_max": None, "old_max": None,
                "elapsed_sec": 0.0,
                "filtered_out_new": [],
            }
            push_all_mode = bool(
                getattr(cfg, "wecom_enabled", False)
                and (getattr(cfg, "wecom_push_mode", "filtered") or "filtered").strip() == "all"
            )
            # 时间窗兜底：即使快照里带着更早的历史消息（旧快照 / 改过范围），也不再拆单
            new_orders: List[Tuple[TutorOrder, List[str]]] = []
            # 规则（屏蔽词 / 性别 / 年级 / 时薪）不通过的单一律不收，蹲单也一样。
            # 以前蹲单这一路会「照样导入、普通色垫底」，结果屏蔽了 985/211、选了男，
            # 看板里仍然冒出要求女老师、要求 985 的单子——用户只会以为屏蔽词没生效。
            # 视图筛选（行政区/来源群/科目…）不符的才垫底显示，那是另一套逻辑。
            local_keys: set = set()

            if cancel_evt.is_set():
                self.event_queue.put(("local_import_done", (False, "CANCELLED", None)))
                return

            for sess in data.get("sessions", []):
                if cancel_evt.is_set():
                    self.event_queue.put(("local_import_done", (False, "CANCELLED", None)))
                    return
                gname = sess.get("name") or "未知群"
                stats["sessions"] += 1
                for item in sess.get("msgs", []):
                    if cancel_evt.is_set():
                        self.event_queue.put(("local_import_done", (False, "CANCELLED", None)))
                        return
                    try:
                        ts, text = int(item[0]), item[2]
                    except Exception:
                        continue
                    if not text or len(text) < 18:
                        continue
                    if cutoff_ts and ts < cutoff_ts:
                        stats["skipped_old"] += 1
                        if stats["old_max"] is None or ts > stats["old_max"]:
                            stats["old_max"] = ts
                        continue
                    stats["messages"] += 1
                    if stats["time_min"] is None or ts < stats["time_min"]:
                        stats["time_min"] = ts
                    if stats["time_max"] is None or ts > stats["time_max"]:
                        stats["time_max"] = ts
                    try:
                        orders = split_and_parse_orders(text, source_group=gname)
                    except Exception:
                        continue
                    for o in orders:
                        stats["parsed"] += 1
                        key = make_dedup_key(o)
                        if key in local_keys:
                            stats["dup_batch"] += 1
                            continue
                        local_keys.add(key)
                        # 快速判重：编号 / 指纹直接查集合
                        if (
                            key in seen_keys
                            or o.fingerprint in seen_keys
                            or f"fp:{o.fingerprint}" in seen_keys
                        ):
                            stats["dup_known"] += 1
                            continue
                        # 规则判定：屏蔽词 / 性别 / 年级 / 时薪，任一不过就不进看板。
                        # 这些是用户明确要排除的单子，混进列表只会让人以为规则没生效。
                        ok, notes = evaluate_order(o, cfg)
                        if not ok:
                            stats["filtered"] += 1
                            if push_all_mode:
                                o.captured_at = datetime.fromtimestamp(ts).strftime("%m-%d %H:%M")
                                stats["filtered_out_new"].append(o)
                            continue
                        # 用预计算特征在精细桶内高速判重（只比对同桶最近 40 条）
                        b = _bucket(o)
                        o_norm = precompute_order_norm(o)
                        near = buckets.get(b)
                        if near and any(is_similar_norm(o_norm, e_norm) for e_norm in near):
                            stats["dup_known"] += 1
                            continue
                        o.captured_at = datetime.fromtimestamp(ts).strftime("%m-%d %H:%M")
                        new_orders.append((o, notes))
                        lst = buckets.setdefault(b, [])
                        lst.append(o_norm)
                        if len(lst) > 40:
                            del lst[0]

            stats["elapsed_sec"] = time.time() - start_ts
            self.event_queue.put(("local_import_done", (True, "", (stats, new_orders))))

        threading.Thread(target=_worker, daemon=True).start()

    def _render_local_import(self, ok: bool, err: str, payload) -> None:
        # 这一轮是不是「蹲单自动触发」的？用本次导入专属标记，避免和手动导入串扰。
        from_watch = bool(getattr(self, "_active_import_from_watch", False) or self._watch_import_pending)
        self._active_import_from_watch = False
        self._local_import_running = False
        if not from_watch:
            # 手动导入 / 刷新快照：按钮一定要恢复，否则蹲单开着时按钮会一直卡在「正在读取…」
            self.local_import_btn.configure(state=tk.NORMAL, text="📲 导入微信本地消息")
        else:
            if hasattr(self, "_watch_round_done") and self._watch_round_done is not None:
                self._watch_round_done.set()
        self.manual_output.delete("1.0", tk.END)
        if err == "CANCELLED" or self._local_import_cancel_event.is_set():
            self.header_badge_var.set("● 已取消读取")
            self.manual_output.insert(tk.END, "⏹️ 已按 Esc 键退出读取本地消息。\n", "meta")
            self._append_log("已按 Esc 键退出读取本地消息。")
            if self._watch_import_pending:
                # 这一轮蹲单被取消：不算失败，也不推进水位线，下一轮会重新读到
                self._watch_import_pending = False
                self._watch_next_at = time.time() + self._get_effective_watch_interval()
                self._update_watch_status()
            return
        if not ok:
            self.header_badge_var.set("● 就绪")
            self.manual_output.insert(tk.END, f"导入失败：{err}\n", "fail")
            self._append_log(f"本地消息导入失败：{err}")
            if self._watch_import_pending:
                self._watch_import_pending = False
                self._watch_fail_streak += 1
            return
        self.header_badge_var.set("● 就绪")

        if len(payload) == 3:
            stats, new_orders, _legacy_unmatched = payload  # 兼容老格式
            unmatched_orders = list(_legacy_unmatched or [])
        else:
            stats, new_orders = payload
            unmatched_orders = []
        if unmatched_orders:
            # 老格式（未命中单独一份）：合并进 new_orders，让它们也享受完整的收藏/复制/右键
            new_orders = list(new_orders) + list(unmatched_orders)
        elapsed_str = self._format_duration(float(stats.get("elapsed_sec", 0.0)))

        # 批量落盘 + 高速入表（预查收藏/已投递集合，避免逐行重算去重键）
        fav_keys = set(self.store.favorites.keys())
        applied_keys = set(self.store.applied_keys)
        city = self.config.selected_city or "广州"
        tree_insert = self.tree.insert
        base_seq = len(self.matched_orders)
        # filters_on 只决定状态栏要不要报「命中 N 条」，不参与行着色
        filters_on = self._refresh_filters_active()
        hit_n = 0
        for o, notes in new_orders:
            key = self.store.mark_seen(o)
            self.store.matched[key] = (o, list(notes))
            if from_watch:
                # 蹲单自动导入的新单：记下来，不符合当前筛选时垫底显示而不是被隐藏。
                # 颜色不区分新旧——_row_tag_for 只按重点关键词上色。
                self._watch_arrived.add(key)
                # 同时攒进「待保存的蹲单记录」：点「💾 保存蹲单记录」时整批存成一条记录
                self._watch_pending_save.append((o, list(notes)))
                if filters_on and self._matches_view_filters(o):
                    hit_n += 1
            base_seq += 1
            is_app = key in applied_keys
            row_tag = "applied" if is_app else self._row_tag_for(o)
            _, district_label, _, _ = detect_district_and_area(o.address_raw, o.raw_text, city=city)
            real_oid = self._resolve_order_id(o)
            prefix = ("✅" if is_app else "") + ("⭐" if (key in fav_keys) else "")
            oid_disp = f"{prefix} {real_oid}" if prefix else real_oid
            vals = (
                str(base_seq),
                self._clean_source_group(o.source_group),
                oid_disp,
                district_label,
                o.address_raw or "(见原文)",
                o.subject_raw or "(见原文)",
                o.rate_display,
                o.requirement_raw or "-",
                o.captured_at,
            )
            iid = tree_insert("", tk.END, values=vals, tags=(row_tag,) if row_tag else ())
            self.matched_orders[iid] = o
            self.matched_notes[iid] = list(notes)
        if new_orders:
            # 立刻落盘：以前只在「收藏/改配置」时才 save()，蹲单进来的单子全在内存里，
            # 一关程序就没了。这里整批写一次（不是逐条），代价只有一次 IO。
            try:
                self.store.save()
            except Exception as exc:  # noqa: BLE001
                self._append_log(f"⚠️ 单子落盘失败：{exc}")
            self._refresh_view_filter_options()
            self._apply_current_sort()
            self._update_match_count()

        # 同步写入「📂 导入记录」，方便随时回看本次导入命中的单子。
        # 蹲单每分钟一次，绝不能每次都记一条，否则导入记录会被刷爆。
        if from_watch:
            sess_no = 0
        else:
            session = self.store.add_scan_session(
                pages_scanned=int(stats.get("parsed", 0) or stats.get("messages", 0)),
                duration_str=elapsed_str,
                matched_items=list(new_orders),
            )
            sess_no = session["session_no"]
            self._refresh_archive_tree()

        rng = ""
        if stats["time_min"] and stats["time_max"]:
            rng = (
                f"消息时间 {datetime.fromtimestamp(stats['time_min']):%Y-%m-%d}"
                f" ~ {datetime.fromtimestamp(stats['time_max']):%Y-%m-%d}"
            )

        self.manual_output.insert(
            tk.END,
            f"📲 本地消息导入完成：{stats['sessions']} 个群 · {stats['messages']} 条消息"
            + (f" · {rng}" if rng else "")
            + f" · 耗时 {elapsed_str}\n"
            + (
                f"（按读取范围跳过 {stats['skipped_old']} 条更早的旧消息）\n"
                if stats.get("skipped_old")
                else ""
            )
            + f"拆出单子 {stats['parsed']} 个 → 群内重复 {stats['dup_batch']} · "
            f"库里已有 {stats['dup_known']} · "
            f"规则过滤 {stats['filtered']} · "
            + f"✅ 新增 {len(new_orders)} 条"
            + ("" if from_watch else f"（已自动存入「📂 导入记录」第 {sess_no} 次导入）")
            + "\n",
            "meta",
        )
        self.manual_output.insert(tk.END, "=" * 72 + "\n\n", "meta")

        # 蹲单本轮收尾：水位线取「现在」，不用消息里的最大时间——
        # 否则某个群整天没消息时，会被别的活跃群把水位线甩到前面去，那条消息就永远读不到。
        if self._watch_import_pending:
            self._watch_import_pending = False
            self._watch_round_hit = hit_n if filters_on else 0
            self._watch_round_new = len(new_orders)
            self._watch_session_hit += self._watch_round_hit
            self._watch_session_new += self._watch_round_new
            self._watch_watermark = time.time()
            self._watch_next_at = time.time() + self._get_effective_watch_interval()
            self._watch_fail_streak = 0
            self._update_watch_status()
            if self._watch_round_new:
                miss = self._watch_round_new - self._watch_round_hit
                if filters_on:
                    self._append_log(
                        f"蹲单本轮：新增 {self._watch_round_new} 条单子，"
                        f"其中 {self._watch_round_hit} 条符合当前筛选条件，"
                        f"{miss} 条不在筛选范围（灰色垫底）。"
                    )
                else:
                    self._append_log(
                        f"蹲单本轮：新增 {self._watch_round_new} 条单子，已正常导入"
                        "（未设筛选条件，全部正常排序）。"
                    )
                # 桌面右下角弹窗提醒 + 企业微信手机推送
                notify_count = self._watch_round_hit if filters_on else self._watch_round_new
                if notify_count > 0 and self.config.enable_toast:
                    try:
                        first_o = new_orders[0][0]
                        show_desktop_toast(
                            self.root,
                            f"🎓 蹲到 {notify_count} 条符合条件的新单",
                            f"{first_o.subject_raw or '(见原文)'} · {first_o.rate_display}\n{first_o.address_raw or ''}",
                            on_click=self._bring_to_front,
                            play_sound=bool(self.config.enable_sound),
                        )
                    except Exception:
                        pass
            push_pool = [o for o, _ in new_orders]
            if (self.config.wecom_push_mode or "filtered").strip() == "all":
                push_pool.extend(stats.get("filtered_out_new") or [])
            if push_pool:
                self._auto_push_new_orders_to_wecom(push_pool, from_watch=True)

        if not new_orders:
            # 整份快照的消息全都早于读取起点：这不是「没有新单」，而是「范围把消息全挡了」，
            # 必须说清楚，否则用户只会觉得点了没反应
            if stats["messages"] == 0 and stats.get("skipped_old"):
                cutoff = getattr(self, "_last_import_cutoff", 0) or 0
                newest = stats.get("old_max") or 0
                self.manual_output.insert(
                    tk.END,
                    f"所选范围（{_fmt_ts(cutoff)} 之后）里没有消息。\n"
                    f"快照里最新的一条是 {_fmt_ts(newest)}，比起点还早，"
                    f"共 {stats['skipped_old']} 条被跳过。\n"
                    "把「读取范围」调大，或选「全部历史」，再点导入。\n",
                    "fail",
                )
                self._append_log(
                    f"所选范围内没有消息：快照最新 {_fmt_ts(newest)}，"
                    f"起点 {_fmt_ts(cutoff)}（跳过 {stats['skipped_old']} 条）"
                )
                # 蹲单静默轮询绝不弹阻塞弹窗，避免挂机时把整个界面和后续轮询卡死
                if not from_watch:
                    messagebox.showinfo(
                        "这个范围里没有消息",
                        f"你选的范围内一条消息都没有。\n\n"
                        f"· 读取起点：{_fmt_ts(cutoff)}\n"
                        f"· 快照里最新的一条：{_fmt_ts(newest)}\n\n"
                        "把「读取范围」调大，或改成「全部历史」，再点导入。",
                    )
                return
            self.manual_output.insert(
                tk.END,
                "没有新的符合当前条件的单子。\n"
                "想拿到最新消息，点「🔄 刷新快照」重新抓取微信数据库（几秒即可）。\n",
                "meta",
            )
            self._append_log(
                f"📲 本地消息导入：{stats['messages']} 条消息"
                + (f"（另有 {stats['skipped_old']} 条超出读取范围已跳过）" if stats.get("skipped_old") else "")
                + f"，无新增（看板共 {len(self.matched_orders)} 条）"
            )
            return

        for o, notes in new_orders:
            self.manual_output.insert(
                tk.END,
                f"✅ {o.order_id} {o.header_tags}  |  {o.rate_display}  |  {'；'.join(notes)}\n",
                "pass",
            )
            self.manual_output.insert(
                tk.END,
                f"   科目：{o.subject_raw}\n   地址：{o.address_raw}\n"
                f"   要求：{o.requirement_raw}\n   时费：{o.time_fee_raw}\n"
                f"   群聊：{o.source_group}  {o.captured_at}\n\n",
            )
        self._append_log(
            f"📲 本地消息导入：{stats['messages']} 条消息 → 新增 {len(new_orders)} 条单子"
            f"（看板共 {len(self.matched_orders)} 条）"
        )

    def _refresh_wecom_btn_label(self) -> None:
        btn = getattr(self, "wecom_btn", None)
        if btn is None:
            return
        on = bool(self.config.wecom_enabled and (self.config.wecom_webhook or "").strip())
        btn.configure(
            text="📲 手机推送：开" if on else "📲 手机推送：关",
            style="WeComOn.TButton" if on else "WeComOff.TButton",
        )

    def _build_wecom_card_for_order(self, order: TutorOrder, is_manual: bool = False) -> str:
        city = self.config.selected_city or "广州"
        _, dist_label, _, _ = detect_district_and_area(order.address_raw, order.raw_text, city=city)
        hits = self._find_highlight_hits(order)
        return format_order_wecom_card(
            order_id=self._resolve_order_id(order),
            district_label=dist_label,
            address=order.address_raw,
            subject=order.subject_raw,
            rate_display=order.rate_display,
            requirement=order.requirement_raw,
            source_group=self._clean_source_group(order.source_group),
            captured_at=order.captured_at,
            raw_text=order.raw_text,
            hit_keywords=hits,
            is_manual=is_manual,
        )

    def _push_single_order_to_wecom(self, order: TutorOrder) -> None:
        """右键菜单手动推送单条好单到企业微信手机端。"""
        url = (self.config.wecom_webhook or "").strip()
        if not url:
            if messagebox.askyesno(
                "尚未配置企业微信推送",
                "你还没有填写企业微信「自定义消息推送」Webhook 地址。\n\n是否现在打开「📲 手机推送」设置？",
                parent=self.root,
            ):
                self._open_wecom_settings_dialog()
            return
        card = self._build_wecom_card_for_order(order, is_manual=True)
        oid = self._resolve_order_id(order)
        self._append_log(f"📲 正在推送单子「{oid}」到企业微信…")

        def _done(ok_n: int, fail_n: int, last_err: str) -> None:
            if ok_n > 0:
                self.root.after(0, lambda: self._append_log(f"✅ 已将「{oid}」推送到企业微信手机端！"))
            else:
                self.root.after(0, lambda: self._append_log(f"❌ 推送「{oid}」失败：{last_err}"))
                self.root.after(0, lambda: messagebox.showerror("推送失败", f"发送到企业微信失败：\n{last_err}", parent=self.root))

        push_wecom_messages_async(url, [card], on_done=_done)

    def _auto_push_new_orders_to_wecom(self, orders: List[TutorOrder], from_watch: bool = False) -> None:
        """蹲单/自动捕获到新单时，按用户设置的策略自动推送到企业微信（去重 + 批量合并防刷屏）。"""
        if not orders or not self.config.wecom_enabled:
            return
        url = (self.config.wecom_webhook or "").strip()
        if not url:
            return

        mode = (self.config.wecom_push_mode or "filtered").strip()
        raw_th = getattr(self.config, "wecom_merge_threshold", 0)
        threshold = int(raw_th) if isinstance(raw_th, int) and raw_th >= 0 else 0
        candidates: List[TutorOrder] = []
        for o in orders:
            if self.store.is_pushed(o):
                continue
            if mode == "highlight":
                if not self._find_highlight_hits(o):
                    continue
                if not self._matches_view_filters(o):
                    continue
            elif mode == "filtered":
                if not self._matches_view_filters(o):
                    continue
            # mode == "all": 全部未推过的新单都推
            candidates.append(o)

        if not candidates:
            return

        # 立即标记为已推送，防止短时间重复触发
        self.store.mark_pushed(candidates)

        # 按重点词权重与智能分排序，保证高价值单排在最前面
        candidates.sort(
            key=lambda o: (
                1 if self._find_highlight_hits(o) else 0,
                self._compute_highlight_weight_score(o),
                self._compute_smart_score(o),
            ),
            reverse=True,
        )

        if threshold == 0 or len(candidates) <= threshold:
            messages = [self._build_wecom_card_for_order(o, is_manual=False) for o in candidates]
        else:
            city = self.config.selected_city or "广州"
            summary_items = []
            for o in candidates[:8]:
                _, dist_label, _, _ = detect_district_and_area(o.address_raw, o.raw_text, city=city)
                summary_items.append(
                    {
                        "oid": self._resolve_order_id(o),
                        "district": dist_label,
                        "subject": o.subject_raw or "(见原文)",
                        "rate": o.rate_display or "未标明",
                        "address": o.address_raw or "(见原文)",
                        "group": self._clean_source_group(o.source_group),
                        "kws": self._find_highlight_hits(o),
                    }
                )
            messages = [format_batch_wecom_summary(summary_items, len(candidates))]

        total_c = len(candidates)
        msg_cnt = len(messages)
        mode_desc = "全部新单" if mode == "all" else "符合条件的新单"
        self._append_log(
            f"📲 触发企业微信手机推送：{total_c} 条{mode_desc}（发送 {msg_cnt} 条消息）…"
        )

        def _done(ok_n: int, fail_n: int, last_err: str) -> None:
            if fail_n == 0:
                self.root.after(
                    0,
                    lambda: self._append_log(f"✅ 企业微信推送成功：{total_c} 条新单已发到手机。"),
                )
            else:
                self.root.after(
                    0,
                    lambda: self._append_log(
                        f"⚠️ 企业微信推送部分失败（成功 {ok_n} / 失败 {fail_n}）：{last_err}"
                    ),
                )

        push_wecom_messages_async(url, messages, on_done=_done)

    def _open_wecom_settings_dialog(self) -> None:
        """弹窗配置企业微信群机器人（Webhook）手机推送。"""
        p = self._get_palette(self.config.theme_mode)
        dlg = tk.Toplevel(self.root)
        dlg.title("📲 企业微信手机推送设置")
        dlg.configure(bg=p["card_bg"])
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        body = tk.Frame(dlg, bg=p["card_bg"], padx=20, pady=16)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            body,
            text="📲 蹲到合适家教单，自动通过企业微信推送到手机",
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 11, "bold"),
            anchor="w",
        ).pack(fill=tk.X, pady=(0, 10))

        enabled_var = tk.BooleanVar(value=bool(self.config.wecom_enabled))
        is_dark = self.config.theme_mode == "dark"

        # 醒目大号「开启自动推送」状态开关卡片（开=亮绿，关=橙黄警示，整行可点，绝不漏勾）
        toggle_card = tk.Frame(body, highlightthickness=2, padx=14, pady=10, cursor="hand2")
        toggle_card.pack(fill=tk.X, pady=(0, 14))

        toggle_left = tk.Frame(toggle_card, cursor="hand2")
        toggle_left.pack(side=tk.LEFT, fill=tk.X, expand=True)

        toggle_title = tk.Label(
            toggle_left,
            text="",
            font=("Microsoft YaHei UI", 12, "bold"),
            anchor="w",
            cursor="hand2",
        )
        toggle_title.pack(fill=tk.X)

        toggle_sub = tk.Label(
            toggle_left,
            text="蹲单抓到新单时自动发到手机，不推历史旧单（点此切换开关）",
            font=("Microsoft YaHei UI", 9),
            anchor="w",
            cursor="hand2",
        )
        toggle_sub.pack(fill=tk.X, pady=(2, 0))

        toggle_pill = tk.Button(
            toggle_card,
            text="",
            relief="flat",
            bd=0,
            font=("Microsoft YaHei UI", 10, "bold"),
            padx=14,
            pady=6,
            cursor="hand2",
        )
        toggle_pill.pack(side=tk.RIGHT, padx=(10, 0))

        def _render_toggle_card() -> None:
            on = bool(enabled_var.get())
            if on:
                bg = "#064E3B" if is_dark else "#ECFDF5"
                bd = "#10B981"
                fg_t = "#6EE7B7" if is_dark else "#065F46"
                fg_s = "#A7F3D0" if is_dark else "#047857"
                p_bg, p_fg = "#10B981", "#FFFFFF"
                toggle_title.configure(text="✅ 自动推送：已开启")
                toggle_pill.configure(text="已开启 · 点此关闭", bg=p_bg, fg=p_fg, activebackground="#059669", activeforeground="#FFFFFF")
            else:
                bg = "#451A03" if is_dark else "#FFFBEB"
                bd = "#F59E0B"
                fg_t = "#FDE047" if is_dark else "#B45309"
                fg_s = "#FDBA74" if is_dark else "#92400E"
                p_bg, p_fg = "#F59E0B", "#0F172A"
                toggle_title.configure(text="⚠️ 自动推送：未开启（请先点此开启！）")
                toggle_pill.configure(text="点此开启推送", bg=p_bg, fg=p_fg, activebackground="#D97706", activeforeground="#FFFFFF")
            toggle_card.configure(bg=bg, highlightbackground=bd, highlightcolor=bd)
            toggle_left.configure(bg=bg)
            toggle_title.configure(bg=bg, fg=fg_t)
            toggle_sub.configure(bg=bg, fg=fg_s)

        def _flip_enabled(_e=None) -> None:
            enabled_var.set(not bool(enabled_var.get()))
            _render_toggle_card()

        toggle_pill.configure(command=_flip_enabled)
        for w in (toggle_card, toggle_left, toggle_title, toggle_sub):
            w.bind("<Button-1>", _flip_enabled)
        _render_toggle_card()

        # Webhook 输入行
        tk.Label(
            body,
            text="企业微信「自定义消息推送」Webhook 地址：",
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 9),
            anchor="w",
        ).pack(fill=tk.X)
        wh_row = tk.Frame(body, bg=p["card_bg"])
        wh_row.pack(fill=tk.X, pady=(4, 12))
        wh_var = tk.StringVar(value=self.config.wecom_webhook or "")
        wh_entry = ttk.Entry(wh_row, textvariable=wh_var, width=48, show="*")
        wh_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        show_state = {"v": False}

        def _toggle_show() -> None:
            show_state["v"] = not show_state["v"]
            wh_entry.configure(show="" if show_state["v"] else "*")
            show_btn.configure(text="隐藏" if show_state["v"] else "显示")

        show_btn = ttk.Button(wh_row, text="显示", width=5, command=_toggle_show)
        show_btn.pack(side=tk.LEFT, padx=(6, 0))

        # 推送策略（3 选 1 高区分度彩色卡片，整卡可点击）
        tk.Label(
            body,
            text="推送触发策略（点选其一）：",
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X, pady=(0, 6))
        mode_var = tk.StringVar(value=self.config.wecom_push_mode or "filtered")

        strategy_specs = [
            (
                "filtered",
                "🎯 仅推「符合当前筛选条件」的新单",
                "按省市区 / 科目 / 年级 / 时薪 / 性别 / 屏蔽词自动过滤",
                "推荐",
                ("#1E3A8A", "#3B82F6", "#93C5FD", "#DBEAFE") if is_dark else ("#EFF6FF", "#2563EB", "#1D4ED8", "#1E40AF"),
            ),
            (
                "highlight",
                "🔥 仅推「命中重点关键词」且符合筛选的新单",
                "最清静：只推同时命中重点关键词（如地铁/长期/急单）的高价值好单",
                "最清静",
                ("#4C1D95", "#A855F7", "#E9D5FF", "#F3E8FF") if is_dark else ("#F5F3FF", "#7C3AED", "#6D28D9", "#5B21B6"),
            ),
            (
                "all",
                "📢 推送「全部」新蹲到的单子",
                "不做任何筛选过滤，蹲到即推（群活跃时消息会比较多）",
                "消息较多",
                ("#7C2D12", "#F97316", "#FDBA74", "#FFEDD5") if is_dark else ("#FFF7ED", "#EA580C", "#C2410C", "#9A3412"),
            ),
        ]

        strategy_cards: List[Tuple[str, str, Tuple[str, str, str, str], tk.Frame, tk.Frame, tk.Label, tk.Label, tk.Label]] = []

        def _render_strategy_cards() -> None:
            cur_m = mode_var.get()
            un_bg = p["heading_bg"]
            un_bd = p["border"]
            un_t = p["muted"] if is_dark else p["text"]
            un_s = p["muted"]
            for val, tag_txt, colors, card, left_f, t_lbl, s_lbl, badge_lbl in strategy_cards:
                sel_bg, accent, fg_t, fg_s = colors
                if val == cur_m:
                    card.configure(bg=sel_bg, highlightbackground=accent, highlightcolor=accent, highlightthickness=2)
                    left_f.configure(bg=sel_bg)
                    t_lbl.configure(bg=sel_bg, fg=fg_t, font=("Microsoft YaHei UI", 10, "bold"))
                    s_lbl.configure(bg=sel_bg, fg=fg_s)
                    badge_lbl.configure(
                        text=f"✓ 已选 · {tag_txt}",
                        bg=accent,
                        fg="#FFFFFF",
                        font=("Microsoft YaHei UI", 9, "bold"),
                    )
                else:
                    card.configure(bg=un_bg, highlightbackground=un_bd, highlightcolor=un_bd, highlightthickness=1)
                    left_f.configure(bg=un_bg)
                    t_lbl.configure(bg=un_bg, fg=un_t, font=("Microsoft YaHei UI", 9, "bold"))
                    s_lbl.configure(bg=un_bg, fg=un_s)
                    badge_lbl.configure(
                        text=tag_txt,
                        bg=p["card_bg"],
                        fg=p["muted"],
                        font=("Microsoft YaHei UI", 8),
                    )

        def _pick_strategy(val: str) -> None:
            mode_var.set(val)
            _render_strategy_cards()

        for val, title_txt, sub_txt, tag_txt, colors in strategy_specs:
            card = tk.Frame(body, padx=12, pady=6, cursor="hand2")
            card.pack(fill=tk.X, pady=(0, 5))

            left_f = tk.Frame(card, cursor="hand2")
            left_f.pack(side=tk.LEFT, fill=tk.X, expand=True)

            t_lbl = tk.Label(left_f, text=title_txt, anchor="w", cursor="hand2")
            t_lbl.pack(fill=tk.X)

            s_lbl = tk.Label(left_f, text=sub_txt, font=("Microsoft YaHei UI", 8), anchor="w", cursor="hand2")
            s_lbl.pack(fill=tk.X, pady=(1, 0))

            badge_lbl = tk.Label(card, text=tag_txt, padx=8, pady=3, cursor="hand2")
            badge_lbl.pack(side=tk.RIGHT, padx=(10, 0))

            for w in (card, left_f, t_lbl, s_lbl, badge_lbl):
                w.bind("<Button-1>", lambda _e, v=val: _pick_strategy(v))

            strategy_cards.append((val, tag_txt, colors, card, left_f, t_lbl, s_lbl, badge_lbl))

        _render_strategy_cards()

        # 合并防刷屏阈值（0 = 一单一发完整原文）
        merge_row = tk.Frame(body, bg=p["card_bg"])
        merge_row.pack(fill=tk.X, pady=(6, 8))
        tk.Label(
            merge_row,
            text="合并阈值：",
            bg=p["card_bg"],
            fg=p["text"],
            font=("Microsoft YaHei UI", 9),
        ).pack(side=tk.LEFT)
        raw_th_cur = getattr(self.config, "wecom_merge_threshold", 0)
        merge_var = tk.StringVar(value=str(raw_th_cur if isinstance(raw_th_cur, int) and raw_th_cur >= 0 else 0))
        ttk.Entry(merge_row, textvariable=merge_var, width=5, justify="center").pack(side=tk.LEFT, padx=6)
        tk.Label(
            merge_row,
            text="（0 = 一单一发完整原文；填正数如 10 = 超过该条数才合并摘要）",
            bg=p["card_bg"],
            fg=p["muted"],
            font=("Microsoft YaHei UI", 9),
        ).pack(side=tk.LEFT)

        # 1 分钟配置指南（适配新版企业微信「消息推送 → 添加自定义消息推送」）
        tip_frame = tk.Frame(body, bg=p["heading_bg"], padx=10, pady=6)
        tip_frame.pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            tip_frame,
            text=(
                "💡 1 分钟配置步骤（新版企业微信）：\n"
                "1. 在企业微信建一个【内部群】（非外部群，拉人建群后可移出只留自己）→ 点右上角「…」→「消息推送」→「添加自定义消息推送」；\n"
                "2. 填好名称、点右侧复制 Webhook 地址，然后【务必点蓝色“保存”】；\n"
                "3. 粘到上方点「⚡发送测试消息」，确认收到后点亮最上面「开启自动推送」卡片并点保存。\n"
                "📌 常见问题：\n"
                "• 若提示「被管理员限制」（常见于学校/公司号）：在手机企业微信点左上角「≡」→「创建全新企业」（免费、无需认证、不影响原企业），在新企业建内部群即可；\n"
                "• 若电脑收到但手机不响：电脑开着企业微信时手机默认静音，关掉电脑端企业微信（或在手机端取消手机静音）即可实时弹窗！"
            ),
            bg=p["heading_bg"],
            fg=p["muted"],
            font=("Microsoft YaHei UI", 8),
            justify=tk.LEFT,
            anchor="w",
            wraplength=610,
        ).pack(fill=tk.X)

        status_var = tk.StringVar(value="")
        tk.Label(
            body,
            textvariable=status_var,
            bg=p["card_bg"],
            fg="#10B981",
            font=("Microsoft YaHei UI", 9),
            anchor="w",
        ).pack(fill=tk.X, pady=(0, 8))

        def _send_test() -> None:
            url = wh_var.get().strip()
            if not url:
                messagebox.showwarning("请先填写地址", "请先粘贴企业微信「自定义消息推送」的 Webhook 地址。", parent=dlg)
                return
            test_btn.configure(state=tk.DISABLED, text="发送中…")
            status_var.set("正在向企业微信发送测试消息…")
            test_md = (
                "### ✅ 微信家教筛选器 · 测试消息\n"
                "- **状态**：连接成功！\n"
                "- **说明**：以后电脑蹲到合适的家教单子，会像这样自动推送到你的手机。\n"
                f"- **时间**：`{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}`"
            )

            def _t_worker() -> None:
                ok, msg = send_wecom_markdown(url, test_md)

                def _ui_back() -> None:
                    if not dlg.winfo_exists():
                        return
                    test_btn.configure(state=tk.NORMAL, text="⚡ 发送测试消息")
                    if ok:
                        status_var.set("✅ 测试消息已发送，请查看手机企业微信！")
                        messagebox.showinfo("测试成功", "测试消息已成功发送到你的企业微信群！", parent=dlg)
                    else:
                        status_var.set(f"❌ {msg}")
                        messagebox.showerror("发送失败", f"测试消息发送失败：\n{msg}", parent=dlg)

                self.root.after(0, _ui_back)

            threading.Thread(target=_t_worker, daemon=True).start()

        def _save_and_close() -> None:
            raw_m = merge_var.get().strip()
            m_val = int(raw_m) if raw_m.isdigit() and int(raw_m) >= 0 else 0
            self.config.wecom_enabled = bool(enabled_var.get())
            self.config.wecom_webhook = wh_var.get().strip()
            self.config.wecom_push_mode = mode_var.get() or "filtered"
            self.config.wecom_merge_threshold = m_val
            self.config.save(CONFIG_PATH)
            self._refresh_wecom_btn_label()
            self._append_log(
                f"已保存企业微信手机推送设置：{'已开启' if self.config.wecom_enabled else '已关闭'} | 策略={self.config.wecom_push_mode}"
            )
            dlg.destroy()

        btn_bar = tk.Frame(body, bg=p["card_bg"])
        btn_bar.pack(fill=tk.X)
        test_btn = ttk.Button(btn_bar, text="⚡ 发送测试消息", command=_send_test)
        test_btn.pack(side=tk.LEFT)
        ttk.Button(btn_bar, text="取消", command=dlg.destroy).pack(side=tk.RIGHT)
        ttk.Button(btn_bar, text="💾 保存设置", style="Accent.TButton", command=_save_and_close).pack(
            side=tk.RIGHT, padx=(0, 8)
        )

        dlg.update_idletasks()
        px = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_reqwidth()) // 2
        py = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_reqheight()) // 2
        dlg.geometry(f"+{max(40, px)}+{max(40, py)}")

    def _maybe_show_welcome_guide(self) -> None:
        """首次启动（或未勾选不再提示时）自动弹出简洁 3 步上手说明，帮助新用户立刻看懂怎么用。"""
        if getattr(self.config, "guide_dismissed", False):
            return
        self._open_quick_guide_dialog(from_startup=True)

    def _open_quick_guide_dialog(self, from_startup: bool = False) -> None:
        """打开简洁易懂的「3 步快速上手指南」弹窗（顶部栏「📖 使用说明」随时可重新打开）。"""
        p = self._get_palette(self.config.theme_mode)
        dlg = tk.Toplevel(self.root)
        dlg.title("📖 微信家教筛选器 · 3 步快速上手指南")
        dlg.configure(bg=p["card_bg"])
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        body = tk.Frame(dlg, bg=p["card_bg"], padx=30, pady=24)
        body.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            body,
            text="🎓 微信家教筛选器 · 3 步快速上手",
            bg=p["card_bg"],
            fg=p["accent"],
            font=("Microsoft YaHei UI", 16, "bold"),
            anchor="w",
        ).pack(fill=tk.X, pady=(0, 16))

        sections = (
            (
                "第 1 步 · 导入单子",
                "· 读微信群：选好「读取范围」（建议 ≤ 15 天），点「🔄 刷新快照」或「📲 导入微信本地消息」。\n"
                "· 自动蹲单：点「▶ 开始蹲单」自动盯新单；点「📲 手机推送」可把新单发到企业微信。",
            ),
            (
                "第 2 步 · 筛选好单",
                "· 选地区：先选「省份 → 城市」，再点「行政区」勾选想去的区域。\n"
                "· 设关键词：「重点关键词」自动高亮，「屏蔽词」自动过滤不要的单子。\n"
                "· 排序搜单：点「智能 / 时薪 / 时间」排序，右侧「搜单」可按小区或单号秒搜。",
            ),
            (
                "第 3 步 · 实用小功能",
                "· 存方案：条件选好后点「保存」，下次打开自动套用，还能建多个方案切换。\n"
                "· 右键单子：可快速复制原文、标记已投递、收藏、推到手机或删除。\n"
                "· 防卡顿：刷新或读取时按「Esc」可随时退出；点「收起筛选栏」视野更大。",
            ),
        )

        for title_txt, desc_txt in sections:
            card = tk.Frame(body, bg=p["heading_bg"], padx=18, pady=13)
            card.pack(fill=tk.X, pady=(0, 12))
            tk.Label(
                card,
                text=title_txt,
                bg=p["heading_bg"],
                fg=p["text"],
                font=("Microsoft YaHei UI", 13, "bold"),
                anchor="w",
            ).pack(fill=tk.X, pady=(0, 6))
            tk.Label(
                card,
                text=desc_txt,
                bg=p["heading_bg"],
                fg=p["muted"],
                font=("Microsoft YaHei UI", 11),
                justify=tk.LEFT,
                anchor="w",
                wraplength=860,
            ).pack(fill=tk.X)

        bottom = tk.Frame(body, bg=p["card_bg"])
        bottom.pack(fill=tk.X, pady=(6, 0))

        dont_show_var = tk.BooleanVar(value=bool(self.config.guide_dismissed))
        tk.Checkbutton(
            bottom,
            text="下次打开不再自动弹出（随时可点右上角「📖 使用说明（必看）」重看）",
            variable=dont_show_var,
            bg=p["card_bg"],
            fg=p["muted"],
            selectcolor=p["input_bg"],
            activebackground=p["card_bg"],
            activeforeground=p["text"],
            font=("Microsoft YaHei UI", 10),
        ).pack(side=tk.LEFT)

        def _close_guide(_e=None) -> None:
            new_dismissed = bool(dont_show_var.get())
            if new_dismissed != bool(self.config.guide_dismissed):
                self.config.guide_dismissed = new_dismissed
                self.config.save(CONFIG_PATH)
            dlg.destroy()

        ttk.Button(
            bottom,
            text="✅ 我知道了，开始使用",
            style="Accent.TButton",
            command=_close_guide,
        ).pack(side=tk.RIGHT)

        dlg.bind("<Escape>", _close_guide)
        dlg.protocol("WM_DELETE_WINDOW", _close_guide)
        dlg.update_idletasks()
        px = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_reqwidth()) // 2
        py = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_reqheight()) // 2
        dlg.geometry(f"+{max(40, px)}+{max(40, py)}")

    def _warn_store_load_error(self) -> None:
        """数据文件损坏时明确告知用户，而不是安静地显示 0 条。"""
        msg = self.store.load_error
        if not msg:
            return
        self._append_log("⚠️ " + msg.replace("\n", " "))
        messagebox.showwarning("数据文件异常", msg)

    def _on_root_escape(self, _event=None) -> None:
        """主窗口按 Esc 时，如果正在刷新快照或正在读取消息则立即取消退出。"""
        if self._local_refresh_running:
            self._cancel_local_refresh()
        if self._local_import_running:
            self._cancel_local_import()

    def _cancel_local_import(self) -> None:
        """请求中止读取：置取消标志，由后台线程自行退出后恢复界面。

        按钮保持禁用，直到后台真正停下来，避免「取消后立刻再点一次」
        造成两个线程同时写看板。
        """
        if not self._local_import_running:
            return
        self._local_import_cancel_event.set()
        self.local_import_btn.configure(text="📲 正在停止…")
        self.header_badge_var.set("⏹️ 正在停止读取…")
        self.root.after(8000, self._force_reset_import_if_stuck)

    def _force_reset_import_if_stuck(self) -> None:
        """兜底：取消后 8 秒仍未收到完成事件，强制恢复按钮。"""
        if self._local_import_running and self._local_import_cancel_event.is_set():
            self._local_import_running = False
            self._local_import_cancel_event.clear()
            self.local_import_btn.configure(state=tk.NORMAL, text="📲 导入微信本地消息")
            self.header_badge_var.set("● 已取消读取")
            self._append_log("读取线程未在 8 秒内结束，已强制恢复按钮（看板未受影响）。")

    def _cancel_local_refresh(self) -> None:
        """请求中止刷新：置取消标志，由后台线程在下一个检查点退出。

        按钮保持禁用直到后台真正结束，这样就不可能同时跑两个刷新线程
        去写同一批解密文件和快照。
        """
        if not self._local_refresh_running:
            return
        self._local_refresh_cancelled = True
        self.local_refresh_btn.configure(text="🔄 正在停止…")
        self.header_badge_var.set("⏹️ 正在停止刷新…")
        self.root.after(15000, self._force_reset_refresh_if_stuck)

    def _force_reset_refresh_if_stuck(self) -> None:
        """兜底：取消后 15 秒仍未结束（密钥扫描无法中断），强制恢复按钮。"""
        if self._local_refresh_running and self._local_refresh_cancelled:
            self._local_refresh_running = False
            self._local_refresh_cancelled = False
            self.local_refresh_btn.configure(state=tk.NORMAL, text="🔄 刷新快照")
            self.header_badge_var.set("● 已取消刷新")
            self._append_log("刷新线程未在 15 秒内结束，已强制恢复按钮（旧快照保持不变）。")

    def _refresh_local_wechat(self) -> None:
        """从微信数据库重新抓取消息快照，完成后自动导入。

        全流程在进程内完成（wechat_sync），不再依赖外部 Python 与 .py 脚本，
        因此打包成 exe 分享给别人后同样可用。
        """
        # 与「导入本地消息」互斥，避免两个流程同时写看板
        if self._local_refresh_running:
            messagebox.showinfo("正在刷新", "刷新还在进行中，请稍候（按 Esc 可取消）。")
            return
        if self._local_import_running:
            messagebox.showinfo("正在读取消息", "正在导入本地消息，请等它结束后再刷新。")
            return
        if _wechat_sync is None:
            messagebox.showerror(
                "缺少同步模块",
                "未找到 wechat_sync.py，无法从微信数据库刷新。\n\n"
                "请确认程序目录完整：\n"
                "· wechat_sync.py\n"
                "· wechat-export\\wcdb_key_tool_windows.py\n"
                "· wechat-export\\export_jiajiao.py",
            )
            return

        self._local_refresh_cancelled = False
        self._local_refresh_running = True
        self.local_refresh_btn.configure(state=tk.DISABLED, text="🔄 刷新中…(按Esc退出)")
        self.header_badge_var.set("🔄 刷新快照中… 按 Esc 可随时退出")
        self._append_log("正在刷新快照…（首次运行需从微信内存提取密钥，可能要十几秒）")
        pinned_ids = [g["id"] for g in self._pinned_groups()]
        self.manual_output.delete("1.0", tk.END)
        self.manual_output.insert(
            tk.END,
            "正在刷新消息快照…\n"
            "· 自动定位本机微信数据目录\n"
            + (
                f"· 只读取手动选定的 {len(pinned_ids)} 个群\n"
                if pinned_ids else "· 自动识别群名含「家教」的群（可用「👥 群管理」改成手动选）\n"
            )
            + "💡 如电脑卡顿，可按【Esc】忽略本次结果。\n"
            "完成后会自动拆单筛选。\n\n",
            "meta",
        )

        def _log(line: str) -> None:
            self.event_queue.put(("local_refresh_log", line))

        # 主线程先取范围，线程里不再碰 Tk 变量
        days = self._msg_days_value()
        cutoff_ts = self._msg_cutoff_ts()

        def _worker() -> None:
            try:
                ok, msg = _wechat_sync.refresh(
                    _log,
                    should_cancel=lambda: self._local_refresh_cancelled,
                    days=days,
                    cutoff_ts=cutoff_ts,
                    group_ids=pinned_ids,
                )
            except Exception as exc:  # noqa: BLE001
                ok, msg = False, f"刷新异常：{exc}"
            self.event_queue.put(("local_refresh_done", (ok, msg)))

        threading.Thread(target=_worker, daemon=True).start()

    def _warn_if_stale(self) -> None:
        """刷新成功、但读到的消息明显比微信库里的旧时，主动说清楚。

        「微信里天天有新消息，工具却停在某一天」最容易被当成程序坏了。
        与其让人对着空列表猜，不如把两个日期摆出来，再给三条能立刻做的动作。
        """
        if getattr(self, "_stale_warned", False):
            return
        try:
            fresh = _wechat_sync.last_freshness() if _wechat_sync is not None else {}
        except Exception:  # noqa: BLE001
            return
        gap = int(fresh.get("gap_days") or 0)
        if gap < 2:
            return
        self._stale_warned = True

        newest = _fmt_ts(fresh.get("newest") or 0)
        src = _fmt_ts(fresh.get("src") or 0)
        acc = str(fresh.get("db_dir") or "")
        parts = [p for p in acc.replace("/", "\\").split("\\") if p]
        acc_show = parts[-2] if len(parts) >= 2 else (acc or "未知")
        n_dbs = int(fresh.get("dbs") or 0)
        merged = int(fresh.get("merged") or 0)

        msg = (
            f"微信数据库最后一次写入是 {src}，\n"
            f"但这次只读到 {newest} 的群消息，差了 {gap} 天。\n\n"
            f"现在读的账号：{acc_show}\n"
            f"消息库：{n_dbs} 个" + (f"（其中 {merged} 个群的消息跨库，已合并）" if merged else "") + "\n\n"
            "库里明明有更新的消息，说明新消息没被读到。按顺序试：\n"
            "1. 点「👥 群管理」看「最近一条消息」那一列：\n"
            "   如果每个群都是旧日期 → 读的是另一个微信号，\n"
            "   在微信里切到平时收单的那个号，再点「🔄 刷新快照」。\n"
            "2. 微信刚登录/刚迁移过：在微信里随便点开一个家教群，\n"
            "   等 10 秒让新消息落盘，再刷新。\n"
            "3. 还不行：切到「📜 日志」页 →「📋 一键诊断」，把 zip 发我。"
        )
        self._append_log(f"[提醒] 数据偏旧：库里最后写入 {src}，只读到 {newest}（差 {gap} 天）")
        try:
            self.header_badge_var.set("● 数据偏旧")
        except tk.TclError:
            pass
        messagebox.showwarning("读到的消息比微信里的旧", msg)

    def _explain_refresh_failure(self, msg: str) -> None:
        """刷新失败必须让人看见：弹窗说明原因，范围问题还能一键改成全部历史重试。

        以前只往「手动粘贴」页的文本框写红字，人停在看板页就等于「没反应」。
        """
        fail: dict = {}
        try:
            fail = _wechat_sync.last_failure() if _wechat_sync is not None else {}
        except Exception:  # noqa: BLE001
            fail = {}
        kind = fail.get("kind")

        if kind == "empty_range":
            newest = fail.get("newest") or 0
            cutoff = fail.get("cutoff") or 0
            if messagebox.askyesno(
                "这个范围里没有消息",
                f"「{_fmt_ts(cutoff)} 之后」一条群消息都没有。\n\n"
                f"这个微信账号最新的群消息是 {_fmt_ts(newest)}，比你选的起点还早。\n\n"
                "要改成「全部历史」重新读一次吗？\n"
                "（旧消息会一起读进来，速度会慢一些）",
            ):
                self._apply_msg_days(0)
                # 先让弹窗关掉再开始，避免「正在刷新」的提示盖在它上面
                self.root.after(150, self._refresh_local_wechat)
            return

        if kind == "clock_skew":
            messagebox.showwarning("电脑时间可能不准", msg)
            return

        # 找不到群 / 其他失败：除了说明原因，直接给一个「看看有哪些群」的入口
        if kind in ("no_group", "other"):
            if messagebox.askyesno(
                "刷新失败",
                msg + "\n\n要现在打开「👥 群管理」，看看本机到底有哪些群吗？",
            ):
                self._open_group_manager()
            return

        # 其余情况（密钥失败 / 异常）原样展示原因
        messagebox.showerror("刷新失败", msg)

    def _load_sample_to_manual(self) -> None:
        self.manual_input.delete("1.0", tk.END)
        self.manual_input.insert(tk.END, SAMPLE_MESSAGE.strip())
        self._run_manual_filter()

    def _paste_and_filter(self) -> None:
        try:
            clip = self.root.clipboard_get()
        except Exception:
            messagebox.showwarning("剪贴板为空", "剪贴板里没有可用的文本内容。")
            return
        self.manual_input.delete("1.0", tk.END)
        self.manual_input.insert(tk.END, clip)
        self._run_manual_filter()

    def _run_manual_filter(self) -> None:
        if not self._save_form_to_config(silent=True):
            return
        raw = self.manual_input.get("1.0", tk.END).strip()
        if not raw:
            messagebox.showinfo("提示", "请先粘贴微信群消息文本，或点击「载入示例群消息」。")
            return

        orders = split_and_parse_orders(raw, source_group="手动粘贴")
        self.manual_output.delete("1.0", tk.END)

        if not orders:
            self.manual_output.insert(tk.END, "未识别到家教单子（请确认文本中包含 No.编号 或「科目」「地址」等字段）。\n")
            return

        passed: List[Tuple[TutorOrder, List[str]]] = []
        failed: List[Tuple[TutorOrder, List[str]]] = []

        added = False
        for o in orders:
            ok, notes = evaluate_order(o, self.config)
            if ok:
                passed.append((o, notes))
                if not self.store.has_seen(o):
                    self.store.add_matched(o, notes, save=False)
                    self._insert_matched_order(o, notes)
                    added = True
            else:
                failed.append((o, notes))
        if added:
            self.store.save()

        self.manual_output.insert(
            tk.END,
            f"共拆出 {len(orders)} 条单子：✅ 符合条件 {len(passed)} 条（已同步加入左侧看板） | ❌ 过滤掉 {len(failed)} 条\n",
            "meta",
        )
        self.manual_output.insert(tk.END, "=" * 72 + "\n\n", "meta")

        for o, notes in passed:
            self.manual_output.insert(
                tk.END,
                f"✅ {o.order_id} {o.header_tags}  |  {o.rate_display}  |  {'；'.join(notes)}\n",
                "pass",
            )
            self.manual_output.insert(
                tk.END,
                f"   科目：{o.subject_raw}\n   地址：{o.address_raw}\n   要求：{o.requirement_raw}\n   时费：{o.time_fee_raw}\n\n",
            )

        if failed:
            self.manual_output.insert(tk.END, "-" * 72 + "\n以下单子被过滤：\n\n", "meta")
            for o, reasons in failed:
                self.manual_output.insert(
                    tk.END,
                    f"❌ {o.order_id}（{o.subject_raw[:18]} | {o.address_raw[:18]}）→ 原因：{'；'.join(reasons)}\n",
                    "fail",
                )

    # ==================== 辅助方法 ====================

    def _bring_to_front(self) -> None:
        self.root.deiconify()
        self.root.lift()
        self.root.attributes("-topmost", True)
        self.root.after(200, lambda: self.root.attributes("-topmost", False))
        self.notebook.select(self.tab_matched_index)

    def _append_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}] {msg}\n"
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, line)
        # 长时间挂机防内存膨胀：界面日志框最多保留最近 500 行
        try:
            line_count = int(self.log_text.index("end-1c").split(".")[0])
            if line_count > 520:
                self.log_text.delete("1.0", f"{line_count - 500}.0")
        except Exception:
            pass
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)
        try:
            log_path = APP_DIR / "debug.log"
            # 超过 1 MB 自动截断保留尾部约 200 KB，防止日志文件无限膨胀
            if log_path.exists() and log_path.stat().st_size > 1_048_576:
                tail_bytes = log_path.read_bytes()[-200_000:]
                log_path.write_bytes(tail_bytes)
            with log_path.open("a", encoding="utf-8") as f:
                f.write(line)
        except Exception:
            pass

    def _on_close(self) -> None:
        self._close_cell_popup()
        # 关窗前再落盘一次：万一某轮导入刚进来还没写过盘，也不至于丢
        try:
            self.store.save()
        except Exception:  # noqa: BLE001
            pass
        self.root.destroy()


def _app_dir_writable() -> bool:
    """程序目录能不能写（配置、存档、快照都要写在这里）。"""
    probe = APP_DIR / ".write_probe"
    try:
        probe.write_text("", encoding="utf-8")
        probe.unlink()
        return True
    except Exception:  # noqa: BLE001
        return False


_SINGLE_INSTANCE_HANDLE = None


def _acquire_single_instance() -> bool:
    """用 Windows 命名互斥量保证同时只有一个实例在跑。

    两个实例会同时读写 config.json 和 orders_store.json，后保存的会把
    先保存的覆盖掉（丢单、丢设置）。互斥量随进程退出自动释放，不会残留。

    返回 True = 可以继续启动；False = 已经有一个在跑。
    任何异常都放行——不能因为加锁失败让人打不开程序。
    """
    global _SINGLE_INSTANCE_HANDLE
    if os.name != "nt":
        return True
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.CreateMutexW.restype = wintypes.HANDLE
        kernel32.CreateMutexW.argtypes = [wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR]
        handle = kernel32.CreateMutexW(None, False, "WechatTutorFilter_SingleInstance_v1")
        if not handle:
            return True
        if ctypes.get_last_error() == 183:  # ERROR_ALREADY_EXISTS
            return False
        _SINGLE_INSTANCE_HANDLE = handle  # 持有引用直到进程结束
        return True
    except Exception:  # noqa: BLE001
        return True


def _install_crash_logger(root: tk.Tk) -> None:
    """把未捕获的异常写进 debug.log，并弹窗告诉用户。

    没有这层的话：用 pythonw / 打包后的 exe 启动时没有控制台，stderr 是空的，
    任何漏网的异常都会让程序「无声无息地卡住或闪退」，日志里也查不到原因。
    tkinter 的回调异常走 report_callback_exception，不经过 sys.excepthook，
    所以两个都要接管。
    """
    log_path = APP_DIR / "debug.log"

    def _record(exc_type, exc, tb) -> None:
        try:
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.now():%Y-%m-%d %H:%M:%S}] 未捕获异常\n")
                traceback.print_exception(exc_type, exc, tb, file=f)
        except Exception:  # noqa: BLE001
            pass  # 连日志都写不进去就只能算了，别再抛新的异常

    def _notify(exc_type, exc, tb) -> None:
        _record(exc_type, exc, tb)
        try:
            messagebox.showerror(
                "程序出了点问题",
                f"{exc_type.__name__}: {exc}\n\n"
                "这次操作没有完成，但程序还开着，可以继续用。\n"
                f"详细堆栈已写入：\n{log_path}\n\n"
                "如果反复出现，把这个文件发给开发者。",
                parent=root,
            )
        except Exception:  # noqa: BLE001
            pass

    sys.excepthook = _notify
    root.report_callback_exception = _notify


def main() -> None:
    # 让 Windows 任务栏显示专属程序图标，而不是默认 pythonw.exe 的 Python 图标
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("WechatTutorFilter.DesktopApp.1")
    except Exception:
        pass
    root = tk.Tk()
    if not _acquire_single_instance() and "--allow-multi" not in sys.argv:
        root.withdraw()
        messagebox.showwarning(
            "程序已经在运行",
            "「微信家教筛选器」已经开着一个了。\n\n"
            "同时开两个会互相覆盖存档（单子会丢），所以这里挡住了。\n\n"
            "请到任务栏找一下已经打开的窗口；\n"
            "如果确实想同时开两个（比如两个微信号），\n"
            "可以用命令行加参数启动：\n"
            "    python app.py --allow-multi",
            parent=root,
        )
        root.destroy()
        return
    if not _app_dir_writable():
        # 放在 C:\Program Files 等受保护目录时，配置写不进去会直接闪退，这里给个明确提示
        root.withdraw()
        messagebox.showerror(
            "程序文件夹不可写",
            "程序所在的文件夹没有写入权限：\n"
            f"{APP_DIR}\n\n"
            "请把整个文件夹（含 _internal）解压到桌面、D 盘等可写位置，\n"
            "不要直接放在 C:\\Program Files 里运行。",
            parent=root,
        )
        root.destroy()
        return
    _install_crash_logger(root)
    TutorFilterApp(root)
    root.mainloop()


def _selftest_range() -> tuple[int, int, str]:
    """自检用：按界面里保存的读取范围算出 (days, cutoff, 可读文字)。"""
    try:
        days = int(getattr(FilterConfig.load(CONFIG_PATH), "msg_days", 30))
    except Exception:  # noqa: BLE001
        days = 30
    if days == _MSG_DAYS_TODAY:
        cutoff = int(
            datetime.now().replace(hour=0, minute=0, second=0, microsecond=0).timestamp()
        )
    elif days > 0:
        cutoff = int(time.time()) - days * 86400
    else:
        cutoff = 0
    if days == _MSG_DAYS_TODAY:
        text = "今天"
    elif days > 0:
        text = f"最近 {days} 天"
    else:
        text = "全部历史"
    return days, cutoff, text


def _selftest_log_path(name: str) -> Path | None:
    """自检日志落到程序目录；不可写时退到临时目录。"""
    p = APP_DIR / name
    try:
        p.write_text("", encoding="utf-8")
        return p
    except Exception:  # noqa: BLE001
        import tempfile

        p = Path(tempfile.gettempdir()) / f"微信家教筛选器-{name}"
        try:
            p.write_text("", encoding="utf-8")
            return p
        except Exception:  # noqa: BLE001
            return None


def _selftest_groups() -> int:
    """命令行自检：列出本机所有群 + 最近消息时间，写进 selftest-groups.log。

    用法：微信家教筛选器.exe --selftest-groups
    用于排查「明明每天都有新消息，工具却只看到几个月前的旧群」：
    日志里能看到每个群最近一条消息到底是哪天，以及有没有被手动选中。
    """
    log_path = _selftest_log_path("selftest-groups.log")
    if log_path is None:
        return 1
    lines: list[str] = []

    def _log(line: str) -> None:
        lines.append(str(line))

    _log(f"版本    = v{APP_VERSION}")
    _log(f"APP_DIR = {APP_DIR}")
    _log(f"frozen  = {getattr(sys, 'frozen', False)}")
    if _wechat_sync is None:
        _log("✗ wechat_sync 未能导入")
        log_path.write_text("\n".join(lines), encoding="utf-8")
        return 1

    days, cutoff, text = _selftest_range()
    _log(f"读取范围 = {text}" + (f"（{datetime.fromtimestamp(cutoff):%Y-%m-%d %H:%M} 之后）" if cutoff else ""))
    pinned = {g["id"] for g in _wechat_sync.pinned_groups()}
    _log(f"手动选群 = {len(pinned)} 个" if pinned else "手动选群 = 未使用（按群名关键词）")

    ok, data = _wechat_sync.list_groups(_log, days=days, cutoff_ts=cutoff)
    if not ok or not isinstance(data, list):
        _log(f"\nRESULT ok=False msg={data}")
        log_path.write_text("\n".join(lines), encoding="utf-8")
        return 1

    active = [g for g in data if g.get("count")]
    _log(f"\n共 {len(data)} 个群，其中 {len(active)} 个在所选范围内有消息\n")
    _log(f"{'群名':<34}{'最近消息':<18}{'条数':>7}  已选")
    for g in data:
        last = (
            datetime.fromtimestamp(g["last"]).strftime("%Y-%m-%d %H:%M")
            if g.get("last") else "—"
        )
        mark = "★" if g["id"] in pinned else ""
        _log(f"{(g.get('name') or g['id'])[:30]:<34}{last:<18}{g.get('count') or 0:>7}  {mark}")
    _log("\nRESULT ok=True")
    log_path.write_text("\n".join(lines), encoding="utf-8")
    return 0


def _selftest_refresh() -> int:
    """命令行自检：不启动界面，直接跑一次同步，把过程写进 selftest.log。

    用法：微信家教筛选器.exe --selftest-refresh
    用于在别人的电脑上确认「刷新快照」到底卡在哪一步。
    """
    log_path = APP_DIR / "selftest.log"
    try:
        log_path.write_text("", encoding="utf-8")
    except Exception:  # noqa: BLE001
        # 程序目录不可写时退到临时目录，保证自检还能留下证据
        import tempfile

        log_path = Path(tempfile.gettempdir()) / "微信家教筛选器-selftest.log"
        try:
            log_path.write_text("", encoding="utf-8")
        except Exception:  # noqa: BLE001
            return 1

    def _log(line: str) -> None:
        try:
            with log_path.open("a", encoding="utf-8") as f:
                f.write(line + "\n")
        except Exception:  # noqa: BLE001
            pass

    _log(f"版本    = v{APP_VERSION}")
    _log(f"APP_DIR = {APP_DIR}")
    _log(f"frozen  = {getattr(sys, 'frozen', False)}")
    if _wechat_sync is None:
        _log("✗ wechat_sync 未能导入")
        return 1
    _log(f"scripts_dir = {_wechat_sync.scripts_dir()}")
    _log(f"data_dir    = {_wechat_sync.data_dir()}")
    # 自检也按界面里保存的读取范围来，方便排查「为什么只导出了几条」
    _days, _cutoff, _range_text = _selftest_range()
    _log(
        f"读取范围    = {_range_text}"
        + (f"（{datetime.fromtimestamp(_cutoff):%Y-%m-%d %H:%M} 之后）" if _cutoff else "")
    )
    _pinned = [g["id"] for g in _wechat_sync.pinned_groups()]
    if _pinned:
        _log(f"手动选群    = {len(_pinned)} 个")
    ok, msg = _wechat_sync.refresh(_log, days=_days, cutoff_ts=_cutoff, group_ids=_pinned)
    _log(f"\nRESULT ok={ok} msg={msg}")
    return 0 if ok else 1


def _selftest_watch() -> int:
    """命令行自检：模拟一轮蹲单，验证「只读新增 → 拆单 → 筛选」整条链路。

    用法：微信家教筛选器.exe --selftest-watch
    不启动界面，结果写进 selftest-watch.log，方便在别人的电脑上确认蹲单能不能用。
    """
    log_path = APP_DIR / "selftest-watch.log"
    try:
        log_path.write_text("", encoding="utf-8")
    except Exception:  # noqa: BLE001
        import tempfile

        log_path = Path(tempfile.gettempdir()) / "微信家教筛选器-selftest-watch.log"
        try:
            log_path.write_text("", encoding="utf-8")
        except Exception:  # noqa: BLE001
            return 1

    def _log(line: str) -> None:
        try:
            with log_path.open("a", encoding="utf-8") as f:
                f.write(str(line) + "\n")
        except Exception:  # noqa: BLE001
            pass

    _log(f"版本 = v{APP_VERSION}")
    if _wechat_sync is None:
        _log("✗ wechat_sync 未能导入")
        return 1

    lookback = int(os.environ.get("WX_WATCH_LOOKBACK", "600").strip() or "600")
    cutoff = int(time.time()) - lookback
    _log(
        f"模拟一轮蹲单：只读 {datetime.fromtimestamp(cutoff):%Y-%m-%d %H:%M:%S} 之后的消息"
        f"（回看 {lookback // 60} 分钟）"
    )
    t0 = time.time()
    pinned = [g["id"] for g in _wechat_sync.pinned_groups()]
    _log(f"蹲的群 = {len(pinned) if pinned else '按关键词自动匹配'}")
    ok, msg = _wechat_sync.refresh(_log, days=0, cutoff_ts=cutoff, group_ids=pinned)
    cost = time.time() - t0
    _log(f"\n解密导出：ok={ok} 耗时 {cost:.1f} 秒")
    if not ok:
        _log(f"✗ 失败原因：{str(msg)[:200]}")
        return 1

    snap = None
    for p in _snapshot_candidates():
        if p.exists():
            snap = p
            break
    if snap is None:
        _log("✗ 找不到 messages.js 快照")
        return 1

    try:
        raw = snap.read_text(encoding="utf-8")
        idx = raw.index("{", raw.index("WX_DATA"))
        data, _ = json.JSONDecoder().raw_decode(raw, idx)
    except Exception as exc:  # noqa: BLE001
        _log(f"✗ 快照解析失败：{exc}")
        return 1

    sessions = data.get("sessions", [])
    total = 0
    times: List[int] = []
    for sess in sessions:
        for item in sess.get("msgs", []):
            total += 1
            try:
                times.append(int(item[0]))
            except (TypeError, ValueError, IndexError):
                pass
    _log(f"快照内容：{len(sessions)} 个群 / {total} 条消息")
    if times:
        _log(
            f"时间范围：{datetime.fromtimestamp(min(times)):%m-%d %H:%M} "
            f"~ {datetime.fromtimestamp(max(times)):%m-%d %H:%M}"
        )

    try:
        cfg = FilterConfig.load(APP_DIR / "config.json")
    except Exception:  # noqa: BLE001
        cfg = FilterConfig()

    parsed = hit = miss = 0
    hit_samples: List[str] = []
    for sess in sessions:
        gname = sess.get("name") or "未知群"
        for item in sess.get("msgs", []):
            text = item[2] if len(item) > 2 else ""
            try:
                orders = split_and_parse_orders(str(text), source_group=gname)
            except Exception:  # noqa: BLE001
                continue
            for o in orders:
                parsed += 1
                ok_o, notes = evaluate_order(o, cfg)
                if ok_o:
                    hit += 1
                    if len(hit_samples) < 8:
                        hit_samples.append(
                            f"  ✓ {o.subject_raw[:18]} | {o.rate_display} | "
                            f"{(o.address_raw or '')[:16]} | {gname[:12]}"
                        )
                else:
                    miss += 1

    _log(f"\n拆出单子 {parsed} 个 → 符合条件 {hit} 个 / 不符合 {miss} 个")
    if hit_samples:
        _log("命中的前几条：")
        for s in hit_samples:
            _log(s)
    _log(f"\nRESULT ok=1 单子={parsed} 命中={hit} 未命中={miss} 耗时={cost:.1f}s")
    return 0


if __name__ == "__main__":
    if "--selftest-refresh" in sys.argv:
        sys.exit(_selftest_refresh())
    if "--selftest-watch" in sys.argv:
        sys.exit(_selftest_watch())
    if "--selftest-groups" in sys.argv:
        sys.exit(_selftest_groups())
    main()
