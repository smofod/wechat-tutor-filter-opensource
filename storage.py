# -*- coding: utf-8 -*-
"""
家教单子本地持久化存储模块（orders_store.json）。
负责：
1. 自动保存已命中的单子，关闭窗口重开后不丢失；
2. 持久化保存已扫描过的单子去重键（含编号去重 + 文本指纹去重），二次扫描自动跳过重复单；
3. 永久保存用户「⭐ 收藏」的意向单子（清空普通扫描列表时不会影响收藏夹）。
"""

from __future__ import annotations

import difflib
import functools
import json
import re
import shutil
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Set, Tuple

from parser import TutorOrder, extract_order_id_from_text


NUMERIC_ORDER_ID_RE = re.compile(r"^(?:no\.?|编号[:：]?)\s*(\d+)$", re.I)
PUNCT_SPACE_RE = re.compile(r"[\s,，。、；;：:！？!?\-—~～（）()「」【】〖〗〔〕\[\]·]+")


def _norm_field(text: str) -> str:
    return PUNCT_SPACE_RE.sub("", (text or "").strip()).lower()


def _sim(a: str, b: str, min_ratio: float = 0.65) -> float:
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    la, lb = len(a), len(b)
    # 数学上界剪枝：若 2*min(la,lb)/(la+lb) < min_ratio，SequenceMatcher 绝不可能达到 min_ratio
    if (2.0 * (la if la < lb else lb)) / (la + lb) < min_ratio:
        return 0.0
    sm = difflib.SequenceMatcher(None, a, b)
    if sm.real_quick_ratio() < min_ratio or sm.quick_ratio() < min_ratio:
        return 0.0
    return sm.ratio()


def precompute_order_norm(order: TutorOrder) -> Tuple[str, str, str, str, str, str]:
    """预计算单子去重特征元组 (dedup_key, raw_norm, addr_norm, subj_norm, req_norm, rate_norm)，避免重复跑正则。"""
    return (
        make_dedup_key(order),
        _norm_field(order.raw_text),
        _norm_field(order.address_raw),
        _norm_field(order.subject_raw),
        _norm_field(order.requirement_raw),
        _norm_field(order.rate_display),
    )


def is_similar_norm(
    a: Tuple[str, str, str, str, str, str],
    b: Tuple[str, str, str, str, str, str],
) -> bool:
    """基于预计算特征元组高速判断两条单子是否重复（零重复正则开销）。"""
    key_a, raw_a, addr_a, subj_a, req_a, rate_a = a
    key_b, raw_b, addr_b, subj_b, req_b, rate_b = b
    if key_a == key_b:
        return True

    # 1. 全文高度相似
    if raw_a and raw_b and _sim(raw_a, raw_b, 0.80) >= 0.80:
        return True

    # 2. 核心字段相似：地点相似 + 科目相似 + (时薪相同 或 要求相似)
    addr_sim = _sim(addr_a, addr_b, 0.72)
    if addr_sim < 0.72:
        return False
    same_rate = bool(rate_a and rate_b and rate_a == rate_b)
    subj_sim = _sim(subj_a, subj_b, 0.68)
    if subj_sim >= 0.68:
        if same_rate or _sim(req_a, req_b, 0.68) >= 0.68:
            return True

    # 3. 地点几乎完全相同 + 时薪相同 + 要求高度相似
    if addr_sim >= 0.85 and same_rate and _sim(req_a, req_b, 0.75) >= 0.75:
        return True

    return False


def is_similar_order(a: TutorOrder, b: TutorOrder) -> bool:
    """
    判断两条单子是否为群里重复转发的同一单（即使换了编号或多了几个标点/字）：
    综合比对 地址 + 科目 + 时薪/要求 的相似度。
    """
    return is_similar_norm(precompute_order_norm(a), precompute_order_norm(b))


_GENERIC_ENUM_ID_RE = re.compile(r"^(?:\d{1,2}[、.．)）]?|[①②③④⑤⑥⑦⑧⑨⑩]|单#\d+|单条消息|无编号)$")


@functools.lru_cache(maxsize=8192)
def _make_dedup_key_cached(oid: str, fingerprint: str, raw_head: str) -> str:
    if not oid or _GENERIC_ENUM_ID_RE.match(oid):
        oid = extract_order_id_from_text(raw_head)
    if oid and not _GENERIC_ENUM_ID_RE.match(oid):
        m = NUMERIC_ORDER_ID_RE.match(oid)
        if m:
            return f"id:{m.group(1)}"
        norm_id = re.sub(r"[\s\-_]+", "", oid).upper()
        if len(norm_id) >= 3:
            return f"id:{norm_id}"
    return f"fp:{fingerprint}"


def make_dedup_key(order: TutorOrder) -> str:
    """
    生成跨群稳健去重键（带 LRU 缓存，大幅加速排序、收藏/已投递查询与批量导入）：
    - 若能提取到真实单号（如 No.644 / YS9125 / GZ4580 / 广州26111801 / 260786 / 8420），
      统一归一化为 id:<UPPER_ID> 实现跨群同单号自动去重；
    - 否则按归一化文本指纹去重。
    """
    return _make_dedup_key_cached(
        (order.order_id or "").strip(),
        order.fingerprint or "",
        (order.raw_text or "")[:240],
    )


def _order_to_dict(order: TutorOrder, notes: List[str]) -> dict:
    d = asdict(order)
    d["_notes"] = list(notes)
    return d


def _dict_to_order(d: dict) -> Tuple[TutorOrder, List[str]]:
    notes = list(d.get("_notes", []))
    valid_fields = set(TutorOrder.__dataclass_fields__.keys())
    clean = {k: v for k, v in d.items() if k in valid_fields}
    return TutorOrder(**clean), notes


class OrderStore:
    def __init__(self, path: Path) -> None:
        self.path = path
        self.matched: Dict[str, Tuple[TutorOrder, List[str]]] = {}  # dedup_key -> (order, notes)
        self.favorites: Dict[str, Tuple[TutorOrder, List[str]]] = {}  # dedup_key -> (order, notes)
        self.seen_keys: Set[str] = set()
        self.applied_keys: Set[str] = set()  # 已投递/已联系的单子去重键
        self.pushed_keys: Set[str] = set()   # 已推送到企业微信手机端的单子去重键（防重复轰炸）
        # 「清空列表」的时刻：蹲单只读这个时间之后的消息，避免刚清空的单子又被塞回来。
        # 持久化保存，重启后依然有效。
        self.history_floor_ts: float = 0.0
        self.scan_sessions: List[dict] = []  # 每次扫描的存档记录
        # 被「清空列表 / 删除单子 / 清理过期单」移出主列表、但仍被导入记录引用的单子。
        # 导入记录默认只存去重键（一次上千条，全存会把文件撑到几十 MB），
        # 键对应的单子一旦离开主列表，记录就会变成空壳——所以移出前按需转存到这里。
        self.archive_orders: Dict[str, dict] = {}
        # 加载异常信息：非空表示数据文件有问题，UI 应提示用户
        self.load_error: str = ""
        # 原文件无法改名保留时置 True，此时禁止保存，避免用空数据覆盖坏文件
        self.readonly: bool = False

    def load(self, daily_backup: bool = True) -> None:
        if not self.path.exists():
            return
        try:
            text = self.path.read_text(encoding="utf-8")
            data = json.loads(text)
            if not isinstance(data, dict):
                raise ValueError("顶层不是 JSON 对象")
        except Exception as exc:  # noqa: BLE001
            # 关键：绝不静默丢弃。把坏文件原样改名保留，绝不用空数据覆盖它。
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
            bad = self.path.with_name(f"{self.path.stem}.corrupt-{stamp}{self.path.suffix}")
            try:
                self.path.replace(bad)
                self.load_error = (
                    f"数据文件无法解析，已原样另存为：\n{bad.name}\n\n"
                    f"原因：{exc}\n\n"
                    "当前以空数据启动，原文件内容未被覆盖。\n"
                    "如需恢复，请把上面的文件改回 orders_store.json 后重启程序。"
                )
            except Exception as exc2:  # noqa: BLE001
                self.readonly = True
                self.load_error = (
                    f"数据文件无法解析（{exc}），且改名备份失败（{exc2}）。\n\n"
                    "为避免覆盖原文件，本次运行已禁止写入。\n"
                    "请先手动备份 orders_store.json，再删除它后重启程序。"
                )
            return

        self.seen_keys = set(data.get("seen_keys", []))
        self.applied_keys = set(data.get("applied_keys", []))
        self.pushed_keys = set(data.get("pushed_keys", []))
        try:
            self.history_floor_ts = float(data.get("history_floor_ts", 0) or 0)
        except (TypeError, ValueError):
            self.history_floor_ts = 0.0

        self.matched.clear()
        for item in data.get("matched", []):
            try:
                order, notes = _dict_to_order(item)
                key = make_dedup_key(order)
                self.matched[key] = (order, notes)
                self.seen_keys.add(key)
            except Exception:
                continue

        self.favorites.clear()
        for item in data.get("favorites", []):
            try:
                order, notes = _dict_to_order(item)
                key = make_dedup_key(order)
                self.favorites[key] = (order, notes)
            except Exception:
                continue

        self.scan_sessions = list(data.get("scan_sessions", []))
        self.archive_orders = dict(data.get("archive_orders") or {})

        if daily_backup:
            self._daily_backup()

    def _daily_backup(self) -> None:
        """每天首次加载成功后留一份备份（只保留最近 3 份）。

        放在 load 而不是 save：save 在导入时会被调用上百次，
        每次都复制 7 MB 文件会明显拖慢速度。
        """
        try:
            if not self.path.exists():
                return
            today = datetime.now().strftime("%Y%m%d")
            target = self.path.with_name(f"{self.path.stem}.backup-{today}{self.path.suffix}")
            if target.exists():
                return
            shutil.copy2(self.path, target)
            # 只清理本格式（orders_store.backup-YYYYMMDD.json）的旧备份
            pat = re.compile(
                rf"^{re.escape(self.path.stem)}\.backup-\d{{8}}{re.escape(self.path.suffix)}$"
            )
            olds = sorted(p for p in self.path.parent.iterdir() if pat.match(p.name))
            for old in olds[:-3]:
                try:
                    old.unlink()
                except Exception:  # noqa: BLE001
                    pass
        except Exception:  # noqa: BLE001
            pass  # 备份失败不影响主流程

    def save(self) -> None:
        if self.readonly:
            return
        payload = {
            "seen_keys": sorted(self.seen_keys),
            "applied_keys": sorted(self.applied_keys),
            "pushed_keys": sorted(self.pushed_keys),
            "history_floor_ts": float(self.history_floor_ts or 0),
            "matched": [_order_to_dict(o, n) for o, n in self.matched.values()],
            "favorites": [_order_to_dict(o, n) for o, n in self.favorites.values()],
            "scan_sessions": self.scan_sessions,
            "archive_orders": self.archive_orders,
        }
        tmp_path = self.path.with_suffix(".tmp")
        # 使用紧凑 JSON（去掉缩进空格），减小约 30% 文件体积并加快约 2 倍读写速度
        tmp_path.write_text(
            json.dumps(payload, ensure_ascii=False, separators=(",", ":")),
            encoding="utf-8",
        )
        tmp_path.replace(self.path)

    def add_scan_session(
        self,
        pages_scanned: int,
        duration_str: str,
        matched_items: List[Tuple[TutorOrder, List[str]]],
        kind: str = "import",
    ) -> dict:
        """保存一次完整扫描的存档记录（仅存去重键引用避免整单全文重复占用内存和磁盘，最多保留最近 30 次）。

        kind："import" = 手动导入/刷新快照的记录；"watch" = 蹲单记录（点「💾 保存蹲单记录」时生成）。
        """
        next_no = (max((int(s.get("session_no", 0)) for s in self.scan_sessions), default=0)) + 1
        session = {
            "session_no": next_no,
            "finished_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "pages_scanned": int(pages_scanned),
            "duration_str": duration_str,
            "matched_count": len(matched_items),
            "order_keys": [make_dedup_key(o) for o, _ in matched_items],
            "kind": str(kind or "import"),
        }
        self.scan_sessions.append(session)
        if kind == "watch":
            # 蹲单记录自带一份单子快照：以后清空列表 / 清理旧单，这条记录里的单子也不会跟着消失。
            # 导入记录仍只存去重键引用（一次可能上千条，全存会把文件撑大）。
            session["orders"] = [_order_to_dict(o, n) for o, n in matched_items]
        if len(self.scan_sessions) > 30:
            self.scan_sessions = self.scan_sessions[-30:]
            self._prune_archive()
        self.save()
        return session

    def get_session_orders(self, session: dict) -> List[Tuple[TutorOrder, List[str]]]:
        res: List[Tuple[TutorOrder, List[str]]] = []
        # 蹲单记录：自带快照，直接用（主列表清空了也还能看）
        embedded = session.get("orders")
        if embedded:
            for item in embedded:
                try:
                    res.append(_dict_to_order(item))
                except Exception:
                    continue
            return res
        # 优先按新版轻量键引用从 matched/favorites 还原，避免重复占内存
        if "order_keys" in session:
            for k in session.get("order_keys", []):
                pair = self.matched.get(k) or self.favorites.get(k)
                if pair is None:
                    # 单子已经不在主列表里（清空 / 删除 / 清理过期单），
                    # 但导入记录还引用着它：从存档副本还原，记录才不会变成空壳。
                    raw = self.archive_orders.get(k)
                    if raw:
                        try:
                            pair = _dict_to_order(raw)
                        except Exception:
                            pair = None
                if pair is not None:
                    res.append(pair)
            return res
        return res

    # 存档副本上限：每条约 1 KB，4000 条约 4 MB。
    # 超了就从最老的那次导入开始丢，保证文件不会被撑到几十 MB 拖慢保存。
    _ARCHIVE_MAX = 4000

    def _referenced_keys(self) -> Set[str]:
        """仍被导入记录引用、且记录本身没带快照的单子去重键。"""
        keys: Set[str] = set()
        for s in self.scan_sessions:
            if s.get("orders"):
                continue
            keys.update(s.get("order_keys") or [])
        return keys

    def _archive_before_drop(self, keys) -> None:
        """单子即将离开主列表：只要还有导入记录引用它，先留一份存档副本。"""
        if not keys:
            return
        refs = self._referenced_keys()
        for k in keys:
            if k in refs and k not in self.archive_orders:
                pair = self.matched.get(k)
                if pair is not None:
                    self.archive_orders[k] = _order_to_dict(pair[0], pair[1])

    def _prune_archive(self) -> None:
        """丢掉已经没有记录引用的存档副本，并给总量封顶。"""
        refs = self._referenced_keys()
        for k in list(self.archive_orders):
            if k not in refs:
                self.archive_orders.pop(k, None)
        if len(self.archive_orders) <= self._ARCHIVE_MAX:
            return
        newest: Dict[str, int] = {}
        for s in self.scan_sessions:
            no = int(s.get("session_no", 0))
            for k in s.get("order_keys") or []:
                if k in self.archive_orders and no > newest.get(k, 0):
                    newest[k] = no
        for k, _no in sorted(newest.items(), key=lambda kv: kv[1]):
            if len(self.archive_orders) <= self._ARCHIVE_MAX:
                break
            self.archive_orders.pop(k, None)

    def delete_scan_session(self, session_no: int) -> None:
        self.scan_sessions = [s for s in self.scan_sessions if int(s.get("session_no", -1)) != session_no]
        self._prune_archive()
        self.save()

    def delete_scan_sessions(self, session_nos: Set[int]) -> None:
        self.scan_sessions = [s for s in self.scan_sessions if int(s.get("session_no", -1)) not in session_nos]
        self._prune_archive()
        self.save()

    def clear_all_scan_sessions(self) -> None:
        self.scan_sessions.clear()
        self.archive_orders.clear()
        self.save()

    def delete_zero_matched_sessions(self) -> int:
        before = len(self.scan_sessions)
        self.scan_sessions = [s for s in self.scan_sessions if int(s.get("matched_count", 0)) > 0]
        removed = before - len(self.scan_sessions)
        if removed > 0:
            self._prune_archive()
            self.save()
        return removed

    def has_seen(self, order: TutorOrder) -> bool:
        key = make_dedup_key(order)
        if key in self.seen_keys or f"fp:{order.fingerprint}" in self.seen_keys or order.fingerprint in self.seen_keys:
            return True
        # 内容相似度去重：与已命中的单子比对地点/科目/时薪/要求，防止群里换编号重复发同一单
        for existing_order, _ in self.matched.values():
            if is_similar_order(order, existing_order):
                return True
        return False

    def mark_seen(self, order: TutorOrder) -> str:
        key = make_dedup_key(order)
        self.seen_keys.add(key)
        self.seen_keys.add(f"fp:{order.fingerprint}")
        return key

    def add_matched(self, order: TutorOrder, notes: List[str], save: bool = True) -> str:
        """把单子加进看板。

        save=False 用于「批量导入」：一次导入可能命中几十条，每条都全量
        序列化整个存档的话，7000 条数据下每次 50ms，20 条就是 1 秒白等。
        批量场景请在循环里传 False，循环结束后自己调一次 save()。
        """
        key = self.mark_seen(order)
        self.matched[key] = (order, list(notes))
        if save:
            self.save()
        return key

    def is_favorite(self, order: TutorOrder) -> bool:
        return make_dedup_key(order) in self.favorites

    def iter_archive_orders(self) -> List[TutorOrder]:
        """存档池里的单子（只给筛选下拉统计用，不参与看板展示）。

        看板清空后，年级/科目/时薪这些下拉如果只统计看板，就会变成空的、
        连选都没法选；存档池里还留着这些单子，用它们把选项补齐。
        """
        out: List[TutorOrder] = []
        for raw in self.archive_orders.values():
            try:
                out.append(_dict_to_order(raw)[0])
            except Exception:  # noqa: BLE001
                continue
        return out

    def toggle_favorite(self, order: TutorOrder, notes: List[str]) -> bool:
        """切换收藏状态，返回切换后是否已收藏。"""
        key = make_dedup_key(order)
        if key in self.favorites:
            del self.favorites[key]
            self.save()
            return False
        self.favorites[key] = (order, list(notes))
        self.save()
        return True

    def remove_favorite(self, key: str) -> None:
        if key in self.favorites:
            del self.favorites[key]
            self.save()

    def is_applied(self, order: TutorOrder) -> bool:
        return make_dedup_key(order) in self.applied_keys

    def toggle_applied(self, order: TutorOrder) -> bool:
        """切换「已投递/已联系」状态，返回切换后是否已投递。"""
        key = make_dedup_key(order)
        if key in self.applied_keys:
            self.applied_keys.remove(key)
            self.save()
            return False
        self.applied_keys.add(key)
        self.save()
        return True

    def is_pushed(self, order: TutorOrder) -> bool:
        return make_dedup_key(order) in self.pushed_keys

    def mark_pushed(self, orders: List[TutorOrder]) -> None:
        changed = False
        for o in orders:
            k = make_dedup_key(o)
            if k not in self.pushed_keys:
                self.pushed_keys.add(k)
                changed = True
        if changed:
            self.save()

    def remove_matched_keys(self, keys: Set[str]) -> int:
        """批量从普通列表删除指定去重键（自动保留收藏夹中的单子），返回实际删除数量。"""
        removed = 0
        targets = [k for k in keys if k in self.matched and k not in self.favorites]
        # 先转存，再删：否则导入记录里引用的单子会跟着消失
        self._archive_before_drop(targets)
        for k in targets:
            del self.matched[k]
            removed += 1
        if removed > 0:
            self.save()
        return removed

    def remove_matched_key(self, key: str) -> bool:
        """从普通列表删掉一条（收藏夹里的那份不受影响），返回是否真的删了。"""
        if key not in self.matched:
            return False
        self._archive_before_drop([key])
        del self.matched[key]
        self.save()
        return True

    def replace_matched(self, new_map: Dict[str, Tuple[TutorOrder, List[str]]]) -> None:
        """整表替换（一键去重 / 启动时重新拆单）。

        被换掉的那些单子如果还被导入记录引用，先转存一份，否则记录会跟着变空。
        """
        self._archive_before_drop([k for k in self.matched if k not in new_map])
        self.matched = new_map
        self._prune_archive()
        self.save()

    def clear_matched(self, clear_seen_history: bool = False, floor_ts: float | None = None) -> None:
        """清空普通扫描列表（绝不影响收藏夹）。

        floor_ts：把「这一刻」记成历史分界线。蹲单只会读这之后的消息，
        所以刚清空的单子不会在下一轮被重新读进来（哪怕去重记忆也清空了）。
        """
        # 清空前把导入记录还引用着的单子转成存档副本，否则记录会变成空壳
        self._archive_before_drop(list(self.matched.keys()))
        self.matched.clear()
        if floor_ts is not None:
            self.history_floor_ts = float(floor_ts)
        if clear_seen_history:
            self.seen_keys.clear()
            for k in self.favorites:
                self.seen_keys.add(k)
        self._prune_archive()
        self.save()
