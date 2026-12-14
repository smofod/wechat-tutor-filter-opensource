# -*- coding: utf-8 -*-
"""
家教单子本地规则筛选引擎与配置持久化。
支持：学段预设（如“初中及以下”）、科目关键词、地区筛选（内置广州番禺/天河/海珠常见地铁与商圈映射）、
排除地区、老师性别要求匹配、最低时薪筛选、屏蔽词/必含词。
"""

from __future__ import annotations

import functools
import json
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Dict, List, Tuple

from cities_data import (
    CITY_DISTRICTS,
    CITY_DISTRICT_ALIASES,
    get_city_districts,
    get_district_stem,
)
from parser import TutorOrder, strip_situation_field


# 广州常见行政区 -> 常用地标/商圈/地铁站/大型社区别名（方便识别没写行政区名的单子）
GZ_DISTRICT_ALIASES: Dict[str, List[str]] = {
    "番禺": [
        "番禺", "市桥", "番禺广场", "大学城", "洛溪", "洛浦", "厦滘", "大石", "南村",
        "万博", "汉溪", "长隆", "祈福", "奥林匹克花园", "奥园", "华南碧桂园", "华碧",
        "锦绣香江", "雅居乐", "剑桥郡", "亚运城", "石碁", "石楼", "化龙", "钟村",
        "沙湾", "南浦", "丽江花园", "广州南站", "金山谷", "星河湾",
    ],
    "天河": [
        "天河", "珠江新城", "猎德", "冼村", "潭村", "员村", "科韵路", "车陂", "东圃",
        "棠下", "棠东", "骏景", "体育西", "体育中心", "林和", "广州东站", "石牌",
        "岗顶", "五山", "华景", "天河公园", "金融城", "黄村", "奥体",
        "智慧城", "龙洞", "岑村", "燕塘", "天平架", "沙河", "沙太", "元岗",
        "粤垦", "兴华", "梅花园", "汇景新城", "美林海岸", "中海康城", "天润路",
    ],
    "海珠": [
        "海珠", "客村", "赤岗", "磨碟沙", "琶洲", "万胜围", "新港", "鹭江",
        "晓港", "昌岗", "江南西", "江南大道", "宝岗", "沙园", "凤凰新村", "同福",
        "滨江", "海幢", "南华西", "东晓南", "瑞宝", "南洲", "沥滘", "上涌",
        "龙潭", "官洲", "工业大道", "江泰路", "燕岗", "南石头", "石溪", "纸厂",
        "广纸", "保利天悦", "罗马家园", "光大花园", "金碧花园", "逸景翠园",
    ],
}

# 广州其他行政区（若地址中明确写了这些区名，则不应误判为番禺/天河/海珠）
OTHER_GZ_DISTRICTS: List[str] = [
    "越秀", "荔湾", "白云", "黄埔", "南沙", "花都", "增城", "从化",
]

# 学段关键词配置
HIGH_SCHOOL_AND_ABOVE_KEYWORDS: Tuple[str, ...] = (
    "高一", "高二", "高三", "高中", "高考", "高复", "复读",
    "大学", "本科", "考研", "成人", "专升本", "四级", "六级",
    "十年级", "十一年级", "十二年级", "10年级", "11年级", "12年级",
    "G10", "G11", "G12",
)

MIDDLE_SCHOOL_KEYWORDS: Tuple[str, ...] = (
    "初一", "初二", "初三", "初中", "中考", "七年级", "八年级", "九年级",
    "7年级", "8年级", "9年级", "新初一", "新初二", "新初三", "小升初",
    "G7", "G8", "G9",
)

PRIMARY_AND_BELOW_KEYWORDS: Tuple[str, ...] = (
    "一年级", "二年级", "三年级", "四年级", "五年级", "六年级",
    "1年级", "2年级", "3年级", "4年级", "5年级", "6年级",
    "小学", "幼小衔接", "幼儿园", "学前", "学龄前", "大班", "中班", "小班",
    "宝宝", "启蒙", "G1", "G2", "G3", "G4", "G5", "G6",
)

AGE_BELOW_MIDDLE_RE = re.compile(r"([2-9]|1[0-5])\s*岁")


GRADE_STAGE_OPTIONS: List[str] = [
    "不限",
    "初中及以下",
    "小学及以下",
    "仅初中",
    "仅高中",
]


@dataclass
class FilterConfig:
    target_groups: List[str] = field(default_factory=lambda: ["家教"])
    grade_stage: str = "初中及以下"
    custom_grades: List[str] = field(default_factory=list)
    subjects: List[str] = field(default_factory=list)  # 可选：语文/数学/英语/其他科目；空表示不限
    locations: List[str] = field(default_factory=lambda: ["番禺", "天河", "海珠"])
    highlight_keywords: List[str] = field(default_factory=list)
    highlight_weights: Dict[str, int] = field(default_factory=dict)  # 关键词 -> 权重(1~10，默认5)
    exclude_locations: List[str] = field(default_factory=list)
    enable_gz_area_alias: bool = True
    my_gender: str = "不限"  # "不限" | "男" | "女"
    min_hourly_rate: float = 0.0
    include_unknown_rate: bool = True
    exclude_keywords: List[str] = field(default_factory=list)
    preset_highlight_words: List[str] = field(default_factory=lambda: ["地铁", "急单", "长期"])
    preset_exclude_words: List[str] = field(
        default_factory=lambda: [
            "专职老师", "在职老师", "985", "211", "92", "双一流",
            "研究生", "硕士", "住家", "陪玩", "机构", "全职",
        ]
    )
    must_keywords: List[str] = field(default_factory=list)
    poll_interval_sec: float = 3.0
    watch_interval_sec: int = 0  # 蹲单轮询间隔：0=智能(高峰10-12/14-17点15秒，其余30秒)；>0=固定秒数
    custom_watch_intervals: List[int] = field(default_factory=list)  # 用户自定义过的蹲单间隔秒数（可删除）
    auto_scan_history: bool = False
    history_pages: int = 10  # 每次扫描历史单子的目标条数（每群 N 条）
    history_scan_mode: str = "count"  # "count" | "today" | "3days" | "7days"
    msg_days: int = 30  # 只读取最近 N 天的群消息（0 = 全部历史）
    custom_msg_days: List[int] = field(default_factory=list)  # 用户自定义过的天数（可删除）
    background_history_scroll: bool = True
    enable_toast: bool = True
    enable_sound: bool = True
    enable_clipboard_watch: bool = False
    # 企业微信群机器人（Webhook）手机推送配置
    wecom_enabled: bool = False
    wecom_webhook: str = ""
    wecom_push_mode: str = "filtered"  # "filtered" | "highlight" | "all"
    wecom_merge_threshold: int = 0     # 0=一单一发完整原文（默认）；>0 时单次超过该条数合并为 1 条摘要
    guide_dismissed: bool = False      # 是否已关闭“启动自动显示快速上手指南”
    theme_mode: str = "dark"  # "light" | "dark"
    selected_city: str = "广州"  # 当前城市（决定行政区识别与行政区筛选下拉项）
    # 历史上出现过的来源群名（永久记忆）：即使清空列表、清空存档，来源群下拉照样能选
    known_source_groups: List[str] = field(default_factory=list)
    # 群名 -> 最后一次在单子里出现的日期（YYYY-MM-DD），用于「30 天没出现就自动清理」
    group_last_seen: Dict[str, str] = field(default_factory=dict)
    # 上次启动日期，清理基准用它而不是「今天」，避免长期不开机导致群名被误删
    last_run_date: str = ""
    # 一键保存的默认方案（下次启动自动恢复多选筛选、时间与排序组合）
    saved_view_groups: List[str] = field(default_factory=list)
    saved_view_districts: List[str] = field(default_factory=list)
    saved_view_subjects: List[str] = field(default_factory=list)
    saved_view_grades: List[str] = field(default_factory=list)
    saved_view_rates: List[str] = field(default_factory=list)
    saved_view_days: str = ""
    saved_sort_factors: List[List] = field(default_factory=list)
    active_scheme: str = "方案一"
    scheme_order: List[str] = field(default_factory=lambda: ["方案一", "方案二", "方案三", "方案四", "方案五"])
    schemes: Dict[str, dict] = field(default_factory=dict)
    # AI 智能识图与筛选配置
    enable_ai: bool = False
    ai_provider: str = "DeepSeek (官方 API：OCR+AI纠错筛选)"
    ai_base_url: str = "https://api.deepseek.com"
    ai_model: str = "deepseek-chat"
    ai_api_key: str = ""
    ai_custom_prompt: str = (
        "我是男大学生，只接广州番禺区、海珠区、天河区的家教单（越秀、荔湾、白云、黄埔、南沙、花都、增城、从化、佛山等其他地区全部不要）；"
        "学生学段必须是初中及以下（小学、初中、幼儿都可以，高中、高考、大学、成人不要）；"
        "科目不限，时薪不限；任何要求女老师、女大学生、女生、限女的单子全部不要（学生是女生但老师男女不限的可以）。"
    )

    def save(self, path: Path) -> None:
        path.write_text(
            json.dumps(asdict(self), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    @classmethod
    def load(cls, path: Path) -> "FilterConfig":
        if not path.exists():
            cfg = cls()
            cfg.save(path)
            return cfg
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            valid_keys = {f.name for f in cls.__dataclass_fields__.values()}
            filtered = {k: v for k, v in data.items() if k in valid_keys}
            return cls(**filtered)
        except Exception:
            return cls()


def parse_keyword_string(raw: str) -> List[str]:
    """将逗号/顿号/分号/空格分隔的关键词字符串解析为列表。"""
    if not raw:
        return []
    parts = re.split(r"[,，、;；\n]+", raw)
    return [p.strip() for p in parts if p.strip()]


def _match_grade_stage(stage: str, subject_text: str, full_text: str) -> Tuple[bool, str]:
    if not stage or stage == "不限":
        return True, ""

    target = subject_text if subject_text else full_text
    target_upper = target.upper()

    has_high = any(k.upper() in target_upper for k in HIGH_SCHOOL_AND_ABOVE_KEYWORDS)
    has_middle = any(k.upper() in target_upper for k in MIDDLE_SCHOOL_KEYWORDS)
    has_primary = any(k.upper() in target_upper for k in PRIMARY_AND_BELOW_KEYWORDS) or bool(
        AGE_BELOW_MIDDLE_RE.search(target)
    )

    if stage == "初中及以下":
        if has_high and not (has_middle or has_primary):
            return False, "学段不符（高中及以上）"
        if has_middle or has_primary:
            return True, ""
        # 如果没写明确高中词，检查全文是否出现高中/高考
        if any(k.upper() in full_text.upper() for k in HIGH_SCHOOL_AND_ABOVE_KEYWORDS):
            return False, "学段不符（高中及以上）"
        return False, "未识别到初中及以下学段信息"

    if stage == "小学及以下":
        if has_primary and not has_high and not has_middle:
            return True, ""
        return False, "学段不符（非小学及以下）"

    if stage == "仅初中":
        if has_middle:
            return True, ""
        return False, "学段不符（非初中）"

    if stage == "仅高中":
        if has_high:
            return True, ""
        return False, "学段不符（非高中）"

    return True, ""


def _match_location(
    address_text: str,
    full_text: str,
    allowed_locations: List[str],
    exclude_locations: List[str],
    enable_gz_alias: bool,
) -> Tuple[bool, str]:
    # 严格优先只看「地址」字段；如果完全没解析出「地址」字段且用户限定了地区，宁可不误放行
    if allowed_locations and not address_text:
        # 仅当全文里明确出现了“XX区”字样时才做保底判断，避免把要求里的学校/词汇误判成地址
        explicit_other = next(
            (d for d in OTHER_GZ_DISTRICTS if f"{d}区" in full_text),
            None,
        )
        if explicit_other:
            return False, f"地区为「{explicit_other}区」，不在允许范围"
        for loc in allowed_locations:
            norm = loc[:-1] if loc.endswith("区") and len(loc) >= 2 else loc
            if f"{norm}区" in full_text:
                return True, f"地区命中「{norm}区」"
        return False, "未识别到明确地址字段"

    target = address_text if address_text else full_text
    if not target:
        if allowed_locations:
            return False, "地址为空"
        return True, ""

    # 1. 排除地区检查
    for ex in exclude_locations:
        if ex and ex in target:
            return False, f"命中排除地区「{ex}」"

    if not allowed_locations:
        return True, ""

    # 规范化用户输入，如“番禺区” -> “番禺”
    normalized_allowed = []
    for loc in allowed_locations:
        clean = loc.strip()
        if clean.endswith("区") and len(clean) >= 2:
            normalized_allowed.append(clean[:-1])
        else:
            normalized_allowed.append(clean)

    # 先检查地址里是否明确写了其他广州行政区（如黄埔/越秀/白云/荔湾/南沙/花都/增城/从化）
    explicit_other = next(
        (d for d in OTHER_GZ_DISTRICTS if d in target and d not in normalized_allowed),
        None,
    )
    if explicit_other:
        return False, f"地区为「{explicit_other}」，不在允许范围"

    # 2. 直接子串匹配
    for loc, norm in zip(allowed_locations, normalized_allowed):
        if loc in target or norm in target:
            return True, f"地区命中「{loc}」"

    # 3. 广州商圈/地铁/小区映射
    if enable_gz_alias:
        for norm in normalized_allowed:
            aliases = GZ_DISTRICT_ALIASES.get(norm, [])
            for alias in aliases:
                if alias in target:
                    return True, f"地区识别「{alias}→{norm}区」"

    return False, f"地区不符（{target[:20]}）"


# 行政区排序优先级（天河 -> 海珠 -> 番禺 -> 其他区）
DISTRICT_ORDER: List[str] = [
    "天河", "海珠", "番禺", "越秀", "荔湾", "白云", "黄埔", "南沙", "花都", "增城", "从化",
]


# 容易撞区名的房企/路名/商场/地标后缀（如 越秀·岭南雅筑、天河城、天河路、海珠广场 等），
# 当无“区”字后缀时不应被误判为行政区名
_FALSE_STEM_AFTER_RE = re.compile(
    r"^(?:[·\.・]|路|大道|街|广场|城|山|机场|站|星汇|滨海|臻|天悦|岭南|保利|可逸|地产|集团|公园|花园|大厦|中心)"
)
# 括号内的距离说明（如“（离大学城40分钟左右）”）不应参与地标归属判断
_DISTANCE_NOTE_RE = re.compile(r"[（(][^）)]*(?:离|距|距离|车程|分钟|公里)[^）)]*[）)]")


def _detect_other_city_prefix(source: str, current_city: str) -> str:
    """
    检查地址是否明确指向【其他城市】（避免 佛山市南海区雅居乐 / 深圳龙岗 / 中山市小榄镇越秀·可逸豪苑 被误判为本市行政区）。
    仅当出现「外地城市+市」或「外地城市+该市下辖区名」（如 深圳龙岗、佛山南海）时触发，
    绝不误伤本市路名（如 北京路、中山大道、中山八路）。
    """
    if not source:
        return ""
    clean = re.sub(r"^[\s:：#【\[\-·,，]+", "", source)
    clean_no_prov = re.sub(r"^(?:[\u4e00-\u9fff]{2,3}省)", "", clean)

    for other_city, other_districts in CITY_DISTRICTS.items():
        if other_city == current_city:
            continue
        # 若当前城市已明确出现在更靠前位置（如“广州市荔湾区…或佛山市南海区…”），不拦截
        cur_pos = clean_no_prov.find(current_city) if current_city else -1
        # 情况 1：明确写着“XX市”（如 佛山市、中山市、深圳市、东莞市）
        oc_shi_pos = clean_no_prov.find(f"{other_city}市")
        if oc_shi_pos != -1 and (cur_pos == -1 or oc_shi_pos < cur_pos):
            return other_city
        # 情况 2：地址开头或靠前位置出现“外地城市 + 该市下辖区名”（如 深圳龙岗、佛山顺德、东莞虎门）
        idx = clean_no_prov.find(other_city)
        if 0 <= idx <= 6 and (cur_pos == -1 or idx < cur_pos):
            after = clean_no_prov[idx + len(other_city) :].lstrip(" -·,，")
            # 排除“北京路”“中山大道”“中山八路”等街道名
            if after and after[0] in ("路", "大", "街", "一", "二", "三", "四", "五", "六", "七", "八", "九"):
                continue
            for od in other_districts:
                ostem = get_district_stem(od)
                if after.startswith(od) or (ostem and after.startswith(ostem)):
                    return other_city
    return ""


# 全国行政区全名快速查表（如 "南海区" -> "南海区", "浦东新区" -> "浦东新区", "浦东区" -> "浦东新区"）
_ALL_OFFICIAL_DISTRICTS: Dict[str, str] = {}
for _c_name, _d_list in CITY_DISTRICTS.items():
    for _d_lbl in _d_list:
        _ALL_OFFICIAL_DISTRICTS[_d_lbl] = _d_lbl
        if _d_lbl.endswith("新区") and len(_d_lbl) >= 4:
            _ALL_OFFICIAL_DISTRICTS[_d_lbl[:-2] + "区"] = _d_lbl
        if _d_lbl.endswith("回族区") and len(_d_lbl) >= 5:
            _ALL_OFFICIAL_DISTRICTS[_d_lbl[:-3] + "区"] = _d_lbl

# 定位文本中每一个“新区/区/县/市”，避免贪婪匹配吞掉前面的“XX区”（如“罗湖区深圳市”）
_EXPLICIT_SUFFIX_POS_RE = re.compile(r"新区|区|县|市")


def _match_explicit_district_by_suffix(text: str, city_name: str) -> str:
    """
    核心规则二：逐个定位文本里的“区/新区/县/市”，往前取 2~4 个中文字并核对全国行政区数据库。
    例如：“市南海区” -> 取“区”前 2 字“南海” -> 命中“南海区”；“罗湖区深圳市” -> 命中“罗湖区”；
    自动忽略“金沙社区”“省市区”“小区”等非行政区词。
    """
    if not text:
        return ""
    for m in _EXPLICIT_SUFFIX_POS_RE.finditer(text):
        start = m.start()
        suf = m.group(0)
        # 提取紧邻“区/新区/县/市”前的连续中文字符（最多 4 字）
        left_chunk = text[max(0, start - 4) : start]
        m_cn = re.search(r"[\u4e00-\u9fff]+$", left_chunk)
        if not m_cn:
            continue
        prefix = m_cn.group(0)
        # 优先试 4 字、3 字、2 字前缀（如 石景山区 > 景山区，南海区 = 南海+区）
        for ln in (4, 3, 2):
            if len(prefix) < ln:
                continue
            cand = prefix[-ln:] + suf
            # 广州常见错别字兜底：“黄浦区” -> “黄埔区”（排除上海场景）
            if city_name == "广州" and cand == "黄浦区" and "上海" not in text:
                return "黄埔区"
            if cand in _ALL_OFFICIAL_DISTRICTS:
                return _ALL_OFFICIAL_DISTRICTS[cand]
    return ""


def _match_city_followed_by_district(text: str, preferred_city: str) -> str:
    """
    核心规则一：查找“城市名 + 区名”（即使没写“区”字，如“深圳龙岗”“佛山南海”“广州番禺”），
    核对数据库确认紧跟在城市名后面的是该市下辖区名。
    """
    if not text:
        return ""
    # 优先查当前城市，再查全国其他城市（按在文本中最靠前位置返回）
    ordered_cities = [preferred_city] + [c for c in CITY_DISTRICTS.keys() if c != preferred_city]
    best_pos = 10**9
    best_label = ""
    for cname in ordered_cities:
        dists = CITY_DISTRICTS.get(cname)
        if not dists:
            continue
        for m in re.finditer(rf"{re.escape(cname)}市?\s*[-·,，/#]?\s*", text):
            pos = m.start()
            if pos >= best_pos:
                break
            after = text[m.end() :]
            if not after:
                continue
            # 排除“北京路”“中山大道”“中山八路”等路名
            if after[0] in ("路", "大", "街", "一", "二", "三", "四", "五", "六", "七", "八", "九"):
                continue
            for d_label in dists:
                stem = get_district_stem(d_label)
                if after.startswith(d_label) or (stem and after.startswith(stem)):
                    best_pos = pos
                    best_label = d_label
                    break
    return best_label


@functools.lru_cache(maxsize=4096)
def _detect_district_and_area_cached(
    address_text: str,
    full_text_head: str,
    city: str,
) -> Tuple[int, str, str, str]:
    """内部缓存版本：仅用地址和正文前 160 字作为缓存键，既保持高速又避免长文本囤积内存。"""
    return _detect_district_and_area_impl(address_text, full_text_head, city)


def detect_district_and_area(
    address_text: str,
    full_text: str = "",
    city: str = "广州",
) -> Tuple[int, str, str, str]:
    """
    高精度识别单子所属行政区及核心片区，用于展示、筛选与排序。
    识别顺序（优先检查地址字段，未命中再兜底检查整条消息原文）：
      1. 显式“区/新区/县/市”核对：定位“区”字往前取 2~4 字核对全国行政区数据库（如“南海区”“番禺区”“从化区”）；
      2. “城市名 + 区名”核对：如“深圳龙岗”“佛山南海”“广州番禺”，核对数据库属于该市行政区即判定；
      3. 当前城市独立区名简称：在非外地城市前提下，识别地址中最靠前的本市行政区简称（排除房企/路名误撞）；
      4. 当前城市专属商圈/地铁别名：仅在前三步未命中且非外地城市时兜底识别。
    返回 (district_rank, district_label, sub_area_key, detail_addr)。
    """
    return _detect_district_and_area_cached(
        (address_text or "").strip(),
        (full_text or "").strip()[:160],
        (city or "广州").strip(),
    )


def _detect_district_and_area_impl(
    address_text: str,
    full_text: str = "",
    city: str = "广州",
) -> Tuple[int, str, str, str]:
    city_name = (city or "广州").strip()
    if city_name.endswith("市") and len(city_name) >= 3:
        city_name = city_name[:-1]

    city_districts = get_city_districts(city_name)
    city_aliases = CITY_DISTRICT_ALIASES.get(city_name, {})

    addr = (address_text or "").strip()
    raw = (full_text or "").strip()
    clean_addr = _DISTANCE_NOTE_RE.sub("", re.sub(r"^[\s:：#【\[\-·,，]+", "", addr))
    clean_raw = _DISTANCE_NOTE_RE.sub("", raw)

    # 线上/网课优先判定：若地址本身明确写着线上/网课/腾讯会议（且非“线下”且地址无显式行政区）
    _online_kws = ("线上", "网课", "腾讯会议", "在线辅导", "在线授课", "在线教学", "网络授课", "远程辅导", "视频上课", "视频辅导")
    if clean_addr and any(k in clean_addr for k in _online_kws) and "线下" not in clean_addr:
        if not _match_explicit_district_by_suffix(clean_addr, city_name):
            detail = re.sub(r"^[\s:：#]+", "", addr).strip() or "线上"
            return 55, "线上/网课", "线上", detail

    district_label = ""
    district_stem = ""
    matched_sub_area = ""

    # 1 & 2. 先在地址字段中按“显式 XX区”与“城市+区名”核对全国数据库
    if clean_addr:
        district_label = _match_explicit_district_by_suffix(clean_addr, city_name)
        if not district_label:
            district_label = _match_city_followed_by_district(clean_addr, city_name)

    # 若地址字段未命中，再兜底扫描整条消息原文（如“省市区: 广东省/广州市/从化区”或首行“南沙区：英语”）
    if not district_label and clean_raw:
        district_label = _match_explicit_district_by_suffix(clean_raw, city_name)
        if not district_label:
            district_label = _match_city_followed_by_district(clean_raw, city_name)

    if district_label:
        district_stem = get_district_stem(district_label)

    # 3 & 4. 若仍未命中，且不是外地城市单子，再尝试当前城市的独立区名简称与商圈/地铁别名
    if not district_label:
        source_for_local = clean_addr if clean_addr else clean_raw
        other_city = _detect_other_city_prefix(addr if addr else clean_raw[:40], city_name)
        if not other_city and source_for_local:
            dist_pairs = [(d, get_district_stem(d)) for d in city_districts]
            best_pos = 10**9
            for d_label, stem in dist_pairs:
                if not stem:
                    continue
                start_idx = 0
                while True:
                    pos = source_for_local.find(stem, start_idx)
                    if pos == -1:
                        break
                    after = source_for_local[pos + len(stem) :]
                    if not _FALSE_STEM_AFTER_RE.match(after):
                        if pos < best_pos:
                            best_pos = pos
                            district_label = d_label
                            district_stem = stem
                        break
                    start_idx = pos + len(stem)

            if not district_label:
                best_alias_pos = 10**9
                for d_label, aliases in city_aliases.items():
                    for alias in aliases:
                        pos = source_for_local.find(alias)
                        if pos != -1 and pos < best_alias_pos:
                            best_alias_pos = pos
                            district_label = d_label
                            district_stem = get_district_stem(d_label)
                            matched_sub_area = alias

    # 若已命中本市行政区，顺便提取匹配的片区别名用于同片区聚拢排序
    if district_label and district_label in city_aliases and not matched_sub_area:
        src_alias = clean_addr if clean_addr else clean_raw
        for alias in city_aliases[district_label]:
            if alias in src_alias:
                matched_sub_area = alias
                break

    if district_label:
        rank = city_districts.index(district_label) if district_label in city_districts else 60
    elif clean_raw and any(k in clean_raw for k in _online_kws) and "线下" not in clean_raw[:40]:
        rank = 55
        district_label = "线上/网课"
        matched_sub_area = "线上"
    else:
        rank = 99
        district_label = "其他/未标明"

    # 清洗详细地址：去掉前缀“XX省”“当前城市”“当前行政区”和标点，便于把相似详细地址排在一起
    detail = re.sub(r"^[\s:：#]+", "", addr)
    detail = re.sub(r"^(?:[\u4e00-\u9fff]{2,3}省)?", "", detail)
    if city_name:
        detail = re.sub(rf"^{re.escape(city_name)}市?", "", detail)
    if district_label and district_label != "其他/未标明":
        detail = re.sub(rf"^(?:{re.escape(district_label)}|{re.escape(district_stem)}区?)\s*", "", detail)
    detail = re.sub(r"^[\s:：,，、·\-]+", "", detail).strip()

    # 若命中片区关键词，优先以片区聚合，再按详细地址字符顺序排在一起
    sub_area_key = matched_sub_area if matched_sub_area else detail[:4]
    return rank, district_label, sub_area_key, detail


def get_order_address_sort_key(order: TutorOrder, city: str = "广州") -> Tuple[int, str, str, str, str]:
    """生成用于排序的 key：(行政区顺序, 行政区名, 片区关键词, 详细地址, 编号)。"""
    rank, label, sub_area, detail = detect_district_and_area(order.address_raw, order.raw_text, city=city)
    return (rank, label, sub_area, detail, order.order_id)


def get_order_rate_sort_key(order: TutorOrder) -> Tuple[int, float, float, str]:
    """按时薪从高到低排序（有明确时薪的在前，按最高/最低时薪降序；自报价/未标明排在后面）。"""
    if order.max_hourly_rate is not None:
        high = float(order.max_hourly_rate)
        low = float(order.min_hourly_rate if order.min_hourly_rate is not None else high)
        return (0, -high, -low, order.order_id)
    return (1, 0.0, 0.0, order.order_id)


SUBJECT_ORDER: List[Tuple[str, Tuple[str, ...]]] = [
    ("数学", ("数学", "奥数", "数")),
    ("英语", ("英语", "KET", "PET", "口语", "绘本", "新概念", "英")),
    ("语文", ("语文", "作文", "阅读", "语")),
    ("物理", ("物理", "物")),
    ("化学", ("化学", "化")),
    ("全科/作业", ("全科", "作业", "综合", "陪读")),
    ("启蒙/陪玩", ("启蒙", "陪玩", "幼小衔接")),
]


def get_order_subject_sort_key(order: TutorOrder) -> Tuple[int, str, str]:
    """按科目分类聚拢排序（数学→英语→语文→物理→化学→全科/作业→启蒙/陪玩→其他）。"""
    text = (order.subject_raw or order.raw_text or "").upper()
    for idx, (label, kws) in enumerate(SUBJECT_ORDER):
        if any(k.upper() in text for k in kws):
            return (idx, label, order.subject_raw or order.order_id)
    return (99, "其他", order.subject_raw or order.order_id)


GRADE_RANK_RULES: List[Tuple[int, str, Tuple[str, ...]]] = [
    (10, "幼儿/学前", ("幼儿园", "学前", "学龄前", "小班", "中班", "大班", "幼小衔接", "宝宝", "启蒙", "3岁", "4岁", "5岁", "6岁")),
    (21, "小学一年级", ("一年级", "1年级", "G1")),
    (22, "小学二年级", ("二年级", "2年级", "G2")),
    (23, "小学三年级", ("三年级", "3年级", "G3")),
    (24, "小学四年级", ("四年级", "4年级", "G4")),
    (25, "小学五年级", ("五年级", "5年级", "G5")),
    (26, "小学六年级", ("六年级", "6年级", "小升初", "G6")),
    (29, "小学(未细分)", ("小学",)),
    (31, "初一", ("初一", "七年级", "7年级", "新初一", "G7")),
    (32, "初二", ("初二", "八年级", "8年级", "新初二", "G8")),
    (33, "初三", ("初三", "九年级", "9年级", "新初三", "中考", "G9")),
    (39, "初中(未细分)", ("初中",)),
    (41, "高一", ("高一", "十年级", "10年级", "G10")),
    (42, "高二", ("高二", "十一年级", "11年级", "G11")),
    (43, "高三", ("高三", "十二年级", "12年级", "高考", "G12")),
    (49, "高中", ("高中",)),
]


def get_order_grade_sort_key(order: TutorOrder) -> Tuple[int, str, str]:
    """按年级顺序排序（幼儿 → 小学1-6年级 → 初一-初三 → 高中 → 未标明）。"""
    text = (order.subject_raw or order.raw_text or "").upper()
    for rank, label, kws in GRADE_RANK_RULES:
        if any(k.upper() in text for k in kws):
            return (rank, label, order.order_id)
    return (99, "未标明", order.order_id)


def evaluate_order(order: TutorOrder, config: FilterConfig) -> Tuple[bool, List[str]]:
    """
    根据 FilterConfig 评估单个家教单子是否符合条件。
    返回 (is_match, notes):
      - 匹配时 notes 为命中说明列表；
      - 不匹配时 notes 为被过滤的原因列表。
    """
    fail_reasons: List[str] = []
    hit_notes: List[str] = []

    full_text = order.raw_text
    subject_text = order.subject_raw or full_text
    address_text = order.address_raw or full_text

    # 屏蔽词 / 必含词只在正文里找，先做两件事：
    # 1) 把单号抠掉——否则「92」会命中 S224923 这种编号，「160」会命中 S160123；
    # 2) 把「学员情况」段去掉——那段讲的是学生，常粘着下一条没编号的单子，
    #    不去掉会让下一条的「985/211」算到这一条头上。
    body_text = strip_situation_field(full_text)

    # 单号在正文里占的区间：匹配屏蔽词/必含词时跳过这些区间。
    # 不用「把单号从正文里删掉」的写法——单号如果是「92」这种短号，
    # 会把正文里的「92分」一起删掉，反而漏判。
    #
    # 只有「确实是编号」的那几处才算：长单号（>=5 字符）出现几次都当编号；
    # 短单号只认开头/「编号：」后面的那一处，免得把正文里的「92分」也当编号跳过。
    id_spans: List[Tuple[int, int]] = []
    if order.order_id and order.order_id not in ("单条消息",):
        oid = order.order_id
        for m in re.finditer(re.escape(oid), body_text, re.IGNORECASE):
            s, e = m.span()
            if len(oid) >= 5:
                id_spans.append((s, e))
                continue
            head = body_text[:s].rstrip()
            if s == 0 or head.endswith(("编号:", "编号：", "单号:", "单号：", "#", "【", "(", "（")):
                id_spans.append((s, e))

    def _inside_order_id(start: int, end: int) -> bool:
        return any(s <= start and end <= e for s, e in id_spans)

    def _has_keyword_outside_id(kw: str) -> bool:
        """正文里有没有命中关键词（落在单号内部的不算）。"""
        for m in re.finditer(re.escape(kw), body_text):
            if not _inside_order_id(m.start(), m.end()):
                return True
        return False

    # 1. 学段预设
    ok_stage, stage_reason = _match_grade_stage(config.grade_stage, subject_text, full_text)
    if not ok_stage:
        fail_reasons.append(stage_reason)
    elif config.grade_stage != "不限":
        hit_notes.append(f"学段符合({config.grade_stage})")

    # 2. 自定义年级关键词（OR）
    if config.custom_grades:
        if not any(g in subject_text or g in full_text for g in config.custom_grades):
            fail_reasons.append("未命中自定义年级关键词")

    # 3. 科目勾选（OR，空则不限；支持 语文/数学/英语/其他科目）
    if config.subjects:
        matched_sub: List[str] = []
        subject_aliases = {
            "语文": ("语文", "作文", "阅读", "语"),
            "数学": ("数学", "奥数", "数"),
            "英语": ("英语", "KET", "PET", "口语", "绘本", "新概念", "英"),
            "其他科目": ("物理", "化学", "生物", "政治", "历史", "地理", "科学", "全科", "作业", "陪玩", "启蒙", "编程", "奥数", "物", "化"),
        }
        for s in config.subjects:
            kws = subject_aliases.get(s, (s,))
            if any(k.upper() in subject_text.upper() for k in kws):
                matched_sub.append(s)
            elif s == "其他科目":
                # 若未明确出现语/数/英，也归入“其他科目”
                has_main = any(k in subject_text for k in ("语文", "数学", "英语"))
                if not has_main:
                    matched_sub.append("其他科目")
        if not matched_sub:
            fail_reasons.append("科目不符")
        else:
            hit_notes.append(f"科目:{'/'.join(dict.fromkeys(matched_sub))}")

    # 4. 地区筛选
    ok_loc, loc_msg = _match_location(
        address_text=address_text,
        full_text=full_text,
        allowed_locations=config.locations,
        exclude_locations=config.exclude_locations,
        enable_gz_alias=config.enable_gz_area_alias,
    )
    if not ok_loc:
        fail_reasons.append(loc_msg)
    elif loc_msg:
        hit_notes.append(loc_msg)

    # 5. 老师性别要求匹配
    if config.my_gender == "男" and order.teacher_gender_req == "female":
        fail_reasons.append("要求女老师/女大学生")
    elif config.my_gender == "女" and order.teacher_gender_req == "male":
        fail_reasons.append("要求男老师/男大学生")

    # 6. 最低时薪
    if config.min_hourly_rate and config.min_hourly_rate > 0:
        if order.max_hourly_rate is None:
            if not config.include_unknown_rate:
                fail_reasons.append("未标明时薪/自报价")
            else:
                hit_notes.append("自报价(已保留)")
        elif order.max_hourly_rate < config.min_hourly_rate:
            fail_reasons.append(
                f"时薪偏低({order.rate_display} < {int(config.min_hourly_rate)}元/时)"
            )
        else:
            hit_notes.append(f"时薪:{order.rate_display}")

    # 7. 屏蔽词（命中任意一个即排除）
    if config.exclude_keywords:
        for kw in config.exclude_keywords:
            if kw and _has_keyword_outside_id(kw):
                fail_reasons.append(f"命中屏蔽词「{kw}」")
                break

    # 8. 必含词（OR，至少命中一个）
    if config.must_keywords:
        if not any(_has_keyword_outside_id(kw) for kw in config.must_keywords if kw):
            fail_reasons.append("未命中必含关键词")

    if fail_reasons:
        return False, fail_reasons
    return True, hit_notes
