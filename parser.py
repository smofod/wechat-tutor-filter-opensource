# -*- coding: utf-8 -*-
"""
家教单子拆单与结构化解析模块。
支持从单条包含多个单子的微信消息中自动拆出每个独立单子，
并解析编号、科目、地址、情况、要求、时薪、性别限制等字段。
"""

from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass, field
from datetime import datetime
from typing import List, Optional, Tuple


# 匹配单子开头的编号/标题行（允许前导 emoji/装饰符号），例如：
# No.648 / Co.1322 / 广州GZ632915 / 🌷🍭🍭GZ4165 / 💋💋20260077 / 广州家教1124C085 / 🌴广州线下 260786 / 8311（转）
ORDER_HEADER_RE = re.compile(
    r"(?m)^[ \t]*((?:[^\w\u4e00-\u9fff\s]{0,6}\s*)?(?:"
    r"(?:No|NO|Co|CO|ID)\.\s*[A-Za-z]{0,4}-?\d+"
    r"|(?:No|NO|Co|CO)\s*\d{2,10}"
    r"|(?:订单编号|订单号|单号|编号)\s*[:：]?\s*[A-Za-z\u4e00-\u9fff]{0,4}-?\d+"
    r"|(?:广州|佛山|深圳|东莞)?家教\s*\d{3,10}"
    r"|(?:广州|佛山|深圳|东莞)?(?:线下|线上)\s*[A-Za-z]{0,6}\d{4,10}"
    r"|(?:广州|佛山|深圳|东莞)?[A-Za-z]{1,6}-?\d{3,10}"
    r"|(?:广州|佛山|深圳|东莞)\d{4,10}"
    r"|\d{4,10}(?=#|\s|$|[（(【\[])"
    r"|#(?:新单|急单|家教单|补习单)"
    r"|【(?:新单|急单|番禺|天河|海珠|越秀|荔湾|白云|黄埔|南沙|花都|增城|从化)[^】]{0,14}】"
    r")[^\n]*)$"
)

# 匹配任意纯符号/纯emoji分割线，例如：------ / ====== / ——— / ━━━ / 🟥🟥🟥🟥 / 🌿🌼🌿🌼🌿
DIVIDER_LINE_RE = re.compile(r"(?m)^[ \t]*(?:[^\w\u4e00-\u9fff\s][ \t]*){3,}$")

# 从单子首行或前两行提取规范单号，全面覆盖真实家教群格式：
# - No.648 / Co.1322 / 编号：GZ506118416 / 编号：广2112406 / 订单编号：蝉娟
# - 广州GZ632915 / 广州003971 / ALSG 630961 / 【dg938】 / C821
# - 🌴广州线下 260786 / 8311（转） / 1471 / 090807#在职单
EXTRACT_ORDER_ID_RE = re.compile(
    r"(?:"
    r"(?:No|NO|Co|CO|ID)\.\s*[A-Za-z]{0,4}-?\d+"
    r"|(?:No|NO|Co|CO)\s*\d{2,10}"
    r"|(?:订单编号|订单号|单号|编号)\s*[:：]\s*([^\s\[\]【】()（）,，;；]{2,18})"
    r"|(?:广州|佛山|深圳|东莞)?([A-Za-z]{1,6}[\s-]?\d{3,10})"
    r"|((?:广州|佛山|深圳|东莞)\d{4,10})"
    r"|(?:线下|线上|家教|转介绍|编号|单号)\s*[:：]?\s*(\d{4,10})"
    r"|\b(\d{4,10})(?=#|\s|$|[（(【\[\u4e00-\u9fff♻️])"
    r")"
)

_SKIP_ID_LINE_RE = re.compile(
    r"^[「【〖〔]?(?:地址|上课地址|地点|上课地点|位置|电话|手机|微信|联系|时间|时费|时薪|课酬|费用|报酬|薪资|要求|情况|学生情况)"
)
_UNIT_AFTER_NUM_RE = re.compile(
    r"^(?:\s*(?:元|块|/|小时|个?小时|h|H|分|号|栋|座|期|单元|室|楼|米|公里|km|岁|次|月|日|年|点|周|年级|人|分钟))"
)
_NON_ID_NUMS = {"985", "211", "2020", "2021", "2022", "2023", "2024", "2025", "2026", "2027", "2028"}


def extract_order_id_from_text(text: str) -> str:
    """
    精准提取真实单号（支持各种显式编号 + 启发式兜底识别首/尾行的无规律数字单号，
    自动排除手机号、年份、985/211、带单位的时薪/分数/门牌号等）。
    """
    if not text:
        return ""
    all_lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not all_lines:
        return ""

    # 优先检查前 3 行，其次检查最后 1 行（部分中介把单号放在末尾）
    candidate_lines = all_lines[:3]
    if len(all_lines) > 3:
        candidate_lines.append(all_lines[-1])

    # 第一轮：强模式匹配（显式编号、字母+数字、4~10位单号）
    for ln in candidate_lines:
        if _SKIP_ID_LINE_RE.match(ln):
            continue
        for m in EXTRACT_ORDER_ID_RE.finditer(ln):
            candidate = ""
            for g in m.groups():
                if g:
                    candidate = re.sub(r"\s+", "", g)
                    break
            if not candidate:
                candidate = re.sub(r"\s+", "", m.group(0))
            if candidate in _NON_ID_NUMS or re.fullmatch(r"1\d{10}", candidate):
                continue
            after = ln[m.end() :]
            if _UNIT_AFTER_NUM_RE.match(after):
                continue
            # 排除明显像时薪的纯数字（<=200 且为整十数，且不在独立首行）
            if candidate.isdigit() and int(candidate) <= 200 and int(candidate) % 10 == 0:
                continue
            return candidate

    # 第二轮：启发式兜底 — 首行或末行中“无规律的数字/字母数字”（排除<=200整十数、年份、985/211、带单位数字、手机号）
    for ln in (all_lines[0], all_lines[-1]) if len(all_lines) > 1 else (all_lines[0],):
        if _SKIP_ID_LINE_RE.match(ln):
            continue
        for m in re.finditer(r"(?<![A-Za-z0-9])([A-Za-z]{0,4}\d{3,10})(?![A-Za-z0-9])", ln):
            tok = m.group(1)
            if tok in _NON_ID_NUMS or re.fullmatch(r"1\d{10}", tok):
                continue
            after = ln[m.end() :]
            if _UNIT_AFTER_NUM_RE.match(after):
                continue
            if tok.isdigit():
                val = int(tok)
                if val <= 200 or (val <= 500 and val % 10 == 0):
                    continue
            return tok

    return ""

# 匹配序号开头行，例如：1、 / 2. / ① / （1） / 【1】
ENUM_HEADER_RE = re.compile(
    r"(?m)^[ \t]*(?:(?:\d{1,2}\s*[、.．)）])|(?:[（(]\s*\d{1,2}\s*[）)])|(?:【\s*\d{1,2}\s*】)|[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮])"
)

# 匹配字段标签，兼容前导 emoji/符号、括号标签与空格/冒号分隔，例如：
# 「科目」... / 【地址】... / 📍地址：... / 📚科目 初二数学 / 课酬：...
FIELD_TAG_RE = re.compile(
    r"(?m)^[ \t]*[^\w\u4e00-\u9fff「【〖〔]{0,4}(?:"
    r"「([^」]{1,10})」"
    r"|【([^】]{1,10})】"
    r"|[〖〔]([^〗〕]{1,10})[〗〕]"
    r"|(科目|辅导科目|补习科目|辅导内容|年级|学生年级|学员年级|年级科目|年级性别科目|学生|学员|课程|"
    r"地址|地点|上课地点|上课地址|位置|区域|上课区域|小区|家住|"
    r"情况|学生情况|学员情况|基本情况|"
    r"要求|老师要求|教员要求|师资要求|教员|老师|"
    r"时间|上课时间|辅导时间|时间次数|时费|薪资|薪水|报酬|课时报酬|课时费|费用|课酬|价格|时间薪资)\s*(?:[:：]|\s+)"
    r")\s*(.*)$"
)

_SITUATION_TAGS = ("情况", "学生情况", "学员情况", "基本情况")


def strip_situation_field(text: str) -> str:
    """去掉「学员情况 / 学生情况」字段的内容，其余字段（要求/地址/时费）原样保留。

    为什么只去这一段：屏蔽词要判的是「这条单子对老师提了什么要求」，
    而「学员情况」讲的是学生自己（甚至常粘着下一条没编号的单子）。
    不去掉的话，下一条的「985/211」会算到这一条头上，把一条本来没提 985 的单子误杀。
    只按字段边界丢「情况」段，后面的「要求:」段落照样保留，不会漏判。
    """
    out = []
    skipping = False
    for ln in text.splitlines():
        m = FIELD_TAG_RE.match(ln.strip())
        if m:
            raw_tag = (m.group(1) or m.group(2) or m.group(3) or m.group(4) or "").strip()
            skipping = raw_tag in _SITUATION_TAGS
            if skipping:
                continue
        if not skipping:
            out.append(ln)
    return "\n".join(out)

_FALLBACK_GRADE_RE = re.compile(
    r"(?:小学|初中|高中|幼小衔接|幼儿园|学前|[一二三四五六]年级|初[一二三]|高[一二三]|[1-9]年级|\d+岁)"
    r"[^\n，,。；;]{0,16}"
)
_FALLBACK_SUBJ_RE = re.compile(
    r"(?:全科|作业辅导|作业|数学|英语|语文|物理|化学|生物|地理|历史|政治|道法|科学|奥数|口语|新概念|KET|PET|编程|钢琴|美术)"
)
_FALLBACK_LOC_RE = re.compile(
    r"(?:(?:番禺|天河|海珠|越秀|荔湾|白云|黄埔|南沙|花都|增城|从化)区?|"
    r"珠江新城|体育西|岗顶|猎德|五山|金融城|客村|琶洲|万胜围|江南西|昌岗|中大|"
    r"市桥|大石|洛溪|大学城|万博|汉溪|长隆|祈福|奥林匹克花园|广州南站|"
    r"公园前|北京路|东山口|淘金|陈家祠|芳村|西场|嘉禾望岗|三元里|科学城|萝岗|线上|腾讯会议)"
    r"[^\n，,。；;]{0,16}"
)
_FALLBACK_REQ_HINTS = (
    "男女不限", "性别不限", "男大学生", "女大学生", "男老师", "女老师",
    "限男", "限女", "在校大学生", "大学生", "专职老师", "有经验", "985", "211",
    "中大", "华工", "华师", "广外", "耐心", "负责", "认真", "英语口语好",
)

# 时薪/课酬解析正则（零回溯写法，全面支持英文 /h、中文“一小时/两小时/每小时”、范围“70到100”、按次换算等）
_RATE_SEP = r"(?:[-~～至到—－]+|(?<=\d)一(?=\d))"
_HOUR_NUM = r"(?:一个半|两个半|三个半|1个半|2个半|3个半|\d+(?:\.\d+)?|[一两二三四五六半])"

# 1) 总价 + (/ 或 空格) + N 小时（支持中文数字与小时范围）：
#    例如 400/2小时、200-240/2小时、150两小时、140两个小时、240/两h、300-500 1.5-2小时
TOTAL_PER_HOURS_RE = re.compile(
    rf"(\d+(?:\.\d+)?)\+?[ \t]*(?:{_RATE_SEP}[ \t]*(\d+(?:\.\d+)?)\+?)?[ \t]*(?:元|块)?[ \t]*(?:[/每][ \t]*)?"
    rf"({_HOUR_NUM})[ \t]*(?:{_RATE_SEP}[ \t]*({_HOUR_NUM}))?[ \t]*(?:个?小时|小时|h|H|时)(?![点分])"
)
# 2) N 小时 + 总价：例如 2小时240—300元、两小时150元、2h 200元
HOURS_BEFORE_TOTAL_RE = re.compile(
    rf"({_HOUR_NUM})[ \t]*(?:个?小时|小时|h|H)[ \t]*(?:收费|课酬|报酬|薪资|共|一共|给)?[ \t]*[:：]?[ \t]*"
    rf"(\d+(?:\.\d+)?)\+?[ \t]*(?:{_RATE_SEP}[ \t]*(\d+(?:\.\d+)?)\+?)?[ \t]*(?:元|块)?"
)
# 3) 单价 + (斜杠/每/一/一个) + 小时/h：
#    例如 80/h、80-100h、150+/h、80一小时、100一个小时、70到100一小时、80每小时、120元/时
PER_HOUR_RE = re.compile(
    rf"(\d+(?:\.\d+)?)\+?[ \t]*(?:{_RATE_SEP}[ \t]*(\d+(?:\.\d+)?)\+?)?[ \t]*(?:元|块)?[ \t]*"
    rf"(?:/[ \t]*(?:个?小时|小时|时|h|H)|(?:每|一个?|1个?)[ \t]*(?:小时|时|h|H)|(?<=[\d+元块])[ \t]*(?:h|H)\b)"
)
# 4) 前缀式每小时：例如 每小时120、时薪70到100、小时费80-100
PREFIX_PER_HOUR_RE = re.compile(
    rf"(?:每小时|时薪|小时费)[ \t]*[:：]?[ \t]*(\d+(?:\.\d+)?)\+?[ \t]*(?:{_RATE_SEP}[ \t]*(\d+(?:\.\d+)?)\+?)?"
)
# 5) 按次计费 + 同文单次时长换算：例如 200/次、200一次、每次240元 + 一次2小时/每次1.5h
PER_SESSION_FEE_RE = re.compile(
    rf"(?:(?:每次|一次|一节课)[ \t]*[:：]?[ \t]*(\d+(?:\.\d+)?)\+?[ \t]*(?:{_RATE_SEP}[ \t]*(\d+(?:\.\d+)?)\+?)?[ \t]*(?:元|块)?)"
    rf"|(?:(\d+(?:\.\d+)?)\+?[ \t]*(?:{_RATE_SEP}[ \t]*(\d+(?:\.\d+)?)\+?)?[ \t]*(?:元|块)?[ \t]*(?:/[ \t]*次|一次|一节课))"
)
SESSION_HOURS_RE = re.compile(
    rf"(?:一次|每次|一节课|单次|辅导|上课)[ \t]*({_HOUR_NUM})[ \t]*(?:个?小时|小时|h|H)"
)


@dataclass(slots=True)
class TutorOrder:
    order_id: str
    header_tags: str
    subject_raw: str
    address_raw: str
    situation_raw: str
    requirement_raw: str
    time_fee_raw: str
    raw_text: str
    min_hourly_rate: Optional[float] = None
    max_hourly_rate: Optional[float] = None
    rate_display: str = "自报价/未标明"
    teacher_gender_req: str = "any"  # "any" | "male" | "female"
    source_group: str = ""
    captured_at: str = field(default_factory=lambda: datetime.now().strftime("%H:%M:%S"))
    fingerprint: str = ""

    def __post_init__(self) -> None:
        if not self.fingerprint:
            basis = self.order_id.strip().lower() if self.order_id else ""
            # 结合编号和正文前120字符生成指纹，避免同编号修改后漏检或重复刷屏
            norm = re.sub(r"\s+", "", self.raw_text)[:120]
            self.fingerprint = hashlib.md5(f"{basis}|{norm}".encode("utf-8")).hexdigest()


def _parse_hour_token(tok: str) -> Optional[float]:
    """将小时数词元（数字或中文“一/两/两个半/半”）转为浮点数。"""
    if not tok:
        return None
    t = tok.strip()
    cn_map = {
        "半": 0.5,
        "一": 1.0,
        "一个半": 1.5,
        "1个半": 1.5,
        "两": 2.0,
        "二": 2.0,
        "两个半": 2.5,
        "2个半": 2.5,
        "三": 3.0,
        "三个半": 3.5,
        "3个半": 3.5,
        "四": 4.0,
        "五": 5.0,
        "六": 6.0,
    }
    if t in cn_map:
        return cn_map[t]
    try:
        v = float(t)
        return v if 0.5 <= v <= 12.0 else None
    except ValueError:
        return None


def _is_valid_hourly_rate(low: float, high: float) -> bool:
    return 20.0 <= low <= 2000.0 and 20.0 <= high <= 2000.0 and low <= high


def _parse_hourly_rate_single(text: str) -> Tuple[Optional[float], Optional[float], str]:
    """在单段文本中解析折算后的每小时薪资范围 (min_rate, max_rate, display_str)。"""
    if not text:
        return None, None, ""

    # 1. 优先匹配“单价/h”“80一小时”“70到100一小时”“80-100h”“80每小时”
    for m in PER_HOUR_RE.finditer(text):
        low_hr = float(m.group(1))
        high_hr = float(m.group(2)) if m.group(2) else low_hr
        if _is_valid_hourly_rate(low_hr, high_hr):
            return low_hr, high_hr, _format_rate(low_hr, high_hr)

    # 2. 匹配“总价 + N小时”（如 400/2小时、150两小时、240两个小时、300-500 1.5-2小时）
    for m in TOTAL_PER_HOURS_RE.finditer(text):
        low_total = float(m.group(1))
        high_total = float(m.group(2)) if m.group(2) else low_total
        h_low = _parse_hour_token(m.group(3))
        h_high = _parse_hour_token(m.group(4)) if m.group(4) else h_low
        if not h_low or not h_high:
            continue
        # 防止把“7-9点 2小时”或“一次2小时”误当成总价
        if low_total < 30.0:
            continue
        low_hr = round(low_total / max(h_low, h_high), 1)
        high_hr = round(high_total / min(h_low, h_high), 1)
        if _is_valid_hourly_rate(low_hr, high_hr):
            return low_hr, high_hr, _format_rate(low_hr, high_hr)

    # 3. 匹配“N小时 + 总价”（如 2小时240—300元、两小时150元）
    for m in HOURS_BEFORE_TOTAL_RE.finditer(text):
        hours = _parse_hour_token(m.group(1))
        if not hours:
            continue
        low_total = float(m.group(2))
        high_total = float(m.group(3)) if m.group(3) else low_total
        if low_total < 30.0:
            continue
        low_hr = round(low_total / hours, 1)
        high_hr = round(high_total / hours, 1)
        if _is_valid_hourly_rate(low_hr, high_hr):
            return low_hr, high_hr, _format_rate(low_hr, high_hr)

    # 4. 匹配前缀式“每小时120”“时薪70到100”
    for m in PREFIX_PER_HOUR_RE.finditer(text):
        low_hr = float(m.group(1))
        high_hr = float(m.group(2)) if m.group(2) else low_hr
        if _is_valid_hourly_rate(low_hr, high_hr):
            return low_hr, high_hr, _format_rate(low_hr, high_hr)

    # 5. 匹配“按次总价 + 同文单次时长”自动换算（如 200/次 + 一次2小时 -> 100元/时）
    m_dur = SESSION_HOURS_RE.search(text)
    if m_dur:
        hours = _parse_hour_token(m_dur.group(1))
        if hours:
            for m_fee in PER_SESSION_FEE_RE.finditer(text):
                g1 = m_fee.group(1) or m_fee.group(3)
                g2 = m_fee.group(2) or m_fee.group(4)
                if not g1:
                    continue
                low_total = float(g1)
                high_total = float(g2) if g2 else low_total
                if low_total < 40.0:
                    continue
                low_hr = round(low_total / hours, 1)
                high_hr = round(high_total / hours, 1)
                if _is_valid_hourly_rate(low_hr, high_hr):
                    return low_hr, high_hr, _format_rate(low_hr, high_hr)

    return None, None, ""


def parse_hourly_rate(text: str, fallback_text: str = "") -> Tuple[Optional[float], Optional[float], str]:
    """从文本（优先时间/课酬字段，未命中时自动兜底整条原文）提取折算后的每小时薪资范围。"""
    if text:
        low, high, disp = _parse_hourly_rate_single(text)
        if low is not None:
            return low, high, disp
    if fallback_text and fallback_text != text:
        low, high, disp = _parse_hourly_rate_single(fallback_text)
        if low is not None:
            return low, high, disp
        if text:
            low, high, disp = _parse_hourly_rate_single(f"{text}\n{fallback_text}")
            if low is not None:
                return low, high, disp

    combined = f"{text or ''}\n{fallback_text or ''}"
    if any(k in combined for k in ("自报", "报价", "面议", "商议")):
        return None, None, "自报价"
    return None, None, "未标明"


def _format_rate(low: float, high: float) -> str:
    def _num(v: float) -> str:
        return str(int(v)) if v.is_integer() else f"{v:.1f}"

    if abs(low - high) < 1e-6:
        return f"{_num(low)}元/时"
    return f"{_num(low)}-{_num(high)}元/时"


def parse_teacher_gender_req(requirement_text: str, full_text: str = "") -> str:
    """
    识别对老师的性别要求，返回 'any' | 'male' | 'female'。
    优先只看「要求」字段，防止把「科目」里的学生性别（如“初二数学，女”）误判为老师性别要求。
    """
    target = requirement_text.strip()
    in_req_field = bool(target)
    if not target:
        target = full_text

    if any(k in target for k in ("男女不限", "性别不限", "不限男女")):
        return "any"

    female_patterns = (
        "女大学生", "女老师", "女教员", "女家教", "女同学", "女教师", "女性",
        "女在读", "女在校", "女生在读", "女生在校",
        "限女", "仅限女", "只要女", "需女", "要求女", "女生", "大姐姐", "姐姐", "阿姨", "女硕", "女博",
    )
    male_patterns = (
        "男大学生", "男老师", "男教员", "男家教", "男同学", "男教师", "男性",
        "男在读", "男在校", "男生在读", "男生在校",
        "限男", "仅限男", "只要男", "需男", "要求男", "男生", "男硕", "男博",
    )

    has_female = any(k in target for k in female_patterns)
    has_male = any(k in target for k in male_patterns)

    # 在明确的「要求」字段里，如果单独出现“女”或“男”（如「要求」女，有经验 / 「要求」有经验，女）
    if in_req_field and not has_female and not has_male:
        if re.search(r"(?:^|[，,、；;\s：:])女(?:$|[，,、；;\s])", target):
            has_female = True
        if re.search(r"(?:^|[，,、；;\s：:])男(?:$|[，,、；;\s])", target):
            has_male = True

    # 「要求」字段经常只是兜底抓的几个关键词（如「大学生，有经验，985」），
    # 真正的「要求女在读大学生」写在标题行里，这时必须回到原文再判一次。
    # 只认强性别词（女老师/女在读/限女…），不认「女生/男生」——
    # 否则「高一女」这种学生性别会被当成老师性别要求。
    if full_text:
        strong_female = (
            "女老师", "女大学生", "女在读", "女在校", "女教员", "女家教", "女教师",
            "限女", "仅限女", "只要女", "需女", "要求女", "女硕", "女博",
        )
        strong_male = (
            "男老师", "男大学生", "男在读", "男在校", "男教员", "男家教", "男教师",
            "限男", "仅限男", "只要男", "需男", "要求男", "男硕", "男博",
        )
        if any(k in full_text for k in strong_female):
            has_female = True
        if any(k in full_text for k in strong_male):
            has_male = True

    if has_female and not has_male:
        return "female"
    if has_male and not has_female:
        return "male"
    return "any"


def _parse_single_block(block_text: str, source_group: str = "") -> Optional[TutorOrder]:
    text = block_text.strip()
    if not text:
        return None

    lines = text.splitlines()
    order_id = ""
    header_tags = ""

    first_match = ORDER_HEADER_RE.match(lines[0])
    body_lines = lines
    extracted_id = extract_order_id_from_text(text)
    if first_match:
        header_line = first_match.group(1).strip()
        if extracted_id:
            order_id = extracted_id
            header_tags = header_line.replace(extracted_id, "", 1).strip(" ：:[]【】")
        else:
            order_id = header_line[:18]
        body_lines = lines[1:]
    elif extracted_id:
        order_id = extracted_id
    else:
        # 兼容序号开头（如 1、 / ① / 【1】），提取简短编号
        m_enum = ENUM_HEADER_RE.match(lines[0])
        if m_enum:
            order_id = m_enum.group(0).strip()

    fields = {
        "科目": [],
        "地址": [],
        "情况": [],
        "要求": [],
        "时费": [],
    }
    alias_map = {
        "科目": "科目",
        "辅导科目": "科目",
        "补习科目": "科目",
        "辅导内容": "科目",
        "年级": "科目",
        "学生年级": "科目",
        "年级科目": "科目",
        "年级性别科目": "科目",
        "学员年级": "科目",
        "学生": "科目",
        "学员": "科目",
        "课程": "科目",
        "地址": "地址",
        "地点": "地址",
        "上课地点": "地址",
        "上课地址": "地址",
        "位置": "地址",
        "区域": "地址",
        "上课区域": "地址",
        "小区": "地址",
        "家住": "地址",
        "情况": "情况",
        "学生情况": "情况",
        "学员情况": "情况",
        "基本情况": "情况",
        "要求": "要求",
        "老师要求": "要求",
        "教员要求": "要求",
        "师资要求": "要求",
        "教员": "要求",
        "老师": "要求",
        "时间": "时费",
        "上课时间": "时费",
        "辅导时间": "时费",
        "时间次数": "时费",
        "时费": "时费",
        "薪资": "时费",
        "薪水": "时费",
        "报酬": "时费",
        "课时报酬": "时费",
        "课时费": "时费",
        "费用": "时费",
        "课酬": "时费",
        "价格": "时费",
        "时间薪资": "时费",
    }

    current_key: Optional[str] = None
    for line in body_lines:
        stripped = line.strip()
        if not stripped:
            continue
        m = FIELD_TAG_RE.match(stripped)
        if m:
            raw_tag = (m.group(1) or m.group(2) or m.group(3) or m.group(4) or "").strip()
            val = (m.group(5) or "").strip()
            mapped = alias_map.get(raw_tag)
            if mapped:
                current_key = mapped
                if val:
                    fields[mapped].append(val)
            else:
                current_key = None
        elif current_key:
            fields[current_key].append(stripped)

    subject_raw = " ".join(fields["科目"]).strip()
    address_raw = " ".join(fields["地址"]).strip()
    situation_raw = " ".join(fields["情况"]).strip()
    requirement_raw = " ".join(fields["要求"]).strip()
    time_fee_raw = " ".join(fields["时费"]).strip()

    # 智能兜底提取：避免没有标准“「科目」「地址」”标签的单子在表格里显示“(见原文)”
    if not subject_raw:
        m_g = _FALLBACK_GRADE_RE.search(text)
        if m_g:
            subject_raw = m_g.group(0).strip(" ，,、:：")
        else:
            s_hits = list(dict.fromkeys(_FALLBACK_SUBJ_RE.findall(text)))
            if s_hits:
                subject_raw = "、".join(s_hits[:4])

    if not address_raw:
        m_l = _FALLBACK_LOC_RE.search(text)
        if m_l:
            address_raw = m_l.group(0).strip(" ，,、:：】」)")

    if not requirement_raw:
        # 兜底只从「标题行 + 要求段」里抓关键词，跳过「学员情况 / 学生情况」段。
        # 那一段常是学生自己的情况（有时还粘着下一条没写编号的单子），
        # 把它算成对老师的要求，会让一条根本没提 985 的单子被屏蔽词误杀。
        req_text = text
        m_sit = re.search(r"(?:学员情况|学生情况|学员基本信息)\s*[:：]", req_text)
        if m_sit:
            req_text = req_text[: m_sit.start()]
        req_hits = [k for k in _FALLBACK_REQ_HINTS if k in req_text]
        if req_hits:
            requirement_raw = "，".join(req_hits[:4])

    # 如果既没有编号，也没有识别到任何家教核心字段，则视为普通群聊闲聊消息，忽略
    has_structured_fields = any((subject_raw, address_raw, requirement_raw, time_fee_raw))
    if not order_id and not has_structured_fields:
        return None
    # 防止普通群友闲聊（只偶然提到一个地名或科目，没有时薪/要求/辅导相关词）被误收
    if not order_id and not any(fields.values()):
        tutor_clues = ("家教", "补习", "辅导", "试课", "时薪", "小时", "课酬", "报酬", "自报", "简历", "老师", "教员", "大学生")
        if sum(1 for c in tutor_clues if c in text) < 2:
            return None

    min_rate, max_rate, rate_display = parse_hourly_rate(time_fee_raw, text)
    gender_req = parse_teacher_gender_req(requirement_raw, text)

    return TutorOrder(
        order_id=order_id or "单条消息",
        header_tags=header_tags,
        subject_raw=subject_raw,
        address_raw=address_raw,
        situation_raw=situation_raw,
        requirement_raw=requirement_raw,
        time_fee_raw=time_fee_raw,
        raw_text=text,
        min_hourly_rate=min_rate,
        max_hourly_rate=max_rate,
        rate_display=rate_display,
        teacher_gender_req=gender_req,
        source_group=source_group,
    )


def _looks_like_order_block(block: str) -> bool:
    """判断一个分段是否包含家教单子核心字段，用于多单拆分校验。"""
    if not block or len(block.strip()) < 12:
        return False
    tag_hits = len(FIELD_TAG_RE.findall(block))
    if tag_hits >= 2:
        return True
    hints = (
        "科目", "年级", "地址", "地点", "要求", "时薪", "时费", "课酬", "报酬",
        "小时", "/h", "/H", "/2h", "一周", "每周", "一次", "大学生", "老师", "优先",
        "数学", "英语", "语文", "物理", "化学", "地理", "奥数", "网课", "1️⃣", "2️⃣",
    )
    return sum(1 for h in hints if h in block) >= 3


def _split_by_repeated_field_tags(text: str) -> List[str]:
    """
    当一条消息里没有编号、也没有空行，但连续出现多组「科目/年级/地址」等字段时，
    自动在每组新单子的起始字段处切分。
    """
    lines = text.splitlines()
    blocks: List[List[str]] = []
    cur: List[str] = []
    seen_core: set = set()
    first_core_tag: Optional[str] = None

    core_map = {
        "科目": "科目", "辅导科目": "科目", "年级": "科目", "学生年级": "科目", "年级科目": "科目", "学员年级": "科目",
        "地址": "地址", "地点": "地址", "上课地点": "地址", "上课地址": "地址", "位置": "地址", "区域": "地址",
    }

    for ln in lines:
        s = ln.strip()
        m = FIELD_TAG_RE.match(s) if s else None
        mapped_core: Optional[str] = None
        if m:
            raw_tag = (m.group(1) or m.group(2) or m.group(3) or m.group(4) or "").strip()
            mapped_core = core_map.get(raw_tag)

        # 遇到已经出现过的首个核心字段（例如又来一个「科目」或「地址」），说明是下一单
        if mapped_core and first_core_tag and mapped_core == first_core_tag and len(seen_core) >= 2:
            if cur:
                blocks.append(cur)
            cur = [ln]
            seen_core = {mapped_core}
        else:
            cur.append(ln)
            if mapped_core:
                if first_core_tag is None:
                    first_core_tag = mapped_core
                seen_core.add(mapped_core)

    if cur:
        blocks.append(cur)
    return ["\n".join(b).strip() for b in blocks if "\n".join(b).strip()]


def _split_chunk_without_dividers(chunk: str) -> List[str]:
    """对已去掉分割线的片段再按编号/序号/空行/重复字段拆分成独立单子。"""
    # 1. 强编号/标题切分（含前导 emoji 的 🌷🍭🍭GZ4165、💋💋20260077、广州家教1124C085 等）
    matches = list(ORDER_HEADER_RE.finditer(chunk))
    if len(matches) >= 2:
        blocks = []
        # 如果第一个编号前本身也有一段完整单子（例如没写编号的首单），一并保留
        prefix = chunk[: matches[0].start()].strip()
        if _looks_like_order_block(prefix):
            blocks.append(prefix)
        for i, m in enumerate(matches):
            start = m.start()
            end = matches[i + 1].start() if i + 1 < len(matches) else len(chunk)
            blk = chunk[start:end].strip()
            if blk:
                blocks.append(blk)
        return blocks

    # 2. 空行分段切分（多条单子全用空一行隔开）
    para_parts = [p.strip() for p in re.split(r"\n[ \t]*\n+", chunk) if p.strip()]
    if len(para_parts) >= 2 and sum(1 for p in para_parts if _looks_like_order_block(p)) >= 2:
        return para_parts

    # 3. 序号开头切分（1、... 2、... / ①... ②... / 【1】... 【2】...）
    enum_matches = list(ENUM_HEADER_RE.finditer(chunk))
    if len(enum_matches) >= 2:
        enum_blocks = []
        for i, m in enumerate(enum_matches):
            start = m.start()
            end = enum_matches[i + 1].start() if i + 1 < len(enum_matches) else len(chunk)
            blk = chunk[start:end].strip()
            if blk:
                enum_blocks.append(blk)
        if sum(1 for b in enum_blocks if _looks_like_order_block(b)) >= 2:
            return enum_blocks

    # 4. 无空行、无编号，但连续出现多组「科目/地址」字段
    tag_blocks = _split_by_repeated_field_tags(chunk)
    if len(tag_blocks) >= 2 and sum(1 for b in tag_blocks if _looks_like_order_block(b)) >= 2:
        return tag_blocks

    if len(matches) == 1:
        prefix = chunk[: matches[0].start()].strip()
        rest = chunk[matches[0].start() :].strip()
        if _looks_like_order_block(prefix) and _looks_like_order_block(rest):
            return [prefix, rest]
        return [rest]
    return [chunk.strip()]


def _split_message_into_blocks(message_text: str) -> List[str]:
    """
    两级级联拆单：
    第 1 级：先按任意重复符号/emoji 分割线（—— / --- / 🟥🟥🟥 / 🌿🌼🌿🌼 等）切开；
    第 2 级：对切开后的每一段再按编号、空行、序号、重复字段进一步拆细，彻底杜绝多单粘连！
    """
    div_parts = [p.strip() for p in DIVIDER_LINE_RE.split(message_text) if p.strip()]
    if len(div_parts) >= 2:
        results: List[str] = []
        for part in div_parts:
            results.extend(_split_chunk_without_dividers(part))
        return results
    return _split_chunk_without_dividers(message_text)


def split_and_parse_orders(message_text: str, source_group: str = "") -> List[TutorOrder]:
    """
    将一条（可能包含多个单子的）微信群消息拆分成 TutorOrder 列表。
    """
    if not message_text or not message_text.strip():
        return []

    raw_blocks = _split_message_into_blocks(message_text)
    orders: List[TutorOrder] = []
    auto_seq = 0
    for block in raw_blocks:
        order = _parse_single_block(block, source_group=source_group)
        if order:
            if order.order_id == "单条消息" and len(raw_blocks) > 1:
                auto_seq += 1
                order.order_id = f"单#{auto_seq}"
            orders.append(order)

    return orders


def merge_scrolled_pages(pages_bottom_to_top: List[str]) -> str:
    """
    将“从底部向上翻页”得到的多个屏幕 OCR 文本拼接成按时间从旧到新的连续文本，
    去除相邻两屏重叠的行，避免单子被屏幕边缘截断。
    """
    if not pages_bottom_to_top:
        return ""
    # 翻页顺序是从新到旧，反转后变为从旧到新（自然阅读顺序）
    ordered = list(reversed(pages_bottom_to_top))
    merged_lines: List[str] = []
    for page_text in ordered:
        lines = [ln.strip() for ln in page_text.splitlines() if ln.strip()]
        if not lines:
            continue
        if not merged_lines:
            merged_lines.extend(lines)
            continue

        # 寻找前文末尾与当前页开头的最大重叠行数
        tail = merged_lines[-12:]
        overlap = 0
        max_k = min(len(tail), len(lines))
        for k in range(max_k, 0, -1):
            if tail[-k:] == lines[:k]:
                overlap = k
                break
        merged_lines.extend(lines[overlap:])

    return "\n".join(merged_lines)
