# -*- coding: utf-8 -*-
"""
轻量级桌面右下角弹窗提醒（基于 Tkinter Toplevel + winsound）。
不依赖外部通知库，不受 Windows 专注助手/PowerShell 策略拦截，点击弹窗可直接唤起主窗口。
"""

from __future__ import annotations

import json
import threading
import time
import tkinter as tk
import urllib.error
import urllib.request
from typing import Callable, List, Optional, Sequence, Tuple

try:
    import winsound
except ImportError:
    winsound = None


def play_notify_sound() -> None:
    if winsound is not None:
        try:
            winsound.MessageBeep(winsound.MB_ICONASTERISK)
        except Exception:
            pass


def show_desktop_toast(
    parent: tk.Tk,
    title: str,
    body: str,
    on_click: Optional[Callable[[], None]] = None,
    duration_ms: int = 8000,
    play_sound: bool = True,
) -> None:
    """在屏幕右下角弹出置顶卡片提醒，若干秒后自动关闭。"""
    if play_sound:
        play_notify_sound()

    toast = tk.Toplevel(parent)
    toast.overrideredirect(True)
    toast.attributes("-topmost", True)
    try:
        toast.attributes("-alpha", 0.96)
    except Exception:
        pass

    width, height = 360, 118
    screen_w = parent.winfo_screenwidth()
    screen_h = parent.winfo_screenheight()
    x = screen_w - width - 20
    y = screen_h - height - 64
    toast.geometry(f"{width}x{height}+{x}+{y}")

    frame = tk.Frame(toast, bg="#1E293B", highlightbackground="#38BDF8", highlightthickness=2)
    frame.pack(fill=tk.BOTH, expand=True)

    header_row = tk.Frame(frame, bg="#1E293B")
    header_row.pack(fill=tk.X, padx=12, pady=(8, 2))

    title_lbl = tk.Label(
        header_row,
        text=title,
        bg="#1E293B",
        fg="#38BDF8",
        font=("Microsoft YaHei UI", 10, "bold"),
        anchor="w",
    )
    title_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

    close_btn = tk.Label(
        header_row,
        text="✕",
        bg="#1E293B",
        fg="#94A3B8",
        font=("Microsoft YaHei UI", 9, "bold"),
        cursor="hand2",
    )
    close_btn.pack(side=tk.RIGHT)

    body_lbl = tk.Label(
        frame,
        text=body,
        bg="#1E293B",
        fg="#F8FAFC",
        font=("Microsoft YaHei UI", 9),
        justify=tk.LEFT,
        anchor="nw",
        wraplength=width - 28,
    )
    body_lbl.pack(fill=tk.BOTH, expand=True, padx=12, pady=(2, 10))

    def _close(_event=None):
        try:
            toast.destroy()
        except Exception:
            pass

    def _clicked(_event=None):
        _close()
        if on_click:
            on_click()

    close_btn.bind("<Button-1>", _close)
    for widget in (frame, header_row, title_lbl, body_lbl):
        widget.bind("<Button-1>", _clicked)

    toast.after(duration_ms, _close)


# ==================== 企业微信群机器人（Webhook）手机推送 ====================

def _truncate_utf8(text: str, max_bytes: int = 3800) -> str:
    """按 UTF-8 字节长度安全截断，确保不超过企业微信 markdown 4096 字节上限。"""
    raw = text.encode("utf-8")
    if len(raw) <= max_bytes:
        return text
    cut = raw[:max_bytes].decode("utf-8", errors="ignore")
    return cut.rstrip() + "\n> ……（内容过长已自动截断）"


def send_wecom_markdown(
    webhook_url: str,
    markdown_content: str,
    timeout: float = 8.0,
) -> Tuple[bool, str]:
    """
    通过企业微信群机器人 Webhook 发送一条 Markdown 消息。
    返回 (ok, message)。纯 Python 标准库实现，零第三方依赖。
    """
    url = (webhook_url or "").strip()
    if not url:
        return False, "未填写企业微信 Webhook 地址"
    if not (url.startswith("https://") or url.startswith("http://")):
        return False, "Webhook 地址格式不正确（应以 https:// 开头）"

    safe_md = _truncate_utf8(markdown_content or "", 3800)
    payload = json.dumps(
        {"msgtype": "markdown", "markdown": {"content": safe_md}},
        ensure_ascii=False,
    ).encode("utf-8")

    req = urllib.request.Request(
        url,
        data=payload,
        headers={"Content-Type": "application/json; charset=utf-8"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body = resp.read().decode("utf-8", errors="replace")
        try:
            data = json.loads(body)
        except Exception:
            return False, f"返回格式异常：{body[:120]}"
        errcode = data.get("errcode", -1)
        if errcode == 0:
            return True, "发送成功"
        return False, f"企业微信返回错误 ({errcode})：{data.get('errmsg', '未知错误')}"
    except urllib.error.HTTPError as exc:
        return False, f"HTTP 错误 ({exc.code})：{exc.reason}"
    except urllib.error.URLError as exc:
        return False, f"网络连接失败：{exc.reason}"
    except Exception as exc:  # noqa: BLE001
        return False, f"发送异常：{exc}"


def format_order_wecom_card(
    order_id: str,
    district_label: str,
    address: str,
    subject: str,
    rate_display: str,
    requirement: str,
    source_group: str,
    captured_at: str,
    raw_text: str,
    hit_keywords: Optional[Sequence[str]] = None,
    is_manual: bool = False,
) -> str:
    """将单条家教单子格式化为企业微信 Markdown 卡片。"""
    kws = [k for k in (hit_keywords or []) if k]
    if is_manual:
        title = "📌 手动推送家教单"
    elif kws:
        title = f"🎓 蹲到高匹配新单（🔥 {'、'.join(kws[:4])}）"
    else:
        title = "🎓 蹲到符合条件的家教新单"

    addr_txt = (address or "").strip() or "（见原文）"
    subj_txt = (subject or "").strip() or "（见原文）"
    req_txt = (requirement or "").strip() or "未标明"
    grp_txt = (source_group or "").strip() or "未标明"
    rate_txt = (rate_display or "").strip() or "自报价/未标明"
    raw_lines = [ln.strip() for ln in (raw_text or "").strip().splitlines() if ln.strip()]
    quoted_raw = "\n".join(f"> {ln}" for ln in raw_lines) if raw_lines else "> （无原文）"

    lines = [
        f"### {title}",
        f"- **编号**：`{order_id or '无编号'}`",
        f"- **区域**：`{district_label or '其他/未标明'}` · {addr_txt[:60]}",
        f"- **科目 / 年级**：{subj_txt[:60]}",
        f"- **估算时薪**：<font color=\"warning\">**{rate_txt}**</font>",
        f"- **老师要求**：{req_txt[:80]}",
        f"- **来源群**：{grp_txt[:30]} · `{captured_at or '-'}`",
        "",
        "**完整原文：**",
        quoted_raw,
    ]
    return "\n".join(lines)


def format_batch_wecom_summary(
    items: Sequence[dict],
    total_count: int,
) -> str:
    """当单次新增超过合并阈值时，将多条新单合并为 1 条精选汇总卡片，防止手机刷屏与触发限频。"""
    show_list = list(items)[:8]
    lines = [
        f"### 🎓 本轮共蹲到 <font color=\"warning\">{total_count}</font> 条符合条件的新单",
        f"<font color=\"comment\">为避免刷屏，已自动合并为精选摘要（展示前 {len(show_list)} 条）：</font>",
        "",
    ]
    for idx, it in enumerate(show_list, start=1):
        kw_str = f" 🔥{'、'.join(it['kws'][:3])}" if it.get("kws") else ""
        lines.append(
            f"**{idx}. [{it['district']}] {it['subject'][:22]}** · "
            f"<font color=\"warning\">{it['rate']}</font>{kw_str}\n"
            f"> `{it['oid']}` · {it['address'][:36]} · {it['group'][:18]}"
        )
    if total_count > len(show_list):
        lines.append("")
        lines.append(f"<font color=\"comment\">其余 {total_count - len(show_list)} 条请回到电脑筛选器查看完整详情。</font>")
    return "\n".join(lines)


def push_wecom_messages_async(
    webhook_url: str,
    messages: Sequence[str],
    on_done: Optional[Callable[[int, int, str], None]] = None,
) -> None:
    """
    后台线程异步发送一条或多条企业微信消息（多条时自动间隔 3.2 秒，严格遵守每分钟 20 条限频）。
    完成后回调 on_done(success_count, fail_count, last_err)。
    """
    msg_list = [m for m in messages if m]
    if not msg_list:
        return

    def _run() -> None:
        ok_n = 0
        fail_n = 0
        last_err = ""
        for idx, md in enumerate(msg_list):
            if idx > 0:
                time.sleep(3.2)
            ok, msg = send_wecom_markdown(webhook_url, md)
            if ok:
                ok_n += 1
            else:
                fail_n += 1
                last_err = msg
        if on_done is not None:
            try:
                on_done(ok_n, fail_n, last_err)
            except Exception:
                pass

    threading.Thread(target=_run, daemon=True).start()
