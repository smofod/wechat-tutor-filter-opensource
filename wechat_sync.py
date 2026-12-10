# -*- coding: utf-8 -*-
"""微信消息快照同步（进程内版）

与 refresh_local.py 的区别：**不使用 subprocess**。

PyInstaller 打包后 sys.executable 指向 exe 本身，无法再用子进程去启动 .py 脚本；
因此这里把「探测目录 → 提取密钥 → 解密 → 导出」全部改为 import 调用，
exe 与源码模式共用同一套逻辑。

对外只有一个入口：
    ok, msg = refresh(log_fn)
"""
from __future__ import annotations

import csv
import hashlib
import importlib.util
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
from contextlib import redirect_stdout
from datetime import datetime
from pathlib import Path
from typing import Callable

LogFn = Callable[[str], None]

# 额外的脚本目录兜底：默认没有。开发时若把 wechat-export 放在项目外，
# 可用环境变量 WX_EXPORT_DIR 指向它；正常使用不需要设置。
_DEV_FALLBACK: Path | None = (
    Path(os.environ["WX_EXPORT_DIR"]).expanduser()
    if os.environ.get("WX_EXPORT_DIR", "").strip()
    else None
)

_KEY_TOOL = "wcdb_key_tool_windows.py"
_EXPORTER = "export_jiajiao.py"
# 由 wechat_paths.json 写进 os.environ 的变量，记住它们，
# 用户删掉配置项时好撤回（不会动用户在命令行自己设的环境变量）
_APPLIED_ENV: set[str] = set()

# 上次记录的账号「停了多久」才允许自动换号：3 天。
# 太短会把「另一个号刚好刷新了一下」当成活跃账号，读出来一个群都没有。
_STALE_SWITCH_SEC = 3 * 86400

# 最近一次失败的「可判定原因」，给界面做引导用（例如一键改成全部历史重试）
#   kind: empty_range（所选范围内没消息） / clock_skew（电脑时间不对） / other
_LAST_FAIL: dict = {}

# 最近一次成功刷新的「数据新鲜度」：
#   newest    读到的最后一条群消息（秒）
#   src       微信数据库最后一次写入（秒）
#   gap_days  src - newest 的天数（≥2 就值得提醒：库里明明有更新的消息没读到）
#   db_dir / dbs / merged  读的是哪个账号、几个库、有没有合并分片
_LAST_FRESH: dict = {}


def last_failure() -> dict:
    """最近一次 refresh 失败的原因（成功或未失败时返回空 dict）。"""
    return dict(_LAST_FAIL)


def last_freshness() -> dict:
    """最近一次成功刷新的数据新鲜度（没成功过返回空 dict）。"""
    return dict(_LAST_FRESH)


def error_code(exc: BaseException) -> str:
    """给异常算一个稳定的短码，方便远程对照。

    取「异常类型 + 出错代码位置」，所以同一个 bug 在别人电脑上也会给出同一个码；
    用户只要把码截图发来，就能直接定位到是哪一行炸的，不用靠猜。
    """
    tb = exc.__traceback__
    last = None
    while tb is not None:
        last = tb
        tb = tb.tb_next
    where = "?"
    if last is not None:
        code = last.tb_frame.f_code
        where = f"{os.path.basename(code.co_filename)}:{last.tb_lineno}"
    digest = hashlib.sha1(f"{type(exc).__name__}|{where}".encode()).hexdigest()[:6].upper()
    return f"E-{digest}"


def wechat_processes() -> list[tuple[int, int]]:
    """当前 Weixin.exe 进程 (pid, 内存KB)，仅用于诊断信息。

    单独实现一份而不是复用 keytool，是因为诊断要在「取密钥失败」时也能跑，
    不能依赖 keytool 模块能否正常加载。解析方式与 keytool 一致：
    按行 strip + csv.reader，避免 CRLF 让最后一个字段带上 \\r 和引号。
    """
    try:
        proc = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq Weixin.exe", "/FO", "CSV", "/NH"],
            capture_output=True,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, ValueError):
        return []
    raw = proc.stdout or b""
    text = ""
    for enc in ("mbcs", "utf-8", "gbk"):
        try:
            text = raw.decode(enc)
            break
        except (UnicodeDecodeError, LookupError):
            continue
    rows: list[tuple[int, int]] = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            row = next(csv.reader([line]))
        except (csv.Error, StopIteration):
            continue
        if len(row) < 2 or not row[1].strip().isdigit():
            continue
        mem = 0
        if len(row) >= 5:
            mem = int(re.sub(r"[^0-9]", "", row[4]) or 0)
        rows.append((int(row[1]), mem))
    return rows


def _fmt_ts(ts) -> str:
    """时间戳 → 可读文字；异常值也不抛异常。"""
    try:
        return datetime.fromtimestamp(int(ts)).strftime("%Y-%m-%d %H:%M")
    except (ValueError, OSError, OverflowError):
        return f"异常时间戳({ts})"


def app_dir() -> Path:
    """程序所在目录：exe 同目录，或源码所在目录。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def bundled_dir() -> Path:
    """PyInstaller 打包后的资源解压目录。"""
    return Path(getattr(sys, "_MEIPASS", str(app_dir())))


def scripts_dir() -> Path | None:
    """定位 wcdb_key_tool_windows.py / export_jiajiao.py 所在目录。"""
    candidates = [
        bundled_dir() / "wechat-export",
        app_dir() / "wechat-export",
        app_dir().parent / "wechat-export",
    ]
    if _DEV_FALLBACK is not None:
        candidates.append(_DEV_FALLBACK)
    for cand in candidates:
        if (cand / _KEY_TOOL).exists() and (cand / _EXPORTER).exists():
            return cand
    return None


def data_dir() -> Path:
    """可写数据目录：密钥、解密库、快照都放这里。"""
    env = os.environ.get("WX_DATA_DIR", "").strip()
    if env:
        d = Path(env)
    elif getattr(sys, "frozen", False):
        d = app_dir() / "data"
    else:
        d = scripts_dir() or app_dir()
    d.mkdir(parents=True, exist_ok=True)
    return d


class _Tee:
    """把脚本的 print 输出逐行转给日志回调。"""

    def __init__(self, log: LogFn) -> None:
        self._log = log
        self._pending = ""
        self._busy = False

    def write(self, s: str) -> int:
        if not s or self._busy:
            return len(s) if s else 0
        self._pending += s
        while "\n" in self._pending:
            line, self._pending = self._pending.split("\n", 1)
            if line.strip():
                self._emit(line.rstrip())
        return len(s)

    def flush(self) -> None:
        if self._pending.strip() and not self._busy:
            self._emit(self._pending.strip())
        self._pending = ""

    def _emit(self, line: str) -> None:
        # 防递归：若日志回调本身也往 stdout 打印（例如测试里直接传 print），
        # 输出会再次进入本对象，这里直接丢弃一层。
        self._busy = True
        try:
            self._log(line)
        finally:
            self._busy = False


def _load_module(name: str, path: Path):
    """从指定路径加载模块（exe 内脚本是 datas，不在 sys.path 上）。

    每次都强制重新加载：export_jiajiao 的 DEC/OUT 是模块级常量，
    复用旧模块会沿用上一次的路径。
    """
    sys.modules.pop(name, None)
    spec = importlib.util.spec_from_file_location(name, str(path))
    if spec is None or spec.loader is None:
        raise ImportError(f"无法加载模块：{path}")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def _active_score(db_storage: str) -> float:
    """账号活跃度：该账号所有 message_*.db 里最近的一次写入时间（越大越新）。

    只看 message_0.db 不够：微信 4.0 会把新消息写进 message_1/2…，
    只比 message_0 可能挑到一个「主库很旧、新分片在别处」的账号。
    """
    mdir = Path(db_storage) / "message"
    best = 0.0
    try:
        for p in mdir.glob("message_*.db"):
            try:
                best = max(best, p.stat().st_mtime)
            except OSError:
                continue
    except OSError:
        pass
    if best:
        return best
    try:
        return (mdir / "message_0.db").stat().st_mtime
    except OSError:
        return 0.0


def source_freshness(db_dir: str | None) -> float:
    """源库最后一次写入的时间戳（秒）。用来判断「解密出来的消息是不是过期了」。"""
    if not db_dir:
        return 0.0
    return float(_active_score(db_dir) or 0.0)


def _primary_score(db_storage: str) -> float:
    """账号「主库」的写入时间：选号时优先看这个。

    多号电脑上，另一个号可能只是刚好在后台刷新了一下（新分片有写入），
    但它未必有家教群。主库最近写过，才是「这个人平时在用这个号」的可靠信号。
    """
    try:
        return (Path(db_storage) / "message" / "message_0.db").stat().st_mtime
    except OSError:
        return 0.0


def _remembered_db_dir(keys_file: Path) -> str | None:
    """上次成功使用的数据目录（记录在 all_keys.json 的 _db_dir 字段）。"""
    try:
        if not keys_file.exists():
            return None
        data = json.loads(keys_file.read_text(encoding="utf-8"))
        d = data.get("_db_dir")
        if d and (Path(d) / "message").is_dir():
            return d
    except Exception:  # noqa: BLE001
        pass
    return None


def _collect_candidates(keytool) -> list[str]:
    """枚举本机所有账号的 db_storage（微信配置 + 常见安装路径）。"""
    cands: list[str] = []

    def _add(p: str | None) -> None:
        if p and p not in cands and (Path(p) / "message").is_dir():
            cands.append(p)

    try:
        _add(keytool.auto_detect_db_dir())
    except Exception:  # noqa: BLE001
        pass

    roots: list[Path] = [Path(c).parent.parent for c in list(cands)]  # .../xwechat_files
    home = Path.home()
    roots += [
        home / "Documents" / "xwechat_files",
        home / "Documents" / "WeChat Files",
        home / "微信" / "xwechat_files",
    ]
    for drive in "CDEFGHIJ":
        roots += [
            Path(f"{drive}:/xwechat_files"),
            Path(f"{drive}:/微信/xwechat_files"),
            Path(f"{drive}:/WeChat/xwechat_files"),
        ]

    for root in roots:
        try:
            if not root.is_dir():
                continue
            for sub in root.iterdir():
                _add(str(sub / "db_storage"))
        except Exception:  # noqa: BLE001
            continue
    return cands


def load_paths() -> tuple[dict | None, str]:
    """读程序目录下的 wechat_paths.json（可选，给朋友改配置用）。

    支持两个字段：
      db_dir        指定微信数据目录（电脑上有多个号时强制选某个）
      group_keyword 群名关键词，默认「家教」

    返回 (配置, 说明)：
      (dict, 文件路径)  读到了（可能是空 {}，表示用户清空了配置）
      (None, 错误说明)  文件在但读不了，调用方应提示并继续用默认
      ({}, "")          没有这个文件
    """
    seen: set[Path] = set()
    for p in (app_dir() / "wechat_paths.json", data_dir() / "wechat_paths.json"):
        try:
            key = p.resolve()
        except OSError:
            key = p
        if key in seen:
            continue
        seen.add(key)
        if not p.exists():
            continue
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            return None, f"{p.name} 读不了（{exc}），本次按默认设置继续"
        if not isinstance(data, dict):
            return None, f"{p.name} 内容不是 {{...}} 格式，本次按默认设置继续"
        return data, str(p)
    return {}, ""


def save_paths(updates: dict) -> Path:
    """把几项配置合并进 wechat_paths.json（保留文件里其它字段）。

    值为 None / "" / [] / {} 表示删掉该项。程序目录不可写时写到 data 目录。
    """
    cur, where = load_paths()
    data = dict(cur or {})
    for k, v in (updates or {}).items():
        if v in (None, "", [], {}):
            data.pop(k, None)
        else:
            data[k] = v
    text = json.dumps(data, ensure_ascii=False, indent=2)
    target = Path(where) if where else (app_dir() / "wechat_paths.json")
    try:
        target.write_text(text, encoding="utf-8")
    except OSError:
        target = data_dir() / "wechat_paths.json"
        target.write_text(text, encoding="utf-8")
    return target


def pinned_groups() -> list[dict]:
    """当前手动选定的群：[{"id":..., "name":...}]；没选过返回空列表。"""
    data, _ = load_paths()
    if not isinstance(data, dict):
        return []
    ids = data.get("group_ids")
    names = data.get("group_names")
    names = names if isinstance(names, dict) else {}
    if not isinstance(ids, list):
        return []
    out = []
    for i in ids:
        i = str(i).strip()
        if i:
            out.append({"id": i, "name": str(names.get(i) or "")})
    return out


def save_pinned_groups(groups: list[dict] | None) -> Path:
    """保存手动选定的群；传 None 或空列表表示恢复按关键词自动匹配。"""
    groups = [g for g in (groups or []) if str(g.get("id") or "").strip()]
    if not groups:
        return save_paths({"group_ids": None, "group_names": None})
    return save_paths({
        "group_ids": [str(g["id"]).strip() for g in groups],
        "group_names": {str(g["id"]).strip(): str(g.get("name") or "") for g in groups},
    })


def list_groups(
    log: LogFn,
    days: int = 30,
    cutoff_ts: int | None = None,
) -> tuple[bool, object]:
    """列出本机微信所有群 + 最近消息时间 + 范围内条数（给「群管理」界面）。

    返回 (True, list[dict]) 或 (False, 中文错误说明)。
    """
    return refresh(log, days=days, cutoff_ts=cutoff_ts, list_only=True)


def find_db_dir(keytool, keys_file: Path | None = None) -> tuple[str | None, str]:
    """定位微信数据库目录，返回 (路径, 选择依据)。

    优先级：
      1. 环境变量 WX_DB_DIR（wechat_paths.json 里写死的也算，用户明确指定）
      2. 自动探测；多账号时选最近有写入的那个（当前活跃账号）
      3. all_keys.json 里记录的 _db_dir（上次用过的）

    注意 3 排在 2 之后：以前「上次记录的目录」优先级最高，一旦那个账号不再收消息
    （换了微信号、或记录的是旧目录），程序会一直读旧数据，表现就是
    「微信天天有新消息，工具却停在某一天」。现在只在它仍然是最新时才复用。
    """
    env = os.environ.get("WX_DB_DIR", "").strip()
    if env and (Path(env) / "message").is_dir():
        return env, "环境变量 WX_DB_DIR"

    cands = _collect_candidates(keytool)
    remembered = _remembered_db_dir(keys_file) if keys_file is not None else None
    if remembered and remembered not in cands:
        cands = [remembered] + cands
    if not cands:
        return None, "未找到"

    best = max(cands, key=_active_score)
    if not remembered:
        if len(cands) == 1:
            return best, "自动探测（唯一账号）"
        return best, f"自动探测（{len(cands)} 个账号，选最近活跃的）"

    score_best = _active_score(best)
    score_old = _active_score(remembered)
    # 只有「记录的账号明显停了」才换：另一个号可能只是刚好在登录/刷新，
    # 但它未必有家教群（多号电脑上换错号比读旧数据更麻烦）。
    if best == remembered or score_best - score_old < _STALE_SWITCH_SEC:
        return remembered, "上次记录的数据目录"
    stale_days = max(0, int((score_best - score_old) / 86400))
    return best, (
        f"自动切换（上次记录的账号已经 {stale_days} 天没有新消息，"
        "改读最近活跃的那个）"
    )


def refresh(
    log: LogFn,
    should_cancel: Callable[[], bool] | None = None,
    days: int = 30,
    cutoff_ts: int | None = None,
    group_ids: list[str] | None = None,
    list_only: bool = False,
) -> tuple[bool, object]:
    """执行一次完整同步。返回 (是否成功, 说明或快照路径)。

    days: 只导出最近 N 天的群消息（0 = 全部历史）。
    cutoff_ts: 绝对时间下界（秒级时间戳），优先于 days；用于「今天」这种
        对齐到 0 点、而不是「最近 24 小时」的范围。0/None 表示不限制。
    group_ids: 手动选定的群（@chatroom id）。传 [] 表示恢复按关键词自动匹配。
    list_only: 只列群、不导出消息，成功时第二项是群列表（list[dict]）。
    should_cancel 返回 True 时尽早中止，返回 (False, "CANCELLED")。
    中止点都放在「写快照之前」，因此取消不会破坏已有快照。
    """
    sdir = scripts_dir()
    _LAST_FAIL.clear()
    if not sdir:
        return False, (
            "找不到 wechat-export 脚本目录\n"
            "（需要 wcdb_key_tool_windows.py 与 export_jiajiao.py 两个文件）"
        )

    def _cancelled() -> bool:
        try:
            return bool(should_cancel and should_cancel())
        except Exception:  # noqa: BLE001
            return False

    if _cancelled():
        return False, "CANCELLED"

    ddir = data_dir()
    keys = ddir / "all_keys.json"
    dec = ddir / "decrypted"
    out = ddir / "out_jiajiao"

    # 可选配置：程序目录下的 wechat_paths.json（群关键词 / 指定账号）
    paths, paths_where = load_paths()
    if paths is None:
        log(f"[配置] {paths_where}")
    elif paths_where:
        log(f"[配置] 读到 {paths_where}")
        kw = str(paths.get("group_keyword") or "").strip()
        if kw:
            os.environ["WX_GROUP_KEYWORD"] = kw
            _APPLIED_ENV.add("WX_GROUP_KEYWORD")
            log(f"[配置] 群名关键词改为「{kw}」")
        elif "WX_GROUP_KEYWORD" in _APPLIED_ENV:
            # 文件里删掉了这一项：撤掉上次由文件设置的值，回到默认「家教」
            os.environ.pop("WX_GROUP_KEYWORD", None)
            _APPLIED_ENV.discard("WX_GROUP_KEYWORD")
            log("[配置] 群名关键词已恢复默认「家教」")
        forced = str(paths.get("db_dir") or "").strip()
        if forced:
            if not (Path(forced) / "message").is_dir():
                return False, (
                    "wechat_paths.json 里指定的 db_dir 不对：\n"
                    f"  {forced}\n"
                    "这个目录下没有 message 子目录，不是微信的 db_storage。\n"
                    "请到微信「设置 → 文件管理」查看实际路径，或把这一行删掉让程序自动找。"
                )
            os.environ["WX_DB_DIR"] = forced
            _APPLIED_ENV.add("WX_DB_DIR")
            log(f"[配置] 指定微信数据目录：{forced}")
        elif "WX_DB_DIR" in _APPLIED_ENV:
            os.environ.pop("WX_DB_DIR", None)
            _APPLIED_ENV.discard("WX_DB_DIR")
            log("[配置] 已取消指定的微信数据目录，回到自动探测")

    # 手动选定的群：参数优先，其次 wechat_paths.json 里的 group_ids。
    # 有值时完全按这个列表导出，不再看群名关键词。
    pinned: list[str] = []
    if group_ids is not None:
        pinned = [str(x).strip() for x in group_ids if str(x).strip()]
    elif paths:
        raw_ids = paths.get("group_ids")
        if isinstance(raw_ids, list):
            pinned = [str(x).strip() for x in raw_ids if str(x).strip()]
    if pinned:
        os.environ["WX_GROUP_IDS"] = ",".join(pinned)
        _APPLIED_ENV.add("WX_GROUP_IDS")
        log(f"[配置] 只读取手动选定的 {len(pinned)} 个群（不按关键词匹配）")
    elif "WX_GROUP_IDS" in _APPLIED_ENV:
        os.environ.pop("WX_GROUP_IDS", None)
        _APPLIED_ENV.discard("WX_GROUP_IDS")
        log("[配置] 已取消手动选群，恢复按群名关键词匹配")

    db_dir: str | None = None
    # 当前生效的群名关键词（错误提示里要说实际用的词，不能写死「家教」）
    kw_now = (os.environ.get("WX_GROUP_KEYWORD") or "家教").strip() or "家教"
    tee = _Tee(log)
    try:
        with redirect_stdout(tee):
            keytool = _load_module("wcdb_key_tool_windows", sdir / _KEY_TOOL)

            db_dir, why = find_db_dir(keytool, keys)
            if not db_dir:
                return False, (
                    "找不到微信数据目录。\n"
                    "· 请确认微信已登录，并至少打开过一次聊天窗口\n"
                    "· 本工具只支持微信 4.0 及以上（3.9 及更早版本读不了）\n"
                    "· 微信装在别的盘也能自动找到，不用手动改路径"
                )
            log(f"微信数据目录（{why}）：{db_dir}")
            if _cancelled():
                return False, "CANCELLED"

            ok_decrypt = False
            if keys.exists():
                log("用已缓存密钥解密（增量：只重解有变化的库）…")
                res = keytool.decrypt_all(
                    str(db_dir),
                    str(dec),
                    str(keys),
                    incremental=True,
                    should_cancel=_cancelled,
                )
                if res.get("cancelled"):
                    return False, "CANCELLED"
                # 全部跳过也算成功：数据都在，只是没有库需要重解
                ok_decrypt = (res.get("success", 0) + res.get("skipped", 0)) > 0
                if res.get("skipped"):
                    log(
                        f"增量解密：重解 {res.get('success', 0)} 个，"
                        f"跳过 {res['skipped']} 个未变化的库"
                        f"（省 {res.get('skipped_bytes', 0) / 1048576:.1f}MB）"
                    )
                if not ok_decrypt:
                    log("缓存密钥已失效，准备重新提取…")
                    keys.unlink(missing_ok=True)

            if not keys.exists():
                log("从微信进程内存提取密钥（需要微信已登录）…")
                keytool._scan_memory_raw_key(str(db_dir), str(keys))
                if not keys.exists():
                    return False, (
                        "密钥提取失败：请确认微信已登录并保持运行，然后重试。\n"
                        "若仍失败：右键「微信家教筛选器.exe」→「以管理员身份运行」再试。\n"
                        "（读取微信进程内存取密钥，个别电脑需要管理员权限）"
                    )
                res = keytool.decrypt_all(
                    str(db_dir),
                    str(dec),
                    str(keys),
                    incremental=True,
                    should_cancel=_cancelled,
                )
                if res.get("cancelled"):
                    return False, "CANCELLED"
                ok_decrypt = (res.get("success", 0) + res.get("skipped", 0)) > 0

            if not ok_decrypt:
                return False, "数据库解密失败，旧快照保持不变。"

            if _cancelled():
                return False, "CANCELLED"

            # 导出脚本在 import 时读取这几个环境变量
            os.environ["WX_DEC_DIR"] = str(dec)
            os.environ["WX_OUT_DIR"] = str(out)
            os.environ["WX_MSG_DAYS"] = str(int(days) if days is not None else 30)
            # 绝对下界优先：「今天」要卡在 0 点，不能按 24 小时算
            cutoff = 0
            if cutoff_ts:
                cutoff = int(cutoff_ts)
            elif days and int(days) > 0:
                cutoff = int(time.time()) - int(days) * 86400
            os.environ["WX_CUTOFF_TS"] = str(cutoff)
            if cutoff:
                log(
                    f"只读取 {datetime.fromtimestamp(cutoff):%Y-%m-%d %H:%M} 之后的群消息"
                    "（更早的不解压，速度更快）"
                )
            else:
                log("读取全部历史群消息（未设时间窗）")
            exporter = _load_module("export_jiajiao", sdir / _EXPORTER)

            # 「群管理」界面：只列群，不动快照
            if list_only:
                return True, exporter.list_groups()

            # 先备份旧快照：万一这次选错了账号（0 个群），不能让旧数据被空文件覆盖
            snapshot = out / "messages.js"
            backup = out / "messages.js.prev"
            if snapshot.exists():
                shutil.copy2(snapshot, backup)

            if _cancelled():
                return False, "CANCELLED"

            n_groups, n_msgs = (exporter.main() or (0, 0))[:2]
            if not n_groups:
                if backup.exists():
                    shutil.copy2(backup, snapshot)
                diag = getattr(exporter, "LAST_DIAG", {}) or {}
                newest = int(diag.get("newest") or 0)
                now = int(time.time())
                # ① 有时间窗，而这个账号最新的消息都早于起点：
                #    这正是「只有全部历史有反应、其他天数没反应」的典型原因
                if cutoff and newest and newest < cutoff:
                    clock_bad = now - newest > 400 * 86400
                    _LAST_FAIL.update({
                        "kind": "clock_skew" if clock_bad else "empty_range",
                        "newest": newest,
                        "cutoff": cutoff,
                    })
                    tail = (
                        "\n\n⚠️ 另外：这台电脑的日期可能不准"
                        f"（现在显示 {_fmt_ts(now)}），建议先同步一下 Windows 时间。"
                        if clock_bad else ""
                    )
                    return False, (
                        f"「{_fmt_ts(cutoff)} 之后」这段时间里没有任何群消息。\n\n"
                        f"这个微信账号最新的群消息是 {_fmt_ts(newest)}，"
                        "比你选的起点还早，所以一条都读不到。\n\n"
                        "· 想读这些旧消息：把「读取范围」改成「全部历史」\n"
                        "· 想读最新的：先在微信里打开一下群聊，让新消息落盘，再刷新"
                        + tail
                    )
                # ② 最新消息比「现在」还晚一天以上 → 电脑时间跑快了
                if cutoff and newest and newest > now + 86400:
                    _LAST_FAIL.update({
                        "kind": "clock_skew", "newest": newest, "cutoff": cutoff,
                    })
                    return False, (
                        "这台电脑的系统时间可能不准。\n\n"
                        f"按现在的时间算，读取起点是 {_fmt_ts(cutoff)}，"
                        f"但数据库里最新的消息是 {_fmt_ts(newest)}。\n\n"
                        "请右键任务栏的时间 →「调整日期和时间」→ 立即同步，然后再刷新。"
                    )
                _LAST_FAIL.update({"kind": "other"})
                return False, (
                    f"没有发现任何群消息（当前账号：{db_dir}）。\n"
                    f"程序按群名含「{kw_now}」来找群，可能一个都没匹配上。\n"
                    "· 最直接的办法：点界面上的「👥 群管理」，\n"
                    "  里面列出本机所有群和每个群最近一条消息的时间，\n"
                    "  勾上要读的群保存即可（不用再手写配置文件）。\n"
                    "· 如果家教群在另一个微信号上：在微信里切换到那个号再刷新。\n"
                    "旧快照已保留，未被覆盖。"
                )
            log(f"已导出 {n_groups} 个群 / {n_msgs} 条消息")

    except SystemExit as exc:
        if exc.code == 2:
            _LAST_FAIL.update({"kind": "no_group"})
            return False, (
                f"这个微信账号里没有找到群名含「{kw_now}」的群。\n"
                f"当前账号：{db_dir or '未知'}\n"
                "· 点界面上的「👥 群管理」，可以直接看到本机所有群，\n"
                "  勾上要读的群保存即可（群名不带「家教」也能选）。\n"
                "· 家教群在另一个微信号上：在微信里切换到那个号再刷新。\n"
                "旧快照已保留，未被覆盖。"
            )
        return False, f"同步中止（退出码 {exc.code}），旧快照保持不变。"
    except Exception as exc:  # noqa: BLE001
        import traceback

        log(traceback.format_exc(limit=3))
        code = error_code(exc)
        log(f"[错误码] {code}（截图这个码就能定位到出问题的位置）")
        _LAST_FAIL.update({"kind": "error", "code": code})
        return False, (
            f"同步出错：{exc}\n\n"
            f"错误码：{code}\n"
            "这一步没有读到任何聊天内容，旧快照也还在。\n\n"
            "怎么报给我：切到「📜 日志」页 → 点「📋 一键诊断」→\n"
            "把生成的 zip 发过来（里面只有环境信息和流程记录，没有聊天内容）。"
        )
    finally:
        tee.flush()

    snapshot = out / "messages.js"
    if not snapshot.exists():
        return False, f"导出后仍找不到快照：{snapshot}"

    # ---- 新鲜度自检：源库最后写入时间 vs 读到的最后一条消息 ----
    # 微信天天有新消息、但工具停在旧日期，说明「读到的」比「库里有的」旧：
    # 要么读错了账号，要么新消息在别的分片/没解密。这里直接把它算出来告诉用户。
    try:
        diag = getattr(exporter, "LAST_DIAG", {}) or {}
        newest = int(diag.get("newest") or 0)
        src = source_freshness(db_dir)
        gap_days = 0
        if newest and src:
            gap_days = int((src - newest) // 86400)
        _LAST_FRESH.clear()
        _LAST_FRESH.update({
            "newest": newest,
            "src": int(src or 0),
            "gap_days": gap_days,
            "db_dir": db_dir or "",
            "dbs": int(diag.get("dbs") or 0),
            "merged": int(diag.get("merged") or 0),
        })
        if gap_days >= 2:
            log(
                f"[提醒] 微信数据库最后写入 {_fmt_ts(src)}，"
                f"但读到的最后一条群消息是 {_fmt_ts(newest)}，差了 {gap_days} 天"
            )
    except Exception:  # noqa: BLE001
        pass

    size_mb = snapshot.stat().st_size / 1024 / 1024
    return True, f"{snapshot}（{size_mb:.0f} MB）"


def snapshot_paths() -> list[Path]:
    """快照候选路径（新→旧优先级，已去重）。"""
    ddir = data_dir()
    sdir = scripts_dir()
    raw = [ddir / "out_jiajiao" / "messages.js"]
    if sdir:
        raw.append(sdir / "out_jiajiao" / "messages.js")
        raw.append(sdir / "out" / "messages.js")

    seen: set[str] = set()
    out: list[Path] = []
    for p in raw:
        key = str(p).lower()
        if key not in seen:
            seen.add(key)
            out.append(p)
    return out
