"""导出家教群消息快照（供「微信家教筛选器」使用）

数据源：message_0.db 的 Msg_<md5(username)> 表
  message_content  TEXT/BLOB，WCDB_CT_message_content=4 时为 zstd 压缩
  解压后格式为 "<发送人wxid>:<正文>"，需剥掉前缀
  real_sender_id  → Name2Id 的 rowid → username

群的选择：默认按群名关键词「家教」自动发现（任何电脑都适用），
也可用环境变量 WX_GROUP_IDS 手动指定（逗号分隔的 @chatroom id）。
"""
import hashlib
import json
import os
import re
import sqlite3
import time
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import zstandard

BASE = Path(__file__).parent
DEC = Path(os.environ.get("WX_DEC_DIR", "").strip() or (BASE / "decrypted_alt"))
OUT = Path(os.environ.get("WX_OUT_DIR", "").strip() or (BASE / "out_jiajiao"))
GROUP_KEYWORD = os.environ.get("WX_GROUP_KEYWORD", "家教").strip() or "家教"
GROUP_IDS_ENV = os.environ.get("WX_GROUP_IDS", "").strip()
# 只导出最近 N 天的消息（0 = 全部历史）。家教单时效性强，旧消息既占体积又拖慢解析。
try:
    MSG_DAYS = int(os.environ.get("WX_MSG_DAYS", "30").strip() or "30")
except ValueError:
    MSG_DAYS = 30
# 绝对下界（秒级时间戳）：由上层算好传进来，「今天」这种要卡在 0 点而不是 24 小时
try:
    CUTOFF_TS = int(os.environ.get("WX_CUTOFF_TS", "0").strip() or "0")
except ValueError:
    CUTOFF_TS = 0
# 只列群、不导出消息（给界面「群管理」用）
LIST_MODE = os.environ.get("WX_LIST_GROUPS", "").strip() not in ("", "0", "false", "False")

TYPE_MAP = {
    1: "文本", 3: "图片", 34: "语音", 42: "名片", 43: "视频",
    47: "表情", 48: "位置", 49: "链接/文件", 10000: "系统", 10002: "撤回",
}

GROUP_IDS: list[str] = []

# 本次导出的诊断信息，供上层（wechat_sync）在「0 条」时解释原因：
#   cutoff  读取起点（秒级时间戳，0=不限）
#   newest  这个账号最新的群消息时间（秒级，0=未知）
#   groups / msgs  实际导出的群数与条数
#   unit_fixed     有几个表的时间戳不是秒（已自动换算）
LAST_DIAG: dict = {}


def _fmt_ts(ts) -> str:
    """时间戳 → 可读文字，异常值不抛异常（对方电脑时间错乱时也能打印）。"""
    try:
        return datetime.fromtimestamp(int(ts)).strftime("%Y-%m-%d %H:%M")
    except (ValueError, OSError, OverflowError):
        return f"异常时间戳({ts})"


def _ts_divisor(max_ts: int) -> int:
    """按最大值判断该表时间戳单位，返回换算成「秒」要除的数。

    微信不同版本/不同机器上 create_time 可能是秒、毫秒甚至微秒，
    统一按秒处理，避免「按天过滤后一条都取不到」这种诡异问题。
    """
    if max_ts >= 100_000_000_000_000:  # >= 1e14 → 微秒
        return 1_000_000
    if max_ts >= 100_000_000_000:  # >= 1e11 → 毫秒
        return 1_000
    return 1


def resolve_group_ids(cd) -> list[str]:
    """决定导出哪些群：优先 WX_GROUP_IDS，否则按群名关键词自动发现。"""
    if GROUP_IDS_ENV:
        ids = [x.strip() for x in GROUP_IDS_ENV.split(",") if x.strip()]
        print(f"[群] 使用手动指定的 {len(ids)} 个群")
        return ids

    rows = cd.execute(
        "select username, coalesce(nullif(trim(remark),''), nick_name) from contact "
        "where username like '%@chatroom'"
    ).fetchall()
    hits = [(u, n or "") for u, n in rows if GROUP_KEYWORD in (n or "")]
    print(f"[群] 按关键词「{GROUP_KEYWORD}」自动发现 {len(hits)} 个群：")
    for _u, n in hits:
        print(f"      - {n}")
    return [u for u, _ in hits]

_dctx = zstandard.ZstdDecompressor()


def decode_content(blob, ct):
    """解压 + 解码 + 剥发送人前缀"""
    if blob is None:
        return ""
    if isinstance(blob, str):
        return blob
    raw = blob
    if ct == 4:
        try:
            raw = _dctx.decompress(blob, max_output_size=8 << 20)
        except zstandard.ZstdError:
            return ""
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("utf-8", "replace")


def strip_prefix(text, sender):
    """去掉开头的 '<发送人>:' 前缀"""
    if sender and text.startswith(sender + ":"):
        text = text[len(sender) + 1:]
        if text.startswith("\n"):
            text = text[1:]
        return text
    m = re.match(r"^(wxid_[A-Za-z0-9]+|[A-Za-z0-9_-]+@chatroom):\n?", text)
    if m:
        return text[m.end():]
    return text


def app_title(text):
    """从 app 消息 XML 里抽标题，抽不到就给个标签"""
    m = re.search(r"<title>(.*?)</title>", text, re.S)
    if m:
        return "[" + m.group(1).strip()[:80] + "]"
    m = re.search(r"<des>(.*?)</des>", text, re.S)
    if m:
        return "[" + m.group(1).strip()[:80] + "]"
    return None


def _txt(v) -> str:
    """数据库里偶尔是 bytes，统一成 str，避免字典查不到。"""
    if isinstance(v, bytes):
        return v.decode("utf-8", "replace")
    return str(v or "")


def _message_db_files(dec: Path) -> list[Path]:
    """列出 message/message_0.db、message_1.db … 全部消息库。

    微信 4.0 在群多/消息多时会拆成多个 message_N.db，每个库只放一部分会话。
    只读 message_0.db 会漏掉别的库里的群，表现就是「新消息明明有，工具却只看到旧的」。
    """
    d = dec / "message"
    if not d.is_dir():
        return []
    pat = re.compile(r"^message_(\d+)\.db$")
    items = []
    for p in d.iterdir():
        m = pat.match(p.name)
        if m and p.is_file():
            items.append((int(m.group(1)), p))
    return [p for _, p in sorted(items)]


def _index_messages(dbs: list[Path]):
    """把所有消息库里的 Msg_<md5> 表建索引：md5 -> [(库路径, 表名), ...]。

    同一个会话的表**可能出现在多个 message_N.db 里**：微信 4.0 会按容量/时间
    把消息分片，迁移/备份后也可能留下同名表。以前这里只保留第一个命中，
    结果只读到最老的那一片——表现就是「明明每天都有新消息，工具却停在某一天」。
    所以现在保留全部命中，导出时逐个库读出来再合并去重。
    """
    conns: dict[Path, sqlite3.Connection] = {}
    tbl_index: dict[str, list[tuple[Path, str]]] = {}
    id2user_by_db: dict[Path, dict] = {}
    for p in dbs:
        try:
            c = sqlite3.connect(p)
            tbls = [r[0] for r in c.execute(
                "select name from sqlite_master where type='table' and name like 'Msg_%'")]
        except sqlite3.Error:
            continue
        conns[p] = c
        for t in tbls:
            tbl_index.setdefault(t[4:], []).append((p, t))
        try:
            id2user_by_db[p] = {rid: u for rid, u in c.execute(
                "select rowid, user_name from Name2Id")}
        except sqlite3.Error:
            id2user_by_db[p] = {}
    fallback = next((m for m in id2user_by_db.values() if m), {})
    for p in list(id2user_by_db):
        if not id2user_by_db[p]:
            id2user_by_db[p] = fallback
    return conns, tbl_index, id2user_by_db


def _table_divisor(mdb, t: str) -> int:
    """看这张表的时间戳单位（只抽 3 行，不做全表 max，避免大账号变慢）。"""
    try:
        sample = [int(r[0]) for r in mdb.execute(
            f'select create_time from "{t}" where create_time > 0 limit 3').fetchall()]
    except (sqlite3.Error, TypeError, ValueError):
        sample = []
    return _ts_divisor(max(sample) if sample else 0)


def list_groups() -> list[dict]:
    """列出所有群 + 最近一条消息时间 + 所选范围内条数（按最近消息倒序）。

    最近消息时间优先取 session.db 的 SessionTable.last_timestamp（一次查询拿到全部，
    不用逐表扫），拿不到才退回 max(create_time)。
    """
    dbs = _message_db_files(DEC)
    conns, tbl_index, _ = _index_messages(dbs)
    cutoff = CUTOFF_TS if CUTOFF_TS > 0 else (
        int(time.time()) - MSG_DAYS * 86400 if MSG_DAYS > 0 else 0
    )

    last_by_user: dict[str, int] = {}
    sp = DEC / "session" / "session.db"
    if sp.exists():
        try:
            s = sqlite3.connect(sp)
            for u, ts in s.execute("select username, last_timestamp from SessionTable"):
                last_by_user[_txt(u)] = int(ts or 0)
            s.close()
        except (sqlite3.Error, TypeError, ValueError):
            pass

    cd = sqlite3.connect(DEC / "contact" / "contact.db")
    rows = cd.execute(
        "select username, coalesce(nullif(trim(remark),''), nick_name) from contact "
        "where username like '%@chatroom'"
    ).fetchall()

    out = []
    for u, name in rows:
        u = _txt(u)
        name = (name or "").strip() or u
        hit = tbl_index.get(hashlib.md5(u.encode()).hexdigest()) or []
        last = int(last_by_user.get(u) or 0)
        cnt = 0
        for p, t in hit:
            mdb = conns[p]
            div = _table_divisor(mdb, t)
            # 表里真实的最新一条：session.db 有时比消息表旧（会话表没来得及写），
            # 所以这里不轻信 last_timestamp，两边取大。
            shard_last = 0
            try:
                mx = int(mdb.execute(f'select max(create_time) from "{t}"').fetchone()[0] or 0)
                shard_last = mx // div
            except (sqlite3.Error, TypeError, ValueError):
                pass
            last = max(last, shard_last)
            if not cutoff:
                try:
                    cnt += mdb.execute(f'select count(*) from "{t}"').fetchone()[0]
                except sqlite3.Error:
                    pass
            elif shard_last and shard_last < cutoff:
                pass  # 这个库里最近消息都早于起点，不用查表
            else:
                try:
                    cnt += mdb.execute(
                        f'select count(*) from "{t}" where create_time >= ?',
                        (cutoff * div,)).fetchone()[0]
                except sqlite3.Error:
                    pass
        out.append({
            "id": u,
            "name": name,
            "last": int(last),
            "count": int(cnt or 0),
            "has_table": bool(hit),
        })
    out.sort(key=lambda x: (-x["last"], x["name"]))
    return out


def main():
    dbs = _message_db_files(DEC)
    if not dbs:
        print(f"[ERROR] 找不到已解密的数据库：{DEC}")
        print("        请先完成「提取密钥 + 解密」步骤。")
        raise SystemExit(2)

    if LIST_MODE:
        OUT.mkdir(parents=True, exist_ok=True)
        groups = list_groups()
        (OUT / "group_list.json").write_text(
            json.dumps(groups, ensure_ascii=False), encoding="utf-8")
        print(f"[群] 共 {len(groups)} 个群，列表已写入 {OUT / 'group_list.json'}")
        return 0, 0

    OUT.mkdir(parents=True, exist_ok=True)
    if len(dbs) > 1:
        print(f"[库] 共 {len(dbs)} 个消息库：{', '.join(p.name for p in dbs)}")
    conns, tbl_index, id2user_by_db = _index_messages(dbs)
    cd = sqlite3.connect(DEC / "contact" / "contact.db")

    global GROUP_IDS
    GROUP_IDS = resolve_group_ids(cd)
    if not GROUP_IDS:
        print(f"[ERROR] 没有找到群名包含「{GROUP_KEYWORD}」的群。")
        print("        可修改群名关键词，或用环境变量 WX_GROUP_IDS 手动指定。")
        raise SystemExit(2)

    disp = {}
    for username, nick, remark in cd.execute("select username, nick_name, remark from contact"):
        d = (remark or "").strip() or (nick or "").strip()
        if d:
            disp[username] = d
    group_name = dict(cd.execute(
        "select username, coalesce(nullif(trim(remark),''), nick_name) from contact "
        "where username like '%@chatroom'"))

    def show(u):
        return disp.get(u) or (group_name.get(u) or (u.split("@")[0][-10:] if u else "?"))

    sessions = {}
    unresolved = Counter()
    # 时间窗：只取 create_time >= cutoff 的行，SQL 层就过滤掉旧消息，
    # 省掉逐条 zstd 解压（历史消息越多，省得越多）
    cutoff = CUTOFF_TS if CUTOFF_TS > 0 else (
        int(time.time()) - MSG_DAYS * 86400 if MSG_DAYS > 0 else 0
    )
    if cutoff:
        print(f"[时间] 只导出 {_fmt_ts(cutoff)} 之后的消息")
    else:
        print("[时间] 导出全部历史消息（未设时间窗）")

    newest_sec = 0  # 全部群表里最新的一条消息（秒级）
    unit_fixed = 0  # 时间戳单位不是秒、被自动换算过的表数
    merged_groups = 0  # 消息分散在多个库、被合并过的群数
    for gid in GROUP_IDS:
        h = hashlib.md5(gid.encode()).hexdigest()
        hits = tbl_index.get(h) or []
        if not hits:
            print(f"[跳过] {gid} 无消息表")
            continue
        msgs = []
        seen_keys: set = set()
        for db_path, t in hits:
            mdb = conns[db_path]
            id2user = id2user_by_db.get(db_path) or {}
            # 先看这张表的时间戳单位：个别微信版本存的是毫秒/微秒，
            # 直接拿「秒」去比会一条都匹配不上（表现就是「只有全部历史有反应」）。
            div = _table_divisor(mdb, t)
            if div != 1:
                unit_fixed += 1
                print(
                    f"[时间] {group_name.get(gid) or gid} 的时间戳是"
                    f"{'毫秒' if div == 1_000 else '微秒'}，已自动按秒处理"
                )
            cutoff_q = cutoff * div if cutoff else 0
            if cutoff_q:
                rows = mdb.execute(
                    f'select local_id, local_type, real_sender_id, create_time, '
                    f'message_content, WCDB_CT_message_content, status from "{t}" '
                    f'where create_time >= ? order by create_time',
                    (cutoff_q,),
                ).fetchall()
            else:
                rows = mdb.execute(
                    f'select local_id, local_type, real_sender_id, create_time, '
                    f'message_content, WCDB_CT_message_content, status from "{t}" order by create_time'
                ).fetchall()
            if rows:
                newest_sec = max(newest_sec, int(rows[-1][3] or 0) // div)
            elif cutoff:
                # 时间窗内没数据：这时才做一次全表 max()，用来告诉用户「最新消息到底到哪天」
                try:
                    mx = int(mdb.execute(f'select max(create_time) from "{t}"').fetchone()[0] or 0)
                    newest_sec = max(newest_sec, mx // div)
                except (sqlite3.Error, TypeError, ValueError):
                    pass
            for lid, ltype, sid, ctime, blob, ct, status in rows:
                base_type = (ltype or 0) & 0xFFFFFFFF
                su = id2user.get(sid, "")
                text = strip_prefix(decode_content(blob, ct), su)
                if base_type != 1:
                    alt = app_title(text) if base_type == 49 else None
                    if not alt:
                        alt = f"[{TYPE_MAP.get(base_type, '其他')}]"
                    text = alt
                if not su:
                    unresolved[gid] += 1
                sender = show(su) if su else "未知"
                ts = int(ctime or 0) // div  # 统一成秒，界面/导入都按秒比
                text = text.strip("\n")
                # 多库合并时同一个会话可能有重叠分片：按「时间+人+内容」去重
                key = (ts, sender, text)
                if key in seen_keys:
                    continue
                seen_keys.add(key)
                msgs.append({"t": ts, "f": sender, "c": text, "y": base_type})
        if len(hits) > 1 and msgs:
            merged_groups += 1
            print(f"[库] {group_name.get(gid) or gid} 的消息分散在 {len(hits)} 个库里，已合并读取")
        msgs.sort(key=lambda m: m["t"])
        if not msgs:
            # 时间窗内没消息的群直接跳过：避免空 session 让后面的统计/渲染取下标报错
            print(f"[跳过] {group_name.get(gid) or gid} 在所选时间范围内没有消息")
            continue
        sessions[gid] = {
            "name": group_name.get(gid) or gid,
            "msgs": msgs,
        }

    # ---- 统计 ----
    total = sum(len(v["msgs"]) for v in sessions.values())
    print(f"\n导出群数: {len(sessions)}   消息总数: {total}\n")

    LAST_DIAG.clear()
    LAST_DIAG.update({
        "cutoff": int(cutoff or 0),
        "newest": int(newest_sec or 0),
        "groups": len(sessions),
        "msgs": total,
        "unit_fixed": unit_fixed,
        "dbs": len(dbs),
        "merged": merged_groups,
        "now": int(time.time()),
    })
    if total == 0 and cutoff:
        print("[提示] 所选时间范围内没有任何群消息。")
        if newest_sec:
            print(f"        这个账号最新的一条群消息：{_fmt_ts(newest_sec)}")
        print(f"        本次读取起点：            {_fmt_ts(cutoff)}")
    print(f"{'群名':<34}{'条数':>7}  时间范围")
    for gid, v in sorted(sessions.items(), key=lambda kv: -len(kv[1]["msgs"])):
        m = v["msgs"]
        print(f"{v['name'][:30]:<34}{len(m):>7}  "
              f"{datetime.fromtimestamp(m[0]['t']):%Y-%m-%d} ~ "
              f"{datetime.fromtimestamp(m[-1]['t']):%Y-%m-%d}")

    # ---- 每群一个 TXT ----
    tdir = OUT / "groups"
    tdir.mkdir(exist_ok=True)
    safe = lambda s: re.sub(r'[\\/:*?"<>|]', "_", s)[:60]
    for gid, v in sessions.items():
        lines = [f"群名: {v['name']}", f"群ID: {gid}", f"共 {len(v['msgs'])} 条", "=" * 60]
        last = None
        for m in v["msgs"]:
            d = datetime.fromtimestamp(m["t"]).strftime("%Y-%m-%d")
            if d != last:
                lines.append(f"\n---------- {d} ----------")
                last = d
            lines.append(f"[{datetime.fromtimestamp(m['t']):%H:%M:%S}] {m['f']}: {m['c']}")
        (tdir / f"{safe(v['name'])}.txt").write_text("\n".join(lines), encoding="utf-8")

    # ---- 合并 TXT ----
    all_lines = []
    for gid, v in sorted(sessions.items(), key=lambda kv: -len(kv[1]["msgs"])):
        all_lines += ["=" * 70, f"群名: {v['name']}   ({gid})   共 {len(v['msgs'])} 条", "=" * 70]
        for m in v["msgs"]:
            ts = datetime.fromtimestamp(m["t"]).strftime("%Y-%m-%d %H:%M:%S")
            all_lines.append(f"[{ts}] {m['f']}: {m['c']}")
        all_lines.append("")
    (OUT / "家教群全部消息.txt").write_text("\n".join(all_lines), encoding="utf-8")

    # ---- HTML 数据 ----
    sess = []
    for gid, v in sorted(sessions.items(), key=lambda kv: -max(x["t"] for x in kv[1]["msgs"])):
        sess.append({
            "id": gid,
            "name": v["name"],
            "count": len(v["msgs"]),
            "last": v["msgs"][-1]["t"],
            "msgs": [[m["t"], m["f"], m["c"]] for m in v["msgs"]],
        })
    payload = {"generated": datetime.now().strftime("%Y-%m-%d %H:%M"), "sessions": sess}
    (OUT / "messages.js").write_text(
        "window.WX_DATA = " + json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + ";",
        encoding="utf-8")

    print(f"\n输出目录: {OUT}")
    for f in sorted(OUT.rglob("*")):
        if f.is_file():
            print(f"  {f.relative_to(OUT)}  {f.stat().st_size/1024:.0f} KB")

    # 返回 (群数, 消息总数)，供调用方判断是否真的导到了东西
    return len(sess), sum(x["count"] for x in sess)


if __name__ == "__main__":
    main()
