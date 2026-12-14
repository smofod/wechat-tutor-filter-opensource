# -*- coding: utf-8 -*-
"""一键生成「可以发给别人」的干净发布包。

用法：
    python 打包发布.py            # 用 dist 里已经打好的 exe 组装发布包
    python 打包发布.py --build    # 先跑 PyInstaller 再组装（慢，几分钟）

为什么需要这个脚本：
    程序目录里混着 config.json（含 API Key、企业微信 Webhook）、
    orders_store.json（含家长手机号）、wechat_paths.json（含 wxid 和群 ID）、
    debug.log、wechat-export/decrypted（66MB 解密后的微信数据库）。
    手动复制整个文件夹发给别人，等于把这些全送出去。
    本脚本只取运行必需的文件，并在打包后做一次敏感信息扫描。

产物：
    release/微信家教筛选器-v{版本}-测试版/     ← 直接发给朋友的文件夹
    release/微信家教筛选器-v{版本}-测试版.zip  ← 发这个更省事
"""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent


def pick_dist_dir() -> Path:
    """挑出最新的构建产物目录。

    以前写死优先 dist_new，结果重新 PyInstaller 打到 dist/ 之后，
    脚本仍去复制 dist_new 里的旧 exe，发布包版本对不上。
    改成扫描所有 dist* 目录，取 exe 修改时间最新的那个。
    """
    candidates: list[tuple[float, Path]] = []
    for d in ROOT.glob("dist*"):
        exe = d / "微信家教筛选器" / "微信家教筛选器.exe"
        if exe.is_file():
            candidates.append((exe.stat().st_mtime, d / "微信家教筛选器"))
    if not candidates:
        return ROOT / "dist" / "微信家教筛选器"
    newest = max(candidates, key=lambda x: x[0])[1]
    print(f"使用构建目录：{newest.relative_to(ROOT)}")
    return newest


DIST_DIR = pick_dist_dir()
RELEASE_ROOT = ROOT / "release"

# 这些文件一律不进发布包（就算 dist 里意外存在也删掉）
SENSITIVE_GLOBS = (
    "config.json",
    "config.json.bak*",
    "orders_store.json",
    "orders_store*.json",
    "wechat_paths.json",
    "debug.log",
    "*.log",
    "push_state.json",
    "selftest-watch.log",
)

# 扫描文本文件里的敏感特征
TEXT_SUFFIXES = {".py", ".txt", ".json", ".md", ".bat", ".spec", ".ini", ".cfg"}
SENSITIVE_PATTERNS = (
    ("企业微信 Webhook", re.compile(r"qyapi\.weixin\.qq\.com")),
    ("API Key", re.compile(r"sk-[A-Za-z0-9]{16,}")),
    ("真实 wxid", re.compile(r"wxid_[A-Za-z0-9]{6,}")),
    ("群 ID", re.compile(r"\d{6,}@chatroom")),
    ("手机号", re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")),
)

FIRST_RUN_NOTE = """微信家教筛选器 v{version} · 测试版
====================================

【怎么启动】
1. 把整个文件夹解压到桌面或 D 盘（不要放在 C:\\Program Files，
   那里没有写入权限，程序会直接提示并退出）
2. 双击「微信家教筛选器.exe」
3. 第一次打开会弹出三步上手说明，跟着点就行

【用之前要确认】
· 电脑上登录的是 PC 微信 4.x（xwechat_files 那一代），并保持登录
· 如果提示找不到微信数据目录，点「手动选择」，一般在这里：
      D:\\微信\\xwechat_files\\wxid_xxxx\\db_storage
      或 C:\\Users\\你的用户名\\xwechat_files\\wxid_xxxx\\db_storage

【数据在哪】
· 全部在你的电脑上：config.json（你的规则）、orders_store.json（你的单子）
· 没有服务器、没有账号、不上传任何东西
· 手机推送默认关闭，要开的话自己在设置里填企业微信群机器人 Webhook

【出问题了怎么办】
· 程序目录下会生成 debug.log，把它发给我，我能看到具体哪一步出错
· 界面卡住时先别关，等 10 秒；还不行就截图发我

【已知限制】
· 只支持 Windows 10 / 11
· 微信大版本升级（4.x → 5.x）可能失效
· 第一次导入几千条消息会慢十几秒，属正常

【请不要】
· 不要把单子导出来传播或倒卖（里面有家长手机号和住址）
· 不要把 config.json 发给别人（里面有你的推送地址）
"""


def read_version() -> str:
    text = (ROOT / "app.py").read_text(encoding="utf-8", errors="ignore")
    m = re.search(r'APP_VERSION\s*=\s*"([^"]+)"', text)
    return m.group(1) if m else "0.0.0"


def build_exe() -> None:
    print("[1/4] 正在打包 exe（几分钟，请稍等）…")
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "微信家教筛选器.spec"]
    r = subprocess.run(cmd, cwd=str(ROOT))
    if r.returncode != 0:
        raise SystemExit("PyInstaller 打包失败，请把上面的报错发我看。")


def copy_tree(src: Path, dst: Path) -> None:
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(src, dst)


def strip_sensitive(folder: Path) -> list[str]:
    removed: list[str] = []
    for pattern in SENSITIVE_GLOBS:
        for p in folder.rglob(pattern):
            if p.is_file():
                removed.append(str(p.relative_to(folder)))
                p.unlink()
    # 空目录也清掉
    for p in sorted(folder.rglob("*"), reverse=True):
        if p.is_dir() and not any(p.iterdir()):
            p.rmdir()
    return removed


def scan_text(folder: Path) -> list[tuple[str, str, str]]:
    """返回 [(文件, 命中类型, 片段)]。只扫文本类文件，二进制跳过避免误报。"""
    hits: list[tuple[str, str, str]] = []
    for p in folder.rglob("*"):
        if not p.is_file() or p.suffix.lower() not in TEXT_SUFFIXES:
            continue
        try:
            text = p.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        for label, pat in SENSITIVE_PATTERNS:
            for m in pat.finditer(text):
                frag = m.group(0)
                hits.append((str(p.relative_to(folder)), label, frag))
                break
    return hits


def scan_binary_for_webhook(folder: Path) -> list[str]:
    """exe/dll 里如果硬编码了 webhook，也拦一下。"""
    needle = b"qyapi.weixin.qq.com"
    hits: list[str] = []
    for p in folder.rglob("*"):
        if not p.is_file() or p.suffix.lower() in TEXT_SUFFIXES:
            continue
        try:
            if needle in p.read_bytes():
                hits.append(str(p.relative_to(folder)))
        except OSError:
            continue
    return hits


def make_zip(folder: Path, zip_path: Path) -> None:
    if zip_path.exists():
        zip_path.unlink()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for p in sorted(folder.rglob("*")):
            if p.is_file():
                zf.write(p, arcname=str(Path(folder.name) / p.relative_to(folder)))


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--build", action="store_true", help="先跑 PyInstaller 再组装")
    args = ap.parse_args()

    version = read_version()
    print(f"版本：v{version}")

    if args.build:
        build_exe()

    if not DIST_DIR.exists():
        raise SystemExit(
            f"找不到 {DIST_DIR}\n先运行：python -m PyInstaller --noconfirm 微信家教筛选器.spec"
        )

    RELEASE_ROOT.mkdir(exist_ok=True)
    target = RELEASE_ROOT / f"微信家教筛选器-v{version}-测试版"

    print("[2/4] 复制运行文件…")
    copy_tree(DIST_DIR, target)

    # 使用说明 + 第一次使用提示（放最外层，朋友一眼能看到）
    guide = ROOT / "使用说明-模板.txt"
    if guide.exists():
        shutil.copy2(guide, target / "使用说明.txt")
    (target / "第一次使用请看这里.txt").write_text(
        FIRST_RUN_NOTE.format(version=version), encoding="utf-8"
    )

    print("[3/4] 清理并扫描敏感信息…")
    removed = strip_sensitive(target)
    if removed:
        print(f"  已删除 {len(removed)} 个不该带的文件：")
        for r in removed[:10]:
            print(f"    - {r}")

    hits = scan_text(target)
    binary_hits = scan_binary_for_webhook(target)
    if hits or binary_hits:
        print("\n❌ 发布包里发现敏感信息，已中止：")
        for f, label, frag in hits[:20]:
            print(f"   {f}  [{label}]  {frag}")
        for f in binary_hits[:5]:
            print(f"   {f}  [二进制里硬编码了企业微信 Webhook]")
        raise SystemExit("请先处理这些问题，再重新打包。")
    print("  扫描通过：没有 API Key / Webhook / wxid / 群 ID / 手机号")

    print("[4/4] 压缩…")
    zip_path = RELEASE_ROOT / f"{target.name}.zip"
    make_zip(target, zip_path)

    size_mb = zip_path.stat().st_size / 1024 / 1024
    print("\n✅ 完成")
    print(f"   文件夹：{target}")
    print(f"   压缩包：{zip_path}  ({size_mb:.1f} MB)")
    print("\n发给朋友时给这个 zip 就行。")


if __name__ == "__main__":
    main()
