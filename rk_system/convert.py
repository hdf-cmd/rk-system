# -*- coding: utf-8 -*-
"""把旧版 .xls 输入自动转成 .xlsx。

转换器复用随 DSH 附带的 LibreOffice Kit（node 调 lib/cli.js），无需另装 Office。
结果按「源文件路径 + 修改时间 + 大小」缓存在 rk_system/out/xls_cache/。
"""
import glob
import hashlib
import os
import shutil
import subprocess
import sys

from . import config


def _find_node():
    cands = [
        os.environ.get("RK_NODE"),
        os.path.join(os.path.expanduser("~"), ".dsh", "dsh-runtimes", "dsh-primary-runtime",
                     "dependencies", "node", "bin", "node.exe"),
    ]
    for c in cands:
        if c and os.path.exists(c):
            return c
    found = shutil.which("node")
    if found:
        return found
    raise RuntimeError("未找到 node.exe，无法转换 .xls（可设环境变量 RK_NODE）")


def _find_cli():
    cands = [os.environ.get("RK_DOC_CLI")]
    local = os.environ.get("LOCALAPPDATA", "")
    if local:
        cands += glob.glob(os.path.join(
            local, "Programs", "*", "resources", "app.asar.unpacked", "dsh", "node_modules",
            "@deepseek-ai", "libreoffice-kit", "lib", "cli.js"))
    for c in cands:
        if c and os.path.exists(c):
            return c
    raise RuntimeError("未找到 LibreOffice 转换器（libreoffice-kit/lib/cli.js），无法转换 .xls")


def ensure_xlsx(path):
    """传入任意 Excel 路径；.xls 时返回可被 openpyxl 打开的 .xlsx 缓存路径，其余原样返回。"""
    if not str(path).lower().endswith(".xls"):
        return path
    real = os.path.abspath(path)
    st = os.stat(real)
    key = hashlib.sha1(f"{real}|{st.st_mtime_ns}|{st.st_size}".encode("utf-8")).hexdigest()[:12]
    cache = os.path.join(config.OUT_DIR, "xls_cache")
    os.makedirs(cache, exist_ok=True)
    out = os.path.join(cache, f"{os.path.splitext(os.path.basename(real))[0]}_{key}.xlsx")
    if os.path.exists(out) and os.path.getsize(out) > 0:
        return out

    node, cli = _find_node(), _find_cli()
    flags = 0x08000000 if os.name == "nt" else 0   # CREATE_NO_WINDOW
    try:
        proc = subprocess.run([node, cli, "convert", "--input", real, "--output", out],
                              capture_output=True, timeout=240, creationflags=flags)
    except subprocess.TimeoutExpired:
        raise RuntimeError(".xls 转换超时（240 秒），请用 Excel/WPS 另存为 .xlsx 后重试")
    if proc.returncode != 0 or not os.path.exists(out) or os.path.getsize(out) == 0:
        detail = (proc.stdout + proc.stderr).decode("utf-8", "replace").strip()[:400]
        raise RuntimeError(f".xls 转换失败：{detail or '转换器无输出'}")
    return out