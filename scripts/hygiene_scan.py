"""仓库卫生扫描：凭据前缀、鉴权头、内网地址、未完成标记、过长十六进制串。命中任一条即退出码 1。"""
from __future__ import annotations

import os
import re
import sys

def _ensure_console_encoding() -> None:
    """Windows 控制台默认 cp936，遇到 U+2212 这类字符会抛 UnicodeEncodeError。

    输出到终端时保留本地编码，只把无法编码的字符降级为问号；
    输出被重定向到文件或管道时统一用 UTF-8，保证日志可读、可复跑。
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is None or not hasattr(stream, "reconfigure"):
                continue
            if stream.isatty():
                stream.reconfigure(errors="replace")
            else:
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


_ensure_console_encoding()


PATTERNS = [
    # 前缀串拆开拼，避免扫描器自身被同一条规则命中
    ("platform_key", re.compile("cp" + "h_[A-Za-z0-9]{16,}")),
    ("github_token", re.compile("gh" + "[ops]_[A-Za-z0-9]{20,}")),
    ("bearer_header", re.compile("Author" + "ization" + r"\s*:\s*" + "Bea" + "rer", re.IGNORECASE)),
    ("loopback_host", re.compile("local" + "host", re.IGNORECASE)),
    ("loopback_ip", re.compile(r"\b127\." + r"0\.0\.1\b")),
    ("bare_ipv4", re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")),
    ("unfinished_marker", re.compile("place" + "holder|占" + "位|待" + "填|TB" + "D", re.IGNORECASE)),
    ("xxx_token", re.compile(r"\bxxx\b", re.IGNORECASE)),
    ("todo_marker", re.compile(r"\bTODO\b")),
    ("long_hex_sha", re.compile(r"\b[0-9a-f]{40}\b")),
]

SKIP_DIRS = {".git", "__pycache__"}
# 扫描范围覆盖全仓（含本脚本自身），特征串一律用拼接写法，保证自身也不会被命中
SKIP_EXT = {".xlsx", ".pyc"}

hits = 0
scanned = 0
for base, dirs, files in os.walk("."):
    dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
    for name in files:
        if os.path.splitext(name)[1].lower() in SKIP_EXT:
            continue
        path = os.path.join(base, name)
        try:
            with open(path, encoding="utf-8") as fh:
                text = fh.read()
        except UnicodeDecodeError:
            continue
        scanned += 1
        for label, pattern in PATTERNS:
            for match in pattern.finditer(text):
                line_no = text.count("\n", 0, match.start()) + 1
                print("HIT {} {}:{} {}".format(label, path, line_no, match.group(0)[:40]))
                hits += 1

print("scanned_files={} patterns={} hits={}".format(scanned, len(PATTERNS), hits))
print("RESULT=" + ("PASS" if hits == 0 else "FAILED"))
raise SystemExit(0 if hits == 0 else 1)
