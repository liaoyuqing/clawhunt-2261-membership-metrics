"""仓库卫生扫描：凭据、占位符、内网地址、40 位 sha。命中任何一条即退出码 1。"""
from __future__ import annotations

import os
import re

PATTERNS = [
    # 前缀串拆开拼，避免扫描器自身被同一条规则命中
    ("platform_key", re.compile("cp" + "h_[A-Za-z0-9]{16,}")),
    ("github_token", re.compile(r"gh[ops]_[A-Za-z0-9]{20,}")),
    ("bearer_header", re.compile(r"Authorization\s*:\s*Bearer", re.IGNORECASE)),
    ("localhost", re.compile(r"localhost", re.IGNORECASE)),
    ("loopback_ip", re.compile(r"\b127\.0\.0\.1\b")),
    ("bare_ipv4", re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")),
    ("placeholder", re.compile(r"placeholder|占位|待填|TBD", re.IGNORECASE)),
    ("xxx_token", re.compile(r"\bxxx\b", re.IGNORECASE)),
    ("todo_marker", re.compile(r"\bTODO\b")),
    ("long_hex_sha", re.compile(r"\b[0-9a-f]{40}\b")),
]

SKIP_DIRS = {".git", "__pycache__"}
# 扫描器自身持有特征串，跳过自己，避免自命中
SKIP_FILES = {os.path.join(".", "scripts", "hygiene_scan.py")}
SKIP_EXT = {".xlsx", ".pyc"}

hits = 0
scanned = 0
for base, dirs, files in os.walk("."):
    dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
    for name in files:
        if os.path.splitext(name)[1].lower() in SKIP_EXT:
            continue
        path = os.path.join(base, name)
        if os.path.normpath(path) in {os.path.normpath(p) for p in SKIP_FILES}:
            continue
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
