"""统一的版本号管理：PPTX builder bump，preview HTML reader 读取。

版本号存在 03_输出/.version 文件里，单一来源。
- bump_version()：PPTX builder 调用，递增并写回
- current_version()：preview HTML reader 调用，只读不递增
"""
from pathlib import Path
import re

OUT_DIR = Path(r"C:\Users\Oo\Desktop\zzz\说课\03_输出")
ARCHIVE_DIR = OUT_DIR / "_archive"
VERSION_FILE = OUT_DIR / ".version"


def _scan_existing_max() -> int:
    """扫 OUT_DIR + _archive 找现存最大 v 号，用于首次回填。"""
    pat = re.compile(r"^v(\d+)_说课课件\.pptx$")
    versions = []
    for d in [OUT_DIR, ARCHIVE_DIR]:
        if not d.exists():
            continue
        for f in d.glob("v*_说课课件.pptx"):
            m = pat.match(f.name)
            if m:
                versions.append(int(m.group(1)))
    return max(versions) if versions else 0


def current_version() -> int:
    """读 .version；不存在则回填扫到的最大值。"""
    if VERSION_FILE.exists():
        try:
            return int(VERSION_FILE.read_text(encoding="utf-8").strip())
        except ValueError:
            pass
    v = _scan_existing_max()
    VERSION_FILE.write_text(str(v), encoding="utf-8")
    return v


def bump_version() -> int:
    """递增并写回 .version，返回新版本号。"""
    v = current_version() + 1
    VERSION_FILE.write_text(str(v), encoding="utf-8")
    return v
