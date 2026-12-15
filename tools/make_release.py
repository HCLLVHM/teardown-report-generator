# -*- coding: utf-8 -*-
"""Build the release ZIP and SHA256SUMS.txt from built artifacts.

Maintainers run this after building dist/拆机报告生成器.exe (locally or in the
manually triggered GitHub Actions workflow).
"""
from __future__ import annotations

import argparse
import hashlib
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core import VERSION  # noqa: E402

STATIC_FILES = [
    "背景.pptx",
    "模板/拆机报告记录模板.xlsx",
    "使用说明.md",
    "LICENSE",
    "README.md",
    "README.en.md",
    "CHANGELOG.md",
    "THIRD_PARTY_LICENSES.md",
    "docs/使用手册.docx",
    "examples/demo-record.xlsx",
    "examples/demo-report.pptx",
]


def collect_entries(exe: Path) -> list[tuple[Path, str]]:
    entries: list[tuple[Path, str]] = [(exe, "拆机报告生成器.exe")]
    for rel in STATIC_FILES:
        entries.append((ROOT / rel, rel))
    for folder in ("docs/report", "docs/shots"):
        base = ROOT / folder
        for path in sorted(base.glob("*.png")):
            entries.append((path, path.relative_to(ROOT).as_posix()))
    for path in sorted((ROOT / "examples/demo-photos").rglob("*.jpg")):
        entries.append((path, path.relative_to(ROOT).as_posix()))
    return entries


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Create release ZIP and SHA256SUMS.txt")
    parser.add_argument("--exe", default=str(ROOT / "dist" / "拆机报告生成器.exe"),
                        help="Path to the built single-file executable")
    parser.add_argument("--version", default=VERSION, help="Version string used in the ZIP name")
    parser.add_argument("--output-dir", default=str(ROOT / "dist"),
                        help="Directory for the generated ZIP and SHA256SUMS.txt")
    parser.add_argument("--dry-run", action="store_true",
                        help="Only validate files and print the manifest")
    args = parser.parse_args(argv)

    exe = Path(args.exe).resolve()
    out_dir = Path(args.output_dir).resolve()
    entries = collect_entries(exe)
    missing = [str(src) for src, _ in entries if not src.is_file()]
    if missing:
        print("ERROR: missing files:", file=sys.stderr)
        for item in missing:
            print("  -", item, file=sys.stderr)
        return 1

    print("Release manifest (%d files):" % len(entries))
    for src, arc in entries:
        print("  %-58s %10d B" % (arc, src.stat().st_size))
    if args.dry_run:
        print("Dry run: no archive written.")
        return 0

    out_dir.mkdir(parents=True, exist_ok=True)
    zip_path = out_dir / ("teardown-report-generator-v%s.zip" % args.version)
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for src, arc in entries:
            zf.write(src, arc)
    digest = sha256_file(zip_path)
    sums = out_dir / "SHA256SUMS.txt"
    sums.write_text("%s  %s\n" % (digest, zip_path.name), encoding="utf-8")
    print("ZIP   :", zip_path, "(%d B)" % zip_path.stat().st_size)
    print("SHA256:", digest)
    print("SUMS  :", sums)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
