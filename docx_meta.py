#!/usr/bin/env python3
"""docx-meta - read and edit core/app metadata inside OOXML packages (.docx/.xlsx/.pptx)."""

import argparse
import json
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape, unescape

VERSION = "0.2.0"
CORE = "docProps/core.xml"
APP = "docProps/app.xml"

CORE_TAGS = [
    ("title", "dc:title"),
    ("author", "dc:creator"),
    ("last_modified_by", "cp:lastModifiedBy"),
    ("revision", "cp:revision"),
    ("created", "dcterms:created"),
    ("modified", "dcterms:modified"),
]


def find_tag(xml, tag):
    """Text inside <tag>...</tag> with XML entities decoded; None when absent or self-closing."""
    name = re.escape(tag)
    m = re.search(rf"<{name}(?:\s[^>]*)?>(.*?)</{name}>", xml, re.DOTALL)
    return unescape(m.group(1)) if m else None


def set_tag(xml, tag, value):
    """Set tag's text to value (XML-escaped), keeping the tag's attributes; the first occurrence wins.

    A paired tag keeps its opening/closing tags; a self-closing <tag/> or <tag a="1"/> becomes
    <tag>value</tag>; an absent tag is inserted right after the root element.
    """
    text = escape(str(value))
    name = re.escape(tag)
    # Self-closing first: the paired pattern below would otherwise read <tag a="1"/> as an
    # opening tag and fall through (inserting a duplicate) when no </tag> follows.
    m = re.search(rf"<{name}((?:\s[^>]*)?)\s*/>", xml)
    if m:
        attrs = (m.group(1) or "").strip()
        open_tag = f"<{tag} {attrs}>" if attrs else f"<{tag}>"
        return f"{xml[:m.start()]}{open_tag}{text}</{tag}>{xml[m.end():]}"
    m = re.search(rf"(<{name}(?:\s[^>]*)?>)(.*?)(</{name}>)", xml, re.DOTALL)
    if m:
        return f"{xml[:m.start()]}{m.group(1)}{text}{m.group(3)}{xml[m.end():]}"
    m = re.search(r"(<(?:cp:coreProperties|Properties)(?:\s[^>]*)?>)", xml)
    if m:
        return f"{xml[:m.end()]}<{tag}>{text}</{tag}>{xml[m.end():]}"
    return xml


def load_part(zf, name):
    if name not in zf.namelist():
        return None
    return zf.read(name).decode("utf-8")


def read_meta(path):
    try:
        with zipfile.ZipFile(path) as zf:
            core = load_part(zf, CORE)
            app = load_part(zf, APP)
    except zipfile.BadZipFile:
        sys.exit(json_error(f"not a zip/OOXML package: {path}"))
    if core is None:
        sys.exit(json_error(f"{CORE} missing; not a valid Office document"))
    out = {"file": str(path)}
    for key, tag in CORE_TAGS:
        out[key] = find_tag(core, tag)
    if app is not None:
        out["total_time_min"] = find_tag(app, "TotalTime")
        out["application"] = find_tag(app, "Application")
        out["pages"] = find_tag(app, "Pages")
        out["words"] = find_tag(app, "Words")
    return out


def json_error(msg):
    return json.dumps({"ok": False, "error": msg})


def _non_negative_int(text):
    """argparse type for counts (--revision, --total-time): a bare non-negative integer such as 0 or 42."""
    if not re.fullmatch(r"\d+", text):
        raise argparse.ArgumentTypeError(f"must be a non-negative integer, got {text!r}")
    return text


class _JsonAwareArgumentParser(argparse.ArgumentParser):
    """argparse that reports usage errors as the JSON error line when --json is on the command line.

    error() runs before the namespace is complete, so --json is looked for in argv directly;
    the exit code stays argparse's 2 either way.
    """

    def error(self, message):
        if "--json" in sys.argv[1:]:
            self.exit(2, json_error(f"{self.prog}: {message}") + "\n")
        super().error(message)


def _set_birthtime(path, ns):
    """macOS only: set a file's creation (birth) time via setattrlist(2), stdlib only."""
    import ctypes

    class Attrlist(ctypes.Structure):
        _fields_ = [
            ("bitmapcount", ctypes.c_uint16),
            ("reserved", ctypes.c_uint16),
            ("commonattr", ctypes.c_uint32),
            ("volattr", ctypes.c_uint32),
            ("dirattr", ctypes.c_uint32),
            ("fileattr", ctypes.c_uint32),
            ("forkattr", ctypes.c_uint32),
        ]

    class Timespec(ctypes.Structure):
        _fields_ = [("tv_sec", ctypes.c_int64), ("tv_nsec", ctypes.c_long)]

    ATTR_BIT_MAP_COUNT, ATTR_CMN_CRTIME = 5, 0x00000200  # <sys/attr.h>; 0x800 is CHGTIME
    attrs = Attrlist(ATTR_BIT_MAP_COUNT, 0, ATTR_CMN_CRTIME, 0, 0, 0, 0)
    ts = Timespec(ns // 1_000_000_000, ns % 1_000_000_000)
    # setattrlist may read past the timespec, so hand it a padded buffer.
    buf = ctypes.create_string_buffer(ctypes.sizeof(ts) + 16)
    ctypes.memmove(buf, ctypes.byref(ts), ctypes.sizeof(ts))
    setattrlist = ctypes.CDLL(None, use_errno=True).setattrlist
    setattrlist.argtypes = [ctypes.c_char_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_ulong]
    setattrlist.restype = ctypes.c_int
    if setattrlist(os.fsencode(str(path)), ctypes.byref(attrs), buf, len(buf), 0) != 0:
        err = ctypes.get_errno()
        raise OSError(err, f"setattrlist(ATTR_CMN_CRTIME) on {path}: {os.strerror(err)}")


def restore_fs_times(path, st):
    """Put an edited file's filesystem clocks back: atime/mtime, plus birth time on macOS."""
    os.utime(path, ns=(st.st_atime_ns, st.st_mtime_ns))
    if sys.platform == "darwin" and hasattr(st, "st_birthtime"):
        # st_birthtime is float seconds (no _ns variant); well under a microsecond of error.
        _set_birthtime(path, round(st.st_birthtime * 1_000_000_000))


def _write_package(zf, new_parts, dest):
    """Write a copy of package zf to dest with new_parts substituted; entry metadata is kept."""
    with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zf.infolist():
            data = new_parts[item.filename] if item.filename in new_parts else zf.read(item.filename)
            zout.writestr(item, data)


def _overwrite_same_inode(path, tmp):
    """Replace path's bytes with tmp's, keeping path's directory entry and inode; drop tmp.

    Not atomic: if interrupted mid-copy, path is corrupt but tmp still holds the complete
    new package and can be renamed over it by hand.
    """
    with zipfile.ZipFile(tmp) as check:
        bad = check.testzip()
    if bad is not None:
        os.unlink(tmp)
        raise OSError(f"temporary package failed verification: {bad}")
    try:
        dst = open(path, "r+b")
    except OSError:
        os.unlink(tmp)
        raise
    with dst, open(tmp, "rb") as src:
        shutil.copyfileobj(src, dst)
        dst.truncate()
    os.unlink(tmp)


def cmd_doctor(args):
    print(
        json.dumps(
            {
                "ok": True,
                "tool": "docx-meta",
                "version": VERSION,
                "python": sys.version.split()[0],
                "auth": {"required": False, "mode": "offline"},
                "network": "not required",
            },
            indent=2 if not args.json else None,
        )
    )


def cmd_show(args):
    meta = read_meta(args.file)
    if args.json:
        meta = {"ok": True, **meta}
        print(json.dumps(meta, indent=2))
    else:
        for k, v in meta.items():
            if k == "file":
                continue
            print(f"{k:18} {v if v is not None else '-'}")


def cmd_set(args):
    path = args.file
    # Remember the file's own clocks before anything touches it: reading can bump atime on
    # macOS and the write bumps mtime; both go back on after an in-place edit.
    keep_st = None
    if not args.output:
        try:
            keep_st = path.stat()
        except OSError:
            pass  # read_meta() reports a missing/unreadable file with a proper error
    meta = read_meta(path)
    updates = {
        "cp:revision": args.revision,
        "dcterms:created": args.created,
        "dcterms:modified": args.modified,
        "dc:title": args.title,
        "dc:creator": args.author,
    }
    updates = {k: v for k, v in updates.items() if v is not None}
    if args.total_time is not None:
        updates["TotalTime"] = args.total_time
    if not updates:
        sys.exit(json_error("nothing to set; pass at least one --revision/--total-time/... flag"))

    total_time = updates.pop("TotalTime", None)
    if args.dry_run:
        planned = list(updates) + (["TotalTime"] if total_time is not None else [])
        print(json.dumps({"ok": True, "dry_run": True, "would_update": planned}, indent=2))
        return

    out_path = Path(args.output) if args.output else path
    with zipfile.ZipFile(path) as zf:
        core = load_part(zf, CORE)
        app = load_part(zf, APP)
        if total_time is not None and app is None:
            sys.exit(json_error(f"cannot set --total-time: {APP} missing"))
        new_parts = {}
        if updates:
            xml = core
            for tag, value in updates.items():
                xml = set_tag(xml, tag, value)
            new_parts[CORE] = xml.encode("utf-8")
        if total_time is not None:
            new_parts[APP] = set_tag(app, "TotalTime", total_time).encode("utf-8")
        tmp = out_path.with_suffix(out_path.suffix + ".tmp")
        _write_package(zf, new_parts, tmp)

    if out_path != path:
        shutil.move(str(tmp), out_path)
        fs_times = "fresh"
    else:
        # Same file, same inode: the new package is copied over the original's bytes, so
        # creation time, xattrs, flags and permissions all stay put; only ctime moves.
        if args.backup:
            shutil.copy2(path, str(path) + ".bak")
        try:
            _overwrite_same_inode(path, tmp)
        except OSError as exc:
            hint = f"; the complete new package is at {tmp}" if tmp.exists() else ""
            sys.exit(json_error(f"could not rewrite {path} in place: {exc}{hint}"))
        fs_times = "preserved"
        if keep_st is not None:
            try:
                restore_fs_times(path, keep_st)
            except (OSError, AttributeError) as exc:
                fs_times = "not-preserved"
                print(f"docx-meta: warning: filesystem timestamps not restored: {exc}", file=sys.stderr)
    result = {"ok": True, "file": str(out_path), "updated": True, "fs_times": fs_times}
    print(json.dumps(result, indent=2 if not args.json else None))


def cmd_raw(args):
    try:
        with zipfile.ZipFile(args.file) as zf:
            if args.part not in zf.namelist():
                sys.exit(json_error(f"part not found: {args.part}"))
            content = zf.read(args.part).decode("utf-8", "replace")
    except (zipfile.BadZipFile, OSError) as exc:
        sys.exit(json_error(f"cannot read {args.file}: {exc}"))
    if args.json:
        print(json.dumps({"ok": True, "file": str(args.file), "part": args.part, "content": content}, indent=2))
    else:
        sys.stdout.write(content)


def cmd_parts(args):
    with zipfile.ZipFile(args.file) as zf:
        if args.json:
            print(json.dumps({"ok": True, "parts": zf.namelist()}, indent=2))
        else:
            print("\n".join(zf.namelist()))


def main():
    ap = _JsonAwareArgumentParser(prog="docx-meta", description=__doc__)
    ap.add_argument("--json", action="store_true", help="machine-readable output")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("doctor", help="verify install; offline tool, no auth needed")
    p.add_argument("--json", action="store_true", default=argparse.SUPPRESS)
    p.set_defaults(func=cmd_doctor)

    p = sub.add_parser("show", help="print metadata of a document")
    p.add_argument("file", type=Path)
    p.add_argument("--json", action="store_true", default=argparse.SUPPRESS)
    p.set_defaults(func=cmd_show)

    p = sub.add_parser("set", help="edit metadata; in place unless --output")
    p.add_argument("file", type=Path)
    p.add_argument("--revision", type=_non_negative_int, help="save count (docProps/core.xml, cp:revision)")
    p.add_argument("--total-time", type=_non_negative_int, help="total editing time in minutes (app.xml)")
    p.add_argument("--created", help="ISO timestamp, e.g. 2024-01-01T10:00:00Z")
    p.add_argument("--modified")
    p.add_argument("--title")
    p.add_argument("--author")
    p.add_argument("--output", help="write to a new file instead of in place")
    p.add_argument("--backup", action="store_true", help="keep a .bak next to the original")
    p.add_argument("--dry-run", action="store_true", help="validate flags only, write nothing")
    p.add_argument("--json", action="store_true", default=argparse.SUPPRESS)
    p.set_defaults(func=cmd_set)

    p = sub.add_parser("parts", help="list package part names")
    p.add_argument("file", type=Path)
    p.add_argument("--json", action="store_true", default=argparse.SUPPRESS)
    p.set_defaults(func=cmd_parts)

    p = sub.add_parser("raw", help="dump any package part verbatim (escape hatch)")
    p.add_argument("file", type=Path)
    p.add_argument("part", help="part name, e.g. docProps/app.xml")
    p.add_argument("--json", action="store_true", default=argparse.SUPPRESS)
    p.set_defaults(func=cmd_raw)

    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
