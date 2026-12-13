#!/usr/bin/env python3
"""
folder_index.py - build a visual, interactive HTML index of every file in a folder tree.

The page shows each file with its folder path, creation date, modification date and size.
You can sort by any column, search, filter by type, and pick folders in a tree whose depth
you control (level 1 only, levels 1-2, and so on). Clicking a file lets you open it or open
the folder that contains it.

Two modes
---------
Static (default)
    Writes one self-contained HTML file. You can share it. Clicking a file opens it through a
    file:/// link in the browser (PDF, images and text show in the browser, other types download).

Live (--serve)
    Starts a small local server on 127.0.0.1 and opens the page from it. Clicking a file opens
    it in its own application (Word, Excel, ...), and "Show in folder" opens Explorer / Finder
    with the file selected. The page also gets a Rescan button. Stop the server with Ctrl+C.

Examples
--------
    python folder_index.py "C:\\Projects\\Docs"
    python folder_index.py "C:\\Projects\\Docs" -o docs-index.html --no-browser
    python folder_index.py "C:\\Projects\\Docs" --serve
    python folder_index.py . --serve -x .git -x node_modules -x "*.tmp"

Requires Python 3.8+ (3.12+ recommended: on Windows it reads the true creation time).
Standard library only.
"""

import argparse
import fnmatch
import html
import json
import os
import re
import secrets
import stat
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

VERSION = "1.0"
IS_WINDOWS = os.name == "nt"


# --------------------------------------------------------------------------- scan

def _creation_time(st):
    """Best available creation time (st_birthtime exists on Windows with 3.12+, and on macOS)."""
    bt = getattr(st, "st_birthtime", None)
    if bt:
        return bt
    return st.st_ctime


def _is_hidden(entry):
    if entry.name.startswith("."):
        return True
    if IS_WINDOWS:
        try:
            attrs = entry.stat(follow_symlinks=False).st_file_attributes
            return bool(attrs & (stat.FILE_ATTRIBUTE_HIDDEN | stat.FILE_ATTRIBUTE_SYSTEM))
        except (OSError, AttributeError):
            return False
    return False


def scan(root, excludes=(), skip_hidden=False, follow_links=False, skip_paths=(), quiet=False):
    """Walk the tree under root.

    Folders are stored in pre-order (a folder's subtree is a contiguous index range),
    children sorted by name. Returns a dict that is embedded into the page as JSON.
    """
    root = os.path.abspath(root)
    root_name = os.path.basename(root.rstrip("\\/")) or root
    patterns = [p.lower().replace("\\", "/") for p in excludes]
    skip_paths = {os.path.normcase(os.path.abspath(p)) for p in skip_paths}

    def excluded(name, rel):
        if not patterns:
            return False
        n = name.lower()
        r = (rel + "/" + name if rel else name).lower().replace("\\", "/")
        return any(fnmatch.fnmatch(n, p) or fnmatch.fnmatch(r, p) for p in patterns)

    folders = []   # [rel, name, parent, depth]
    files = []     # [name, folder, size, created, modified]
    errors = 0
    seen_real = set()
    stack = [(-1, root, root_name, 0, "")]
    t_last = time.time()

    while stack:
        parent, path, name, depth, rel = stack.pop()
        if follow_links:
            try:
                real = os.path.realpath(path)
            except OSError:
                real = path
            if real in seen_real:          # symlink loop protection
                continue
            seen_real.add(real)
        idx = len(folders)
        folders.append([rel, name, parent, depth])

        try:
            with os.scandir(path) as it:
                entries = sorted(it, key=lambda e: e.name.lower())
        except OSError:
            errors += 1
            continue

        subdirs = []
        for e in entries:
            try:
                if excluded(e.name, rel):
                    continue
                if skip_hidden and _is_hidden(e):
                    continue
                if not follow_links and (e.is_symlink() or getattr(e, "is_junction", lambda: False)()):
                    continue
                if e.is_dir(follow_symlinks=follow_links):
                    subdirs.append(e)
                elif e.is_file(follow_symlinks=follow_links):
                    if skip_paths and os.path.normcase(e.path) in skip_paths:
                        continue
                    st = e.stat(follow_symlinks=follow_links)
                    files.append([e.name, idx, st.st_size, int(_creation_time(st)), int(st.st_mtime)])
            except OSError:
                errors += 1

        for d in reversed(subdirs):
            child_rel = d.name if not rel else rel + os.sep + d.name
            stack.append((idx, d.path, d.name, depth + 1, child_rel))

        if not quiet and time.time() - t_last > 0.4:
            t_last = time.time()
            sys.stderr.write("\r  Scanning... %d folders, %d files" % (len(folders), len(files)))
            sys.stderr.flush()

    if not quiet:
        sys.stderr.write("\r" + " " * 60 + "\r")
    return {
        "root": root,
        "rootName": root_name,
        "sep": os.sep,
        "generated": int(time.time()),
        "folders": folders,
        "files": files,
        "errors": errors,
        "version": VERSION,
    }


def render_html(data, title):
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    return (HTML_TEMPLATE
            .replace("__TITLE__", html.escape(title))
            .replace("__INDEX_DATA__", payload))


# --------------------------------------------------------------------------- native open

def open_native(path):
    if IS_WINDOWS:
        os.startfile(path)  # noqa: S606 - the user clicked this file
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def reveal_native(path):
    """Open the containing folder with the item selected."""
    if IS_WINDOWS:
        subprocess.Popen('explorer /select,"%s"' % path)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", path])
    else:
        subprocess.Popen(["xdg-open", os.path.dirname(path) or path])


def folder_abs(data, i):
    rel = data["folders"][i][0]
    return os.path.join(data["root"], rel) if rel else data["root"]


# --------------------------------------------------------------------------- live server

class LiveState:
    def __init__(self, args, title):
        self.args = args
        self.title = title
        self.token = secrets.token_urlsafe(24)
        self.lock = threading.Lock()
        self.allowed_hosts = set()
        self.data = None
        self.html = b""

    def rebuild(self, quiet=False):
        a = self.args
        data = scan(a.root, a.exclude, a.skip_hidden, a.follow_links, quiet=quiet)
        data.update(mode="live", token=self.token, title=self.title)
        page = render_html(data, self.title).encode("utf-8")
        with self.lock:
            self.data, self.html = data, page
        return data


def make_handler(state):
    class Handler(BaseHTTPRequestHandler):
        server_version = "FolderIndex/" + VERSION

        def log_message(self, fmt, *args):  # keep the console quiet
            pass

        def _send(self, code, body, ctype):
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            self.wfile.write(body)

        def _json(self, code, obj):
            self._send(code, json.dumps(obj).encode("utf-8"), "application/json; charset=utf-8")

        def _host_ok(self):
            return self.headers.get("Host", "") in state.allowed_hosts

        def do_GET(self):
            if not self._host_ok():
                return self._json(403, {"ok": False, "error": "Forbidden host"})
            path = urlparse(self.path).path
            if path in ("/", "/index.html"):
                with state.lock:
                    body = state.html
                return self._send(200, body, "text/html; charset=utf-8")
            if path == "/favicon.ico":
                self.send_response(204)
                self.end_headers()
                return None
            return self._json(404, {"ok": False, "error": "Not found"})

        def do_POST(self):
            if not self._host_ok():
                return self._json(403, {"ok": False, "error": "Forbidden host"})
            token = self.headers.get("X-Token", "").encode("utf-8", "ignore")
            if not secrets.compare_digest(token, state.token.encode("ascii")):
                return self._json(403, {"ok": False, "error": "Invalid token - reload the page"})
            length = int(self.headers.get("Content-Length") or 0)
            if length > 10000:
                return self._json(413, {"ok": False, "error": "Request too large"})
            try:
                payload = json.loads(self.rfile.read(length) or b"{}")
            except ValueError:
                return self._json(400, {"ok": False, "error": "Bad JSON"})

            path = urlparse(self.path).path
            if path == "/api/open":
                return self._open(payload)
            if path == "/api/rescan":
                data = state.rebuild(quiet=True)
                print("  Rescanned: %d folders, %d files" % (len(data["folders"]), len(data["files"])))
                return self._json(200, {"ok": True, "files": len(data["files"])})
            return self._json(404, {"ok": False, "error": "Not found"})

        def _open(self, p):
            with state.lock:
                data = state.data
            kind, idx, action = p.get("kind"), p.get("id"), p.get("action")
            if not isinstance(idx, int) or isinstance(idx, bool) or action not in ("open", "reveal"):
                return self._json(400, {"ok": False, "error": "Bad request"})
            try:
                if kind == "file":
                    rec = data["files"][idx]
                    target = os.path.join(folder_abs(data, rec[1]), rec[0])
                elif kind == "folder":
                    target = folder_abs(data, idx)
                else:
                    return self._json(400, {"ok": False, "error": "Bad kind"})
            except IndexError:
                return self._json(404, {"ok": False, "error": "Unknown item - rescan the folder"})
            if not os.path.exists(target):
                return self._json(404, {"ok": False, "error": "It no longer exists on disk"})
            try:
                if action == "reveal" and kind == "file":
                    reveal_native(target)
                else:
                    open_native(target)
            except OSError as exc:
                return self._json(500, {"ok": False, "error": str(exc)})
            return self._json(200, {"ok": True})

    return Handler


def serve(args, title):
    state = LiveState(args, title)
    print("Scanning %s ..." % os.path.abspath(args.root))
    data = state.rebuild()
    print("  %d folders, %d files%s" % (len(data["folders"]), len(data["files"]),
                                        ", %d items skipped (no access)" % data["errors"] if data["errors"] else ""))
    if args.output:
        static = dict(data, mode="static", token="")
        Path(args.output).write_text(render_html(static, title), encoding="utf-8")
        print("  Static copy written to %s" % os.path.abspath(args.output))

    handler = make_handler(state)
    try:
        httpd = ThreadingHTTPServer(("127.0.0.1", args.port), handler)
    except OSError:
        httpd = ThreadingHTTPServer(("127.0.0.1", 0), handler)  # port busy: take a free one
    port = httpd.server_address[1]
    state.allowed_hosts = {"127.0.0.1:%d" % port, "localhost:%d" % port}
    url = "http://127.0.0.1:%d/" % port
    print("\nLive mode: %s" % url)
    print("Clicks open files in their apps and folders in the file explorer.")
    print("Press Ctrl+C to stop.\n")
    if not args.no_browser:
        webbrowser.open(url)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
    finally:
        httpd.server_close()


# --------------------------------------------------------------------------- main

def parse_args(argv=None):
    p = argparse.ArgumentParser(
        prog="folder_index.py",
        description="Build a visual, interactive HTML index of every file in a folder tree.",
        epilog=("examples:\n"
                '  python folder_index.py "C:\\Projects\\Docs"\n'
                '  python folder_index.py "C:\\Projects\\Docs" --serve\n'
                "  python folder_index.py . -x .git -x node_modules -o index.html"),
        formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("root", nargs="?", default=".", help="folder to index (default: current folder)")
    p.add_argument("-o", "--output", help="output HTML file (default: <folder-name>-file-index.html "
                                          "in the current folder; with --serve, only written if given)")
    p.add_argument("--serve", action="store_true",
                   help="live mode: local server, clicks open files in their apps and folders in Explorer")
    p.add_argument("--port", type=int, default=8765, help="port for --serve (default 8765, a free one if busy)")
    p.add_argument("--no-browser", action="store_true", help="do not open the browser automatically")
    p.add_argument("-x", "--exclude", action="append", default=[], metavar="PATTERN",
                   help='skip files/folders whose name or relative path matches a glob; repeatable '
                        '(e.g. -x .git -x node_modules -x "*.tmp")')
    p.add_argument("--skip-hidden", action="store_true", help="skip hidden and system files/folders")
    p.add_argument("--follow-links", action="store_true", help="follow symbolic links and junctions")
    p.add_argument("--title", help="page title (default: 'Folder Index - <folder-name>')")
    p.add_argument("--version", action="version", version="%(prog)s " + VERSION)
    return p.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    if not os.path.isdir(args.root):
        sys.exit("Error: not a folder: %s" % args.root)
    root_name = os.path.basename(os.path.abspath(args.root).rstrip("\\/")) or os.path.abspath(args.root)
    title = args.title or "Folder Index - %s" % root_name

    if args.serve:
        return serve(args, title)

    safe = re.sub(r"[^\w.-]+", "_", root_name).strip("_") or "folder"
    out = os.path.abspath(args.output or "%s-file-index.html" % safe)
    print("Scanning %s ..." % os.path.abspath(args.root))
    t0 = time.time()
    data = scan(args.root, args.exclude, args.skip_hidden, args.follow_links, skip_paths=[out])
    data.update(mode="static", token="", title=title)
    Path(out).write_text(render_html(data, title), encoding="utf-8")
    print("  %d folders, %d files in %.1fs%s" % (
        len(data["folders"]), len(data["files"]), time.time() - t0,
        ", %d items skipped (no access)" % data["errors"] if data["errors"] else ""))
    print("Saved: %s" % out)
    print("Tip: run with --serve to open files in their apps and folders in Explorer.")
    if not args.no_browser:
        webbrowser.open(Path(out).as_uri())
    return None


# --------------------------------------------------------------------------- page template

HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITLE__</title>
<style>
:root{
  --bg:#f4f5f9; --panel:#fff; --panel2:#fafbfd; --border:#e4e7ee; --border2:#cfd4df; --line:#eef0f5;
  --text:#1b2232; --muted:#677086; --muted2:#8b93a7; --accent:#5b5bd6; --accent2:#4646c2;
  --accent-soft:#ecebfd; --hover:#f3f4f9; --chip:#eef0f6; --track:#e9ebf2; --mark:#fde68a;
  --shadow:0 1px 2px rgba(16,24,40,.04),0 1px 3px rgba(16,24,40,.06);
  --shadow-lg:0 12px 32px rgba(16,24,40,.16),0 2px 6px rgba(16,24,40,.08);
  --folder:#e2a52b;
}
[data-theme=dark]{
  --bg:#0e1016; --panel:#161922; --panel2:#1a1e29; --border:#262b38; --border2:#3a4152; --line:#1f2330;
  --text:#e5e8f0; --muted:#97a0b5; --muted2:#7a8399; --accent:#8d8ef9; --accent2:#a5a6ff;
  --accent-soft:#25264d; --hover:#1d2130; --chip:#20242f; --track:#262b38; --mark:rgba(250,204,21,.35);
  --shadow:0 1px 2px rgba(0,0,0,.3); --shadow-lg:0 14px 36px rgba(0,0,0,.55); --folder:#e8b44a;
}
*{box-sizing:border-box}
[hidden]{display:none!important}
html,body{height:100%}
body{margin:0;background:var(--bg);color:var(--text);font:13.5px/1.4 "Segoe UI Variable","Segoe UI",system-ui,-apple-system,Roboto,sans-serif;display:flex;flex-direction:column;overflow:hidden}
button{font:inherit;color:inherit;cursor:pointer}
input,select{font:inherit;color:inherit}
svg{width:16px;height:16px;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0}
.mono{font-family:ui-monospace,"Cascadia Mono",Consolas,monospace}
::-webkit-scrollbar{width:10px;height:10px}
::-webkit-scrollbar-thumb{background:var(--border2);border-radius:10px;border:2px solid transparent;background-clip:padding-box}
::-webkit-scrollbar-track{background:transparent}
mark{background:var(--mark);color:inherit;border-radius:2px;padding:0 1px}

/* header */
.top{display:flex;align-items:center;justify-content:space-between;gap:16px;padding:14px 20px}
.brand{display:flex;align-items:center;gap:12px;min-width:0}
.logo{width:40px;height:40px;border-radius:11px;background:linear-gradient(135deg,#6366f1,#a855f7);color:#fff;display:grid;place-items:center;box-shadow:0 4px 12px rgba(99,102,241,.35);flex-shrink:0}
.logo svg{width:22px;height:22px}
.brand-text{min-width:0}
h1{margin:0;font-size:17px;font-weight:700;letter-spacing:-.01em;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.rootpath{border:0;background:none;padding:0;color:var(--muted);font-size:12px;max-width:60vw;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;display:block;cursor:copy}
.rootpath:hover{color:var(--accent)}
.top-right{display:flex;align-items:center;gap:8px;flex-shrink:0}
.meta{color:var(--muted);font-size:12px;margin-right:4px}
.pill{display:inline-flex;align-items:center;gap:6px;height:26px;padding:0 10px;border-radius:13px;font-size:12px;font-weight:600;background:var(--chip);color:var(--muted);cursor:default}
.pill::before{content:"";width:7px;height:7px;border-radius:50%;background:currentColor}
.pill.live{background:rgba(22,163,74,.12);color:#16a34a}
.pill.warn{background:rgba(217,119,6,.13);color:#d97706}
.btn{height:34px;padding:0 12px;border:1px solid var(--border);background:var(--panel);border-radius:9px;display:inline-flex;align-items:center;gap:7px;font-weight:500;box-shadow:var(--shadow);transition:border-color .15s,background .15s}
.btn:hover{border-color:var(--accent);color:var(--accent)}
.btn.icon{width:34px;padding:0;justify-content:center}

/* layout */
.layout{flex:1;min-height:0;display:grid;grid-template-columns:330px minmax(0,1fr);gap:16px;padding:0 20px 20px}
.panel{background:var(--panel);border:1px solid var(--border);border-radius:14px;box-shadow:var(--shadow)}
.side{display:flex;flex-direction:column;min-height:0;overflow:hidden}
.side-sec{padding:14px 14px 12px;border-bottom:1px solid var(--line)}
.side-sec.grow{flex:1;min-height:0;display:flex;flex-direction:column;border-bottom:0;padding-bottom:6px}
.sec-head{display:flex;align-items:center;justify-content:space-between;margin-bottom:8px}
.sec-title{font-size:11px;font-weight:700;letter-spacing:.07em;text-transform:uppercase;color:var(--muted)}
.side-sec>.sec-title{margin-bottom:8px}
.mini-btns{display:flex;gap:2px}
.mini-btns button{border:0;background:none;color:var(--muted);font-size:12px;padding:3px 7px;border-radius:6px}
.mini-btns button:hover{background:var(--hover);color:var(--accent)}

.seg{display:flex;flex-wrap:wrap;gap:3px;background:var(--chip);padding:3px;border-radius:10px}
.seg button{flex:1 0 34px;height:30px;border:0;border-radius:7px;background:transparent;color:var(--muted);font-weight:600;font-size:13px}
.seg button:hover{color:var(--text)}
.seg button.on{background:var(--panel);color:var(--accent);box-shadow:0 1px 3px rgba(16,24,40,.15)}
.hint{color:var(--muted);font-size:12px;margin:8px 2px 10px}
.switch{display:flex;align-items:center;gap:10px;cursor:pointer;user-select:none;font-size:12.5px}
.switch input{display:none}
.switch .track{width:32px;height:18px;border-radius:9px;background:var(--border2);position:relative;flex-shrink:0;transition:background .15s}
.switch .track::after{content:"";position:absolute;top:2px;left:2px;width:14px;height:14px;border-radius:50%;background:#fff;box-shadow:0 1px 2px rgba(0,0,0,.25);transition:transform .15s}
.switch input:checked+.track{background:var(--accent)}
.switch input:checked+.track::after{transform:translateX(14px)}
.switch.disabled{opacity:.45;cursor:not-allowed}

.search{display:flex;align-items:center;gap:8px;height:36px;padding:0 10px;border:1px solid var(--border);border-radius:10px;background:var(--panel);color:var(--muted);transition:border-color .15s,box-shadow .15s}
.search:focus-within{border-color:var(--accent);box-shadow:0 0 0 3px var(--accent-soft)}
.search input{flex:1;border:0;outline:0;background:none;min-width:0}
.search.small{height:32px;margin-bottom:8px}
.search kbd{font:11px ui-monospace,Consolas,monospace;border:1px solid var(--border);border-bottom-width:2px;border-radius:5px;padding:0 5px;color:var(--muted2)}
.search .clear{border:0;background:none;color:var(--muted);padding:2px;display:none}
.search.has .clear{display:block}

/* tree */
.tree{flex:1;overflow:auto;margin:0 -6px;padding:0 6px 6px}
.tn{display:flex;align-items:center;gap:5px;height:30px;padding:0 6px 0 calc(4px + var(--lvl)*16px);border-radius:7px;cursor:pointer;user-select:none}
.tn:hover{background:var(--hover)}
.caret{width:18px;height:18px;border:0;background:none;color:var(--muted2);display:grid;place-items:center;padding:0;border-radius:4px}
.caret svg{width:13px;height:13px;transition:transform .15s}
.caret.open svg{transform:rotate(90deg)}
.caret.leaf{visibility:hidden}
.cb{width:16px;height:16px;border:1.5px solid var(--border2);border-radius:4px;position:relative;flex-shrink:0;background:var(--panel);transition:background .1s,border-color .1s}
.cb.on,.cb.mixed{background:var(--accent);border-color:var(--accent)}
.cb.on::after{content:"";position:absolute;left:4px;top:1px;width:4px;height:8px;border:solid #fff;border-width:0 2px 2px 0;transform:rotate(45deg)}
.cb.mixed::after{content:"";position:absolute;left:2.5px;top:5.5px;width:8px;height:2px;background:#fff;border-radius:1px}
.ficon{display:grid;place-items:center;color:var(--folder)}
.ficon svg{fill:color-mix(in srgb,var(--folder) 22%,transparent)}
.tn.root .ficon{color:var(--accent)}
.tn.root .ficon svg{fill:none}
.tn-name{flex:1;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.tn.root .tn-name{font-weight:600}
.tn.dim .tn-name{color:var(--muted2)}
.tn-meta{font-size:11px;color:var(--muted);background:var(--chip);padding:1px 7px;border-radius:9px;font-variant-numeric:tabular-nums}
.tn-acts{display:none;gap:2px}
.tn:hover .tn-acts{display:flex}
.tn:hover .tn-meta{display:none}
.tn-acts button{border:0;background:var(--panel);border:1px solid var(--border);border-radius:6px;height:22px;padding:0 6px;font-size:11px;color:var(--muted);display:grid;place-items:center}
.tn-acts button:hover{color:var(--accent);border-color:var(--accent)}
.tn-acts svg{width:12px;height:12px}
.empty-small{color:var(--muted);font-size:12.5px;padding:16px 8px;text-align:center}

/* main */
.main{display:flex;flex-direction:column;gap:12px;min-height:0;min-width:0}
.cards{display:grid;grid-template-columns:repeat(3,minmax(140px,1fr)) minmax(280px,2fr);gap:12px}
.card{padding:12px 16px;min-width:0}
.card-label{font-size:11px;font-weight:700;letter-spacing:.07em;text-transform:uppercase;color:var(--muted)}
.card-value{font-size:24px;font-weight:700;letter-spacing:-.02em;margin-top:2px;font-variant-numeric:tabular-nums;white-space:nowrap}
.card-sub{color:var(--muted);font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.typebar{display:flex;height:10px;border-radius:5px;overflow:hidden;background:var(--track);margin:10px 0 8px}
.typebar i{display:block;height:100%;min-width:2px}
.typebar i+i{border-left:1.5px solid var(--panel)}
.legend{display:flex;flex-wrap:wrap;gap:4px 14px;font-size:12px;color:var(--muted)}
.legend span{display:inline-flex;align-items:center;gap:5px;white-space:nowrap}
.legend b{width:8px;height:8px;border-radius:50%}
.legend em{font-style:normal;color:var(--text);font-variant-numeric:tabular-nums}

.toolbar{padding:10px;display:flex;flex-direction:column;gap:9px}
.tool-row{display:flex;gap:8px}
.tool-row .search{flex:1}
select{height:36px;border:1px solid var(--border);border-radius:10px;background:var(--panel);padding:0 10px;min-width:190px;max-width:260px;outline:0}
select:focus{border-color:var(--accent)}
.chips{display:flex;flex-wrap:wrap;gap:6px}
.chip{height:28px;border:1px solid var(--border);background:var(--panel);border-radius:14px;padding:0 11px;display:inline-flex;align-items:center;gap:6px;font-size:12.5px;transition:all .12s}
.chip:hover{border-color:var(--border2);background:var(--hover)}
.chip b{width:8px;height:8px;border-radius:50%;background:var(--c)}
.chip em{font-style:normal;color:var(--muted);font-size:11.5px;font-variant-numeric:tabular-nums}
.chip.on{background:var(--accent-soft);border-color:var(--accent);color:var(--accent2)}
.chip.on em{color:var(--accent2)}

/* table */
.table-panel{flex:1;min-height:0;display:flex;flex-direction:column;overflow:hidden}
.scroller{flex:1;min-height:0;overflow:auto}
.grid-inner{min-width:1020px;position:relative}
.thead,.tr{display:grid;grid-template-columns:minmax(230px,2.4fr) minmax(180px,2fr) 82px 150px 138px 138px 104px}
.thead{position:sticky;top:0;z-index:3;height:40px;background:var(--panel2);border-bottom:1px solid var(--border)}
.th{display:flex;align-items:center;gap:6px;padding:0 12px;font-size:11.5px;font-weight:700;letter-spacing:.05em;text-transform:uppercase;color:var(--muted);user-select:none;cursor:pointer;white-space:nowrap}
.th:hover{color:var(--text)}
.th .arrow{opacity:0;font-size:10px;transition:opacity .1s}
.th:hover .arrow{opacity:.5}
.th.sorted{color:var(--accent)}
.th.sorted .arrow{opacity:1}
.th.acts{cursor:default}
.tbody{position:relative}
.tr{position:absolute;left:0;right:0;height:40px;align-items:center;border-bottom:1px solid var(--line);cursor:pointer}
.tr:hover{background:var(--hover)}
.tr.sel{background:var(--accent-soft);box-shadow:inset 3px 0 0 var(--accent)}
.td{padding:0 12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0}
.c-name{display:flex;align-items:center;gap:10px}
.nm{overflow:hidden;text-overflow:ellipsis;font-weight:500}
.badge{min-width:40px;height:22px;padding:0 5px;border-radius:6px;font:700 10px/22px "Segoe UI",system-ui,sans-serif;letter-spacing:.03em;text-align:center;color:var(--c);background:color-mix(in srgb,var(--c) 14%,transparent);flex-shrink:0}
.c-folder{color:var(--muted);font-size:12.5px}
.rootlbl{color:var(--muted2);font-style:italic}
.c-ext{color:var(--muted);font-size:12.5px}
.c-size{display:flex;align-items:center;gap:8px}
.sbar{width:52px;height:6px;border-radius:3px;background:var(--track);overflow:hidden;flex-shrink:0}
.sbar i{display:block;height:100%;border-radius:3px;opacity:.8}
.sv{flex:1;text-align:right;font-variant-numeric:tabular-nums}
.c-date{color:var(--muted);font-variant-numeric:tabular-nums;font-size:12.5px}
.c-acts{display:flex;gap:4px;justify-content:flex-end;opacity:0;transition:opacity .1s}
.tr:hover .c-acts,.tr.sel .c-acts{opacity:1}
.c-acts button{width:28px;height:28px;border:1px solid transparent;border-radius:7px;background:none;color:var(--muted);display:grid;place-items:center;padding:0}
.c-acts button:hover{background:var(--panel);border-color:var(--border);color:var(--accent)}
.c-acts svg{width:15px;height:15px}
.c-acts .dots svg{fill:currentColor;stroke:none}
.empty{padding:70px 20px;text-align:center;color:var(--muted)}
.empty svg{width:40px;height:40px;stroke-width:1.3;color:var(--border2);margin-bottom:8px}
.empty b{display:block;color:var(--text);font-size:14px;margin-bottom:4px}
.tfoot{height:36px;flex-shrink:0;border-top:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;gap:12px;padding:0 14px;font-size:12px;color:var(--muted);background:var(--panel2)}
.tfoot b{color:var(--text)}

/* menu, toast */
.menu{position:fixed;z-index:50;width:320px;background:var(--panel);border:1px solid var(--border);border-radius:12px;box-shadow:var(--shadow-lg);padding:6px;animation:pop .12s ease-out}
@keyframes pop{from{opacity:0;transform:scale(.97)}to{opacity:1;transform:none}}
.m-head{display:flex;gap:10px;align-items:flex-start;padding:8px 8px 10px;border-bottom:1px solid var(--line);margin-bottom:4px}
.m-title{font-weight:600;word-break:break-all}
.m-sub{font-size:11.5px;color:var(--muted);word-break:break-all;margin-top:2px}
.menu button{display:flex;align-items:center;gap:10px;width:100%;padding:8px 10px;border:0;background:none;border-radius:8px;text-align:left}
.menu button:hover{background:var(--hover);color:var(--accent)}
.menu button span{flex:1}
.menu kbd{font-size:11px;color:var(--muted2)}
.m-sep{height:1px;background:var(--line);margin:4px 6px}
.m-note{font-size:11.5px;color:var(--muted);padding:8px 10px 4px;border-top:1px solid var(--line);margin-top:4px}
.m-note code{background:var(--chip);padding:0 4px;border-radius:4px}
.toast{position:fixed;left:50%;bottom:26px;transform:translate(-50%,20px);opacity:0;pointer-events:none;background:#111827;color:#fff;padding:10px 16px;border-radius:10px;font-size:13px;box-shadow:var(--shadow-lg);transition:all .2s;max-width:80vw;z-index:60;word-break:break-all}
.toast.show{opacity:1;transform:translate(-50%,0)}
.toast.err{background:#b42318}

@media (max-width:1250px){.cards{grid-template-columns:repeat(3,1fr)}.card.wide{grid-column:1/-1}}
@media (max-width:900px){
  body{overflow:auto}
  .layout{grid-template-columns:1fr}
  .side{max-height:46vh}
  .table-panel{min-height:70vh}
  .meta{display:none}
}
</style>
</head>
<body>
<header class="top">
  <div class="brand">
    <div class="logo" id="logo"></div>
    <div class="brand-text">
      <h1 id="title"></h1>
      <button class="rootpath mono" id="rootpath" title="Click to copy the root path"></button>
    </div>
  </div>
  <div class="top-right">
    <span class="meta" id="scan-meta"></span>
    <span class="pill warn" id="err-pill" hidden></span>
    <span class="pill" id="mode-pill"></span>
    <button class="btn" id="btn-rescan" hidden title="Scan the folder again"></button>
    <button class="btn" id="btn-csv" title="Download the files shown as CSV"></button>
    <button class="btn icon" id="btn-theme" title="Toggle light / dark theme"></button>
  </div>
</header>

<div class="layout">
  <aside class="panel side">
    <section class="side-sec" id="depth-sec">
      <div class="sec-title">Folder depth</div>
      <div class="seg" id="depth-seg"></div>
      <div class="hint" id="depth-hint"></div>
      <label class="switch" id="deeper-wrap" title="When on, files below the chosen level are shown and counted under their folder at that level">
        <input type="checkbox" id="deeper"><span class="track"></span><span>Include files from deeper subfolders</span>
      </label>
    </section>
    <section class="side-sec grow">
      <div class="sec-head">
        <div class="sec-title">Folders</div>
        <div class="mini-btns">
          <button id="t-all" title="Select every folder">All</button>
          <button id="t-none" title="Clear the selection">None</button>
          <button id="t-exp" title="Expand every folder">Expand</button>
          <button id="t-col" title="Collapse to the first level">Collapse</button>
        </div>
      </div>
      <div class="search small" id="tree-search"><span id="i-search2"></span><input id="tree-filter" placeholder="Filter folders..." autocomplete="off"><button class="clear" id="tree-clear" title="Clear"></button></div>
      <div class="tree" id="tree"></div>
    </section>
  </aside>

  <main class="main">
    <div class="cards">
      <div class="panel card"><div class="card-label">Files shown</div><div class="card-value" id="st-files"></div><div class="card-sub" id="st-files-sub"></div></div>
      <div class="panel card"><div class="card-label">Total size</div><div class="card-value" id="st-size"></div><div class="card-sub" id="st-size-sub"></div></div>
      <div class="panel card"><div class="card-label">Folders selected</div><div class="card-value" id="st-folders"></div><div class="card-sub" id="st-folders-sub"></div></div>
      <div class="panel card wide"><div class="card-label">Size by type</div><div class="typebar" id="typebar"></div><div class="legend" id="legend"></div></div>
    </div>

    <div class="panel toolbar">
      <div class="tool-row">
        <div class="search" id="main-search"><span id="i-search"></span><input id="search" placeholder="Search file names and folder paths..." autocomplete="off"><button class="clear" id="search-clear" title="Clear"></button><kbd>/</kbd></div>
        <select id="ext" title="Filter by extension"></select>
      </div>
      <div class="chips" id="chips"></div>
    </div>

    <div class="panel table-panel">
      <div class="scroller" id="scroller">
        <div class="grid-inner">
          <div class="thead" id="thead"></div>
          <div class="tbody" id="body"></div>
          <div class="empty" id="empty" hidden></div>
        </div>
      </div>
      <div class="tfoot" id="tfoot"></div>
    </div>
  </main>
</div>

<div class="menu" id="menu" hidden></div>
<div class="toast" id="toast"></div>

<script id="index-data" type="application/json">__INDEX_DATA__</script>
<script>
(() => {
'use strict';
const D = JSON.parse(document.getElementById('index-data').textContent);
const LIVE = D.mode === 'live';
const SEP = D.sep || '\\';
const ROW = 40;
const $ = s => document.querySelector(s);
const nf = new Intl.NumberFormat('en-US');
const collator = new Intl.Collator('en', { numeric: true, sensitivity: 'base' });
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

/* ---------- icons ---------- */
const svg = d => `<svg viewBox="0 0 24 24" aria-hidden="true">${d}</svg>`;
const ICON = {
  logo: svg('<rect x="3" y="3" width="7" height="5" rx="1.2"/><rect x="14" y="10" width="7" height="5" rx="1.2"/><rect x="14" y="17" width="7" height="5" rx="1.2"/><path d="M6.5 8v11.5H14M6.5 12.5H14"/>'),
  folder: svg('<path d="M3 7.5A2.5 2.5 0 0 1 5.5 5h3.6l2.2 2.2h7.2A2.5 2.5 0 0 1 21 9.7v7.8a2.5 2.5 0 0 1-2.5 2.5h-13A2.5 2.5 0 0 1 3 17.5z"/>'),
  drive: svg('<rect x="3" y="12" width="18" height="8" rx="2"/><path d="M5 12l2.2-7h9.6L19 12"/><path d="M16.5 16h.01"/>'),
  folderOpen: svg('<path d="M4 19h13.6a2 2 0 0 0 1.9-1.4l1.9-6A1.5 1.5 0 0 0 20 9.6H8.2a2 2 0 0 0-1.9 1.4L4 19zm0 0a1.5 1.5 0 0 1-1-1.4V6.5A1.5 1.5 0 0 1 4.5 5h4l2 2h6A1.5 1.5 0 0 1 18 8.5v1.1"/>'),
  open: svg('<path d="M14 4h6v6"/><path d="M20 4l-9 9"/><path d="M18 14v4.5A1.5 1.5 0 0 1 16.5 20h-11A1.5 1.5 0 0 1 4 18.5v-11A1.5 1.5 0 0 1 5.5 6H10"/>'),
  chev: svg('<path d="M9 6l6 6-6 6"/>'),
  copy: svg('<rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15V5.5A1.5 1.5 0 0 1 6.5 4H15"/>'),
  filter: svg('<path d="M3 5h18l-7 8.2V19l-4 1.5v-7.3z"/>'),
  dots: svg('<circle cx="5" cy="12" r="1.7"/><circle cx="12" cy="12" r="1.7"/><circle cx="19" cy="12" r="1.7"/>'),
  search: svg('<circle cx="11" cy="11" r="7"/><path d="M20 20l-3.6-3.6"/>'),
  x: svg('<path d="M6 6l12 12M18 6L6 18"/>'),
  sun: svg('<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>'),
  moon: svg('<path d="M20.5 13.2A8.5 8.5 0 1 1 10.8 3.5a6.6 6.6 0 0 0 9.7 9.7z"/>'),
  refresh: svg('<path d="M20 12a8 8 0 1 1-2.3-5.7"/><path d="M20 4v5h-5"/>'),
  download: svg('<path d="M12 4v11"/><path d="M7.5 10.5L12 15l4.5-4.5"/><path d="M5 20h14"/>'),
  empty: svg('<circle cx="11" cy="11" r="7"/><path d="M20 20l-3.6-3.6M8.5 11h5"/>'),
};

/* ---------- categories ---------- */
const CATS = [
  { id: 'pdf', label: 'PDF', color: '#e5484d', ext: 'pdf' },
  { id: 'doc', label: 'Documents', color: '#3b82f6', ext: 'doc docx docm dot dotx odt rtf txt md markdown pages wpd log tex' },
  { id: 'sheet', label: 'Spreadsheets', color: '#16a34a', ext: 'xls xlsx xlsm xlsb xltx ods csv tsv numbers' },
  { id: 'slides', label: 'Presentations', color: '#f97316', ext: 'ppt pptx pptm pps ppsx potx odp key' },
  { id: 'mail', label: 'Email', color: '#0891b2', ext: 'msg eml oft pst ost mbox' },
  { id: 'image', label: 'Images', color: '#a855f7', ext: 'png jpg jpeg gif bmp svg webp ico tif tiff heic heif psd ai raw cr2 nef avif' },
  { id: 'video', label: 'Video', color: '#db2777', ext: 'mp4 mov avi mkv webm wmv flv m4v mpg mpeg 3gp' },
  { id: 'audio', label: 'Audio', color: '#65a30d', ext: 'mp3 wav flac aac ogg m4a wma opus mid midi' },
  { id: 'archive', label: 'Archives', color: '#d97706', ext: 'zip rar 7z tar gz tgz bz2 xz iso cab zst' },
  { id: 'code', label: 'Code & data', color: '#6366f1', ext: 'js mjs cjs ts tsx jsx py pyw ipynb java cs cpp cc cxx c h hpp go rs rb php kt kts swift scala sh bash zsh ps1 psm1 psd1 bat cmd sql html htm css scss sass less vue svelte json jsonc xml xsd xsl yml yaml toml ini cfg conf env gradle properties feature lock r dart lua pl' },
  { id: 'exe', label: 'Executables', color: '#475569', ext: 'exe msi dll sys com app dmg apk jar deb rpm lnk url' },
  { id: 'other', label: 'Other', color: '#94a3b8', ext: '' },
];
const CAT_BY_EXT = Object.create(null);
CATS.forEach(c => c.ext.split(' ').filter(Boolean).forEach(e => { CAT_BY_EXT[e] = c; }));
const OTHER = CATS[CATS.length - 1];
const RUNNABLE = new Set('exe msi bat cmd com ps1 psm1 vbs vbe js jse wsf wsh scr jar lnk reg hta cpl msc'.split(' '));

/* ---------- data model ---------- */
const folders = D.folders.map((r, i) => ({ i, rel: r[0], name: r[1], parent: r[2], depth: r[3], children: [], direct: 0, directSize: 0, end: i + 1, anc: null }));
for (const f of folders) {
  if (f.parent >= 0) folders[f.parent].children.push(f.i);
  f.anc = f.parent >= 0 ? folders[f.parent].anc.concat(f.i) : [f.i];   // anc[k] = ancestor at depth k
}
for (let i = folders.length - 1; i >= 0; i--) {
  const f = folders[i];
  if (f.children.length) f.end = folders[f.children[f.children.length - 1]].end;   // pre-order subtree range
}
let maxDepth = 0;
for (const f of folders) if (f.depth > maxDepth) maxDepth = f.depth;

let maxSize = 0, totalSize = 0;
const files = D.files.map((r, i) => {
  const name = r[0], dot = name.lastIndexOf('.');
  const ext = dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
  const fo = folders[r[1]];
  fo.direct++; fo.directSize += r[2];
  if (r[2] > maxSize) maxSize = r[2];
  totalSize += r[2];
  return { i, name, folder: r[1], size: r[2], ctime: r[3], mtime: r[4], ext, cat: CAT_BY_EXT[ext] || OTHER, key: (name + '\u0000' + fo.rel).toLowerCase() };
});
const logMax = Math.log(maxSize + 1) || 1;

const joinPath = (a, b) => !b ? a : (a.endsWith(SEP) ? a + b : a + SEP + b);
const folderAbs = i => joinPath(D.root, folders[i].rel);
const fileAbs = i => joinPath(folderAbs(files[i].folder), files[i].name);

/* ---------- formatting ---------- */
function fmtSize(b) {
  if (b < 1024) return b + ' B';
  const u = ['KB', 'MB', 'GB', 'TB']; let v = b / 1024, k = 0;
  while (v >= 1024 && k < u.length - 1) { v /= 1024; k++; }
  return (v < 100 ? v.toFixed(1) : Math.round(v)) + ' ' + u[k];
}
const p2 = n => String(n).padStart(2, '0');
function fmtDate(sec) { const d = new Date(sec * 1000); return `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())} ${p2(d.getHours())}:${p2(d.getMinutes())}`; }
function fmtLong(sec) { return new Date(sec * 1000).toLocaleString('en-US', { dateStyle: 'full', timeStyle: 'medium' }); }
function hl(text, toks) {
  if (!toks.length) return esc(text);
  const low = text.toLowerCase();
  if (low.length !== text.length) return esc(text);
  const m = new Uint8Array(text.length);
  for (const t of toks) { let p = low.indexOf(t); while (p >= 0) { m.fill(1, p, p + t.length); p = low.indexOf(t, p + t.length); } }
  let out = '', on = 0;
  for (let k = 0; k < text.length; k++) {
    if (m[k] !== on) { out += on ? '</mark>' : '<mark>'; on = m[k]; }
    out += esc(text[k]);
  }
  return on ? out + '</mark>' : out;
}

/* ---------- state ---------- */
const S = {
  depth: 'all', deeper: false,
  checked: new Uint8Array(folders.length).fill(1),
  expanded: new Set([0]),
  search: '', cats: new Set(), ext: '*',
  sortKey: 'folder', sortDir: 1, treeFilter: '', selected: -1,
};
const effDepth = () => S.depth === 'all' ? Infinity : S.depth;
const tokens = () => S.search.toLowerCase().split(/\s+/).filter(Boolean);

/* ---------- depth ---------- */
function renderDepth() {
  let h = '';
  for (let d = 1; d <= maxDepth; d++) h += `<button data-d="${d}" class="${S.depth === d ? 'on' : ''}" title="Root + levels 1-${d}">${d}</button>`;
  h += `<button data-d="all" class="${S.depth === 'all' ? 'on' : ''}" title="Every level">All</button>`;
  $('#depth-seg').innerHTML = h;
  $('#depth-hint').textContent = S.depth === 'all'
    ? `All ${maxDepth} levels: every file in every subfolder`
    : (S.depth === 1 ? 'Root files + level 1 folders' : `Root files + folder levels 1\u2013${S.depth}`);
  const off = S.depth === 'all';
  $('#deeper').disabled = off;
  $('#deeper').checked = S.deeper;
  $('#deeper-wrap').classList.toggle('disabled', off);
}

/* ---------- folder tree ---------- */
let cnt, triAll, triAny;
function computeTree() {
  const Dp = effDepth(), n = folders.length;
  cnt = new Float64Array(n); triAll = new Uint8Array(n); triAny = new Uint8Array(n);
  for (const f of folders) {
    if (!f.direct) continue;
    const t = f.depth <= Dp ? f.i : (S.deeper ? f.anc[Dp] : -1);
    if (t < 0) continue;
    for (const a of folders[t].anc) cnt[a] += f.direct;
  }
  for (let i = n - 1; i >= 0; i--) {
    const f = folders[i];
    if (f.depth > Dp) continue;
    let all = S.checked[i], any = S.checked[i];
    for (const c of f.children) { if (folders[c].depth > Dp) continue; all &= triAll[c]; any |= triAny[c]; }
    triAll[i] = all; triAny[i] = any;
  }
}
function treeRow(f, hasKids, open, q) {
  const st = triAll[f.i] ? 'on' : (triAny[f.i] ? 'mixed' : '');
  const c = cnt[f.i];
  return `<div class="tn${c ? '' : ' dim'}${f.i === 0 ? ' root' : ''}" data-i="${f.i}" style="--lvl:${f.depth}">`
    + `<button class="caret${hasKids ? (open ? ' open' : '') : ' leaf'}" data-act="toggle" tabindex="-1">${ICON.chev}</button>`
    + `<span class="cb ${st}" data-act="check" role="checkbox" aria-checked="${st === 'on' ? 'true' : st === 'mixed' ? 'mixed' : 'false'}"></span>`
    + `<span class="ficon" data-act="check">${f.i === 0 ? ICON.drive : ICON.folder}</span>`
    + `<span class="tn-name" data-act="check" title="${esc(folderAbs(f.i))}">${hl(f.name, q ? [q] : [])}</span>`
    + `<span class="tn-meta" title="${nf.format(c)} files in scope">${nf.format(c)}</span>`
    + `<span class="tn-acts"><button data-act="only" title="Select only this folder (with its subfolders)">only</button><button data-act="open" title="${LIVE ? 'Open folder in the file explorer' : 'Open folder in a new browser tab'}">${ICON.open}</button></span>`
    + `</div>`;
}
function renderTree() {
  computeTree();
  const Dp = effDepth(), q = S.treeFilter.trim().toLowerCase();
  let show = null;
  if (q) {
    show = new Uint8Array(folders.length);
    for (const f of folders) if (f.depth <= Dp && f.name.toLowerCase().includes(q)) for (const a of f.anc) show[a] = 1;
  }
  const out = [];
  const visit = i => {
    const f = folders[i];
    const kids = f.children.filter(c => folders[c].depth <= Dp && (!show || show[c]));
    const open = show ? true : S.expanded.has(i);
    out.push(treeRow(f, kids.length > 0, open, q));
    if (open) for (const c of kids) visit(c);
  };
  if (!show || show[0]) visit(0);
  $('#tree').innerHTML = out.length ? out.join('') : '<div class="empty-small">No folders match</div>';
}

/* ---------- filtering & sorting ---------- */
let view = [];
const COLS = [
  { k: 'name', label: 'Name' }, { k: 'folder', label: 'Folder' }, { k: 'ext', label: 'Type' },
  { k: 'size', label: 'Size', num: true }, { k: 'ctime', label: 'Created', num: true }, { k: 'mtime', label: 'Modified', num: true },
];
function apply() {
  const Dp = effDepth(), toks = tokens(), ch = S.checked;
  const fok = new Uint8Array(folders.length);
  for (const f of folders) fok[f.i] = f.depth <= Dp ? ch[f.i] : (S.deeper ? ch[f.anc[Dp]] : 0);
  const base = [];
  for (const f of files) {
    if (!fok[f.folder]) continue;
    if (toks.length && !toks.every(t => f.key.includes(t))) continue;
    base.push(f);
  }
  const catCnt = new Map();
  for (const f of base) catCnt.set(f.cat, (catCnt.get(f.cat) || 0) + 1);
  const byCat = S.cats.size ? base.filter(f => S.cats.has(f.cat.id)) : base;
  const extCnt = new Map();
  for (const f of byCat) extCnt.set(f.ext, (extCnt.get(f.ext) || 0) + 1);
  view = S.ext !== '*' ? byCat.filter(f => f.ext === S.ext) : byCat;
  sortView();
  renderChips(catCnt); renderExt(extCnt); renderStats(); renderTable();
}
function sortView() {
  const k = S.sortKey, d = S.sortDir;
  view.sort((a, b) => {
    let r;
    if (k === 'folder') r = a.folder - b.folder;                       // folders are in tree order
    else if (k === 'name' || k === 'ext') r = collator.compare(a[k], b[k]);
    else r = a[k] - b[k];
    if (!r && k !== 'name') return collator.compare(a.name, b.name);   // tie-break: name A-Z
    return r * d;
  });
}
function refresh() { renderDepth(); renderTree(); apply(); }

/* ---------- toolbar ---------- */
function renderChips(catCnt) {
  let h = `<button class="chip${S.cats.size ? '' : ' on'}" data-cat="">All types</button>`;
  for (const c of CATS) {
    const n = catCnt.get(c) || 0;
    if (!n && !S.cats.has(c.id)) continue;
    h += `<button class="chip${S.cats.has(c.id) ? ' on' : ''}" data-cat="${c.id}" style="--c:${c.color}"><b></b>${c.label}<em>${nf.format(n)}</em></button>`;
  }
  $('#chips').innerHTML = h;
}
function renderExt(extCnt) {
  const list = [...extCnt].sort((a, b) => b[1] - a[1] || collator.compare(a[0], b[0]));
  if (S.ext !== '*' && !extCnt.has(S.ext)) list.unshift([S.ext, 0]);
  $('#ext').innerHTML = `<option value="*">All extensions (${list.length})</option>`
    + list.map(([e, n]) => `<option value="${esc(e)}">${e ? '.' + esc(e) : '(no extension)'} \u2014 ${nf.format(n)}</option>`).join('');
  $('#ext').value = S.ext;
}
function renderStats() {
  let sz = 0; const catSz = new Map();
  for (const f of view) { sz += f.size; catSz.set(f.cat, (catSz.get(f.cat) || 0) + f.size); }
  $('#st-files').textContent = nf.format(view.length);
  $('#st-files-sub').textContent = `of ${nf.format(files.length)} files in total`;
  $('#st-size').textContent = fmtSize(sz);
  $('#st-size-sub').textContent = `of ${fmtSize(totalSize)} in total`;
  const Dp = effDepth(); let scope = 0, sel = 0;
  for (const f of folders) if (f.i && f.depth <= Dp) { scope++; if (S.checked[f.i]) sel++; }
  $('#st-folders').textContent = nf.format(sel);
  $('#st-folders-sub').textContent = `of ${nf.format(scope)} in scope \u00b7 ${S.depth === 'all' ? 'all levels' : (S.depth === 1 ? 'level 1' : 'levels 1\u2013' + S.depth)}`;
  const arr = [...catSz].filter(x => x[1] > 0).sort((a, b) => b[1] - a[1]);
  $('#typebar').innerHTML = sz ? arr.map(([c, v]) => `<i style="width:${(v / sz * 100).toFixed(2)}%;background:${c.color}" title="${c.label}: ${fmtSize(v)} (${(v / sz * 100).toFixed(1)}%)"></i>`).join('') : '';
  $('#legend').innerHTML = sz
    ? arr.slice(0, 6).map(([c, v]) => `<span><b style="background:${c.color}"></b>${c.label} <em>${fmtSize(v)}</em></span>`).join('') + (arr.length > 6 ? `<span>+${arr.length - 6} more</span>` : '')
    : '<span>No files shown</span>';
}

/* ---------- table ---------- */
function renderHead() {
  $('#thead').innerHTML = COLS.map(c => {
    const on = S.sortKey === c.k;
    return `<div class="th${on ? ' sorted' : ''}" data-k="${c.k}" title="Sort by ${c.label.toLowerCase()}">${c.label}<span class="arrow">${on ? (S.sortDir > 0 ? '\u25b2' : '\u25bc') : '\u25b2\u25bc'}</span></div>`;
  }).join('') + '<div class="th acts"></div>';
}
function rowHtml(f, k, toks) {
  const fo = folders[f.folder];
  const pct = f.size ? Math.max(4, Math.log(f.size + 1) / logMax * 100) : 0;
  const lbl = (f.ext || 'file').slice(0, 4).toUpperCase();
  return `<div class="tr${f.i === S.selected ? ' sel' : ''}" data-i="${f.i}" style="top:${k * ROW}px">`
    + `<div class="td c-name"><span class="badge" style="--c:${f.cat.color}" title="${f.cat.label}">${esc(lbl)}</span><span class="nm" title="${esc(f.name)}">${hl(f.name, toks)}</span></div>`
    + `<div class="td c-folder" title="${esc(folderAbs(f.folder))}">${fo.rel ? hl(fo.rel, toks) : '<span class="rootlbl">(root)</span>'}</div>`
    + `<div class="td c-ext">${f.ext ? esc('.' + f.ext) : '\u2014'}</div>`
    + `<div class="td c-size" title="${nf.format(f.size)} bytes"><span class="sbar"><i style="width:${pct.toFixed(1)}%;background:${f.cat.color}"></i></span><span class="sv">${fmtSize(f.size)}</span></div>`
    + `<div class="td c-date" title="Created: ${fmtLong(f.ctime)}">${fmtDate(f.ctime)}</div>`
    + `<div class="td c-date" title="Modified: ${fmtLong(f.mtime)}">${fmtDate(f.mtime)}</div>`
    + `<div class="td c-acts"><button data-act="open" title="Open file">${ICON.open}</button><button data-act="reveal" title="Show in folder">${ICON.folderOpen}</button><button class="dots" data-act="menu" title="More actions">${ICON.dots}</button></div>`
    + `</div>`;
}
function renderRows() {
  const sc = $('#scroller');
  const first = Math.max(0, Math.floor(sc.scrollTop / ROW) - 8);
  const last = Math.min(view.length, Math.ceil((sc.scrollTop + sc.clientHeight) / ROW) + 8);
  const toks = tokens();
  let h = '';
  for (let k = first; k < last; k++) h += rowHtml(view[k], k, toks);
  $('#body').innerHTML = h;
}
function renderTable() {
  $('#body').style.height = view.length * ROW + 'px';
  $('#scroller').scrollTop = 0;
  const em = $('#empty');
  em.hidden = view.length > 0;
  if (!view.length) {
    const why = files.length === 0 ? 'This folder has no files.'
      : 'Try a different search, select more folders, raise the depth or turn on \u201cInclude files from deeper subfolders\u201d.';
    em.innerHTML = `${ICON.empty}<b>No files match</b>${why}`;
  }
  renderRows(); renderFooter();
}
function renderFooter() {
  const c = COLS.find(x => x.k === S.sortKey);
  $('#tfoot').innerHTML = `<span>Showing <b>${nf.format(view.length)}</b> of ${nf.format(files.length)} files \u00b7 sorted by ${c.label.toLowerCase()} ${S.sortDir > 0 ? '\u2191' : '\u2193'}</span>`
    + `<span>Click a file for actions \u00b7 double-click to open${LIVE ? '' : ' \u00b7 static mode: files open in the browser'}</span>`;
}

/* ---------- actions ---------- */
let toastTimer;
function toast(msg, err) {
  const t = $('#toast');
  t.textContent = msg; t.className = 'toast show' + (err ? ' err' : '');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.className = 'toast' + (err ? ' err' : ''); }, err ? 5000 : 2400);
}
async function copyText(text) {
  try { await navigator.clipboard.writeText(text); }
  catch (e) {
    const ta = document.createElement('textarea'); ta.value = text; ta.style.cssText = 'position:fixed;opacity:0';
    document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove();
  }
  toast('Copied: ' + text);
}
function toFileUrl(p, isDir) {
  let s = p.replace(/\\/g, '/'), prefix = 'file:///';
  if (s.startsWith('//')) { prefix = 'file://'; s = s.slice(2); }       // UNC path \\server\share
  else if (s.startsWith('/')) s = s.slice(1);
  let u = prefix + s.split('/').map((seg, k) => (k === 0 && /^[A-Za-z]:$/.test(seg)) ? seg : encodeURIComponent(seg)).join('/');
  if (isDir && !u.endsWith('/')) u += '/';
  return u;
}
function openUrl(u) {
  const a = document.createElement('a'); a.href = u; a.target = '_blank'; a.rel = 'noopener';
  document.body.appendChild(a); a.click(); a.remove();
}
async function doAction(kind, i, action) {
  if (kind === 'file' && action === 'open' && RUNNABLE.has(files[i].ext)) {
    if (!confirm(`"${files[i].name}" is a program or script. Opening it will run it.\n\nRun it?`)) return;
  }
  if (LIVE) {
    try {
      const r = await fetch('api/open', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Token': D.token }, body: JSON.stringify({ kind, id: i, action }) });
      const j = await r.json().catch(() => ({}));
      if (!r.ok || !j.ok) throw new Error(j.error || ('HTTP ' + r.status));
      const name = kind === 'file' ? files[i].name : folders[i].name;
      toast(action === 'reveal' ? `Showing \u201c${name}\u201d in its folder` : `Opening \u201c${name}\u201d\u2026`);
    } catch (e) {
      toast('Could not open: ' + (e instanceof TypeError ? 'the local server is not running. Start the script with --serve again.' : e.message), true);
    }
    return;
  }
  const isFileOpen = kind === 'file' && action === 'open';
  const p = kind === 'file' ? (isFileOpen ? fileAbs(i) : folderAbs(files[i].folder)) : folderAbs(i);
  openUrl(toFileUrl(p, !isFileOpen));
  toast(isFileOpen ? 'Opened in a new browser tab' : 'Folder opened in a new browser tab');
}
function onlyFolder(fi, withSub) {
  S.checked.fill(0);
  if (withSub) S.checked.fill(1, fi, folders[fi].end); else S.checked[fi] = 1;
  const fd = folders[fi].depth;
  if (S.depth !== 'all' && fd > S.depth) { S.depth = fd; toast(`Depth raised to level ${fd} to show this folder`); }
  for (const a of folders[fi].anc) S.expanded.add(a);
  refresh();
}
function exportCsv() {
  const rows = [['Name', 'Folder', 'Full path', 'Extension', 'Type', 'Size (bytes)', 'Created', 'Modified']];
  for (const f of view) rows.push([f.name, folders[f.folder].rel || '(root)', fileAbs(f.i), f.ext, f.cat.label, f.size, fmtDate(f.ctime), fmtDate(f.mtime)]);
  const csv = rows.map(r => r.map(c => { c = String(c); return /[",;\r\n]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }).join(',')).join('\r\n');
  const url = URL.createObjectURL(new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' }));
  const a = document.createElement('a'); a.href = url; a.download = (D.rootName || 'files').replace(/[^\w.-]+/g, '_') + '-files.csv';
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 2000);
  toast(`Exported ${nf.format(view.length)} files to CSV`);
}

/* ---------- file menu ---------- */
let menuFor = -1;
function openMenu(i, x, y) {
  const f = files[i], m = $('#menu');
  menuFor = i;
  m.innerHTML = `<div class="m-head"><span class="badge" style="--c:${f.cat.color}">${esc((f.ext || 'file').slice(0, 4).toUpperCase())}</span><div><div class="m-title">${esc(f.name)}</div><div class="m-sub">${esc(folderAbs(f.folder))}</div></div></div>`
    + `<button data-m="open">${ICON.open}<span>Open file</span><kbd>Double-click</kbd></button>`
    + `<button data-m="reveal">${ICON.folderOpen}<span>Show in folder</span></button>`
    + `<div class="m-sep"></div>`
    + `<button data-m="only">${ICON.filter}<span>Show only this folder</span></button>`
    + `<button data-m="copy">${ICON.copy}<span>Copy full path</span></button>`
    + `<button data-m="copydir">${ICON.copy}<span>Copy folder path</span></button>`
    + (LIVE ? '' : `<div class="m-note">Static mode: files and folders open in the browser. Run the script with <code>--serve</code> to open files in their apps and folders in Explorer.</div>`);
  m.hidden = false;
  const r = m.getBoundingClientRect();
  m.style.left = Math.max(8, Math.min(x, innerWidth - r.width - 8)) + 'px';
  m.style.top = Math.max(8, (y + r.height > innerHeight - 8) ? y - r.height : y) + 'px';
}
function closeMenu() { $('#menu').hidden = true; menuFor = -1; }

/* ---------- theme ---------- */
function setTheme(t) {
  document.documentElement.dataset.theme = t;
  try { localStorage.setItem('folder-index-theme', t); } catch (e) { /* storage blocked */ }
  $('#btn-theme').innerHTML = t === 'dark' ? ICON.sun : ICON.moon;
}

/* ---------- init & events ---------- */
function init() {
  let t = null;
  try { t = localStorage.getItem('folder-index-theme'); } catch (e) { /* storage blocked */ }
  setTheme(t || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));
  $('#logo').innerHTML = ICON.logo;
  $('#i-search').innerHTML = ICON.search; $('#i-search2').innerHTML = ICON.search;
  $('#search-clear').innerHTML = ICON.x; $('#tree-clear').innerHTML = ICON.x;
  $('#title').textContent = D.title || ('Folder Index - ' + D.rootName);
  $('#rootpath').textContent = D.root;
  $('#scan-meta').textContent = 'Scanned ' + fmtDate(D.generated);
  $('#scan-meta').title = fmtLong(D.generated);
  const mp = $('#mode-pill');
  mp.textContent = LIVE ? 'Live mode' : 'Static mode';
  mp.className = 'pill' + (LIVE ? ' live' : '');
  mp.title = LIVE ? 'Clicks open files in their apps and folders in the file explorer'
    : 'Files and folders open in the browser. Run the script with --serve to open them in their apps / Explorer.';
  if (D.errors) { const e = $('#err-pill'); e.hidden = false; e.textContent = `${nf.format(D.errors)} skipped`; e.title = 'Items that could not be read (no access)'; }
  $('#btn-csv').innerHTML = ICON.download + 'Export CSV';
  if (LIVE) { const b = $('#btn-rescan'); b.hidden = false; b.innerHTML = ICON.refresh + 'Rescan'; }
  if (maxDepth === 0) $('#depth-sec').hidden = true;
  renderHead();
  refresh();
}

$('#depth-seg').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  S.depth = b.dataset.d === 'all' ? 'all' : +b.dataset.d;
  refresh();
});
$('#deeper').addEventListener('change', e => { S.deeper = e.target.checked; refresh(); });

$('#tree').addEventListener('click', e => {
  const row = e.target.closest('.tn'); if (!row) return;
  const i = +row.dataset.i;
  const a = e.target.closest('[data-act]');
  const act = a ? a.dataset.act : 'toggle';
  if (act === 'toggle') {
    if (S.treeFilter) return;
    if (S.expanded.has(i)) S.expanded.delete(i); else S.expanded.add(i);
    renderTree();
  } else if (act === 'check') {
    S.checked.fill(triAll[i] ? 0 : 1, i, folders[i].end);
    refresh();
  } else if (act === 'only') onlyFolder(i, true);
  else if (act === 'open') doAction('folder', i, 'open');
});
$('#t-all').onclick = () => { S.checked.fill(1); refresh(); };
$('#t-none').onclick = () => { S.checked.fill(0); refresh(); };
$('#t-exp').onclick = () => { S.expanded = new Set(folders.map(f => f.i)); renderTree(); };
$('#t-col').onclick = () => { S.expanded = new Set([0]); renderTree(); };

function bindSearch(input, wrap, clear, onChange) {
  let timer;
  input.addEventListener('input', () => {
    wrap.classList.toggle('has', !!input.value);
    clearTimeout(timer); timer = setTimeout(() => onChange(input.value), 140);
  });
  clear.addEventListener('click', () => { input.value = ''; wrap.classList.remove('has'); onChange(''); input.focus(); });
}
bindSearch($('#search'), $('#main-search'), $('#search-clear'), v => { S.search = v; apply(); });
bindSearch($('#tree-filter'), $('#tree-search'), $('#tree-clear'), v => { S.treeFilter = v; renderTree(); });

$('#ext').addEventListener('change', e => { S.ext = e.target.value; apply(); });
$('#chips').addEventListener('click', e => {
  const b = e.target.closest('.chip'); if (!b) return;
  const id = b.dataset.cat;
  if (!id) S.cats.clear(); else if (S.cats.has(id)) S.cats.delete(id); else S.cats.add(id);
  S.ext = '*';
  apply();
});

$('#thead').addEventListener('click', e => {
  const th = e.target.closest('.th[data-k]'); if (!th) return;
  const k = th.dataset.k, col = COLS.find(c => c.k === k);
  if (S.sortKey === k) S.sortDir = -S.sortDir; else { S.sortKey = k; S.sortDir = col.num ? -1 : 1; }
  renderHead(); sortView(); renderTable();
});

let raf = 0;
$('#scroller').addEventListener('scroll', () => {
  closeMenu();
  if (!raf) raf = requestAnimationFrame(() => { raf = 0; renderRows(); });
}, { passive: true });
addEventListener('resize', () => { closeMenu(); renderRows(); });

function selectRow(i) { S.selected = i; renderRows(); }
$('#body').addEventListener('click', e => {
  const tr = e.target.closest('.tr'); if (!tr) return;
  const i = +tr.dataset.i, b = e.target.closest('[data-act]');
  selectRow(i);
  if (b && b.dataset.act === 'open') return doAction('file', i, 'open');
  if (b && b.dataset.act === 'reveal') return doAction('file', i, 'reveal');
  if (b && b.dataset.act === 'menu') { const r = b.getBoundingClientRect(); return openMenu(i, r.right - 320, r.bottom + 4); }
  openMenu(i, e.clientX, e.clientY + 6);
});
$('#body').addEventListener('dblclick', e => {
  const tr = e.target.closest('.tr'); if (!tr || e.target.closest('[data-act]')) return;
  closeMenu(); doAction('file', +tr.dataset.i, 'open');
});
$('#body').addEventListener('contextmenu', e => {
  const tr = e.target.closest('.tr'); if (!tr) return;
  e.preventDefault(); selectRow(+tr.dataset.i); openMenu(+tr.dataset.i, e.clientX, e.clientY);
});
$('#menu').addEventListener('click', e => {
  const b = e.target.closest('[data-m]'); if (!b) return;
  const i = menuFor; closeMenu();
  switch (b.dataset.m) {
    case 'open': doAction('file', i, 'open'); break;
    case 'reveal': doAction('file', i, 'reveal'); break;
    case 'only': onlyFolder(files[i].folder, false); break;
    case 'copy': copyText(fileAbs(i)); break;
    case 'copydir': copyText(folderAbs(files[i].folder)); break;
  }
});
document.addEventListener('mousedown', e => { if (!e.target.closest('#menu') && !e.target.closest('.tr')) closeMenu(); });
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') { closeMenu(); if (document.activeElement && document.activeElement.tagName === 'INPUT') document.activeElement.blur(); }
  if (e.key === '/' && !/INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)) { e.preventDefault(); $('#search').focus(); }
});

$('#rootpath').onclick = () => copyText(D.root);
$('#btn-theme').onclick = () => setTheme(document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark');
$('#btn-csv').onclick = exportCsv;
$('#btn-rescan').onclick = async () => {
  toast('Rescanning the folder\u2026');
  try {
    const r = await fetch('api/rescan', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Token': D.token }, body: '{}' });
    const j = await r.json();
    if (!j.ok) throw new Error(j.error);
    location.reload();
  } catch (e) { toast('Rescan failed: ' + (e instanceof TypeError ? 'the local server is not running.' : e.message), true); }
};

init();
})();
</script>
</body>
</html>
"""


if __name__ == "__main__":
    main()
