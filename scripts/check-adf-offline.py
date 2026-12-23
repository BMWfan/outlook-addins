#!/usr/bin/env python3
"""Read-only, offline static consumer gate. Not a substitute for acceptance or CI."""
from pathlib import Path
import json
import os
import subprocess

ROOT = Path(__file__).resolve().parents[1]


def confined(relative):
    path = ROOT / relative
    if not path.is_file() or path.is_symlink() or not path.resolve().is_relative_to(ROOT):
        raise SystemExit(f"BLOCKED: missing or unsafe fixture: {relative}")
    return path


def read_json(relative):
    try:
        return json.loads(confined(relative).read_text(encoding="utf-8"))
    except (ValueError, UnicodeError):
        raise SystemExit(f"FAIL: invalid JSON: {relative}") from None


def node_check(relative, source=None, module=False):
    # Syntax check only. Do not execute extension scripts or print raw source.
    argv = ["node", "--check"]
    if source is None:
        argv.append(str(confined(relative)))
    else:
        if module:
            argv.append("--input-type=module")
        argv.append("-")
    # Do not let inherited Node startup flags execute preloads or write caches.
    # A trusted PATH/toolchain and isolated fixture are still required.
    env = {key: value for key, value in os.environ.items()
           if not key.startswith("NODE_")}
    try:
        result = subprocess.run(argv, input=source, text=True, cwd=ROOT, env=env,
                                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                timeout=30, check=False)
    except (OSError, subprocess.TimeoutExpired):
        raise SystemExit("BLOCKED: Node unavailable or check timed out") from None
    if result.returncode:
        raise SystemExit(f"FAIL: JavaScript syntax: {relative}")


from html.parser import HTMLParser
from xml.etree import ElementTree


class Scripts(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=False)
        self.active = None
        self.code = []
        self.scripts = []

    def handle_starttag(self, tag, attrs):
        if tag != "script":
            return
        attrs = dict(attrs)
        kind = (attrs.get("type") or "").lower()
        if "src" not in attrs and kind in ("", "module", "text/javascript", "application/javascript"):
            self.active = kind
            self.code = []

    def handle_data(self, data):
        if self.active is not None:
            self.code.append(data)

    def handle_endtag(self, tag):
        if tag == "script" and self.active is not None:
            self.scripts.append((self.active == "module", "".join(self.code)))
            self.active = None


def main():
    for name in ("newsletter-manager", "paperless-ngx", "unsubscribe-manager"):
        path = f"{name}/manifest.xml"
        try:
            ElementTree.parse(confined(path))
        except ElementTree.ParseError:
            raise SystemExit(f"FAIL: invalid XML: {path}") from None
        html_paths = [f"{name}/taskpane.html"]
        if name == "newsletter-manager":
            html_paths.append(f"{name}/auth.html")
        for path in html_paths:
            parser = Scripts()
            parser.feed(confined(path).read_text(encoding="utf-8"))
            parser.close()
            if parser.active is not None:
                raise SystemExit(f"FAIL: unclosed inline script: {path}")
            for idx, (module, source) in enumerate(parser.scripts, 1):
                node_check(f"{path} inline script {idx}", source, module)
    node_check("unsubscribe-manager/taskpane.js")
    print("PASS: XML manifests and authored JS syntax; no mailbox or API access")


if __name__ == "__main__":
    main()
