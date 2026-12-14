#!/usr/bin/env python3
"""Audit the repositories of a GitHub organization or user for required and
forbidden files and folders on one branch (``main`` by default), and write the
results to an Excel workbook.

See README.md for the full manual.
"""

from __future__ import annotations

import argparse
import concurrent.futures
import contextlib
import copy
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tomllib
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, TextIO
from urllib.parse import urlparse

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is required: pip install -r requirements.txt")

DEFAULT_BRANCH = "main"
EMPTY_TREE_SHA1 = "4b825dc642cb6eb9a060e54bf8d69288fbee4904"
META_SHEET = "_meta"
DEST_MANIFEST = ".repo-audit.json"  # written in --dest; lets a later run reuse the clones
EXCEL_DATE_2000 = 36526             # 2000-01-01 as an Excel serial date

# Column keys of the Audit sheet. Labels, order and widths live in report.toml.
AUDIT_KEYS = (
    "group", "repository", "branch", "commit", "checked_at", "status",
    "missing", "forbidden", "present", "reviewed", "fixed", "fix_applied",
    "fixed_by", "fixed_at", "notes",
)
# Columns filled in by people. They are kept between runs.
MANUAL_KEYS = ("reviewed", "fixed", "fix_applied", "fixed_by", "fixed_at")
DETAIL_KEYS = ("group", "repository", "item", "rule", "kind", "result")
STATUS_KEYS = ("ok", "pending", "no_branch", "empty_branch", "error")

# Built-in defaults. report.toml overrides any of them.
DEFAULT_CONFIG: dict = {
    "sheets": {"audit": "Audit", "details": "Details"},
    "audit": {
        "columns": list(AUDIT_KEYS),
        "headers": {
            "group": "Group",
            "repository": "Repository",
            "branch": "Branch",
            "commit": "Commit",
            "checked_at": "Checked at",
            "status": "Status",
            "missing": "Missing items",
            "forbidden": "Forbidden found",
            "present": "Present items",
            "reviewed": "Reviewed",
            "fixed": "Fixed",
            "fix_applied": "Fix applied",
            "fixed_by": "Fixed by",
            "fixed_at": "Fixed at",
            "notes": "Notes",
        },
        "widths": {
            "group": 18, "repository": 30, "branch": 10, "commit": 14,
            "checked_at": 18, "status": 24, "missing": 40, "forbidden": 35,
            "present": 40, "reviewed": 11, "fixed": 9, "fix_applied": 28,
            "fixed_by": 18, "fixed_at": 14, "notes": 40,
        },
    },
    "status": {
        "labels": {
            "ok": "OK",
            "pending": "Pending",
            # {branch} is replaced with the audited branch name.
            "no_branch": "Repo has no {branch} branch",
            "empty_branch": "{branch} branch is empty",
            "error": "Error",
        },
        "colors": {
            "ok": "C6EFCE",
            "pending": "FFEB9C",
            "no_branch": "F8CBAD",
            "empty_branch": "F8CBAD",
            "error": "FFC7CE",
        },
        "dropdown": True,
    },
    "manual": {
        "defaults": {
            "reviewed": "No",
            "fixed": "No",
            "fix_applied": "N/A",
            "fixed_by": "N/A",
            "fixed_at": "N/A",
        },
        "dropdowns": {
            "reviewed": ["Yes", "No"],
            "fixed": ["Yes", "No"],
            "fix_applied": ["N/A", "Added missing items", "Removed forbidden items",
                            "Added and removed items", "Other (see Notes)"],
            "fixed_by": [],
            "fixed_at": [],
        },
        "dates": ["fixed_at"],
    },
    "details": {
        "columns": list(DETAIL_KEYS),
        "headers": {
            "group": "Group",
            "repository": "Repository",
            "item": "Item",
            "rule": "Rule",
            "kind": "Type",
            "result": "Result",
        },
        "widths": {"group": 18, "repository": 30, "item": 45, "rule": 11, "kind": 10, "result": 12},
        "kinds": {"file": "file", "dir": "folder", "glob": "pattern"},
        "rules": {"required": "Required", "forbidden": "Forbidden"},
        "results": {"present": "Present", "missing": "Missing", "found": "Found", "absent": "Absent"},
        "colors": {"present": "C6EFCE", "missing": "FFC7CE", "found": "FFC7CE", "absent": "C6EFCE"},
    },
    "style": {
        "header_fill": "1F4E78",
        "header_font_color": "FFFFFF",
        "header_bold": True,
        "freeze_header": True,
        "autofilter": True,
        "wrap_text": True,
        "date_format": "yyyy-mm-dd hh:mm",
        "date_only_format": "yyyy-mm-dd",
        "item_separator": "\n",
    },
    "messages": {
        "removed": "Not found in the group on the last run",
        "not_found": "Listed in --repos-file, but not found in the group",
        "not_applicable": "N/A",
    },
}

HEX_COLOR = re.compile(r"^[0-9A-Fa-f]{6}$")


class AuditError(Exception):
    """A problem that stops the whole run."""


class CommandError(Exception):
    def __init__(self, cmd: list[str], output: str):
        self.cmd = cmd
        self.output = output
        super().__init__(f"{' '.join(cmd[:3])}...: {output}")


# --------------------------------------------------------------------------
# Console output and log file
# --------------------------------------------------------------------------

ANSI = re.compile(r"\x1b\[[0-9;]*[A-Za-z]")
STATUS_STYLE = {  # icon, color
    "ok": ("✔", "32"),
    "pending": ("●", "33"),
    "no_branch": ("⊘", "35"),
    "empty_branch": ("○", "35"),
    "error": ("✖", "31"),
}


def paint(text: str, *codes: str) -> str:
    """Wrap text in ANSI styles; the Console strips them when colors are off."""
    return f"\x1b[{';'.join(codes)}m{text}\x1b[0m" if codes else text


def bold(text: str) -> str:
    return paint(text, "1")


def dim(text: str) -> str:
    return paint(text, "2")


def clock(seconds: float) -> str:
    seconds = int(seconds)
    return f"{seconds // 60:02d}:{seconds % 60:02d}"


def enable_windows_ansi() -> None:
    if sys.platform != "win32":
        return
    with contextlib.suppress(Exception):
        import ctypes
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-11)
        mode = ctypes.c_uint32()
        if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            kernel32.SetConsoleMode(handle, mode.value | 0x0004)  # ENABLE_VIRTUAL_TERMINAL_PROCESSING


class Console:
    """Prints to the screen (with colors and a live progress bar when interactive)
    and copies every line, without colors, to the run's log file."""

    def __init__(self, color: bool, log_file: TextIO | None):
        self.color = color
        self.log_file = log_file
        self.lock = threading.RLock()
        self.bar: Callable[[], str] | None = None
        self.width = min(shutil.get_terminal_size((100, 20)).columns, 110)

    # -- low level -----------------------------------------------------------
    def _screen(self, text: str) -> None:
        sys.stdout.write(text if self.color else ANSI.sub("", text))

    def _clear_bar(self) -> None:
        if self.bar and self.color:
            self._screen("\r\x1b[2K")

    def _draw_bar(self) -> None:
        if self.bar and self.color:
            self._screen(self.bar())
            sys.stdout.flush()

    def print(self, text: str = "", screen: bool = True, log: bool = True) -> None:
        with self.lock:
            if screen:
                self._clear_bar()
                self._screen(text + "\n")
                self._draw_bar()
                sys.stdout.flush()
            if log and self.log_file:
                self.log_file.write(ANSI.sub("", text) + "\n")
                self.log_file.flush()

    def refresh_bar(self) -> None:
        with self.lock:
            self._clear_bar()
            self._draw_bar()

    # -- building blocks -----------------------------------------------------
    def stage(self, number: int, total: int, title: str) -> None:
        head = f"━━ {number}/{total}  {title} "
        self.print()
        self.print(paint(head + "━" * max(3, self.width - len(head) - 2), "1", "36"))

    def info(self, text: str) -> None:
        self.print(f"   {paint('•', '36')} {text}")

    def field(self, name: str, value: str) -> None:
        self.print(f"   {dim(f'{name:<14}')} {value}")

    def warn(self, text: str) -> None:
        self.print(f"   {paint('⚠ ' + text, '33')}")

    def error(self, text: str) -> None:
        with self.lock:
            self._clear_bar()
            sys.stderr.write(ANSI.sub("", f"error: {text}") + "\n" if not self.color
                             else paint("✖ error: ", "1", "31") + text + "\n")
            sys.stderr.flush()
            if self.log_file:
                self.log_file.write(f"error: {text}\n")
                self.log_file.flush()

    def trace_block(self, entries: list[tuple[str, str]], screen: bool) -> None:
        """Steps of one repository: on screen with --verbose, always in the log file."""
        for kind, text in entries:
            self.print(render_trace(kind, text), screen=screen)
        if entries:
            self.print("", screen=screen)

    @contextlib.contextmanager
    def ticker(self, bar: Callable[[], str], line: Callable[[], str], every: float):
        """Interactive: a live line redrawn every second. Otherwise: a plain line every few seconds."""
        stop = threading.Event()
        start = time.monotonic()

        def run() -> None:
            last = start
            while not stop.wait(1.0):
                if self.color:
                    self.refresh_bar()
                elif time.monotonic() - last >= every:
                    last = time.monotonic()
                    self.print(f"   {dim('…')} {line()}", log=False)

        with self.lock:
            self.bar = bar
            self._draw_bar()
        thread = threading.Thread(target=run, daemon=True)
        thread.start()
        try:
            yield
        finally:
            stop.set()
            thread.join()
            with self.lock:
                self._clear_bar()
                self.bar = None
                sys.stdout.flush()


def render_trace(kind: str, text: str) -> str:
    rail = dim("   │")
    if kind == "step":
        return f"{rail} {text}"
    if kind == "cmd":
        return f"{rail}     {dim(text)}"
    if kind == "good":
        return f"{rail}     {paint('✔ ' + text, '32')}"
    if kind == "bad":
        return f"{rail}     {paint('✖ ' + text, '31')}"
    if kind == "warn":
        return f"{rail}     {paint('⚠ ' + text, '33')}"
    return f"{rail}     {text}"


_trace = threading.local()  # step log of the repository the current thread works on


def trace(kind: str, text: str) -> None:
    log = getattr(_trace, "log", None)
    if log is not None:
        log.append((kind, text))


# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------

def merge_config(default: dict, override: dict, path: str = "") -> dict:
    """Return ``default`` updated with ``override``, rejecting unknown keys and wrong types."""
    result = copy.deepcopy(default)
    for key, value in override.items():
        where = f"{path}.{key}" if path else key
        if key not in default:
            raise AuditError(f"report config: unknown key '{where}'")
        base = default[key]
        if isinstance(base, dict):
            if not isinstance(value, dict):
                raise AuditError(f"report config: '{where}' must be a table")
            result[key] = merge_config(base, value, where)
        elif isinstance(base, bool):
            if not isinstance(value, bool):
                raise AuditError(f"report config: '{where}' must be true or false")
            result[key] = value
        elif isinstance(base, (int, float)):
            if isinstance(value, bool) or not isinstance(value, (int, float)) or value <= 0:
                raise AuditError(f"report config: '{where}' must be a positive number")
            result[key] = value
        elif isinstance(base, list):
            if not isinstance(value, list) or not all(isinstance(v, str) for v in value):
                raise AuditError(f"report config: '{where}' must be a list of strings")
            result[key] = value
        else:
            if not isinstance(value, str):
                raise AuditError(f"report config: '{where}' must be a string")
            result[key] = value
    return result


def check_columns(name: str, columns: list[str], allowed: tuple[str, ...], required: tuple[str, ...]) -> None:
    unknown = [c for c in columns if c not in allowed]
    if unknown:
        raise AuditError(f"report config: unknown column(s) in '{name}': {', '.join(unknown)}")
    if len(set(columns)) != len(columns):
        raise AuditError(f"report config: duplicate column in '{name}'")
    missing = [c for c in required if c not in columns]
    if missing:
        raise AuditError(f"report config: '{name}' must include: {', '.join(missing)}")


def check_list_options(where: str, options: list[str]) -> None:
    if any("," in o or '"' in o for o in options):
        raise AuditError(f"report config: '{where}' options cannot contain commas or double quotes")
    if len(",".join(options)) > 255:
        raise AuditError(f"report config: '{where}' is longer than Excel allows (255 characters)")


def load_report_config(path: Path | None, branch: str) -> tuple[dict, Path | None]:
    """Load report.toml on top of the built-in defaults and validate the result."""
    if path is None:
        candidate = Path(__file__).with_name("report.toml")
        path = candidate if candidate.is_file() else None
    override: dict = {}
    if path is not None:
        if not path.is_file():
            raise AuditError(f"report config not found: {path}")
        try:
            override = tomllib.loads(path.read_text(encoding="utf-8"))
        except tomllib.TOMLDecodeError as exc:
            raise AuditError(f"report config {path}: {exc}") from exc
    cfg = merge_config(DEFAULT_CONFIG, override)

    labels = cfg["status"]["labels"]
    for key, label in labels.items():
        labels[key] = label.replace("{branch}", branch)

    check_columns("audit.columns", cfg["audit"]["columns"], AUDIT_KEYS, ("group", "repository"))
    check_columns("details.columns", cfg["details"]["columns"], DETAIL_KEYS, ())

    colors = [("style.header_fill", cfg["style"]["header_fill"]),
              ("style.header_font_color", cfg["style"]["header_font_color"])]
    colors += [(f"status.colors.{k}", v) for k, v in cfg["status"]["colors"].items()]
    colors += [(f"details.colors.{k}", v) for k, v in cfg["details"]["colors"].items()]
    for where, value in colors:
        if not HEX_COLOR.match(value):
            raise AuditError(f"report config: '{where}' must be a 6-digit hex color like 'C6EFCE'")

    for key, options in cfg["manual"]["dropdowns"].items():
        check_list_options(f"manual.dropdowns.{key}", options)
    if cfg["status"]["dropdown"]:
        check_list_options("status.labels (used by status.dropdown)", list(labels.values()))
    for key in cfg["manual"]["dates"]:
        if key not in MANUAL_KEYS:
            raise AuditError(f"report config: 'manual.dates' accepts only {', '.join(MANUAL_KEYS)}, not '{key}'")
        if cfg["manual"]["dropdowns"][key]:
            raise AuditError(f"report config: '{key}' cannot be both a date and a drop-down")

    names = list(cfg["sheets"].values())
    if len(set(names)) != len(names) or META_SHEET in names or any(not n.strip() for n in names):
        raise AuditError(f"report config: sheet names must be unique, non-empty and not '{META_SHEET}'")
    return cfg, path


# --------------------------------------------------------------------------
# Checklist
# --------------------------------------------------------------------------

@dataclass(frozen=True)
class Item:
    raw: str          # as written in the checklist, without the leading '!'
    path: str         # normalized, without trailing slash
    kind: str         # file | dir | glob
    forbidden: bool   # True: the repository must NOT have it


def load_checklist(path: Path) -> list[Item]:
    if not path.is_file():
        raise AuditError(f"checklist not found: {path}")
    items: list[Item] = []
    seen: dict[str, bool] = {}
    for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
        text = line.strip()
        if not text or text.startswith("#"):
            continue
        forbidden = text.startswith("!")
        if forbidden:
            text = text[1:].strip()
        norm = text.replace("\\", "/")
        while norm.startswith("./"):
            norm = norm[2:]
        norm = norm.lstrip("/")
        if not norm or ".." in norm.split("/"):
            raise AuditError(f"checklist line {number}: invalid path '{line.strip()}'")
        if any(ch in norm for ch in "*?["):
            kind = "glob"
        elif norm.endswith("/"):
            kind = "dir"
        else:
            kind = "file"
        clean = norm.rstrip("/") if kind == "dir" else norm
        if clean in seen:
            if seen[clean] != forbidden:
                raise AuditError(f"checklist line {number}: '{clean}' is both required and forbidden")
            continue
        seen[clean] = forbidden
        items.append(Item(raw=text, path=clean, kind=kind, forbidden=forbidden))
    if not items:
        raise AuditError(f"checklist is empty: {path}")
    return items


def sparse_patterns(items: list[Item]) -> list[str]:
    """Anchored sparse-checkout patterns, so only checklist items reach the disk."""
    return [f"/{i.path}/" if i.kind == "dir" else f"/{i.path}" for i in items]


def describe(item: Item) -> str:
    return f"{item.raw}  {dim('(' + item.kind + (', forbidden' if item.forbidden else '') + ')')}"


# --------------------------------------------------------------------------
# GitHub and git
# --------------------------------------------------------------------------

GIT_PREFIX = ["git", "-c", "credential.helper=", "-c", "credential.helper=!gh auth git-credential"]


def shown(cmd: list[str]) -> str:
    """Command line as logged, without the credential plumbing."""
    if cmd[:len(GIT_PREFIX)] == GIT_PREFIX:
        cmd = ["git", *cmd[len(GIT_PREFIX):]]
    return " ".join(f'"{c}"' if " " in c else c for c in cmd)


def run(cmd: list[str], env: dict, cwd: Path | None = None) -> str:
    start = time.monotonic()
    proc = subprocess.run(
        cmd, cwd=cwd, env=env, capture_output=True, text=True,
        encoding="utf-8", errors="replace",
    )
    took = f"{time.monotonic() - start:.1f}s"
    trace("cmd", f"$ {shown(cmd)}  {took}" + ("" if proc.returncode == 0 else f"  exit {proc.returncode}"))
    if proc.returncode != 0:
        raise CommandError(cmd, (proc.stderr or proc.stdout).strip())
    return proc.stdout


def git(env: dict, repo_dir: Path, *args: str) -> str:
    # gh acts as the credential helper, so lazy fetches work on private repos.
    return run([*GIT_PREFIX, *args], env, cwd=repo_dir)


def list_repositories(org: str, env: dict) -> list[dict]:
    out = run(["gh", "repo", "list", org, "--limit", "5000", "--json", "name,isArchived,isEmpty"], env)
    return sorted(json.loads(out), key=lambda r: r["name"].lower())


def load_repo_names(path: Path, org: str) -> list[str]:
    """Read the repositories to audit: a name, owner/name or URL per line."""
    if not path.is_file():
        raise AuditError(f"repos file not found: {path}")
    names: list[str] = []
    seen: set[str] = set()
    for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
        text = line.strip()
        if not text or text.startswith("#"):
            continue
        ref = text.rstrip("/")
        if ref.endswith(".git"):
            ref = ref[:-4]
        if "://" in ref:
            ref = urlparse(ref).path
        elif ref.startswith("git@") and ":" in ref:
            ref = ref.split(":", 1)[1]
        parts = [part for part in ref.split("/") if part]
        if len(parts) == 2 and parts[0].lower() != org.lower():
            raise AuditError(f"repos file line {number}: '{text}' belongs to '{parts[0]}', not '{org}'")
        if len(parts) not in (1, 2):
            raise AuditError(f"repos file line {number}: expected a name, owner/name or URL: '{text}'")
        name = parts[-1]
        if name.lower() not in seen:
            seen.add(name.lower())
            names.append(name)
    if not names:
        raise AuditError(f"repos file is empty: {path}")
    return names


def lookup_repository(host: str, org: str, name: str, env: dict) -> dict | None:
    """Details of one repository, or None if it does not exist (or is not visible)."""
    try:
        out = run(["gh", "repo", "view", f"{host}/{org}/{name}", "--json", "name,isArchived,isEmpty"], env)
    except CommandError as exc:
        if "Could not resolve to a Repository" in exc.output:
            return None
        raise
    return json.loads(out)


def has_branch(host: str, org: str, name: str, branch: str, env: dict) -> bool:
    try:
        # GitHub redirects a renamed branch to its new name, so compare the name.
        out = run(["gh", "api", "--hostname", host, f"repos/{org}/{name}/branches/{branch}", "--jq", ".name"], env)
        return out.strip() == branch
    except CommandError as exc:
        if "404" in exc.output:
            return False
        raise


def remote_slug(url: str) -> str:
    """'owner/name' (lower case) of a clone URL, HTTPS or SSH."""
    ref = url.strip().rstrip("/")
    if ref.endswith(".git"):
        ref = ref[:-4]
    if "://" in ref:
        ref = urlparse(ref).path
    elif ":" in ref:
        ref = ref.split(":", 1)[1]
    return "/".join(p for p in ref.split("/") if p).lower()


@dataclass
class RepoResult:
    name: str
    status: str
    branch: str = ""
    commit: str = ""
    present: list[Item] = field(default_factory=list)    # required, found
    missing: list[Item] = field(default_factory=list)    # required, not found
    found: list[Item] = field(default_factory=list)      # forbidden, found
    absent: list[Item] = field(default_factory=list)     # forbidden, not found
    note: str = ""
    reused: bool = False
    log: list[tuple[str, str]] = field(default_factory=list)
    seconds: float = 0.0

    def problems(self) -> str:
        parts = []
        if self.missing:
            parts.append(f"{len(self.missing)} missing")
        if self.found:
            parts.append(f"{len(self.found)} forbidden")
        return ", ".join(parts)


def glob_to_regex(pattern: str) -> re.Pattern:
    """Git-style glob: * and ? stay inside one folder, ** crosses folders, [...] is a class."""
    out, i = [], 0
    while i < len(pattern):
        if pattern.startswith("**/", i):
            out.append("(?:.*/)?")
            i += 3
        elif pattern.startswith("**", i):
            out.append(".*")
            i += 2
        elif pattern[i] == "*":
            out.append("[^/]*")
            i += 1
        elif pattern[i] == "?":
            out.append("[^/]")
            i += 1
        elif pattern[i] == "[" and "]" in pattern[i + 2:]:
            end = pattern.index("]", i + 2)
            body = pattern[i + 1:end]
            if body.startswith("!"):
                body = "^" + body[1:]
            out.append("[" + body.replace("\\", "\\\\") + "]")
            i = end + 1
        else:
            out.append(re.escape(pattern[i]))
            i += 1
    return re.compile("".join(out) + r"\Z")


def item_exists(env: dict, repo_dir: Path, ref: str, item: Item) -> bool:
    """Existence only: reads tree entries of ``ref``, never file content."""
    if item.kind == "glob":
        # List names only under the pattern's literal folder prefix, then match.
        literal = []
        for part in item.path.split("/")[:-1]:
            if any(ch in part for ch in "*?["):
                break
            literal.append(part)
        prefix = "/".join(literal)
        args = ["ls-tree", "-r", "--name-only", ref] + (["--", prefix + "/"] if prefix else [])
        regex = glob_to_regex(item.path)
        return any(regex.match(name) for name in git(env, repo_dir, *args).splitlines())
    # One exact path per call; ls-tree reads only the trees on the way to it.
    out = git(env, repo_dir, "ls-tree", ref, "--", item.path)
    wanted = "tree" if item.kind == "dir" else "blob"
    for line in out.splitlines():
        meta, _, name = line.partition("\t")
        parts = meta.split()
        if name == item.path and len(parts) >= 2 and parts[1] == wanted:
            return True
    return False


def audit_repository(repo: dict, ctx: dict) -> RepoResult:
    """Audit one repository and keep the log of its steps."""
    _trace.log = []
    start = time.monotonic()
    try:
        result = _audit_repository(repo, ctx)
    except Exception as exc:  # keep going whatever happens to one repository
        trace("bad", f"Unexpected failure: {exc}")
        result = RepoResult(repo["name"], "error", branch=ctx["branch"], note=str(exc)[:500])
    result.log, _trace.log = _trace.log, None
    result.seconds = time.monotonic() - start
    return result


def _audit_repository(repo: dict, ctx: dict) -> RepoResult:
    name = repo["name"]
    env, host, org, dest, items = ctx["env"], ctx["host"], ctx["org"], ctx["dest"], ctx["items"]
    branch = ctx["branch"]

    if repo.get("lookup"):  # listed in --repos-file: ask for this repository only
        trace("step", f"Look up {org}/{name}")
        try:
            info = lookup_repository(host, org, name, env)
        except CommandError as exc:
            trace("bad", "Lookup failed")
            return RepoResult(name, "error", branch=branch, note=exc.output[:500])
        if info is None:
            trace("bad", f"Not found in {org}, or not visible to your gh account")
            return RepoResult(name, "error", note=ctx["not_found"])
        repo, name = info, info["name"]

    if repo.get("isEmpty"):
        trace("warn", "Repository has no commits: nothing to clone")
        return RepoResult(name, "empty_branch", branch=branch)

    existing = ctx["existing"].get(name.lower())
    if existing is not None:
        # --dest already holds this clone: bring the branch up to date instead of cloning.
        repo_dir, reused = existing, True
        trace("step", f"Reuse the clone in {repo_dir}")
        try:
            origin = git(env, repo_dir, "remote", "get-url", "origin").strip()
        except CommandError as exc:
            trace("bad", "Not a git clone")
            return RepoResult(name, "error", branch=branch, note=f"{repo_dir} is not a git clone: {exc.output[:300]}")
        if remote_slug(origin) != f"{org}/{name}".lower():
            trace("bad", f"Folder is a clone of {origin}")
            return RepoResult(name, "error", branch=branch,
                             note=f"Folder '{repo_dir.name}' in --dest is a clone of {origin}")
        trace("step", f"Fetch the latest commit of {branch}")
        try:
            git(env, repo_dir, "fetch", "--no-tags", "origin",
                f"+refs/heads/{branch}:refs/remotes/origin/{branch}")
        except CommandError as exc:
            if "couldn't find remote ref" in exc.output.lower():
                trace("warn", f"Branch {branch} does not exist")
                return RepoResult(name, "no_branch", reused=True)
            trace("bad", "Fetch failed")
            return RepoResult(name, "error", branch=branch, note=exc.output[:500], reused=True)
        ref = f"refs/remotes/origin/{branch}"
    else:
        repo_dir, reused = dest / name, False
        trace("step", f"Clone branch {branch} (history and folder listings only) into {repo_dir}")
        try:
            run(["gh", "repo", "clone", f"{host}/{org}/{name}", str(repo_dir), "--",
                 "--filter=blob:none", "--no-checkout", "--branch", branch], env)
        except CommandError as exc:
            if f"Remote branch {branch} not found" in exc.output:
                trace("warn", f"Branch {branch} does not exist")
                shutil.rmtree(repo_dir, ignore_errors=True)
                return RepoResult(name, "no_branch")
            trace("step", f"Clone failed; ask the API whether branch {branch} exists")
            try:
                if not has_branch(host, org, name, branch, env):
                    trace("warn", f"Branch {branch} does not exist")
                    shutil.rmtree(repo_dir, ignore_errors=True)
                    return RepoResult(name, "no_branch")
            except CommandError:
                pass
            trace("bad", "Clone failed")
            return RepoResult(name, "error", branch=branch, note=exc.output[:500])
        ref = "HEAD"

    try:
        commit = git(env, repo_dir, "rev-parse", "--short=12", ref).strip()
        tree = git(env, repo_dir, "rev-parse", f"{ref}^{{tree}}").strip()
        trace("step", f"Latest commit on {branch}: {bold(commit)}")
        if tree == EMPTY_TREE_SHA1:
            trace("warn", "The commit has no files")
            return RepoResult(name, "empty_branch", branch=branch, commit=commit, reused=reused)
        # Checks read the commit directly, so they do not depend on the checkout below.
        result = RepoResult(name, "ok", branch=branch, commit=commit, reused=reused)
        for item in items:
            trace("step", f"Check {describe(item)}")
            exists = item_exists(env, repo_dir, ref, item)
            if item.forbidden:
                (result.found if exists else result.absent).append(item)
                trace("bad" if exists else "good", "found, but it must not exist" if exists else "absent")
            else:
                (result.present if exists else result.missing).append(item)
                trace("good" if exists else "bad", "present" if exists else "missing")
    except CommandError as exc:
        trace("bad", "git failed while checking")
        return RepoResult(name, "error", branch=branch, note=exc.output[:500], reused=reused)
    if result.missing or result.found:
        result.status = "pending"

    trace("step", "Check out only the checklist paths")
    try:
        git(env, repo_dir, "sparse-checkout", "set", "--no-cone", *sparse_patterns(items))
        if reused:  # move the local branch to the commit just fetched
            git(env, repo_dir, "checkout", "-B", branch, ref)
        else:
            git(env, repo_dir, "checkout", branch)
    except CommandError as exc:
        # e.g. a path this operating system cannot store; the check result still stands.
        trace("warn", "Checkout failed; the check result stands")
        result.note = f"Checked, but the checkout failed: {exc.output[:400]}"
    return result


# --------------------------------------------------------------------------
# --dest: fresh or reused
# --------------------------------------------------------------------------

def read_dest_manifest(dest: Path) -> dict:
    path = dest / DEST_MANIFEST
    if not path.is_file():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}


def write_dest_manifest(dest: Path, host: str, org: str, branch: str, results: list[RepoResult]) -> None:
    manifest = read_dest_manifest(dest)
    repos = manifest.get("repos", {})
    for res in results:
        repos[res.name.lower()] = {"name": res.name, "status": res.status, "cloned": (dest / res.name).is_dir()}
    manifest.update({"host": host, "org": org, "branch": branch,
                     "updated": dt.datetime.now().isoformat(timespec="seconds"), "repos": repos})
    with contextlib.suppress(OSError):
        (dest / DEST_MANIFEST).write_text(json.dumps(manifest, indent=2), encoding="utf-8")


def prepare_dest(dest: Path, host: str, org: str, names: list[str]) -> tuple[Path, dict[str, Path]]:
    """Return the destination and the clones it already holds, by lower-case name.

    An empty (or new) folder means a fresh run. A non-empty one must hold every
    repository to audit, as a clone or as an entry of an earlier run's manifest."""
    dest = dest.resolve()
    if dest.exists() and not dest.is_dir():
        raise AuditError(f"--dest is not a directory: {dest}")
    if not dest.exists() or not any(dest.iterdir()):
        dest.mkdir(parents=True, exist_ok=True)
        return dest, {}

    manifest = read_dest_manifest(dest)
    if manifest and (manifest.get("host", host).lower() != host.lower()
                     or manifest.get("org", org).lower() != org.lower()):
        raise AuditError(f"--dest holds clones of {manifest.get('host')}/{manifest.get('org')}, "
                         f"not {host}/{org}: use another --dest")
    folders = {p.name.lower(): p for p in dest.iterdir() if p.is_dir() and (p / ".git").exists()}
    known = set(folders) | set(manifest.get("repos", {}))
    absent = [n for n in names if n.lower() not in known]
    if absent:
        shown_names = ", ".join(absent[:15]) + (f" and {len(absent) - 15} more" if len(absent) > 15 else "")
        raise AuditError(
            f"--dest is not empty, but {len(absent)} of the {len(names)} repositories to audit are not in it: "
            f"{shown_names}. Use an empty --dest, or the --dest of an earlier run with the same repositories.")
    return dest, folders


# --------------------------------------------------------------------------
# Workbook
# --------------------------------------------------------------------------

def check_output_writable(path: Path) -> None:
    if path.exists():
        try:
            with open(path, "r+b"):
                pass
        except PermissionError as exc:
            raise AuditError(f"cannot write {path}: close it in Excel and run again") from exc


def load_previous(path: Path, cfg: dict) -> dict[tuple[str, str], dict]:
    """Read the Audit sheet of an earlier run, keyed by (group, repository)."""
    if not path.exists():
        return {}
    try:
        wb = load_workbook(path)
    except Exception as exc:
        raise AuditError(f"cannot read existing workbook {path}: {exc}") from exc

    sheet_name, keys = None, None
    if META_SHEET in wb.sheetnames:
        for row in wb[META_SHEET].iter_rows(values_only=True):
            if row and row[0] == "audit_sheet":
                sheet_name = row[1]
            elif row and row[0] == "audit_columns":
                keys = [k for k in row[1:] if k]
    if sheet_name is None:
        sheet_name = cfg["sheets"]["audit"]
    if sheet_name not in wb.sheetnames:
        return {}
    rows = wb[sheet_name].iter_rows(values_only=True)
    header = next(rows, None)
    if header is None:
        return {}
    if keys is None:  # no metadata: match columns by their current labels
        by_label = {v: k for k, v in cfg["audit"]["headers"].items()}
        keys = [by_label.get(h) for h in header]

    previous: dict[tuple[str, str], dict] = {}
    for row in rows:
        record = {k: v for k, v in zip(keys, row) if k}
        if record.get("group") and record.get("repository"):
            previous[(str(record["group"]), str(record["repository"]))] = record
    return previous


def fill(color: str) -> PatternFill:
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def write_sheet(ws, keys: list[str], headers: dict, widths: dict, rows: list[dict], cfg: dict,
                hidden: set[str] = frozenset(), date_only: set[str] = frozenset()) -> None:
    style = cfg["style"]
    head_font = Font(bold=style["header_bold"], color=style["header_font_color"])
    ws.append([headers[k] for k in keys])
    for col, key in enumerate(keys, start=1):
        cell = ws.cell(row=1, column=col)
        cell.font = head_font
        cell.fill = fill(style["header_fill"])
        dim_ = ws.column_dimensions[get_column_letter(col)]
        dim_.width = widths[key]
        dim_.hidden = key in hidden
    wrap = Alignment(wrap_text=style["wrap_text"], vertical="top")
    for row in rows:
        ws.append([row.get(k) for k in keys])
        r = ws.max_row
        for col, key in enumerate(keys, start=1):
            cell = ws.cell(row=r, column=col)
            cell.alignment = wrap
            if key in date_only:
                cell.number_format = style["date_only_format"]
            elif isinstance(cell.value, dt.datetime):
                cell.number_format = style["date_format"]
            color = row.get("_colors", {}).get(key)
            if color:
                cell.fill = fill(color)
    if style["freeze_header"]:
        ws.freeze_panes = "A2"
    if style["autofilter"] and keys:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(keys))}{max(ws.max_row, 1)}"


def build_rows(results: list[RepoResult], previous: dict, org: str, checked_at: dt.datetime,
               cfg: dict, full_group: bool = True) -> tuple[list[dict], list[dict]]:
    labels = cfg["status"]["labels"]
    colors = cfg["status"]["colors"]
    sep = cfg["style"]["item_separator"]
    na = cfg["messages"]["not_applicable"]
    status_by_label = {v: k for k, v in labels.items()}
    d = cfg["details"]

    audit_rows: list[dict] = []
    detail_rows: list[dict] = []
    seen: set[tuple[str, str]] = set()
    for res in results:
        key = (org, res.name)
        seen.add(key)
        prev = previous.get(key, {})
        checked = res.status in ("ok", "pending")
        row = {
            "group": org,
            "repository": res.name,
            "branch": res.branch or na,
            "commit": res.commit or na,
            "checked_at": checked_at,
            "status": labels[res.status],
            "missing": sep.join(i.raw for i in res.missing) if checked else na,
            "forbidden": sep.join(i.raw for i in res.found) if checked else na,
            "present": sep.join(i.raw for i in res.present) if checked else na,
            "notes": res.note,
            "_colors": {"status": colors[res.status]},
        }
        for mkey in MANUAL_KEYS:
            value = prev.get(mkey)
            row[mkey] = value if value not in (None, "") else cfg["manual"]["defaults"][mkey]
        audit_rows.append(row)

        groups = [(res.present, "present"), (res.missing, "missing"), (res.found, "found"), (res.absent, "absent")]
        for items, result_key in groups:
            for item in items:
                detail_rows.append({
                    "group": org,
                    "repository": res.name,
                    "item": item.raw,
                    "rule": d["rules"]["forbidden" if item.forbidden else "required"],
                    "kind": d["kinds"][item.kind],
                    "result": d["results"][result_key],
                    "_colors": {"result": d["colors"][result_key]},
                })

    # Rows from earlier runs that were not audited now are kept with their manual data.
    # Only a full-group run can tell that a repository is gone, so only then is it noted.
    for key, prev in previous.items():
        if key in seen:
            continue
        row = {k: prev.get(k) for k in AUDIT_KEYS}
        if key[0] == org and full_group:
            row["notes"] = cfg["messages"]["removed"]
        status_key = status_by_label.get(prev.get("status"))
        if status_key:
            row["_colors"] = {"status": colors[status_key]}
        audit_rows.append(row)

    audit_rows.sort(key=lambda r: (str(r["group"]).lower(), str(r["repository"]).lower()))
    return audit_rows, detail_rows


def list_validation(options: list[str]) -> DataValidation:
    dv = DataValidation(type="list", formula1=f'"{",".join(options)}"', allow_blank=True)
    dv.showErrorMessage = True
    dv.errorStyle = "stop"
    dv.errorTitle = "Pick a value"
    dv.error = "Choose one of the values in the list."
    return dv


def date_validation() -> DataValidation:
    dv = DataValidation(type="date", operator="greaterThanOrEqual", formula1=str(EXCEL_DATE_2000),
                        allow_blank=True)
    dv.showErrorMessage = True
    dv.errorStyle = "stop"
    dv.errorTitle = "Date only"
    dv.error = "Enter a date, for example 2026-12-31."
    dv.showInputMessage = True
    dv.promptTitle = "Date"
    dv.prompt = "Enter a date (yyyy-mm-dd)."
    return dv


def write_workbook(path: Path, audit_rows: list[dict], detail_rows: list[dict], cfg: dict,
                   backup: bool = True) -> None:
    wb = Workbook()
    audit_ws = wb.active
    audit_ws.title = cfg["sheets"]["audit"]

    visible = cfg["audit"]["columns"]
    hidden = [k for k in AUDIT_KEYS if k not in visible]  # kept so no data is lost
    audit_keys = visible + hidden
    write_sheet(audit_ws, audit_keys, cfg["audit"]["headers"], cfg["audit"]["widths"],
                audit_rows, cfg, hidden=set(hidden), date_only=set(cfg["manual"]["dates"]))

    validations: dict[str, DataValidation] = {}
    for key, options in cfg["manual"]["dropdowns"].items():
        if options:
            validations[key] = list_validation(options)
    for key in cfg["manual"]["dates"]:
        validations[key] = date_validation()
    if cfg["status"]["dropdown"]:
        validations["status"] = list_validation(list(cfg["status"]["labels"].values()))
    last_row = max(audit_ws.max_row, 2) + 1000  # room for rows added by hand
    for key, dv in validations.items():
        letter = get_column_letter(audit_keys.index(key) + 1)
        dv.add(f"{letter}2:{letter}{last_row}")
        audit_ws.add_data_validation(dv)

    details_ws = wb.create_sheet(cfg["sheets"]["details"])
    write_sheet(details_ws, cfg["details"]["columns"], cfg["details"]["headers"],
                cfg["details"]["widths"], detail_rows, cfg)

    meta = wb.create_sheet(META_SHEET)
    meta.append(["audit_sheet", cfg["sheets"]["audit"]])
    meta.append(["audit_columns", *audit_keys])
    meta.sheet_state = "hidden"

    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(suffix=".xlsx", dir=path.parent)
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        wb.save(tmp)
        if backup and path.exists():
            shutil.copy2(path, path.with_name(path.name + ".bak"))
        os.replace(tmp, path)
    except PermissionError as exc:
        raise AuditError(f"cannot write {path}: close it in Excel and run again") from exc
    finally:
        tmp.unlink(missing_ok=True)


# --------------------------------------------------------------------------
# Screen pieces
# --------------------------------------------------------------------------

def status_tag(status: str, labels: dict, width: int = 0) -> str:
    icon, color = STATUS_STYLE[status]
    return paint(f"{icon} {labels[status]:<{width}}", "1", color)


def progress_bar(done: int, total: int, start: float, width: int = 28) -> str:
    elapsed = time.monotonic() - start
    filled = int(width * done / total) if total else width
    bar = paint("█" * filled, "36") + dim("░" * (width - filled))
    left = f"  ~{clock(elapsed / done * (total - done))} left" if 0 < done < total else ""
    pct = f"{100 * done // total if total else 100:>3}%"
    return f"   {bar} {bold(f'{done}/{total}')} {pct}  {dim(clock(elapsed) + ' elapsed' + left)}"


def short(text: str, width: int) -> str:
    return text if len(text) <= width else text[:width - 1] + "…"


def summary_table(results: list[RepoResult], labels: dict) -> list[str]:
    order = {k: i for i, k in enumerate(("error", "pending", "no_branch", "empty_branch", "ok"))}
    rows = sorted(results, key=lambda r: (order[r.status], r.name.lower()))
    status_w = max(len(labels[r.status]) for r in rows) + 2
    name_w = min(max(len(r.name) for r in rows), 40)
    item_w = 30
    head = (f"   {'Status':<{status_w + 2}} {'Repository':<{name_w}}  {'Missing':<{item_w}}  "
            f"{'Forbidden found':<{item_w}}  {'Time':>6}")
    rule = "   " + "─" * (len(head) - 3)
    lines = [bold(head), dim(rule)]
    for r in rows:
        if r.status in ("ok", "pending"):
            missing = short(", ".join(i.raw for i in r.missing) or "—", item_w)
            found = short(", ".join(i.raw for i in r.found) or "—", item_w)
            cells = (f"{paint(f'{missing:<{item_w}}', '31' if r.missing else '2')}  "
                     f"{paint(f'{found:<{item_w}}', '31' if r.found else '2')}")
        else:  # not checked: show why instead
            why = short(r.note.splitlines()[-1] if r.note else "not checked", item_w * 2 + 2)
            cells = dim(f"{why:<{item_w * 2 + 2}}")
        lines.append(f"   {status_tag(r.status, labels, status_w)} {short(r.name, name_w):<{name_w}}  "
                     f"{cells}  {dim(f'{r.seconds:5.1f}s')}")
    lines.append(dim(rule))
    totals = "   ".join(f"{status_tag(k, labels)} {bold(str(n))}"
                       for k in STATUS_KEYS if (n := sum(r.status == k for r in results)))
    lines.append(f"   {totals}")
    return lines


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def parse_args(argv: list[str] | None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Check one branch of every repository of a GitHub group for required and "
                    "forbidden files and folders, and write the results to an Excel workbook.",
    )
    p.add_argument("--org", required=True, help="GitHub organization or user to audit")
    p.add_argument("--checklist", required=True, type=Path,
                   help="file listing the required paths (and forbidden ones, starting with '!')")
    p.add_argument("--dest", required=True, type=Path,
                   help="folder for the clones: empty, or the --dest of an earlier run to reuse its clones")
    p.add_argument("--branch", default=DEFAULT_BRANCH,
                   help=f"branch to check in every repository (default: {DEFAULT_BRANCH})")
    p.add_argument("--base-url", default="https://github.com",
                   help="GitHub base URL (default: https://github.com)")
    p.add_argument("--output", default=Path("audit.xlsx"), type=Path,
                   help="Excel workbook to create or update (default: audit.xlsx)")
    p.add_argument("--report-config", type=Path, default=None,
                   help="spreadsheet settings (default: report.toml next to this script)")
    p.add_argument("--repos-file", type=Path, default=None,
                   help="audit only the repositories listed in this file (default: all of --org)")
    p.add_argument("--include-archived", action="store_true",
                   help="also audit archived repositories (repositories in --repos-file are always audited)")
    p.add_argument("--jobs", type=int, default=4, help="repositories processed in parallel (default: 4)")
    p.add_argument("--verbose", "-v", action="store_true",
                   help="print every step and command of each repository (always written to the log file)")
    p.add_argument("--color", choices=("auto", "always", "never"), default="auto",
                   help="colors and live progress bar (default: auto, on in a terminal)")
    p.add_argument("--log-file", type=Path, default=None,
                   help="where to save the run log (default: next to --output, named after it and the time)")
    p.add_argument("--no-log-file", action="store_true", help="do not save a log file")
    p.add_argument("--overwrite", action="store_true",
                   help="write a brand-new workbook: ignore the existing one (manual columns included), no .bak")
    args = p.parse_args(argv)
    if args.jobs < 1:
        p.error("--jobs must be at least 1")
    return args


def use_color(mode: str) -> bool:
    if mode != "auto":
        return mode == "always"
    if os.environ.get("NO_COLOR"):
        return False
    if sys.stdout.isatty():
        return True
    # Git Bash (mintty) shows a pipe, not a console, but understands colors.
    return bool(os.environ.get("MSYSTEM")) and os.environ.get("TERM", "dumb") != "dumb"


def host_from_url(base_url: str) -> str:
    url = base_url if "://" in base_url else f"https://{base_url}"
    host = urlparse(url).netloc
    if not host:
        raise AuditError(f"invalid --base-url: {base_url}")
    return host


def check_branch_name(branch: str) -> None:
    proc = subprocess.run(["git", "check-ref-format", "--branch", branch], capture_output=True)
    if proc.returncode != 0 or branch.startswith("-"):
        raise AuditError(f"invalid --branch: {branch!r}")


def open_log_file(args: argparse.Namespace, started: dt.datetime) -> tuple[TextIO | None, Path | None]:
    if args.no_log_file:
        return None, None
    output = args.output.resolve()
    path = (args.log_file or output.with_name(f"{output.stem}-{started:%Y%m%d-%H%M%S}.log")).resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    return open(path, "w", encoding="utf-8"), path


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    # Show each line as soon as it is printed, also in terminals that buffer pipes (e.g. Git Bash).
    sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    color = use_color(args.color)
    if color:
        enable_windows_ansi()
    started = dt.datetime.now().replace(microsecond=0)
    try:
        log_file, log_path = open_log_file(args, started)
    except OSError as exc:
        print(f"error: cannot create the log file: {exc}", file=sys.stderr)
        return 2
    con = Console(color, log_file)
    try:
        return run_audit(args, con, started, log_path)
    finally:
        if log_file:
            log_file.close()


def run_audit(args: argparse.Namespace, con: Console, started: dt.datetime, log_path: Path | None) -> int:
    verbose = args.verbose
    _trace.log = []  # commands run on this thread before the audit starts

    def flush_trace() -> None:
        con.trace_block(_trace.log, screen=verbose)
        _trace.log = []

    con.print(bold("repo-audit") + dim(f"  ·  {started:%Y-%m-%d %H:%M:%S}"))
    try:
        con.stage(1, 6, "Read settings")
        for tool in ("gh", "git"):
            if shutil.which(tool) is None:
                raise AuditError(f"'{tool}' was not found on PATH")
        check_branch_name(args.branch)
        cfg, cfg_path = load_report_config(args.report_config, args.branch)
        labels = cfg["status"]["labels"]
        items = load_checklist(args.checklist)
        host = host_from_url(args.base_url)
        con.field("Host", host)
        con.field("Group", args.org)
        con.field("Branch", args.branch)
        con.field("Settings", str(cfg_path or "built-in defaults"))
        con.field("Log file", str(log_path) if log_path else "off")
        required = [i for i in items if not i.forbidden]
        forbidden = [i for i in items if i.forbidden]
        con.field("Checklist", f"{args.checklist}  {dim(f'({len(required)} required, {len(forbidden)} forbidden)')}")
        for item in required:
            con.print(f"   {' ' * 14} {paint('+', '32')} {describe(item)}")
        for item in forbidden:
            con.print(f"   {' ' * 14} {paint('!', '31')} {describe(item)}")

        con.stage(2, 6, "Open the workbook")
        output = args.output.resolve()
        check_output_writable(output)
        if args.overwrite:
            previous = {}  # a brand-new workbook: nothing is read from the old one
            if output.exists():
                con.info(f"{output}  {dim('(--overwrite: replaced by a new workbook, without backup)')}")
            else:
                con.info(f"{output}  {dim('(new file)')}")
        elif output.exists():
            previous = load_previous(output, cfg)
            con.info(f"{output}  {dim(f'({len(previous)} rows from earlier runs; manual columns are kept)')}")
        else:
            previous = {}
            con.info(f"{output}  {dim('(new file)')}")

        con.stage(3, 6, f"Check the gh login on {host}")
        env = dict(os.environ, GH_HOST=host, GH_PROMPT_DISABLED="1", GIT_TERMINAL_PROMPT="0")
        try:
            run(["gh", "auth", "status", "--hostname", host], env)
        except CommandError as exc:
            raise AuditError(f"gh is not logged in to {host}: run 'gh auth login --hostname {host}'") from exc
        flush_trace()
        con.info(paint("✔ Logged in", "32"))

        if args.repos_file:
            con.stage(4, 6, "Read the repository list")
            names = load_repo_names(args.repos_file, args.org)
            # No need to list the whole group: each one is looked up when it is audited.
            repos = [{"name": n, "lookup": True} for n in names]
            con.info(f"{len(names)} repositories in {args.repos_file}; each is looked up in {args.org} when audited")
        else:
            con.stage(4, 6, f"List the repositories of {args.org}")
            con.info(dim("Large groups can take a few minutes; use --repos-file to audit only some"))
            begin = time.monotonic()
            with con.ticker(lambda: f"   {paint('⟳', '36')} Listing… {dim(clock(time.monotonic() - begin))}",
                            lambda: f"still listing ({clock(time.monotonic() - begin)})", every=10):
                all_repos = list_repositories(args.org, env)
            flush_trace()
            con.info(f"{len(all_repos)} repositories in {args.org}")
            repos = all_repos if args.include_archived else [r for r in all_repos if not r["isArchived"]]
            if len(repos) != len(all_repos):
                con.info(dim(f"{len(all_repos) - len(repos)} archived skipped (use --include-archived)"))
        if not repos:
            raise AuditError(f"no repositories found for '{args.org}' on {host}")
        dest, existing = prepare_dest(args.dest, host, args.org, [r["name"] for r in repos])
    except (AuditError, CommandError) as exc:
        flush_trace()
        con.error(str(exc))
        return 2

    mode = (f"reusing the clones in {dest} (fetching the latest {args.branch})" if existing
            else f"cloning into {dest}")
    con.stage(5, 6, f"Audit {len(repos)} repositories, {args.jobs} at a time")
    con.info(mode)
    con.print()
    ctx = {"env": env, "host": host, "org": args.org, "dest": dest, "items": items, "branch": args.branch,
           "not_found": cfg["messages"]["not_found"], "existing": existing}
    results: list[RepoResult] = []
    status_w = max(len(v) for v in labels.values())
    name_w = min(max(len(r["name"]) for r in repos), 40)
    begin = time.monotonic()
    with con.ticker(lambda: progress_bar(len(results), len(repos), begin),
                    lambda: f"{len(results)} of {len(repos)} done ({clock(time.monotonic() - begin)})", every=20), \
            concurrent.futures.ThreadPoolExecutor(max_workers=args.jobs) as pool:
        futures = [pool.submit(audit_repository, r, ctx) for r in repos]
        for done, future in enumerate(concurrent.futures.as_completed(futures), start=1):
            res = future.result()
            with con.lock:
                results.append(res)
                count = dim(f"[{done:>{len(str(len(repos)))}}/{len(repos)}]")
                extra = paint(res.problems(), "33") if res.problems() else ""
                reused = dim(" ↻") if res.reused else ""
                name = bold(f"{short(res.name, name_w):<{name_w}}")
                con.print(f"   {count} {status_tag(res.status, labels, status_w)}  {name} "
                          f"{dim(f'{res.seconds:5.1f}s')}{reused}  {extra}")
                con.trace_block(res.log, screen=verbose)
    write_dest_manifest(dest, host, args.org, args.branch, results)

    con.stage(6, 6, "Write the workbook")
    results.sort(key=lambda r: r.name.lower())
    audit_rows, detail_rows = build_rows(results, previous, args.org, started, cfg,
                                         full_group=args.repos_file is None)
    existed = output.exists()
    try:
        write_workbook(output, audit_rows, detail_rows, cfg, backup=not args.overwrite)
    except AuditError as exc:
        con.error(str(exc))
        return 2
    con.info(f"{len(audit_rows)} rows in {cfg['sheets']['audit']}, {len(detail_rows)} in {cfg['sheets']['details']}")
    if existed and not args.overwrite:
        con.info(dim(f"Previous version saved as {output.name}.bak"))

    con.print()
    con.print(paint("━━ Summary " + "━" * max(3, con.width - 13), "1", "36"))
    for line in summary_table(results, labels):
        con.print(line)
    con.print()
    con.print(f"   {bold('Report')}    {output}")
    if log_path:
        con.print(f"   {bold('Log')}       {log_path}")
    con.print(f"   {bold('Time')}      {clock((dt.datetime.now() - started).total_seconds())}")
    return 1 if any(r.status == "error" for r in results) else 0


if __name__ == "__main__":
    sys.exit(main())
