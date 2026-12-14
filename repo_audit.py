#!/usr/bin/env python3
"""Audit the repositories of a GitHub organization or user for required files
and folders on one branch (``main`` by default), and write the results to an Excel workbook.

See README.md for the full manual.
"""

from __future__ import annotations

import argparse
import concurrent.futures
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

# Column keys of the Audit sheet. Labels, order and widths live in report.toml.
AUDIT_KEYS = (
    "group", "repository", "branch", "commit", "checked_at", "status",
    "missing", "present", "reviewed", "fixed", "fix_applied", "fixed_by",
    "fixed_at", "notes",
)
# Columns filled in by people. They are kept between runs.
MANUAL_KEYS = ("reviewed", "fixed", "fix_applied", "fixed_by", "fixed_at")
DETAIL_KEYS = ("group", "repository", "item", "kind", "result")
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
            "checked_at": 18, "status": 24, "missing": 40, "present": 40,
            "reviewed": 11, "fixed": 9, "fix_applied": 40, "fixed_by": 18,
            "fixed_at": 18, "notes": 40,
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
            "fix_applied": [],
            "fixed_by": [],
            "fixed_at": [],
        },
    },
    "details": {
        "columns": list(DETAIL_KEYS),
        "headers": {
            "group": "Group",
            "repository": "Repository",
            "item": "Item",
            "kind": "Type",
            "result": "Result",
        },
        "widths": {"group": 18, "repository": 30, "item": 45, "kind": 10, "result": 12},
        "kinds": {"file": "file", "dir": "folder", "glob": "pattern"},
        "results": {"present": "Present", "missing": "Missing"},
        "colors": {"present": "C6EFCE", "missing": "FFC7CE"},
    },
    "style": {
        "header_fill": "1F4E78",
        "header_font_color": "FFFFFF",
        "header_bold": True,
        "freeze_header": True,
        "autofilter": True,
        "wrap_text": True,
        "date_format": "yyyy-mm-dd hh:mm",
        "item_separator": "\n",
    },
    "messages": {
        "removed": "Not found in the group on the last run",
        "not_found": "Listed in --repos-file, but not found in the group",
        "not_applicable": "N/A",
    },
}

HEX_COLOR = re.compile(r"^[0-9A-Fa-f]{6}$")
print_lock = threading.Lock()
_trace = threading.local()  # step log of the repository the current thread works on


def trace(message: str) -> None:
    """Record a step; printed with --verbose."""
    log = getattr(_trace, "log", None)
    if log is not None:
        log.append(message)


class AuditError(Exception):
    """A problem that stops the whole run."""


class CommandError(Exception):
    def __init__(self, cmd: list[str], output: str):
        self.cmd = cmd
        self.output = output
        super().__init__(f"{' '.join(cmd[:3])}...: {output}")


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


def load_report_config(path: Path | None) -> tuple[dict, Path | None]:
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
        if any("," in o or '"' in o for o in options):
            raise AuditError(f"report config: 'manual.dropdowns.{key}' options cannot contain commas or quotes")
        if len(",".join(options)) > 255:
            raise AuditError(f"report config: 'manual.dropdowns.{key}' is longer than Excel allows (255 chars)")

    names = list(cfg["sheets"].values())
    if len(set(names)) != len(names) or META_SHEET in names or any(not n.strip() for n in names):
        raise AuditError(f"report config: sheet names must be unique, non-empty and not '{META_SHEET}'")
    return cfg, path


# --------------------------------------------------------------------------
# Checklist
# --------------------------------------------------------------------------

@dataclass(frozen=True)
class Item:
    raw: str    # as written in the checklist
    path: str   # normalized, without trailing slash
    kind: str   # file | dir | glob


def load_checklist(path: Path) -> list[Item]:
    if not path.is_file():
        raise AuditError(f"checklist not found: {path}")
    items: list[Item] = []
    seen: set[str] = set()
    for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
        text = line.strip()
        if not text or text.startswith("#"):
            continue
        norm = text.replace("\\", "/")
        while norm.startswith("./"):
            norm = norm[2:]
        norm = norm.lstrip("/")
        if not norm or ".." in norm.split("/"):
            raise AuditError(f"checklist line {number}: invalid path '{text}'")
        if any(ch in norm for ch in "*?["):
            kind = "glob"
        elif norm.endswith("/"):
            kind = "dir"
        else:
            kind = "file"
        clean = norm.rstrip("/") if kind == "dir" else norm
        if clean in seen:
            continue
        seen.add(clean)
        items.append(Item(raw=text, path=clean, kind=kind))
    if not items:
        raise AuditError(f"checklist is empty: {path}")
    return items


def sparse_patterns(items: list[Item]) -> list[str]:
    """Anchored sparse-checkout patterns, so only checklist items reach the disk."""
    return [f"/{i.path}/" if i.kind == "dir" else f"/{i.path}" for i in items]


# --------------------------------------------------------------------------
# GitHub and git
# --------------------------------------------------------------------------

GIT_PREFIX = ["git", "-c", "credential.helper=", "-c", "credential.helper=!gh auth git-credential"]


def shown(cmd: list[str]) -> str:
    """Command line as printed by --verbose, without the credential plumbing."""
    if cmd[:len(GIT_PREFIX)] == GIT_PREFIX:
        cmd = ["git", *cmd[len(GIT_PREFIX):]]
    return " ".join(f'"{c}"' if " " in c else c for c in cmd)


def run(cmd: list[str], env: dict, cwd: Path | None = None) -> str:
    start = time.monotonic()
    proc = subprocess.run(
        cmd, cwd=cwd, env=env, capture_output=True, text=True,
        encoding="utf-8", errors="replace",
    )
    status = "" if proc.returncode == 0 else f", exit {proc.returncode}"
    trace(f"            $ {shown(cmd)}  [{time.monotonic() - start:.1f}s{status}]")
    if proc.returncode != 0:
        raise CommandError(cmd, (proc.stderr or proc.stdout).strip())
    return proc.stdout


def git(env: dict, repo_dir: Path, *args: str) -> str:
    # gh acts as the credential helper, so lazy blob fetches work on private repos.
    return run([*GIT_PREFIX, *args], env, cwd=repo_dir)


def list_repositories(org: str, env: dict) -> list[dict]:
    out = run(
        ["gh", "repo", "list", org, "--limit", "5000", "--json", "name,isArchived,isEmpty"],
        env,
    )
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


class Heartbeat:
    """Print a line every few seconds while a slow step runs, so it never looks stuck."""

    def __init__(self, text, every: float = 10.0):  # text: a string, or a function returning one
        self.text, self.every = text, every
        self.stop = threading.Event()
        self.thread = threading.Thread(target=self._beat, daemon=True)

    def _beat(self) -> None:
        start = time.monotonic()
        while not self.stop.wait(self.every):
            with print_lock:
                text = self.text() if callable(self.text) else self.text
                print(f"    ... {text} ({time.monotonic() - start:.0f}s)")

    def __enter__(self) -> "Heartbeat":
        self.thread.start()
        return self

    def __exit__(self, *exc) -> None:
        self.stop.set()
        self.thread.join()


def has_branch(host: str, org: str, name: str, branch: str, env: dict) -> bool:
    try:
        # GitHub redirects a renamed branch to its new name, so compare the name.
        out = run(["gh", "api", "--hostname", host, f"repos/{org}/{name}/branches/{branch}", "--jq", ".name"], env)
        return out.strip() == branch
    except CommandError as exc:
        if "404" in exc.output:
            return False
        raise


@dataclass
class RepoResult:
    name: str
    status: str
    branch: str = ""
    commit: str = ""
    present: list[Item] = field(default_factory=list)
    missing: list[Item] = field(default_factory=list)
    note: str = ""
    log: list[str] = field(default_factory=list)
    seconds: float = 0.0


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


def item_exists(env: dict, repo_dir: Path, item: Item) -> bool:
    """Existence only: reads tree entries of HEAD, never file content."""
    if item.kind == "glob":
        # List names only under the pattern's literal folder prefix, then match.
        parts = item.path.split("/")
        literal = []
        for part in parts[:-1]:
            if any(ch in part for ch in "*?["):
                break
            literal.append(part)
        prefix = "/".join(literal)
        args = ["ls-tree", "-r", "--name-only", "HEAD"] + (["--", prefix + "/"] if prefix else [])
        regex = glob_to_regex(item.path)
        return any(regex.match(name) for name in git(env, repo_dir, *args).splitlines())
    # One exact path per call; ls-tree reads only the trees on the way to it.
    out = git(env, repo_dir, "ls-tree", "HEAD", "--", item.path)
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
        trace(f"        - Unexpected failure: {exc}")
        result = RepoResult(repo["name"], "error", branch=ctx["branch"], note=str(exc)[:500])
    result.log, _trace.log = _trace.log, None
    result.seconds = time.monotonic() - start
    return result


def _audit_repository(repo: dict, ctx: dict) -> RepoResult:
    name = repo["name"]
    env, host, org, dest, items = ctx["env"], ctx["host"], ctx["org"], ctx["dest"], ctx["items"]
    branch = ctx["branch"]

    if repo.get("lookup"):  # listed in --repos-file: ask for this repository only
        trace(f"        - Look up {org}/{name}")
        try:
            info = lookup_repository(host, org, name, env)
        except CommandError as exc:
            trace("        - Lookup failed")
            return RepoResult(name, "error", branch=branch, note=exc.output[:500])
        if info is None:
            trace(f"        - Not found in {org}, or not visible to your gh account")
            return RepoResult(name, "error", note=ctx["not_found"])
        repo, name = info, info["name"]

    if repo.get("isEmpty"):
        trace("        - Repository has no commits: nothing to clone")
        return RepoResult(name, "empty_branch", branch=branch)

    repo_dir = dest / name
    trace(f"        - Clone branch {branch}, history and folder listings only, into {repo_dir}")
    try:
        run(
            ["gh", "repo", "clone", f"{host}/{org}/{name}", str(repo_dir), "--",
             "--filter=blob:none", "--no-checkout", "--branch", branch],
            env,
        )
    except CommandError as exc:
        if f"Remote branch {branch} not found" in exc.output:
            trace(f"        - Branch {branch} does not exist")
            shutil.rmtree(repo_dir, ignore_errors=True)
            return RepoResult(name, "no_branch")
        trace(f"        - Clone failed; asking the API whether branch {branch} exists")
        try:
            if not has_branch(host, org, name, branch, env):
                trace(f"        - Branch {branch} does not exist")
                shutil.rmtree(repo_dir, ignore_errors=True)
                return RepoResult(name, "no_branch")
        except CommandError:
            pass
        trace("        - Clone failed")
        return RepoResult(name, "error", branch=branch, note=exc.output[:500])

    try:
        commit = git(env, repo_dir, "rev-parse", "--short=12", "HEAD").strip()
        tree = git(env, repo_dir, "rev-parse", "HEAD^{tree}").strip()
        trace(f"        - Latest commit on {branch}: {commit}")
        if tree == EMPTY_TREE_SHA1:
            trace("        - The commit has no files")
            return RepoResult(name, "empty_branch", branch=branch, commit=commit)
        # Checks read HEAD directly, so they do not depend on the checkout below.
        result = RepoResult(name, "ok", branch=branch, commit=commit)
        for item in items:
            trace(f"        - Check {item.raw} ({item.kind})")
            found = item_exists(env, repo_dir, item)
            (result.present if found else result.missing).append(item)
            trace(f"          {'present' if found else 'MISSING'}")
    except CommandError as exc:
        trace("        - git failed while checking")
        return RepoResult(name, "error", branch=branch, note=exc.output[:500])
    if result.missing:
        result.status = "pending"

    trace("        - Check out only the checklist paths: " + " ".join(sparse_patterns(items)))
    try:
        git(env, repo_dir, "sparse-checkout", "set", "--no-cone", *sparse_patterns(items))
        git(env, repo_dir, "checkout", branch)
    except CommandError as exc:
        # e.g. a path this operating system cannot store; the check result still stands.
        trace("        - Checkout failed; the check result stands")
        result.note = f"Checked, but the checkout failed: {exc.output[:400]}"
    return result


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
        meta = wb[META_SHEET]
        for row in meta.iter_rows(values_only=True):
            if row and row[0] == "audit_sheet":
                sheet_name = row[1]
            elif row and row[0] == "audit_columns":
                keys = [k for k in row[1:] if k]
    if sheet_name is None:
        sheet_name = cfg["sheets"]["audit"]
    if sheet_name not in wb.sheetnames:
        return {}
    ws = wb[sheet_name]
    rows = ws.iter_rows(values_only=True)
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
                hidden: set[str] = frozenset()) -> None:
    style = cfg["style"]
    head_font = Font(bold=style["header_bold"], color=style["header_font_color"])
    ws.append([headers[k] for k in keys])
    for col, key in enumerate(keys, start=1):
        cell = ws.cell(row=1, column=col)
        cell.font = head_font
        cell.fill = fill(style["header_fill"])
        dim = ws.column_dimensions[get_column_letter(col)]
        dim.width = widths[key]
        dim.hidden = key in hidden
    wrap = Alignment(wrap_text=style["wrap_text"], vertical="top")
    for row in rows:
        ws.append([row.get(k) for k in keys])
        r = ws.max_row
        for col, key in enumerate(keys, start=1):
            cell = ws.cell(row=r, column=col)
            cell.alignment = wrap
            if isinstance(cell.value, dt.datetime):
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
            "present": sep.join(i.raw for i in res.present) if checked else na,
            "notes": res.note,
            "_colors": {"status": colors[res.status]},
        }
        for mkey in MANUAL_KEYS:
            value = prev.get(mkey)
            row[mkey] = value if value not in (None, "") else cfg["manual"]["defaults"][mkey]
        audit_rows.append(row)

        d = cfg["details"]
        for item, present in [(i, True) for i in res.present] + [(i, False) for i in res.missing]:
            result_key = "present" if present else "missing"
            detail_rows.append({
                "group": org,
                "repository": res.name,
                "item": item.raw,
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


def write_workbook(path: Path, audit_rows: list[dict], detail_rows: list[dict], cfg: dict) -> None:
    wb = Workbook()
    audit_ws = wb.active
    audit_ws.title = cfg["sheets"]["audit"]

    visible = cfg["audit"]["columns"]
    hidden = [k for k in AUDIT_KEYS if k not in visible]  # kept so no data is lost
    audit_keys = visible + hidden
    write_sheet(audit_ws, audit_keys, cfg["audit"]["headers"], cfg["audit"]["widths"],
                audit_rows, cfg, hidden=set(hidden))

    last_row = max(audit_ws.max_row, 2)
    for key, options in cfg["manual"]["dropdowns"].items():
        if not options:
            continue
        letter = get_column_letter(audit_keys.index(key) + 1)
        dv = DataValidation(type="list", formula1=f'"{",".join(options)}"', allow_blank=True)
        dv.add(f"{letter}2:{letter}{last_row + 1000}")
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
        if path.exists():
            shutil.copy2(path, path.with_name(path.name + ".bak"))
        os.replace(tmp, path)
    except PermissionError as exc:
        raise AuditError(f"cannot write {path}: close it in Excel and run again") from exc
    finally:
        tmp.unlink(missing_ok=True)


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def parse_args(argv: list[str] | None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Clone every repository of a GitHub group, check one branch for "
                    "required files and folders, and write the results to an Excel workbook.",
    )
    p.add_argument("--org", required=True, help="GitHub organization or user to audit")
    p.add_argument("--checklist", required=True, type=Path, help="file listing the required paths")
    p.add_argument("--dest", required=True, type=Path, help="empty directory to clone into")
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
    p.add_argument("--verbose", "-v", action="store_true",
                   help="print every step and command, per repository")
    p.add_argument("--jobs", type=int, default=4, help="repositories processed in parallel (default: 4)")
    args = p.parse_args(argv)
    if args.jobs < 1:
        p.error("--jobs must be at least 1")
    return args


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


def prepare_dest(dest: Path) -> Path:
    dest = dest.resolve()
    if dest.exists():
        if not dest.is_dir():
            raise AuditError(f"--dest is not a directory: {dest}")
        if any(dest.iterdir()):
            raise AuditError(f"--dest must be empty: {dest}")
    else:
        dest.mkdir(parents=True)
    return dest


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    # Show each line as soon as it is printed, also in terminals that buffer pipes (e.g. Git Bash).
    sys.stdout.reconfigure(line_buffering=True)
    verbose = args.verbose
    _trace.log = [] if verbose else None

    def step(number: int, text: str) -> None:
        print(f"\nStep {number}/6: {text}")

    def detail(text: str) -> None:
        print(f"    - {text}")

    def flush() -> None:
        """Print the commands run so far on this thread (--verbose)."""
        if _trace.log:
            print("\n".join(_trace.log))
            _trace.log.clear()

    try:
        step(1, "Read settings")
        for tool in ("gh", "git"):
            if shutil.which(tool) is None:
                raise AuditError(f"'{tool}' was not found on PATH")
        check_branch_name(args.branch)
        cfg, cfg_path = load_report_config(args.report_config)
        labels = cfg["status"]["labels"]
        for key, label in labels.items():
            labels[key] = label.replace("{branch}", args.branch)
        items = load_checklist(args.checklist)
        host = host_from_url(args.base_url)
        detail(f"Host {host}, group {args.org}, branch {args.branch}")
        detail(f"Spreadsheet settings: {cfg_path or 'built-in defaults'}")
        detail(f"Checklist {args.checklist}: {len(items)} items")
        for item in items:
            print(f"        {item.raw} ({item.kind})")

        step(2, "Open the workbook")
        output = args.output.resolve()
        check_output_writable(output)
        previous = load_previous(output, cfg)
        if output.exists():
            detail(f"{output}: {len(previous)} rows from earlier runs; manual columns will be kept")
        else:
            detail(f"{output}: new file")

        step(3, f"Check the gh login on {host}")
        env = dict(os.environ, GH_HOST=host, GH_PROMPT_DISABLED="1", GIT_TERMINAL_PROMPT="0")
        try:
            run(["gh", "auth", "status", "--hostname", host], env)
        except CommandError as exc:
            raise AuditError(f"gh is not logged in to {host}: run 'gh auth login --hostname {host}'") from exc
        flush()
        detail("Logged in")

        if args.repos_file:
            step(4, f"Read the repositories listed in {args.repos_file}")
            names = load_repo_names(args.repos_file, args.org)
            # No need to list the whole group: each one is looked up when it is audited.
            repos = [{"name": n, "lookup": True} for n in names]
            detail(f"{len(names)} repositories; each is looked up in {args.org} when audited")
        else:
            step(4, f"List the repositories of {args.org}")
            detail("Large groups can take a few minutes; use --repos-file to audit only some")
            with Heartbeat(f"still listing the repositories of {args.org}"):
                all_repos = list_repositories(args.org, env)
            flush()
            detail(f"{len(all_repos)} repositories in {args.org}")
            if args.include_archived:
                repos = all_repos
            else:
                repos = [r for r in all_repos if not r["isArchived"]]
                if len(repos) != len(all_repos):
                    detail(f"{len(all_repos) - len(repos)} archived skipped (use --include-archived)")
        if not repos:
            raise AuditError(f"no repositories found for '{args.org}' on {host}")
        dest = prepare_dest(args.dest)
    except (AuditError, CommandError) as exc:
        flush()
        print(f"error: {exc}", file=sys.stderr)
        return 2

    step(5, f"Audit {len(repos)} repositories, {args.jobs} at a time, into {dest}")
    ctx = {"env": env, "host": host, "org": args.org, "dest": dest, "items": items, "branch": args.branch,
           "not_found": cfg["messages"]["not_found"]}
    results: list[RepoResult] = []
    heartbeat = Heartbeat(lambda: f"still working: {len(results)} of {len(repos)} done", every=20.0)
    with heartbeat, concurrent.futures.ThreadPoolExecutor(max_workers=args.jobs) as pool:
        futures = [pool.submit(audit_repository, r, ctx) for r in repos]
        for done, future in enumerate(concurrent.futures.as_completed(futures), start=1):
            res = future.result()
            results.append(res)
            extra = f" ({len(res.missing)} missing)" if res.status == "pending" else ""
            with print_lock:
                print(f"    [{done}/{len(repos)}] {res.name}: {labels[res.status]}{extra}  [{res.seconds:.1f}s]")
                if verbose:
                    print("\n".join(res.log) + "\n")

    step(6, "Write the workbook")
    results.sort(key=lambda r: r.name.lower())
    checked_at = dt.datetime.now().replace(microsecond=0)
    audit_rows, detail_rows = build_rows(results, previous, args.org, checked_at, cfg,
                                         full_group=args.repos_file is None)
    existed = output.exists()
    try:
        write_workbook(output, audit_rows, detail_rows, cfg)
    except AuditError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    detail(f"{len(audit_rows)} rows in {cfg['sheets']['audit']}, {len(detail_rows)} in {cfg['sheets']['details']}")
    if existed:
        detail(f"Previous version saved as {output.name}.bak")

    counts = {k: sum(r.status == k for r in results) for k in STATUS_KEYS}
    summary = ", ".join(f"{labels[k]}: {v}" for k, v in counts.items() if v)
    print(f"\nDone. {len(results)} repositories. {summary}")
    print(f"Report: {output}")
    return 1 if counts["error"] else 0


if __name__ == "__main__":
    sys.exit(main())
