"""Core utilities for the academic-slides skill.

Pure standard-library helpers shared by every module: atomic JSON IO, hashing,
timestamped timeline records, issue/report helpers (compatible with the adapted
static QA module), number extraction/normalisation, text-width estimation and
subprocess/tool discovery.
"""
from __future__ import annotations

import hashlib
import glob
import json
import math
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unicodedata
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

SKILL_NAME = "weekly-skill"
SKILL_VERSION = "3.0.0"
SCHEMA_NS = "academic-slides"
DEFAULT_INPUT_DIR = "/input"
DEFAULT_WORK_DIR = "/app/work"
DEFAULT_OUTPUT_DIR = "/app/output"
OUTPUT_CONTRACT_FIELDS = [
    "case_id",
    "status",
    "editable_source",
    "export_artifact",
    "content_map",
    "compliance_checks",
    "exceptions",
]


# ---------------------------------------------------------------------------
# Time / ids / hashing
# ---------------------------------------------------------------------------

def now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def now_slug() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_text(text: str) -> str:
    return sha256_bytes(text.encode("utf-8"))


def sha256_file(path: str | Path) -> str | None:
    p = Path(path)
    if not p.is_file():
        return None
    digest = hashlib.sha256()
    with p.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def file_record(path: str | Path, base: str | Path | None = None) -> dict[str, Any]:
    p = Path(path)
    record: dict[str, Any] = {
        "path": str(p),
        "exists": p.is_file(),
        "bytes": p.stat().st_size if p.is_file() else None,
        "sha256": sha256_file(p),
    }
    if base is not None and p.is_file():
        try:
            record["rel_path"] = p.resolve().relative_to(Path(base).resolve()).as_posix()
        except ValueError:
            record["rel_path"] = p.name
    return record


# ---------------------------------------------------------------------------
# JSON / text IO
# ---------------------------------------------------------------------------

def read_json(path: str | Path, default: Any = None) -> Any:
    p = Path(path)
    if not p.is_file():
        return default
    try:
        with p.open("r", encoding="utf-8-sig") as handle:
            return json.load(handle)
    except Exception:
        return default


load_json = read_json  # compatibility alias used by the adapted static QA module


def write_json(path: str | Path, value: Any) -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    descriptor, temporary_name = tempfile.mkstemp(
        prefix=f".{target.name}.", suffix=".tmp", dir=str(target.parent)
    )
    temporary_path = Path(temporary_name)
    try:
        with os.fdopen(descriptor, "w", encoding="utf-8", newline="\n") as stream:
            json.dump(value, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary_path, target)
    finally:
        temporary_path.unlink(missing_ok=True)
    return target


def write_text(path: str | Path, text: str) -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(text, encoding="utf-8", newline="\n")
    return target


def read_text(path: str | Path, default: str = "") -> str:
    p = Path(path)
    if not p.is_file():
        return default
    try:
        return p.read_text(encoding="utf-8", errors="replace")
    except Exception:
        return default


def append_jsonl(path: str | Path, item: Any) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("a", encoding="utf-8", newline="\n") as handle:
        handle.write(json.dumps(item, ensure_ascii=False) + "\n")


# ---------------------------------------------------------------------------
# Issues / reports (shared with adapted static QA)
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class Issue:
    severity: str
    code: str
    message: str
    path: str = ""


def summarize(issues: Iterable[Issue]) -> dict[str, int]:
    counts = {"error": 0, "warning": 0, "info": 0}
    for issue in issues:
        counts[issue.severity] = counts.get(issue.severity, 0) + 1
    return counts


def make_report(tool: str, issues: list[Issue], **details: Any) -> dict[str, Any]:
    counts = summarize(issues)
    status = (
        "failed"
        if counts["error"]
        else ("passed-with-warnings" if counts["warning"] else "passed")
    )
    return {
        "tool": tool,
        "status": status,
        "summary": counts,
        "issues": [asdict(issue) for issue in issues],
        "details": details,
    }


def print_report(report: dict[str, Any]) -> None:
    print(json.dumps(report, ensure_ascii=False, indent=2))


# ---------------------------------------------------------------------------
# Exceptions (reported, never hidden) and timeline records
# ---------------------------------------------------------------------------

def exception(
    code: str,
    message: str,
    severity: str = "warning",
    effect: str = "",
    mitigation: str = "",
    where: str = "",
) -> dict[str, Any]:
    return {
        "code": code,
        "severity": severity,
        "message": message,
        "effect": effect,
        "mitigation": mitigation,
        "where": where,
    }


def dedupe_exceptions(items: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    seen: set[tuple[str, str, str]] = set()
    result: list[dict[str, Any]] = []
    for item in items:
        if not isinstance(item, dict):
            continue
        key = (str(item.get("code", "")), str(item.get("where", "")), str(item.get("message", "")))
        if key in seen:
            continue
        seen.add(key)
        result.append(item)
    return result


class Timer:
    """Append-only stage timing stored in work/state.json timeline."""

    def __init__(self, state_path: str | Path):
        self.state_path = Path(state_path)

    def stage(self, name: str):
        return _StageTimer(self.state_path, name)


class _StageTimer:
    def __init__(self, state_path: Path, name: str):
        self.state_path = state_path
        self.name = name
        self.started_at = ""
        self.t0 = 0.0

    def __enter__(self):
        self.started_at = now_iso()
        self.t0 = time.time()
        return self

    def __exit__(self, exc_type, exc, tb):
        ended_at = now_iso()
        duration = round(time.time() - self.t0, 3)
        state = read_json(self.state_path, default={}) or {}
        timeline = state.get("timeline", []) if isinstance(state, dict) else []
        timeline.append(
            {
                "stage": self.name,
                "started_at": self.started_at,
                "ended_at": ended_at,
                "duration_s": duration,
                "ok": exc_type is None,
            }
        )
        if isinstance(state, dict):
            state["timeline"] = timeline
            state["updated_at"] = ended_at
            write_json(self.state_path, state)
        return False


# ---------------------------------------------------------------------------
# Text normalisation / number extraction / width estimation
# ---------------------------------------------------------------------------

def norm_text(text: Any) -> str:
    """Collapse whitespace (for storage / display comparison)."""
    if text is None:
        return ""
    value = str(text).replace("\u00a0", " ").replace("\u2007", " ").replace("\u202f", " ")
    value = re.sub(r"[ \t\r\n\f\v]+", " ", value)
    return value.strip()


def compact_text(text: Any) -> str:
    """Comparison form: NFKC, no whitespace, lowercase, unified dashes."""
    if text is None:
        return ""
    value = unicodedata.normalize("NFKC", str(text))
    value = value.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-").replace("\u2011", "-")
    value = re.sub(r"\s+", "", value)
    return value.lower()


_NUMBER_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"[-+\u2212]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?"
    r"(?:\s*(?:%|％|‰|×|x\b|倍))?"
    r"(?:\s*±\s*\d+(?:\.\d+)?)?"
)


def _normalise_number_token(raw: str) -> str:
    value = unicodedata.normalize("NFKC", raw).strip()
    value = value.replace("\u2212", "-").replace(" ", "")
    value = value.replace("％", "%").replace("‰", "%")
    value = re.sub(r"(?<=\d),(?=\d{3}\b)", "", value)
    value = value.replace("x", "×").replace("X", "×").replace("倍", "×")
    return value


def extract_numbers(text: Any) -> list[dict[str, Any]]:
    """Extract numeric tokens with a small context window."""
    if text is None:
        return []
    source = str(text)
    found: list[dict[str, Any]] = []
    for match in _NUMBER_TOKEN_RE.finditer(source):
        raw = match.group(0).strip()
        if not raw or not re.search(r"\d", raw):
            continue
        norm = _normalise_number_token(raw)
        start = max(0, match.start() - 18)
        end = min(len(source), match.end() + 18)
        context = norm_text(source[start:end])
        found.append({"raw": raw, "norm": norm, "context": context})
    return found


def number_keys(token: str) -> set[str]:
    """Normalised comparison keys for a numeric token (with/without unit sign)."""
    norm = _normalise_number_token(token)
    keys = {norm}
    bare = re.sub(r"[%×]+$", "", norm)
    if bare and bare != norm:
        keys.add(bare)
    digits = re.sub(r"[^0-9.]", "", norm)
    if digits and digits != norm:
        keys.add(digits)
    return keys


def is_year_like(token: str) -> bool:
    digits = re.sub(r"[^0-9]", "", token)
    return len(digits) == 4 and 1900 <= int(digits) <= 2100 and not any(c in token for c in "%×")


_CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\u3040-\u30ff\uac00-\ud7af]")
_FULLWIDTH_RE = re.compile(r"[\u3000-\u303f\uff00-\uffef]")


def char_units(text: str) -> float:
    """Approximate width in em units: CJK/fullwidth = 1.0, ASCII ~0.55."""
    units = 0.0
    for ch in str(text or ""):
        if ch == "\n":
            continue
        if _CJK_RE.match(ch) or _FULLWIDTH_RE.match(ch):
            units += 1.0
        elif ch == " ":
            units += 0.30
        elif ch.isupper():
            units += 0.62
        elif ch.isdigit():
            units += 0.52
        else:
            units += 0.52
    return units


def text_units(text: str) -> float:
    return round(char_units(text), 1)


def cjk_ratio(text: str) -> float:
    letters = [ch for ch in str(text or "") if not ch.isspace()]
    if not letters:
        return 0.0
    cjk = [ch for ch in letters if _CJK_RE.match(ch) or _FULLWIDTH_RE.match(ch)]
    return len(cjk) / len(letters)


def estimate_lines(text: str, width_pt: float, size_pt: float, safety: float = 0.94) -> int:
    if width_pt <= 0 or size_pt <= 0:
        return 1
    units = char_units(text)
    if units <= 0:
        return 1
    per_line = max(1.0, (width_pt / size_pt) * safety)
    return max(1, int(math.ceil(units / per_line)))


def estimate_paragraph_height(
    text: str,
    width_pt: float,
    size_pt: float,
    line_spacing: float = 1.15,
    space_after_pt: float = 0.0,
) -> float:
    lines = estimate_lines(text, width_pt, size_pt)
    return lines * size_pt * 1.2 * line_spacing + space_after_pt


def truncate(text: str, limit: int = 160, ellipsis: str = "…") -> str:
    value = norm_text(text)
    if len(value) <= limit:
        return value
    return value[: max(0, limit - 1)].rstrip() + ellipsis


def natural_key(name: str) -> tuple:
    return tuple(int(part) if part.isdigit() else part for part in re.split(r"(\d+)", name))


def safe_relative(path: str | Path, root: str | Path) -> str:
    p = Path(path)
    try:
        return p.resolve().relative_to(Path(root).resolve()).as_posix()
    except Exception:
        return p.as_posix()


# ---------------------------------------------------------------------------
# Subprocess / tools / environment
# ---------------------------------------------------------------------------

def run_cmd(cmd: list[str], timeout: int = 120, cwd: str | Path | None = None, env: dict | None = None) -> dict[str, Any]:
    started = time.time()
    try:
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=timeout,
            cwd=str(cwd) if cwd else None,
            env=env,
            encoding="utf-8",
            errors="replace",
        )
        return {
            "cmd": cmd,
            "returncode": result.returncode,
            "stdout": result.stdout or "",
            "stderr": result.stderr or "",
            "duration_s": round(time.time() - started, 3),
            "ok": result.returncode == 0,
        }
    except FileNotFoundError as exc:
        return {"cmd": cmd, "returncode": 127, "stdout": "", "stderr": str(exc), "duration_s": round(time.time() - started, 3), "ok": False}
    except subprocess.TimeoutExpired as exc:
        return {"cmd": cmd, "returncode": 124, "stdout": (exc.stdout or "") if isinstance(exc.stdout, str) else "", "stderr": f"timeout after {timeout}s", "duration_s": round(time.time() - started, 3), "ok": False}
    except OSError as exc:
        return {"cmd": cmd, "returncode": 126, "stdout": "", "stderr": str(exc), "duration_s": round(time.time() - started, 3), "ok": False}


def which_any(names: Iterable[str]) -> str | None:
    for name in names:
        found = shutil.which(name)
        if found:
            return found
    return None


def find_soffice() -> str | None:
    explicit = os.environ.get("OFFICE_BIN") or os.environ.get("SOFFICE_BIN")
    if explicit and Path(explicit).exists():
        return explicit
    found = which_any(["soffice", "libreoffice", "lowriter", "libreoffice7.6", "libreoffice7.5", "libreoffice24.8"])
    if found:
        return found
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/lib/libreoffice/program/soffice",
        "/usr/lib64/libreoffice/program/soffice",
        "/opt/libreoffice/program/soffice",
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
        "/snap/bin/libreoffice",
        "/var/lib/flatpak/exports/bin/org.libreoffice.LibreOffice",
        str(Path.home() / ".local/share/flatpak/exports/bin/org.libreoffice.LibreOffice"),
        "/opt/conda/bin/soffice",
        "/usr/local/bin/soffice",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return candidate
    # glob common install roots (versioned directories, conda envs, snap revisions)
    glob_patterns = [
        "/opt/libreoffice*/program/soffice",
        "/usr/lib/libreoffice*/program/soffice",
        "/snap/libreoffice/*/usr/lib/libreoffice/program/soffice",
        str(Path.home() / ".local/share/flatpak/app/org.libreoffice.LibreOffice/*/active/files/lib/libreoffice/program/soffice"),
        "/opt/conda/envs/*/bin/soffice",
        r"C:\Program Files\LibreOffice*\program\soffice.exe",
    ]
    for pattern in glob_patterns:
        try:
            matches = sorted(glob.glob(pattern))
        except Exception:
            matches = []
        if matches:
            return matches[0]
    return None


def module_version(name: str) -> str | None:
    try:
        module = __import__(name)
        return getattr(module, "__version__", "installed")
    except Exception:
        return None


def env_info() -> dict[str, Any]:
    return {
        "platform": platform.platform(),
        "python": sys.version.split()[0],
        "python_executable": sys.executable,
    }


def stdout_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


# ---------------------------------------------------------------------------
# SKILL.md frontmatter (strict YAML, as an external skill loader sees it)
# ---------------------------------------------------------------------------

_KEBAB_NAME_RE = re.compile(r"^[a-z0-9]+(?:-[a-z0-9]+)*$")


def skill_frontmatter_issues(text: str, max_description: int = 500) -> list[str]:
    """Validate a SKILL.md YAML frontmatter block the way a loader parses it.

    External harnesses (DeepSeek Harness, SciMaster, etc.) parse the block with a
    strict YAML parser: a plain scalar that contains ``: `` (for example
    ``description: ... Commands: slideskill.py``) is a ScannerError and the skill
    is rejected. PyYAML is used when available; otherwise a conservative line
    parser applies the same rule. Description length is bounded by the harness
    catalog limit (500 characters by default).
    """
    issues: list[str] = []
    m = re.match(r"^---\s*\n(.*?)\n---\s*\n", text, re.DOTALL)
    if not m:
        return ["SKILL.md frontmatter missing (--- ... ---)"]
    fm = m.group(1)
    try:
        import yaml  # type: ignore
    except Exception:
        yaml = None
    data: dict[str, Any] = {}
    if yaml is not None:
        try:
            loaded = yaml.safe_load(fm)
        except Exception as exc:
            first = str(exc).splitlines()[0] if str(exc) else type(exc).__name__
            return [
                f"SKILL.md frontmatter is not valid YAML: {type(exc).__name__}: {first} "
                "(quote the value or use a >- folded block)"
            ]
        if not isinstance(loaded, dict):
            return ["SKILL.md frontmatter must be a YAML mapping"]
        data = loaded
    else:
        lines = fm.splitlines()
        i = 0
        while i < len(lines):
            line = lines[i]
            if not line.strip() or line.lstrip().startswith("#") or line[:1] in {" ", "\t"}:
                i += 1
                continue
            km = re.match(r"^([A-Za-z0-9_-]+):\s*(.*)$", line)
            if not km:
                issues.append(f"SKILL.md frontmatter: cannot parse line {i + 1}")
                i += 1
                continue
            key, val = km.group(1), km.group(2)
            if val in {">-", ">", ">+", "|-", "|", "|+", "<"}:
                block: list[str] = []
                i += 1
                while i < len(lines) and (not lines[i].strip() or lines[i][:1] in {" ", "\t"}):
                    block.append(lines[i].strip())
                    i += 1
                sep = " " if val.startswith(">") else "\n"
                data[key] = sep.join(x for x in block if x).strip()
                continue
            if val[:1] in {"'", '"'}:
                data[key] = val.strip("'\"")
            elif ": " in val:
                issues.append(
                    f"SKILL.md frontmatter: {key} plain scalar contains ': ' (invalid YAML); use a >- folded block or quotes"
                )
            else:
                data[key] = val
            i += 1
    name = data.get("name")
    if not isinstance(name, str) or not _KEBAB_NAME_RE.match(" ".join(str(name).split())):
        issues.append("SKILL.md frontmatter name missing/invalid (lowercase kebab-case required)")
    elif len(" ".join(str(name).split())) > 64:
        issues.append("SKILL.md name exceeds 64 chars")
    desc = data.get("description")
    if not isinstance(desc, str) or not desc.strip():
        issues.append("SKILL.md frontmatter description missing")
    else:
        desc_norm = " ".join(desc.split())
        if len(desc_norm) > max_description:
            issues.append(
                f"SKILL.md description is {len(desc_norm)} chars (> {max_description}, the harness catalog bound); shorten it"
            )
    return issues
