#!/usr/bin/env python3
"""
controller_urls.py - lists the API endpoints of the Java controllers in Bitbucket Server
repositories, follows what each endpoint's code calls, and flags broken paths.

For each repository, one at a time:
  1. git init, git remote add origin <url>, git fetch the BRANCH (latest commit only)
  2. check out the files and delete .git
  3. find every .java file whose name ends with CONTROLLER_SUFFIX
  4. list each API URL with its HTTP method, function, request and response
  5. follow the call chain of each endpoint function through the repo's code
  6. check the URLs for broken paths
  7. delete the repository folder

The results go into one Excel workbook (OUTPUT_FILE) with four tabs:
  Endpoints, Broken paths, Call chain, Repos

Requirements: Python 3.9+, Git 2.31+. Standard library only.
Run:  python controller_urls.py
"""

# =============================================================================
# SETTINGS - edit these
# =============================================================================

# Bitbucket Server address, including any context path.
BITBUCKET_URL = "https://bitbucket.mycompany.com"

# HTTP access token with read access. Either one token for everything, or one per project:
#   BITBUCKET_TOKEN = {"PAY": "token-for-PAY", "CORE": "token-for-CORE"}
# It is typed into this file, so never share or commit the file with the token filled in.
BITBUCKET_TOKEN = ""

# Work folder. Each repository is downloaded into BASE_DIR/_work and deleted after analysis.
BASE_DIR = "/path/to/work"

# What to analyze:  "PROJECT" = every repository in the project,  "PROJECT/repo" = one repository.
# Both can be mixed. A single string such as "PAY, CORE/web" also works.
PROJECT_REPOS = ["PROJ1", "PROJ2/some-repo"]

# Branch to analyze in every repository.
BRANCH = "master"

# Java files whose name (without .java) ends with this are analyzed.
CONTROLLER_SUFFIX = "Controller"

# How many levels of calls to follow from each endpoint function
# (1 = only the calls made directly in the endpoint function).
CALL_DEPTH = 6

# The Excel report. A relative path is written in the current folder.
OUTPUT_FILE = "api_endpoints.xlsx"

# Seconds allowed for each git command (None = no limit).
FETCH_TIMEOUT = 600

# =============================================================================
# End of settings
# =============================================================================

import bisect
import json
import os
import re
import shutil
import signal
import stat
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

MARKER_FILE = "controller-urls-temp-folder.txt"
SAFE_NAME_RE = re.compile(r"~?[A-Za-z0-9_][A-Za-z0-9_.-]*")
MAX_CHAIN_ROWS = 500  # calls listed per endpoint function, so one huge chain can't flood the workbook


# =============================================================================
# Settings check, logging, token masking
# =============================================================================

class ConfigError(Exception):
    pass


class GitError(Exception):
    pass


class BitbucketError(Exception):
    pass


_SECRETS: List[str] = []


def mask(text: str) -> str:
    """Replaces every token with *** so it never reaches a log line or the report."""
    for secret in _SECRETS:
        text = text.replace(secret, "***")
    return text


def log(message: str) -> None:
    print(time.strftime("%H:%M:%S") + " " + mask(message), flush=True)


@dataclass(frozen=True)
class RepoEntry:
    project: str
    repo: Optional[str]  # None = every repository of the project


@dataclass
class Config:
    bitbucket_url: str
    tokens: object  # str or dict
    base_dir: Path
    entries: List[RepoEntry]
    branch: str
    suffix: str
    call_depth: int
    output_file: Path
    timeout: Optional[float]

    @property
    def work_root(self) -> Path:
        return self.base_dir / "_work"

    def token_for(self, project: str) -> str:
        if isinstance(self.tokens, str):
            return self.tokens
        for key, value in self.tokens.items():
            if key.lower() == project.lower():
                return value
        raise ConfigError(f"BITBUCKET_TOKEN has no token for project {project}")


def parse_project_repos(value) -> List[RepoEntry]:
    if isinstance(value, str):
        items = [s for s in re.split(r"[,\s]+", value) if s]
    elif isinstance(value, (list, tuple)):
        items = [str(s).strip() for s in value if str(s).strip()]
    else:
        raise ConfigError("PROJECT_REPOS must be a list such as [\"PAY\", \"CORE/web\"]")
    if not items:
        raise ConfigError("PROJECT_REPOS is empty: list at least one project or project/repo")
    entries, seen = [], set()
    for item in items:
        parts = item.split("/")
        if len(parts) > 2 or not all(SAFE_NAME_RE.fullmatch(p) and p not in (".", "..") for p in parts) \
                or (len(parts) == 2 and parts[1].startswith("~")):
            raise ConfigError(f"PROJECT_REPOS entry {item!r} is not \"PROJECT\" or \"PROJECT/repo\"")
        if item.lower() in seen:
            raise ConfigError(f"PROJECT_REPOS lists {item!r} twice")
        seen.add(item.lower())
        entries.append(RepoEntry(parts[0], parts[1] if len(parts) == 2 else None))
    return entries


def load_config() -> Config:
    url = str(BITBUCKET_URL or "").strip().rstrip("/")
    if not re.match(r"https?://[^/\s]+", url):
        raise ConfigError("BITBUCKET_URL must start with https:// (or http://)")

    tokens = BITBUCKET_TOKEN
    entries = parse_project_repos(PROJECT_REPOS)
    if isinstance(tokens, dict):
        if not tokens or not all(isinstance(v, str) and v.strip() for v in tokens.values()):
            raise ConfigError("BITBUCKET_TOKEN: every project in the dictionary needs a non-empty token")
        tokens = {str(k): v.strip() for k, v in tokens.items()}
    elif isinstance(tokens, str) and tokens.strip():
        tokens = tokens.strip()
    else:
        raise ConfigError("BITBUCKET_TOKEN is empty: type your Bitbucket HTTP access token into the settings")

    base = str(BASE_DIR or "").strip()
    if not base or base == "/path/to/work":
        raise ConfigError("BASE_DIR is not set: choose a work folder")
    branch = str(BRANCH or "").strip()
    if not branch or branch.startswith("-") or re.search(r"[\s~^:?*\[\\]|\.\.", branch):
        raise ConfigError(f"BRANCH {BRANCH!r} is not a valid branch name")
    suffix = str(CONTROLLER_SUFFIX or "").strip()
    if not suffix:
        raise ConfigError("CONTROLLER_SUFFIX is empty")
    if not isinstance(CALL_DEPTH, int) or isinstance(CALL_DEPTH, bool) or not 1 <= CALL_DEPTH <= 50:
        raise ConfigError("CALL_DEPTH must be a whole number from 1 to 50")
    if FETCH_TIMEOUT is not None and (not isinstance(FETCH_TIMEOUT, (int, float)) or FETCH_TIMEOUT <= 0):
        raise ConfigError("FETCH_TIMEOUT must be a number of seconds, or None")
    output = str(OUTPUT_FILE or "").strip()
    if not output.lower().endswith(".xlsx"):
        raise ConfigError("OUTPUT_FILE must end with .xlsx")

    cfg = Config(url, tokens, Path(base).resolve(), entries, branch, suffix, CALL_DEPTH,
                 Path(output).resolve(), FETCH_TIMEOUT)
    for entry in entries:
        cfg.token_for(entry.project)  # every project must have a token
    _SECRETS[:] = sorted({tokens} if isinstance(tokens, str) else set(tokens.values()), key=len, reverse=True)
    return cfg


# =============================================================================
# Bitbucket REST API: list the repositories of a project
# =============================================================================

class _NoRedirect(urllib.request.HTTPRedirectHandler):
    """Never follow a redirect, so the token can't be sent to another address."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


_OPENER = urllib.request.build_opener(_NoRedirect)


def http_get_json(url: str, token: str) -> dict:
    request = urllib.request.Request(url, headers={"Authorization": "Bearer " + token,
                                                   "Accept": "application/json"})
    try:
        with _OPENER.open(request, timeout=60) as response:
            return json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        detail = ""
        try:
            errors = json.loads(e.read().decode("utf-8", "replace")).get("errors") or []
            detail = "; ".join(str(err.get("message", "")) for err in errors if isinstance(err, dict))
        except Exception:
            pass
        if 300 <= e.code < 400:
            detail = "redirect not followed - check BITBUCKET_URL"
        raise BitbucketError(mask(f"HTTP {e.code} from {url}" + (f": {detail}" if detail else ""))) from None
    except urllib.error.URLError as e:
        raise BitbucketError(mask(f"cannot reach {url}: {e.reason}")) from None
    except (ValueError, OSError) as e:
        raise BitbucketError(mask(f"bad answer from {url}: {e}")) from None


def list_project_repos(cfg: Config, project: str) -> List[str]:
    """Slugs of every repository in a project (or "~user" personal project), all pages."""
    if project.startswith("~"):
        path = "/rest/api/1.0/users/" + urllib.parse.quote(project[1:], safe="") + "/repos"
    else:
        path = "/rest/api/1.0/projects/" + urllib.parse.quote(project, safe="") + "/repos"
    token = cfg.token_for(project)
    slugs, start = [], 0
    while True:
        page = http_get_json(f"{cfg.bitbucket_url}{path}?limit=100&start={start}", token)
        for repo in page.get("values") or []:
            slug = repo.get("slug") if isinstance(repo, dict) else None
            if not isinstance(slug, str) or not SAFE_NAME_RE.fullmatch(slug) or slug.startswith("~"):
                raise BitbucketError(f"unexpected repository name {slug!r} in the list for {project}")
            slugs.append(slug)
        if page.get("isLastPage", True):
            break
        next_start = page.get("nextPageStart")
        if not isinstance(next_start, int) or next_start <= start:
            raise BitbucketError(f"broken page number {next_start!r} in the list for {project}")
        start = next_start
    return sorted(slugs, key=str.lower)


def resolve_repos(cfg: Config) -> Tuple[List[Tuple[str, str]], List[Tuple[str, str]]]:
    """Turns PROJECT_REPOS into (project, repo) pairs. Returns (repos, project errors)."""
    repos, errors, seen = [], [], set()
    for entry in cfg.entries:
        if entry.repo:
            names = [entry.repo]
        else:
            try:
                names = list_project_repos(cfg, entry.project)
            except BitbucketError as e:
                log(f"Project {entry.project}: could not list repositories: {e}")
                errors.append((entry.project, str(e)))
                continue
            log(f"Project {entry.project}: {len(names)} repositories")
        for name in names:
            key = f"{entry.project}/{name}".lower()
            if key in seen:
                log(f"{entry.project}/{name} is listed more than once; it is analyzed once")
                continue
            seen.add(key)
            repos.append((entry.project, name))
    return repos, errors


# =============================================================================
# Git: runs git with the token in environment variables only
# =============================================================================

def git_env(cfg: Config, token: str) -> Dict[str, str]:
    settings = [
        (f"http.{cfg.bitbucket_url}/.extraHeader", "Authorization: Bearer " + token),  # sent only to Bitbucket
        ("credential.helper", ""),            # never use or save stored passwords
        ("core.askPass", ""),
        ("gc.auto", "0"),                     # no background git jobs holding files open
        ("maintenance.auto", "false"),
        ("core.fsmonitor", "false"),
        ("fetch.writeCommitGraph", "false"),
        ("core.longpaths", "true"),           # deep folders on Windows
        ("advice.detachedHead", "false"),
        ("init.defaultBranch", "master"),
    ]
    env = dict(os.environ)
    for name in ("GIT_DIR", "GIT_WORK_TREE", "GIT_INDEX_FILE", "SSH_ASKPASS"):
        env.pop(name, None)
    env.update({"GIT_TERMINAL_PROMPT": "0", "GIT_ASKPASS": "", "GCM_INTERACTIVE": "never",
                "GIT_CONFIG_COUNT": str(len(settings))})
    for i, (key, value) in enumerate(settings):
        env[f"GIT_CONFIG_KEY_{i}"] = key
        env[f"GIT_CONFIG_VALUE_{i}"] = value
    return env


def _kill_process_tree(proc: subprocess.Popen) -> None:
    """Stops git and the helpers it started (git-remote-https, index-pack)."""
    try:
        if os.name == "nt":
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        else:
            os.killpg(proc.pid, signal.SIGKILL)
    except (OSError, ProcessLookupError):
        pass
    try:
        proc.communicate(timeout=10)
    except Exception:
        pass


def run_git(args: List[str], cwd: Optional[Path], env: Dict[str, str],
            timeout: Optional[float]) -> Tuple[int, str]:
    kwargs = {"creationflags": subprocess.CREATE_NEW_PROCESS_GROUP} if os.name == "nt" \
        else {"start_new_session": True}
    proc = subprocess.Popen(["git", *args], cwd=str(cwd) if cwd else None, env=env,
                            stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            **kwargs)
    try:
        out, _ = proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        _kill_process_tree(proc)
        raise GitError(f"git {args[0]} took longer than {timeout} seconds (FETCH_TIMEOUT)") from None
    except BaseException:  # Ctrl+C: stop git too
        _kill_process_tree(proc)
        raise
    return proc.returncode, mask(out.decode("utf-8", "replace"))


def git_checked(args: List[str], cwd: Path, env: Dict[str, str], timeout: Optional[float]) -> str:
    code, out = run_git(args, cwd, env, timeout)
    if code != 0:
        raise GitError(f"git {args[0]} failed: {_last_lines(out)}")
    return out


def _last_lines(text: str, count: int = 4) -> str:
    lines = [line.strip() for line in text.strip().splitlines() if line.strip()]
    return " | ".join(lines[-count:]) or "no output"


def check_git_version() -> None:
    try:
        out = subprocess.run(["git", "--version"], capture_output=True, text=True).stdout
    except FileNotFoundError:
        raise ConfigError("git is not installed or not on PATH") from None
    m = re.search(r"(\d+)\.(\d+)", out)
    if not m or (int(m.group(1)), int(m.group(2))) < (2, 31):
        raise ConfigError(f"Git 2.31 or newer is needed, found: {out.strip() or 'unknown'}")


# =============================================================================
# Temporary folders: only folders carrying the marker file are ever deleted
# =============================================================================

def _make_writable_and_retry(func, path, *_):
    try:
        os.chmod(path, stat.S_IWRITE)  # Git's pack files are read-only on Windows
        func(path)
    except FileNotFoundError:
        pass


def _delete_tree(path: Path) -> None:
    """Deletes a folder; symlinks inside are removed as links, their targets are never touched."""
    if sys.version_info >= (3, 12):
        shutil.rmtree(path, onexc=_make_writable_and_retry)
    else:
        shutil.rmtree(path, onerror=_make_writable_and_retry)


def _delete_with_retries(path: Path) -> None:
    for attempt in range(5):  # antivirus or the search indexer may hold a file for a moment
        try:
            if os.path.lexists(path):
                if path.is_dir() and not path.is_symlink():
                    _delete_tree(path)
                else:
                    os.chmod(path, stat.S_IWRITE)
                    path.unlink()
            return
        except OSError:
            if attempt == 4:
                raise
            time.sleep(2)


def create_work_folder(cfg: Config, name: str) -> Path:
    cfg.work_root.mkdir(parents=True, exist_ok=True)
    folder = cfg.work_root / name
    if folder.exists():
        remove_work_folder(folder)
    n = 2
    while folder.exists():  # a folder we didn't create: leave it alone
        folder = cfg.work_root / f"{name}-{n}"
        n += 1
    folder.mkdir()
    (folder / MARKER_FILE).write_text("Temporary folder of controller_urls.py. Safe to delete.\n")
    return folder


def remove_work_folder(folder: Path) -> bool:
    marker = folder / MARKER_FILE
    if not marker.is_file():
        log(f"WARNING: {folder} has no marker file, so it is not deleted")
        return False
    try:
        for child in folder.iterdir():
            if child.name != MARKER_FILE:
                _delete_with_retries(child)
        _delete_with_retries(marker)  # marker last
        folder.rmdir()
        return True
    except OSError as e:
        log(f"WARNING: could not delete {folder} ({e}); it will be deleted at the next run")
        return False


def clean_work_root(cfg: Config) -> None:
    """Deletes leftovers of an earlier run that was stopped or could not delete a folder."""
    if not cfg.work_root.is_dir():
        return
    for child in cfg.work_root.iterdir():
        if child.is_dir() and not child.is_symlink() and (child / MARKER_FILE).is_file():
            log(f"Deleting leftover folder {child.name}")
            remove_work_folder(child)


# =============================================================================
# Java source reading
#   masked: comments and string contents blanked out (same positions), so braces or "@"
#           inside them can't confuse the parser
#   plain:  masked, with annotations blanked out too
# =============================================================================

_MASK_START_RE = re.compile(r"//|/\*|\"\"\"|\"|'")
_STRING_BODY_RE = re.compile(r"(?:[^\"\\\n]|\\.)*")
_CHAR_LITERAL_RE = re.compile(r"'(?:[^'\\\n]|\\.){1,8}'")


def _blank(text: str) -> str:
    return re.sub(r"[^\n]", " ", text)


def mask_source(text: str) -> str:
    pieces, n, i = [], len(text), 0
    while True:
        m = _MASK_START_RE.search(text, i)
        if not m:
            pieces.append(text[i:])
            break
        s, token = m.start(), m.group()
        pieces.append(text[i:s])
        if token == "//":
            j = text.find("\n", s)
            j = n if j < 0 else j
            pieces.append(_blank(text[s:j]))
            i = j
        elif token == "/*":
            j = text.find("*/", s + 2)
            j = n if j < 0 else j + 2
            pieces.append(_blank(text[s:j]))
            i = j
        elif token == '"""':  # text block
            j = text.find('"""', s + 3)
            j = n if j < 0 else j
            pieces.append('"""' + _blank(text[s + 3:j]))
            if j < n:
                pieces.append('"""')
            i = min(j + 3, n)
        elif token == '"':
            j = _STRING_BODY_RE.match(text, s + 1).end()
            pieces.append('"' + _blank(text[s + 1:j]))
            if j < n and text[j] == '"':
                pieces.append('"')
                j += 1
            i = j
        else:  # char literal such as '"' or '\''
            lit = _CHAR_LITERAL_RE.match(text, s)
            if lit:
                pieces.append("'" + " " * (lit.end() - s - 2) + "'")
                i = lit.end()
            else:
                pieces.append("'")
                i = s + 1
    return "".join(pieces)


_OPEN, _CLOSE = "([{", ")]}"


def matching_bracket(masked: str, open_idx: int) -> int:
    depth = 0
    for k in range(open_idx, len(masked)):
        if masked[k] in _OPEN:
            depth += 1
        elif masked[k] in _CLOSE:
            depth -= 1
            if depth == 0:
                return k
    return -1


def split_top_level(masked: str, start: int, end: int, sep: str,
                    angle_brackets: bool = False) -> List[Tuple[int, int]]:
    """Splits masked[start:end] at `sep` characters that are not inside brackets."""
    parts, depth, last = [], 0, start
    for k in range(start, end):
        ch = masked[k]
        if ch in _OPEN or (angle_brackets and ch == "<"):
            depth += 1
        elif ch in _CLOSE or (angle_brackets and ch == ">"):
            depth -= 1
        elif ch == sep and depth == 0:
            parts.append((last, k))
            last = k + 1
    parts.append((last, end))
    return parts


def trim_span(masked: str, a: int, b: int) -> Tuple[int, int]:
    while a < b and masked[a].isspace():
        a += 1
    while b > a and masked[b - 1].isspace():
        b -= 1
    return a, b


def tidy_type(text: str) -> str:
    text = " ".join(text.split())
    text = re.sub(r"\s*([<>\[\],])\s*", r"\1", text)
    return text.replace(",", ", ")


def base_type_name(type_text: str) -> str:
    """"List<User>" -> "List", "com.x.User[]" -> "com.x.User", "User..." -> "User"."""
    t = type_text.strip()
    t = re.sub(r"<.*", "", t)
    t = re.sub(r"(\[\s*\]|\.\.\.)+$", "", t).strip()
    return t


@dataclass
class MethodInfo:
    cls: "ClassDecl"
    name: str
    params: List[Tuple[str, str]]       # (type, name)
    varargs: bool
    return_type: str
    paren: int                          # index of "(" of the parameter list
    body: Optional[Tuple[int, int]]     # indexes of "{" and "}", None for abstract/interface methods
    line: int

    @property
    def label(self) -> str:
        return f"{self.cls.label}.{self.name}"

    @property
    def location(self) -> str:
        return f"{self.cls.jf.rel_path}:{self.line}"


@dataclass
class ClassDecl:
    name: str
    kind: str
    keyword_pos: int
    name_end: int
    body_start: int = -1
    body_end: int = -1
    parent: Optional["ClassDecl"] = None
    fqn: str = ""
    jf: Optional["JavaFile"] = None
    extends: List[str] = field(default_factory=list)
    implements: List[str] = field(default_factory=list)
    children: Dict[str, "ClassDecl"] = field(default_factory=dict)
    fields: Dict[str, str] = field(default_factory=dict)
    methods: Dict[str, List[MethodInfo]] = field(default_factory=dict)
    # URL mapping on the class (filled in by extract_endpoints)
    paths: List[str] = field(default_factory=lambda: [""])
    http_methods: List[str] = field(default_factory=list)
    unresolved: List[str] = field(default_factory=list)

    @property
    def label(self) -> str:
        return f"{self.parent.label}.{self.name}" if self.parent else self.name


@dataclass
class Annotation:
    name: str
    start: int
    end: int
    args: Optional[Tuple[int, int]] = None


_CLASS_RE = re.compile(r"(?<![.\w@])(class|interface|enum)\s+([A-Za-z_$][\w$]*)"
                       r"|(?<![.\w@])(record)\s+([A-Za-z_$][\w$]*)\s*(?:<[^>{;]*>)?\s*\(")
_ANNOTATION_RE = re.compile(r"@([A-Za-z_$][\w$.]*)")
_MODIFIERS_RE = re.compile(r"(?:\s|\b(?:public|private|protected|static|final|abstract|synchronized|"
                           r"default|native|transient|volatile|strictfp)\b)*")
_IDENT_RE = re.compile(r"[A-Za-z_$][\w$]*")
_IMPORT_RE = re.compile(r"^\s*import\s+(static\s+)?([\w.$]+?)(\.\*)?\s*;", re.M)
_PACKAGE_RE = re.compile(r"^\s*package\s+([\w.]+)\s*;", re.M)


class JavaFile:

    def __init__(self, rel_path: str, text: str):
        self.rel_path = rel_path
        self.text = text
        self.masked = mask_source(text)
        self._line_starts = [0] + [m.end() for m in re.finditer(r"\n", text)]
        self.annotations = self.annotations_in(0, len(self.masked))
        plain = list(self.masked)
        for ann in self.annotations:
            for k in range(ann.start, ann.end):
                if plain[k] != "\n":
                    plain[k] = " "
        self.plain = "".join(plain)

        pkg = _PACKAGE_RE.search(self.masked)
        self.package = pkg.group(1) if pkg else ""
        self.imports: Dict[str, str] = {}        # simple name -> fully qualified name
        self.wildcards: List[str] = []           # import a.b.*;
        self.static_members: Dict[str, str] = {}  # import static a.b.C.m;  m -> a.b.C
        self.static_classes: List[str] = []      # import static a.b.C.*;
        for m in _IMPORT_RE.finditer(self.masked):
            is_static, name, star = bool(m.group(1)), m.group(2), bool(m.group(3))
            if is_static and star:
                self.static_classes.append(name)
            elif is_static:
                owner, _, member = name.rpartition(".")
                self.static_members[member] = owner
            elif star:
                self.wildcards.append(name)
            else:
                self.imports[name.rsplit(".", 1)[-1]] = name

        self.classes = self._find_classes()

    def line_of(self, offset: int) -> int:
        return bisect.bisect_right(self._line_starts, offset)

    def _find_classes(self) -> List[ClassDecl]:
        classes = []
        for m in _CLASS_RE.finditer(self.plain):
            name_end = m.end(2) if m.group(2) else m.end(4)
            decl = ClassDecl(m.group(2) or m.group(4), m.group(1) or m.group(3), m.start(), name_end, jf=self)
            body = self._body_start(name_end)
            if body >= 0:
                close = matching_bracket(self.plain, body)
                decl.body_start, decl.body_end = body, close if close >= 0 else len(self.plain)
                self._read_supertypes(decl, self.plain[name_end:body])
            classes.append(decl)
        for c in classes:
            c.parent = self._innermost(classes, c.keyword_pos, exclude=c)
            if c.parent:
                c.parent.children[c.name] = c
        for c in classes:
            c.fqn = (c.parent.fqn if c.parent else self.package) + "." + c.name if (c.parent or self.package) \
                else c.name
        return classes

    @staticmethod
    def _read_supertypes(decl: ClassDecl, header: str) -> None:
        h = header
        if decl.kind == "record":
            h = re.sub(r"^\s*(<[^>{]*>)?\s*\([^{]*?\)", "", h, count=1)
        while "<" in h:
            stripped = re.sub(r"<[^<>]*>", "", h)
            if stripped == h:
                break
            h = stripped
        ext = re.search(r"\bextends\s+(.+?)(?=\bimplements\b|$)", h, re.S)
        imp = re.search(r"\bimplements\s+(.+)$", h, re.S)
        if ext:
            decl.extends = [t.strip() for t in ext.group(1).split(",") if t.strip()]
        if imp:
            decl.implements = [t.strip() for t in imp.group(1).split(",") if t.strip()]

    def _body_start(self, pos: int) -> int:
        depth = 0
        for k in range(pos, len(self.plain)):
            ch = self.plain[k]
            if ch in "([":
                depth += 1
            elif ch in ")]":
                depth -= 1
            elif depth == 0 and ch == "{":
                return k
            elif depth == 0 and ch in ";}":
                return -1
        return -1

    @staticmethod
    def _innermost(classes: List[ClassDecl], offset: int, exclude: Optional[ClassDecl] = None):
        best = None
        for c in classes:
            if c is not exclude and c.body_start < offset < c.body_end \
                    and (best is None or c.body_start > best.body_start):
                best = c
        return best

    def enclosing_class(self, offset: int) -> Optional[ClassDecl]:
        return self._innermost(self.classes, offset)

    def annotations_in(self, start: int, end: int) -> List[Annotation]:
        """Annotations in masked[start:end], skipping ones nested inside another's arguments."""
        result, skip_until, m = [], -1, self.masked
        for match in _ANNOTATION_RE.finditer(m, start, end):
            if match.start() < skip_until:
                continue
            name = match.group(1).rsplit(".", 1)[-1]
            if name == "interface":
                continue
            stop = match.end()
            k = stop
            while k < end and m[k] in " \t":
                k += 1
            args = None
            if k < end and m[k] == "(":
                close = matching_bracket(m, k)
                if close > 0:
                    args, stop = (k + 1, close), close + 1
            result.append(Annotation(name, match.start(), stop, args))
            skip_until = stop
        return result


# =============================================================================
# Members of each class: fields and methods (with their bodies)
# =============================================================================

_MEMBER_KEYWORDS_RE = re.compile(r"(?<![.\w$])(?:class|interface|enum)\b|(?<![.\w$])record\s+[A-Za-z_$]")
_LEADING_MODIFIERS_RE = re.compile(r"^(?:(?:public|private|protected|static|final|abstract|synchronized|"
                                   r"default|native|transient|volatile|strictfp)\s+)+")
_FIELD_RE = re.compile(r"\s*([\w$.<>\[\], ?]+?)\s+([A-Za-z_$][\w$]*)\s*")


def parse_params(src: str, open_idx: int, close_idx: int) -> List[Tuple[str, str]]:
    """(type, name) of each parameter in src[open_idx+1:close_idx] (annotations already blanked)."""
    params = []
    if close_idx <= open_idx + 1:
        return params
    for a, b in split_top_level(src, open_idx + 1, close_idx, ",", angle_brackets=True):
        text = re.sub(r"\bfinal\s+", "", " ".join(src[a:b].split()))
        m = re.search(r"([A-Za-z_$][\w$]*)\s*$", text)
        if m and text[:m.start()].strip():
            params.append((tidy_type(text[:m.start()]), m.group(1)))
    return params


def scan_members(jf: JavaFile, c: ClassDecl) -> None:
    p, end = jf.plain, c.body_end
    if c.body_start < 0:
        return
    i = c.body_start + 1
    if c.kind == "enum":  # skip the enum constants up to the first top-level ";"
        while i < end and p[i] != ";":
            if p[i] in "({[":
                close = matching_bracket(p, i)
                i = end if close < 0 else close + 1
                continue
            i += 1
        i += 1
    stmt = i
    while i < end:
        ch = p[i]
        if ch == "{":  # initializer block, inner class body, array initializer
            close = matching_bracket(p, i)
            i = end if close < 0 else close + 1
            stmt = i
            continue
        if ch == ";":
            _add_field(c, p[stmt:i])
            stmt = i + 1
        elif ch == "(":
            close = matching_bracket(p, i)
            close = end if close < 0 else close
            head = p[stmt:i]
            if _MEMBER_KEYWORDS_RE.search(head):  # inner record: skip its body
                k = close + 1
                while k < end and p[k] not in "{;":
                    k += 1
                if k < end and p[k] == "{":
                    k = matching_bracket(p, k)
                    k = end if k < 0 else k
                i = stmt = k + 1
                continue
            if "=" in head:  # a call in a field initializer
                i = close + 1
                continue
            k = close + 1
            while k < end and p[k] not in "{;":  # throws clause or annotation default value
                k += 1
            body = None
            if k < end and p[k] == "{":
                body_end = matching_bracket(p, k)
                body = (k, end if body_end < 0 else body_end)
                nxt = body[1] + 1
            else:
                nxt = k + 1
            mi = _make_method(jf, c, head, i, close, body)
            if mi:
                c.methods.setdefault(mi.name, []).append(mi)
            i = stmt = nxt
            continue
        i += 1


def _add_field(c: ClassDecl, text: str) -> None:
    text = text.split("=", 1)[0]
    text = _LEADING_MODIFIERS_RE.sub("", " ".join(text.split()))
    m = _FIELD_RE.fullmatch(text)
    if m and m.group(1) not in ("return", "throw", "new", "else", "package", "import"):
        c.fields[m.group(2)] = tidy_type(m.group(1))


def _make_method(jf: JavaFile, c: ClassDecl, head: str, paren: int, close: int,
                 body: Optional[Tuple[int, int]]) -> Optional[MethodInfo]:
    h = _LEADING_MODIFIERS_RE.sub("", " ".join(head.split()))
    if h.startswith("<"):  # generic method: <T> T get(...)
        depth = 0
        for k, ch in enumerate(h):
            depth += (ch == "<") - (ch == ">")
            if depth == 0:
                h = _LEADING_MODIFIERS_RE.sub("", h[k + 1:].strip())
                break
    m = re.search(r"([A-Za-z_$][\w$]*)\s*$", h)
    if not m:
        return None
    params = parse_params(jf.plain, paren, close)
    varargs = bool(params) and params[-1][0].endswith("...")
    return MethodInfo(c, m.group(1), params, varargs, tidy_type(h[:m.start()]), paren, body, jf.line_of(paren))


# =============================================================================
# Repository index: every class of the repo, for following calls
# =============================================================================

@dataclass
class Call:
    label: str                       # e.g. "UserServiceImpl.find"
    kind: str                        # "repo code", "no code in repo" or "external"
    target: Optional[MethodInfo]     # the method that runs, for "repo code"
    line: int                        # where the call is made
    note: str = ""


# Types whose calls are not listed (loggers, strings, collections and other plain Java types)
IGNORED_TYPES = {
    "Logger", "Log", "XLogger", "String", "Object", "Integer", "Long", "Double", "Float", "Short", "Byte",
    "Boolean", "Character", "BigDecimal", "BigInteger", "Number", "List", "ArrayList", "LinkedList", "Map",
    "HashMap", "LinkedHashMap", "TreeMap", "ConcurrentHashMap", "ConcurrentMap", "Set", "HashSet",
    "LinkedHashSet", "TreeSet", "Collection", "Iterable", "Iterator", "Queue", "Deque", "Optional", "Stream",
    "StringBuilder", "StringBuffer", "AtomicInteger", "AtomicLong", "AtomicBoolean", "AtomicReference",
    "Date", "LocalDate", "LocalDateTime", "LocalTime", "Instant", "Duration", "ZonedDateTime", "UUID",
    "Random", "Pattern", "Matcher", "Class", "Thread", "Runnable", "Function", "Supplier", "Consumer",
    "Predicate", "BiFunction", "Callable",
}
_CALL_RE = re.compile(r"(?<![\w$])((?:[A-Za-z_$][\w$]*\s*\.\s*)*)([A-Za-z_$][\w$]*)\s*\(")
_REF_RE = re.compile(r"(?<![\w$.])((?:[A-Za-z_$][\w$]*\s*\.\s*)*[A-Za-z_$][\w$]*)\s*::\s*([A-Za-z_$][\w$]*)")
_LOCAL_RE = re.compile(r"(?<![\w$.])([A-Za-z_$][\w$.]*(?:\s*<[^;(){}=]*?>)?(?:\s*\[\s*\])*)\s+"
                       r"([a-z_$][\w$]*)\s*(?=[=;:,)])")
_VAR_NEW_RE = re.compile(r"\bvar\s+([A-Za-z_$][\w$]*)\s*=\s*new\s+([A-Za-z_$][\w$.]*)")
_NOT_CALLS = {"if", "for", "while", "switch", "catch", "synchronized", "return", "throw", "new", "super",
              "this", "assert", "try", "else", "do", "case", "yield", "instanceof"}
_NOT_TYPES = {"return", "throw", "new", "else", "case", "yield", "instanceof", "package", "import", "var"}


class RepoIndex:

    def __init__(self, files: List[JavaFile]):
        self.by_fqn: Dict[str, ClassDecl] = {}
        self.by_simple: Dict[str, List[ClassDecl]] = {}
        self.all_classes: List[ClassDecl] = []
        for jf in files:
            for c in jf.classes:
                self.by_fqn.setdefault(c.fqn, c)
                self.by_simple.setdefault(c.name, []).append(c)
                self.all_classes.append(c)
                scan_members(jf, c)
        self._type_cache: Dict[Tuple[int, str], Optional[ClassDecl]] = {}
        self._calls_cache: Dict[int, List[Call]] = {}
        self.supertypes: Dict[int, List[ClassDecl]] = {}
        self.subtypes: Dict[int, List[ClassDecl]] = {}
        for c in self.all_classes:
            supers = []
            for name in c.extends + c.implements:
                t = self.resolve_type(name, c)
                if t is not None and t is not c:
                    supers.append(t)
                    self.subtypes.setdefault(id(t), []).append(c)
            self.supertypes[id(c)] = supers

    # ---------------------------------------------------------------- types

    def resolve_type(self, name: str, ctx: ClassDecl) -> Optional[ClassDecl]:
        """The repo class a type name refers to, seen from class ctx; None if it isn't in the repo."""
        name = base_type_name(name)
        key = (id(ctx), name)
        if key not in self._type_cache:
            self._type_cache[key] = self._resolve_type(name, ctx) if name else None
        return self._type_cache[key]

    def _resolve_type(self, name: str, ctx: ClassDecl) -> Optional[ClassDecl]:
        if "." in name:
            if name in self.by_fqn:
                return self.by_fqn[name]
            first, *rest = name.split(".")
            t = self._resolve_type(first, ctx)
            for part in rest:
                t = t.children.get(part) if t else None
            return t
        c = ctx  # the class itself, its nested classes, and those of its outer classes
        while c is not None:
            if c.name == name:
                return c
            if name in c.children:
                return c.children[name]
            c = c.parent
        jf = ctx.jf
        if name in jf.imports:
            return self.by_fqn.get(jf.imports[name])  # imported from outside the repo -> None
        same_package = self.by_fqn.get(f"{jf.package}.{name}" if jf.package else name)
        if same_package:
            return same_package
        for pkg in jf.wildcards:
            if f"{pkg}.{name}" in self.by_fqn:
                return self.by_fqn[f"{pkg}.{name}"]
        candidates = self.by_simple.get(name, [])
        return candidates[0] if len(candidates) == 1 else None

    def all_subtypes(self, c: ClassDecl) -> List[ClassDecl]:
        result, queue, seen = [], list(self.subtypes.get(id(c), [])), {id(c)}
        while queue:
            t = queue.pop(0)
            if id(t) in seen:
                continue
            seen.add(id(t))
            result.append(t)
            queue.extend(self.subtypes.get(id(t), []))
        return result

    # -------------------------------------------------------------- methods

    @staticmethod
    def _arity_ok(mi: MethodInfo, argc: Optional[int]) -> bool:
        if argc is None:
            return True
        n = len(mi.params)
        return argc == n or (mi.varargs and argc >= n - 1)

    def find_methods(self, c: ClassDecl, name: str, argc: Optional[int]) -> List[MethodInfo]:
        """Methods named `name` in c or its nearest superclass/interface that has one."""
        for count in ((argc, None) if argc is not None else (None,)):
            queue, seen = [c], set()
            while queue:
                t = queue.pop(0)
                if id(t) in seen:
                    continue
                seen.add(id(t))
                found = [m for m in t.methods.get(name, []) if self._arity_ok(m, count)]
                if found:
                    return found
                queue.extend(self.supertypes.get(id(t), []))
        return []

    @staticmethod
    def _param_types(mi: MethodInfo) -> List[str]:
        return [base_type_name(t).rsplit(".", 1)[-1] for t, _ in mi.params]

    def implementations(self, mi: MethodInfo) -> List[MethodInfo]:
        """Methods with code that run for a call to an abstract/interface method."""
        found, wanted = [], self._param_types(mi)
        for sub in self.all_subtypes(mi.cls):
            same_count = [m for m in sub.methods.get(mi.name, [])
                          if m.body is not None and len(m.params) == len(mi.params)]
            exact = [m for m in same_count if self._param_types(m) == wanted]
            if exact or len(same_count) == 1:  # match overloads by parameter types when there are several
                found.append((exact or same_count)[0])
        return found

    def field_type(self, c: ClassDecl, name: str) -> Optional[Tuple[str, ClassDecl]]:
        """(type, class that declares the field), searching superclasses and outer classes."""
        outer = c
        while outer is not None:
            queue, seen = [outer], set()
            while queue:
                t = queue.pop(0)
                if id(t) in seen:
                    continue
                seen.add(id(t))
                if name in t.fields:
                    return t.fields[name], t
                queue.extend(self.supertypes.get(id(t), []))
            outer = outer.parent
        return None

    @staticmethod
    def is_accessor(mi: MethodInfo) -> bool:
        """Plain getters/setters are not listed in the call chain."""
        if mi.body is None or not re.match(r"(get|set|is)[A-Z_]", mi.name):
            return False
        inner = " ".join(mi.cls.jf.plain[mi.body[0] + 1:mi.body[1]].split())
        return bool(re.fullmatch(r"return (this\s*\.\s*)?[\w$]+ ?;", inner)
                    or re.fullmatch(r"(this\s*\.\s*)?[\w$]+ ?= ?[\w$]+ ?;", inner))

    # ---------------------------------------------------------------- calls

    def _local_types(self, mi: MethodInfo) -> Dict[str, str]:
        types = {name: t for t, name in mi.params}
        a, b = mi.body
        p = mi.cls.jf.plain
        for m in _LOCAL_RE.finditer(p, a, b):
            t = m.group(1).strip()
            if t.split("<")[0].strip() not in _NOT_TYPES:
                types.setdefault(m.group(2), t)
        for m in _VAR_NEW_RE.finditer(p, a, b):
            types[m.group(1)] = m.group(2)
        return types

    def calls_of(self, mi: MethodInfo) -> List[Call]:
        """The calls made in a method's body that go to repo code, or to an injected dependency."""
        key = id(mi)
        if key in self._calls_cache:
            return self._calls_cache[key]
        self._calls_cache[key] = []  # guards against re-entry
        if mi.body is None:
            return []
        jf, (a, b) = mi.cls.jf, mi.body
        p = jf.plain
        local_types = self._local_types(mi)
        found: List[Tuple[int, Call]] = []
        for m in _CALL_RE.finditer(p, a, b):
            name = m.group(2)
            if name in _NOT_CALLS:
                continue
            k = m.start() - 1
            while k > a and p[k].isspace():
                k -= 1
            if p[k] in ".:" or re.search(r"\bnew\s*$", p[max(a, m.start() - 6):m.start()]):
                continue  # chained call on a result, or a constructor
            receiver = re.sub(r"\s+", "", m.group(1)).rstrip(".")
            open_idx = m.end() - 1
            close = matching_bracket(p, open_idx)
            argc = 0 if close < 0 or not p[open_idx + 1:close].strip() \
                else len(split_top_level(p, open_idx + 1, close, ","))
            for call in self._resolve_call(mi, receiver, name, argc, local_types, jf.line_of(m.start())):
                found.append((m.start(), call))
        for m in _REF_RE.finditer(p, a, b):  # method references: userService::find
            if m.group(2) == "new":
                continue
            receiver = re.sub(r"\s+", "", m.group(1))
            for call in self._resolve_call(mi, receiver, m.group(2), None, local_types, jf.line_of(m.start())):
                found.append((m.start(), call))
        calls, seen = [], set()
        for _, call in sorted(found, key=lambda x: x[0]):
            same = (call.label, call.kind, id(call.target) if call.target else None)
            if same not in seen:  # a method called twice is listed once
                seen.add(same)
                calls.append(call)
        self._calls_cache[key] = calls
        return calls

    def _resolve_call(self, mi: MethodInfo, receiver: str, name: str, argc: Optional[int],
                      local_types: Dict[str, str], line: int) -> List[Call]:
        c = mi.cls
        is_field = False
        if receiver in ("", "this"):
            methods = []
            outer = c
            while outer is not None and not methods:  # own class, then outer classes
                methods = self.find_methods(outer, name, argc)
                outer = outer.parent
            if not methods and receiver == "" and name in c.jf.static_members:
                t = self.by_fqn.get(c.jf.static_members[name])
                methods = self.find_methods(t, name, argc) if t else []
            if not methods and receiver == "":
                for cls_name in c.jf.static_classes:
                    t = self.by_fqn.get(cls_name)
                    methods = self.find_methods(t, name, argc) if t else []
                    if methods:
                        break
            target_type = None
        elif receiver == "super":
            methods = []
            for sup in self.supertypes.get(id(c), []):
                methods = self.find_methods(sup, name, argc)
                if methods:
                    break
            target_type = None
        else:
            parts = receiver.split(".")
            if parts[0] == "this":
                parts = parts[1:]
            if len(parts) == 1:
                var = parts[0]
                if var in local_types and receiver == var:
                    type_text, ctx = local_types[var], c
                else:
                    ft = self.field_type(c, var)
                    if ft:
                        (type_text, ctx), is_field = ft, True
                    elif var[:1].isupper():
                        type_text, ctx = var, c  # static call: ClassName.method()
                    else:
                        return []
                target_type = self.resolve_type(type_text, ctx)
                if target_type is None:
                    simple = base_type_name(type_text).rsplit(".", 1)[-1]
                    if is_field and simple not in IGNORED_TYPES:
                        return [Call(f"{simple}.{name}", "external", None, line)]
                    return []
            else:
                target_type = self.resolve_type(".".join(parts), c)  # Outer.Inner.method() or a.b.Util.m()
                if target_type is None:
                    return []
            methods = self.find_methods(target_type, name, argc)
            if not methods:
                if is_field:  # e.g. a Spring Data repository method inherited from JpaRepository
                    return [Call(f"{target_type.label}.{name}", "no code in repo", None, line)]
                return []

        calls = []
        overloads = f"one of {len(methods)} overloads that fit this call" if len(methods) > 1 else ""
        for m in methods:
            if self.is_accessor(m):
                continue
            if m.body is not None:
                calls.append(Call(m.label, "repo code", m, line, overloads))
                continue
            impls = [x for x in self.implementations(m) if not self.is_accessor(x)]
            if not impls:
                calls.append(Call(m.label, "no code in repo", None, line, overloads))
            for impl in impls:
                note = f"via {m.label}" + (f" (1 of {len(impls)} implementations)" if len(impls) > 1 else "")
                calls.append(Call(impl.label, "repo code", impl, line, _join(note, overloads)))
        return calls


@dataclass
class ChainRow:
    depth: int
    caller: str
    callee: str
    kind: str
    file: str
    line: int
    defined_in: str
    note: str


def call_chain(index: RepoIndex, root: MethodInfo, max_depth: int) -> List[ChainRow]:
    """Every call reached from `root`, in the order they happen (depth-first)."""
    rows: List[ChainRow] = []

    def walk(mi: MethodInfo, depth: int, path: frozenset) -> bool:
        for call in index.calls_of(mi):
            if len(rows) >= MAX_CHAIN_ROWS:
                return False
            note, follow = call.note, call.target is not None
            if follow and id(call.target) in path:
                note, follow = _join(note, "calls back into itself; not followed again"), False
            elif follow and depth >= max_depth and index.calls_of(call.target):
                note, follow = _join(note, "deeper calls not followed (CALL_DEPTH)"), False
            rows.append(ChainRow(depth, mi.label, call.label, call.kind, mi.cls.jf.rel_path, call.line,
                                 call.target.location if call.target else "", note))
            if follow and not walk(call.target, depth + 1, path | {id(call.target)}):
                return False
        return True

    if not walk(root, 1, frozenset({id(root)})):
        rows.append(ChainRow(0, root.label, "", "", "", 0, "",
                             f"stopped after {MAX_CHAIN_ROWS} calls; the rest is not listed"))
    return rows


def _join(*notes: str) -> str:
    return "; ".join(n for n in notes if n)


# =============================================================================
# Constants of all classes in the repo, used to resolve URLs like ApiPaths.USERS + "/{id}"
# =============================================================================

@dataclass
class Constant:
    file: JavaFile
    owner: str
    name: str
    span: Tuple[int, int]


_CONST_RE = re.compile(r"((?:\b(?:public|protected|private|static|final)\s+)*)\bString\s+([A-Za-z_]\w*)\s*=(?!=)")


class ConstantTable:

    def __init__(self) -> None:
        self.by_name: Dict[str, List[Constant]] = {}
        self._cache: Dict[int, Optional[str]] = {}
        self._busy: set = set()

    def add_file(self, jf: JavaFile) -> None:
        m = jf.masked
        for match in _CONST_RE.finditer(m):
            owner = jf.enclosing_class(match.start())
            if owner is None:
                continue
            between = m[owner.body_start + 1:match.start()]
            if between.count("{") != between.count("}"):
                continue  # a local variable inside a method, not a class constant
            if "final" not in match.group(1) and owner.kind != "interface":
                continue
            end = match.end()
            depth = 0
            while end < len(m) and not (m[end] == ";" and depth == 0):
                depth += m[end] in _OPEN
                depth -= m[end] in _CLOSE
                end += 1
            self.by_name.setdefault(match.group(2), []).append(
                Constant(jf, owner.name, match.group(2), (match.end(), end)))

    def resolve(self, ref: str, jf: JavaFile, owner: Optional[str]) -> Optional[str]:
        """Value of NAME, Class.NAME or com.x.Class.NAME; None when unknown or ambiguous."""
        parts = ref.split(".")
        candidates = self.by_name.get(parts[-1], [])
        if len(parts) > 1:
            candidates = [c for c in candidates if c.owner == parts[-2]]
        else:
            candidates = ([c for c in candidates if c.file is jf and c.owner == owner]
                          or [c for c in candidates if c.file is jf] or candidates)
        values = {self._value(c) for c in candidates} - {None}
        return values.pop() if len(values) == 1 else None

    def _value(self, c: Constant) -> Optional[str]:
        key = id(c)
        if key not in self._cache:
            if key in self._busy:
                return None  # circular definition
            self._busy.add(key)
            try:
                value, unresolved = evaluate_concat(c.file, c.span, c.owner, self)
                self._cache[key] = None if unresolved else value
            finally:
                self._busy.discard(key)
        return self._cache[key]


def _unescape(body: str) -> str:
    escapes = {"n": "\n", "t": "\t", "r": "\r", "b": "\b", "f": "\f", "0": "\0"}

    def repl(m):
        s = m.group(1)
        return chr(int(s[1:], 16)) if s.startswith("u") and len(s) == 5 else escapes.get(s, s)
    return re.sub(r"\\(u[0-9a-fA-F]{4}|.)", repl, body)


def evaluate_concat(jf: JavaFile, span: Tuple[int, int], owner: Optional[str],
                    consts: ConstantTable) -> Tuple[str, List[str]]:
    """Evaluates "a" + CONST + Other.CONST. Returns (text, names that could not be resolved)."""
    pieces, unresolved = [], []
    for a, b in split_top_level(jf.masked, span[0], span[1], "+"):
        a, b = trim_span(jf.masked, a, b)
        term = jf.text[a:b]
        if not term:
            continue
        if term.startswith('"""') and term.endswith('"""') and len(term) >= 6:
            pieces.append(term[3:-3].strip())
        elif term.startswith('"') and term.endswith('"') and len(term) >= 2:
            pieces.append(_unescape(term[1:-1]))
        elif term.startswith("(") and term.endswith(")"):
            text, missing = evaluate_concat(jf, (a + 1, b - 1), owner, consts)
            pieces.append(text)
            unresolved += missing
        elif re.fullmatch(r"[A-Za-z_][\w.]*", term):
            value = consts.resolve(term, jf, owner)
            pieces.append(value if value is not None else "{" + term + "}")
            if value is None:
                unresolved.append(term)
        else:
            term = " ".join(term.split())
            pieces.append("{" + term + "}")
            unresolved.append(term)
    return "".join(pieces), unresolved


def evaluate_list(jf: JavaFile, span: Tuple[int, int], owner: Optional[str],
                  consts: ConstantTable) -> List[Tuple[str, List[str]]]:
    """A single value or an array {a, b}."""
    a, b = trim_span(jf.masked, span[0], span[1])
    if b > a and jf.masked[a] == "{" and matching_bracket(jf.masked, a) == b - 1:
        values = []
        for pa, pb in split_top_level(jf.masked, a + 1, b - 1, ","):
            pa, pb = trim_span(jf.masked, pa, pb)
            if pb > pa:
                values.append(evaluate_concat(jf, (pa, pb), owner, consts))
        return values
    return [evaluate_concat(jf, (a, b), owner, consts)]


def annotation_attributes(jf: JavaFile, ann: Annotation) -> Dict[str, Tuple[int, int]]:
    """{"value": span, "path": span, "method": span, ...}. A positional argument is "value"."""
    attrs: Dict[str, Tuple[int, int]] = {}
    if not ann.args:
        return attrs
    for a, b in split_top_level(jf.masked, ann.args[0], ann.args[1], ","):
        a, b = trim_span(jf.masked, a, b)
        if b <= a:
            continue
        named = re.match(r"([A-Za-z_]\w*)\s*=(?!=)", jf.masked[a:b])
        if named:
            attrs[named.group(1)] = (a + named.end(), b)
        else:
            attrs.setdefault("value", (a, b))
    return attrs


# =============================================================================
# Endpoints: URL, HTTP method, function, request and response
# =============================================================================

SPRING_MAPPINGS = {"RequestMapping": None, "GetMapping": "GET", "PostMapping": "POST",
                   "PutMapping": "PUT", "DeleteMapping": "DELETE", "PatchMapping": "PATCH"}
HTTP_METHOD_RE = re.compile(r"\b(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE)\b")
MAPPING_CONDITIONS = ("params", "headers", "consumes", "produces")

# Spring annotations that bind a request value to a parameter, and how they're shown
PARAM_KINDS = {"PathVariable": "path", "RequestParam": "query", "RequestHeader": "header",
               "CookieValue": "cookie", "RequestPart": "part", "ModelAttribute": "model",
               "MatrixVariable": "matrix", "RequestAttribute": "attribute", "SessionAttribute": "session"}


@dataclass
class Signature:
    request_body: str = ""
    request_params: str = ""
    response: str = ""
    path_variables: List[str] = field(default_factory=list)
    optional_path_variables: List[str] = field(default_factory=list)  # @PathVariable(required = false)
    path_variable_map: bool = False  # @PathVariable Map<...>: takes every path variable


@dataclass
class Endpoint:
    file: str
    line: int
    class_name: str
    function: str
    http_method: str
    url: str
    request_body: str
    request_params: str
    response: str
    unresolved: List[str] = field(default_factory=list)
    path_variables: List[str] = field(default_factory=list)
    optional_path_variables: List[str] = field(default_factory=list)
    path_variable_map: bool = False
    has_conditions: bool = False
    method: Optional[MethodInfo] = None
    calls: str = ""

    @property
    def note(self) -> str:
        return ("constant not found: " + ", ".join(dict.fromkeys(self.unresolved))) if self.unresolved else ""


def join_url(prefix: str, path: str) -> str:
    prefix, path = (prefix or "").strip(), (path or "").strip()
    if not path:
        url = prefix
    elif not prefix:
        url = path
    else:
        url = prefix.rstrip("/") + "/" + path.lstrip("/")
    return url if url.startswith("/") else "/" + url


def _declaration_after(jf: JavaFile, pos: int) -> Tuple[str, Optional[str], int]:
    """("class", name, -1), ("method", name, index of "(") or ("other", None, -1)."""
    m, n, angle, k = jf.masked, len(jf.masked), 0, pos
    while k < n:
        ch = m[k]
        if ch == "<":
            angle += 1
        elif ch == ">":
            angle = max(0, angle - 1)
        elif ch in "{;()=" or (ch == "," and angle == 0):
            break
        k += 1
    head = m[pos:k]
    cm = _CLASS_RE.search(head + ("(" if k < n and m[k] == "(" else ""))
    if cm:
        return "class", cm.group(2) or cm.group(4), -1
    idents = _IDENT_RE.findall(head)
    if k < n and m[k] == "(" and idents:
        return "method", idents[-1], k
    return "other", None, -1


def _group_annotations(jf: JavaFile, anns: List[Annotation]) -> List[Tuple[List[Annotation], int]]:
    """Annotations sitting on the same declaration, with where that declaration starts."""
    groups, i = [], 0
    while i < len(anns):
        group = [anns[i]]
        pos = _MODIFIERS_RE.match(jf.masked, anns[i].end).end()
        while i + 1 < len(anns) and anns[i + 1].start == pos:
            i += 1
            group.append(anns[i])
            pos = _MODIFIERS_RE.match(jf.masked, anns[i].end).end()
        groups.append((group, pos))
        i += 1
    return groups


def _parse_signature(jf: JavaFile, decl_start: int, paren: int, owner: Optional[str],
                     consts: ConstantTable) -> Signature:
    """Request body, request parameters and response type of a handler method."""
    sig = Signature()
    head = " ".join(jf.masked[decl_start:paren].split())
    if head.startswith("<"):  # generic method: <T> ResponseEntity<T> get(...)
        depth = 0
        for k, ch in enumerate(head):
            depth += (ch == "<") - (ch == ">")
            if depth == 0:
                head = head[k + 1:].strip()
                break
    name = re.search(r"[A-Za-z_]\w*\s*$", head)
    sig.response = tidy_type(head[:name.start()]) if name else ""

    close = matching_bracket(jf.masked, paren)
    bodies, params = [], []
    if close > paren + 1:
        for a, b in split_top_level(jf.masked, paren + 1, close, ",", angle_brackets=True):
            a, b = trim_span(jf.masked, a, b)
            if b <= a:
                continue
            anns = jf.annotations_in(a, b)
            rest = list(jf.masked[a:b])
            for ann in anns:
                rest[ann.start - a:ann.end - a] = " " * (ann.end - ann.start)
            rest_text = re.sub(r"\bfinal\s+", "", " ".join("".join(rest).split()))
            pm = re.search(r"([A-Za-z_]\w*)\s*$", rest_text)
            if not pm:
                continue
            p_name, p_type = pm.group(1), tidy_type(rest_text[:pm.start()])
            for ann in anns:
                if ann.name == "RequestBody":
                    bodies.append(p_type)
                elif ann.name in PARAM_KINDS:
                    attrs = annotation_attributes(jf, ann)
                    span = attrs.get("value") or attrs.get("name")
                    shown = evaluate_concat(jf, span, owner, consts)[0] if span else p_name
                    optional = "required" in attrs and \
                        jf.text[attrs["required"][0]:attrs["required"][1]].strip() == "false"
                    params.append(f"{shown}: {p_type} ({PARAM_KINDS[ann.name]}"
                                  + (", optional)" if optional else ")"))
                    if ann.name == "PathVariable":
                        if base_type_name(p_type).rsplit(".", 1)[-1] in ("Map", "MultiValueMap") and not span:
                            sig.path_variable_map = True
                        else:
                            sig.path_variables.append(shown)
                            if optional:
                                sig.optional_path_variables.append(shown)
    sig.request_body, sig.request_params = "; ".join(bodies), "; ".join(params)
    return sig


def extract_endpoints(jf: JavaFile, consts: ConstantTable) -> List[Endpoint]:
    groups = _group_annotations(jf, jf.annotations)

    # Class-level @RequestMapping gives the URL prefix of every method in the class
    handlers = []
    for group, decl_start in groups:
        kind, name, paren = _declaration_after(jf, decl_start)
        if kind == "class":
            cls = next((c for c in jf.classes if c.keyword_pos >= decl_start and c.name == name), None)
            mapping = next((a for a in group if a.name == "RequestMapping"), None)
            if cls and mapping:
                attrs = annotation_attributes(jf, mapping)
                span = attrs.get("value") or attrs.get("path")
                if span:
                    values = evaluate_list(jf, span, cls.name, consts)
                    cls.paths = [v for v, _ in values] or [""]
                    cls.unresolved = [u for _, missing in values for u in missing]
                if "method" in attrs:
                    cls.http_methods = HTTP_METHOD_RE.findall(jf.text[attrs["method"][0]:attrs["method"][1]])
        elif kind == "method" and any(a.name in SPRING_MAPPINGS for a in group):
            handlers.append((group, name, decl_start, paren))

    endpoints = []
    for group, function, decl_start, paren in handlers:
        cls = jf.enclosing_class(decl_start)
        owner = cls.name if cls else None
        method = next((m for m in cls.methods.get(function, []) if m.paren == paren), None) if cls else None
        sig = _parse_signature(jf, decl_start, paren, owner, consts)
        for ann in (a for a in group if a.name in SPRING_MAPPINGS):
            attrs = annotation_attributes(jf, ann)
            span = attrs.get("value") or attrs.get("path")
            paths = evaluate_list(jf, span, owner, consts) if span else [("", [])]
            verb = SPRING_MAPPINGS[ann.name]
            if verb:
                verbs = [verb]
            elif "method" in attrs:
                verbs = HTTP_METHOD_RE.findall(jf.text[attrs["method"][0]:attrs["method"][1]]) or ["ANY"]
            else:
                verbs = (cls.http_methods if cls else []) or ["ANY"]
            conditions = any(c in attrs for c in MAPPING_CONDITIONS)
            for prefix in (cls.paths if cls else [""]):
                for path, missing in paths:
                    for v in verbs:
                        endpoints.append(Endpoint(
                            jf.rel_path, jf.line_of(ann.start), cls.label if cls else Path(jf.rel_path).stem,
                            function, v, join_url(prefix, path), sig.request_body, sig.request_params,
                            sig.response, (cls.unresolved if cls else []) + missing, sig.path_variables,
                            sig.optional_path_variables, sig.path_variable_map, conditions, method))
    return endpoints


# =============================================================================
# Broken paths
# =============================================================================

@dataclass
class Broken:
    problem: str
    details: str
    endpoint: Endpoint


_URL_VAR_RE = re.compile(r"(?<!\$)\{([^{}:]+)(?::[^{}]*)?\}")
_VAR_REGEX_RE = re.compile(r"(?<!\$)\{([^{}:]+):(?:[^{}]|\{[^{}]*\})*\}")  # {id:\d{3}} -> {id}


def find_broken_paths(endpoints: List[Endpoint]) -> List[Broken]:
    broken: List[Broken] = []
    for e in endpoints:
        if e.unresolved:
            broken.append(Broken("Unresolved constant", e.note, e))
        plain_url = _VAR_REGEX_RE.sub(lambda m: "{" + m.group(1) + "}", e.url)  # a variable's regex may hold \ or {}
        problems = []
        if "//" in plain_url:
            problems.append("double slash //")
        if re.search(r"\s", plain_url) and not e.unresolved:
            problems.append("contains a space")
        if "\\" in plain_url:
            problems.append("contains a backslash")
        if len(e.url) > 1 and e.url.endswith("/"):
            problems.append("ends with /")
        depth, balanced = 0, True
        for ch in plain_url:
            depth += (ch == "{") - (ch == "}")
            balanced &= depth >= 0
        if depth != 0 or not balanced:
            problems.append("unbalanced { }")
        if re.search(r"(?<!\$)\{\s*\}", plain_url):
            problems.append("empty {} variable")
        if problems:
            broken.append(Broken("Malformed URL", ", ".join(problems), e))

        if not e.unresolved and not e.path_variable_map and balanced and depth == 0:
            in_url = list(dict.fromkeys(v.strip() for v in _URL_VAR_RE.findall(plain_url)))
            details = [f"{{{v}}} in the URL has no @PathVariable" for v in in_url if v not in e.path_variables]
            details += [f"@PathVariable {v} is not in the URL" for v in e.path_variables
                        if v not in in_url and v not in e.optional_path_variables]
            if details:
                broken.append(Broken("Path variable mismatch", "; ".join(details), e))

    groups: Dict[Tuple[str, str], List[Endpoint]] = {}
    for e in endpoints:
        if e.http_method != "ANY":
            key = (e.http_method, re.sub(r"\{[^{}]*\}", "{}", e.url).rstrip("/") or "/")
            groups.setdefault(key, []).append(e)
    for same in groups.values():
        functions = {(e.file, e.class_name, e.function) for e in same}
        if len(functions) < 2:
            continue
        for e in same:
            others = [f"{o.class_name}.{o.function} ({o.file}:{o.line})" for o in same
                      if (o.file, o.class_name, o.function) != (e.file, e.class_name, e.function)]
            hint = "; differs only if produces/consumes/params/headers are set" \
                if any(o.has_conditions for o in same) else ""
            broken.append(Broken("Duplicate endpoint", "also mapped by " + ", ".join(dict.fromkeys(others))
                                 + hint, e))
    return broken


# =============================================================================
# Repository analysis
# =============================================================================

def read_java(path: Path) -> Optional[str]:
    try:
        if path.stat().st_size > 5 * 1024 * 1024:  # skip giant generated files
            return None
        data = path.read_bytes()
    except OSError:
        return None
    for encoding in ("utf-8", "cp1252"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", "replace")


@dataclass
class RepoAnalysis:
    controllers: List[str]
    endpoints: List[Endpoint]
    broken: List[Broken]
    chains: List[Tuple[MethodInfo, List[Endpoint], List[ChainRow]]]


def analyze_repository(root: Path, suffix: str, call_depth: int) -> RepoAnalysis:
    files: List[JavaFile] = []
    for dirpath, dirnames, filenames in os.walk(root):  # does not follow symlinked folders
        dirnames[:] = sorted(d for d in dirnames if d != ".git")
        for f in sorted(filenames):
            path = Path(dirpath) / f
            if f.endswith(".java") and not path.is_symlink():
                text = read_java(path)
                if text is not None:
                    files.append(JavaFile(path.relative_to(root).as_posix(), text))

    consts = ConstantTable()
    for jf in files:
        consts.add_file(jf)  # constants come from every class in the repo
    index = RepoIndex(files)

    controllers = sorted((jf for jf in files if Path(jf.rel_path).stem.endswith(suffix)),
                         key=lambda jf: jf.rel_path.lower())
    endpoints: List[Endpoint] = []
    for jf in controllers:
        endpoints += extract_endpoints(jf, consts)

    chains = []
    by_method: Dict[int, List[Endpoint]] = {}
    for e in endpoints:
        if e.method is not None:
            if id(e.method) not in by_method:
                by_method[id(e.method)] = []
                rows = call_chain(index, e.method, call_depth)
                chains.append((e.method, by_method[id(e.method)], rows))
            by_method[id(e.method)].append(e)
    for method, eps, rows in chains:
        reached = ", ".join(dict.fromkeys(r.callee for r in rows if r.callee))
        for e in eps:
            e.calls = reached
    return RepoAnalysis([jf.rel_path for jf in controllers], endpoints, find_broken_paths(endpoints), chains)


# =============================================================================
# Excel workbook, written with the standard library (zipfile + XML)
# =============================================================================

MAX_CELL = 32767


def _col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _cell_text(value: str) -> str:
    value = re.sub(r"_(x[0-9A-Fa-f]{4}_)", r"_x005F_\1", value)  # keep a literal "_x0041_" as typed
    value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]", lambda m: f"_x{ord(m.group()):04X}_", value)
    return xml_escape(value)


class Workbook:

    def __init__(self) -> None:
        self.sheets: List[Tuple[str, List[str], List[int], List[list]]] = []

    def add_sheet(self, name: str, headers: List[str], widths: List[int]) -> List[list]:
        rows: List[list] = []
        self.sheets.append((name, headers, widths, rows))
        return rows

    def save(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=str(path.parent))
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
                z.writestr("[Content_Types].xml", self._content_types())
                z.writestr("_rels/.rels", _RELS)
                z.writestr("xl/workbook.xml", self._workbook_xml())
                z.writestr("xl/_rels/workbook.xml.rels", self._workbook_rels())
                z.writestr("xl/styles.xml", _STYLES)
                for i, sheet in enumerate(self.sheets, 1):
                    z.writestr(f"xl/worksheets/sheet{i}.xml", self._sheet_xml(i, *sheet))
            os.replace(tmp, path)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)

    def _content_types(self) -> str:
        sheets = "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/'
                         f'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                         for i in range(1, len(self.sheets) + 1))
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/xl/workbook.xml" ContentType="application/'
                'vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                '<Override PartName="/xl/styles.xml" ContentType="application/'
                'vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets + '</Types>')

    def _workbook_xml(self) -> str:
        sheets = "".join(f'<sheet name="{xml_escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
                         for i, (name, *_rest) in enumerate(self.sheets, 1))
        names = "".join(
            f'<definedName name="_xlnm._FilterDatabase" localSheetId="{i}" hidden="1">'
            f"'{xml_escape(name)}'!$A$1:${_col_letter(len(headers))}${len(rows) + 1}</definedName>"
            for i, (name, headers, _w, rows) in enumerate(self.sheets))
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                f'<bookViews><workbookView activeTab="0"/></bookViews><sheets>{sheets}</sheets>'
                f'<definedNames>{names}</definedNames></workbook>')

    def _workbook_rels(self) -> str:
        rels = "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/'
                       f'2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                       for i in range(1, len(self.sheets) + 1))
        n = len(self.sheets) + 1
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels +
                f'<Relationship Id="rId{n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                'relationships/styles" Target="styles.xml"/></Relationships>')

    @staticmethod
    def _sheet_xml(index: int, name: str, headers: List[str], widths: List[int], rows: List[list]) -> str:
        last_col = _col_letter(len(headers))
        selected = ' tabSelected="1"' if index == 1 else ""
        out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
               '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
               f'<dimension ref="A1:{last_col}{len(rows) + 1}"/>'
               f'<sheetViews><sheetView workbookViewId="0"{selected}>'
               '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
               '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>'
               '<sheetFormatPr defaultRowHeight="15"/><cols>']
        for i, w in enumerate(widths, 1):
            out.append(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>')
        out.append("</cols><sheetData>")
        for r, values in enumerate([headers] + rows, 1):
            out.append(f'<row r="{r}">')
            for c, value in enumerate(values, 1):
                ref = f"{_col_letter(c)}{r}"
                style = ' s="1"' if r == 1 else ""
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    out.append(f'<c r="{ref}"{style}><v>{value}</v></c>')
                elif value not in (None, ""):
                    text = str(value)
                    if len(text) > MAX_CELL:
                        text = text[:MAX_CELL - 60] + " ... [cut: longer than an Excel cell allows]"
                    out.append(f'<c r="{ref}"{style} t="inlineStr"><is><t xml:space="preserve">'
                               f"{_cell_text(text)}</t></is></c>")
            out.append("</row>")
        out.append(f'</sheetData><autoFilter ref="A1:{last_col}{len(rows) + 1}"/>'
                   '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>'
                   '<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>')
        return "".join(out)


_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
         '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
         'officeDocument" Target="xl/workbook.xml"/></Relationships>')
_STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
           '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
           '<fills count="3"><fill><patternFill patternType="none"/></fill>'
           '<fill><patternFill patternType="gray125"/></fill>'
           '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill>'
           '</fill></fills>'
           '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
           '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
           '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
           '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>'
           '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
           '</styleSheet>')


ENDPOINT_COLUMNS = ["Project", "Repo", "File", "Line", "Class", "Function", "HTTP method", "URL",
                    "Request body", "Request params", "Response", "Calls (whole chain)", "Note"]
BROKEN_COLUMNS = ["Project", "Repo", "Problem", "Details", "File", "Line", "Class", "Function",
                  "HTTP method", "URL"]
CHAIN_COLUMNS = ["Project", "Repo", "Endpoint function", "Endpoints", "Depth", "Call tree", "Caller",
                 "Calls", "Kind", "File", "Line", "Defined in", "Note"]
REPO_COLUMNS = ["Project", "Repo", "Status", "Controller files", "URLs", "Broken paths", "Note"]


class Report:

    def __init__(self, path: Path):
        self.path = path
        self.book = Workbook()
        self.endpoints = self.book.add_sheet("Endpoints", ENDPOINT_COLUMNS,
                                             [10, 18, 45, 6, 24, 22, 10, 45, 24, 40, 30, 60, 30])
        self.broken = self.book.add_sheet("Broken paths", BROKEN_COLUMNS,
                                          [10, 18, 22, 60, 45, 6, 24, 22, 10, 45])
        self.chain = self.book.add_sheet("Call chain", CHAIN_COLUMNS,
                                         [10, 18, 30, 40, 6, 50, 30, 30, 15, 45, 6, 50, 35])
        self.repos = self.book.add_sheet("Repos", REPO_COLUMNS, [10, 25, 10, 15, 8, 12, 70])

    def check_writable(self) -> None:
        try:
            if self.path.exists():
                with open(self.path, "r+b"):
                    pass
            else:
                self.path.parent.mkdir(parents=True, exist_ok=True)
        except PermissionError:
            raise ConfigError(f"cannot write {self.path}: close it if it is open in Excel") from None

    def add_analysis(self, project: str, repo: str, a: RepoAnalysis) -> None:
        with_urls = {e.file for e in a.endpoints}
        for e in a.endpoints:
            self.endpoints.append([project, repo, e.file, e.line, e.class_name, e.function, e.http_method, e.url,
                                   e.request_body, e.request_params, e.response, e.calls, e.note])
        for rel in a.controllers:
            if rel not in with_urls:
                self.endpoints.append([project, repo, rel, "", Path(rel).stem, "", "", "", "", "", "", "",
                                       "no URL mappings found"])
        for b in a.broken:
            e = b.endpoint
            self.broken.append([project, repo, b.problem, b.details, e.file, e.line, e.class_name, e.function,
                                e.http_method, e.url])
        for method, eps, rows in a.chains:
            urls = ", ".join(dict.fromkeys(f"{e.http_method} {e.url}" for e in eps))
            if not rows:
                self.chain.append([project, repo, method.label, urls, 0, "(no calls to repo code or "
                                   "dependencies)", method.label, "", "", method.cls.jf.rel_path, method.line,
                                   "", ""])
            for r in rows:
                tree = ("    " * (r.depth - 1) + "-> " + r.callee) if r.callee else ""
                self.chain.append([project, repo, method.label, urls, r.depth or "", tree, r.caller, r.callee,
                                   r.kind, r.file, r.line or "", r.defined_in, r.note])

    def add_repo(self, project: str, repo: str, status: str, note: str, a: Optional[RepoAnalysis] = None) -> None:
        self.repos.append([project, repo, status, len(a.controllers) if a else "", len(a.endpoints) if a else "",
                           len(a.broken) if a else "", mask(note)])

    def save(self) -> Path:
        try:
            self.book.save(self.path)
            return self.path
        except PermissionError:  # the file was opened in Excel during the run
            other = self.path.with_name(f"{self.path.stem} {time.strftime('%Y%m%d-%H%M%S')}.xlsx")
            log(f"{self.path.name} is open in another program; saving as {other.name} instead")
            self.book.save(other)
            return other


# =============================================================================
# One repository: init, remote add, fetch, checkout, analyze, delete
# =============================================================================

def process_repo(cfg: Config, project: str, repo: str, report: Report) -> Tuple[str, str]:
    """Returns (status, note). Status is SUCCESS, SKIPPED or FAILED."""
    env = git_env(cfg, cfg.token_for(project))
    url = f"{cfg.bitbucket_url}/scm/{project.lower()}/{repo}.git"
    folder = create_work_folder(cfg, f"{project}_{repo}")
    try:
        work = folder / "repo"
        work.mkdir()
        git_checked(["init", "-q"], work, env, cfg.timeout)
        git_checked(["remote", "add", "origin", url], work, env, cfg.timeout)
        code, out = run_git(["fetch", "--depth", "1", "--no-tags", "origin", "refs/heads/" + cfg.branch],
                            work, env, cfg.timeout)
        if code != 0:
            if "couldn't find remote ref" in out:
                note = f"branch {cfg.branch} not found (or the repository is empty)"
                report.add_repo(project, repo, "SKIPPED", note)
                return "SKIPPED", note
            raise GitError("git fetch failed: " + _last_lines(out))
        git_checked(["checkout", "-q", "FETCH_HEAD"], work, env, cfg.timeout)
        _delete_with_retries(work / ".git")  # only the files are needed from here on

        analysis = analyze_repository(work, cfg.suffix, cfg.call_depth)
        report.add_analysis(project, repo, analysis)
        note = (f"{len(analysis.controllers)} controller files, {len(analysis.endpoints)} URLs, "
                f"{len(analysis.broken)} broken paths")
        if not analysis.controllers:
            note = f"no *{cfg.suffix}.java files found"
        report.add_repo(project, repo, "SUCCESS", note, analysis)
        return "SUCCESS", note
    except Exception as e:  # one bad repo (git error, unreadable code) must not stop the run
        note = mask(str(e) if isinstance(e, (GitError, OSError)) else f"analysis error: {type(e).__name__}: {e}")
        report.add_repo(project, repo, "FAILED", note)
        return "FAILED", note
    finally:
        remove_work_folder(folder)


# =============================================================================
# Main
# =============================================================================

def main() -> int:
    try:
        cfg = load_config()
        check_git_version()
        report = Report(cfg.output_file)
        report.check_writable()
    except ConfigError as e:
        log(f"Settings problem: {e}")
        return 2

    results: List[Tuple[str, str, str]] = []
    interrupted = False
    try:
        clean_work_root(cfg)
        repos, project_errors = resolve_repos(cfg)
        for project, error in project_errors:
            report.add_repo(project, "", "FAILED", "could not list repositories: " + error)
            results.append((project, "FAILED", error))
        for i, (project, repo) in enumerate(repos, 1):
            log(f"({i}/{len(repos)}) {project}/{repo}")
            status, note = process_repo(cfg, project, repo, report)
            results.append((f"{project}/{repo}", status, note))
            log(f"    {status}: {note}")
    except KeyboardInterrupt:
        interrupted = True
        log("Stopped by Ctrl+C; saving what was analyzed so far")
    except Exception as e:
        results.append(("(run)", "FAILED", f"unexpected error: {type(e).__name__}: {e}"))
        log(f"Unexpected error, saving what was analyzed so far: {type(e).__name__}: {e}")
    try:
        saved = report.save()
    except OSError as e:
        log(f"Could not save the report: {e}")
        return 2

    log("=" * 60)
    count = {s: sum(1 for _, st, _ in results if st == s) for s in ("SUCCESS", "SKIPPED", "FAILED")}
    log(f"Success: {count['SUCCESS']}   Skipped: {count['SKIPPED']}   Failed: {count['FAILED']}")
    for name, status, note in results:
        if status != "SUCCESS":
            log(f"  {status}  {name}: {note}")
    log(f"Report: {saved}")
    if interrupted:
        return 130
    return 1 if count["FAILED"] else 0


if __name__ == "__main__":
    sys.exit(main())
