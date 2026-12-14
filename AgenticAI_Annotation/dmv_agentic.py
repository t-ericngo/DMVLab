"""
DMV Lab — agentic coding system, shared module (design v2.1, build plan steps 2–3).

What lives here
  1. Small helpers shared with the code-sheet notebook (fold, to_number, dis_key, ...)
  2. Storage: one object with the same operations for Dropbox, Google Drive and a local folder
  3. Settings: everything that goes into run_settings.json
  4. EM-DAT events: the country's disasters, with dates and response windows
  5. IDs: file keys, document_id, source_id, search_id, check_id
  6. Records: the run folder, append-only JSON record files, 0_timeline.json, the evidence ledger
     (code numbers every quote; the same passage never gets two IDs), and the quote check

Corpus preparation (splitting files, citation PDFs, event assignment, search) is in dmv_corpus.py.
The agents (coder, verifier, loop controller) come in later steps and write through EventRecords.
"""
from __future__ import annotations

import calendar
import copy
import datetime
import getpass
import gzip
import hashlib
import io
import json
import os
import posixpath
import re
import unicodedata
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Tuple

VERSION = "0.1.0"          # bump when record formats or ID rules change
VERSION_DATE = "2026-12-10"


# ═════════════════════════════════════════════════════════════════════════════
# 1. Small helpers (same behaviour as in DMV_Codesheets2JSON2Excel)
# ═════════════════════════════════════════════════════════════════════════════

def is_blank(v) -> bool:
    """True for None, NaN, an empty cell or only spaces."""
    return v is None or (isinstance(v, float) and v != v) or (isinstance(v, str) and not v.strip())


_FOLD = str.maketrans({"‘": "'", "’": "'", "“": '"', "”": '"', "–": "-", "—": "-", "−": "-", " ": " "})


def fold(s) -> str:
    """For comparing text only: lower case, plain quotes/dashes, no thousands commas, single spaces."""
    s = unicodedata.normalize("NFKC", str(s)).translate(_FOLD).lower()
    s = re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", s)
    return re.sub(r"\s+", " ", s).strip()


def to_number(v):
    """45000000 / '45,000,000' / '2379' -> int (or float); anything else -> None."""
    if isinstance(v, bool) or is_blank(v):
        return None
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else v
    s = str(v).strip()
    if re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?|-?\d+(\.\d+)?", s):
        f = float(s.replace(",", ""))
        return int(f) if f.is_integer() else f
    return None


MONTHS = {**{m.lower(): i for i, m in enumerate(calendar.month_name) if m},
          **{m.lower(): i for i, m in enumerate(calendar.month_abbr) if m}, "sept": 9}


def month_number(name) -> Optional[int]:
    """'June' / 'jun' / 'Sept.' -> 6 / 6 / 9; anything else -> None."""
    if not name:
        return None
    n = str(name).lower().rstrip(".")
    return MONTHS.get(n)


def dis_key(s) -> Tuple[Optional[str], str]:
    """'1988-0242-BGD' -> ('1988-0242', 'BGD');  '1988-242' -> ('1988-0242', '')."""
    m = re.search(r"(\d{4})\s*-\s*(\d{1,4})(?:\s*-\s*([A-Za-z]{3}))?", str(s or ""))
    return (f"{m.group(1)}-{int(m.group(2)):04d}", (m.group(3) or "").upper()) if m else (None, "")


def disno_text(event, iso) -> str:
    return f"{event}-{iso}" if iso else event


def norm_col(name) -> str:
    """"Total Damages ('000 US$)" -> 'total_damages_000_us'."""
    return re.sub(r"[^a-z0-9]+", "_", str(name).replace("’", "'").lower()).strip("_")


def base_name(path) -> str:
    """The file name from a full path."""
    return str(path).replace("\\", "/").rstrip("/").rsplit("/", 1)[-1]


def parent_name(path) -> str:
    parts = str(path).replace("\\", "/").rstrip("/").split("/")
    return parts[-2] if len(parts) > 1 else ""


def utc_now() -> str:
    return datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def stable_hash(obj, n: int = 12) -> str:
    """Short hash of any JSON-able object (prompt hashes, settings hashes)."""
    s = obj if isinstance(obj, str) else json.dumps(obj, sort_keys=True, ensure_ascii=False, default=str)
    return hashlib.sha256(s.encode("utf-8")).hexdigest()[:n]


def json_bytes(obj, indent=2) -> bytes:
    """Multi-line, indented, UTF-8 (curly quotes and dashes stay readable)."""
    return (json.dumps(obj, ensure_ascii=False, indent=indent, default=str) + "\n").encode("utf-8")


def json_gz_bytes(obj) -> bytes:
    return gzip.compress(json.dumps(obj, ensure_ascii=False, separators=(",", ":"), default=str).encode("utf-8"))


def safe_file_part(s, n=80) -> str:
    """Text made safe for a file name (spaces and odd characters -> '_')."""
    return re.sub(r"[^\w.\-]+", "_", str(s)).strip("._")[:n] or "file"


# ═════════════════════════════════════════════════════════════════════════════
# 2. Storage — Dropbox / Google Drive / local folder, same operations for each
# ═════════════════════════════════════════════════════════════════════════════

def secret(name, ask=True):
    """Environment variable -> Colab Secret -> typed prompt (if ask)."""
    if os.environ.get(name):
        return os.environ[name]
    try:
        from google.colab import userdata  # type: ignore
        value = userdata.get(name)
        if value:
            return value
    except Exception:
        pass
    if ask:
        return getpass.getpass(f"{name}: ")
    return None


class LocalStorage:
    """A folder on this computer, a Dropbox-synced folder, or Google Drive once mounted in Colab."""
    kind = "local"

    def list_entries(self, folder, recursive=False):
        root = Path(folder)
        if not root.is_dir():
            return []
        found = root.rglob("*") if recursive else root.glob("*")
        out = []
        for p in found:
            st = p.stat()
            out.append({"path": str(p).replace("\\", "/"), "name": p.name, "is_dir": p.is_dir(),
                        "size": None if p.is_dir() else st.st_size,
                        "modified": datetime.datetime.fromtimestamp(st.st_mtime, datetime.timezone.utc).replace(tzinfo=None),
                        "content_hash": None})
        return sorted(out, key=lambda e: e["path"].lower())

    def list_files(self, folder, recursive=False):
        return [e["path"] for e in self.list_entries(folder, recursive) if not e["is_dir"]]

    def read_bytes(self, path) -> bytes:
        return Path(path).read_bytes()

    def write_bytes(self, path, data: bytes):
        p = Path(path)
        p.parent.mkdir(parents=True, exist_ok=True)
        tmp = p.with_name(p.name + ".tmp")
        tmp.write_bytes(data)
        os.replace(tmp, p)                       # atomic: a crash never leaves half a file

    def exists(self, path) -> bool:
        return Path(path).exists()

    def move(self, src, dst):
        Path(dst).parent.mkdir(parents=True, exist_ok=True)
        os.replace(src, dst)

    def join(self, folder, *names):
        return str(Path(folder, *names)).replace("\\", "/")


class DropboxStorage:
    """The same operations on Dropbox paths ("/DisastersProject/Bangladesh/file.docx")."""
    kind = "dropbox"

    def __init__(self, dbx):
        self.dbx = dbx

    # Errors worth retrying: a pooled connection left idle during long model calls is often closed by the server
    # ("Connection aborted ... RemoteDisconnected"); also resets, timeouts, Dropbox server errors and rate limits.
    _TRANSIENT = ("Connection aborted", "RemoteDisconnected", "Connection reset", "ConnectionError", "timed out",
                  "Timeout", "Max retries exceeded", "InternalServerError", "RateLimitError")

    def _call(self, fn, *args, **kwargs):
        """Runs one Dropbox call; retries transient errors (up to 6 tries, waiting 2, 4, 8, 16, 32 s).
        Dropbox API errors (e.g. 'not found') are not retried."""
        import time
        import dropbox  # type: ignore
        delay = 2
        for attempt in range(1, 7):
            try:
                return fn(*args, **kwargs)
            except dropbox.exceptions.ApiError:
                raise
            except Exception as e:
                text = f"{type(e).__name__}: {e}"
                if attempt == 6 or not any(s in text for s in self._TRANSIENT):
                    raise
                time.sleep(getattr(e, "backoff", None) or delay)
                delay = min(delay * 2, 60)

    def list_entries(self, folder, recursive=False):
        import dropbox  # type: ignore
        folder = "" if folder in ("", "/") else folder.rstrip("/")
        try:
            res = self._call(self.dbx.files_list_folder, folder, recursive=recursive)
        except dropbox.exceptions.ApiError as e:
            if e.error.is_path() and e.error.get_path().is_not_found():
                return []
            raise
        entries = list(res.entries)
        while res.has_more:
            res = self._call(self.dbx.files_list_folder_continue, res.cursor)
            entries += res.entries
        out = []
        for e in entries:
            if isinstance(e, dropbox.files.FileMetadata):
                out.append({"path": e.path_display, "name": e.name, "is_dir": False, "size": e.size,
                            "modified": e.client_modified, "content_hash": e.content_hash})
            elif isinstance(e, dropbox.files.FolderMetadata) and e.path_lower != folder.lower():
                out.append({"path": e.path_display, "name": e.name, "is_dir": True, "size": None,
                            "modified": None, "content_hash": None})
        return sorted(out, key=lambda x: x["path"].lower())

    def list_files(self, folder, recursive=False):
        return [e["path"] for e in self.list_entries(folder, recursive) if not e["is_dir"]]

    def read_bytes(self, path) -> bytes:
        return self._call(lambda: self.dbx.files_download(path)[1].content)

    def write_bytes(self, path, data: bytes):
        import dropbox  # type: ignore
        if len(data) <= 140 * 1024 * 1024:
            self._call(self.dbx.files_upload, data, path, mode=dropbox.files.WriteMode.overwrite, mute=True)
            return
        chunk = 100 * 1024 * 1024                  # upload sessions for very large files
        session = self.dbx.files_upload_session_start(data[:chunk])
        cursor = dropbox.files.UploadSessionCursor(session_id=session.session_id, offset=chunk)
        while cursor.offset + chunk < len(data):
            self.dbx.files_upload_session_append_v2(data[cursor.offset:cursor.offset + chunk], cursor)
            cursor.offset += chunk
        commit = dropbox.files.CommitInfo(path=path, mode=dropbox.files.WriteMode.overwrite, mute=True)
        self.dbx.files_upload_session_finish(data[cursor.offset:], cursor, commit)

    def exists(self, path) -> bool:
        import dropbox  # type: ignore
        try:
            self._call(self.dbx.files_get_metadata, path)
            return True
        except dropbox.exceptions.ApiError as e:
            if e.error.is_path() and e.error.get_path().is_not_found():
                return False
            raise

    def move(self, src, dst):
        self._call(self.dbx.files_move_v2, src, dst, autorename=True)

    def join(self, folder, *names):
        return posixpath.join(folder, *names)


def dropbox_refresh_token_flow():
    """One time only: get a long-lived refresh token (needs DROPBOX_APP_KEY and DROPBOX_APP_SECRET)."""
    import dropbox  # type: ignore
    print("No DROPBOX_REFRESH_TOKEN secret yet, so let's get one (only needed once).")
    flow = dropbox.DropboxOAuth2FlowNoRedirect(secret("DROPBOX_APP_KEY"), secret("DROPBOX_APP_SECRET"),
                                               token_access_type="offline")
    print("1) Open this link, sign in to the Dropbox account that has the DMV folders, click Allow:\n  ", flow.start())
    token = flow.finish(input("2) Paste the code Dropbox shows you: ").strip()).refresh_token
    print("\n3) Save this as the Colab Secret DROPBOX_REFRESH_TOKEN so you are not asked again:\n  ", token)
    print("4) Then clear this cell's output (Edit -> Clear selected outputs): the token gives access to the "
          "Dropbox folders and should not stay saved in the notebook.")
    return token


def connect_storage(kind: str, team_space: bool = False):
    """The storage object the rest of the code uses: 'dropbox' | 'gdrive' | 'local'."""
    if kind == "dropbox":
        import dropbox  # type: ignore
        refresh, access = secret("DROPBOX_REFRESH_TOKEN", ask=False), secret("DROPBOX_ACCESS_TOKEN", ask=False)
        if not refresh and not access:
            refresh = dropbox_refresh_token_flow()
        if refresh:
            dbx = dropbox.Dropbox(oauth2_refresh_token=refresh, app_key=secret("DROPBOX_APP_KEY"),
                                  app_secret=secret("DROPBOX_APP_SECRET"))
        else:
            print("⚠️ using DROPBOX_ACCESS_TOKEN, which expires after ~4 hours")
            dbx = dropbox.Dropbox(oauth2_access_token=access)
        account = dbx.users_get_current_account()
        if team_space:
            dbx = dbx.with_path_root(dropbox.common.PathRoot.root(account.root_info.root_namespace_id))
        print(f"Dropbox connected as {account.name.display_name}")
        return DropboxStorage(dbx)
    if kind == "gdrive":
        from google.colab import drive  # type: ignore
        if not os.path.exists("/content/drive/MyDrive"):
            drive.mount("/content/drive")
        return LocalStorage()
    if kind == "local":
        return LocalStorage()
    raise ValueError(f"STORAGE must be 'dropbox', 'gdrive' or 'local', not {kind!r}")


def read_json(storage, path, default=None):
    if not storage.exists(path):
        return default
    data = storage.read_bytes(path)
    if path.endswith(".gz"):
        data = gzip.decompress(data)
    return json.loads(data.decode("utf-8-sig"))


def write_json(storage, path, obj):
    storage.write_bytes(path, json_gz_bytes(obj) if path.endswith(".gz") else json_bytes(obj))


# ═════════════════════════════════════════════════════════════════════════════
# 3. Settings (everything a run depends on goes into run_settings.json)
# ═════════════════════════════════════════════════════════════════════════════

@dataclass
class Settings:
    # ── where the files are ──
    country: str = "Bangladesh"
    storage: str = "dropbox"                 # "dropbox" | "gdrive" | "local"
    dmv_root: str = "/DisastersProject"      # folder holding the country folders, as the backend writes paths
    dropbox_team_space: bool = False
    news_folder: str = ""                    # news Word/PDF files; "" = the country folder itself
    news_recursive: bool = False             # True = also look in subfolders of the news folder
    ocha_folder: str = "OCHA Reports"        # OCHA/ReliefWeb compilations and separate reports
    extra_corpus_folders: List[str] = field(default_factory=list)   # other folders with sources, if any
    skip_folders: List[str] = field(default_factory=lambda: ["Codesheets", "Data Files"])
    ai_folder: str = "Data Files/AI_Coding"  # runs, citation PDFs and caches (kept apart from human files)
    events_file: Optional[str] = None        # None = newest spreadsheet with "EMDAT" in its name in the country folder
    events_sheet: Any = 0                    # the baseline sheet (as in the code-sheet notebook)

    # ── the run ──
    run_name: str = ""                       # e.g. "2027-01-15_pilot1"; "" = today's date + "_run"
    ran_by: str = ""
    pilot_events: List[str] = field(default_factory=list)   # Dis Nos; [] = all events

    # ── corpus preparation (section 6.1 / 12) ──
    window_pages: int = 6
    window_overlap: int = 1
    duplicate_threshold: float = 0.95        # share of identical text (5-word shingles) to call a copy
    similar_threshold: float = 0.80          # recorded as "similar to" (not removed)
    days_before: int = 7                     # event window: 7 days before EM-DAT start ...
    days_after_response: int = 90            # ... to 90 days after the end (response variables)
    days_after_reconstruction: int = 730     # ... up to 2 years after the end (reconstruction)
    timeline_match_days: int = 7             # Nexis search start within this many days of an EM-DAT start
    pdf_font_path: Optional[str] = None      # a .ttf for citation PDFs (None = DejaVu Sans, else Vera)
    ocr_scanned_pdfs: bool = True            # OCR pages without a text layer (needs tesseract)
    convert_old_word: bool = True            # .doc/.rtf/.odt -> .docx with LibreOffice when it is installed

    # ── agents and the loop (used from step 4 on; recorded now so every run logs them) ──
    coder_model: str = "gpt-6-luna"
    verifier_model: str = ""                 # different family if possible (section 6.5)
    relevance_model: str = ""                # cheap model for the per-article relevance check
    prompt_versions: Dict[str, str] = field(default_factory=dict)
    prompt_hashes: Dict[str, str] = field(default_factory=dict)
    max_targeted_rounds: int = 2
    queries_per_question: int = 3
    results_per_query: int = 8
    weak_support_pieces: int = 1
    audit_share: float = 0.10
    random_seed: int = 20261210

    # ── derived paths ──
    def country_folder(self) -> str:
        return f"{self.dmv_root.rstrip('/')}/{self.country}"

    def under_country(self, rel: str) -> str:
        """A folder given relative to the country folder (or already absolute)."""
        if not rel:
            return self.country_folder()
        if rel.startswith("/") or re.match(r"^[A-Za-z]:[\\/]", rel):
            return rel.rstrip("/")
        return f"{self.country_folder()}/{rel.strip('/')}"

    def ai_root(self) -> str:
        return self.under_country(self.ai_folder)

    def resolved_run_name(self) -> str:
        return self.run_name or f"{datetime.date.today():%Y-%m-%d}_run"

    def run_folder(self) -> str:
        return f"{self.ai_root()}/{self.resolved_run_name()}"

    def for_record(self) -> dict:
        d = asdict(self)
        d["run_name"] = self.resolved_run_name()
        return d


def code_fingerprint() -> Dict[str, str]:
    """Version and hash of the code files, recorded with every run."""
    here = Path(__file__).resolve().parent
    out = {"dmv_agentic_version": VERSION, "version_date": VERSION_DATE}
    for name in ("dmv_agentic.py", "dmv_corpus.py", "dmv_codebook.py", "dmv_agents.py", "dmv_review.py"):
        p = here / name
        if p.exists():
            out[name] = hashlib.sha256(p.read_bytes()).hexdigest()[:12]
    return out


# ═════════════════════════════════════════════════════════════════════════════
# 4. EM-DAT events
# ═════════════════════════════════════════════════════════════════════════════

SPREADSHEET_EXT = (".xlsx", ".xlsm", ".xls", ".xlsb", ".csv")

# field -> normalised EM-DAT column names (older exports like the Bangladesh file, and the current export)
EMDAT_COLS = {
    "disno": ["dis_no", "disno"], "year": ["year"], "glide": ["glide"], "country": ["country"], "iso": ["iso"],
    "group": ["disaster_group"], "subgroup": ["disaster_subgroup"], "type": ["disaster_type"],
    "subtype": ["disaster_subtype"], "subsubtype": ["disaster_subsubtype"], "event_name": ["event_name"],
    "location": ["location"], "origin": ["origin"], "river_basin": ["river_basin"],
    "appeal": ["appeal"], "declaration": ["declaration"],
    "sy": ["start_year"], "sm": ["start_month"], "sd": ["start_day"],
    "ey": ["end_year"], "em": ["end_month"], "ed": ["end_day"],
    "deaths": ["total_deaths"], "affected": ["total_affected"],
    "collection_status": ["collection_status"], "coding_status": ["coding_status"],
    "associated": ["associated_dis", "associated_types"], "associated2": ["associated_dis2"],
}


def emdat_col(columns, fieldname):
    lookup = {norm_col(c): c for c in columns}
    return next((lookup[c] for c in EMDAT_COLS[fieldname] if c in lookup), None)


def _cell(row, cols, fieldname):
    col = cols.get(fieldname)
    v = row.get(col) if col else None
    return None if is_blank(v) else (v.strip() if isinstance(v, str) else v)


def _safe_date(y, m, d, end=False):
    if not y:
        return None, True
    m_imp = m is None
    m = m or (12 if end else 1)
    last = calendar.monthrange(int(y), int(m))[1]
    d_imp = d is None
    d = d or (last if end else 1)
    try:
        return datetime.date(int(y), int(m), min(int(d), last)), (m_imp or d_imp)
    except Exception:
        return None, True


class EventTable:
    """The country's EM-DAT disasters (baseline sheet), with dates, windows and lookups.

    Each event is a dict: disno, year, type, subtype, event_name, location, glide, start/end (date, with
    missing day or month filled as first/last), start_parts/end_parts (as written), deaths, affected,
    collection_status, coding_status, row (the EM-DAT row as read)."""

    def __init__(self, storage, settings: Settings):
        self.storage, self.settings = storage, settings
        self.path = self._find_file()
        book = self._read_book(self.path)
        names = list(book)
        sheet = settings.events_sheet
        self.sheet = names[sheet] if isinstance(sheet, int) else sheet
        base = book[self.sheet]
        cols = {f: emdat_col(base.columns, f) for f in EMDAT_COLS}
        if cols["country"]:
            mine = base[base[cols["country"]].astype(str).map(fold).str.startswith(fold(settings.country))]
            if 0 < len(mine) < len(base):
                base = mine
        self.columns = cols
        self.events: List[dict] = []
        for row in base.to_dict("records"):
            ev = self._event(row, cols)
            if ev:
                self.events.append(ev)
        self.events.sort(key=lambda e: e["disno"])
        self.by_disno = {e["disno"]: e for e in self.events}
        self.by_glide = {}
        for e in self.events:
            for g in re.findall(r"[A-Za-z]{2}-\d{4}-\d{6}", str(e.get("glide") or "")):
                self.by_glide[g.upper()] = e
        self.other_sheets = {n: len(book[n]) for n in names if n != self.sheet}

    # ---- reading ----
    def _find_file(self):
        st, s = self.storage, self.settings
        if s.events_file:
            f = s.events_file
            return f if ("/" in f or "\\" in f) else st.join(s.country_folder(), f)
        files = [e for e in st.list_entries(s.country_folder()) if not e["is_dir"]
                 and e["name"].lower().endswith(SPREADSHEET_EXT) and not e["name"].startswith(("~$", "."))]
        named = [e for e in files if "emdat" in re.sub(r"[^a-z]", "", e["name"].lower())]
        cands = named or files
        if not cands:
            raise FileNotFoundError(f"no EM-DAT spreadsheet in {s.country_folder()} — set events_file")
        cands.sort(key=lambda e: e["modified"] or datetime.datetime.min, reverse=True)
        return cands[0]["path"]

    def _read_book(self, path):
        import pandas as pd
        data, ext = self.storage.read_bytes(path), path.lower().rsplit(".", 1)[-1]
        if ext == "csv":
            frames = {"csv": pd.read_csv(io.BytesIO(data), dtype=object, header=None)}
        else:
            frames = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype=object, header=None,
                                   engine="pyxlsb" if ext == "xlsb" else None)
        book = {}
        for sheet, raw in frames.items():
            hdr = next((i for i in range(min(15, len(raw)))
                        if {norm_col(v) for v in raw.iloc[i] if pd.notna(v)} & {"dis_no", "disno"}), None)
            if hdr is None:
                continue
            cols = [str(c).strip() if pd.notna(c) else f"Unnamed_{j}" for j, c in enumerate(raw.iloc[hdr])]
            df = raw.iloc[hdr + 1:].copy()
            df.columns = cols
            df = df.loc[:, ~df.columns.duplicated()]
            dcol = emdat_col(df.columns, "disno")
            df = df[df[dcol].notna() & (df[dcol].astype(str).str.strip() != "")]
            book[sheet] = df.astype(object).where(df.notna(), None).reset_index(drop=True)
        if not book:
            raise ValueError(f"no sheet with a Dis No column in {base_name(path)}")
        return book

    def _event(self, row, cols):
        event, iso = dis_key(_cell(row, cols, "disno"))
        if not event:
            return None
        iso = iso or str(_cell(row, cols, "iso") or "").upper()
        g = lambda f: to_number(_cell(row, cols, f))
        sp = (g("sy") or int(event[:4]), g("sm"), g("sd"))
        ep = (g("ey") or sp[0], g("em"), g("ed"))
        start, s_imp = _safe_date(*sp)
        end, e_imp = _safe_date(*ep, end=True)
        if start and end and end < start:
            end = start
        return {
            "disno": disno_text(event, iso), "year": sp[0],
            "type": _cell(row, cols, "type"), "subtype": _cell(row, cols, "subtype"),
            "subsubtype": _cell(row, cols, "subsubtype"), "event_name": _cell(row, cols, "event_name"),
            "location": _cell(row, cols, "location"), "glide": _cell(row, cols, "glide"),
            "associated": " ".join(str(x) for x in (_cell(row, cols, "associated"), _cell(row, cols, "associated2")) if x),
            "start": start, "end": end, "start_parts": sp, "end_parts": ep, "dates_imputed": bool(s_imp or e_imp),
            "deaths": g("deaths"), "affected": g("affected"),
            "collection_status": (str(_cell(row, cols, "collection_status") or "").strip() or None),
            "coding_status": (str(_cell(row, cols, "coding_status") or "").strip() or None),
            "row": row,
        }

    # ---- windows ----
    def window(self, ev, kind="response") -> Tuple[Optional[datetime.date], Optional[datetime.date]]:
        """(first day, last day) of the event's response or reconstruction window."""
        s = self.settings
        if not ev.get("start"):
            return None, None
        after = s.days_after_response if kind == "response" else s.days_after_reconstruction
        return (ev["start"] - datetime.timedelta(days=s.days_before),
                (ev["end"] or ev["start"]) + datetime.timedelta(days=after))

    def date_check(self, ev, d: Optional[datetime.date]) -> str:
        """Where a document date falls relative to the event."""
        if d is None:
            return "no date"
        a, b = self.window(ev, "response")
        if a is None:
            return "event has no date"
        if d < a:
            return "before event"
        if d <= b:
            return "in response window"
        _, c = self.window(ev, "reconstruction")
        return "in reconstruction window" if d <= c else "after reconstruction window"

    def describe(self, ev) -> str:
        sp, ep = ev["start_parts"], ev["end_parts"]
        f = lambda p: "/".join(str(x) for x in (p[1], p[2], p[0]) if x is not None)
        name = f" '{ev['event_name']}'" if ev.get("event_name") else ""
        return f"{ev['disno']} {ev.get('type') or '?'}{name} {f(sp)}–{f(ep)}"


# ═════════════════════════════════════════════════════════════════════════════
# 5. IDs (section 7.3)
# ═════════════════════════════════════════════════════════════════════════════
#   source_id    Jun2018Flood.docx:p41:q2   file key, page of the citation PDF, quote number on that page
#   document_id  Jun2018Flood.docx:a23      article (a) or report (r), numbered in file order
#   search_id    S04, check_id K12          numbered per event
# File keys are the file name; if two corpus files share a name, the parent folder is added
# ("1988 June Flood/OCHA Reports.docx"). Colons cannot appear in file names, so they separate the parts.

DOC_KIND_LETTER = {"article": "a", "report": "r", "pointer": "r", "disaster_description": "r", "document": "r"}


def make_file_keys(paths: Iterable[str]) -> Dict[str, str]:
    """path -> file key, unique within the corpus (case-insensitive)."""
    paths = list(dict.fromkeys(paths))
    keys = {p: base_name(p) for p in paths}
    for depth in (1, 2, 3):
        groups: Dict[str, List[str]] = {}
        for p, k in keys.items():
            groups.setdefault(k.lower(), []).append(p)
        clashes = [ps for ps in groups.values() if len(ps) > 1]
        if not clashes:
            break
        for ps in clashes:
            for p in ps:
                parts = p.replace("\\", "/").rstrip("/").split("/")
                keys[p] = "/".join(parts[-(depth + 1):])
    return keys


def document_id(file_key: str, kind: str, n: int) -> str:
    return f"{file_key}:{DOC_KIND_LETTER.get(kind, 'r')}{n}"


def make_source_id(file_key: str, page: int, q: int) -> str:
    return f"{file_key}:p{int(page)}:q{int(q)}"


def parse_source_id(sid: str) -> Tuple[str, int, int]:
    """'Jun2018Flood.docx:p41:q2' -> ('Jun2018Flood.docx', 41, 2)."""
    m = re.fullmatch(r"(?P<f>.+):p(?P<p>\d+):q(?P<q>\d+)", sid)
    if not m:
        raise ValueError(f"not a source_id: {sid!r}")
    return m.group("f"), int(m.group("p")), int(m.group("q"))


def parse_document_id(did: str) -> Tuple[str, str, int]:
    """'OCHA Reports.docx:r14' -> ('OCHA Reports.docx', 'r', 14)."""
    m = re.fullmatch(r"(?P<f>.+):(?P<k>[ar])(?P<n>\d+)", did)
    if not m:
        raise ValueError(f"not a document_id: {did!r}")
    return m.group("f"), m.group("k"), int(m.group("n"))


def search_id(n: int) -> str:
    return f"S{n:02d}"


def check_id(n: int) -> str:
    return f"K{n:02d}"


# ═════════════════════════════════════════════════════════════════════════════
# 6. Quote check (code, not the LLM): does the quote appear on the cited page?
# ═════════════════════════════════════════════════════════════════════════════

_ELLIPSIS = re.compile(r"\s*(?:\[\s*(?:\.\s*){3}\]|\.\s*\.\s*\.|…)\s*")


def norm_for_match(s: str) -> str:
    """Tolerant of spacing, case, quotes, dashes, punctuation and words hyphenated across lines."""
    s = unicodedata.normalize("NFKC", str(s)).translate(_FOLD)
    s = re.sub("[­​‌‍⁠﻿]", "", s)     # soft hyphens, zero-width
    s = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", s)                     # hyphenation at a line break
    s = s.casefold()
    return re.sub(r"[\W_]+", " ", s).strip()


def quote_parts(quote: str) -> List[str]:
    """A quote with '...' is checked as its parts, in order."""
    return [p for p in (norm_for_match(x) for x in _ELLIPSIS.split(str(quote))) if p]


def find_quote(quote: str, text: str) -> Optional[int]:
    """Position of the quote's first part in the normalised text (None if not found, parts in order)."""
    parts, t = quote_parts(quote), norm_for_match(text)
    if not parts:
        return None
    pos, first = 0, None
    for p in parts:
        i = t.find(p, pos)
        if i < 0:
            return None
        first = i if first is None else first
        pos = i + len(p)
    return first


def check_quote(quote: str, page: int, page_texts: Dict[int, str]) -> dict:
    """Check a quote against its cited page; also tries 'runs on to the next page' and the other pages of
    the same document. page_texts = {page: text of this document on that page}.
    -> {"quote_on_page": bool|None, "page": page where found, "how": ..., "position": ...}"""
    if not page_texts:
        return {"quote_on_page": None, "page": page, "how": "no page text available", "position": None}
    if page in page_texts:
        pos = find_quote(quote, page_texts[page])
        if pos is not None:
            return {"quote_on_page": True, "page": page, "how": "on cited page", "position": pos}
        if page + 1 in page_texts:
            both = page_texts[page] + "\n" + page_texts[page + 1]
            pos = find_quote(quote, both)
            if pos is not None and pos < len(norm_for_match(page_texts[page])):
                return {"quote_on_page": True, "page": page, "how": f"starts on page {page}, runs on to {page + 1}",
                        "position": pos}
    for p in sorted(page_texts):
        if p == page:
            continue
        pos = find_quote(quote, page_texts[p])
        if pos is not None:
            return {"quote_on_page": True, "page": p, "how": f"found on page {p}, not the cited page {page}",
                    "position": pos}
    return {"quote_on_page": False, "page": page, "how": "not found in this document", "position": None}


# ═════════════════════════════════════════════════════════════════════════════
# 7. Records (section 7): run folder, append-only JSON record files
# ═════════════════════════════════════════════════════════════════════════════
# <run name>/run_settings.json
#           /_country/00_corpus_map.json, 00_event_assignment.json, ...
#           /<Dis No>/0_timeline.json 1_files.json 2_evidence.json 2_searches.json 3_decisions.json
#                     4_checks.json 5_review.json review_workbook.xlsx codesheet_<Dis No>.json

class AppendOnlyError(RuntimeError):
    pass


def _append_only_ok(old, new, mutable: set, path="") -> Optional[str]:
    """None if `new` only adds to `old`; otherwise a description of the first change.
    Rules: dict keys are never removed; lists only grow at the end; a null may be filled in;
    any other value may change only if its key is listed in `mutable`."""
    if old is None:
        return None
    if isinstance(old, dict):
        if not isinstance(new, dict):
            return f"{path}: was an object"
        for k, v in old.items():
            if k not in new:
                return f"{path}/{k}: removed"
            if k in mutable:
                continue
            why = _append_only_ok(v, new[k], mutable, f"{path}/{k}")
            if why:
                return why
        return None
    if isinstance(old, list):
        if not isinstance(new, list) or len(new) < len(old):
            return f"{path}: list shortened"
        for i, v in enumerate(old):
            why = _append_only_ok(v, new[i], mutable, f"{path}[{i}]")
            if why:
                return why
        return None
    return None if old == new else f"{path}: {old!r} -> {new!r}"


class RecordFile:
    """One record file: a JSON list of entries, append-only.

    Entries can be added; lists inside entries can grow; empty (null) fields can be filled in; only the
    fields named in `mutable` may change value (e.g. an evidence item's current 'status', whose changes
    are themselves logged in 'status_history'). flush() refuses to write anything else."""

    def __init__(self, storage, path: str, mutable: Iterable[str] = ()):
        self.storage, self.path, self.mutable = storage, path, set(mutable)
        self.entries: List[dict] = read_json(storage, path, default=[]) or []
        self._saved = copy.deepcopy(self.entries)
        self.dirty = False

    def append(self, entry: dict) -> dict:
        self.entries.append(entry)
        self.dirty = True
        return entry

    def touch(self):
        self.dirty = True

    def flush(self):
        if not self.dirty:
            return
        why = _append_only_ok(self._saved, self.entries, self.mutable)
        if why:
            raise AppendOnlyError(f"{base_name(self.path)}: records are append-only ({why})")
        write_json(self.storage, self.path, self.entries)
        self._saved = copy.deepcopy(self.entries)
        self.dirty = False


class RunRecords:
    """A run = one full pass with fixed settings. Separate runs get separate folders."""

    def __init__(self, storage, settings: Settings, allow_settings_change=False, extra: Optional[dict] = None):
        """extra: further settings recorded with the run (e.g. the AI-coding settings under "coding")."""
        self.storage, self.settings = storage, settings
        self.folder = settings.run_folder()
        self.name = settings.resolved_run_name()
        self.country_folder = storage.join(self.folder, "_country")
        path = storage.join(self.folder, "run_settings.json")
        record = {"run_name": self.name, "created": utc_now(), "ran_by": settings.ran_by or _whoami(),
                  "code": code_fingerprint(), "settings": settings.for_record(), **(extra or {})}
        old = read_json(storage, path)
        if old is None:
            write_json(storage, path, record)
            self.created = True
        else:
            self.created = False
            changed = _settings_diff(old.get("settings") or {}, record["settings"])
            for k, v in (extra or {}).items():
                if isinstance(v, dict):
                    changed += [f"{k}.{x}" for x in _settings_diff(old.get(k) or {}, v)]
            if changed and not allow_settings_change:
                raise ValueError(f"run {self.name!r} already exists with different settings {changed[:6]} — "
                                 f"use a new run_name (a run is one pass with fixed settings)")
            if changed or old.get("code") != record["code"]:
                hist = old.get("changes") or []
                hist.append({"at": utc_now(), "settings_changed": changed, "code": record["code"]})
                old["changes"] = hist
                write_json(storage, path, old)
        self.settings_record = read_json(storage, path)
        self._events: Dict[str, "EventRecords"] = {}

    def country_path(self, name: str) -> str:
        return self.storage.join(self.country_folder, name)

    def event(self, disno: str, page_texts: Optional[Callable[[str], Dict[int, str]]] = None,
              doc_info: Optional[Callable[[str], dict]] = None) -> "EventRecords":
        if disno not in self._events:
            self._events[disno] = EventRecords(self, disno, page_texts, doc_info)
        return self._events[disno]


def _whoami():
    try:
        return getpass.getuser()
    except Exception:
        return ""


def _settings_diff(a: dict, b: dict) -> List[str]:
    keys = set(a) | set(b)
    return sorted(k for k in keys if k not in ("ran_by",) and a.get(k) != b.get(k))


class EventRecords:
    """All records of one event in one run. Every entry is tagged with its round; nothing is overwritten.

    page_texts(document_id) -> {page: text of that document on that page}  (from the prepared corpus)
    doc_info(document_id)   -> the document's entry in 00_corpus_map.json   (for source_location)"""

    FILES = {"timeline": ("0_timeline.json", {"ended_because"}),
             "files": ("1_files.json", {"status"}),
             "evidence": ("2_evidence.json", {"status"}),
             "searches": ("2_searches.json", set()),
             "decisions": ("3_decisions.json", {"final", "status", "route", "signals"}),
             "checks": ("4_checks.json", {"verdict", "outcome"}),
             "review": ("5_review.json", set()),
             "calls": ("9_llm_calls.json", set())}

    def __init__(self, run: RunRecords, disno: str, page_texts=None, doc_info=None):
        self.run, self.disno = run, disno
        self.storage = run.storage
        self.folder = run.storage.join(run.folder, disno)
        self.page_texts = page_texts
        self.doc_info = doc_info
        self.r = {k: RecordFile(self.storage, self.storage.join(self.folder, fn), mutable)
                  for k, (fn, mutable) in self.FILES.items()}
        self._evidence_index()

    # ── flush ──
    def flush(self):
        for rf in self.r.values():
            rf.flush()

    # ── 0_timeline.json: one entry per round ──
    def current_round(self) -> int:
        return max([e["round"] for e in self.r["timeline"].entries] or [0])

    def start_round(self, stage: str, questions: Optional[List[dict]] = None) -> int:
        """Rounds count up in time order across the whole event. questions = [{variable, why_reopened}]."""
        rnd = self.current_round() + 1
        self.r["timeline"].append({"round": rnd, "stage": stage, "started": utc_now(), "finished": None,
                                   "questions_worked_on": list(questions or []), "searches_run": [],
                                   "new_evidence": [], "values_changed": [], "ended_because": None})
        return rnd

    def _round_entry(self, rnd: int) -> dict:
        for e in self.r["timeline"].entries:
            if e["round"] == rnd:
                return e
        raise KeyError(f"round {rnd} was not started")

    def note_round(self, rnd: int, searches=(), new_evidence=(), values_changed=(), questions=()):
        e = self._round_entry(rnd)
        e["searches_run"] += [s for s in searches if s not in e["searches_run"]]
        e["new_evidence"] += [s for s in new_evidence if s not in e["new_evidence"]]
        e["values_changed"] += list(values_changed)
        e["questions_worked_on"] += list(questions)
        self.r["timeline"].touch()

    def finish_round(self, rnd: int, ended_because: str):
        e = self._round_entry(rnd)
        if e["finished"] is None:
            e["finished"] = utc_now()
        e["ended_because"] = ended_because
        self.r["timeline"].touch()

    # ── 1_files.json: one entry per document assigned to the event ──
    def add_file_entry(self, entry: dict) -> dict:
        return self.r["files"].append(entry)

    # ── 2_evidence.json: the only place quotes and locations are stored ──
    def _evidence_index(self):
        self._by_sid = {e["source_id"]: e for e in self.r["evidence"].entries}
        self._next_q: Dict[Tuple[str, int], int] = {}
        for e in self.r["evidence"].entries:
            f, p, q = parse_source_id(e["source_id"])
            self._next_q[(f, p)] = max(self._next_q.get((f, p), 0), q)

    def _same_passage(self, file_key, page, quote) -> Optional[dict]:
        nq = norm_for_match(quote)
        if not nq:
            return None
        for e in self.r["evidence"].entries:
            f, p, _ = parse_source_id(e["source_id"])
            if f == file_key and p == page:
                ne = norm_for_match(e["quote"])
                if nq == ne or nq in ne or ne in nq:
                    return e
        return None

    def add_evidence(self, items: List[dict], rnd: int, found_by: str, search_id: Optional[str] = None) -> List[dict]:
        """Record quotes found by an agent. Code assigns the numbers.

        Each item: {document_id, page, quote, quote_en?, variable, says, detail?, about_this_event?, note?}.
        The quote is checked against the page first (and moved to the page it is really on, if it is on another
        page of the same document). Quotes from the same page are numbered in the order they appear on the
        page. A passage already recorded on that page (same text, or one quote containing the other) keeps its
        existing source_id; the new reading is added to that entry.
        -> one result per item: {source_id, new (bool), quote_on_page, how}"""
        prepared = []
        for i, it in enumerate(items):
            did = it["document_id"]
            fkey = parse_document_id(did)[0]
            texts = self.page_texts(did) if self.page_texts else {}
            chk = check_quote(it["quote"], int(it["page"]), texts)
            prepared.append((i, it, fkey, chk))
        # order: page, then position on the page (unknown positions keep their given order, at the end)
        order = sorted(prepared, key=lambda x: (x[2], x[3]["page"],
                                                x[3]["position"] if x[3]["position"] is not None else 10 ** 9, x[0]))
        results: Dict[int, dict] = {}
        for i, it, fkey, chk in order:
            page = chk["page"]
            reading = {"round": rnd, "found_by": found_by, "search_id": search_id,
                       "variable": it.get("variable"), "says": it.get("says"), "detail": it.get("detail"),
                       "about_this_event": it.get("about_this_event"), "note": it.get("note")}
            old = self._same_passage(fkey, page, it["quote"])
            if old is not None:
                old["readings"].append(reading)
                if len(norm_for_match(it["quote"])) > len(norm_for_match(old["quote"])):
                    reading["longer_quote_seen"] = it["quote"]
                self.r["evidence"].touch()
                results[i] = {"source_id": old["source_id"], "new": False,
                              "quote_on_page": old["quote_on_page"], "how": "already recorded"}
                continue
            q = self._next_q.get((fkey, page), 0) + 1
            self._next_q[(fkey, page)] = q
            sid = make_source_id(fkey, page, q)
            info = self.doc_info(it["document_id"]) if self.doc_info else {}
            entry = {
                "source_id": sid, "document_id": it["document_id"],
                "source_location": source_location(info, page),
                "quote": it["quote"], "quote_en": it.get("quote_en"),
                "variable": it.get("variable"), "says": it.get("says"), "detail": it.get("detail"),
                "about_this_event": it.get("about_this_event"),
                "round": rnd, "found_by": found_by, "search_id": search_id,
                "quote_on_page": chk["quote_on_page"], "quote_check": chk["how"],
                "page_cited": int(it["page"]), "status": "active" if chk["quote_on_page"] is not False else "unverified",
                "status_history": [], "readings": [reading],
            }
            self.r["evidence"].append(entry)
            self._by_sid[sid] = entry
            results[i] = {"source_id": sid, "new": True, "quote_on_page": chk["quote_on_page"], "how": chk["how"]}
        return [results[i] for i in range(len(items))]

    def evidence(self, source_id: str) -> dict:
        return self._by_sid[source_id]

    def set_evidence_status(self, source_id: str, status: str, rnd: int, why: str, by: str):
        """e.g. 'irrelevant' (not about this event). The entry is marked, never removed; its ID stays."""
        e = self._by_sid[source_id]
        e["status_history"].append({"round": rnd, "from": e["status"], "to": status, "why": why, "by": by,
                                    "at": utc_now()})
        e["status"] = status
        self.r["evidence"].touch()

    # ── 2_searches.json ──
    def add_search(self, rnd: int, by: str, for_variable, query: str, searched: str,
                   returned: List[dict], evidence_added=(), already_known=(), note=None) -> str:
        sid = search_id(len(self.r["searches"].entries) + 1)
        self.r["searches"].append({"search_id": sid, "round": rnd, "by": by, "for": for_variable, "query": query,
                                   "searched": searched, "returned": returned,
                                   "evidence_added": list(evidence_added), "already_known": list(already_known),
                                   "note": note, "at": utc_now()})
        return sid

    def search_results_seen(self, sid: str, evidence_added=(), already_known=()):
        for s in self.r["searches"].entries:
            if s["search_id"] == sid:
                s["evidence_added"] += [x for x in evidence_added if x not in s["evidence_added"]]
                s["already_known"] += [x for x in already_known if x not in s["already_known"]]
                self.r["searches"].touch()
                return
        raise KeyError(sid)

    # ── 3_decisions.json: each question's value history by round ──
    def decision(self, variable: str) -> Optional[dict]:
        return next((d for d in self.r["decisions"].entries if d["variable"] == variable), None)

    def record_decision(self, variable: str, question: str, rnd: int, value, why: str,
                        evidence_used: List[dict], evidence_not_used: List[dict] = (), trigger=None) -> dict:
        """Adds a round to the question's history. evidence_used = [{source_id, how_it_supports}],
        evidence_not_used = [{source_id, why_not}]. Whether a change is allowed is the loop controller's call
        (step 5); this only records."""
        d = self.decision(variable)
        if d is None:
            d = self.r["decisions"].append({"variable": variable, "question": question, "history": [],
                                            "final": None, "status": None, "route": None, "signals": None})
        d["history"].append({"round": rnd, "value": value, "trigger": trigger, "why": why,
                             "evidence_used": list(evidence_used), "evidence_not_used": list(evidence_not_used),
                             "at": utc_now()})
        self.r["decisions"].touch()
        return d

    def set_final(self, variable: str, final, status: str, route: str, signals: dict):
        d = self.decision(variable)
        d.update({"final": final, "status": status, "route": route, "signals": signals})
        self.r["decisions"].touch()

    # ── 4_checks.json ──
    def add_check(self, rnd: int, by: str, variable: str, type_: str, read=(), own_searches=(),
                  verdict=None, challenge=None, response=None, outcome=None) -> str:
        cid = check_id(len(self.r["checks"].entries) + 1)
        self.r["checks"].append({"check_id": cid, "round": rnd, "by": by, "variable": variable, "type": type_,
                                 "read": list(read), "own_searches": list(own_searches), "verdict": verdict,
                                 "challenge": challenge, "response": response, "outcome": outcome,
                                 "at": utc_now()})
        return cid

    # ── 5_review.json ──
    def add_review(self, entry: dict):
        entry = {"at": utc_now(), **entry}
        self.r["review"].append(entry)


def source_location(doc: Optional[dict], page: int) -> dict:
    """What a reader needs to find a quote: path, page of the citation PDF, article/report number, headline..."""
    doc = doc or {}
    return {"path": doc.get("path"), "citation_pdf": doc.get("citation_pdf"), "page": page,
            "page_of": doc.get("page_of") or "PDF copy",
            "article": doc.get("number") if doc.get("kind") == "article" else None,
            "report": doc.get("number") if doc.get("kind") != "article" else None,
            "headline": doc.get("title"), "outlet": doc.get("source"), "date": doc.get("date"),
            "url": doc.get("reliefweb_url")}
