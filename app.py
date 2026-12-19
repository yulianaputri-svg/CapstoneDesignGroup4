"""SwiftStat — single-file build (app + statistics core).

Deploy: put this app.py and requirements.txt in a GitHub repo, then create the app on
share.streamlit.io with main file app.py. Run locally: streamlit run app.py
Core build: dd7cfc96da58
"""
from __future__ import annotations

import sys as _sys
import types as _types

_SWIFTSTAT_SOURCES = {
    "config": r'''"""Central configuration: every number used by SwiftStat lives here with its basis.

Values marked STATUS = "pending" are proposed targets that have NOT yet been
confirmed by the named pilot / reviewer. They are used by the prototype, but the
report must keep them in the "pending" state until the evidence exists.
"""

APP_NAME = "SwiftStat"
APP_VERSION = "0.6.3"

# ---------------------------------------------------------------- envelope (D-04)
MAX_FILE_MB = 5
MIN_ROWS, MAX_ROWS = 10, 10_000
MIN_COLS, MAX_COLS = 2, 50
HEADER_SEARCH_ROWS = 10

# ---------------------------------------------------------------- session (D-10)
SESSION_IDLE_MINUTES = 30

# ---------------------------------------------------------------- statistics
ALPHA_CHOICES = (0.01, 0.05, 0.10)
DEFAULT_ALPHA = 0.05

# Normality decision (revised rule R-N1, replaces "n >= 30 -> treated as met").
# These thresholds are a design proposal awaiting statistics-reviewer approval (U-05).
ROBUST_MIN_N_PER_GROUP = 30          # minimum n for relying on robustness of mean tests
ROBUST_MAX_ABS_SKEW = 1.0            # |skewness| limit for "mild" departure
ROBUST_MAX_ABS_EXCESS_KURT = 3.0     # |excess kurtosis| limit for "mild" departure
ROBUST_MAX_OUTLIER_SHARE = 0.05      # share of Tukey outliers allowed
NORMALITY_THRESHOLD_STATUS = "pending (U-05 statistics reviewer)"

SW_MIN_N, SW_MAX_N = 3, 5000         # Shapiro-Wilk valid range (SciPy / R)
TIES_SHARE_FOR_KENDALL = 0.50        # 1 - distinct/n above this -> "many ties" -> Kendall tau-b (pending U-05)
KENDALL_SMALL_N = 30

MIN_PAIRS_CORRELATION = 5
MIN_N_PER_GROUP = 3
MAX_GROUPS = 10
MIN_N_ASSOCIATION = 20
MIN_N_PER_PREDICTOR_WARN = 10
MAX_PREDICTORS = 10
VIF_WARN = 5.0

BOOTSTRAP_RESAMPLES = 5000
BOOTSTRAP_SEED = 20261114

# ---------------------------------------------------------------- type rules (Table 4.9)
NUMERIC_PARSE_SHARE = 0.95
ORDINAL_MIN_LEVELS, ORDINAL_MAX_LEVELS = 3, 7
CATEGORICAL_MAX_LEVELS = 20

# ---------------------------------------------------------------- quality rules (Table 4.10)
MISSING_TOKENS = {"", "na", "n/a", "null", "-", "?", "nan", "none"}
TYPO_MIN_LEN = 4
TYPO_MAX_SHARE = 0.05   # refinement after early check: only RARE labels (<= 5% of values, <= 1/5 of the target) are typo candidates
OUTLIER_MIN_N = 10

# ---------------------------------------------------------------- performance targets (NFR-05)
# Proposed limits; confirmed only by benchmark U-06 on the deployed host.
PERF_TARGETS_S = {"load_and_quality": 15.0, "analysis": 10.0, "report": 20.0}
PERF_TARGET_STATUS = "pending (U-06 benchmark on deployed host)"
''',
    "i18n": r'''"""Language helpers for the statistics core.

Core narrative text (decision paths, data-quality messages, envelope errors) is written in
English and Indonesian; Malay uses the Indonesian text; other languages fall back to English.
Result explanations (explain.py) are fully translated into every UI language.
"""
from __future__ import annotations

LANGS = {
    "en": "English",
    "id": "Bahasa Indonesia",
    "ms": "Bahasa Melayu",
    "zh": "中文 (简体)",
    "ja": "日本語",
    "es": "Español",
}


def L(lang: str, en: str, id_: str) -> str:
    """Pick the English or Indonesian variant of a core message."""
    return id_ if lang in ("id", "ms") else en
''',
    "io": r'''"""F1 - Accept and validate input (FR-01, FR-12, NFR-03).

Everything is read from bytes in memory; nothing is written to disk (NFR-04).
All cells are kept as text; typing happens in types.py after user confirmation.
"""
from __future__ import annotations

import io
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

from . import config as C
from .i18n import L


class EnvelopeError(Exception):
    """Raised when a file is outside the supported envelope (FR-12)."""

    def __init__(self, reason: str, next_step: str):
        super().__init__(reason)
        self.reason = reason
        self.next_step = next_step


@dataclass
class LoadInfo:
    file_name: str
    file_type: str
    size_kb: float
    delimiter: str | None = None
    sheet: str | None = None
    sheets: list = field(default_factory=list)
    header_row: int = 1
    renamed_columns: list = field(default_factory=list)
    n_rows: int = 0
    n_cols: int = 0


def _check_size(data: bytes, lang: str):
    mb = len(data) / (1024 * 1024)
    if mb > C.MAX_FILE_MB:
        raise EnvelopeError(
            L(lang, f"The file is {mb:.1f} MB; SwiftStat accepts files up to {C.MAX_FILE_MB} MB.",
              f"Ukuran file {mb:.1f} MB; SwiftStat menerima file maksimal {C.MAX_FILE_MB} MB."),
            L(lang, "Remove unused columns or rows, or split the file, and upload again.",
              "Hapus kolom/baris yang tidak dipakai atau pecah file-nya, lalu upload lagi."))
    if len(data) == 0:
        raise EnvelopeError(L(lang, "The file is empty.", "File kosong."),
                            L(lang, "Check that you exported the right file.", "Pastikan file yang diekspor sudah benar."))


def sniff_delimiter(text: str) -> str:
    """Comma or semicolon, decided on the first 20 lines outside quotes."""
    counts = {",": 0, ";": 0}
    for line in text.splitlines()[:20]:
        in_q = False
        for ch in line:
            if ch == '"':
                in_q = not in_q
            elif not in_q and ch in counts:
                counts[ch] += 1
    return ";" if counts[";"] > counts[","] else ","


def _xlsx_error(lang):
    return EnvelopeError(
        L(lang, "The Excel file could not be opened (it may be password-protected or damaged).",
          "File Excel tidak bisa dibuka (mungkin dikunci password atau rusak)."),
        L(lang, "Remove the password or re-save the file as .xlsx, then upload again.",
          "Hapus password atau simpan ulang sebagai .xlsx, lalu upload lagi."))


def list_sheets(data: bytes, lang: str = "en") -> list[str]:
    from openpyxl import load_workbook
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception as exc:
        raise _xlsx_error(lang) from exc
    names = list(wb.sheetnames)
    wb.close()
    return names


def _read_raw(data: bytes, name: str, sheet: str | None, delimiter: str | None, lang: str):
    lower = name.lower()
    if lower.endswith(".csv"):
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            try:
                text = data.decode("cp1252")
            except UnicodeDecodeError as exc:
                raise EnvelopeError(
                    L(lang, "The CSV file is not UTF-8 encoded.", "File CSV tidak ber-encoding UTF-8."),
                    L(lang, "In Excel choose File > Save As > 'CSV UTF-8 (Comma delimited)' and upload again.",
                      "Di Excel pilih File > Save As > 'CSV UTF-8 (Comma delimited)', lalu upload lagi.")) from exc
        delim = delimiter or sniff_delimiter(text)
        try:
            raw = pd.read_csv(io.StringIO(text), sep=delim, header=None, dtype=str, keep_default_na=False,
                              quotechar='"', skip_blank_lines=True, engine="python")
        except Exception as exc:
            raise EnvelopeError(
                L(lang, "The CSV file could not be parsed (inconsistent number of fields per row).",
                  "File CSV tidak bisa dibaca (jumlah kolom per baris tidak konsisten)."),
                L(lang, "Check for stray delimiters or unclosed quotes, or try the other delimiter.",
                  "Cek pemisah atau tanda kutip yang tidak tertutup, atau coba pemisah yang lain.")) from exc
        return raw, "csv", delim, None
    if lower.endswith(".xlsx"):
        from openpyxl import load_workbook
        try:
            wb = load_workbook(io.BytesIO(data), read_only=False, data_only=True)
        except Exception as exc:
            raise _xlsx_error(lang) from exc
        ws = wb[sheet] if sheet else wb.worksheets[0]
        merged = list(ws.merged_cells.ranges)
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        raw = pd.DataFrame(rows).astype(object)
        raw = raw.map(lambda v: "" if v is None or (isinstance(v, float) and np.isnan(v))
                      else (v.isoformat() if hasattr(v, "isoformat") else str(v)))
        raw = raw.loc[~(raw == "").all(axis=1), ~(raw == "").all(axis=0)].reset_index(drop=True)
        raw.columns = range(raw.shape[1])
        return raw, "xlsx", None, (ws.title, merged)
    if lower.endswith((".xls", ".ods", ".json", ".txt", ".tsv", ".sav")):
        raise EnvelopeError(
            L(lang, f"'{name.rsplit('.', 1)[-1]}' files are not supported in this version.",
              f"File '{name.rsplit('.', 1)[-1]}' belum didukung di versi ini."),
            L(lang, "Save the file as .xlsx or as 'CSV UTF-8' and upload again.",
              "Simpan file sebagai .xlsx atau 'CSV UTF-8', lalu upload lagi."))
    raise EnvelopeError(L(lang, "Unknown file type.", "Jenis file tidak dikenal."),
                        L(lang, "Upload a .csv or .xlsx file.", "Upload file .csv atau .xlsx."))


def _looks_number(v: str) -> bool:
    try:
        float(str(v).replace(",", "."))
        return True
    except ValueError:
        return False


def guess_header_row(raw: pd.DataFrame) -> int:
    """0-based index of the first row in rows 1-10 whose cells are all filled and mostly text."""
    for i in range(min(C.HEADER_SEARCH_ROWS, len(raw))):
        row = raw.iloc[i].astype(str).str.strip()
        if (row != "").all() and sum(not _looks_number(v) for v in row) >= 0.8 * len(row):
            return i
    return 0


def _clean_names(names):
    out, renamed, seen = [], [], set()
    for i, n in enumerate(names):
        n0 = str(n).strip()
        n1 = n0 if n0 else f"Column_{i + 1}"
        base, k = n1, 2
        while n1 in seen:
            n1 = f"{base}_{k}"
            k += 1
        seen.add(n1)
        if n1 != n0:
            renamed.append((n0 or "(blank)", n1))
        out.append(n1)
    return out, renamed


def load_dataset(data: bytes, name: str, sheet: str | None = None, header_row: int | None = None,
                 delimiter: str | None = None, lang: str = "en"):
    """Return (df_text, LoadInfo). Raises EnvelopeError with reason + next step."""
    _check_size(data, lang)
    raw, ftype, delim, xl = _read_raw(data, name, sheet, delimiter, lang)
    if raw.empty:
        raise EnvelopeError(L(lang, "No data was found in the file.", "Tidak ada data di file ini."),
                            L(lang, "Check the selected sheet or file.", "Cek sheet atau file yang dipilih."))
    hdr = guess_header_row(raw) if header_row is None else header_row
    sheets = []
    if xl is not None:
        sheet_name, merged = xl
        sheets = [sheet_name]
        for rng in merged:
            if rng.min_row <= hdr + 1 <= rng.max_row:
                raise EnvelopeError(
                    L(lang, "The header row contains merged cells.", "Baris judul kolom berisi sel yang di-merge."),
                    L(lang, "Unmerge the header cells so each column has one name in one row, then upload again.",
                      "Unmerge sel judul agar tiap kolom punya satu nama dalam satu baris, lalu upload lagi."))
    names, renamed = _clean_names(raw.iloc[hdr].tolist())
    df = raw.iloc[hdr + 1:].copy()
    df.columns = names
    df = df.reset_index(drop=True).astype(str)
    df = df.loc[~(df.apply(lambda s: s.str.strip()) == "").all(axis=1)].reset_index(drop=True)
    n, k = df.shape
    if not (C.MIN_ROWS <= n <= C.MAX_ROWS):
        raise EnvelopeError(
            L(lang, f"The table has {n:,} data rows; SwiftStat supports {C.MIN_ROWS}–{C.MAX_ROWS:,} rows.",
              f"Tabel berisi {n:,} baris data; SwiftStat mendukung {C.MIN_ROWS}–{C.MAX_ROWS:,} baris."),
            L(lang, "Use a sample or subset of the data, or check that the header row is correct.",
              "Gunakan sampel/sebagian data, atau cek apakah baris judul sudah benar."))
    if not (C.MIN_COLS <= k <= C.MAX_COLS):
        raise EnvelopeError(
            L(lang, f"The table has {k} columns; SwiftStat supports {C.MIN_COLS}–{C.MAX_COLS} columns.",
              f"Tabel berisi {k} kolom; SwiftStat mendukung {C.MIN_COLS}–{C.MAX_COLS} kolom."),
            L(lang, "Keep only the columns you need for the analysis and upload again.",
              "Simpan hanya kolom yang dibutuhkan untuk analisis, lalu upload lagi."))
    info = LoadInfo(file_name=name, file_type=ftype, size_kb=len(data) / 1024, delimiter=delim,
                    sheet=sheet or (sheets[0] if sheets else None), header_row=hdr + 1,
                    renamed_columns=renamed, n_rows=n, n_cols=k)
    return df, info


def is_missing_token(v) -> bool:
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return True
    return str(v).strip().lower() in C.MISSING_TOKENS
''',
    "types": r'''"""F2 - Classify variables (FR-02, Table 4.9) and build the typed analysis frame."""
from __future__ import annotations

import re

import numpy as np
import pandas as pd

from . import config as C
from .i18n import L
from .io import is_missing_token

TYPES = ["numeric", "ordinal", "categorical", "date", "identifier"]
TYPE_LABELS = {
    "numeric": "Numeric (scale)",
    "ordinal": "Ordinal (ranked, e.g. Likert)",
    "categorical": "Categorical (groups / labels)",
    "date": "Date",
    "identifier": "Identifier / free text (excluded)",
}

_NUM_RE = re.compile(r"^[+-]?(\d+([.,]\d*)?|[.,]\d+)([eE][+-]?\d+)?$")
_THOUSANDS_RE = re.compile(r"^[+-]?\d{1,3}([.,]\d{3})+([.,]\d+)?$")


def parse_number(v):
    """Parse '3.5', '3,5', '1.234,5', '1,234.5'. Returns float or None."""
    if is_missing_token(v):
        return None
    s = str(v).strip().replace(" ", "").replace(" ", "")
    if _THOUSANDS_RE.match(s) and ("," in s and "." in s):
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif _NUM_RE.match(s):
        s = s.replace(",", ".")
    else:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_number_series(s: pd.Series) -> pd.Series:
    return s.map(parse_number).astype(float)


def parse_date_series(s: pd.Series) -> pd.Series:
    vals = s.where(~s.map(is_missing_token), None)
    return pd.to_datetime(vals, errors="coerce", dayfirst=True, format="mixed")


def non_missing(s: pd.Series) -> pd.Series:
    return s[~s.map(is_missing_token)].astype(str).str.strip()


def classify_column(name: str, s: pd.Series, lang: str = "en") -> tuple[str, str]:
    """Return (type, human-readable reason) following Table 4.9."""
    vals = non_missing(s)
    n = len(vals)
    if n == 0:
        return "identifier", L(lang, "Column is empty after removing missing values; excluded.",
                               "Kolom kosong setelah nilai hilang dibuang; tidak dianalisis.")
    nums = vals.map(parse_number)
    share_num = nums.notna().mean()
    if share_num >= C.NUMERIC_PARSE_SHARE:
        good = nums.dropna()
        distinct = good.nunique()
        is_int = np.allclose(good, np.round(good))
        if is_int and distinct == n and n > C.CATEGORICAL_MAX_LEVELS and re.search(r"(^|_|\b)(id|no|nim|code)(\b|_|$)", name.lower()):
            return "identifier", L(lang, f"All {n} values are unique integers and the name looks like an ID.",
                                   f"Semua {n} nilai berupa bilangan bulat unik dan nama kolom seperti ID.")
        if is_int and C.ORDINAL_MIN_LEVELS <= distinct <= C.ORDINAL_MAX_LEVELS:
            return "ordinal", L(lang, f"{share_num:.0%} numeric; whole numbers with {distinct} distinct values "
                                      f"({C.ORDINAL_MIN_LEVELS}–{C.ORDINAL_MAX_LEVELS}) → typical Likert scale. Please confirm.",
                                f"{share_num:.0%} numerik; bilangan bulat dengan {distinct} nilai berbeda "
                                f"({C.ORDINAL_MIN_LEVELS}–{C.ORDINAL_MAX_LEVELS}) → khas skala Likert. Mohon konfirmasi.")
        if is_int and distinct == 2:
            return "categorical", L(lang, "Only two distinct codes (binary) → treated as two groups.",
                                    "Hanya dua kode berbeda (biner) → dianggap dua kelompok.")
        return "numeric", L(lang, f"{share_num:.0%} of values parse as numbers ({distinct} distinct values).",
                            f"{share_num:.0%} nilai terbaca sebagai angka ({distinct} nilai berbeda).")
    dates = parse_date_series(vals)
    share_date = dates.notna().mean()
    if share_date >= C.NUMERIC_PARSE_SHARE:
        return "date", L(lang, f"{share_date:.0%} of values parse as dates.", f"{share_date:.0%} nilai terbaca sebagai tanggal.")
    distinct = vals.str.strip().str.lower().nunique()
    if 2 <= distinct <= C.CATEGORICAL_MAX_LEVELS and distinct < n:
        return "categorical", L(lang, f"Text with {distinct} distinct labels (2–{C.CATEGORICAL_MAX_LEVELS}).",
                                f"Teks dengan {distinct} label berbeda (2–{C.CATEGORICAL_MAX_LEVELS}).")
    if distinct == 1:
        return "identifier", L(lang, "Only one distinct value (constant); excluded from analysis.",
                               "Hanya satu nilai (konstan); tidak dianalisis.")
    return "identifier", L(lang, f"{distinct} distinct text values (> {C.CATEGORICAL_MAX_LEVELS} or all unique) → free text / ID; excluded.",
                           f"{distinct} teks berbeda (> {C.CATEGORICAL_MAX_LEVELS} atau semua unik) → teks bebas / ID; tidak dianalisis.")


def classify_all(df: pd.DataFrame, lang: str = "en") -> pd.DataFrame:
    rows = []
    for col in df.columns:
        t, why = classify_column(col, df[col], lang)
        nm = df[col].map(is_missing_token).sum()
        example = ", ".join(non_missing(df[col]).unique()[:4].tolist())
        rows.append({"column": col, "suggested": t, "type": t, "reason": why,
                     "missing": int(nm), "examples": example})
    return pd.DataFrame(rows)


def ordinal_levels(s: pd.Series) -> list:
    nums = parse_number_series(s).dropna()
    if len(nums) and nums.notna().mean() > 0:
        return sorted(nums.unique().tolist())
    return sorted(non_missing(s).unique().tolist())


def build_typed(df: pd.DataFrame, types: dict) -> pd.DataFrame:
    """Typed analysis frame. Unparseable values become NaN (they are reported by quality.py first)."""
    out = {}
    for col in df.columns:
        t = types.get(col, "identifier")
        s = df[col]
        if t in ("numeric", "ordinal"):
            parsed = parse_number_series(s)
            if t == "ordinal" and parsed.notna().sum() == 0:
                # text ordinal: keep as ordered category of sorted labels
                cats = s.where(~s.map(is_missing_token)).str.strip()
                out[col] = cats
            else:
                out[col] = parsed
        elif t == "categorical":
            out[col] = s.where(~s.map(is_missing_token)).astype(object).map(
                lambda v: v.strip() if isinstance(v, str) else v)
        elif t == "date":
            out[col] = parse_date_series(s)
        else:
            out[col] = s
    return pd.DataFrame(out, index=df.index)
''',
    "quality": r'''"""F3 - Detect and resolve data-quality issues (FR-03a/b, FR-04a-c, Table 4.10).

Detection never changes data. A change happens only through apply_option() after the
user confirms one option per issue type per column (D-05); every change is logged (FR-04c).
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime

import numpy as np
import pandas as pd

from . import config as C
from .i18n import L
from .io import is_missing_token
from .types import non_missing, parse_number, parse_number_series

_TITLES = {
    "missing": ("Missing values", "Nilai hilang (missing)"),
    "duplicate": ("Duplicate rows", "Baris duplikat"),
    "type_mismatch": ("Type mismatch", "Tipe data tidak cocok"),
    "label_variant": ("Label variants (case / spaces)", "Variasi label (huruf besar/kecil, spasi)"),
    "typo": ("Possible label typo", "Kemungkinan salah ketik label"),
    "mixed_format": ("Mixed formats", "Format campuran"),
    "outlier": ("Outliers (Tukey fences)", "Outlier (pagar Tukey)"),
}
ISSUE_TITLES = {k: v[0] for k, v in _TITLES.items()}

_OPTIONS = {
    "missing": [("listwise", "Exclude from each analysis (listwise) and report n used",
                 "Abaikan di tiap analisis (listwise) dan laporkan n yang dipakai"),
                ("remove_rows", "Remove rows with a missing value in this column",
                 "Hapus baris yang kosong di kolom ini"),
                ("keep", "Keep as is", "Biarkan apa adanya")],
    "duplicate": [("keep_flag", "Keep and flag", "Simpan dan tandai"),
                  ("remove_dupes", "Remove duplicates (keep first)", "Hapus duplikat (simpan yang pertama)")],
    "type_mismatch": [("to_missing", "Treat non-parsing values as missing", "Anggap nilai yang tidak terbaca sebagai kosong"),
                      ("keep", "Keep as is (they will be excluded from numeric analysis)",
                       "Biarkan (nilai itu tidak ikut analisis numerik)")],
    "label_variant": [("merge", "Merge to the most frequent spelling", "Gabungkan ke ejaan yang paling sering"),
                      ("keep", "Keep separate", "Biarkan terpisah")],
    "typo": [("merge", "Merge into the suggested label", "Gabungkan ke label yang disarankan"),
             ("keep", "Keep separate", "Biarkan terpisah")],
    "mixed_format": [("normalise", "Convert to one format (decimal point)", "Ubah ke satu format (titik desimal)"),
                     ("to_missing", "Keep and mark mismatches as missing", "Tandai yang tidak sesuai sebagai kosong")],
    "outlier": [("flag", "Flag only (no change)", "Tandai saja (tanpa perubahan)"),
                ("exclude", "Exclude from analysis (set to missing)", "Keluarkan dari analisis (jadi kosong)"),
                ("keep", "Keep", "Biarkan")],
}
OPTIONS = {k: [(c, en) for c, en, _ in v] for k, v in _OPTIONS.items()}


def title(kind: str, lang: str = "en") -> str:
    en, id_ = _TITLES[kind]
    return L(lang, en, id_)


def options(kind: str, lang: str = "en") -> list:
    return [(c, L(lang, en, id_)) for c, en, id_ in _OPTIONS[kind]]


@dataclass
class Issue:
    key: str
    kind: str
    column: str
    rows: list
    detail: str
    mapping: dict = field(default_factory=dict)   # for merges: old label -> new label

    @property
    def count(self):
        return len(self.rows)


def levenshtein(a: str, b: str) -> int:
    """Optimal-string-alignment distance: insert, delete, substitute, or swap two adjacent letters = 1 edit.
    (v0.5.1: adjacent transpositions such as 'Pyhton' -> 'Python' now count as one edit; finding TC-04.)"""
    if a == b:
        return 0
    if abs(len(a) - len(b)) > 1:
        return 2
    la, lb = len(a), len(b)
    d = [[0] * (lb + 1) for _ in range(la + 1)]
    for i in range(la + 1):
        d[i][0] = i
    for j in range(lb + 1):
        d[0][j] = j
    for i in range(1, la + 1):
        for j in range(1, lb + 1):
            cost = a[i - 1] != b[j - 1]
            d[i][j] = min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + cost)
            if i > 1 and j > 1 and a[i - 1] == b[j - 2] and a[i - 2] == b[j - 1]:
                d[i][j] = min(d[i][j], d[i - 2][j - 2] + 1)
    return d[la][lb]


def _digit_only_diff(a: str, b: str) -> bool:
    """'Batch 2023' vs 'Batch 2025' differ only in digits: different codes, not a typo."""
    if len(a) != len(b):
        return False
    diffs = [(x, y) for x, y in zip(a, b) if x != y]
    return bool(diffs) and all(x.isdigit() and y.isdigit() for x, y in diffs)


def _date_pattern(v: str) -> str:
    return re.sub(r"\d", "d", v.strip())


def detect(df: pd.DataFrame, types: dict, lang: str = "en") -> list[Issue]:
    issues: list[Issue] = []
    # duplicates (whole row)
    dup = df.duplicated(keep="first")
    if dup.any():
        rows = df.index[dup].tolist()
        issues.append(Issue("duplicate|*", "duplicate", "(all columns)", rows,
                            L(lang, f"{len(rows)} row(s) identical to an earlier row.", f"{len(rows)} baris sama persis dengan baris sebelumnya.")))
    for col in df.columns:
        t = types.get(col, "identifier")
        if t == "identifier":
            continue
        s = df[col]
        miss = s.map(is_missing_token)
        if miss.any():
            issues.append(Issue(f"missing|{col}", "missing", col, df.index[miss].tolist(),
                                L(lang, f"{int(miss.sum())} empty or NA-like cell(s).", f"{int(miss.sum())} sel kosong atau berisi NA.")))
        vals = s[~miss].astype(str).str.strip()
        if t in ("numeric", "ordinal"):
            parsed = vals.map(parse_number)
            bad = parsed.isna()
            if t == "ordinal" and bad.all():
                pass  # text ordinal scale
            elif bad.any():
                ex = ", ".join(sorted(set(vals[bad].tolist()))[:4])
                issues.append(Issue(f"type_mismatch|{col}", "type_mismatch", col, vals.index[bad].tolist(),
                                    L(lang, f"{int(bad.sum())} value(s) do not parse as numbers (e.g. {ex}).", f"{int(bad.sum())} nilai tidak terbaca sebagai angka (mis. {ex}).")))
            good = vals[~bad]
            has_comma = good.str.contains(r"^\s*[+-]?\d+,\d+\s*$", regex=True)
            has_point = good.str.contains(r"^\s*[+-]?\d+\.\d+\s*$", regex=True)
            if has_comma.any() and has_point.any():
                minority = has_comma if has_comma.sum() <= has_point.sum() else has_point
                issues.append(Issue(f"mixed_format|{col}", "mixed_format", col, good.index[minority].tolist(),
                                    L(lang, "Both decimal comma and decimal point are used in this column.", "Kolom ini memakai koma dan titik desimal sekaligus.")))
            if t == "numeric":
                x = parse_number_series(s).dropna()
                if len(x) >= C.OUTLIER_MIN_N:
                    q1, q3 = np.quantile(x, [0.25, 0.75])  # Hyndman-Fan type 7
                    iqr = q3 - q1
                    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
                    out = x[(x < lo) | (x > hi)]
                    if len(out):
                        issues.append(Issue(f"outlier|{col}", "outlier", col, out.index.tolist(),
                                            L(lang, f"{len(out)} value(s) outside [{lo:.3g}, {hi:.3g}] (Q1 − 1.5·IQR, Q3 + 1.5·IQR).",
                                              f"{len(out)} nilai di luar [{lo:.3g}, {hi:.3g}] (Q1 − 1,5·IQR, Q3 + 1,5·IQR).")))
        elif t == "date":
            pats = vals.map(_date_pattern)
            if pats.nunique() > 1:
                main = pats.value_counts().index[0]
                rows = vals.index[pats != main].tolist()
                issues.append(Issue(f"mixed_format|{col}", "mixed_format", col, rows,
                                    L(lang, f"{pats.nunique()} different date formats in one column.", f"Ada {pats.nunique()} format tanggal berbeda dalam satu kolom.")))
        elif t == "categorical":
            freq = vals.value_counts()
            norm = vals.str.lower().str.replace(r"\s+", " ", regex=True)
            groups = {}
            for raw_label in freq.index:
                groups.setdefault(re.sub(r"\s+", " ", raw_label.lower()), []).append(raw_label)
            mapping, rows = {}, []
            for key, labels in groups.items():
                if len(labels) > 1:
                    target = max(labels, key=lambda l: freq[l])
                    for l in labels:
                        if l != target:
                            mapping[l] = target
                            rows += vals.index[vals == l].tolist()
            if mapping:
                desc = "; ".join(f"'{a}' → '{b}'" for a, b in list(mapping.items())[:4])
                issues.append(Issue(f"label_variant|{col}", "label_variant", col, rows,
                                    L(lang, f"Labels differ only by case/spaces: {desc}.", f"Label hanya beda huruf besar/kecil atau spasi: {desc}."), mapping))
            # typos on canonical labels (after variant merge)
            canon = norm.value_counts()
            tmap, trows = {}, []
            labels = list(canon.index)
            for i, a in enumerate(labels):
                if len(a) < C.TYPO_MIN_LEN:
                    continue
                for b in labels:
                    if b == a or canon[b] <= canon[a] or len(b) < C.TYPO_MIN_LEN:
                        continue
                    rare = canon[a] <= max(2, C.TYPO_MAX_SHARE * len(vals)) and canon[a] * 5 <= canon[b]
                    if rare and levenshtein(a, b) == 1 and not _digit_only_diff(a, b):
                        tgt = groups[b][0] if b in groups else b
                        tgt = max(groups.get(b, [b]), key=lambda l: freq.get(l, 0))
                        for raw_label in groups.get(a, [a]):
                            tmap[raw_label] = tgt
                            trows += vals.index[vals == raw_label].tolist()
                        break
            if tmap:
                desc = "; ".join(f"'{a}' → '{b}'" for a, b in list(tmap.items())[:4])
                issues.append(Issue(f"typo|{col}", "typo", col, trows,
                                    L(lang, f"Label within one edit of a more frequent label: {desc}.", f"Label beda satu huruf dari label yang lebih sering: {desc}."), tmap))
    return issues


def quality_score(df: pd.DataFrame, issues: list[Issue]) -> float:
    """Share of cells not involved in any open issue (0-100). Outliers are not counted as errors."""
    cells = df.shape[0] * df.shape[1]
    affected = 0
    for it in issues:
        if it.kind == "outlier":
            continue
        affected += it.count * (df.shape[1] if it.kind == "duplicate" else 1)
    return max(0.0, 100.0 * (1 - affected / max(cells, 1)))


def _example(df, rows, col):
    if not rows or col not in df.columns:
        return ""
    return str(df.at[rows[0], col])


def apply_option(df: pd.DataFrame, issue: Issue, option: str, lang: str = "en"):
    """Apply a confirmed option. Returns (new_df, log_entry)."""
    now = datetime.now().strftime("%H:%M:%S")
    col = issue.column
    rows = [r for r in issue.rows if r in df.index]
    before = _example(df, rows, col) if col in df.columns else ""
    new = df.copy()
    action = dict(options(issue.kind, lang)).get(option, option)
    ttl = title(issue.kind, lang)
    yes, no = L(lang, "Yes", "Ya"), L(lang, "No", "Tidak")
    if option in ("keep", "keep_flag", "flag", "listwise"):
        entry = {"time": now, "issue": ttl, "column": col, "action": action,
                 "rows_affected": 0, "before": before, "after": before, "data_changed": no, "changed": False}
        return new, entry
    if issue.kind == "missing" and option == "remove_rows":
        new = new.drop(index=rows)
        after = L(lang, "(row removed)", "(baris dihapus)")
    elif issue.kind == "duplicate" and option == "remove_dupes":
        new = new.drop(index=rows)
        before, after = f"#{rows[0] + 2 if rows else ''} (dup)", L(lang, "(row removed)", "(baris dihapus)")
    elif option in ("to_missing", "exclude"):
        new.loc[rows, col] = ""
        after = L(lang, "(missing)", "(kosong)")
    elif option == "merge":
        new[col] = new[col].map(lambda v: issue.mapping.get(str(v).strip(), v) if isinstance(v, str) else v)
        after = issue.mapping.get(before.strip(), before)
    elif option == "normalise":
        new.loc[rows, col] = new.loc[rows, col].map(
            lambda v: "" if parse_number(v) is None else repr(parse_number(v)))
        after = _example(new, rows, col)
    else:
        raise ValueError(f"Unknown option {option}")
    entry = {"time": now, "issue": ttl, "column": col, "action": action,
             "rows_affected": len(rows), "before": before, "after": after, "data_changed": yes, "changed": True}
    return new, entry


def preview_rows(df: pd.DataFrame, issue: Issue, limit: int = 8, label: str = "Row in file") -> pd.DataFrame:
    rows = [r for r in issue.rows if r in df.index][:limit]
    view = df.loc[rows]
    view.index = [r + 2 for r in rows]  # spreadsheet row number (header = row 1)
    view.index.name = label
    if issue.column in df.columns:
        cols = [issue.column] + [c for c in df.columns if c != issue.column][:3]
        view = view[cols]
    return view
''',
    "assumptions": r'''"""FR-06 - Assumption checks (Table 4.6, revised normality rule R-N1).

Revised rule R-N1 (response to Chapter IV review):
  Normality is NEVER reported as "met" because of sample size alone.
  Status values:
    * "met"            Shapiro-Wilk p >= alpha
    * "not met"        Shapiro-Wilk p <  alpha
    * "cannot be tested"  n < 3 or n > 5000 (Q-Q plot and shape statistics only)
  Separately, a flag `robust_ok` records whether a mean-based test may still be
  defended by robustness: n >= 30 AND |skewness| <= 1 AND |excess kurtosis| <= 3
  AND Tukey-outlier share <= 5 %. When a mean-based test is kept on this basis the
  status stays "not met" and the result carries the sensitivity check.
  Thresholds are pending statistics-reviewer approval (U-05).
"""
from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
from scipy import stats

from . import config as C
from .i18n import L


@dataclass
class Check:
    name: str
    applies_to: str
    status: str            # met / not met / cannot be tested / user review / declared / warning
    detail: str
    values: dict = field(default_factory=dict)

    def as_row(self):
        return {"Assumption": self.name, "Applies to": self.applies_to,
                "Status": self.status, "Evidence": self.detail}


def shape_stats(x: np.ndarray) -> dict:
    x = np.asarray(x, float)
    x = x[~np.isnan(x)]
    n = len(x)
    if n < 4 or np.std(x) == 0:
        return {"n": n, "skew": np.nan, "kurt": np.nan, "outlier_share": 0.0}
    q1, q3 = np.quantile(x, [0.25, 0.75])
    iqr = q3 - q1
    out = ((x < q1 - 1.5 * iqr) | (x > q3 + 1.5 * iqr)).mean()
    return {"n": n, "skew": float(stats.skew(x, bias=False)),
            "kurt": float(stats.kurtosis(x, bias=False)), "outlier_share": float(out)}


def normality(x, label: str, alpha: float) -> Check:
    x = np.asarray(x, float)
    x = x[~np.isnan(x)]
    sh = shape_stats(x)
    n = len(x)
    robust_ok = (n >= C.ROBUST_MIN_N_PER_GROUP
                 and not np.isnan(sh["skew"]) and abs(sh["skew"]) <= C.ROBUST_MAX_ABS_SKEW
                 and abs(sh["kurt"]) <= C.ROBUST_MAX_ABS_EXCESS_KURT
                 and sh["outlier_share"] <= C.ROBUST_MAX_OUTLIER_SHARE)
    vals = dict(sh, robust_ok=robust_ok, p=np.nan)
    shape_txt = (f"skew={sh['skew']:.2f}, excess kurtosis={sh['kurt']:.2f}, "
                 f"outliers={sh['outlier_share']:.0%}" if not np.isnan(sh["skew"]) else "shape n/a")
    if n < C.SW_MIN_N or n > C.SW_MAX_N or np.std(x) == 0:
        why = "constant values" if n >= 3 and np.std(x) == 0 else f"n={n} outside 3–5,000"
        return Check("Normality", label, "cannot be tested", f"Shapiro–Wilk not applicable ({why}); {shape_txt}.", vals)
    w, p = stats.shapiro(x)
    vals.update(p=float(p), W=float(w))
    status = "met" if p >= alpha else "not met"
    return Check("Normality", label, status, f"Shapiro–Wilk W={w:.3f}, p={fmt_p(p)} (n={n}); {shape_txt}.", vals)


def equal_variances(groups: list, labels: list, alpha: float) -> Check:
    if any(len(g) < 3 for g in groups):
        return Check("Equal variances", "groups", "cannot be tested", "A group has n < 3 (blocked).")
    stat, p = stats.levene(*groups, center="median")
    status = "met" if p >= alpha else "not met"
    return Check("Equal variances", "groups", status,
                 f"Levene (median-centred, Brown–Forsythe) F={stat:.3f}, p={fmt_p(p)}.", {"p": float(p)})


def expected_counts(table: np.ndarray) -> Check:
    _, _, _, exp = stats.chi2_contingency(table, correction=False)
    lt5 = (exp < 5).mean()
    lt1 = (exp < 1).any()
    ok = (not lt1) and lt5 <= 0.20
    return Check("Expected counts", "chi-square", "met" if ok else "not met",
                 f"min expected = {exp.min():.2f}; {lt5:.0%} of cells < 5 (Cochran: none < 1 and ≤ 20% < 5).",
                 {"min_expected": float(exp.min()), "share_lt5": float(lt5)})


def vif(X: np.ndarray, names: list) -> Check:
    if X.shape[1] < 2:
        return Check("Multicollinearity", "regression", "met", "One predictor: VIF not applicable.", {"vif": {}})
    out = {}
    for j, nm in enumerate(names):
        y = X[:, j]
        others = np.delete(X, j, axis=1)
        A = np.column_stack([np.ones(len(y)), others])
        beta, *_ = np.linalg.lstsq(A, y, rcond=None)
        resid = y - A @ beta
        r2 = 1 - resid.var() / y.var() if y.var() > 0 else 1.0
        out[nm] = float(1 / (1 - r2)) if r2 < 1 else float("inf")
    worst = max(out.values())
    status = "met" if worst <= C.VIF_WARN else "warning"
    det = ", ".join(f"{k}={v:.2f}" for k, v in out.items())
    return Check("Multicollinearity", "regression", status, f"VIF: {det} (warning if any > {C.VIF_WARN:g}).", {"vif": out})


def linearity_review(applies_to: str, lang: str = "en") -> Check:
    return Check("Linearity & constant variance", applies_to, "user review",
                 L(lang, "Cannot be decided automatically — inspect the scatter / residual-vs-fitted plot.",
                   "Tidak bisa diputuskan otomatis — periksa scatter plot / plot residual vs fitted."))


def independence(declared: bool, lang: str = "en") -> Check:
    return Check("Independence of observations", "all methods", "declared" if declared else "not declared",
                 L(lang, "User declaration (not testable from the file).", "Pernyataan pengguna (tidak bisa diuji dari file).")
                 if declared else L(lang, "Not yet declared by the user — results are provisional.",
                                    "Belum dinyatakan pengguna — hasil masih sementara."))


def ties_share(x) -> float:
    x = np.asarray(x)
    if len(x) == 0:
        return 0.0
    return 1 - len(np.unique(x)) / len(x)


def fmt_p(p: float) -> str:
    if p is None or np.isnan(p):
        return "n/a"
    return "< .001" if p < 0.001 else f"{p:.3f}".lstrip("0") if p < 1 else "1.000"
''',
    "methods": r'''"""F5 - Statistical methods (FR-05, FR-08a-c). Only numpy + scipy are used, so the same
code runs on a server (Concept A) or in the browser via Pyodide (Concept B fallback).

Every function returns a Result with the fields the explanation and transparency
record need (FR-09, FR-10). Settings match the R references in Table 4.14.
"""
from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd
from scipy import stats

from . import config as C

# --------------------------------------------------------------------- result object


@dataclass
class Result:
    method: str
    variant: str
    question: str                      # the hypothesis actually tested (plain words)
    statistic_name: str
    statistic: float
    p: float
    n_used: int
    df: str = ""
    effect_name: str = ""
    effect: float = float("nan")
    effect_label: str = ""
    ci: tuple | None = None
    ci_label: str = ""
    table: pd.DataFrame | None = None
    extra: dict = field(default_factory=dict)
    formula: str = ""
    reference: str = ""
    r_equivalent: str = ""
    n_excluded: int = 0


# --------------------------------------------------------------------- effect size labels (Cohen 1988)

def label_r(r):
    a = abs(r)
    return "negligible" if a < .1 else "small" if a < .3 else "medium" if a < .5 else "large"


def label_d(d):
    a = abs(d)
    return "negligible" if a < .2 else "small" if a < .5 else "medium" if a < .8 else "large"


def label_eta(e):
    return "negligible" if e < .01 else "small" if e < .06 else "medium" if e < .14 else "large"


def label_v(v, dfmin):
    w = v * np.sqrt(max(dfmin, 1))
    return label_r(w)


# --------------------------------------------------------------------- descriptives (Table 4.7)

def describe_numeric(x: pd.Series) -> dict:
    v = x.dropna().astype(float)
    n = len(v)
    if n == 0:
        return {"Valid n": 0, "Missing n": int(x.isna().sum())}
    q1, q3 = np.quantile(v, [0.25, 0.75])
    return {"Valid n": n, "Missing n": int(x.isna().sum()), "Mean": v.mean(), "Median": v.median(),
            "SD (n−1)": v.std(ddof=1) if n > 1 else np.nan, "Min": v.min(), "Max": v.max(),
            "Q1": q1, "Q3": q3, "IQR": q3 - q1,
            "Skewness": stats.skew(v, bias=False) if n > 2 else np.nan}


def describe_ordinal(x: pd.Series) -> dict:
    v = x.dropna()
    d = {"Valid n": len(v), "Missing n": int(x.isna().sum())}
    if len(v) and pd.api.types.is_numeric_dtype(v):
        q1, q3 = np.quantile(v, [0.25, 0.75])
        d.update({"Median": float(np.median(v)), "Mode": v.mode().iloc[0], "Q1": q1, "Q3": q3})
    elif len(v):
        d.update({"Mode": v.mode().iloc[0]})
    return d


def describe_categorical(x: pd.Series) -> dict:
    v = x.dropna()
    return {"Valid n": len(v), "Missing n": int(x.isna().sum()),
            "Mode": v.mode().iloc[0] if len(v) else "", "Categories": v.nunique()}


def frequency_table(x: pd.Series) -> pd.DataFrame:
    v = x.dropna()
    f = v.value_counts().sort_index() if pd.api.types.is_numeric_dtype(v) else v.value_counts()
    return pd.DataFrame({"Frequency": f, "Percent": (100 * f / f.sum()).round(1)})


# --------------------------------------------------------------------- correlation (FR-08a)

def _pairs(x, y):
    d = pd.DataFrame({"x": x, "y": y})
    full = d.dropna()
    return full["x"].to_numpy(float), full["y"].to_numpy(float), len(d) - len(full)


def pearson(x, y, alpha=0.05) -> Result:
    a, b, excl = _pairs(x, y)
    r, p = stats.pearsonr(a, b)
    n = len(a)
    ci = None
    if n > 3 and abs(r) < 1:
        z, se = np.arctanh(r), 1 / np.sqrt(n - 3)
        zc = stats.norm.ppf(1 - alpha / 2)
        ci = (float(np.tanh(z - zc * se)), float(np.tanh(z + zc * se)))
    return Result("Pearson correlation", "Pearson r, two-sided",
                  "Is there a LINEAR relationship between the two variables?",
                  "r", float(r), float(p), n, df=str(n - 2), effect_name="r", effect=float(r),
                  effect_label=label_r(r), ci=ci, ci_label=f"{1 - alpha:.0%} CI (Fisher z)",
                  formula="r = Σ(x−x̄)(y−ȳ) / √[Σ(x−x̄)² Σ(y−ȳ)²]; t = r√(n−2)/√(1−r²)",
                  reference="Pearson (1896); Fisher z interval (Fisher, 1921)",
                  r_equivalent="cor.test(x, y, method = 'pearson')", n_excluded=excl)


def spearman(x, y, alpha=0.05) -> Result:
    a, b, excl = _pairs(x, y)
    rho, p = stats.spearmanr(a, b)
    n = len(a)
    return Result("Spearman rank correlation", "Spearman ρ, two-sided, asymptotic t approximation",
                  "Is there a MONOTONIC relationship (do higher ranks go with higher ranks)?",
                  "ρ", float(rho), float(p), n, df=str(n - 2), effect_name="ρ", effect=float(rho),
                  effect_label=label_r(rho),
                  formula="ρ = Pearson r computed on the ranks of x and y (average ranks for ties)",
                  reference="Spearman (1904); Conover (1999) Practical Nonparametric Statistics",
                  r_equivalent="cor.test(x, y, method = 'spearman', exact = FALSE)", n_excluded=excl)


def kendall(x, y, alpha=0.05) -> Result:
    a, b, excl = _pairs(x, y)
    tau, p = stats.kendalltau(a, b, variant="b", method="asymptotic")
    n = len(a)
    return Result("Kendall rank correlation", "Kendall τ-b (tie-corrected), two-sided, asymptotic",
                  "Are pairs of observations more often in the SAME order than in opposite order?",
                  "τ-b", float(tau), float(p), n, effect_name="τ-b", effect=float(tau),
                  effect_label=label_r(tau),
                  formula="τ-b = (C − D) / √[(n₀ − n₁)(n₀ − n₂)]",
                  reference="Kendall (1945); Agresti (2010) Analysis of Ordinal Categorical Data",
                  r_equivalent="cor.test(x, y, method = 'kendall', exact = FALSE)", n_excluded=excl)


# --------------------------------------------------------------------- two groups (FR-08b)

def _two_groups(y: pd.Series, g: pd.Series):
    d = pd.DataFrame({"y": y, "g": g}).dropna()
    levels = list(pd.unique(d["g"]))
    a = d.loc[d["g"] == levels[0], "y"].to_numpy(float)
    b = d.loc[d["g"] == levels[1], "y"].to_numpy(float)
    return a, b, levels, len(y) - len(d)


def group_table(y, g) -> pd.DataFrame:
    d = pd.DataFrame({"y": y, "g": g}).dropna()
    t = d.groupby("g")["y"].agg(n="count", mean="mean", sd="std", median="median")
    t.index.name = "Group"
    return t


def welch_t(y, g, alpha=0.05) -> Result:
    a, b, lv, excl = _two_groups(y, g)
    t, p = stats.ttest_ind(a, b, equal_var=False)
    n1, n2 = len(a), len(b)
    v1, v2 = a.var(ddof=1), b.var(ddof=1)
    se = np.sqrt(v1 / n1 + v2 / n2)
    dfw = (v1 / n1 + v2 / n2) ** 2 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1))
    diff = a.mean() - b.mean()
    tc = stats.t.ppf(1 - alpha / 2, dfw)
    sp = np.sqrt(((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2))
    d = diff / sp if sp > 0 else np.nan
    return Result("Welch t-test", "Welch (unequal variances), two-sided",
                  f"Do the MEAN values of the two groups ('{lv[0]}' vs '{lv[1]}') differ?",
                  "t", float(t), float(p), n1 + n2, df=f"{dfw:.2f}", effect_name="Cohen's d (pooled SD)",
                  effect=float(d), effect_label=label_d(d), ci=(float(diff - tc * se), float(diff + tc * se)),
                  ci_label=f"{1 - alpha:.0%} CI of mean difference ({lv[0]} − {lv[1]})",
                  table=group_table(y, g), extra={"mean_diff": float(diff), "levels": lv, "df_exact": float(dfw)},
                  formula="t = (x̄₁ − x̄₂) / √(s₁²/n₁ + s₂²/n₂); Welch–Satterthwaite df",
                  reference="Welch (1947); Delacre, Lakens & Leys (2017)",
                  r_equivalent="t.test(y ~ g, var.equal = FALSE)", n_excluded=excl)


def mann_whitney(y, g, alpha=0.05) -> Result:
    a, b, lv, excl = _two_groups(y, g)
    u, p = stats.mannwhitneyu(a, b, alternative="two-sided", use_continuity=True, method="asymptotic")
    n1, n2 = len(a), len(b)
    r_rb = 1 - 2 * u / (n1 * n2)          # rank-biserial (positive: group 1 tends higher)
    r_rb = -r_rb
    ps = u / (n1 * n2)                     # probability of superiority P(X1 > X2) + .5 P(=)
    return Result("Mann–Whitney U test", "Two-sided, normal approximation with continuity correction",
                  f"Does a random value from '{lv[0]}' tend to be larger than one from '{lv[1]}'? "
                  "(stochastic dominance — NOT a test of means, and a test of medians only if the "
                  "two distributions have the same shape)",
                  "U", float(u), float(p), n1 + n2, effect_name="rank-biserial r", effect=float(r_rb),
                  effect_label=label_r(r_rb), table=group_table(y, g),
                  extra={"prob_superiority": float(ps), "levels": lv},
                  formula="U₁ = R₁ − n₁(n₁+1)/2; z = (U − n₁n₂/2 ± 0.5)/σᵤ (tie-corrected)",
                  reference="Mann & Whitney (1947); Divine et al. (2018) Am. Statistician 72(3)",
                  r_equivalent="wilcox.test(y ~ g, exact = FALSE, correct = TRUE)", n_excluded=excl)


def bootstrap_mean_diff(y, g, alpha=0.05) -> Result:
    """Keeps the question about MEANS without assuming normality (percentile bootstrap)."""
    a, b, lv, excl = _two_groups(y, g)
    rng = np.random.default_rng(C.BOOTSTRAP_SEED)
    B = C.BOOTSTRAP_RESAMPLES
    ia = rng.integers(0, len(a), (B, len(a)))
    ib = rng.integers(0, len(b), (B, len(b)))
    diffs = a[ia].mean(axis=1) - b[ib].mean(axis=1)
    lo, hi = np.quantile(diffs, [alpha / 2, 1 - alpha / 2])
    obs = a.mean() - b.mean()
    # two-sided bootstrap p from the shifted distribution
    centred = diffs - diffs.mean()
    p = float(min(1.0, (np.abs(centred) >= abs(obs)).mean() + 1 / B))
    sp = np.sqrt(((len(a) - 1) * a.var(ddof=1) + (len(b) - 1) * b.var(ddof=1)) / (len(a) + len(b) - 2))
    d = obs / sp if sp > 0 else np.nan
    return Result("Bootstrap CI for difference in means", f"Percentile bootstrap, {B} resamples, seed {C.BOOTSTRAP_SEED}",
                  f"How large is the difference in MEAN values ('{lv[0]}' − '{lv[1]}'), without assuming normality?",
                  "mean diff", float(obs), p, len(a) + len(b), effect_name="Cohen's d (pooled SD)", effect=float(d),
                  effect_label=label_d(d), ci=(float(lo), float(hi)),
                  ci_label=f"{1 - alpha:.0%} bootstrap percentile CI", table=group_table(y, g),
                  extra={"levels": lv},
                  formula="Resample each group with replacement; CI = α/2 and 1−α/2 quantiles of x̄₁* − x̄₂*",
                  reference="Efron & Tibshirani (1993) An Introduction to the Bootstrap",
                  r_equivalent="boot::boot(...) with type = 'perc'", n_excluded=excl)


# --------------------------------------------------------------------- k groups (FR-08b)

def _k_groups(y, g):
    d = pd.DataFrame({"y": y, "g": g}).dropna()
    levels = list(pd.unique(d["g"]))
    groups = [d.loc[d["g"] == l, "y"].to_numpy(float) for l in levels]
    return groups, levels, len(y) - len(d), d


def eta_squared(groups):
    allv = np.concatenate(groups)
    gm = allv.mean()
    ssb = sum(len(g) * (g.mean() - gm) ** 2 for g in groups)
    sst = ((allv - gm) ** 2).sum()
    return ssb / sst if sst > 0 else np.nan


def anova_oneway(y, g, alpha=0.05) -> Result:
    groups, lv, excl, d = _k_groups(y, g)
    f, p = stats.f_oneway(*groups)
    k, n = len(groups), sum(len(x) for x in groups)
    e2 = eta_squared(groups)
    return Result("One-way ANOVA", "Classical F-test (equal variances)",
                  "Are the MEAN values equal across all groups?",
                  "F", float(f), float(p), n, df=f"{k - 1}, {n - k}", effect_name="η²", effect=float(e2),
                  effect_label=label_eta(e2), table=group_table(y, g), extra={"levels": lv},
                  formula="F = [SSB/(k−1)] / [SSW/(n−k)]; η² = SSB/SST",
                  reference="Fisher (1925); NIST StRD ANOVA",
                  r_equivalent="summary(aov(y ~ g))", n_excluded=excl)


def welch_anova(y, g, alpha=0.05) -> Result:
    groups, lv, excl, d = _k_groups(y, g)
    k = len(groups)
    n_i = np.array([len(x) for x in groups], float)
    m_i = np.array([x.mean() for x in groups])
    v_i = np.array([x.var(ddof=1) for x in groups])
    w = n_i / v_i
    mw = (w * m_i).sum() / w.sum()
    a = (w * (m_i - mw) ** 2).sum() / (k - 1)
    tmp = ((1 - w / w.sum()) ** 2 / (n_i - 1)).sum()
    b = 1 + 2 * (k - 2) / (k ** 2 - 1) * tmp
    f = a / b
    df2 = (k ** 2 - 1) / (3 * tmp)
    p = stats.f.sf(f, k - 1, df2)
    try:  # SciPy >= 1.15 ships Welch's F; prefer the library value, keep the formula as fallback/cross-check
        lib = stats.f_oneway(*groups, equal_var=False)
        f, p = float(lib.statistic), float(lib.pvalue)
    except TypeError:
        pass
    e2 = eta_squared(groups)
    return Result("Welch ANOVA", "Welch F-test (unequal variances)",
                  "Are the MEAN values equal across all groups (variances allowed to differ)?",
                  "F", float(f), float(p), int(n_i.sum()), df=f"{k - 1}, {df2:.2f}", effect_name="η² (descriptive)",
                  effect=float(e2), effect_label=label_eta(e2), table=group_table(y, g), extra={"levels": lv, "df_exact": (k - 1, float(df2))},
                  formula="F* = Σwᵢ(x̄ᵢ − x̄w)²/(k−1) ÷ [1 + 2(k−2)/(k²−1) Σ(1−wᵢ/W)²/(nᵢ−1)], wᵢ = nᵢ/sᵢ²",
                  reference="Welch (1951); Delacre et al. (2019) Int. Rev. Soc. Psych. 32(1)",
                  r_equivalent="oneway.test(y ~ g, var.equal = FALSE)", n_excluded=excl)


def kruskal(y, g, alpha=0.05) -> Result:
    groups, lv, excl, d = _k_groups(y, g)
    h, p = stats.kruskal(*groups)
    n, k = sum(len(x) for x in groups), len(groups)
    e2 = h / ((n ** 2 - 1) / (n + 1))
    return Result("Kruskal–Wallis H test", "Tie-corrected, chi-square approximation",
                  "Do values in at least one group tend to be larger than in the others? "
                  "(ranks / stochastic dominance — NOT a test of means; medians only if shapes are equal)",
                  "H", float(h), float(p), n, df=str(k - 1), effect_name="ε²", effect=float(e2),
                  effect_label=label_eta(e2), table=group_table(y, g), extra={"levels": lv},
                  formula="H = [12/(n(n+1))] Σ Rᵢ²/nᵢ − 3(n+1), corrected for ties; ε² = H/[(n²−1)/(n+1)]",
                  reference="Kruskal & Wallis (1952); Tomczak & Tomczak (2014)",
                  r_equivalent="kruskal.test(y ~ g)", n_excluded=excl)


def tukey_hsd(y, g) -> pd.DataFrame:
    groups, lv, _, _ = _k_groups(y, g)
    res = stats.tukey_hsd(*groups)
    ci = res.confidence_interval()
    rows = []
    for i in range(len(lv)):
        for j in range(i + 1, len(lv)):
            rows.append({"Comparison": f"{lv[i]} − {lv[j]}", "Mean diff": res.statistic[i, j],
                         "p (adj.)": res.pvalue[i, j], "CI low": ci.low[i, j], "CI high": ci.high[i, j]})
    return pd.DataFrame(rows)


# --------------------------------------------------------------------- association (FR-08b)

def crosstab(a, b):
    d = pd.DataFrame({"a": a, "b": b}).dropna()
    return pd.crosstab(d["a"], d["b"]), len(a) - len(d)


def chi_square(a, b, alpha=0.05) -> Result:
    tab, excl = crosstab(a, b)
    chi2, p, dof, exp = stats.chi2_contingency(tab.to_numpy(), correction=False)
    n = int(tab.to_numpy().sum())
    dmin = min(tab.shape) - 1
    v = np.sqrt(chi2 / (n * dmin)) if dmin > 0 else np.nan
    return Result("Chi-square test of independence", "Pearson χ², no continuity correction",
                  "Are the two categorical variables ASSOCIATED (is the distribution of one different across levels of the other)?",
                  "χ²", float(chi2), float(p), n, df=str(dof), effect_name="Cramér's V", effect=float(v),
                  effect_label=label_v(v, dmin), table=tab,
                  extra={"expected": pd.DataFrame(exp, index=tab.index, columns=tab.columns)},
                  formula="χ² = Σ (O − E)² / E; V = √[χ² / (n·min(r−1, c−1))]",
                  reference="Pearson (1900); Agresti (2013) Categorical Data Analysis",
                  r_equivalent="chisq.test(table, correct = FALSE)", n_excluded=excl)


def fisher(a, b, alpha=0.05) -> Result:
    tab, excl = crosstab(a, b)
    orr, p = stats.fisher_exact(tab.to_numpy())
    n = int(tab.to_numpy().sum())
    chi2 = stats.chi2_contingency(tab.to_numpy(), correction=False)[0]
    v = np.sqrt(chi2 / n)
    return Result("Fisher's exact test", "2×2, two-sided (conditional)",
                  "Are the two binary variables ASSOCIATED? (exact test for small expected counts)",
                  "odds ratio", float(orr), float(p), n, effect_name="Cramér's V (φ)", effect=float(v),
                  effect_label=label_r(v), table=tab,
                  formula="P = Σ hypergeometric probabilities of tables as or more extreme",
                  reference="Fisher (1922); Agresti (2013)",
                  r_equivalent="fisher.test(table)", n_excluded=excl)


# --------------------------------------------------------------------- regression (FR-08c)

def ols(y: pd.Series, X: pd.DataFrame, alpha=0.05) -> Result:
    d = pd.concat([y.rename("__y"), X], axis=1).dropna()
    yy = d["__y"].to_numpy(float)
    XX = d[X.columns].to_numpy(float)
    n, k = XX.shape
    A = np.column_stack([np.ones(n), XX])
    beta, *_ = np.linalg.lstsq(A, yy, rcond=None)
    fitted = A @ beta
    resid = yy - fitted
    dfres = n - k - 1
    sse = (resid ** 2).sum()
    sst = ((yy - yy.mean()) ** 2).sum()
    sigma2 = sse / dfres
    cov = sigma2 * np.linalg.pinv(A.T @ A)
    se = np.sqrt(np.diag(cov))
    tvals = beta / se
    pvals = 2 * stats.t.sf(np.abs(tvals), dfres)
    tc = stats.t.ppf(1 - alpha / 2, dfres)
    r2 = 1 - sse / sst
    adj = 1 - (1 - r2) * (n - 1) / dfres
    fstat = ((sst - sse) / k) / sigma2
    pf = stats.f.sf(fstat, k, dfres)
    names = ["(Intercept)"] + list(X.columns)
    tab = pd.DataFrame({"B": beta, "SE": se, "t": tvals, "p": pvals,
                        "CI low": beta - tc * se, "CI high": beta + tc * se}, index=names)
    tab.index.name = "Term"
    return Result("Linear regression (OLS)", f"Ordinary least squares, intercept included, {k} predictor(s)",
                  "How well do the predictors explain the outcome, and how much does the outcome change per unit of each predictor (holding the others constant)?",
                  "F", float(fstat), float(pf), n, df=f"{k}, {dfres}", effect_name="R²", effect=float(r2),
                  effect_label=("small" if r2 < .13 else "medium" if r2 < .26 else "large"),
                  table=tab, extra={"adj_r2": float(adj), "fitted": fitted, "resid": resid},
                  formula="β = (XᵀX)⁻¹Xᵀy; SE = √diag(σ̂²(XᵀX)⁻¹); R² = 1 − SSE/SST",
                  reference="NIST StRD linear regression (Norris, Longley); Harrell (2015)",
                  r_equivalent="summary(lm(y ~ x1 + ...))", n_excluded=len(y) - n)


# --------------------------------------------------------------------- paired (Tier 2 preview)

def paired_t(a, b, alpha=0.05) -> Result:
    x, y, excl = _pairs(a, b)
    t, p = stats.ttest_rel(x, y)
    diff = x - y
    dz = diff.mean() / diff.std(ddof=1) if diff.std(ddof=1) > 0 else np.nan
    n = len(diff)
    tc = stats.t.ppf(1 - alpha / 2, n - 1)
    se = diff.std(ddof=1) / np.sqrt(n)
    return Result("Paired t-test", "Two-sided (Tier 2 preview)", "Is the MEAN of the paired differences zero?",
                  "t", float(t), float(p), n, df=str(n - 1), effect_name="Cohen's dz", effect=float(dz),
                  effect_label=label_d(dz), ci=(float(diff.mean() - tc * se), float(diff.mean() + tc * se)),
                  ci_label=f"{1 - alpha:.0%} CI of mean difference",
                  formula="t = d̄ / (s_d/√n)", reference="Student (1908)",
                  r_equivalent="t.test(x, y, paired = TRUE)", n_excluded=excl)


def wilcoxon_signed(a, b, alpha=0.05) -> Result:
    x, y, excl = _pairs(a, b)
    res = stats.wilcoxon(x, y, zero_method="wilcox", correction=True, method="approx")
    d = x - y
    d = d[d != 0]
    n = len(d)
    ranks = stats.rankdata(np.abs(d))
    rpos, rneg = ranks[d > 0].sum(), ranks[d < 0].sum()
    r_rb = (rpos - rneg) / (rpos + rneg) if (rpos + rneg) > 0 else np.nan
    return Result("Wilcoxon signed-rank test", "Two-sided, normal approximation (Tier 2 preview)",
                  "Are positive and negative paired differences equally likely in size? (symmetry about 0 — NOT the mean difference)",
                  "V", float(res.statistic), float(res.pvalue), len(x), effect_name="matched rank-biserial r",
                  effect=float(r_rb), effect_label=label_r(r_rb),
                  formula="V = sum of ranks of |dᵢ| for positive dᵢ", reference="Wilcoxon (1945)",
                  r_equivalent="wilcox.test(x, y, paired = TRUE, exact = FALSE, correct = TRUE)", n_excluded=excl)


METHODS = {
    "pearson": pearson, "spearman": spearman, "kendall": kendall,
    "welch_t": welch_t, "mann_whitney": mann_whitney, "bootstrap_means": bootstrap_mean_diff,
    "anova": anova_oneway, "welch_anova": welch_anova, "kruskal": kruskal,
    "chi_square": chi_square, "fisher": fisher, "ols": ols,
    "paired_t": paired_t, "wilcoxon": wilcoxon_signed,
}

METHOD_NAMES = {
    "pearson": "Pearson r", "spearman": "Spearman ρ", "kendall": "Kendall τ-b",
    "welch_t": "Welch t-test", "mann_whitney": "Mann–Whitney U", "bootstrap_means": "Bootstrap CI (means)",
    "anova": "One-way ANOVA", "welch_anova": "Welch ANOVA", "kruskal": "Kruskal–Wallis H",
    "chi_square": "Chi-square test", "fisher": "Fisher's exact test", "ols": "OLS regression",
    "paired_t": "Paired t-test", "wilcoxon": "Wilcoxon signed-rank",
}
''',
    "recommend": r'''"""F4 - Method recommendation (FR-06, FR-07; Figure 4.1 revised).

Inputs: question type, confirmed variable types, number of groups, assumption results,
and the TARGET OF INFERENCE the user cares about (means vs. ranks/distributions).
The engine never silently swaps a test for one that answers a different question:
whenever the alternative changes the hypothesis, a QUESTION_CHANGE notice is attached.
"""
from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd

from . import assumptions as A
from . import config as C
from .i18n import L

# (primary, alternative) -> {lang: (primary tests, alternative tests, does the question change?)}
_QC = {
    ("pearson", "spearman"): (
        ("Linear association between raw values", "Monotonic association between ranks",
         "Yes — ρ can be high for a curved but monotonic pattern where r is low; it describes ranks, not the linear slope."),
        ("Hubungan linear antar nilai asli", "Hubungan monoton antar peringkat (rank)",
         "Ya — ρ bisa tinggi untuk pola melengkung tapi monoton saat r rendah; ρ menggambarkan rank, bukan kemiringan linear.")),
    ("pearson", "kendall"): (
        ("Linear association between raw values", "Concordance of pairs (probability-based)",
         "Yes — τ-b is the difference between the probabilities of concordant and discordant pairs; it is smaller than r and ρ and not comparable to them."),
        ("Hubungan linear antar nilai asli", "Kesesuaian urutan pasangan (berbasis peluang)",
         "Ya — τ-b adalah selisih peluang pasangan searah dan berlawanan; nilainya lebih kecil dari r dan ρ dan tidak bisa dibandingkan.")),
    ("spearman", "kendall"): (
        ("Monotonic association (ranks)", "Concordance of pairs",
         "Partly — both are rank-based, but τ-b measures a different quantity and is smaller in size."),
        ("Hubungan monoton (rank)", "Kesesuaian urutan pasangan",
         "Sebagian — keduanya berbasis rank, tetapi τ-b mengukur besaran berbeda dan nilainya lebih kecil.")),
    ("welch_t", "mann_whitney"): (
        ("Difference in MEANS", "Stochastic dominance: P(X₁ > X₂) ≠ 0.5",
         "Yes — Mann–Whitney does not test means; it tests medians only if both groups have the same shape (Divine et al., 2018)."),
        ("Perbedaan RATA-RATA (mean)", "Dominasi stokastik: P(X₁ > X₂) ≠ 0,5",
         "Ya — Mann–Whitney tidak menguji mean; ia menguji median hanya jika bentuk distribusi kedua kelompok sama (Divine dkk., 2018).")),
    ("welch_t", "bootstrap_means"): (
        ("Difference in MEANS (t distribution)", "Difference in MEANS (resampling)",
         "No — same question (means); only the way uncertainty is computed changes."),
        ("Perbedaan RATA-RATA (distribusi t)", "Perbedaan RATA-RATA (resampling)",
         "Tidak — pertanyaannya sama (mean); hanya cara menghitung ketidakpastiannya yang berubah.")),
    ("anova", "welch_anova"): (
        ("Equality of MEANS (equal variances)", "Equality of MEANS (unequal variances allowed)",
         "No — same null hypothesis; only the variance assumption is relaxed (Delacre et al., 2019)."),
        ("Kesamaan RATA-RATA (varians sama)", "Kesamaan RATA-RATA (varians boleh beda)",
         "Tidak — hipotesis nol sama; hanya asumsi varians yang dilonggarkan (Delacre dkk., 2019).")),
    ("anova", "kruskal"): (
        ("Equality of MEANS", "Equal distributions / stochastic dominance across groups",
         "Yes — Kruskal–Wallis compares mean ranks, not means; a significant H says at least one group tends to have larger values."),
        ("Kesamaan RATA-RATA", "Kesamaan distribusi / dominasi stokastik antar kelompok",
         "Ya — Kruskal–Wallis membandingkan rata-rata rank, bukan mean; H signifikan berarti minimal satu kelompok cenderung bernilai lebih besar.")),
    ("welch_anova", "kruskal"): (
        ("Equality of MEANS", "Equal distributions / stochastic dominance across groups", "Yes — see ANOVA → Kruskal–Wallis."),
        ("Kesamaan RATA-RATA", "Kesamaan distribusi / dominasi stokastik antar kelompok", "Ya — lihat ANOVA → Kruskal–Wallis.")),
    ("chi_square", "fisher"): (
        ("Association (asymptotic χ² approximation)", "Association (exact, conditional on margins)",
         "No — same question; Fisher computes the p-value exactly instead of approximating it."),
        ("Asosiasi (pendekatan asimtotik χ²)", "Asosiasi (eksak, bersyarat pada total baris/kolom)",
         "Tidak — pertanyaannya sama; Fisher menghitung p-value secara eksak, bukan pendekatan.")),
    ("paired_t", "wilcoxon"): (
        ("MEAN of paired differences", "Symmetry of paired differences about zero",
         "Yes — the signed-rank test is about the distribution of differences, not their mean."),
        ("RATA-RATA selisih berpasangan", "Kesimetrisan selisih berpasangan terhadap nol",
         "Ya — uji signed-rank membahas distribusi selisih, bukan rata-ratanya.")),
}
QUESTION_CHANGE = {k: v[0] for k, v in _QC.items()}


def question_change(key, lang: str = "en"):
    en, id_ = _QC[key]
    return id_ if lang in ("id", "ms") else en


def changes_question(key) -> bool:
    return QUESTION_CHANGE[key][2].startswith(("Yes", "Partly"))


@dataclass
class Recommendation:
    method: str | None
    path: list = field(default_factory=list)
    checks: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    blocked: str | None = None
    alternatives: list = field(default_factory=list)
    sensitivity: list = field(default_factory=list)
    question_change: tuple | None = None
    robustness_used: bool = False


def _num(s):
    return pd.to_numeric(s, errors="coerce")


def recommend(question: str, data: pd.DataFrame, types: dict, alpha: float, *,
              x: str | None = None, y: str | None = None, group: str | None = None,
              predictors: list | None = None, target: str = "means", independence: bool = False,
              lang: str = "en") -> Recommendation:
    T = lambda en, id_: L(lang, en, id_)  # noqa: E731
    rec = Recommendation(None)
    rec.checks.append(A.independence(independence, lang))
    if not independence:
        rec.warnings.append(T("Independence of observations has not been declared. Tick the declaration if each row "
                              "is a different, independent case.",
                              "Independensi observasi belum dinyatakan. Centang pernyataan jika setiap baris adalah "
                              "kasus/responden yang berbeda dan independen."))

    if question == "relationship":
        tx, ty = types[x], types[y]
        d = pd.DataFrame({"x": _num(data[x]), "y": _num(data[y])}).dropna()
        n = len(d)
        rec.path.append(T(f"Question = relationship; types = {tx} × {ty}; complete pairs n = {n}",
                          f"Pertanyaan = hubungan; tipe = {tx} × {ty}; pasangan lengkap n = {n}"))
        if n < C.MIN_PAIRS_CORRELATION:
            rec.blocked = T(f"Only {n} complete pairs; at least {C.MIN_PAIRS_CORRELATION} are needed.",
                            f"Hanya {n} pasangan lengkap; minimal {C.MIN_PAIRS_CORRELATION} pasangan.")
            return rec
        ties = max(A.ties_share(d["x"]), A.ties_share(d["y"]))
        rank_alt = "kendall" if (n < C.KENDALL_SMALL_N or ties > C.TIES_SHARE_FOR_KENDALL) else "spearman"
        rname = "Kendall τ-b" if rank_alt == "kendall" else "Spearman ρ"
        if "ordinal" in (tx, ty):
            rec.path.append(T("At least one variable is ordinal → mean-based Pearson r is not used.",
                              "Minimal satu variabel ordinal → Pearson r (berbasis mean) tidak dipakai."))
            rec.method = rank_alt
            rec.path.append(T(f"n = {n}, tie share = {ties:.0%} → {rname}.", f"n = {n}, proporsi nilai kembar = {ties:.0%} → {rname}."))
            rec.alternatives = ["spearman", "kendall"]
            return rec
        cx, cy = A.normality(d["x"], x, alpha), A.normality(d["y"], y, alpha)
        rec.checks += [cx, cy, A.linearity_review("Pearson", lang)]
        if cx.status == "met" and cy.status == "met":
            rec.method = "pearson"
            rec.path.append(T("Normality met for both variables → Pearson r.", "Normalitas terpenuhi pada kedua variabel → Pearson r."))
        elif cx.values.get("robust_ok") and cy.values.get("robust_ok"):
            rec.method, rec.robustness_used, rec.sensitivity = "pearson", True, [rank_alt]
            rec.path.append(T("Normality NOT met, but n ≥ 30 with mild skew/kurtosis and few outliers → Pearson r kept "
                              "(status stays 'not met'); rank correlation shown as sensitivity check.",
                              "Normalitas TIDAK terpenuhi, tetapi n ≥ 30 dengan skew/kurtosis ringan dan sedikit outlier → "
                              "Pearson r tetap dipakai (status tetap 'tidak terpenuhi'); korelasi rank ditampilkan sebagai uji sensitivitas."))
        else:
            rec.method, rec.question_change = rank_alt, ("pearson", rank_alt)
            rec.path.append(T(f"Normality not met and robustness conditions not satisfied → {rname} (question changes: see notice).",
                              f"Normalitas tidak terpenuhi dan syarat robust tidak terpenuhi → {rname} (pertanyaan berubah: lihat catatan)."))
        rec.alternatives = ["pearson", "spearman", "kendall"]
        return rec

    if question == "difference":
        ty = types[y]
        d = pd.DataFrame({"y": _num(data[y]), "g": data[group]}).dropna()
        levels = d["g"].unique().tolist()
        k = len(levels)
        rec.path.append(T(f"Question = difference; outcome '{y}' ({ty}); factor '{group}' with {k} levels; n = {len(d)}",
                          f"Pertanyaan = perbedaan; variabel hasil '{y}' ({ty}); faktor '{group}' dengan {k} kelompok; n = {len(d)}"))
        if k < 2:
            rec.blocked = T("The grouping variable has fewer than 2 groups after removing missing values.",
                            "Variabel pengelompok punya kurang dari 2 kelompok setelah nilai kosong dibuang.")
            return rec
        if k > C.MAX_GROUPS:
            rec.blocked = T(f"The grouping variable has {k} levels; at most {C.MAX_GROUPS} are supported.",
                            f"Variabel pengelompok punya {k} kelompok; maksimal {C.MAX_GROUPS}.")
            return rec
        groups = [d.loc[d["g"] == l, "y"].to_numpy(float) for l in levels]
        small = [str(l) for l, gg in zip(levels, groups) if len(gg) < C.MIN_N_PER_GROUP]
        if small:
            rec.blocked = T(f"Group(s) {', '.join(small)} have fewer than {C.MIN_N_PER_GROUP} observations.",
                            f"Kelompok {', '.join(small)} punya kurang dari {C.MIN_N_PER_GROUP} data.")
            return rec
        primary = "welch_t" if k == 2 else "anova"
        rank = "mann_whitney" if k == 2 else "kruskal"
        if ty == "ordinal":
            rec.method, rec.alternatives = rank, [rank]
            rec.path.append(T("Outcome is ordinal → rank-based test (means of ordinal codes are not used).",
                              "Variabel hasil ordinal → uji berbasis rank (mean dari kode ordinal tidak dipakai)."))
            return rec
        if target == "ranks":
            rec.method, rec.alternatives = rank, [primary, rank]
            rec.path.append(T("Your question is about typical/ranked values → rank-based test chosen directly (no switch).",
                              "Pertanyaan Anda tentang nilai tipikal/peringkat → uji berbasis rank dipilih langsung (tidak ada penggantian)."))
            return rec
        checks = [A.normality(gg, f"{group} = {l}", alpha) for l, gg in zip(levels, groups)]
        rec.checks += checks
        all_met = all(c.status == "met" for c in checks)
        all_robust = all(c.status == "met" or c.values.get("robust_ok") for c in checks)
        if k > 2:
            lev = A.equal_variances(groups, levels, alpha)
            rec.checks.append(lev)
            mean_method = "welch_anova" if lev.status == "not met" else "anova"
            if lev.status == "not met":
                rec.path.append(T("Levene p < α → variances differ → Welch ANOVA (same question: means).",
                                  "Levene p < α → varians berbeda → Welch ANOVA (pertanyaan sama: mean)."))
        else:
            mean_method = "welch_t"
            rec.path.append(T("Two groups → Welch t-test is the default (valid with unequal variances).",
                              "Dua kelompok → Welch t-test sebagai default (tetap valid walau varians berbeda)."))
        if all_met:
            rec.method = mean_method
            rec.path.append(T("Normality met in every group → mean-based test.", "Normalitas terpenuhi di setiap kelompok → uji berbasis mean."))
        elif all_robust:
            rec.method, rec.robustness_used = mean_method, True
            rec.path.append(T("Normality NOT met in at least one group, but every such group has n ≥ 30, |skew| ≤ 1, "
                              "|excess kurtosis| ≤ 3 and ≤ 5% outliers → mean-based test kept on robustness grounds; status stays 'not met'.",
                              "Normalitas TIDAK terpenuhi di minimal satu kelompok, tetapi kelompok tersebut punya n ≥ 30, |skew| ≤ 1, "
                              "|kurtosis| ≤ 3 dan outlier ≤ 5% → uji mean tetap dipakai atas dasar robustness; status tetap 'tidak terpenuhi'."))
            rec.sensitivity = ["bootstrap_means", rank] if k == 2 else [rank]
        else:
            rec.method, rec.question_change = rank, (mean_method, rank)
            rec.path.append(T("Normality not met and robustness conditions not satisfied → rank-based test (question changes from means to ranks).",
                              "Normalitas dan syarat robust tidak terpenuhi → uji berbasis rank (pertanyaan berubah dari mean ke rank)."))
            if k == 2:
                rec.alternatives = ["bootstrap_means"]
                rec.path.append(T("If your question must stay about MEANS, use the bootstrap CI for the mean difference (same question, no normality assumption).",
                                  "Jika pertanyaan Anda harus tetap tentang MEAN, pakai bootstrap CI selisih mean (pertanyaan sama, tanpa asumsi normal)."))
        rec.alternatives = list(dict.fromkeys(rec.alternatives + [primary, mean_method, rank]))
        if k > 2:
            rec.warnings.append(T("A significant result says at least one group differs; use the post-hoc table to see which.",
                                  "Hasil signifikan berarti minimal satu kelompok berbeda; lihat tabel post-hoc untuk tahu yang mana."))
        return rec

    if question == "association":
        d = pd.DataFrame({"a": data[x], "b": data[y]}).dropna()
        tab = pd.crosstab(d["a"], d["b"]).to_numpy()
        n = int(tab.sum())
        rec.path.append(T(f"Question = association; table {tab.shape[0]}×{tab.shape[1]}; n = {n}",
                          f"Pertanyaan = asosiasi; tabel {tab.shape[0]}×{tab.shape[1]}; n = {n}"))
        if n < C.MIN_N_ASSOCIATION:
            rec.blocked = T(f"n = {n}; at least {C.MIN_N_ASSOCIATION} complete cases are needed.",
                            f"n = {n}; minimal {C.MIN_N_ASSOCIATION} data lengkap.")
            return rec
        if min(tab.shape) < 2:
            rec.blocked = T("Each variable needs at least 2 categories.", "Setiap variabel perlu minimal 2 kategori.")
            return rec
        ec = A.expected_counts(tab)
        rec.checks.append(ec)
        if tab.shape == (2, 2) and ec.values["min_expected"] < 5:
            rec.method, rec.question_change = "fisher", ("chi_square", "fisher")
            rec.path.append(T("2×2 table with an expected count < 5 → Fisher's exact test (same question).",
                              "Tabel 2×2 dengan frekuensi harapan < 5 → uji eksak Fisher (pertanyaan sama)."))
        else:
            rec.method = "chi_square"
            rec.path.append(T("Expected counts adequate → chi-square test.", "Frekuensi harapan cukup → uji chi-square.")
                            if ec.status == "met" else
                            T("Cochran's rule not met in a table larger than 2×2 → chi-square shown with a warning.",
                              "Aturan Cochran tidak terpenuhi pada tabel > 2×2 → chi-square ditampilkan dengan peringatan."))
            if ec.status != "met":
                rec.warnings.append(T("Some expected counts are small. Consider merging sparse categories before interpreting the p-value.",
                                      "Beberapa frekuensi harapan kecil. Pertimbangkan menggabungkan kategori yang jarang sebelum membaca p-value."))
        rec.alternatives = ["chi_square"] + (["fisher"] if tab.shape == (2, 2) else [])
        return rec

    if question == "prediction":
        preds = predictors or []
        d = pd.concat([_num(data[y]).rename("__y")] + [_num(data[p]).rename(p) for p in preds], axis=1).dropna()
        n, k = len(d), len(preds)
        rec.path.append(T(f"Question = prediction; outcome '{y}'; {k} predictor(s); complete cases n = {n}",
                          f"Pertanyaan = prediksi; variabel hasil '{y}'; {k} prediktor; data lengkap n = {n}"))
        if k < 1 or k > C.MAX_PREDICTORS:
            rec.blocked = T(f"Choose 1–{C.MAX_PREDICTORS} numeric predictors.", f"Pilih 1–{C.MAX_PREDICTORS} prediktor numerik.")
            return rec
        if n < k + 2:
            rec.blocked = T(f"n = {n} is too small for {k} predictor(s) (need n ≥ k + 2).",
                            f"n = {n} terlalu kecil untuk {k} prediktor (perlu n ≥ k + 2).")
            return rec
        if n < C.MIN_N_PER_PREDICTOR_WARN * k:
            rec.warnings.append(T(f"Only {n / k:.1f} cases per predictor (< {C.MIN_N_PER_PREDICTOR_WARN}); the model may overfit.",
                                  f"Hanya {n / k:.1f} data per prediktor (< {C.MIN_N_PER_PREDICTOR_WARN}); model bisa overfit."))
        X = d[preds].to_numpy(float)
        vc = A.vif(X, preds)
        rec.checks.append(vc)
        if vc.status == "warning":
            rec.warnings.append(T("High VIF: predictors overlap strongly; individual coefficients are unstable.",
                                  "VIF tinggi: prediktor saling tumpang tindih; koefisien individual tidak stabil."))
        A_ = np.column_stack([np.ones(n), X])
        beta, *_ = np.linalg.lstsq(A_, d["__y"].to_numpy(float), rcond=None)
        resid = d["__y"].to_numpy(float) - A_ @ beta
        rn = A.normality(resid, "residuals", alpha)
        rec.checks += [rn, A.linearity_review("regression", lang)]
        if rn.status == "not met" and not rn.values.get("robust_ok"):
            rec.warnings.append(T("Residuals are not normal and n is small or the departure is strong: p-values and CIs may be inaccurate.",
                                  "Residual tidak normal dan n kecil atau penyimpangannya kuat: p-value dan CI bisa kurang akurat."))
        rec.method, rec.alternatives = "ols", ["ols"]
        rec.path.append(T("OLS linear regression (warnings shown on failed checks).", "Regresi linear OLS (peringatan ditampilkan bila cek gagal)."))
        return rec

    if question == "paired":
        d = pd.DataFrame({"a": _num(data[x]), "b": _num(data[y])}).dropna()
        n = len(d)
        rec.path.append(T(f"Question = paired difference; '{x}' vs '{y}'; complete pairs n = {n}",
                          f"Pertanyaan = selisih berpasangan; '{x}' vs '{y}'; pasangan lengkap n = {n}"))
        if n < 5:
            rec.blocked = T("At least 5 complete pairs are needed.", "Minimal 5 pasangan lengkap.")
            return rec
        if target == "ranks" or "ordinal" in (types[x], types[y]):
            rec.method = "wilcoxon"
            rec.path.append(T("Ordinal data or rank question → Wilcoxon signed-rank.", "Data ordinal atau pertanyaan rank → Wilcoxon signed-rank."))
        else:
            c = A.normality(d["a"] - d["b"], "paired differences", alpha)
            rec.checks.append(c)
            if c.status == "met" or c.values.get("robust_ok"):
                rec.method, rec.robustness_used = "paired_t", c.status != "met"
                rec.path.append(T("Differences approximately normal (or robust conditions) → paired t-test.",
                                  "Selisih mendekati normal (atau syarat robust) → paired t-test."))
                if rec.robustness_used:
                    rec.sensitivity = ["wilcoxon"]
            else:
                rec.method, rec.question_change = "wilcoxon", ("paired_t", "wilcoxon")
                rec.path.append(T("Differences not normal → Wilcoxon signed-rank (question changes).",
                                  "Selisih tidak normal → Wilcoxon signed-rank (pertanyaan berubah)."))
        rec.alternatives = ["paired_t", "wilcoxon"]
        return rec

    rec.blocked = T("Unknown question type.", "Jenis pertanyaan tidak dikenal.")
    return rec
''',
    "explain": r'''"""F6 - Explain and record (FR-09, FR-10). Template-based, so every sentence can be checked.

The five-part explanation is available in every UI language (en, id, ms, zh, ja, es).
The thesis-style results paragraph is written in English or Indonesian/Malay.
"""
from __future__ import annotations

import platform
from datetime import datetime

import numpy as np
import pandas as pd
import scipy

from . import config as C
from .assumptions import fmt_p
from .i18n import L
from .methods import Result

NAME2KEY = {
    "Pearson correlation": "pearson", "Spearman rank correlation": "spearman", "Kendall rank correlation": "kendall",
    "Welch t-test": "welch_t", "Mann–Whitney U test": "mann_whitney", "Bootstrap CI for difference in means": "bootstrap_means",
    "One-way ANOVA": "anova", "Welch ANOVA": "welch_anova", "Kruskal–Wallis H test": "kruskal",
    "Chi-square test of independence": "chi_square", "Fisher's exact test": "fisher", "Linear regression (OLS)": "ols",
    "Paired t-test": "paired_t", "Wilcoxon signed-rank test": "wilcoxon",
}

# ------------------------------------------------------------------ what each method tests, per language
Q = {
    "pearson": {"en": "Is there a LINEAR relationship between the two variables?",
                "id": "Apakah ada hubungan LINEAR antara kedua variabel?",
                "ms": "Adakah terdapat hubungan LINEAR antara kedua-dua pemboleh ubah?",
                "zh": "两个变量之间是否存在线性关系？",
                "ja": "2つの変数の間に直線的な関係はあるか？",
                "es": "¿Existe una relación LINEAL entre las dos variables?"},
    "spearman": {"en": "Is there a MONOTONIC relationship (do higher ranks go with higher ranks)?",
                 "id": "Apakah ada hubungan MONOTON (peringkat tinggi diikuti peringkat tinggi)?",
                 "ms": "Adakah terdapat hubungan MONOTON (pangkat tinggi seiring pangkat tinggi)?",
                 "zh": "是否存在单调关系（秩次高者对应秩次高者）？",
                 "ja": "単調な関係（順位が高いほど順位が高い）はあるか？",
                 "es": "¿Existe una relación MONÓTONA (rangos altos van con rangos altos)?"},
    "kendall": {"en": "Are pairs of observations more often in the SAME order than in opposite order?",
                "id": "Apakah pasangan data lebih sering berurutan SEARAH daripada berlawanan?",
                "ms": "Adakah pasangan data lebih kerap tersusun SEARAH berbanding berlawanan?",
                "zh": "观测对是否更常呈相同顺序而非相反顺序？",
                "ja": "観測値のペアは逆順より同順であることが多いか？",
                "es": "¿Los pares de observaciones están más a menudo en el MISMO orden que en orden opuesto?"},
    "welch_t": {"en": "Do the MEAN values of the two groups ('{a}' vs '{b}') differ?",
                "id": "Apakah RATA-RATA kedua kelompok ('{a}' vs '{b}') berbeda?",
                "ms": "Adakah PURATA kedua-dua kumpulan ('{a}' lwn '{b}') berbeza?",
                "zh": "两组（'{a}' 与 '{b}'）的均值是否不同？",
                "ja": "2群（'{a}' と '{b}'）の平均値は異なるか？",
                "es": "¿Difieren las MEDIAS de los dos grupos ('{a}' vs '{b}')?"},
    "mann_whitney": {"en": "Does a random value from '{a}' tend to be larger than one from '{b}'? (not a test of means)",
                     "id": "Apakah nilai acak dari '{a}' cenderung lebih besar daripada dari '{b}'? (bukan uji mean)",
                     "ms": "Adakah nilai rawak daripada '{a}' cenderung lebih besar daripada '{b}'? (bukan ujian purata)",
                     "zh": "来自 '{a}' 的随机值是否倾向大于来自 '{b}' 的值？（不是均值检验）",
                     "ja": "'{a}' の値は '{b}' の値より大きくなる傾向があるか？（平均の検定ではない）",
                     "es": "¿Un valor al azar de '{a}' tiende a ser mayor que uno de '{b}'? (no es una prueba de medias)"},
    "bootstrap_means": {"en": "How large is the difference in MEANS ('{a}' − '{b}'), without assuming normality?",
                        "id": "Seberapa besar selisih RATA-RATA ('{a}' − '{b}') tanpa asumsi normalitas?",
                        "ms": "Berapa besar perbezaan PURATA ('{a}' − '{b}') tanpa andaian normaliti?",
                        "zh": "在不假设正态的情况下，均值差（'{a}' − '{b}'）有多大？",
                        "ja": "正規性を仮定せずに、平均の差（'{a}' − '{b}'）はどれくらいか？",
                        "es": "¿Qué tan grande es la diferencia de MEDIAS ('{a}' − '{b}') sin suponer normalidad?"},
    "anova": {"en": "Are the MEAN values equal across all groups?", "id": "Apakah RATA-RATA semua kelompok sama?",
              "ms": "Adakah PURATA semua kumpulan sama?", "zh": "各组的均值是否相等？",
              "ja": "すべての群の平均値は等しいか？", "es": "¿Son iguales las MEDIAS de todos los grupos?"},
    "welch_anova": {"en": "Are the MEAN values equal across all groups (variances may differ)?",
                    "id": "Apakah RATA-RATA semua kelompok sama (varians boleh berbeda)?",
                    "ms": "Adakah PURATA semua kumpulan sama (varians boleh berbeza)?",
                    "zh": "各组均值是否相等（允许方差不同）？", "ja": "すべての群の平均値は等しいか（分散は異なってよい）？",
                    "es": "¿Son iguales las MEDIAS de todos los grupos (varianzas distintas permitidas)?"},
    "kruskal": {"en": "Do values in at least one group tend to be larger than in the others? (ranks, not means)",
                "id": "Apakah nilai di minimal satu kelompok cenderung lebih besar dari yang lain? (rank, bukan mean)",
                "ms": "Adakah nilai dalam sekurang-kurangnya satu kumpulan cenderung lebih besar? (pangkat, bukan purata)",
                "zh": "是否至少有一组的数值倾向于大于其他组？（秩次，而非均值）",
                "ja": "少なくとも1つの群の値が他より大きい傾向があるか？（順位であり平均ではない）",
                "es": "¿Los valores de al menos un grupo tienden a ser mayores? (rangos, no medias)"},
    "chi_square": {"en": "Are the two categorical variables ASSOCIATED?", "id": "Apakah kedua variabel kategorik BERASOSIASI?",
                   "ms": "Adakah kedua-dua pemboleh ubah kategori BERKAIT?", "zh": "两个分类变量是否相关联？",
                   "ja": "2つのカテゴリ変数は関連しているか？", "es": "¿Están ASOCIADAS las dos variables categóricas?"},
    "fisher": {"en": "Are the two binary variables ASSOCIATED? (exact test)", "id": "Apakah kedua variabel biner BERASOSIASI? (uji eksak)",
               "ms": "Adakah kedua-dua pemboleh ubah binari BERKAIT? (ujian tepat)", "zh": "两个二分类变量是否相关联？（精确检验）",
               "ja": "2つの二値変数は関連しているか？（正確検定）", "es": "¿Están ASOCIADAS las dos variables binarias? (prueba exacta)"},
    "ols": {"en": "How well do the predictors explain the outcome, and how much does it change per unit of each predictor?",
            "id": "Seberapa baik prediktor menjelaskan variabel hasil, dan berapa perubahannya per satuan tiap prediktor?",
            "ms": "Sejauh mana peramal menerangkan hasil, dan berapa perubahannya bagi setiap unit peramal?",
            "zh": "预测变量对结果的解释程度如何？每个预测变量每变化一个单位，结果变化多少？",
            "ja": "予測変数は結果をどの程度説明し、各予測変数1単位あたり結果はどれだけ変わるか？",
            "es": "¿Qué tan bien explican los predictores el resultado y cuánto cambia por unidad de cada predictor?"},
    "paired_t": {"en": "Is the MEAN of the paired differences zero?", "id": "Apakah RATA-RATA selisih berpasangan sama dengan nol?",
                 "ms": "Adakah PURATA perbezaan berpasangan sifar?", "zh": "配对差值的均值是否为零？",
                 "ja": "対応のある差の平均はゼロか？", "es": "¿Es cero la MEDIA de las diferencias pareadas?"},
    "wilcoxon": {"en": "Are positive and negative paired differences equally likely in size? (not the mean difference)",
                 "id": "Apakah selisih positif dan negatif sama besar peluangnya? (bukan selisih rata-rata)",
                 "ms": "Adakah perbezaan positif dan negatif sama kemungkinan saiznya? (bukan purata perbezaan)",
                 "zh": "正负配对差值在大小上是否同样可能？（不是均值差）",
                 "ja": "正と負の差は同程度に起こりやすいか？（平均の差ではない）",
                 "es": "¿Son igualmente probables las diferencias positivas y negativas? (no es la diferencia de medias)"},
}

W = {  # words and sentence templates
    "en": dict(what="What was tested.", data="Data used.", result="Result.", dir="Direction and strength.", cav="Main caveat.",
               n="n = {n} complete case(s)", excl="; {e} row(s) excluded because of missing values.",
               sig="At α = {a} the result is statistically significant.", ns="At α = {a} the result is not statistically significant.",
               pos="positive (both increase together)", neg="negative (one increases as the other decreases)",
               corr="The association is {d} and {s} ({e} = {v}).",
               mean="The mean of '{g}' is higher by {m}; the effect is {s} ({e} = {v}).",
               mw="A random value from '{a}' is larger than one from '{b}' with probability {p}; the effect is {s} ({e} = {v}).",
               kg="The highest {st} is in '{g}'; the effect is {s} ({e} = {v}). This test does not say WHICH groups differ.",
               asc="The association is {s} ({e} = {v}). Compare the row percentages to see which categories drive it.",
               reg="The model explains {r2} of the variance in the outcome (adjusted R² = {adj}). Check each coefficient's sign.",
               gen="{e} = {v} ({s}).", median="median", meanw="mean",
               c_eff="Effect-size labels are Cohen's (1988) conventions, not judgements of practical importance.",
               c_ns="A non-significant result does not prove there is no effect; the sample may be too small.",
               c_corr="Correlation does not imply causation.",
               c_rob="Normality was NOT met; the mean-based test was kept because the robustness conditions held — check the sensitivity result.",
               warn="Warning:", sizes={"negligible": "negligible", "small": "small", "medium": "medium", "large": "large"}),
    "id": dict(what="Apa yang diuji.", data="Data yang dipakai.", result="Hasil.", dir="Arah dan kekuatan.", cav="Catatan utama.",
               n="n = {n} data lengkap", excl="; {e} baris dikeluarkan karena ada nilai kosong.",
               sig="Pada α = {a} hasilnya signifikan secara statistik.", ns="Pada α = {a} hasilnya tidak signifikan secara statistik.",
               pos="positif (keduanya naik bersama)", neg="negatif (satu naik, yang lain turun)",
               corr="Hubungannya {d} dan {s} ({e} = {v}).",
               mean="Rata-rata '{g}' lebih tinggi sebesar {m}; efeknya {s} ({e} = {v}).",
               mw="Nilai acak dari '{a}' lebih besar daripada dari '{b}' dengan peluang {p}; efeknya {s} ({e} = {v}).",
               kg="{st} tertinggi ada di '{g}'; efeknya {s} ({e} = {v}). Uji ini tidak memberi tahu kelompok MANA yang berbeda.",
               asc="Asosiasinya {s} ({e} = {v}). Bandingkan persentase baris untuk melihat kategori mana yang berperan.",
               reg="Model menjelaskan {r2} variasi variabel hasil (adjusted R² = {adj}). Lihat tanda tiap koefisien.",
               gen="{e} = {v} ({s}).", median="Median", meanw="Rata-rata",
               c_eff="Label besar efek mengikuti konvensi Cohen (1988), bukan penilaian kepentingan praktis.",
               c_ns="Hasil tidak signifikan tidak membuktikan tidak ada efek; mungkin sampelnya terlalu kecil.",
               c_corr="Korelasi tidak berarti sebab-akibat.",
               c_rob="Normalitas TIDAK terpenuhi; uji mean tetap dipakai karena syarat robust terpenuhi — cek hasil uji sensitivitas.",
               warn="Peringatan:", sizes={"negligible": "sangat kecil", "small": "kecil", "medium": "sedang", "large": "besar"}),
    "ms": dict(what="Apa yang diuji.", data="Data digunakan.", result="Keputusan.", dir="Arah dan kekuatan.", cav="Kaveat utama.",
               n="n = {n} kes lengkap", excl="; {e} baris dikecualikan kerana nilai hilang.",
               sig="Pada α = {a} keputusan adalah signifikan secara statistik.", ns="Pada α = {a} keputusan tidak signifikan secara statistik.",
               pos="positif (kedua-duanya meningkat bersama)", neg="negatif (satu meningkat, satu lagi menurun)",
               corr="Hubungannya {d} dan {s} ({e} = {v}).",
               mean="Purata '{g}' lebih tinggi sebanyak {m}; kesannya {s} ({e} = {v}).",
               mw="Nilai rawak daripada '{a}' lebih besar daripada '{b}' dengan kebarangkalian {p}; kesannya {s} ({e} = {v}).",
               kg="{st} tertinggi ialah '{g}'; kesannya {s} ({e} = {v}). Ujian ini tidak menunjukkan kumpulan MANA yang berbeza.",
               asc="Perkaitannya {s} ({e} = {v}). Bandingkan peratusan baris untuk melihat kategori yang mempengaruhinya.",
               reg="Model menerangkan {r2} varians hasil (R² terlaras = {adj}). Semak tanda setiap pekali.",
               gen="{e} = {v} ({s}).", median="Median", meanw="Purata",
               c_eff="Label saiz kesan mengikut konvensyen Cohen (1988), bukan penilaian kepentingan praktikal.",
               c_ns="Keputusan tidak signifikan tidak membuktikan tiada kesan; sampel mungkin terlalu kecil.",
               c_corr="Korelasi tidak bermaksud sebab-akibat.",
               c_rob="Normaliti TIDAK dipenuhi; ujian purata dikekalkan kerana syarat keteguhan dipenuhi — semak keputusan sensitiviti.",
               warn="Amaran:", sizes={"negligible": "sangat kecil", "small": "kecil", "medium": "sederhana", "large": "besar"}),
    "zh": dict(what="检验内容。", data="使用的数据。", result="结果。", dir="方向与强度。", cav="主要注意事项。",
               n="n = {n} 个完整个案", excl="；{e} 行因缺失值被排除。",
               sig="在 α = {a} 时结果具有统计显著性。", ns="在 α = {a} 时结果不具有统计显著性。",
               pos="正相关（两者同时增加）", neg="负相关（一个增加另一个减少）",
               corr="该关联为{d}，强度{s}（{e} = {v}）。",
               mean="'{g}' 的均值高出 {m}；效应{s}（{e} = {v}）。",
               mw="来自 '{a}' 的随机值大于来自 '{b}' 的概率为 {p}；效应{s}（{e} = {v}）。",
               kg="最高的{st}在 '{g}'；效应{s}（{e} = {v}）。该检验不说明具体哪些组不同。",
               asc="关联强度{s}（{e} = {v}）。比较行百分比以了解是哪些类别造成的。",
               reg="模型解释了结果变量 {r2} 的方差（调整 R² = {adj}）。请查看各系数的符号。",
               gen="{e} = {v}（{s}）。", median="中位数", meanw="均值",
               c_eff="效应量标签采用 Cohen (1988) 的惯例，并非对实际重要性的判断。",
               c_ns="不显著并不证明没有效应；样本量可能太小。", c_corr="相关不代表因果。",
               c_rob="正态性未满足；因满足稳健性条件而保留均值检验——请查看敏感性结果。",
               warn="警告：", sizes={"negligible": "可忽略", "small": "小", "medium": "中等", "large": "大"}),
    "ja": dict(what="検定した内容。", data="使用データ。", result="結果。", dir="方向と強さ。", cav="主な注意点。",
               n="n = {n} 件の完全なケース", excl="；欠損値のため {e} 行を除外。",
               sig="α = {a} で統計的に有意です。", ns="α = {a} で統計的に有意ではありません。",
               pos="正（両方が一緒に増加）", neg="負（一方が増えると他方が減少）",
               corr="関連は{d}で、強さは{s}です（{e} = {v}）。",
               mean="'{g}' の平均が {m} 高く、効果は{s}です（{e} = {v}）。",
               mw="'{a}' の値が '{b}' の値より大きい確率は {p}、効果は{s}です（{e} = {v}）。",
               kg="最も高い{st}は '{g}' で、効果は{s}です（{e} = {v}）。どの群が異なるかはこの検定ではわかりません。",
               asc="関連の強さは{s}です（{e} = {v}）。どのカテゴリが影響しているか行パーセントを比較してください。",
               reg="モデルは結果の分散の {r2} を説明します（自由度調整済み R² = {adj}）。各係数の符号を確認してください。",
               gen="{e} = {v}（{s}）。", median="中央値", meanw="平均",
               c_eff="効果量の目安は Cohen (1988) の慣例であり、実務上の重要性の判断ではありません。",
               c_ns="有意でないことは効果がないことの証明ではありません。標本が小さすぎる可能性があります。",
               c_corr="相関は因果関係を意味しません。",
               c_rob="正規性は満たされていませんが、頑健性の条件を満たすため平均の検定を維持しました——感度分析の結果を確認してください。",
               warn="警告：", sizes={"negligible": "ごく小さい", "small": "小", "medium": "中", "large": "大"}),
    "es": dict(what="Qué se evaluó.", data="Datos usados.", result="Resultado.", dir="Dirección y fuerza.", cav="Advertencia principal.",
               n="n = {n} casos completos", excl="; {e} fila(s) excluidas por valores faltantes.",
               sig="Con α = {a} el resultado es estadísticamente significativo.", ns="Con α = {a} el resultado no es estadísticamente significativo.",
               pos="positiva (ambas aumentan juntas)", neg="negativa (una aumenta mientras la otra disminuye)",
               corr="La asociación es {d} y {s} ({e} = {v}).",
               mean="La media de '{g}' es mayor en {m}; el efecto es {s} ({e} = {v}).",
               mw="Un valor al azar de '{a}' es mayor que uno de '{b}' con probabilidad {p}; el efecto es {s} ({e} = {v}).",
               kg="La {st} más alta está en '{g}'; el efecto es {s} ({e} = {v}). Esta prueba no dice QUÉ grupos difieren.",
               asc="La asociación es {s} ({e} = {v}). Compare los porcentajes por fila para ver qué categorías la explican.",
               reg="El modelo explica {r2} de la varianza del resultado (R² ajustado = {adj}). Revise el signo de cada coeficiente.",
               gen="{e} = {v} ({s}).", median="mediana", meanw="media",
               c_eff="Las etiquetas del tamaño del efecto siguen las convenciones de Cohen (1988), no juicios de importancia práctica.",
               c_ns="Un resultado no significativo no prueba que no haya efecto; la muestra puede ser pequeña.",
               c_corr="Correlación no implica causalidad.",
               c_rob="No se cumplió la normalidad; se mantuvo la prueba de medias porque se cumplen las condiciones de robustez — revise el resultado de sensibilidad.",
               warn="Advertencia:", sizes={"negligible": "insignificante", "small": "pequeño", "medium": "mediano", "large": "grande"}),
}


def f3(v):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "n/a"
    return f"{v:.3f}"


def method_key(r: Result) -> str:
    return NAME2KEY.get(r.method, "")


def question_text(r: Result, lang: str) -> str:
    key = method_key(r)
    lv = r.extra.get("levels", ["1", "2"])
    tmpl = Q.get(key, {}).get(lang) or Q.get(key, {}).get("en") or r.question
    return tmpl.format(a=lv[0] if lv else "1", b=lv[1] if len(lv) > 1 else "2")


def apa_sentence(r: Result) -> str:
    p = fmt_p(r.p)
    pp = f"p {p}" if p.startswith("<") else f"p = {p}"
    df = f"({r.df})" if r.df else ""
    s = f"{r.method}: {r.statistic_name}{df} = {f3(r.statistic)}, {pp}, N = {r.n_used}"
    if r.effect_name and r.effect_name != r.statistic_name:
        s += f", {r.effect_name} = {f3(r.effect)}"
    if r.ci:
        s += f", {r.ci_label} [{f3(r.ci[0])}, {f3(r.ci[1])}]"
    return s + "."


def explanation(r: Result, alpha: float, warnings: list, robustness_used: bool, lang: str = "en") -> dict:
    """Five required elements (FR-09), in the chosen language."""
    w = W.get(lang, W["en"])
    size = w["sizes"].get(r.effect_label, r.effect_label)
    sig = r.p < alpha
    key = method_key(r)
    e1 = f"**{w['what']}** {question_text(r, lang)}"
    e2 = f"**{w['data']}** " + w["n"].format(n=r.n_used) + (w["excl"].format(e=r.n_excluded) if r.n_excluded else ".")
    p = fmt_p(r.p)
    e3 = (f"**{w['result']}** {r.statistic_name} = {f3(r.statistic)}" + (f", df = {r.df}" if r.df else "")
          + f", p {'' if p.startswith('<') else '= '}{p}. " + (w["sig"] if sig else w["ns"]).format(a=f"{alpha:g}"))
    if key in ("pearson", "spearman", "kendall"):
        e4 = w["corr"].format(d=w["pos"] if r.statistic > 0 else w["neg"], s=size, e=r.effect_name, v=f3(r.effect))
    elif key in ("welch_t", "bootstrap_means", "paired_t"):
        lv = r.extra.get("levels", ["1", "2"])
        md = r.extra.get("mean_diff", r.statistic if key == "bootstrap_means" else np.nan)
        if key == "paired_t":
            md = r.ci and (r.ci[0] + r.ci[1]) / 2
            lv = ["1", "2"]
        higher = lv[0] if (md or 0) > 0 else lv[1] if len(lv) > 1 else lv[0]
        e4 = w["mean"].format(g=higher, m=f3(abs(md)) if md is not None and not np.isnan(md) else "n/a",
                              s=size, e=r.effect_name, v=f3(r.effect))
        if r.ci:
            e4 += f" {r.ci_label}: [{f3(r.ci[0])}, {f3(r.ci[1])}]."
    elif key == "mann_whitney":
        lv = r.extra.get("levels", ["1", "2"])
        e4 = w["mw"].format(a=lv[0], b=lv[1], p=f"{r.extra.get('prob_superiority', np.nan):.2f}", s=size,
                            e=r.effect_name, v=f3(r.effect))
    elif key in ("anova", "welch_anova", "kruskal"):
        col = "median" if key == "kruskal" else "mean"
        top = r.table[col].idxmax() if r.table is not None else "?"
        e4 = w["kg"].format(st=w["median"] if key == "kruskal" else w["meanw"], g=top, s=size, e=r.effect_name, v=f3(r.effect))
    elif key in ("chi_square", "fisher"):
        e4 = w["asc"].format(s=size, e=r.effect_name, v=f3(r.effect))
    elif key == "ols":
        e4 = w["reg"].format(r2=f"{r.effect:.1%}", adj=f3(r.extra.get("adj_r2", np.nan)))
    else:
        e4 = w["gen"].format(e=r.effect_name, v=f3(r.effect), s=size)
    e4 = f"**{w['dir']}** " + e4
    cav = [w["c_eff"]]
    if not sig:
        cav.insert(0, w["c_ns"])
    if key in ("pearson", "spearman", "kendall"):
        cav.insert(0, w["c_corr"])
    if robustness_used:
        cav.insert(0, w["c_rob"])
    if warnings:
        cav.append(w["warn"] + " " + " ".join(warnings))
    e5 = f"**{w['cav']}** " + " ".join(cav)
    return {"what": e1, "n": e2, "result": e3, "direction": e4, "caveat": e5}


def _desc_groups(r: Result, lang):
    if r.table is None or "mean" not in r.table.columns:
        return ""
    parts = []
    for g, row in r.table.iterrows():
        if "Kruskal" in r.method or "Mann" in r.method:
            parts.append(f"{g} (Mdn = {row['median']:.2f})")
        else:
            parts.append(f"{g} (M = {row['mean']:.2f}, SD = {row['sd']:.2f})")
    return ", ".join(parts)


def thesis_paragraph(r: Result, alpha: float, lang: str, labels: dict) -> str:
    """A results paragraph to adapt for a report or thesis chapter (English or Indonesian/Malay)."""
    key = method_key(r)
    p = fmt_p(r.p)
    pp = f"p {p}" if p.startswith("<") else f"p = {p}"
    df = f"({r.df})" if r.df else ""
    stat = f"{r.statistic_name}{df} = {f3(r.statistic)}, {pp}"
    sig = r.p < alpha
    sz_id = W["id"]["sizes"].get(r.effect_label, r.effect_label)
    y, x, g = labels.get("y", ""), labels.get("x", ""), labels.get("group", "")
    groups = _desc_groups(r, lang)
    idl = lang in ("id", "ms")
    if key in ("pearson", "spearman", "kendall"):
        if idl:
            arah = "positif" if r.statistic > 0 else "negatif"
            return (f"Hasil uji {r.method.lower()} menunjukkan {'terdapat' if sig else 'tidak terdapat'} hubungan yang signifikan "
                    f"antara {x} dan {y}, {stat}, N = {r.n_used}. Arah hubungan {arah} dengan kekuatan {sz_id}.")
        return (f"A {r.method.lower()} {'showed a significant' if sig else 'did not show a significant'} association between "
                f"{x} and {y}, {stat}, N = {r.n_used}. The association was {'positive' if r.statistic > 0 else 'negative'} "
                f"and {r.effect_label}.")
    if key in ("welch_t", "mann_whitney", "anova", "welch_anova", "kruskal", "bootstrap_means"):
        eff = f"{r.effect_name} = {f3(r.effect)}"
        if idl:
            obj = "rata-rata" if key in ("welch_t", "anova", "welch_anova", "bootstrap_means") else "distribusi"
            return (f"Hasil {r.method} menunjukkan {'terdapat' if sig else 'tidak terdapat'} perbedaan {obj} {y} yang signifikan "
                    f"berdasarkan {g}: {groups}; {stat}, {eff} (efek {sz_id}).")
        obj = "mean" if key in ("welch_t", "anova", "welch_anova", "bootstrap_means") else "distribution of"
        return (f"A {r.method} {'revealed a significant' if sig else 'revealed no significant'} difference in the {obj} {y} "
                f"across {g}: {groups}; {stat}, {eff} ({r.effect_label} effect).")
    if key in ("chi_square", "fisher"):
        if idl:
            return (f"Uji {r.method} menunjukkan {'terdapat' if sig else 'tidak terdapat'} asosiasi yang signifikan antara {x} dan {y}, "
                    f"{stat}, N = {r.n_used}, {r.effect_name} = {f3(r.effect)} (asosiasi {sz_id}).")
        return (f"A {r.method} {'indicated a significant' if sig else 'indicated no significant'} association between {x} and {y}, "
                f"{stat}, N = {r.n_used}, {r.effect_name} = {f3(r.effect)} ({r.effect_label}).")
    if key == "ols":
        terms = []
        for t_, row in r.table.iterrows():
            if t_ == "(Intercept)":
                continue
            terms.append(f"{t_} (B = {row['B']:.3f}, p {fmt_p(row['p']) if fmt_p(row['p']).startswith('<') else '= ' + fmt_p(row['p'])})")
        if idl:
            return (f"Model regresi linear {'signifikan' if sig else 'tidak signifikan'} dalam memprediksi {y}, F{df} = {f3(r.statistic)}, "
                    f"{pp}, R² = {f3(r.effect)} (adjusted R² = {f3(r.extra.get('adj_r2'))}). Koefisien: {'; '.join(terms)}.")
        return (f"The linear regression model {'significantly' if sig else 'did not significantly'} predict{'ed' if sig else ''} {y}, "
                f"F{df} = {f3(r.statistic)}, {pp}, R² = {f3(r.effect)} (adjusted R² = {f3(r.extra.get('adj_r2'))}). "
                f"Coefficients: {'; '.join(terms)}.")
    return apa_sentence(r)


def transparency_record(r: Result, alpha: float, checks: list, change_log: list, rec_path: list,
                        overridden: bool, recommended: str | None, lang: str = "en") -> pd.DataFrame:
    T = lambda en, id_: L(lang, en, id_)  # noqa: E731
    rows = [
        (T("Method and variant", "Metode dan varian"), f"{r.method} — {r.variant}"),
        (T("Question actually tested", "Pertanyaan yang benar-benar diuji"), question_text(r, lang)),
        (T("Formula", "Rumus"), r.formula),
        (T("Reference", "Referensi"), r.reference),
        (T("Equivalent R call (verification)", "Perintah R setara (verifikasi)"), r.r_equivalent),
        (T("Significance level α", "Taraf signifikansi α"), f"{alpha:g}"),
        (T("n used / excluded", "n dipakai / dikeluarkan"), f"{r.n_used} / {r.n_excluded}"),
        (T("Assumption outcomes", "Hasil cek asumsi"), "; ".join(f"{c.name} [{c.applies_to}]: {c.status}" for c in checks) or "—"),
        (T("Decision path", "Jalur keputusan"), " → ".join(rec_path) or "—"),
        (T("User override", "Diganti pengguna"), (T("Yes — recommended was ", "Ya — rekomendasi awal ") + str(recommended)) if overridden else T("No", "Tidak")),
        (T("Data changes applied", "Perubahan data diterapkan"), str(sum(1 for e in change_log if e.get("changed")))),
        (T("Software", "Perangkat lunak"), f"{C.APP_NAME} {C.APP_VERSION}; Python {platform.python_version()}; "
                                           f"NumPy {np.__version__}; SciPy {scipy.__version__}; pandas {pd.__version__}"),
        (T("Generated", "Dibuat"), datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    return pd.DataFrame(rows, columns=[T("Item", "Item"), T("Value", "Nilai")])
''',
    "report": r'''"""F7 - PDF analysis report (FR-11). Built fully in memory (no temporary files, NFR-04)."""
from __future__ import annotations

import io
from datetime import datetime

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
from reportlab.lib import colors  # noqa: E402
from reportlab.lib.pagesizes import A4  # noqa: E402
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet  # noqa: E402
from reportlab.lib.units import cm  # noqa: E402
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph,  # noqa: E402
                                SimpleDocTemplate, Spacer, Table, TableStyle)

from . import config as C
from .i18n import L

INK = colors.HexColor("#14213D")
ACCENT = colors.HexColor("#1F6FEB")
LIGHT = colors.HexColor("#EEF3FB")


def _styles():
    ss = getSampleStyleSheet()
    ss.add(ParagraphStyle("H1x", parent=ss["Heading1"], textColor=INK, fontSize=18, spaceAfter=6))
    ss.add(ParagraphStyle("H2x", parent=ss["Heading2"], textColor=ACCENT, fontSize=13, spaceBefore=10))
    ss.add(ParagraphStyle("Bodyx", parent=ss["BodyText"], fontSize=9.5, leading=13))
    ss.add(ParagraphStyle("Smallx", parent=ss["BodyText"], fontSize=8, leading=10, textColor=colors.grey))
    ss.add(ParagraphStyle("Cell", parent=ss["BodyText"], fontSize=7.5, leading=9))
    return ss


def _md(s: str) -> str:
    """minimal **bold** -> <b> for reportlab paragraphs"""
    esc = str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    parts = esc.split("**")
    return "".join(f"<b>{p}</b>" if i % 2 else p for i, p in enumerate(parts))


def _table(df: pd.DataFrame, ss, col_widths=None, max_rows=40):
    df = df.copy().head(max_rows)
    def fmt(v):
        if isinstance(v, (float, np.floating)):
            return "n/a" if np.isnan(v) else f"{v:.3f}"
        return str(v)
    data = [[Paragraph(f"<b>{c}</b>", ss["Cell"]) for c in df.columns]]
    data += [[Paragraph(fmt(v).replace("&", "&amp;").replace("<", "&lt;"), ss["Cell"]) for v in row]
             for row in df.itertuples(index=False)]
    t = Table(data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), LIGHT),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#C9D3E3")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    return t


def _fig_to_image(fig, width_cm=15):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=160, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    img = Image(buf)
    ratio = img.imageHeight / img.imageWidth
    img.drawWidth = width_cm * cm
    img.drawHeight = width_cm * cm * ratio
    return img


def chart_for(item: dict):
    """Small matplotlib chart for an analysis item (or None)."""
    kind, data = item.get("chart_kind"), item.get("chart_data")
    if kind is None or data is None:
        return None
    fig, ax = plt.subplots(figsize=(6.5, 3.0))
    ax.spines[["top", "right"]].set_visible(False)
    if kind == "scatter":
        ax.scatter(data["x"], data["y"], s=12, alpha=.7, color="#1F6FEB")
        ax.set_xlabel(data["xl"]), ax.set_ylabel(data["yl"])
    elif kind == "box":
        labels = list(data.keys())
        ax.boxplot([data[k] for k in labels], tick_labels=labels, patch_artist=True,
                   boxprops=dict(facecolor="#DCE8FB", color="#1F6FEB"), medianprops=dict(color="#14213D"))
    elif kind == "bar":
        tab = data
        pct = tab.div(tab.sum(axis=1), axis=0) * 100
        pct.plot(kind="bar", stacked=True, ax=ax, colormap="Blues", edgecolor="white")
        ax.set_ylabel("Row %"), ax.legend(fontsize=7, frameon=False)
        ax.tick_params(axis="x", rotation=0)
    elif kind == "resid":
        ax.scatter(data["fitted"], data["resid"], s=12, alpha=.7, color="#1F6FEB")
        ax.axhline(0, color="#14213D", lw=.8)
        ax.set_xlabel("Fitted"), ax.set_ylabel("Residual")
    fig.tight_layout()
    return _fig_to_image(fig)


def build_pdf(meta: dict, types_df: pd.DataFrame, issues_df: pd.DataFrame, change_log: list,
              analyses: list, lang: str = "en") -> bytes:
    T = lambda en, id_: L(lang, en, id_)  # noqa: E731
    ss = _styles()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.8 * cm, rightMargin=1.8 * cm,
                            topMargin=1.6 * cm, bottomMargin=1.6 * cm, title="SwiftStat analysis report")
    s = []
    s.append(Paragraph(T("SwiftStat — Analysis Report", "SwiftStat — Laporan Analisis"), ss["H1x"]))
    s.append(Paragraph(f"{datetime.now():%Y-%m-%d %H:%M} · {C.APP_NAME} {C.APP_VERSION} · "
                       + T("session-only processing; this report is the only copy of the results.",
                           "diproses hanya selama sesi; laporan ini satu-satunya salinan hasil."), ss["Smallx"]))
    s.append(Spacer(1, 8))
    s.append(Paragraph(T("1. Dataset summary", "1. Ringkasan dataset"), ss["H2x"]))
    md = pd.DataFrame([(k, v) for k, v in meta.items()], columns=["Item", T("Value", "Nilai")])
    s.append(_table(md, ss, [5 * cm, 12 * cm]))
    s.append(Paragraph(T("2. Variable types (confirmed by the user)", "2. Tipe variabel (dikonfirmasi pengguna)"), ss["H2x"]))
    s.append(_table(types_df[["column", "type", "reason"]].rename(columns={"column": T("Column", "Kolom"), "type": T("Type", "Tipe"), "reason": T("Reason", "Alasan")}), ss, [4 * cm, 3 * cm, 10 * cm]))
    s.append(Paragraph(T("3. Data-quality issues and change log", "3. Masalah kualitas data dan log perubahan"), ss["H2x"]))
    if issues_df is not None and len(issues_df):
        s.append(_table(issues_df, ss))
    else:
        s.append(Paragraph(T("No rule-defined issues were detected.", "Tidak ditemukan masalah kualitas data."), ss["Bodyx"]))
    s.append(Spacer(1, 6))
    if change_log:
        s.append(_table(pd.DataFrame(change_log).drop(columns=["changed"], errors="ignore"), ss))
    else:
        s.append(Paragraph(T("No data changes were applied.", "Tidak ada perubahan data."), ss["Bodyx"]))
    for i, a in enumerate(analyses, 1):
        s.append(PageBreak())
        s.append(Paragraph(f"{3 + i}. {a['title']}", ss["H2x"]))
        s.append(Paragraph(_md(a["apa"]), ss["Bodyx"]))
        if a.get("question_change"):
            s.append(Paragraph("<b>" + T("Note on the question tested:", "Catatan tentang pertanyaan yang diuji:") + "</b> " + _md(a["question_change"]), ss["Bodyx"]))
        img = chart_for(a)
        if img is not None:
            s.append(img)
        if a.get("table") is not None:
            t = a["table"].reset_index()
            s.append(_table(t, ss))
        s.append(Spacer(1, 6))
        for k in ("what", "n", "result", "direction", "caveat"):
            s.append(Paragraph(_md(a["explanation"][k]), ss["Bodyx"]))
        if a.get("paragraph"):
            s.append(Spacer(1, 4))
            s.append(Paragraph("<b>" + T("Results paragraph (draft):", "Paragraf hasil (draf):") + "</b> " + _md(a["paragraph"]), ss["Bodyx"]))
        if a.get("sensitivity"):
            s.append(Paragraph("<b>" + T("Sensitivity check:", "Uji sensitivitas:") + "</b> " + _md(a["sensitivity"]), ss["Bodyx"]))
        s.append(Paragraph(T("Assumption checks", "Cek asumsi"), ss["H2x"]))
        s.append(_table(a["checks"], ss, [3.2 * cm, 3 * cm, 2.4 * cm, 8.4 * cm]))
        s.append(KeepTogether([Paragraph(T("Transparency record", "Catatan transparansi"), ss["H2x"]),
                               _table(a["transparency"], ss, [4.5 * cm, 12.5 * cm])]))
    doc.build(s)
    return buf.getvalue()
''',
    "sample": r'''"""Synthetic demo dataset in the spirit of DS-T1 (120 respondents x 12 columns, seeded issues).
Contains no real person's data."""
from __future__ import annotations

import io

import numpy as np
import pandas as pd

SEEDED_ISSUES = [
    "Missing values in 'satisfaction' and 'study_hours' (blank and 'NA')",
    "One duplicated respondent row",
    "Type mismatch in 'gpa' ('3.4a')",
    "Label variants in 'programme' ('industrial engineering ')",
    "Label typo in 'programme' ('Industral Engineering')",
    "Outlier in 'study_hours' (95)",
]


def make_sample(seed: int = 7) -> pd.DataFrame:
    rng = np.random.default_rng(seed)
    n = 120
    prog = rng.choice(["Industrial Engineering", "Information Systems"], n, p=[0.55, 0.45])
    batch = rng.choice(["Batch 2023", "Batch 2024", "Batch 2025"], n)
    tool = rng.choice(["Excel", "SPSS", "Python"], n, p=[0.5, 0.3, 0.2])
    base = np.where(prog == "Industrial Engineering", 0.35, 0.0)
    likert = {}
    for i in range(1, 7):
        latent = rng.normal(base, 1, n)
        likert[f"q{i}"] = np.clip(np.round(3 + latent), 1, 5).astype(int)
    hours = np.round(rng.gamma(4, 2.2, n), 1)
    gpa = np.round(np.clip(2.6 + 0.04 * hours + rng.normal(0, .28, n), 2.0, 4.0), 2)
    sat = np.round(np.mean([likert[f"q{i}"] for i in range(1, 7)], axis=0) * 20 + rng.normal(0, 4, n), 1)
    used_ai = np.where(rng.random(n) < np.where(tool == "Python", .7, .4), "Yes", "No")
    df = pd.DataFrame({
        "respondent_id": [f"R{k:03d}" for k in range(1, n + 1)],
        "programme": prog, "batch": batch, "main_tool": tool,
        **likert,
        "study_hours": hours, "gpa": gpa, "satisfaction": sat, "uses_ai_help": used_ai,
        "comment": rng.choice(["ok", "too many steps", "confusing tests", "need guidance", "fine",
                               "data cleaning is slow", "hard to read output"], n),
    }).astype(str)
    # seeded issues
    df.loc[5, "satisfaction"] = ""
    df.loc[17, "satisfaction"] = "NA"
    df.loc[40, "study_hours"] = ""
    df.loc[22, "gpa"] = "3.4a"
    df.loc[[30, 31], "programme"] = "industrial engineering "
    df.loc[60, "programme"] = "Industral Engineering"
    df.loc[75, "study_hours"] = "95"
    df = pd.concat([df, df.iloc[[10]]], ignore_index=True)  # duplicate row
    df = df.drop(columns=["q6"])  # keep 12 analysable + id + comment within spec
    return df


def sample_csv_bytes() -> bytes:
    buf = io.StringIO()
    make_sample().to_csv(buf, index=False)
    return buf.getvalue().encode("utf-8")
''',
    "reliability": r'''"""Questionnaire scale checks: reliability (Cronbach's alpha) and item validity (item-total r vs r-table).

Common in student survey research: each Likert item is checked against the total score, and the
scale's internal consistency is reported before the items are averaged into one variable.
"""
from __future__ import annotations

import numpy as np
import pandas as pd
from scipy import stats

from .i18n import L


def r_critical(n: int, alpha: float = 0.05) -> float:
    """Two-tailed critical Pearson r for df = n - 2 (the 'r tabel')."""
    df = n - 2
    if df < 1:
        return float("nan")
    t = stats.t.ppf(1 - alpha / 2, df)
    return float(t / np.sqrt(df + t ** 2))


def cronbach_alpha(items: pd.DataFrame) -> float:
    X = items.dropna().to_numpy(float)
    k = X.shape[1]
    if k < 2 or X.shape[0] < 2:
        return float("nan")
    item_var = X.var(axis=0, ddof=1).sum()
    total_var = X.sum(axis=1).var(ddof=1)
    return float(k / (k - 1) * (1 - item_var / total_var)) if total_var > 0 else float("nan")


def alpha_label(a: float, lang: str = "en") -> str:
    """George & Mallery (2003) rule of thumb."""
    if np.isnan(a):
        return "n/a"
    for lim, en, id_ in [(0.9, "excellent", "sangat baik"), (0.8, "good", "baik"), (0.7, "acceptable", "dapat diterima"),
                         (0.6, "questionable", "diragukan"), (0.5, "poor", "buruk")]:
        if a >= lim:
            return L(lang, en, id_)
    return L(lang, "unacceptable", "tidak dapat diterima")


def item_analysis(items: pd.DataFrame, alpha: float = 0.05, corrected: bool = True, lang: str = "en"):
    """Return (summary dict, per-item table). Listwise deletion across the selected items."""
    d = items.apply(pd.to_numeric, errors="coerce").dropna()
    n, k = d.shape
    total = d.sum(axis=1)
    rc = r_critical(n, alpha)
    rows = []
    for c in d.columns:
        rest = total - d[c]
        r_unc = d[c].corr(total)
        r_cor = d[c].corr(rest)
        r_use = r_cor if corrected else r_unc
        a_del = cronbach_alpha(d.drop(columns=[c])) if k > 2 else float("nan")
        rows.append({
            L(lang, "Item", "Item"): c,
            L(lang, "Mean", "Rata-rata"): d[c].mean(),
            L(lang, "r item-total", "r item-total"): r_unc,
            L(lang, "r corrected (item-rest)", "r terkoreksi (item-sisa)"): r_cor,
            L(lang, "r table", "r tabel"): rc,
            L(lang, "Valid?", "Valid?"): L(lang, "Valid", "Valid") if r_use >= rc else L(lang, "Not valid", "Tidak valid"),
            L(lang, "α if item deleted", "α jika item dihapus"): a_del,
        })
    a = cronbach_alpha(d)
    summary = {"n": n, "k": k, "alpha": a, "label": alpha_label(a, lang), "r_table": rc,
               "excluded": len(items) - n}
    return summary, pd.DataFrame(rows)
''',
    "power": r'''"""Sample-size planning (a priori power analysis) and the Slovin formula.

All calculations use exact non-central distributions (t, F, chi-square) and search for the
smallest n reaching the requested power, so results match G*Power to within rounding.
"""
from __future__ import annotations

import math

import numpy as np
from scipy import stats


def n_two_groups(d: float, alpha: float = 0.05, power: float = 0.8, ratio: float = 1.0) -> dict:
    """Two independent groups, two-sided t-test. Returns n per group."""
    for n1 in range(2, 100000):
        n2 = max(2, math.ceil(n1 * ratio))
        df = n1 + n2 - 2
        nc = d * math.sqrt(n1 * n2 / (n1 + n2))
        tc = stats.t.ppf(1 - alpha / 2, df)
        pw = 1 - stats.nct.cdf(tc, df, nc) + stats.nct.cdf(-tc, df, nc)
        if pw >= power:
            return {"n1": n1, "n2": n2, "total": n1 + n2, "power": float(pw)}
    return {}


def n_correlation(r: float, alpha: float = 0.05, power: float = 0.8) -> dict:
    """Pearson correlation, two-sided, Fisher z approximation."""
    z = math.atanh(abs(r))
    za, zb = stats.norm.ppf(1 - alpha / 2), stats.norm.ppf(power)
    n = math.ceil(((za + zb) / z) ** 2 + 3)
    return {"total": n}


def n_anova(f: float, k: int, alpha: float = 0.05, power: float = 0.8) -> dict:
    """One-way ANOVA, k groups, Cohen's f, equal group sizes."""
    for n in range(2, 100000):
        N = n * k
        df1, df2 = k - 1, N - k
        lam = f ** 2 * N
        fc = stats.f.ppf(1 - alpha, df1, df2)
        pw = 1 - stats.ncf.cdf(fc, df1, df2, lam)
        if pw >= power:
            return {"per_group": n, "total": N, "power": float(pw)}
    return {}


def n_chi_square(w: float, df: int, alpha: float = 0.05, power: float = 0.8) -> dict:
    """Chi-square test, Cohen's w."""
    cc = stats.chi2.ppf(1 - alpha, df)
    for N in range(5, 200000):
        pw = 1 - stats.ncx2.cdf(cc, df, w ** 2 * N)
        if pw >= power:
            return {"total": N, "power": float(pw)}
    return {}


def n_regression(f2: float, k: int, alpha: float = 0.05, power: float = 0.8) -> dict:
    """Multiple regression, overall F test, Cohen's f²."""
    for N in range(k + 3, 200000):
        df1, df2 = k, N - k - 1
        fc = stats.f.ppf(1 - alpha, df1, df2)
        pw = 1 - stats.ncf.cdf(fc, df1, df2, f2 * N)
        if pw >= power:
            return {"total": N, "power": float(pw)}
    return {}


def slovin(N: int, e: float) -> int:
    """Slovin formula n = N / (1 + N e²). Widely taught, but it ignores effect size and power."""
    return math.ceil(N / (1 + N * e ** 2))


def power_curve_two_groups(d: float, alpha: float, n_max: int = 200):
    ns = np.arange(4, n_max + 1, 2)
    out = []
    for n1 in ns:
        df = 2 * n1 - 2
        nc = d * math.sqrt(n1 / 2)
        tc = stats.t.ppf(1 - alpha / 2, df)
        out.append(1 - stats.nct.cdf(tc, df, nc) + stats.nct.cdf(-tc, df, nc))
    return ns, np.array(out)
''',
    "insights": r'''"""Smart insights: an exploratory scan of every variable pair, ranked by effect size.

Rank-based measures are used throughout (Spearman ρ, rank-biserial / ε², Cramér's V) so the
scan does not depend on normality. p-values are Holm-adjusted for the number of pairs scanned.
Results are leads for hypotheses, not confirmatory findings.
"""
from __future__ import annotations

import itertools

import numpy as np
import pandas as pd
from scipy import stats

from . import config as C
from .methods import label_eta, label_r, label_v


def holm(p: np.ndarray) -> np.ndarray:
    p = np.asarray(p, float)
    m = len(p)
    order = np.argsort(p)
    adj = np.empty(m)
    running = 0.0
    for i, idx in enumerate(order):
        running = max(running, (m - i) * p[idx])
        adj[idx] = min(1.0, running)
    return adj


def scan(td: pd.DataFrame, types: dict, max_pairs: int = 400) -> pd.DataFrame:
    nums = [c for c, t in types.items() if t in ("numeric", "ordinal") and pd.api.types.is_numeric_dtype(td[c])]
    cats = [c for c, t in types.items() if t == "categorical" and 2 <= td[c].nunique() <= C.MAX_GROUPS]
    rows = []
    for a, b in itertools.combinations(nums, 2):
        d = td[[a, b]].dropna()
        if len(d) < 10 or d[a].nunique() < 2 or d[b].nunique() < 2:
            continue
        rho, p = stats.spearmanr(d[a], d[b])
        rows.append({"kind": "relationship", "a": a, "b": b, "measure": "Spearman ρ", "effect": float(rho),
                     "size": label_r(rho), "p": float(p), "n": len(d), "question": "relationship"})
    for g, y in itertools.product(cats, nums):
        d = td[[g, y]].dropna()
        groups = [v[y].to_numpy(float) for _, v in d.groupby(g) if len(v) >= 3]
        if len(groups) < 2 or len(d) < 10:
            continue
        if len(groups) == 2:
            u, p = stats.mannwhitneyu(groups[0], groups[1], alternative="two-sided")
            eff = 2 * u / (len(groups[0]) * len(groups[1])) - 1
            rows.append({"kind": "difference", "a": g, "b": y, "measure": "rank-biserial r", "effect": float(eff),
                         "size": label_r(eff), "p": float(p), "n": len(d), "question": "difference"})
        else:
            h, p = stats.kruskal(*groups)
            n = sum(len(x) for x in groups)
            e2 = h / ((n ** 2 - 1) / (n + 1))
            rows.append({"kind": "difference", "a": g, "b": y, "measure": "ε²", "effect": float(e2),
                         "size": label_eta(e2), "p": float(p), "n": n, "question": "difference"})
    for a, b in itertools.combinations(cats, 2):
        d = td[[a, b]].dropna()
        tab = pd.crosstab(d[a], d[b])
        if min(tab.shape) < 2 or len(d) < 20:
            continue
        chi2, p, dof, _ = stats.chi2_contingency(tab.to_numpy(), correction=False)
        dmin = min(tab.shape) - 1
        v = np.sqrt(chi2 / (len(d) * dmin))
        rows.append({"kind": "association", "a": a, "b": b, "measure": "Cramér's V", "effect": float(v),
                     "size": label_v(v, dmin), "p": float(p), "n": len(d), "question": "association"})
    if not rows:
        return pd.DataFrame()
    out = pd.DataFrame(rows[:max_pairs])
    out["p_holm"] = holm(out["p"].to_numpy())
    # comparable strength score on the r scale
    out["strength"] = np.where(out["measure"].eq("ε²"), np.sqrt(out["effect"].clip(lower=0)), out["effect"].abs())
    return out.sort_values("strength", ascending=False).reset_index(drop=True)
''',
    "ui_text": r'''"""User-interface text. Each entry: (English, Indonesian, Malay, Chinese, Japanese, Spanish)."""

UI = {
    # ---------------------------------------------------------------- v0.6 interface
    "nav_tools": ("Tools", "Alat bantu", "Alatan", "工具", "ツール", "Herramientas"),
    "settings": ("Settings", "Pengaturan", "Tetapan", "设置", "設定", "Ajustes"),
    "dataset_card": ("Active dataset", "Dataset aktif", "Set data aktif", "当前数据集", "使用中のデータ", "Datos activos"),
    "no_file": ("No dataset loaded yet", "Belum ada dataset", "Belum ada set data", "尚未加载数据", "データ未読み込み", "Aún no hay datos"),
    "hero_eyebrow": ("Guided statistics for students", "Statistik terpandu untuk mahasiswa", "Statistik berpandu untuk pelajar", "面向学生的引导式统计", "学生のためのガイド付き統計", "Estadística guiada para estudiantes"),
    "hero_title": ("Statistics that guide you.<br>Results you can defend.", "Statistik yang memandu.<br>Hasil yang bisa dipertanggungjawabkan.",
                   "Statistik yang membimbing.<br>Hasil yang boleh dipertahankan.", "引导你的统计，<br>经得起推敲的结果。", "あなたを導く統計。<br>説明できる結果。",
                   "Estadística que te guía.<br>Resultados que puedes defender."),
    "f1_t": ("Clean data, with your consent", "Data bersih, dengan persetujuanmu", "Data bersih, dengan persetujuan anda", "经你同意的数据清理", "同意に基づくデータ整備", "Datos limpios, con tu consentimiento"),
    "f1_d": ("Issues found automatically; every fix previewed and logged.", "Masalah terdeteksi otomatis; setiap perbaikan ada pratinjau dan tercatat.",
             "Isu dikesan automatik; setiap pembetulan dipratonton dan direkod.", "自动发现问题；每项修改都可预览并记录。", "問題を自動検出。修正はすべてプレビューと記録付き。",
             "Problemas detectados automáticamente; cada cambio se previsualiza y registra."),
    "f2_t": ("The right test, explained", "Uji yang tepat, dengan alasannya", "Ujian yang tepat, dengan sebabnya", "合适的检验，附带理由", "適切な検定とその理由", "La prueba correcta, explicada"),
    "f2_d": ("Decision path, assumption checks and a warning when a test changes your question.",
             "Jalur keputusan, cek asumsi, dan peringatan bila uji mengubah pertanyaanmu.",
             "Laluan keputusan, semakan andaian dan amaran jika ujian mengubah soalan anda.",
             "决策路径、假设检验，以及检验改变研究问题时的提醒。", "判断経路、前提条件のチェック、問いが変わる場合の警告。",
             "Ruta de decisión, supuestos verificados y aviso cuando la prueba cambia tu pregunta."),
    "f3_t": ("Results you can report", "Hasil siap dilaporkan", "Hasil sedia dilaporkan", "可直接写入报告的结果", "そのまま報告できる結果", "Resultados listos para informar"),
    "f3_d": ("Plain-language explanation, APA sentence, results paragraph and a PDF report.",
             "Penjelasan bahasa sederhana, kalimat APA, paragraf hasil, dan laporan PDF.",
             "Penerangan bahasa mudah, ayat APA, perenggan hasil dan laporan PDF.",
             "通俗解释、APA 句子、结果段落和 PDF 报告。", "平易な説明、APA 形式の文、結果の段落、PDF レポート。",
             "Explicación sencilla, frase APA, párrafo de resultados e informe PDF."),
    "f4_t": ("Private and free", "Privat dan gratis", "Peribadi dan percuma", "私密且免费", "プライベートで無料", "Privado y gratis"),
    "f4_d": ("Session-only processing. No account, no storage, Rp 0.", "Data hanya diproses selama sesi. Tanpa akun, tanpa penyimpanan, Rp 0.",
             "Data hanya diproses semasa sesi. Tanpa akaun, tanpa simpanan, Rp 0.", "仅在会话中处理数据。无需账号，不存储，免费。",
             "セッション中のみ処理。アカウント不要・保存なし・無料。", "Procesamiento solo durante la sesión. Sin cuenta ni almacenamiento, gratis."),
    "start_title": ("Start your analysis", "Mulai analisis", "Mulakan analisis", "开始分析", "分析を始める", "Comienza tu análisis"),
    "file_options": ("File options", "Opsi file", "Pilihan fail", "文件选项", "ファイル設定", "Opciones del archivo"),
    "preview": ("Preview (first 30 rows)", "Pratinjau (30 baris pertama)", "Pratonton (30 baris pertama)", "预览（前 30 行）", "プレビュー（先頭30行）", "Vista previa (30 primeras filas)"),
    "progress_lbl": ("Your progress", "Progres kamu", "Kemajuan anda", "你的进度", "進捗", "Tu progreso"),
    # ---------------------------------------------------------------- sidebar / global
    "tagline_short": ("From raw dataset to an explained, reportable result.", "Dari dataset mentah sampai hasil yang dijelaskan dan siap dilaporkan.",
                      "Daripada set data mentah kepada keputusan yang diterangkan dan sedia dilaporkan.", "从原始数据到有解释、可报告的结果。",
                      "生データから、説明付きで報告できる結果まで。", "De datos sin procesar a un resultado explicado y listo para informar."),
    "language": ("Language", "Bahasa", "Bahasa", "语言", "言語", "Idioma"),
    "theme": ("Theme", "Tema", "Tema", "主题", "テーマ", "Tema"),
    "dark_hint": ("Light / dark mode: menu ⋮ → Settings → Theme.", "Mode terang/gelap: menu ⋮ → Settings → Theme.",
                  "Mod cerah/gelap: menu ⋮ → Settings → Theme.", "浅色/深色模式：菜单 ⋮ → Settings → Theme。",
                  "ライト/ダーク：メニュー ⋮ → Settings → Theme。", "Modo claro/oscuro: menú ⋮ → Settings → Theme."),
    "workflow": ("Workflow", "Alur kerja", "Aliran kerja", "流程", "ワークフロー", "Flujo de trabajo"),
    "alpha": ("Significance level α", "Taraf signifikansi α", "Aras keertian α", "显著性水平 α", "有意水準 α", "Nivel de significancia α"),
    "alpha_help": ("Default 0.05. Shown in every result.", "Default 0,05. Ditampilkan di setiap hasil.", "Lalai 0.05. Dipaparkan dalam setiap keputusan.",
                   "默认 0.05，显示在每个结果中。", "既定は 0.05。すべての結果に表示されます。", "Por defecto 0,05. Se muestra en cada resultado."),
    "rows_cols": ("Rows × columns", "Baris × kolom", "Baris × lajur", "行 × 列", "行 × 列", "Filas × columnas"),
    "session_only": ("Session-only data · auto-clear after {m} min idle", "Data hanya di sesi · terhapus otomatis setelah {m} menit diam",
                     "Data sesi sahaja · dipadam automatik selepas {m} minit tidak aktif", "仅限会话的数据 · 空闲 {m} 分钟后自动清除",
                     "セッション内のみ · {m} 分操作がないと自動削除", "Datos solo de sesión · se borran tras {m} min de inactividad"),
    "clear_now": ("Clear my data now", "Hapus data saya sekarang", "Padam data saya sekarang", "立即清除我的数据", "今すぐデータを削除", "Borrar mis datos ahora"),
    "cleared_idle": ("Your data was cleared after {m} minutes of inactivity (privacy rule).", "Data Anda dihapus setelah {m} menit tidak aktif (aturan privasi).",
                     "Data anda dipadam selepas {m} minit tidak aktif (peraturan privasi).", "因 {m} 分钟无操作，您的数据已被清除（隐私规则）。",
                     "{m} 分間操作がなかったためデータを削除しました（プライバシー規則）。", "Sus datos se borraron tras {m} minutos de inactividad (regla de privacidad)."),
    "cleared_manual": ("Your data and results were removed from this session.", "Data dan hasil Anda sudah dihapus dari sesi ini.",
                       "Data dan keputusan anda telah dibuang daripada sesi ini.", "您的数据和结果已从本会话中删除。",
                       "データと結果をこのセッションから削除しました。", "Sus datos y resultados se eliminaron de esta sesión."),
    "step_of": ("Step {n} of {total}", "Langkah {n} dari {total}", "Langkah {n} daripada {total}", "第 {n} 步，共 {total} 步", "ステップ {n} / {total}", "Paso {n} de {total}"),
    "nav_upload": ("Upload", "Upload data", "Muat naik", "上传", "アップロード", "Subir datos"),
    "nav_variables": ("Variables", "Variabel", "Pemboleh ubah", "变量", "変数", "Variables"),
    "nav_quality": ("Data quality", "Kualitas data", "Kualiti data", "数据质量", "データ品質", "Calidad de datos"),
    "nav_explore": ("Explore", "Eksplorasi", "Teroka", "探索", "探索", "Explorar"),
    "nav_reliability": ("Reliability & validity", "Reliabilitas & validitas", "Kebolehpercayaan & kesahan", "信度与效度", "信頼性と妥当性", "Fiabilidad y validez"),
    "nav_insights": ("Smart insights", "Insight otomatis", "Wawasan pintar", "智能洞察", "スマートインサイト", "Hallazgos inteligentes"),
    "nav_analyse": ("Analyse", "Analisis", "Analisis", "分析", "分析", "Analizar"),
    "nav_report": ("Report", "Laporan", "Laporan", "报告", "レポート", "Informe"),
    "nav_samplesize": ("Sample size", "Ukuran sampel", "Saiz sampel", "样本量", "サンプルサイズ", "Tamaño de muestra"),
    "nav_guide": ("Test guide", "Panduan uji", "Panduan ujian", "检验指南", "検定ガイド", "Guía de pruebas"),
    "nav_privacy": ("Privacy & performance", "Privasi & performa", "Privasi & prestasi", "隐私与性能", "プライバシーと性能", "Privacidad y rendimiento"),
    "need_upload": ("Upload a file first.", "Upload file terlebih dahulu.", "Muat naik fail dahulu.", "请先上传文件。", "まずファイルをアップロードしてください。", "Primero suba un archivo."),
    "need_types": ("Confirm variable types first (step 2).", "Konfirmasi tipe variabel dulu (langkah 2).", "Sahkan jenis pemboleh ubah dahulu (langkah 2).",
                   "请先确认变量类型（第 2 步）。", "先に変数の型を確定してください（ステップ 2）。", "Primero confirme los tipos de variable (paso 2)."),
    "go_upload": ("Go to Upload", "Ke langkah Upload", "Ke langkah Muat naik", "前往上传", "アップロードへ", "Ir a Subir"),
    "go_variables": ("Go to step 2: Variables", "Ke langkah 2: Variabel", "Ke langkah 2: Pemboleh ubah", "前往第 2 步：变量", "ステップ 2：変数へ", "Ir al paso 2: Variables"),
    "nav_back": ("Back", "Kembali", "Kembali", "上一步", "戻る", "Atrás"),
    "nav_next": ("Next: {step}", "Berikutnya: {step}", "Seterusnya: {step}", "下一步：{step}", "次へ：{step}", "Siguiente: {step}"),
    "upload_limit": ("CSV or XLSX · max 5 MB · up to 10,000 rows × 50 columns", "CSV atau XLSX · maks 5 MB · hingga 10.000 baris × 50 kolom",
                     "CSV atau XLSX · maks 5 MB · sehingga 10,000 baris × 50 lajur", "CSV 或 XLSX · 最大 5 MB · 最多 10,000 行 × 50 列",
                     "CSV または XLSX · 最大 5 MB · 最大 10,000 行 × 50 列", "CSV o XLSX · máx. 5 MB · hasta 10.000 filas × 50 columnas"),
    "rel_overview": ("All scales detected from item names", "Semua skala yang terdeteksi dari nama item", "Semua skala dikesan daripada nama item",
                     "根据题项名称识别的全部量表", "項目名から検出した全尺度", "Todas las escalas detectadas por el nombre de los ítems"),
    "rel_scale": ("Scale to analyse", "Skala yang dianalisis", "Skala untuk dianalisis", "要分析的量表", "分析する尺度", "Escala a analizar"),
    "rel_custom": ("Custom selection", "Pilih sendiri", "Pilihan sendiri", "自定义", "カスタム", "Selección propia"),
    "rel_scale_col": ("Scale", "Skala", "Skala", "量表", "尺度", "Escala"),
    "rel_label_col": ("Reliability", "Reliabilitas", "Kebolehpercayaan", "信度", "信頼性", "Fiabilidad"),
    "rel_valid_col": ("Valid items", "Item valid", "Item sah", "有效题项", "有効項目", "Ítems válidos"),
    "nav_lobby": ("Home", "Beranda", "Laman utama", "首页", "ホーム", "Inicio"),
    "yes": ("Yes", "Ya", "Ya", "是", "はい", "Sí"),
    "no": ("No", "Tidak", "Tidak", "否", "いいえ", "No"),
    "auto": ("Auto-detect", "Deteksi otomatis", "Kesan automatik", "自动检测", "自動検出", "Detección automática"),
    "confirm": ("Confirm", "Konfirmasi", "Sahkan", "确认", "確定", "Confirmar"),
    "remove": ("Remove", "Hapus", "Buang", "移除", "削除", "Quitar"),
    "excluded": ("excluded", "dikeluarkan", "dikecualikan", "已排除", "除外", "excluidos"),
    "variable": ("Variable", "Variabel", "Pemboleh ubah", "变量", "変数", "Variable"),
    "rows": ("Rows", "Baris", "Baris", "行", "行", "Filas"),
    "columns": ("Columns", "Kolom", "Lajur", "列", "列", "Columnas"),
    "file": ("File", "File", "Fail", "文件", "ファイル", "Archivo"),
    "mean": ("Mean", "Rata-rata", "Purata", "均值", "平均", "Media"),
    "sum": ("Sum", "Jumlah", "Jumlah", "总和", "合計", "Suma"),
    "size_negligible": ("negligible", "sangat kecil", "sangat kecil", "可忽略", "ごく小さい", "insignificante"),
    "size_small": ("small", "kecil", "kecil", "小", "小", "pequeño"),
    "size_medium": ("medium", "sedang", "sederhana", "中等", "中", "mediano"),
    "size_large": ("large", "besar", "besar", "大", "大", "grande"),
    # ---------------------------------------------------------------- upload
    "hero_text": ("Upload a dataset → confirm variable types → fix data-quality issues with your approval → get a recommended test with assumptions checked → read a plain-language explanation → download a report.",
                  "Upload dataset → konfirmasi tipe variabel → perbaiki masalah data dengan persetujuan Anda → dapat rekomendasi uji yang asumsinya sudah dicek → baca penjelasan bahasa sederhana → unduh laporan.",
                  "Muat naik set data → sahkan jenis pemboleh ubah → betulkan isu data dengan kelulusan anda → dapatkan cadangan ujian dengan andaian disemak → baca penerangan mudah → muat turun laporan.",
                  "上传数据 → 确认变量类型 → 经您确认后修正数据问题 → 获得已检验假设的推荐检验 → 阅读通俗解释 → 下载报告。",
                  "データをアップロード → 変数の型を確定 → 承認のうえデータの問題を修正 → 前提を確認した推奨検定 → わかりやすい説明 → レポートをダウンロード。",
                  "Suba datos → confirme tipos de variable → corrija problemas con su aprobación → obtenga una prueba recomendada con supuestos verificados → lea una explicación sencilla → descargue el informe."),
    "chip_1": ("No coding", "Tanpa coding", "Tanpa pengekodan", "无需编程", "コード不要", "Sin programar"),
    "chip_2": ("Every step explained", "Setiap langkah dijelaskan", "Setiap langkah diterangkan", "每一步都有解释", "全ステップに説明", "Cada paso explicado"),
    "chip_3": ("Verified statistics", "Statistik terverifikasi", "Statistik disahkan", "经过验证的统计", "検証済みの統計", "Estadística verificada"),
    "chip_4": ("Free · private", "Gratis · privat", "Percuma · peribadi", "免费 · 私密", "無料 · プライベート", "Gratis · privado"),
    "privacy_title": ("Privacy notice.", "Pemberitahuan privasi.", "Notis privasi.", "隐私声明。", "プライバシー通知。", "Aviso de privacidad."),
    "privacy_text": ("Your file is processed only for this session. It is never written to disk or sent to other services, and it is removed when you close the tab, press Clear my data, or after {m} minutes of inactivity. Do not upload names, phone numbers, student IDs or other personal data unless you are authorised to.",
                     "File Anda hanya diproses selama sesi ini. File tidak disimpan ke disk atau dikirim ke layanan lain, dan dihapus saat tab ditutup, tombol Hapus data ditekan, atau setelah {m} menit tidak aktif. Jangan upload nama, nomor HP, NIM atau data pribadi lain tanpa izin (UU PDP No. 27/2022).",
                     "Fail anda hanya diproses untuk sesi ini. Ia tidak disimpan ke cakera atau dihantar ke perkhidmatan lain, dan dibuang apabila tab ditutup, butang Padam data ditekan, atau selepas {m} minit tidak aktif. Jangan muat naik nama, nombor telefon, ID pelajar atau data peribadi lain tanpa kebenaran.",
                     "您的文件仅在本会话中处理，不会写入磁盘或发送给其他服务；关闭标签页、点击“清除数据”或空闲 {m} 分钟后即被删除。未经授权请勿上传姓名、电话、学号等个人数据。",
                     "ファイルはこのセッション中だけ処理され、ディスクへの保存や他サービスへの送信は行いません。タブを閉じる、データ削除を押す、または {m} 分間操作がないと削除されます。許可なく氏名・電話番号・学籍番号などの個人情報をアップロードしないでください。",
                     "Su archivo se procesa solo durante esta sesión. No se guarda en disco ni se envía a otros servicios, y se elimina al cerrar la pestaña, pulsar Borrar datos o tras {m} minutos de inactividad. No suba nombres, teléfonos, IDs de estudiante u otros datos personales sin autorización."),
    "upload_label": ("Upload a .csv or .xlsx file (max {mb} MB)", "Upload file .csv atau .xlsx (maks {mb} MB)", "Muat naik fail .csv atau .xlsx (maks {mb} MB)",
                     "上传 .csv 或 .xlsx 文件（最大 {mb} MB）", ".csv または .xlsx をアップロード（最大 {mb} MB）", "Suba un archivo .csv o .xlsx (máx. {mb} MB)"),
    "no_data": ("No data at hand?", "Belum punya data?", "Tiada data?", "手头没有数据？", "データがない場合", "¿No tiene datos?"),
    "try_demo": ("Try the demo dataset", "Coba dataset demo", "Cuba set data demo", "试用示例数据", "デモデータを試す", "Probar datos de demostración"),
    "accepts_title": ("What does SwiftStat accept?", "File apa yang diterima?", "Apa yang diterima SwiftStat?", "SwiftStat 接受哪些文件？", "対応ファイル", "¿Qué acepta SwiftStat?"),
    "accepts_body": ("- .csv (comma or semicolon, UTF-8) and .xlsx (one sheet)\n- One header row within rows 1–10, no merged header cells\n- {rmin}–{rmax} rows, {cmin}–{cmax} columns, ≤ {mb} MB\n- One observation (e.g. respondent) per row",
                     "- .csv (koma atau titik koma, UTF-8) dan .xlsx (satu sheet)\n- Satu baris judul di baris 1–10, tanpa sel judul yang di-merge\n- {rmin}–{rmax} baris, {cmin}–{cmax} kolom, ≤ {mb} MB\n- Satu observasi (mis. responden) per baris",
                     "- .csv (koma atau koma bertitik, UTF-8) dan .xlsx (satu helaian)\n- Satu baris tajuk dalam baris 1–10, tiada sel tajuk bergabung\n- {rmin}–{rmax} baris, {cmin}–{cmax} lajur, ≤ {mb} MB\n- Satu pemerhatian (cth. responden) setiap baris",
                     "- .csv（逗号或分号，UTF-8）和 .xlsx（单个工作表）\n- 第 1–10 行内有一行表头，表头不能合并单元格\n- {rmin}–{rmax} 行，{cmin}–{cmax} 列，≤ {mb} MB\n- 每行一个观测（如一位受访者）",
                     "- .csv（カンマまたはセミコロン、UTF-8）と .xlsx（1シート）\n- 1〜10 行目に見出し行が1行、見出しのセル結合なし\n- {rmin}〜{rmax} 行、{cmin}〜{cmax} 列、{mb} MB 以下\n- 1行に1観測（例：回答者1人）",
                     "- .csv (coma o punto y coma, UTF-8) y .xlsx (una hoja)\n- Una fila de encabezado entre las filas 1–10, sin celdas combinadas\n- {rmin}–{rmax} filas, {cmin}–{cmax} columnas, ≤ {mb} MB\n- Una observación (p. ej. encuestado) por fila"),
    "sheet": ("Sheet", "Sheet", "Helaian", "工作表", "シート", "Hoja"),
    "delimiter": ("Delimiter", "Pemisah", "Pemisah", "分隔符", "区切り文字", "Delimitador"),
    "header_row": ("Header row", "Baris judul", "Baris tajuk", "表头行", "見出し行", "Fila de encabezado"),
    "load_file": ("Load file", "Muat file", "Muatkan fail", "加载文件", "読み込む", "Cargar archivo"),
    "loaded": ("File loaded", "File dimuat", "Fail dimuatkan", "文件已加载", "読み込み完了", "Archivo cargado"),
    "next_step": ("Next step", "Langkah berikutnya", "Langkah seterusnya", "下一步", "次の対応", "Siguiente paso"),
    "renamed": ("Renamed columns", "Kolom yang diganti nama", "Lajur dinamakan semula", "已重命名的列", "名前を変更した列", "Columnas renombradas"),
    "seeded_title": ("Seeded issues in the demo file", "Masalah yang sengaja ditanam di file demo", "Isu yang ditanam dalam fail demo", "示例文件中预设的问题",
                     "デモファイルに仕込んだ問題", "Problemas sembrados en el archivo demo"),
    "continue_to": ("Continue to {step}", "Lanjut ke {step}", "Teruskan ke {step}", "继续：{step}", "{step} へ進む", "Continuar a {step}"),
    # ---------------------------------------------------------------- variables
    "vars_title": ("Confirm variable types", "Konfirmasi tipe variabel", "Sahkan jenis pemboleh ubah", "确认变量类型", "変数の型を確定", "Confirmar tipos de variable"),
    "vars_sub": ("SwiftStat suggests a type for each column using explicit rules. Correct anything that is wrong — no analysis runs until you confirm.",
                 "SwiftStat menyarankan tipe untuk setiap kolom dengan aturan yang jelas. Perbaiki yang salah — analisis baru berjalan setelah Anda konfirmasi.",
                 "SwiftStat mencadangkan jenis bagi setiap lajur menggunakan peraturan jelas. Betulkan yang salah — analisis hanya berjalan selepas anda sahkan.",
                 "SwiftStat 按明确规则为每列建议类型。请更正错误——确认之前不会进行分析。",
                 "SwiftStat は明確なルールで各列の型を提案します。誤りを修正してください。確定するまで分析は行いません。",
                 "SwiftStat sugiere un tipo para cada columna con reglas explícitas. Corrija lo incorrecto: no se analiza nada hasta que confirme."),
    "col_column": ("Column", "Kolom", "Lajur", "列", "列", "Columna"),
    "col_suggested": ("Suggested", "Saran", "Cadangan", "建议", "提案", "Sugerido"),
    "col_choice": ("Your choice", "Pilihan Anda", "Pilihan anda", "您的选择", "選択", "Su elección"),
    "col_reason": ("Why (rule applied)", "Alasan (aturan)", "Sebab (peraturan)", "原因（所用规则）", "理由（適用ルール）", "Motivo (regla)"),
    "col_missing": ("Missing", "Kosong", "Hilang", "缺失", "欠損", "Faltantes"),
    "col_examples": ("Examples", "Contoh", "Contoh", "示例", "例", "Ejemplos"),
    "col_type": ("Type", "Tipe", "Jenis", "类型", "型", "Tipo"),
    "confirm_types": ("Confirm types", "Konfirmasi tipe", "Sahkan jenis", "确认类型", "型を確定", "Confirmar tipos"),
    "type_reclassified": ("Type reclassified", "Tipe diubah", "Jenis dikelaskan semula", "类型已更改", "型を変更", "Tipo reclasificado"),
    "no_interp": ("No (interpretation)", "Tidak (interpretasi)", "Tidak (tafsiran)", "否（解释层面）", "いいえ（解釈のみ）", "No (interpretación)"),
    "changed_types": ("{n} type(s) changed from the suggestion; changes are recorded in the transparency record.",
                      "{n} tipe diubah dari saran; perubahan dicatat di catatan transparansi.", "{n} jenis diubah daripada cadangan; perubahan direkodkan.",
                      "{n} 个类型与建议不同；更改已记录。", "{n} 件の型を提案から変更。変更は記録されます。", "{n} tipo(s) cambiado(s) respecto a la sugerencia; se registran los cambios."),
    "rules_title": ("Classification rules", "Aturan klasifikasi", "Peraturan klasifikasi", "分类规则", "分類ルール", "Reglas de clasificación"),
    "rules_body": ("| Type | Rule | Used for |\n|---|---|---|\n| Numeric | ≥ 95% parse as numbers | mean-based methods |\n| Ordinal | whole numbers with {omin}–{omax} distinct values (Likert) | rank-based methods |\n| Categorical | 2–{cmax} distinct labels | groups, association |\n| Date | ≥ 95% parse as dates | descriptives |\n| Identifier / free text | many unique text values | excluded |",
                   "| Tipe | Aturan | Dipakai untuk |\n|---|---|---|\n| Numerik | ≥ 95% terbaca sebagai angka | metode berbasis mean |\n| Ordinal | bilangan bulat dengan {omin}–{omax} nilai berbeda (Likert) | metode berbasis rank |\n| Kategorik | 2–{cmax} label berbeda | kelompok, asosiasi |\n| Tanggal | ≥ 95% terbaca sebagai tanggal | deskriptif |\n| ID / teks bebas | banyak teks unik | tidak dianalisis |",
                   "| Jenis | Peraturan | Digunakan untuk |\n|---|---|---|\n| Numerik | ≥ 95% dibaca sebagai nombor | kaedah berasaskan purata |\n| Ordinal | integer dengan {omin}–{omax} nilai berbeza (Likert) | kaedah berasaskan pangkat |\n| Kategori | 2–{cmax} label berbeza | kumpulan, perkaitan |\n| Tarikh | ≥ 95% dibaca sebagai tarikh | deskriptif |\n| ID / teks bebas | banyak teks unik | dikecualikan |",
                   "| 类型 | 规则 | 用途 |\n|---|---|---|\n| 数值 | ≥ 95% 可解析为数字 | 基于均值的方法 |\n| 有序 | 整数且有 {omin}–{omax} 个不同值（李克特） | 基于秩的方法 |\n| 分类 | 2–{cmax} 个不同标签 | 分组、关联 |\n| 日期 | ≥ 95% 可解析为日期 | 描述统计 |\n| 标识/自由文本 | 大量唯一文本 | 排除 |",
                   "| 型 | ルール | 用途 |\n|---|---|---|\n| 数値 | 95% 以上が数値 | 平均ベースの手法 |\n| 順序 | {omin}〜{omax} 種類の整数（リッカート） | 順位ベースの手法 |\n| カテゴリ | 2〜{cmax} 種類のラベル | 群、関連 |\n| 日付 | 95% 以上が日付 | 記述統計 |\n| ID／自由記述 | 一意のテキストが多い | 除外 |",
                   "| Tipo | Regla | Uso |\n|---|---|---|\n| Numérico | ≥ 95% se leen como números | métodos basados en medias |\n| Ordinal | enteros con {omin}–{omax} valores distintos (Likert) | métodos de rangos |\n| Categórico | 2–{cmax} etiquetas distintas | grupos, asociación |\n| Fecha | ≥ 95% se leen como fechas | descriptivos |\n| ID / texto libre | muchos textos únicos | excluido |"),
    # ---------------------------------------------------------------- quality
    "qual_title": ("Data quality check", "Cek kualitas data", "Semakan kualiti data", "数据质量检查", "データ品質チェック", "Revisión de calidad de datos"),
    "qual_sub": ("Nothing changes until you confirm an option; every decision is logged.", "Tidak ada yang berubah sebelum Anda konfirmasi; setiap keputusan dicatat.",
                 "Tiada perubahan sehingga anda sahkan; setiap keputusan direkodkan.", "在您确认之前不会更改任何内容；每个决定都会被记录。",
                 "確定するまで何も変更しません。すべての判断は記録されます。", "Nada cambia hasta que confirme una opción; cada decisión se registra."),
    "health": ("Data health score", "Skor kesehatan data", "Skor kesihatan data", "数据健康分", "データ健全性スコア", "Salud de los datos"),
    "health_help": ("Share of cells not involved in an open issue (outliers not counted).", "Persentase sel yang tidak terkena masalah terbuka (outlier tidak dihitung).",
                    "Peratusan sel yang tidak terlibat isu terbuka (outlier tidak dikira).", "未涉及未解决问题的单元格比例（不计异常值）。",
                    "未解決の問題に関係しないセルの割合（外れ値は除く）。", "Proporción de celdas sin problemas abiertos (sin contar atípicos)."),
    "issues_found": ("Issues found", "Masalah ditemukan", "Isu ditemui", "发现的问题", "検出した問題", "Problemas encontrados"),
    "still_open": ("Still open", "Belum ditangani", "Masih terbuka", "未处理", "未対応", "Pendientes"),
    "changes_applied": ("Changes applied", "Perubahan diterapkan", "Perubahan dibuat", "已应用更改", "適用した変更", "Cambios aplicados"),
    "typo_manual": ("Possible typos are never merged in bulk — review each one.", "Kemungkinan salah ketik tidak digabung massal — cek satu per satu.",
                    "Kemungkinan salah taip tidak digabung sekali gus — semak satu demi satu.", "疑似拼写错误不会批量合并——请逐个检查。",
                    "誤字の可能性は一括では統合しません。1件ずつ確認してください。", "Las posibles erratas nunca se combinan en bloque: revise cada una."),
    "apply_defaults": ("Apply the safe default to all open issues", "Terapkan pilihan aman ke semua masalah", "Guna pilihan selamat untuk semua isu",
                       "对所有未处理问题应用安全默认选项", "すべての未対応の問題に安全な既定を適用", "Aplicar la opción segura a todos los problemas"),
    "no_issues": ("No rule-defined issues were found.", "Tidak ditemukan masalah kualitas data.", "Tiada isu ditemui.", "未发现规则定义的问题。", "ルール上の問題は見つかりませんでした。", "No se encontraron problemas."),
    "row_in_file": ("Row in file", "Baris di file", "Baris dalam fail", "文件中的行", "ファイル内の行", "Fila en el archivo"),
    "decision_recorded": ("Decision recorded", "Keputusan dicatat", "Keputusan direkodkan", "已记录决定", "判断を記録", "Decisión registrada"),
    "how_handle": ("How should SwiftStat handle this?", "Bagaimana SwiftStat menanganinya?", "Bagaimana SwiftStat patut mengendalikannya?",
                   "SwiftStat 应如何处理？", "どのように処理しますか？", "¿Cómo debe tratarlo SwiftStat?"),
    "change_log": ("Change log", "Log perubahan", "Log perubahan", "更改日志", "変更ログ", "Registro de cambios"),
    "dl_log": ("Change log (CSV)", "Log perubahan (CSV)", "Log perubahan (CSV)", "更改日志 (CSV)", "変更ログ (CSV)", "Registro de cambios (CSV)"),
    "dl_clean": ("Cleaned dataset (CSV)", "Dataset bersih (CSV)", "Set data bersih (CSV)", "清洗后的数据 (CSV)", "クリーニング済みデータ (CSV)", "Datos depurados (CSV)"),
    "no_decisions": ("No decisions yet.", "Belum ada keputusan.", "Belum ada keputusan.", "尚无决定。", "まだ判断はありません。", "Aún no hay decisiones."),
    # ---------------------------------------------------------------- explore
    "exp_title": ("Explore your variables", "Eksplorasi variabel", "Teroka pemboleh ubah", "探索变量", "変数を探索", "Explore sus variables"),
    "exp_sub": ("Descriptives and charts per variable type, group summaries and cross-tabulations.", "Statistik deskriptif dan grafik per tipe variabel, ringkasan per kelompok, dan tabulasi silang.",
                "Statistik deskriptif dan carta mengikut jenis, ringkasan kumpulan dan jadual silang.", "按变量类型的描述统计与图表、分组汇总和交叉表。",
                "型別の記述統計とグラフ、群ごとの要約、クロス集計。", "Descriptivos y gráficos por tipo, resúmenes por grupo y tablas cruzadas."),
    "tab_one": ("One variable", "Satu variabel", "Satu pemboleh ubah", "单个变量", "1変数", "Una variable"),
    "tab_overview": ("Overview", "Ringkasan semua", "Gambaran keseluruhan", "总览", "一覧", "Resumen"),
    "tab_groups": ("Groups & cross-tabs", "Kelompok & tabulasi silang", "Kumpulan & jadual silang", "分组与交叉表", "群とクロス集計", "Grupos y tablas cruzadas"),
    "tab_map": ("Relationship map", "Peta hubungan", "Peta hubungan", "关系图", "関係マップ", "Mapa de relaciones"),
    "chart": ("Chart", "Grafik", "Carta", "图表", "グラフ", "Gráfico"),
    "histogram": ("Histogram", "Histogram", "Histogram", "直方图", "ヒストグラム", "Histograma"),
    "boxplot": ("Box plot", "Box plot", "Plot kotak", "箱线图", "箱ひげ図", "Diagrama de caja"),
    "theoretical_q": ("Theoretical quantiles", "Kuantil teoretis", "Kuantil teori", "理论分位数", "理論分位点", "Cuantiles teóricos"),
    "sample_q": ("Sample quantiles", "Kuantil sampel", "Kuantil sampel", "样本分位数", "標本分位点", "Cuantiles muestrales"),
    "normality": ("Normality", "Normalitas", "Normaliti", "正态性", "正規性", "Normalidad"),
    "group_by": ("Group by", "Kelompokkan menurut", "Kumpulkan mengikut", "分组依据", "グループ化", "Agrupar por"),
    "summarise": ("Summarise", "Ringkas variabel", "Ringkaskan", "汇总变量", "要約する変数", "Resumir"),
    "crosstab": ("Cross-tabulation", "Tabulasi silang", "Jadual silang", "交叉表", "クロス集計", "Tabla cruzada"),
    "row_pct": ("Row percentages (%)", "Persentase baris (%)", "Peratusan baris (%)", "行百分比 (%)", "行パーセント (%)", "Porcentajes por fila (%)"),
    "map_caption": ("Spearman ρ between numeric/ordinal variables — for exploration, not a test.", "Spearman ρ antar variabel numerik/ordinal — untuk eksplorasi, bukan uji.",
                    "Spearman ρ antara pemboleh ubah numerik/ordinal — untuk penerokaan, bukan ujian.", "数值/有序变量之间的 Spearman ρ——仅供探索，不是检验。",
                    "数値・順序変数間の Spearman ρ（探索用であり検定ではありません）。", "ρ de Spearman entre variables numéricas/ordinales: exploración, no prueba."),
    "need_two_num": ("At least two numeric or ordinal variables are needed.", "Perlu minimal dua variabel numerik atau ordinal.", "Perlu sekurang-kurangnya dua pemboleh ubah numerik atau ordinal.",
                     "至少需要两个数值或有序变量。", "数値または順序変数が2つ以上必要です。", "Se necesitan al menos dos variables numéricas u ordinales."),
    # ---------------------------------------------------------------- reliability
    "rel_title": ("Questionnaire reliability & item validity", "Reliabilitas & validitas item kuesioner", "Kebolehpercayaan & kesahan item soal selidik",
                  "问卷信度与题项效度", "質問紙の信頼性と項目妥当性", "Fiabilidad del cuestionario y validez de ítems"),
    "rel_sub": ("Check Likert items before averaging them into one scale: Cronbach's α and item-total correlation against the r-table.",
                "Cek item Likert sebelum dirata-ratakan jadi satu skala: Cronbach's α dan korelasi item-total dibanding r tabel.",
                "Semak item Likert sebelum dipuratakan menjadi satu skala: α Cronbach dan korelasi item-jumlah berbanding jadual r.",
                "在将李克特题项合成一个量表之前检查：Cronbach's α 和题项-总分相关（对照 r 临界值）。",
                "リッカート項目を1つの尺度にまとめる前に、Cronbach の α と項目-全体相関（r 臨界値と比較）を確認します。",
                "Revise los ítems Likert antes de promediarlos: α de Cronbach y correlación ítem-total frente a la tabla r."),
    "rel_items": ("Items of one scale (e.g. Q1–Q5)", "Item dalam satu skala (mis. Q1–Q5)", "Item satu skala (cth. Q1–Q5)", "同一量表的题项（如 Q1–Q5）", "1つの尺度の項目（例：Q1〜Q5）", "Ítems de una escala (p. ej. P1–P5)"),
    "rel_method": ("Item-total correlation", "Korelasi item-total", "Korelasi item-jumlah", "题项-总分相关", "項目-全体相関", "Correlación ítem-total"),
    "rel_corrected": ("Corrected (item vs. rest) — recommended", "Terkoreksi (item vs sisa) — disarankan", "Diperbetulkan (item lwn baki) — disyorkan",
                      "校正（题项 vs 其余）——推荐", "修正済み（項目 vs 残り）— 推奨", "Corregida (ítem vs. resto) — recomendada"),
    "rel_uncorrected": ("Uncorrected Pearson (r-table convention)", "Pearson tanpa koreksi (konvensi r tabel)", "Pearson tanpa pembetulan (konvensyen jadual r)",
                        "未校正 Pearson（r 表惯例）", "未修正 Pearson（r 表の慣例）", "Pearson sin corregir (convención de tabla r)"),
    "rel_need2": ("Choose at least two items.", "Pilih minimal dua item.", "Pilih sekurang-kurangnya dua item.", "请至少选择两个题项。", "2項目以上選んでください。", "Elija al menos dos ítems."),
    "rel_items_n": ("Items", "Jumlah item", "Bilangan item", "题项数", "項目数", "Ítems"),
    "rel_rtable": ("r-table (critical r)", "r tabel (r kritis)", "jadual r (r kritikal)", "r 临界值", "r 臨界値", "r crítico (tabla r)"),
    "rel_bad": ("Items below the r-table: {items}. Check their wording or consider removing them (see 'α if item deleted').",
                "Item di bawah r tabel: {items}. Cek kalimatnya atau pertimbangkan untuk dihapus (lihat 'α jika item dihapus').",
                "Item di bawah jadual r: {items}. Semak ayatnya atau pertimbangkan untuk membuangnya.",
                "低于临界值的题项：{items}。请检查措辞或考虑删除（参见“删除该题项后的 α”）。",
                "臨界値未満の項目：{items}。文言を見直すか削除を検討してください（「項目削除時の α」を参照）。",
                "Ítems por debajo del r crítico: {items}. Revise su redacción o considere eliminarlos."),
    "rel_all_valid": ("All items exceed the r-table value.", "Semua item melebihi nilai r tabel (valid).", "Semua item melebihi nilai jadual r.",
                      "所有题项均超过临界值。", "すべての項目が臨界値を上回っています。", "Todos los ítems superan el r crítico."),
    "rel_interp": ("The scale's internal consistency is Cronbach's α = {a} ({lbl}) for {k} items and n = {n} respondents.",
                   "Konsistensi internal skala: Cronbach's α = {a} ({lbl}) untuk {k} item dan n = {n} responden.",
                   "Konsistensi dalaman skala: α Cronbach = {a} ({lbl}) bagi {k} item dan n = {n} responden.",
                   "量表内部一致性：Cronbach's α = {a}（{lbl}），{k} 个题项，n = {n}。",
                   "尺度の内的一貫性：Cronbach の α = {a}（{lbl}）、{k} 項目、n = {n}。",
                   "La consistencia interna es α de Cronbach = {a} ({lbl}) para {k} ítems y n = {n}."),
    "rel_note": ("Guide: α ≥ .9 excellent, ≥ .8 good, ≥ .7 acceptable (George & Mallery, 2003). Item validity uses the two-tailed critical r at the chosen α with df = n − 2. Reverse-coded items must be recoded first.",
                 "Panduan: α ≥ 0,9 sangat baik, ≥ 0,8 baik, ≥ 0,7 dapat diterima (George & Mallery, 2003). Validitas item memakai r kritis dua sisi pada α terpilih dengan df = n − 2. Item yang dibalik (unfavorable) harus di-recode dulu.",
                 "Panduan: α ≥ 0.9 cemerlang, ≥ 0.8 baik, ≥ 0.7 boleh diterima. Kesahan item menggunakan r kritikal dua hujung dengan df = n − 2. Item songsang perlu dikod semula dahulu.",
                 "参考：α ≥ .9 优秀，≥ .8 良好，≥ .7 可接受。题项效度采用双尾临界 r（df = n − 2）。反向题需先重新编码。",
                 "目安：α ≥ .9 優秀、≥ .8 良好、≥ .7 許容。項目妥当性は df = n − 2 の両側臨界 r を使用。逆転項目は先に再コード化してください。",
                 "Guía: α ≥ .9 excelente, ≥ .8 bueno, ≥ .7 aceptable. La validez usa el r crítico bilateral con gl = n − 2. Recodifique primero los ítems inversos."),
    "rel_make_score": ("Create a scale score", "Buat skor skala", "Cipta skor skala", "生成量表得分", "尺度得点を作成", "Crear puntuación de escala"),
    "rel_score_name": ("New variable name", "Nama variabel baru", "Nama pemboleh ubah baharu", "新变量名", "新しい変数名", "Nombre de la nueva variable"),
    "rel_how": ("Combine by", "Gabungkan dengan", "Gabung mengikut", "合成方式", "合成方法", "Combinar por"),
    "rel_create": ("Create variable", "Buat variabel", "Cipta pemboleh ubah", "创建变量", "変数を作成", "Crear variable"),
    "rel_created": ("Created '{name}'. It is now available in Explore and Analyse.", "'{name}' dibuat. Sekarang bisa dipakai di Eksplorasi dan Analisis.",
                    "'{name}' dicipta dan boleh digunakan dalam Teroka dan Analisis.", "已创建“{name}”，可在探索和分析中使用。",
                    "「{name}」を作成しました。探索と分析で使えます。", "Se creó '{name}'. Ya está disponible en Explorar y Analizar."),
    "rel_reason": ("Scale score: {how} of {items}", "Skor skala: {how} dari {items}", "Skor skala: {how} bagi {items}", "量表得分：{items} 的 {how}",
                   "尺度得点：{items} の {how}", "Puntuación: {how} de {items}"),
    "name_exists": ("A column with this name already exists.", "Nama kolom sudah ada.", "Nama lajur sudah wujud.", "该列名已存在。", "同じ名前の列があります。", "Ya existe una columna con ese nombre."),
    # ---------------------------------------------------------------- insights
    "ins_title": ("Smart insights", "Insight otomatis", "Wawasan pintar", "智能洞察", "スマートインサイト", "Hallazgos inteligentes"),
    "ins_sub": ("Scan every pair of variables and rank the strongest patterns — a starting point for your hypotheses.",
                "Pindai semua pasangan variabel dan urutkan pola terkuat — titik awal untuk hipotesis Anda.",
                "Imbas setiap pasangan pemboleh ubah dan susun corak paling kuat — titik mula hipotesis anda.",
                "扫描所有变量对并按强度排序——作为提出假设的起点。", "すべての変数の組を走査し、強いパターン順に表示します（仮説の出発点）。",
                "Analiza cada par de variables y ordena los patrones más fuertes: un punto de partida para sus hipótesis."),
    "ins_scan": ("Scan my data", "Pindai data saya", "Imbas data saya", "扫描我的数据", "データを走査", "Analizar mis datos"),
    "ins_hint": ("Press the button to scan relationships, group differences and associations.", "Tekan tombol untuk memindai hubungan, perbedaan kelompok, dan asosiasi.",
                 "Tekan butang untuk mengimbas hubungan, perbezaan kumpulan dan perkaitan.", "点击按钮扫描关系、组间差异和关联。",
                 "ボタンを押すと関係・群差・関連を走査します。", "Pulse el botón para buscar relaciones, diferencias y asociaciones."),
    "ins_none": ("Not enough variables to scan.", "Variabel tidak cukup untuk dipindai.", "Pemboleh ubah tidak mencukupi.", "可扫描的变量不足。", "走査できる変数が不足しています。", "No hay variables suficientes."),
    "ins_only_sig": ("Show only patterns that survive multiple-testing correction (Holm)", "Tampilkan hanya pola yang lolos koreksi uji berganda (Holm)",
                     "Tunjuk hanya corak yang lulus pembetulan ujian berganda (Holm)", "仅显示通过多重检验校正（Holm）的模式",
                     "多重検定補正（Holm）後も残るパターンのみ表示", "Mostrar solo patrones que superan la corrección múltiple (Holm)"),
    "ins_count": ("{n} pairs scanned; {k} remain significant after Holm correction.", "{n} pasangan dipindai; {k} tetap signifikan setelah koreksi Holm.",
                  "{n} pasangan diimbas; {k} kekal signifikan selepas pembetulan Holm.", "已扫描 {n} 对；Holm 校正后仍显著 {k} 对。",
                  "{n} 組を走査、Holm 補正後も有意なのは {k} 組。", "{n} pares analizados; {k} siguen significativos tras Holm."),
    "ins_relationship": ("**{a}** and **{b}** move together ({m} = {e}, {s}).", "**{a}** dan **{b}** bergerak bersama ({m} = {e}, {s}).",
                         "**{a}** dan **{b}** bergerak bersama ({m} = {e}, {s}).", "**{a}** 与 **{b}** 同向变化（{m} = {e}，{s}）。",
                         "**{a}** と **{b}** は連動しています（{m} = {e}、{s}）。", "**{a}** y **{b}** varían juntas ({m} = {e}, {s})."),
    "ins_difference": ("**{b}** differs across **{a}** groups ({m} = {e}, {s}).", "**{b}** berbeda antar kelompok **{a}** ({m} = {e}, {s}).",
                       "**{b}** berbeza antara kumpulan **{a}** ({m} = {e}, {s}).", "**{b}** 在 **{a}** 各组之间存在差异（{m} = {e}，{s}）。",
                       "**{b}** は **{a}** の群間で異なります（{m} = {e}、{s}）。", "**{b}** difiere entre los grupos de **{a}** ({m} = {e}, {s})."),
    "ins_association": ("**{a}** is associated with **{b}** ({m} = {e}, {s}).", "**{a}** berasosiasi dengan **{b}** ({m} = {e}, {s}).",
                        "**{a}** berkait dengan **{b}** ({m} = {e}, {s}).", "**{a}** 与 **{b}** 存在关联（{m} = {e}，{s}）。",
                        "**{a}** は **{b}** と関連しています（{m} = {e}、{s}）。", "**{a}** está asociada con **{b}** ({m} = {e}, {s})."),
    "ins_analyse": ("Analyse →", "Analisis →", "Analisis →", "分析 →", "分析 →", "Analizar →"),
    "ins_caveat": ("Exploratory: many pairs were tested, so treat these as leads. Confirm a hypothesis you stated in advance in Analyse.",
                   "Eksploratif: banyak pasangan diuji, jadi anggap ini petunjuk awal. Uji hipotesis yang sudah Anda tetapkan di menu Analisis.",
                   "Penerokaan: banyak pasangan diuji, jadi anggap ini petunjuk. Sahkan hipotesis anda dalam Analisis.",
                   "探索性结果：检验了很多对，请视为线索。请在“分析”中验证事先提出的假设。",
                   "探索的結果：多くの組を検定したため手がかりとして扱い、事前に立てた仮説は「分析」で確認してください。",
                   "Exploratorio: se probaron muchos pares; tómelos como pistas y confirme su hipótesis en Analizar."),
    # ---------------------------------------------------------------- analyse
    "an_title": ("Method advisor & analysis", "Penasihat metode & analisis", "Penasihat kaedah & analisis", "方法顾问与分析", "手法アドバイザーと分析", "Asesor de métodos y análisis"),
    "an_sub": ("Answer two questions; SwiftStat checks the assumptions, recommends a test and explains why.",
               "Jawab dua pertanyaan; SwiftStat mengecek asumsi, merekomendasikan uji, dan menjelaskan alasannya.",
               "Jawab dua soalan; SwiftStat menyemak andaian, mencadangkan ujian dan menerangkan sebabnya.",
               "回答两个问题；SwiftStat 会检验假设、推荐检验并说明理由。", "2つの質問に答えると、前提を確認し、検定を推奨し、理由を説明します。",
               "Responda dos preguntas; SwiftStat revisa supuestos, recomienda una prueba y explica por qué."),
    "open_issues": ("{n} data-quality issue(s) are still open; results use the current working copy.", "{n} masalah kualitas data belum ditangani; hasil memakai data saat ini.",
                    "{n} isu kualiti data masih terbuka; keputusan guna salinan semasa.", "仍有 {n} 个数据质量问题未处理；结果基于当前数据。",
                    "未対応のデータ品質問題が {n} 件あります。結果は現在のデータに基づきます。", "Quedan {n} problema(s) de calidad abiertos; se usa la copia actual."),
    "an_q": ("What is your research question?", "Apa pertanyaan penelitian Anda?", "Apakah soalan kajian anda?", "您的研究问题是什么？", "研究上の問いは？", "¿Cuál es su pregunta de investigación?"),
    "var_x": ("Variable X", "Variabel X", "Pemboleh ubah X", "变量 X", "変数 X", "Variable X"),
    "var_y": ("Variable Y", "Variabel Y", "Pemboleh ubah Y", "变量 Y", "変数 Y", "Variable Y"),
    "var_a": ("Variable A", "Variabel A", "Pemboleh ubah A", "变量 A", "変数 A", "Variable A"),
    "var_b": ("Variable B", "Variabel B", "Pemboleh ubah B", "变量 B", "変数 B", "Variable B"),
    "outcome": ("Outcome (numeric / ordinal)", "Variabel hasil (numerik/ordinal)", "Hasil (numerik/ordinal)", "结果变量（数值/有序）", "結果変数（数値・順序）", "Resultado (numérico/ordinal)"),
    "outcome_num": ("Outcome (numeric)", "Variabel hasil (numerik)", "Hasil (numerik)", "结果变量（数值）", "結果変数（数値）", "Resultado (numérico)"),
    "grouping": ("Grouping variable", "Variabel pengelompok", "Pemboleh ubah kumpulan", "分组变量", "群分け変数", "Variable de agrupación"),
    "predictors": ("Predictors (1–10)", "Prediktor (1–10)", "Peramal (1–10)", "预测变量（1–10）", "予測変数（1〜10）", "Predictores (1–10)"),
    "meas1": ("Measurement 1 (e.g. before)", "Pengukuran 1 (mis. sebelum)", "Ukuran 1 (cth. sebelum)", "测量 1（如前测）", "測定 1（例：事前）", "Medición 1 (p. ej. antes)"),
    "meas2": ("Measurement 2 (e.g. after)", "Pengukuran 2 (mis. sesudah)", "Ukuran 2 (cth. selepas)", "测量 2（如后测）", "測定 2（例：事後）", "Medición 2 (p. ej. después)"),
    "an_target": ("What do you want to compare?", "Apa yang ingin dibandingkan?", "Apa yang ingin dibandingkan?", "您想比较什么？", "何を比較しますか？", "¿Qué quiere comparar?"),
    "an_target_help": ("This decides the hypothesis. Switching from means to ranks changes the question, so SwiftStat asks first.",
                       "Ini menentukan hipotesis. Mengganti mean ke rank berarti mengganti pertanyaan, jadi SwiftStat bertanya dulu.",
                       "Ini menentukan hipotesis. Menukar purata kepada pangkat mengubah soalan, jadi SwiftStat bertanya dahulu.",
                       "这决定了假设。从均值改为秩次会改变问题，因此 SwiftStat 会先询问。",
                       "これが仮説を決めます。平均から順位への切替は問いを変えるため、先に確認します。",
                       "Esto define la hipótesis. Pasar de medias a rangos cambia la pregunta, por eso SwiftStat pregunta primero."),
    "an_compare": ("Compare", "Bandingkan", "Bandingkan", "比较", "比較", "Comparar"),
    "independence": ("I declare that each row is a different, independent case (e.g. one respondent per row).",
                     "Saya menyatakan setiap baris adalah kasus yang berbeda dan independen (mis. satu responden per baris).",
                     "Saya mengesahkan setiap baris ialah kes berbeza dan bebas (cth. satu responden setiap baris).",
                     "我确认每一行都是不同且独立的个案（如每行一位受访者）。", "各行が別々の独立したケース（例：1行1回答者）であることを宣言します。",
                     "Declaro que cada fila es un caso distinto e independiente (p. ej. un encuestado por fila)."),
    "independence_short": ("Independence declared", "Independensi dinyatakan", "Kebebasan diisytiharkan", "已声明独立性", "独立性の宣言", "Independencia declarada"),
    "choose_vars": ("Choose the variables above.", "Pilih variabel di atas.", "Pilih pemboleh ubah di atas.", "请选择上方的变量。", "上で変数を選んでください。", "Elija las variables arriba."),
    "an_rec": ("Recommendation", "Rekomendasi", "Cadangan", "推荐", "推奨", "Recomendación"),
    "cannot_run": ("This analysis cannot run.", "Analisis ini tidak bisa dijalankan.", "Analisis ini tidak boleh dijalankan.", "无法运行此分析。", "この分析は実行できません。", "Este análisis no se puede ejecutar."),
    "cannot_run_next": ("Choose other variables, resolve missing values, or merge sparse groups in step 3.", "Pilih variabel lain, tangani nilai kosong, atau gabungkan kelompok kecil di langkah 3.",
                        "Pilih pemboleh ubah lain, selesaikan nilai hilang, atau gabung kumpulan kecil di langkah 3.", "请选择其他变量、处理缺失值，或在第 3 步合并样本过少的组。",
                        "別の変数を選ぶ、欠損に対処する、またはステップ 3 で小さい群を統合してください。", "Elija otras variables, trate los faltantes o combine grupos pequeños en el paso 3."),
    "recommended": ("Recommended", "Direkomendasikan", "Disyorkan", "推荐", "推奨", "Recomendado"),
    "robust_kept": ("kept on robustness grounds", "dipertahankan karena robust", "dikekalkan atas dasar keteguhan", "基于稳健性保留", "頑健性により維持", "mantenida por robustez"),
    "why_path": ("Why — decision path", "Kenapa — jalur keputusan", "Kenapa — laluan keputusan", "原因——决策路径", "理由 — 判断の経路", "Por qué — ruta de decisión"),
    "assump_checks": ("Assumption checks", "Cek asumsi", "Semakan andaian", "假设检验", "前提の確認", "Comprobación de supuestos"),
    "qc_title": ("Does switching from {a} to {b} change your question?", "Apakah mengganti {a} ke {b} mengubah pertanyaan Anda?",
                 "Adakah menukar {a} kepada {b} mengubah soalan anda?", "从 {a} 换成 {b} 是否改变了您的问题？", "{a} から {b} への切替は問いを変えますか？",
                 "¿Cambiar de {a} a {b} cambia su pregunta?"),
    "run": ("Run", "Jalankan", "Jalankan", "运行", "実行", "Ejecutar"),
    "method": ("Method", "Metode", "Kaedah", "方法", "手法", "Método"),
    "override_warn": ("You chose {a} instead of the recommended {b}; this is recorded in the transparency record.",
                      "Anda memilih {a}, bukan {b} yang direkomendasikan; ini dicatat di catatan transparansi.",
                      "Anda memilih {a} dan bukan {b} yang disyorkan; ini direkodkan.", "您选择了 {a} 而非推荐的 {b}；这会被记录。",
                      "推奨の {b} ではなく {a} を選択しました。記録されます。", "Eligió {a} en lugar de {b}; queda registrado."),
    "question_check": ("Question check", "Cek pertanyaan", "Semakan soalan", "问题检查", "問いの確認", "Comprobación de la pregunta"),
    "run_analysis": ("Run analysis", "Jalankan analisis", "Jalankan analisis", "运行分析", "分析を実行", "Ejecutar análisis"),
    "result": ("Result", "Hasil", "Keputusan", "结果", "結果", "Resultado"),
    "significant": ("significant", "signifikan", "signifikan", "显著", "有意", "significativo"),
    "not_significant": ("not significant", "tidak signifikan", "tidak signifikan", "不显著", "有意でない", "no significativo"),
    "n_used": ("n used", "n dipakai", "n digunakan", "使用的 n", "使用 n", "n usado"),
    "plain_expl": ("Plain-language explanation", "Penjelasan bahasa sederhana", "Penerangan bahasa mudah", "通俗解释", "わかりやすい説明", "Explicación sencilla"),
    "apa_line": ("APA-style line", "Kalimat gaya APA", "Ayat gaya APA", "APA 格式语句", "APA 形式の記述", "Línea estilo APA"),
    "thesis_para": ("Results paragraph (draft for your report)", "Paragraf hasil (draf untuk laporan/skripsi)", "Perenggan keputusan (draf laporan)",
                    "结果段落（报告草稿）", "結果の段落（レポート用の下書き）", "Párrafo de resultados (borrador)"),
    "sensitivity": ("Sensitivity check", "Uji sensitivitas", "Semakan sensitiviti", "敏感性检验", "感度分析", "Comprobación de sensibilidad"),
    "same_conclusion": ("Same conclusion at α = {a}.", "Kesimpulan sama pada α = {a}.", "Kesimpulan sama pada α = {a}.", "在 α = {a} 时结论一致。", "α = {a} で同じ結論。", "Misma conclusión con α = {a}."),
    "diff_conclusion": ("Conclusion differs — report both and explain the assumption problem.", "Kesimpulan berbeda — laporkan keduanya dan jelaskan masalah asumsinya.",
                        "Kesimpulan berbeza — laporkan kedua-duanya.", "结论不同——请同时报告并说明假设问题。", "結論が異なります。両方を報告し前提の問題を説明してください。",
                        "La conclusión difiere: informe ambas y explique el problema."),
    "posthoc": ("Post-hoc: which groups differ? (Tukey HSD)", "Post-hoc: kelompok mana yang berbeda? (Tukey HSD)", "Post-hoc: kumpulan mana yang berbeza? (Tukey HSD)",
                "事后检验：哪些组不同？（Tukey HSD）", "事後検定：どの群が異なるか（Tukey HSD）", "Post hoc: ¿qué grupos difieren? (Tukey HSD)"),
    "posthoc_note": ("Tukey HSD compares means; after a Kruskal–Wallis result read it as a rough guide.", "Tukey HSD membandingkan mean; setelah Kruskal–Wallis, baca sebagai gambaran kasar.",
                     "Tukey HSD membandingkan purata; selepas Kruskal–Wallis, baca sebagai panduan kasar.", "Tukey HSD 比较均值；在 Kruskal–Wallis 之后仅作粗略参考。",
                     "Tukey HSD は平均を比較します。Kruskal–Wallis の後は目安として読んでください。", "Tukey HSD compara medias; tras Kruskal–Wallis, úselo como guía aproximada."),
    "transparency": ("Transparency record — how this result was produced", "Catatan transparansi — bagaimana hasil ini dibuat", "Rekod ketelusan — bagaimana keputusan dihasilkan",
                     "透明记录——结果是如何得出的", "透明性の記録 — 結果の算出方法", "Registro de transparencia: cómo se obtuvo"),
    "add_report": ("Add this analysis to the report", "Tambahkan ke laporan", "Tambah ke laporan", "加入报告", "レポートに追加", "Añadir al informe"),
    "added": ("Added to report", "Ditambahkan ke laporan", "Ditambah ke laporan", "已加入报告", "レポートに追加しました", "Añadido al informe"),
    "col_assumption": ("Assumption", "Asumsi", "Andaian", "假设", "前提", "Supuesto"),
    "col_applies": ("Applies to", "Berlaku untuk", "Berkenaan", "适用于", "対象", "Aplica a"),
    "col_status": ("Status", "Status", "Status", "状态", "状態", "Estado"),
    "col_evidence": ("Evidence", "Bukti", "Bukti", "依据", "根拠", "Evidencia"),
    # ---------------------------------------------------------------- report
    "rep_title": ("Report", "Laporan", "Laporan", "报告", "レポート", "Informe"),
    "rep_sub": ("Collect your analyses and download one PDF with every step documented.", "Kumpulkan analisis dan unduh satu PDF yang mendokumentasikan setiap langkah.",
                "Kumpul analisis dan muat turun satu PDF yang mendokumentasikan setiap langkah.", "汇总分析并下载记录每一步的 PDF。",
                "分析をまとめ、全ステップを記録した PDF をダウンロード。", "Reúna sus análisis y descargue un PDF con cada paso documentado."),
    "rep_empty": ("No analyses added yet — run one in Analyse and press 'Add to report'.", "Belum ada analisis — jalankan di menu Analisis lalu tekan 'Tambahkan ke laporan'.",
                  "Belum ada analisis — jalankan dalam Analisis dan tekan 'Tambah ke laporan'.", "尚未添加分析——请在“分析”中运行并点击“加入报告”。",
                  "まだ分析がありません。「分析」で実行し「レポートに追加」を押してください。", "Aún no hay análisis: ejecute uno y pulse 'Añadir al informe'."),
    "rep_lang_note": ("The PDF is written in English because the PDF font does not include this script.", "", "",
                      "由于 PDF 字体不支持中文，报告将以英文生成。", "PDF のフォントが日本語に対応していないため、レポートは英語で作成されます。", ""),
    "build_pdf": ("Build PDF report", "Buat laporan PDF", "Bina laporan PDF", "生成 PDF 报告", "PDF レポートを作成", "Generar informe PDF"),
    "dl_pdf": ("Download PDF report", "Unduh laporan PDF", "Muat turun laporan PDF", "下载 PDF 报告", "PDF をダウンロード", "Descargar informe PDF"),
    "dl_paras": ("Results paragraphs (TXT)", "Paragraf hasil (TXT)", "Perenggan keputusan (TXT)", "结果段落 (TXT)", "結果の段落 (TXT)", "Párrafos de resultados (TXT)"),
    # ---------------------------------------------------------------- sample size
    "ss_title": ("Sample size planner", "Kalkulator ukuran sampel", "Perancang saiz sampel", "样本量计算器", "サンプルサイズ計算", "Planificador de tamaño de muestra"),
    "ss_sub": ("How many respondents do you need? A priori power analysis (exact, G*Power-compatible) and the Slovin formula.",
               "Berapa responden yang dibutuhkan? Analisis power a priori (eksak, setara G*Power) dan rumus Slovin.",
               "Berapa responden diperlukan? Analisis kuasa a priori (tepat, setara G*Power) dan formula Slovin.",
               "需要多少受访者？先验功效分析（精确，与 G*Power 一致）和 Slovin 公式。",
               "必要な回答者数は？事前検出力分析（G*Power 互換）と Slovin の公式。",
               "¿Cuántos participantes necesita? Análisis de potencia a priori (compatible con G*Power) y fórmula de Slovin."),
    "ss_power": ("Power (1 − β)", "Power (1 − β)", "Kuasa (1 − β)", "检验功效 (1 − β)", "検出力 (1 − β)", "Potencia (1 − β)"),
    "ss_two": ("Compare 2 groups", "Bandingkan 2 kelompok", "Banding 2 kumpulan", "比较 2 组", "2群の比較", "Comparar 2 grupos"),
    "ss_corr": ("Correlation", "Korelasi", "Korelasi", "相关", "相関", "Correlación"),
    "ss_anova": ("ANOVA (3+ groups)", "ANOVA (3+ kelompok)", "ANOVA (3+ kumpulan)", "方差分析（3 组以上）", "分散分析（3群以上）", "ANOVA (3+ grupos)"),
    "ss_chi": ("Chi-square", "Chi-square", "Khi kuasa dua", "卡方", "カイ二乗", "Chi-cuadrado"),
    "ss_reg": ("Regression", "Regresi", "Regresi", "回归", "回帰", "Regresión"),
    "ss_effect": ("Expected effect size", "Perkiraan besar efek", "Jangkaan saiz kesan", "预期效应量", "想定する効果量", "Tamaño de efecto esperado"),
    "ss_custom": ("custom", "isi sendiri", "tersuai", "自定义", "カスタム", "personalizado"),
    "ss_two_res": ("Per group for d = {d}; achieved power {p}.", "Per kelompok untuk d = {d}; power tercapai {p}.", "Setiap kumpulan untuk d = {d}; kuasa dicapai {p}.",
                   "d = {d} 时每组样本量；实际功效 {p}。", "d = {d} の各群の人数。達成検出力 {p}。", "Por grupo con d = {d}; potencia alcanzada {p}."),
    "ss_per_group": ("n per group", "n per kelompok", "n setiap kumpulan", "每组 n", "各群の n", "n por grupo"),
    "ss_corr_res": ("Total participants to detect r = {r} (Fisher z approximation).", "Total responden untuk mendeteksi r = {r} (pendekatan Fisher z).",
                    "Jumlah responden untuk mengesan r = {r} (penghampiran Fisher z).", "检测 r = {r} 所需的总人数（Fisher z 近似）。",
                    "r = {r} を検出するための総人数（Fisher z 近似）。", "Total de participantes para detectar r = {r} (aproximación z de Fisher)."),
    "ss_groups": ("Number of groups", "Jumlah kelompok", "Bilangan kumpulan", "组数", "群の数", "Número de grupos"),
    "ss_anova_res": ("Per group × groups = total, for Cohen's f = {f}.", "Per kelompok × jumlah kelompok = total, untuk Cohen's f = {f}.",
                     "Setiap kumpulan × kumpulan = jumlah, untuk f Cohen = {f}.", "每组 × 组数 = 总数（Cohen's f = {f}）。", "各群 × 群数 = 総数（Cohen の f = {f}）。", "Por grupo × grupos = total, f de Cohen = {f}."),
    "ss_chi_res": ("Total participants for Cohen's w = {w}.", "Total responden untuk Cohen's w = {w}.", "Jumlah responden untuk w Cohen = {w}.", "Cohen's w = {w} 所需总人数。",
                   "Cohen の w = {w} に必要な総人数。", "Total de participantes para w de Cohen = {w}."),
    "ss_predictors": ("Number of predictors", "Jumlah prediktor", "Bilangan peramal", "预测变量数", "予測変数の数", "Número de predictores"),
    "ss_reg_res": ("Total participants for Cohen's f² = {f2} (overall F test).", "Total responden untuk Cohen's f² = {f2} (uji F keseluruhan).",
                   "Jumlah responden untuk f² Cohen = {f2} (ujian F keseluruhan).", "Cohen's f² = {f2} 所需总人数（整体 F 检验）。",
                   "Cohen の f² = {f2} に必要な総人数（全体の F 検定）。", "Total para f² de Cohen = {f2} (prueba F global)."),
    "ss_population": ("Population size N", "Ukuran populasi N", "Saiz populasi N", "总体规模 N", "母集団の大きさ N", "Tamaño de población N"),
    "ss_margin": ("Margin of error e", "Batas kesalahan e", "Margin ralat e", "误差范围 e", "許容誤差 e", "Margen de error e"),
    "ss_slovin_note": ("Slovin's formula is popular but ignores the effect size, test and power. Prefer the power analysis tabs and cite them in your method chapter.",
                       "Rumus Slovin populer, tetapi mengabaikan besar efek, jenis uji, dan power. Sebaiknya pakai tab analisis power dan sebutkan di bab metode.",
                       "Formula Slovin popular tetapi mengabaikan saiz kesan, ujian dan kuasa. Sebaiknya guna analisis kuasa.",
                       "Slovin 公式虽常用，但忽略了效应量、检验类型和功效。建议使用功效分析并在方法部分说明。",
                       "Slovin の公式はよく使われますが、効果量・検定・検出力を考慮しません。検出力分析を推奨します。",
                       "La fórmula de Slovin es popular pero ignora el efecto, la prueba y la potencia. Prefiera el análisis de potencia."),
    "ss_footer": ("Effect-size presets follow Cohen (1988). Add 10–20% for expected non-response.", "Pilihan besar efek mengikuti Cohen (1988). Tambahkan 10–20% untuk antisipasi responden yang tidak menjawab.",
                  "Pratetap saiz kesan mengikut Cohen (1988). Tambah 10–20% untuk jangkaan tiada respons.", "效应量预设依据 Cohen (1988)。请额外增加 10–20% 以应对无应答。",
                  "効果量の目安は Cohen (1988)。無回答を見込んで 10〜20% 増やしてください。", "Los valores siguen a Cohen (1988). Añada un 10–20% por no respuesta."),
    # ---------------------------------------------------------------- guide
    "guide_title": ("Test guide", "Panduan uji", "Panduan ujian", "检验指南", "検定ガイド", "Guía de pruebas"),
    "guide_sub": ("Which test answers which question — and when changing the test changes the question.", "Uji mana menjawab pertanyaan apa — dan kapan mengganti uji berarti mengganti pertanyaan.",
                  "Ujian mana menjawab soalan apa — dan bila menukar ujian mengubah soalan.", "哪种检验回答哪个问题——以及何时更换检验会改变问题。",
                  "どの検定がどの問いに答えるか — 検定の切替で問いが変わる場合。", "Qué prueba responde a qué pregunta y cuándo cambiarla cambia la pregunta."),
    "g_primary": ("Primary", "Uji utama", "Utama", "首选", "第一選択", "Principal"),
    "g_primary_q": ("Primary answers", "Uji utama menjawab", "Utama menjawab", "首选检验回答", "第一選択が答える問い", "La principal responde"),
    "g_alt": ("Alternative", "Alternatif", "Alternatif", "替代", "代替", "Alternativa"),
    "g_alt_q": ("Alternative answers", "Alternatif menjawab", "Alternatif menjawab", "替代检验回答", "代替が答える問い", "La alternativa responde"),
    "g_changes": ("Does the question change?", "Apakah pertanyaan berubah?", "Adakah soalan berubah?", "问题是否改变？", "問いは変わるか", "¿Cambia la pregunta?"),
    "g_methods": ("Method set", "Daftar metode", "Set kaedah", "方法集", "手法一覧", "Conjunto de métodos"),
    "g_methods_table": ("| Question | Variables | Primary | Alternative | Effect size |\n|---|---|---|---|---|\n| Relationship | 2 numeric | Pearson r | Spearman ρ / Kendall τ-b | r, ρ, τ-b |\n| Difference, 2 groups | numeric outcome | Welch t | Mann–Whitney U (ranks) or bootstrap CI (means) | d, rank-biserial r |\n| Difference, 3–10 groups | numeric outcome | ANOVA / Welch ANOVA | Kruskal–Wallis H | η², ε² |\n| Association | 2 categorical | χ² | Fisher exact (2×2) | Cramér's V |\n| Prediction | 1–10 predictors | OLS regression | — | R² |\n| Paired | 2 measurements | paired t | Wilcoxon signed-rank | dz, r |",
                        "| Pertanyaan | Variabel | Uji utama | Alternatif | Besar efek |\n|---|---|---|---|---|\n| Hubungan | 2 numerik | Pearson r | Spearman ρ / Kendall τ-b | r, ρ, τ-b |\n| Perbedaan 2 kelompok | hasil numerik | Welch t | Mann–Whitney U (rank) atau bootstrap CI (mean) | d, rank-biserial r |\n| Perbedaan 3–10 kelompok | hasil numerik | ANOVA / Welch ANOVA | Kruskal–Wallis H | η², ε² |\n| Asosiasi | 2 kategorik | χ² | Fisher exact (2×2) | Cramér's V |\n| Prediksi | 1–10 prediktor | Regresi OLS | — | R² |\n| Berpasangan | 2 pengukuran | paired t | Wilcoxon signed-rank | dz, r |",
                        "| Soalan | Pemboleh ubah | Utama | Alternatif | Saiz kesan |\n|---|---|---|---|---|\n| Hubungan | 2 numerik | Pearson r | Spearman ρ / Kendall τ-b | r, ρ, τ-b |\n| Perbezaan 2 kumpulan | hasil numerik | Welch t | Mann–Whitney U atau bootstrap CI | d, r |\n| Perbezaan 3–10 kumpulan | hasil numerik | ANOVA / Welch ANOVA | Kruskal–Wallis H | η², ε² |\n| Perkaitan | 2 kategori | χ² | Fisher exact (2×2) | Cramér's V |\n| Ramalan | 1–10 peramal | Regresi OLS | — | R² |\n| Berpasangan | 2 ukuran | paired t | Wilcoxon | dz, r |",
                        "| 问题 | 变量 | 首选 | 替代 | 效应量 |\n|---|---|---|---|---|\n| 关系 | 2 个数值 | Pearson r | Spearman ρ / Kendall τ-b | r, ρ, τ-b |\n| 2 组差异 | 数值结果 | Welch t | Mann–Whitney U（秩）或 bootstrap CI（均值） | d, r |\n| 3–10 组差异 | 数值结果 | ANOVA / Welch ANOVA | Kruskal–Wallis H | η², ε² |\n| 关联 | 2 个分类 | χ² | Fisher 精确（2×2） | Cramér's V |\n| 预测 | 1–10 个预测变量 | OLS 回归 | — | R² |\n| 配对 | 2 次测量 | 配对 t | Wilcoxon 符号秩 | dz, r |",
                        "| 問い | 変数 | 第一選択 | 代替 | 効果量 |\n|---|---|---|---|---|\n| 関係 | 数値2つ | Pearson r | Spearman ρ / Kendall τ-b | r, ρ, τ-b |\n| 2群の差 | 数値の結果 | Welch t | Mann–Whitney U（順位）または bootstrap CI（平均） | d, r |\n| 3〜10群の差 | 数値の結果 | ANOVA / Welch ANOVA | Kruskal–Wallis H | η², ε² |\n| 関連 | カテゴリ2つ | χ² | Fisher 正確検定（2×2） | Cramér's V |\n| 予測 | 予測変数 1〜10 | OLS 回帰 | — | R² |\n| 対応あり | 2回の測定 | 対応のある t | Wilcoxon 符号順位 | dz, r |",
                        "| Pregunta | Variables | Principal | Alternativa | Efecto |\n|---|---|---|---|---|\n| Relación | 2 numéricas | Pearson r | Spearman ρ / Kendall τ-b | r, ρ, τ-b |\n| Diferencia 2 grupos | resultado numérico | Welch t | Mann–Whitney U (rangos) o bootstrap (medias) | d, r |\n| Diferencia 3–10 grupos | resultado numérico | ANOVA / Welch ANOVA | Kruskal–Wallis H | η², ε² |\n| Asociación | 2 categóricas | χ² | Fisher exacta (2×2) | V de Cramér |\n| Predicción | 1–10 predictores | Regresión MCO | — | R² |\n| Pareado | 2 mediciones | t pareada | Wilcoxon | dz, r |"),
    "g_normality": ("Normality rule", "Aturan normalitas", "Peraturan normaliti", "正态性规则", "正規性のルール", "Regla de normalidad"),
    "g_normality_body": ("- Normality is **never** treated as met because a group has 30 or more cases.\n- Status is **met** / **not met** (Shapiro–Wilk) or **cannot be tested** (n < 3 or > 5,000).\n- A mean-based test is kept on robustness grounds only if every failing group has n ≥ {n}, |skewness| ≤ {s}, |excess kurtosis| ≤ {k} and ≤ {o} outliers — the status stays *not met* and a sensitivity check is shown.",
                         "- Normalitas **tidak pernah** dianggap terpenuhi hanya karena n ≥ 30.\n- Status: **terpenuhi** / **tidak terpenuhi** (Shapiro–Wilk) atau **tidak bisa diuji** (n < 3 atau > 5.000).\n- Uji mean tetap dipakai atas dasar robust hanya jika setiap kelompok yang gagal punya n ≥ {n}, |skewness| ≤ {s}, |kurtosis| ≤ {k} dan outlier ≤ {o} — status tetap *tidak terpenuhi* dan uji sensitivitas ditampilkan.",
                         "- Normaliti **tidak pernah** dianggap dipenuhi hanya kerana n ≥ 30.\n- Status: **dipenuhi** / **tidak dipenuhi** (Shapiro–Wilk) atau **tidak boleh diuji**.\n- Ujian purata dikekalkan hanya jika setiap kumpulan gagal mempunyai n ≥ {n}, |kepencongan| ≤ {s}, |kurtosis| ≤ {k} dan outlier ≤ {o}.",
                         "- **绝不**因为某组样本量 ≥ 30 就视为满足正态性。\n- 状态为**满足**/**不满足**（Shapiro–Wilk）或**无法检验**（n < 3 或 > 5000）。\n- 仅当每个不满足的组 n ≥ {n}、|偏度| ≤ {s}、|超额峰度| ≤ {k} 且异常值 ≤ {o} 时，才基于稳健性保留均值检验；状态仍为*不满足*并显示敏感性检验。",
                         "- n ≥ 30 であることだけで正規性を満たすとは**決して**みなしません。\n- 状態は**満たす**／**満たさない**（Shapiro–Wilk）または**検定不可**（n < 3 または > 5,000）。\n- 満たさない群がすべて n ≥ {n}、|歪度| ≤ {s}、|超過尖度| ≤ {k}、外れ値 ≤ {o} の場合に限り平均の検定を維持し、状態は*満たさない*のまま感度分析を表示します。",
                         "- La normalidad **nunca** se considera cumplida solo porque n ≥ 30.\n- Estado: **cumple** / **no cumple** (Shapiro–Wilk) o **no evaluable** (n < 3 o > 5000).\n- La prueba de medias se mantiene solo si cada grupo que falla tiene n ≥ {n}, |asimetría| ≤ {s}, |curtosis| ≤ {k} y ≤ {o} atípicos; el estado sigue *no cumple* y se muestra la sensibilidad."),
    "g_glossary": ("Glossary", "Glosarium", "Glosari", "术语表", "用語集", "Glosario"),
    # ---------------------------------------------------------------- privacy
    "priv_title": ("Privacy self-check & performance log", "Cek privasi & log performa", "Semakan privasi & log prestasi", "隐私自检与性能日志", "プライバシー確認と性能ログ", "Autocomprobación de privacidad y rendimiento"),
    "priv_sub": ("These panels exist so privacy and speed can be demonstrated, not just claimed.", "Panel ini ada agar privasi dan kecepatan bisa dibuktikan, bukan sekadar diklaim.",
                 "Panel ini membolehkan privasi dan kelajuan dibuktikan, bukan sekadar didakwa.", "这些面板用于证明隐私与速度，而非仅仅声称。",
                 "プライバシーと速度を主張だけでなく実証するためのパネルです。", "Estos paneles permiten demostrar privacidad y velocidad, no solo afirmarlas."),
    "priv_holds": ("What this session holds", "Isi sesi ini", "Kandungan sesi ini", "本会话保存的内容", "このセッションが保持するもの", "Qué guarda esta sesión"),
    "priv_controls": ("- File read from memory; nothing written to disk\n- PDF and charts built in memory\n- No analytics, no external API calls\n- Cleared on Clear my data, tab close, or 30 min idle",
                      "- File dibaca dari memori; tidak ada yang ditulis ke disk\n- PDF dan grafik dibuat di memori\n- Tanpa analytics, tanpa panggilan API eksternal\n- Dihapus saat tombol Hapus data, tab ditutup, atau 30 menit diam",
                      "- Fail dibaca daripada memori; tiada yang ditulis ke cakera\n- PDF dan carta dibina dalam memori\n- Tiada analitik atau panggilan API luar\n- Dipadam apabila Padam data, tab ditutup, atau 30 minit tidak aktif",
                      "- 文件从内存读取，不写入磁盘\n- PDF 和图表在内存中生成\n- 无分析追踪、无外部 API 调用\n- 点击清除、关闭标签页或空闲 30 分钟后清除",
                      "- ファイルはメモリから読み込み、ディスクに書き込みません\n- PDF とグラフはメモリ上で作成\n- 解析ツールや外部 API の呼び出しなし\n- 削除ボタン・タブを閉じる・30 分無操作で削除",
                      "- Archivo leído en memoria; nada se escribe en disco\n- PDF y gráficos generados en memoria\n- Sin analítica ni llamadas a API externas\n- Se borra al pulsar Borrar, cerrar la pestaña o tras 30 min"),
    "perf_title": ("Performance log (this session)", "Log performa (sesi ini)", "Log prestasi (sesi ini)", "性能日志（本会话）", "性能ログ（このセッション）", "Registro de rendimiento (sesión)"),
    "perf_empty": ("Timings appear after you load a file or run an analysis.", "Waktu proses muncul setelah memuat file atau menjalankan analisis.",
                   "Masa muncul selepas memuat fail atau menjalankan analisis.", "加载文件或运行分析后会显示耗时。", "ファイル読込や分析の後に時間が表示されます。",
                   "Los tiempos aparecen tras cargar un archivo o ejecutar un análisis."),
    "perf_targets": ("Proposed targets (seconds): {tg} — pending benchmark on the deployed host.", "Target usulan (detik): {tg} — menunggu benchmark di server.",
                     "Sasaran dicadangkan (saat): {tg} — menunggu penanda aras.", "拟定目标（秒）：{tg}——待在部署主机上基准测试。",
                     "目標値（秒）：{tg} — 本番環境でのベンチマーク待ち。", "Objetivos propuestos (s): {tg}; pendiente de prueba en el servidor."),
    "dl_timing": ("Timing log (CSV)", "Log waktu (CSV)", "Log masa (CSV)", "耗时日志 (CSV)", "時間ログ (CSV)", "Registro de tiempos (CSV)"),
}

TYPE_NAMES = {
    "numeric": ("Numeric (scale)", "Numerik (skala)", "Numerik (skala)", "数值（尺度）", "数値（尺度）", "Numérico (escala)"),
    "ordinal": ("Ordinal (ranked, e.g. Likert)", "Ordinal (peringkat, mis. Likert)", "Ordinal (pangkat, cth. Likert)", "有序（如李克特）", "順序（例：リッカート）", "Ordinal (p. ej. Likert)"),
    "categorical": ("Categorical (groups)", "Kategorik (kelompok)", "Kategori (kumpulan)", "分类（组别）", "カテゴリ（群）", "Categórico (grupos)"),
    "date": ("Date", "Tanggal", "Tarikh", "日期", "日付", "Fecha"),
    "identifier": ("Identifier / free text (excluded)", "ID / teks bebas (tidak dianalisis)", "ID / teks bebas (dikecualikan)", "标识/自由文本（排除）", "ID／自由記述（除外）", "ID / texto libre (excluido)"),
}

STATUS = {
    "met": ("met", "terpenuhi", "dipenuhi", "满足", "満たす", "cumple"),
    "not met": ("not met", "tidak terpenuhi", "tidak dipenuhi", "不满足", "満たさない", "no cumple"),
    "cannot be tested": ("cannot be tested", "tidak bisa diuji", "tidak boleh diuji", "无法检验", "検定不可", "no evaluable"),
    "user review": ("user review", "perlu dicek pengguna", "semakan pengguna", "需人工检查", "要確認", "revisión del usuario"),
    "declared": ("declared", "dinyatakan", "diisytiharkan", "已声明", "宣言済み", "declarado"),
    "not declared": ("not declared", "belum dinyatakan", "belum diisytiharkan", "未声明", "未宣言", "no declarado"),
    "warning": ("warning", "peringatan", "amaran", "警告", "警告", "advertencia"),
}

CHECKS = {
    "Normality": ("Normality", "Normalitas", "Normaliti", "正态性", "正規性", "Normalidad"),
    "Equal variances": ("Equal variances", "Homogenitas varians", "Varians sama", "方差齐性", "等分散性", "Igualdad de varianzas"),
    "Expected counts": ("Expected counts", "Frekuensi harapan", "Kekerapan jangkaan", "期望频数", "期待度数", "Frecuencias esperadas"),
    "Multicollinearity": ("Multicollinearity", "Multikolinearitas", "Multikolineariti", "多重共线性", "多重共線性", "Multicolinealidad"),
    "Linearity & constant variance": ("Linearity & constant variance", "Linearitas & varians konstan", "Kelinearan & varians malar", "线性与方差齐性", "線形性と等分散", "Linealidad y varianza constante"),
    "Independence of observations": ("Independence of observations", "Independensi observasi", "Kebebasan pemerhatian", "观测独立性", "観測の独立性", "Independencia de observaciones"),
}

QUESTIONS = {
    "relationship": ("Relationship between two variables (correlation)", "Hubungan dua variabel (korelasi)", "Hubungan dua pemboleh ubah (korelasi)",
                     "两个变量的关系（相关）", "2変数の関係（相関）", "Relación entre dos variables (correlación)"),
    "difference": ("Difference between groups", "Perbedaan antar kelompok", "Perbezaan antara kumpulan", "组间差异", "群間の差", "Diferencia entre grupos"),
    "association": ("Association between two categorical variables", "Asosiasi dua variabel kategorik", "Perkaitan dua pemboleh ubah kategori",
                    "两个分类变量的关联", "2つのカテゴリ変数の関連", "Asociación entre dos variables categóricas"),
    "prediction": ("Predict / explain an outcome (regression)", "Prediksi / menjelaskan variabel hasil (regresi)", "Ramal / terangkan hasil (regresi)",
                   "预测/解释结果（回归）", "結果の予測・説明（回帰）", "Predecir / explicar un resultado (regresión)"),
    "paired": ("Before–after / paired measurements", "Sebelum–sesudah / data berpasangan", "Sebelum–selepas / ukuran berpasangan", "前后测/配对测量",
               "事前・事後／対応のある測定", "Antes–después / mediciones pareadas"),
}

TARGETS = {
    "means": ("Average values (means)", "Nilai rata-rata (mean)", "Nilai purata (min)", "平均值（均值）", "平均値", "Valores promedio (medias)"),
    "ranks": ("Typical / ranked values (which group tends to be higher)", "Nilai tipikal/peringkat (kelompok mana cenderung lebih tinggi)",
              "Nilai tipikal/pangkat (kumpulan mana cenderung lebih tinggi)", "典型值/秩次（哪组倾向更高）", "典型値・順位（どの群が高い傾向か）",
              "Valores típicos / rangos (qué grupo tiende a ser mayor)"),
}

THEME_NAMES = {
    "ocean": ("Ocean blue", "Biru laut", "Biru laut", "海洋蓝", "オーシャンブルー", "Azul océano"),
    "sage": ("Sage green", "Hijau sage", "Hijau sage", "鼠尾草绿", "セージグリーン", "Verde salvia"),
    "sunset": ("Sunset orange", "Jingga senja", "Jingga senja", "日落橙", "サンセットオレンジ", "Naranja atardecer"),
    "grape": ("Grape purple", "Ungu anggur", "Ungu anggur", "葡萄紫", "グレープパープル", "Morado uva"),
    "contrast": ("High contrast", "Kontras tinggi", "Kontras tinggi", "高对比度", "ハイコントラスト", "Alto contraste"),
}

GLOSSARY = {
    "p-value": ("The probability of a result at least this extreme if there were truly no effect. Small p (< α) means the data are unlikely under 'no effect'. It is not the probability that the hypothesis is true.",
                "Peluang mendapat hasil seekstrem ini jika sebenarnya tidak ada efek. p kecil (< α) berarti data tidak sesuai dengan anggapan 'tidak ada efek'. Ini bukan peluang hipotesis benar.",
                "Kebarangkalian mendapat keputusan seekstrem ini jika sebenarnya tiada kesan. p kecil (< α) bermaksud data tidak selari dengan 'tiada kesan'.",
                "若实际上不存在效应，得到至少如此极端结果的概率。p 小（< α）表示数据与“无效应”不符；它不是假设为真的概率。",
                "効果が本当にない場合に、これ以上極端な結果が得られる確率。p が小さい（< α）ほど「効果なし」と矛盾します。仮説が正しい確率ではありません。",
                "Probabilidad de un resultado al menos tan extremo si no hubiera efecto. p pequeño (< α) indica datos poco probables sin efecto. No es la probabilidad de que la hipótesis sea cierta."),
    "Effect size": ("How large the difference or relationship is, independent of sample size (e.g. Cohen's d, r, η², Cramér's V). Report it next to p.",
                    "Seberapa besar perbedaan atau hubungan, tidak tergantung ukuran sampel (mis. Cohen's d, r, η², Cramér's V). Laporkan bersama p.",
                    "Sejauh mana besarnya perbezaan atau hubungan, tanpa bergantung pada saiz sampel. Laporkan bersama p.",
                    "差异或关系有多大，不受样本量影响（如 Cohen's d、r、η²、Cramér's V）。应与 p 一同报告。",
                    "差や関係の大きさ（標本サイズに依存しない）。例：Cohen の d、r、η²、Cramér の V。p と一緒に報告します。",
                    "Qué tan grande es la diferencia o relación, independiente del tamaño muestral (d de Cohen, r, η², V de Cramér). Repórtelo junto a p."),
    "Confidence interval (CI)": ("A range of plausible values for the true effect. A 95% CI that excludes 0 corresponds to p < .05.",
                                 "Rentang nilai yang masuk akal untuk efek sebenarnya. CI 95% yang tidak memuat 0 setara dengan p < 0,05.",
                                 "Julat nilai munasabah bagi kesan sebenar. CI 95% yang tidak merangkumi 0 setara dengan p < 0.05.",
                                 "真实效应的合理取值范围。不包含 0 的 95% CI 对应 p < .05。", "真の効果としてあり得る値の範囲。0 を含まない 95% CI は p < .05 に対応します。",
                                 "Rango de valores plausibles del efecto real. Un IC 95% que excluye 0 equivale a p < .05."),
    "Normality": ("Whether data (or residuals) follow a bell-shaped distribution. Mean-based tests assume it; rank-based tests do not.",
                  "Apakah data (atau residual) berbentuk lonceng. Uji berbasis mean mengasumsikannya; uji berbasis rank tidak.",
                  "Sama ada data (atau baki) berbentuk loceng. Ujian purata mengandaikannya; ujian pangkat tidak.",
                  "数据（或残差）是否呈钟形分布。均值检验假设正态，秩检验不需要。", "データ（または残差）が釣鐘型に従うか。平均の検定は前提とし、順位の検定は前提としません。",
                  "Si los datos (o residuos) siguen una forma de campana. Las pruebas de medias la suponen; las de rangos no."),
    "Likert scale": ("Ordered answer options such as 1 = strongly disagree … 5 = strongly agree. Single items are ordinal; an average of several reliable items is often treated as numeric.",
                     "Pilihan jawaban berurutan, mis. 1 = sangat tidak setuju … 5 = sangat setuju. Satu item bersifat ordinal; rata-rata beberapa item yang reliabel sering diperlakukan sebagai numerik.",
                     "Pilihan jawapan tersusun seperti 1 = sangat tidak setuju … 5 = sangat setuju. Satu item adalah ordinal; purata beberapa item boleh dianggap numerik.",
                     "有序选项，如 1=非常不同意…5=非常同意。单个题项是有序变量；多个可靠题项的平均常被视为数值。",
                     "1＝全くそう思わない…5＝とてもそう思う のような順序付き選択肢。単一項目は順序尺度、信頼できる複数項目の平均は数値として扱うことが多いです。",
                     "Opciones ordenadas como 1 = muy en desacuerdo … 5 = muy de acuerdo. Un ítem es ordinal; el promedio de varios ítems fiables suele tratarse como numérico."),
    "Outlier": ("A value far from the rest (here: outside Q1 − 1.5·IQR or Q3 + 1.5·IQR). Check it before removing — it may be real.",
                "Nilai yang jauh dari data lain (di sini: di luar Q1 − 1,5·IQR atau Q3 + 1,5·IQR). Cek dulu sebelum dihapus — bisa jadi nyata.",
                "Nilai yang jauh daripada yang lain (di luar Q1 − 1.5·IQR atau Q3 + 1.5·IQR). Semak sebelum membuang.",
                "远离其他数据的值（此处指超出 Q1 − 1.5·IQR 或 Q3 + 1.5·IQR）。删除前请核实，它可能是真实值。",
                "他から大きく離れた値（ここでは Q1 − 1.5·IQR 未満または Q3 + 1.5·IQR 超）。実在の値かもしれないので削除前に確認してください。",
                "Valor alejado del resto (fuera de Q1 − 1,5·RIC o Q3 + 1,5·RIC). Revíselo antes de eliminarlo: puede ser real."),
}
''',
}
_SWIFTSTAT_ORDER = ['config', 'i18n', 'io', 'types', 'quality', 'assumptions', 'methods', 'recommend', 'explain', 'report', 'sample', 'reliability', 'power', 'insights', 'ui_text']
_SWIFTSTAT_BUILD = "dd7cfc96da58"


def _install_swiftstat_core():
    pkg = _sys.modules.get("swiftstat_core")
    if pkg is not None and getattr(pkg, "__bundled__", None) == _SWIFTSTAT_BUILD:
        return
    pkg = _types.ModuleType("swiftstat_core")
    pkg.__path__ = []
    pkg.__package__ = "swiftstat_core"
    pkg.__bundled__ = _SWIFTSTAT_BUILD
    _sys.modules["swiftstat_core"] = pkg
    for _name in _SWIFTSTAT_ORDER:
        _full = "swiftstat_core." + _name
        _mod = _types.ModuleType(_full)
        _mod.__package__ = "swiftstat_core"
        _mod.__file__ = "<bundled swiftstat_core/" + _name + ".py>"
        _sys.modules[_full] = _mod
        exec(compile(_SWIFTSTAT_SOURCES[_name], _mod.__file__, "exec"), _mod.__dict__)
        setattr(pkg, _name, _mod)


_install_swiftstat_core()

# ======================================================================= application
import re
import time
from contextlib import contextmanager
from datetime import datetime, timedelta

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from scipy import stats

from swiftstat_core import assumptions as A
from swiftstat_core import config as C
from swiftstat_core import insights as INS
from swiftstat_core import methods as M
from swiftstat_core import power as PW
from swiftstat_core import quality as Q
from swiftstat_core import recommend as R
from swiftstat_core import reliability as REL
from swiftstat_core import types as T
from swiftstat_core.explain import apa_sentence, explanation, thesis_paragraph, transparency_record
from swiftstat_core.i18n import LANGS
from swiftstat_core.io import EnvelopeError, list_sheets, load_dataset
from swiftstat_core.report import build_pdf
from swiftstat_core.sample import SEEDED_ISSUES, sample_csv_bytes
from swiftstat_core.ui_text import CHECKS, GLOSSARY, QUESTIONS, STATUS, TARGETS, THEME_NAMES, TYPE_NAMES, UI

st.set_page_config(
    page_title="SwiftStat · Guided, transparent statistics",
    page_icon=":material/query_stats:",
    layout="wide",
    initial_sidebar_state="expanded",
    menu_items={
        "About": "**SwiftStat " + C.APP_VERSION + "** — guided, transparent statistical analysis for students. "
                 "Capstone Design Group 4, Industrial Engineering, President University. "
                 "Your data stays in this session only and is never stored or shared.",
        "Get help": None,
        "Report a bug": None,
    },
)

LANG_KEYS = list(LANGS.keys())
STEP_KEYS = ["upload", "variables", "quality", "explore", "reliability", "insights", "analyse", "report",
             "samplesize", "guide", "privacy", "lobby"]

THEMES = {
    "ocean": {"accent": "#1F6FEB", "deep": "#14213D", "palette": ["#1F6FEB", "#F28C28", "#14213D", "#7FB3FF", "#C2410C", "#5B6B8C"]},
    "sage": {"accent": "#4F7A68", "deep": "#26372F", "palette": ["#4F7A68", "#D9A441", "#26372F", "#9CC0AE", "#A0522D", "#6E7F76"]},
    "sunset": {"accent": "#C2410C", "deep": "#5F0F40", "palette": ["#E8590C", "#5F0F40", "#F4A259", "#9A031E", "#2A9D8F", "#7A5C61"]},
    "grape": {"accent": "#7048E8", "deep": "#2B1B5A", "palette": ["#7048E8", "#F59F00", "#2B1B5A", "#B197FC", "#E8590C", "#5C5F66"]},
    "contrast": {"accent": "#0B57D0", "deep": "#000000", "palette": ["#0B57D0", "#B3261E", "#000000", "#146C2E", "#7D5260", "#5F6368"]},
}


# ============================================================== state & helpers
def init_state():
    ss = st.session_state
    defaults = dict(raw=None, info=None, types_df=None, types_confirmed=False, work=None, change_log=[], resolved={},
                    analyses=[], perf=[], alpha=C.DEFAULT_ALPHA, independence=False, last_active=datetime.now(),
                    step="lobby", file_bytes=None, file_name=None, last_upload=None, last_result=None,
                    lang="en", theme="ocean", insights=None, prefill=None)
    for k, v in defaults.items():
        if k not in ss:
            ss[k] = v


def clear_session(reason_key: str):
    keep = {"step", "lang", "theme"}
    for k in list(st.session_state.keys()):
        if k not in keep:
            del st.session_state[k]
    init_state()
    st.session_state.step = "upload"
    st.session_state["_cleared"] = reason_key


init_state()
ss = st.session_state
LI = LANG_KEYS.index(ss.lang)


def t(key: str, **kw) -> str:
    row = UI.get(key)
    if row is None:
        return key
    txt = row[LI] if LI < len(row) and row[LI] else row[0]
    return txt.format(**kw) if kw else txt


def pick(d: dict, key: str) -> str:
    row = d.get(key)
    if row is None:
        return key
    return row[LI] if LI < len(row) and row[LI] else row[0]


if ss.raw is not None and datetime.now() - ss.last_active > timedelta(minutes=C.SESSION_IDLE_MINUTES):
    clear_session("cleared_idle")
ss.last_active = datetime.now()


def is_dark() -> bool:
    try:
        return st.context.theme.type == "dark"
    except Exception:
        return False


TH = THEMES.get(ss.theme, THEMES["ocean"])
DARK = is_dark()
PLOT_TEMPLATE = "plotly_dark" if DARK else "plotly_white"


def show_df(df, **kw):
    try:
        return st.dataframe(df, width="stretch", **kw)
    except Exception:
        return st.dataframe(df, **kw)


def show_fig(fig, key=None):
    grid = "#2A313C" if DARK else "#EDF1F6"
    fig.update_layout(template=PLOT_TEMPLATE, colorway=TH["palette"], margin=dict(t=36, l=14, r=14, b=14),
                      paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                      font=dict(family='"Segoe UI Variable Text","Segoe UI",-apple-system,"Helvetica Neue",Roboto,Arial,sans-serif', size=13),
                      hoverlabel=dict(font_size=12), legend=dict(bgcolor="rgba(0,0,0,0)"))
    fig.update_xaxes(gridcolor=grid, zeroline=False, linecolor=grid)
    fig.update_yaxes(gridcolor=grid, zeroline=False, linecolor=grid)
    try:
        st.plotly_chart(fig, width="stretch", key=key)
    except Exception:
        st.plotly_chart(fig, key=key)


def metric(where, *a, **k):
    """Metric without the trend arrow (deltas here are notes, not changes)."""
    try:
        return where.metric(*a, delta_arrow="off", **k)
    except TypeError:
        return where.metric(*a, **k)


def button_row(n: int):
    """A left-aligned row of buttons (falls back to columns on older Streamlit)."""
    try:
        row = st.container(horizontal=True, gap="small")
        return [row] * n
    except TypeError:
        return st.columns(n)


def dl(where, key: str, data, fname: str, **kw):
    """Download button with a consistent label and icon."""
    try:
        return where.download_button(t(key), data, fname, icon=":material/download:", **kw)
    except TypeError:
        return where.download_button(t(key), data, fname, **kw)


@contextmanager
def timed(label: str, budget_key: str | None = None):
    t0 = time.perf_counter()
    yield
    dt = time.perf_counter() - t0
    ss.perf = ss.perf[-49:]
    ss.perf.append({"time": datetime.now().strftime("%H:%M:%S"), "step": label, "seconds": round(dt, 3),
                    "target_s": C.PERF_TARGETS_S.get(budget_key), "rows": None if ss.work is None else len(ss.work)})


def types_map() -> dict:
    return {} if ss.types_df is None else dict(zip(ss.types_df["column"], ss.types_df["type"]))


def typed() -> pd.DataFrame:
    return T.build_typed(ss.work, types_map())


def cols_of(*kinds):
    return [c for c, k in types_map().items() if k in kinds]


def pill(status: str) -> str:
    cls = {"met": "ok", "declared": "ok", "not met": "bad", "user review": "rev", "not declared": "rev",
           "warning": "rev"}.get(status, "na")
    return f"<span class='ss-pill {cls}'>{pick(STATUS, status)}</span>"


def card(html: str, kind: str = ""):
    st.markdown(f"<div class='ss-card {kind}'>{html}</div>", unsafe_allow_html=True)


def step_header(n: int | None, title: str, sub: str | None = None):
    eb = t("step_of", n=n, total=8) if n else t("nav_tools")
    st.markdown(f"<div class='ss-eyebrow'>{eb}</div><h2 class='ss-title'>{title}</h2>"
                + (f"<div class='ss-sub'>{sub}</div>" if sub else "") + "<div class='ss-rule'></div>", unsafe_allow_html=True)


def need_upload():
    if ss.raw is None:
        st.info(t("need_upload"))
        if st.button(t("go_upload"), type="primary", icon=":material/upload_file:", key=f"go_up_{ss.step}"):
            go_to("upload")
        st.stop()


def need_types():
    need_upload()
    if not ss.types_confirmed:
        st.info(t("need_types"))
        if st.button(t("go_variables"), type="primary", icon=":material/tune:", key=f"go_vars_{ss.step}"):
            go_to("variables")
        st.stop()


def step_footer():
    """Back / Next buttons at the end of every workflow step, so the guided flow never dead-ends."""
    if ss.step not in WORKFLOW or ss.step == "upload":
        return
    i = WORKFLOW.index(ss.step)
    st.markdown("<div class='ss-rule' style='margin-top:2rem'></div>", unsafe_allow_html=True)
    c1, _, c3 = st.columns([1, 2, 1.4])
    if c1.button(t("nav_back"), icon=":material/arrow_back:", key="foot_back", use_container_width=True):
        go_to(WORKFLOW[i - 1])
    if i < len(WORKFLOW) - 1:
        nxt = WORKFLOW[i + 1]
        if c3.button(t("nav_next", step=t("nav_" + nxt)), type="primary", icon=":material/arrow_forward:",
                     key="foot_next", use_container_width=True):
            go_to(nxt)


def go_to(step: str):
    ss.step = step
    st.rerun()


def check_rows(checks):
    return pd.DataFrame([{t("col_assumption"): pick(CHECKS, c.name), t("col_applies"): c.applies_to,
                          t("col_status"): pick(STATUS, c.status), t("col_evidence"): c.detail} for c in checks])


# ============================================================== style (v0.6 interface)
WORKFLOW = STEP_KEYS[:8]
TOOLS = [k for k in STEP_KEYS[8:] if k != "lobby"]
SURF = "#14181F" if DARK else "#FFFFFF"
BG = "#0E1116" if DARK else "#F7F8FA"
INK = "#E7EAEE" if DARK else "#111827"
MUTED = "#98A2B3" if DARK else "#5F6B7A"
LINE = "#262C36" if DARK else "#E4E7EC"
FONT = ('"Segoe UI Variable Text","Segoe UI",-apple-system,BlinkMacSystemFont,"SF Pro Text","Helvetica Neue",'
        'Inter,Roboto,"Noto Sans",Arial,sans-serif')
FONT_D = ('"Segoe UI Variable Display","Segoe UI",-apple-system,BlinkMacSystemFont,"SF Pro Display","Helvetica Neue",'
          'Inter,Roboto,"Noto Sans",Arial,sans-serif')
MONO = '"JetBrains Mono","Cascadia Code","SF Mono",Consolas,"Roboto Mono",monospace'

st.markdown(f"""
<style>
:root {{ --accent:{TH['accent']}; --deep:{TH['deep']}; --surf:{SURF}; --bg:{BG}; --ink:{INK}; --muted:{MUTED}; --line:{LINE};
        --font:{FONT}; --font-d:{FONT_D}; --mono:{MONO}; --r:10px; --r-sm:8px;
        --soft: color-mix(in srgb, var(--ink) 3.5%, var(--surf));
        --shadow: 0 1px 2px rgba(16,24,40,.04); }}
/* ---------- canvas & type ---------- */
.stApp {{ background: var(--bg); color: var(--ink); font-family: var(--font); -webkit-font-smoothing: antialiased; }}
.stApp :is(p, li, label, input, textarea, button, th, td, small, h1, h2, h3, h4, h5, h6),
.stApp div[data-testid="stMarkdownContainer"] {{ font-family: var(--font); }}
.stApp :is(h1, h2, h3, h4) {{ font-family: var(--font-d); color: var(--ink); letter-spacing: -.01em; }}
.stApp h2 {{ font-size: 1.6rem; font-weight: 650; }}
.stApp h3 {{ font-size: 1.12rem; font-weight: 600; margin-top: 1.6rem; }}
.stApp h4 {{ font-size: .98rem; font-weight: 600; margin-top: 1.2rem; }}
.stApp p, .stApp li {{ line-height: 1.6; font-size: .95rem; }}
div[data-testid="stCaptionContainer"], .stCaption {{ color: var(--muted) !important; }}
code, pre, .stCode {{ font-family: var(--mono) !important; }}
.block-container {{ padding: 2.4rem 3rem 4rem 3rem; max-width: 1180px; }}
header[data-testid="stHeader"] {{ background: transparent; }}
.stDeployButton, [data-testid="stAppDeployButton"], footer, #MainMenu + div:empty {{ display: none !important; }}
/* ---------- sidebar ---------- */
section[data-testid="stSidebar"] {{ background: var(--surf); border-right: 1px solid var(--line); }}
section[data-testid="stSidebar"] .block-container, section[data-testid="stSidebar"] > div {{ padding-top: 1rem; }}
.ss-brand {{ display:flex; align-items:center; gap:10px; margin: 2px 0 0 0; }}
.ss-logo {{ width:28px; height:28px; border-radius:7px; display:grid; place-items:center; color:#fff; font-weight:700; font-size:.85rem;
           background: var(--accent); }}
.ss-brand b {{ font-family: var(--font-d); font-size: 1.08rem; font-weight: 650; letter-spacing:-.01em; color: var(--ink); }}
.ss-tag {{ color: var(--muted); font-size: .78rem; margin: 6px 0 12px 0; line-height:1.45; }}
.ss-navlabel {{ font-size:.68rem; font-weight:600; letter-spacing:.08em; text-transform:uppercase; color: var(--muted); margin: 0 0 4px 10px; line-height:1.4; padding-top: 2px; }}
section[data-testid="stSidebar"] .stButton > button {{ width:100%; justify-content:flex-start; text-align:left; border-radius: var(--r-sm);
           border:0; background:transparent; color: var(--ink); padding: .38rem .6rem; min-height: 0; font-weight:500; box-shadow:none; }}
section[data-testid="stSidebar"] .stButton > button p {{ font-size: .9rem; }}
section[data-testid="stSidebar"] .stButton > button > div, section[data-testid="stSidebar"] .stButton > button > div > span {{ justify-content: flex-start !important; width: 100%; gap: .55rem; }}
section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"]:has(.ss-navlabel) {{ margin: 0; }}
section[data-testid="stSidebar"] div[data-testid="stElementContainer"]:has(.ss-navlabel) {{ margin-top: .5rem; }}
section[data-testid="stSidebar"] .stButton > button span[data-testid="stIconMaterial"] {{ font-size: 1.1rem; color: var(--muted); }}
section[data-testid="stSidebar"] .stButton > button:hover {{ background: var(--soft); color: var(--ink); }}
.stApp section[data-testid="stSidebar"] .stButton > button[kind="primary"] {{ background: color-mix(in srgb, var(--accent) 9%, var(--surf)); border-color: color-mix(in srgb, var(--accent) 25%, var(--line)); color: var(--ink); font-weight:600; }}
.stApp section[data-testid="stSidebar"] .stButton > button[kind="primary"] p {{ color: var(--ink); }}
.stApp section[data-testid="stSidebar"] .stButton > button[kind="primary"] span[data-testid="stIconMaterial"] {{ color: var(--accent); }}
section[data-testid="stSidebar"] div[data-testid="stVerticalBlock"] {{ gap: .15rem; }}
.ss-ds {{ border:1px solid var(--line); border-radius: var(--r-sm); padding:10px 12px; margin-top:8px; background: var(--soft); }}
.ss-ds .k {{ font-size:.68rem; letter-spacing:.08em; text-transform:uppercase; color:var(--muted); font-weight:600; }}
.ss-ds .v {{ font-family: var(--mono); font-size: .88rem; margin-top:3px; color: var(--ink); }}
.ss-ds .f {{ font-size:.78rem; color: var(--muted); word-break: break-all; margin-top:2px; }}
.ss-foot {{ font-size:.72rem; color: var(--muted); margin-top: 20px; padding-top: 12px; border-top: 1px solid var(--line); line-height:1.55; }}
/* ---------- stepper ---------- */
.ss-stepper {{ display:flex; gap:0; align-items:center; margin: 0 0 26px 0; flex-wrap: wrap; row-gap: 8px; }}
.ss-stepper .s {{ display:flex; align-items:center; gap:7px; font-size:.8rem; color: var(--muted); white-space: nowrap; }}
.ss-stepper .s i {{ font-style:normal; width:20px; height:20px; border-radius:50%; display:grid; place-items:center; font-size:.7rem; font-weight:600;
           border:1px solid var(--line); background: var(--surf); color: var(--muted); }}
.ss-stepper .s.done {{ color: var(--ink); }}
.ss-stepper .s.done i {{ border-color: var(--accent); color: var(--accent); }}
.ss-stepper .s.cur {{ color: var(--ink); font-weight: 600; }}
.ss-stepper .s.cur i {{ background: var(--accent); border-color: var(--accent); color:#fff; }}
.ss-stepper .bar {{ flex: 0 0 22px; height:1px; background: var(--line); margin: 0 8px; }}
/* ---------- page header ---------- */
.ss-eyebrow {{ font-size:.72rem; font-weight:600; letter-spacing:.08em; text-transform:uppercase; color: var(--muted); margin-bottom: 6px; }}
.ss-title {{ font-family: var(--font-d); font-size: 1.75rem; font-weight: 650; letter-spacing:-.02em; color: var(--ink); line-height:1.2; margin:0; }}
.ss-sub {{ color: var(--muted); font-size: .98rem; margin: 8px 0 18px 0; max-width: 780px; line-height:1.6; }}
.ss-rule {{ height:1px; background: var(--line); margin: 4px 0 24px 0; }}
/* ---------- start page ---------- */
.ss-hero {{ padding: 8px 0 26px 0; margin: 0 0 24px 0; border-bottom: 1px solid var(--line); }}
.ss-hero .eb {{ font-size:.72rem; font-weight:600; letter-spacing:.08em; text-transform:uppercase; color: var(--accent); }}
.ss-hero h1 {{ color: var(--ink) !important; font-family: var(--font-d); font-size: 2.3rem; line-height:1.15; font-weight: 680;
           letter-spacing:-.025em; margin: 10px 0 12px 0; max-width: 820px; }}
.ss-hero p {{ color: var(--muted) !important; font-size: 1.02rem; max-width: 720px; margin:0; line-height:1.65; }}
.ss-hero .chips {{ margin-top: 18px; display:flex; flex-wrap:wrap; gap: 6px 22px; }}
.ss-hero .chips span {{ font-size:.86rem; color: var(--ink); display:inline-flex; align-items:center; gap:7px; }}
.ss-hero .chips span:before {{ content:""; width:6px; height:6px; border-radius:50%; background: var(--accent); }}
.ss-feats {{ display:grid; grid-template-columns: repeat(4, minmax(0,1fr)); gap: 0; margin: 0 0 30px 0;
           border:1px solid var(--line); border-radius: var(--r); background: var(--surf); overflow:hidden; }}
.ss-feat {{ padding: 18px 20px; border-right: 1px solid var(--line); }}
.ss-feat:last-child {{ border-right: 0; }}
.ss-feat .n {{ font-family: var(--mono); font-size:.75rem; color: var(--muted); margin-bottom:10px; }}
.ss-feat b {{ display:block; font-family: var(--font-d); font-size: .95rem; font-weight: 600; color: var(--ink); margin-bottom: 5px; }}
.ss-feat span {{ font-size: .85rem; color: var(--muted); line-height:1.55; }}
@media (max-width: 1000px) {{ .ss-feats {{ grid-template-columns: repeat(2, minmax(0,1fr)); }} .ss-feat:nth-child(2) {{ border-right:0; }}
           .ss-feat:nth-child(-n+2) {{ border-bottom:1px solid var(--line); }} .ss-hero h1 {{ font-size: 1.85rem; }} }}
/* ---------- surfaces ---------- */
.ss-card {{ background: var(--surf); border: 1px solid var(--line); border-radius: var(--r); padding: 13px 16px 13px 18px; margin: 8px 0 14px 0;
           color: var(--ink); line-height:1.6; font-size:.94rem; position:relative; }}
.ss-card:before {{ content:""; position:absolute; left:0; top:10px; bottom:10px; width:3px; border-radius: 0 3px 3px 0; background: var(--accent); }}
.ss-card.warn:before {{ background: #B45309; }} .ss-card.bad:before {{ background: #B42318; }} .ss-card.ok:before {{ background: #067647; }}
.ss-card.warn {{ background: color-mix(in srgb, #F79009 5%, var(--surf)); }}
.ss-card.bad  {{ background: color-mix(in srgb, #F04438 5%, var(--surf)); }}
.ss-card.ok   {{ background: color-mix(in srgb, #17B26A 5%, var(--surf)); }}
.ss-card h3 {{ margin: 2px 0 !important; }}
div[data-testid="stVerticalBlockBorderWrapper"]:has(> div > div[data-testid="stVerticalBlock"]) {{ border-radius: var(--r); }}
div[data-testid="stMetric"] {{ background: var(--surf); border:1px solid var(--line); border-radius: var(--r); padding: 14px 16px 12px 16px; }}
div[data-testid="stMetricLabel"] p {{ font-size:.74rem !important; font-weight:600; letter-spacing:.06em; text-transform: uppercase; color: var(--muted) !important; }}
div[data-testid="stMetricValue"] {{ font-family: var(--font-d); font-weight: 650; font-variant-numeric: tabular-nums; letter-spacing:-.015em; color: var(--ink); }}
div[data-testid="stExpander"] details {{ border-radius: var(--r); border:1px solid var(--line); background: var(--surf); }}
div[data-testid="stExpander"] summary p {{ font-weight: 550; }}
div[data-testid="stDataFrame"], div[data-testid="stDataEditor"] {{ border:1px solid var(--line); border-radius: var(--r); overflow:hidden; }}
div[data-testid="stPlotlyChart"] {{ background: var(--surf); border:1px solid var(--line); border-radius: var(--r); padding: 6px 4px 0 4px; }}
div[data-testid="stFileUploader"] section {{ border-radius: var(--r); border: 1px dashed color-mix(in srgb, var(--ink) 22%, var(--line));
           background: var(--surf); padding: 28px; }}
div[data-testid="stFileUploader"] section:hover {{ border-color: var(--accent); }}
div[data-testid="stAlert"] {{ border-radius: var(--r); }}
/* ---------- tabs ---------- */
div[data-baseweb="tab-list"] {{ gap: 2px; border-bottom: 1px solid var(--line); }}
button[data-baseweb="tab"] {{ padding: 8px 14px; background: transparent; }}
button[data-baseweb="tab"] p {{ font-weight: 500; color: var(--muted); }}
button[data-baseweb="tab"][aria-selected="true"] p {{ color: var(--ink); font-weight: 600; }}
div[data-baseweb="tab-highlight"] {{ background-color: var(--accent); height: 2px; }}
/* ---------- buttons ---------- */
.stApp .stButton > button, .stApp .stDownloadButton > button {{ border-radius: var(--r-sm); font-weight: 550; padding: .45rem 1rem;
           border: 1px solid var(--line); background: var(--surf); color: var(--ink); box-shadow: var(--shadow); transition: background .12s ease, border-color .12s ease; }}
.stApp .stButton > button:hover, .stApp .stDownloadButton > button:hover {{ border-color: color-mix(in srgb, var(--ink) 25%, var(--line)); background: var(--soft); color: var(--ink); }}
.stApp .stButton > button[kind="primary"], .stApp .stDownloadButton > button[kind="primary"] {{ background: var(--accent); border-color: var(--accent); color:#fff; }}
.stApp .stButton > button[kind="primary"]:hover, .stApp .stDownloadButton > button[kind="primary"]:hover {{
           background: color-mix(in srgb, var(--accent) 88%, #000); border-color: color-mix(in srgb, var(--accent) 88%, #000); color:#fff; }}
.stApp .stButton > button[kind="primary"] p, .stApp .stDownloadButton > button[kind="primary"] p {{ color:#fff; }}
.stApp :is(.stButton, .stDownloadButton) > button:focus-visible {{ outline: 2px solid var(--accent); outline-offset: 2px; }}
/* ---------- pills & numbers ---------- */
.ss-pill {{ display:inline-flex; align-items:center; gap:6px; padding:1px 9px; border-radius:6px; font-size:.74rem; font-weight:600; margin-right:6px;
           border:1px solid transparent; }}
.ss-pill:before {{ content:""; width:6px; height:6px; border-radius:50%; background: currentColor; }}
.ss-pill.ok {{ background: rgba(23,178,106,.08); border-color: rgba(23,178,106,.25); color:#067647; }}
.ss-pill.bad {{ background: rgba(240,68,56,.07); border-color: rgba(240,68,56,.25); color:#B42318; }}
.ss-pill.na {{ background: var(--soft); border-color: var(--line); color: var(--muted); }}
.ss-pill.rev {{ background: rgba(247,144,9,.08); border-color: rgba(247,144,9,.28); color:#B54708; }}
.ss-step {{ font-size:.72rem; text-transform:uppercase; letter-spacing:.08em; font-weight:600; color: var(--muted); }}
.ss-big {{ font-family: var(--font-d); font-size: 2.3rem; font-weight: 650; color: var(--ink); line-height: 1.1; letter-spacing:-.02em;
           font-variant-numeric: tabular-nums; margin: 10px 0 4px 0; }}
.ss-ins {{ background: var(--surf); border:1px solid var(--line); border-radius: var(--r); padding: 12px 16px; margin: 0 0 8px 0; font-size:.93rem; }}
.ss-ins em {{ font-style: normal; font-size:.68rem; font-weight:600; letter-spacing:.08em; text-transform:uppercase; color: var(--muted); margin-right: 8px; }}
.ss-ins small {{ color: var(--muted); font-family: var(--mono); font-size:.76rem; }}
</style>
""", unsafe_allow_html=True)

# ============================================================== sidebar
NAV_ICONS = {"lobby": "home", "upload": "upload_file", "variables": "tune", "quality": "cleaning_services", "explore": "bar_chart",
             "reliability": "fact_check", "insights": "auto_awesome", "analyse": "functions", "report": "description",
             "samplesize": "calculate", "guide": "menu_book", "privacy": "shield"}


def nav_button(key: str, label: str, done: bool = False):
    active = ss.step == key
    icon = f":material/{'check_circle' if done and not active else NAV_ICONS[key]}:"
    kind = "primary" if active else "secondary"
    try:
        clicked = st.button(label, key=f"nav_{key}", type=kind, icon=icon, use_container_width=True)
    except TypeError:
        clicked = st.button(label, key=f"nav_{key}", type=kind)
    if clicked and not active:
        ss.step = key
        st.rerun()


if "visited" not in ss:
    ss.visited = set()
ss.visited.add(ss.step)


def step_done(k: str) -> bool:
    return {"upload": ss.raw is not None, "variables": bool(ss.types_confirmed),
            "quality": bool(ss.resolved) or (ss.types_confirmed and "quality" in ss.visited),
            "explore": "explore" in ss.visited and ss.types_confirmed, "reliability": "reliability" in ss.visited and ss.types_confirmed,
            "insights": ss.insights is not None, "analyse": bool(ss.analyses), "report": bool(ss.get("pdf_built"))}.get(k, False)


with st.sidebar:
    st.markdown(f"<div class='ss-brand'><div class='ss-logo'>S</div><b>SwiftStat</b></div>"
                f"<div class='ss-tag'>{t('tagline_short')}</div>", unsafe_allow_html=True)
    nav_button("lobby", t("nav_lobby"))
    st.markdown(f"<div class='ss-navlabel'>{t('workflow')}</div>", unsafe_allow_html=True)
    for i, k in enumerate(WORKFLOW, 1):
        nav_button(k, f"{i}. {t('nav_' + k)}", step_done(k))
    st.markdown(f"<div class='ss-navlabel'>{t('nav_tools')}</div>", unsafe_allow_html=True)
    for k in TOOLS:
        nav_button(k, t("nav_" + k))
    st.markdown(f"<div class='ss-navlabel'>{t('dataset_card')}</div>", unsafe_allow_html=True)
    if ss.raw is not None:
        st.markdown(f"<div class='ss-ds'><div class='v'>{ss.work.shape[0]:,} × {ss.work.shape[1]}</div>"
                    f"<div class='f'>{ss.file_name}</div><div class='f'>{t('session_only', m=C.SESSION_IDLE_MINUTES)}</div></div>",
                    unsafe_allow_html=True)
        if st.button(t("clear_now"), key="clear_sidebar"):
            clear_session("cleared_manual")
            st.rerun()
    else:
        st.markdown(f"<div class='ss-ds'><div class='f'>{t('no_file')}</div></div>", unsafe_allow_html=True)
    st.markdown(f"<div class='ss-navlabel'>{t('settings')}</div>", unsafe_allow_html=True)
    lang = st.selectbox(t("language"), LANG_KEYS, index=LANG_KEYS.index(ss.lang), format_func=lambda k: LANGS[k])
    if lang != ss.lang:
        ss.lang = lang
        st.rerun()
    theme = st.selectbox(t("theme"), list(THEMES), index=list(THEMES).index(ss.theme), format_func=lambda k: pick(THEME_NAMES, k))
    if theme != ss.theme:
        ss.theme = theme
        st.rerun()
    ss.alpha = st.select_slider(t("alpha"), options=list(C.ALPHA_CHOICES), value=ss.alpha, help=t("alpha_help"))
    st.markdown(f"<div class='ss-foot'>{t('dark_hint')}<br>{C.APP_NAME} {C.APP_VERSION} · Capstone Design Group 4<br>President University</div>",
                unsafe_allow_html=True)

if ss.get("_cleared"):
    st.info(t(ss.pop("_cleared"), m=C.SESSION_IDLE_MINUTES))

step = ss.step
if step in WORKFLOW and step != "upload":
    cur = WORKFLOW.index(step)
    parts = []
    for i, k in enumerate(WORKFLOW):
        cls = "cur" if i == cur else ("done" if step_done(k) else "")
        mark = "✓" if (cls == "done") else str(i + 1)
        parts.append(f"<div class='s {cls}'><i>{mark}</i>{t('nav_' + k)}</div>")
    st.markdown("<div class='ss-stepper'>" + "<div class='bar'></div>".join(parts) + "</div>", unsafe_allow_html=True)

# ============================================================== 1 upload
# ============================================================== 0 lobby (v0.6.3 start page)
def LB(en: str, id_: str) -> str:
    return id_ if ss.lang in ("id", "ms") else en


LOBBY_CSS = """
<style>
section[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"], [data-testid="collapsedControl"] { display:none !important; }
.block-container { padding-top: 1.2rem !important; max-width: 1180px !important; }
.lb-nav { display:flex; align-items:center; justify-content:space-between; padding: 6px 2px 14px; }
.lb-nav .brand { display:flex; align-items:center; gap:10px; font-family: var(--font-d); font-weight:700; font-size:1.25rem; color: var(--ink); }
.lb-nav .brand i { font-style:normal; width:34px; height:34px; border-radius:10px; background: var(--accent); color:#fff; display:flex; align-items:center; justify-content:center; font-weight:800; }
.lb-nav .brand span { color: var(--accent); }
.lb-nav .meta { font-size:.82rem; color: var(--muted); display:flex; gap:18px; }
.lb-hero { position:relative; overflow:hidden; border-radius: 22px; padding: 54px 52px 46px; color:#fff;
  background: radial-gradient(900px 420px at 85% 10%, color-mix(in srgb, var(--accent) 55%, transparent), transparent 60%),
              linear-gradient(135deg, var(--deep) 0%, color-mix(in srgb, var(--deep) 70%, var(--accent)) 100%);
  display:grid; grid-template-columns: 1.15fr 1fr; gap: 28px; align-items:center; }
.lb-hero .eb { display:inline-block; font-size:.74rem; letter-spacing:.14em; text-transform:uppercase; font-weight:700;
  background: rgba(255,255,255,.12); border:1px solid rgba(255,255,255,.22); padding:5px 12px; border-radius:99px; }
.lb-hero h1 { font-family: "Iowan Old Style","Palatino Linotype","Book Antiqua",Palatino,Georgia,serif !important; color:#fff !important;
  font-size: 3.05rem !important; line-height:1.06 !important; font-weight:700 !important; letter-spacing:-.015em; margin: 18px 0 16px !important; padding:0 !important; }
.lb-hero h1 em { font-style: italic; color: color-mix(in srgb, var(--accent) 35%, #ffffff); }
.lb-hero p { color: rgba(255,255,255,.82) !important; font-size:1.06rem; line-height:1.65; max-width: 560px; margin:0; }
.lb-badges { display:flex; flex-wrap:wrap; gap:8px; margin-top: 22px; }
.lb-badges span { font-size:.8rem; background: rgba(255,255,255,.10); border:1px solid rgba(255,255,255,.2); border-radius:99px; padding:6px 12px; }
.lb-badges b { color:#fff; }
.lb-art { position:relative; height: 330px; }
.lb-art svg { width:100%; height:100%; }
@keyframes lbfloat { 0%,100% { transform: translateY(0) } 50% { transform: translateY(-7px) } }
.lb-chip { position:absolute; background:#fff; color: var(--ink); border-radius: 12px; padding: 9px 13px; font-size:.8rem; font-weight:600;
  box-shadow: 0 10px 26px rgba(0,0,0,.22); animation: lbfloat 5s ease-in-out infinite; display:flex; gap:8px; align-items:center; }
.lb-chip i { font-style:normal; width:20px; height:20px; border-radius:6px; background: var(--accent); color:#fff; display:flex; align-items:center; justify-content:center; font-size:.72rem; }
.lb-chip.c2 { animation-delay: 1.2s } .lb-chip.c3 { animation-delay: 2.4s }
.lb-sec { margin: 54px 0 0; }
.lb-sec .k { font-size:.74rem; letter-spacing:.14em; text-transform:uppercase; font-weight:700; color: var(--accent); }
.lb-sec h2 { font-family: "Iowan Old Style","Palatino Linotype","Book Antiqua",Palatino,Georgia,serif !important; font-size: 2.05rem !important;
  color: var(--ink) !important; margin: 6px 0 8px !important; padding:0 !important; font-weight:700 !important; }
.lb-sec .sub { color: var(--muted); max-width: 720px; line-height:1.6; margin-bottom: 22px; }
.lb-stats { display:grid; grid-template-columns: repeat(3, 1fr); gap: 14px; }
.lb-stat { background: var(--surf); border:1px solid var(--line); border-radius: 16px; padding: 22px; }
.lb-stat .v { font-family: var(--font-d); font-size: 2.6rem; font-weight: 750; color: var(--accent); line-height:1; }
.lb-stat .v small { font-size: 1.1rem; color: var(--muted); font-weight:600; }
.lb-stat .l { margin-top: 8px; color: var(--ink); line-height:1.45; }
.lb-src { font-size:.78rem; color: var(--muted); margin-top: 10px; }
.lb-steps { display:grid; grid-template-columns: repeat(4, 1fr); gap: 12px; counter-reset: s; }
.lb-step { background: var(--surf); border:1px solid var(--line); border-radius: 16px; padding: 18px; position:relative; }
.lb-step .n { width:30px; height:30px; border-radius:9px; background: color-mix(in srgb, var(--accent) 12%, var(--surf)); color: var(--accent);
  font-weight:800; display:flex; align-items:center; justify-content:center; margin-bottom: 12px; }
.lb-step b { display:block; color: var(--ink); margin-bottom: 4px; }
.lb-step span { color: var(--muted); font-size:.88rem; line-height:1.5; }
.lb-feats { display:grid; grid-template-columns: repeat(3, 1fr); gap: 14px; }
.lb-feat { border-radius: 16px; padding: 22px; background: var(--surf); border:1px solid var(--line); }
.lb-feat .ic { width:40px; height:40px; border-radius:12px; background: var(--accent); color:#fff; display:flex; align-items:center; justify-content:center;
  font-weight:800; margin-bottom: 14px; font-size: 1.05rem; }
.lb-feat b { display:block; font-size:1.02rem; color: var(--ink); margin-bottom: 6px; }
.lb-feat span { color: var(--muted); line-height:1.55; font-size:.92rem; }
.lb-cmp { width:100%; border-collapse: separate; border-spacing:0; border:1px solid var(--line); border-radius:16px; overflow:hidden; background: var(--surf); font-size:.92rem; }
.lb-cmp th, .lb-cmp td { padding: 12px 14px; text-align:center; border-bottom:1px solid var(--line); color: var(--ink); }
.lb-cmp th:first-child, .lb-cmp td:first-child { text-align:left; }
.lb-cmp thead th { background: color-mix(in srgb, var(--accent) 6%, var(--surf)); font-weight:700; }
.lb-cmp td.us, .lb-cmp th.us { background: color-mix(in srgb, var(--accent) 10%, var(--surf)); font-weight:700; color: var(--accent); }
.lb-cmp tr:last-child td { border-bottom:0; }
.lb-cmp .y { display:inline-flex; width:24px; height:24px; border-radius:50%; background: var(--accent); color:#fff; align-items:center; justify-content:center; font-weight:800; font-size:.8rem; }
.lb-cmp .p { font-size:.75rem; font-weight:600; color: var(--muted); background: color-mix(in srgb, var(--muted) 12%, var(--surf)); padding:3px 9px; border-radius:99px; }
.lb-cmp .n { color: color-mix(in srgb, var(--muted) 60%, var(--surf)); }
.lb-trust { display:grid; grid-template-columns: repeat(4, 1fr); gap: 12px; }
.lb-trust div { border-radius:16px; padding: 20px; background: var(--deep); color:#fff; }
.lb-trust .v { font-family: var(--font-d); font-size: 1.9rem; font-weight: 750; }
.lb-trust .l { font-size:.86rem; opacity:.85; line-height:1.45; margin-top:4px; }
.lb-priv { display:grid; grid-template-columns: 1fr 1fr; gap: 14px; }
.lb-priv div { border:1px solid var(--line); border-radius:16px; padding: 20px; background: var(--surf); color: var(--ink); line-height:1.6; }
.lb-foot { margin: 56px 0 10px; padding-top: 18px; border-top:1px solid var(--line); color: var(--muted); font-size:.84rem; display:flex; justify-content:space-between; flex-wrap:wrap; gap:8px; }
.lb-cta-note { color: var(--muted); font-size:.85rem; margin-top: 6px; }
@media (max-width: 900px) {
  .lb-hero { grid-template-columns: 1fr; padding: 34px 26px; } .lb-art { display:none; }
  .lb-hero h1 { font-size: 2.2rem !important; } .lb-stats, .lb-feats, .lb-priv { grid-template-columns: 1fr; }
  .lb-steps, .lb-trust { grid-template-columns: 1fr 1fr; } }
</style>
"""

LOBBY_ART = """
<svg viewBox="0 0 420 330" xmlns="http://www.w3.org/2000/svg">
  <defs><linearGradient id="g1" x1="0" x2="0" y1="0" y2="1"><stop offset="0" stop-color="#ffffff" stop-opacity=".95"/><stop offset="1" stop-color="#ffffff" stop-opacity=".82"/></linearGradient></defs>
  <rect x="40" y="38" width="330" height="236" rx="18" fill="url(#g1)"/>
  <rect x="40" y="38" width="330" height="34" rx="18" fill="#ffffff"/>
  <circle cx="62" cy="55" r="5" fill="#FF6B6B"/><circle cx="78" cy="55" r="5" fill="#FFC857"/><circle cx="94" cy="55" r="5" fill="#4CD3A5"/>
  <path d="M70 232 C110 232 122 120 165 104 C208 120 220 232 262 232" fill="none" stroke="ACC" stroke-width="4" stroke-linecap="round"/>
  <path d="M70 232 C110 232 122 120 165 104 C208 120 220 232 262 232 Z" fill="ACC" fill-opacity=".10"/>
  <line x1="165" y1="104" x2="165" y2="232" stroke="ACC" stroke-dasharray="4 4" stroke-width="1.6"/>
  <g fill="DEEP" fill-opacity=".85"><rect x="286" y="190" width="16" height="42" rx="4"/><rect x="308" y="160" width="16" height="72" rx="4"/><rect x="330" y="128" width="16" height="104" rx="4"/></g>
  <line x1="62" y1="234" x2="352" y2="234" stroke="#c9d2e0" stroke-width="2"/>
  <circle cx="300" cy="96" r="30" fill="none" stroke="DEEP" stroke-width="7"/><line x1="321" y1="117" x2="344" y2="140" stroke="DEEP" stroke-width="9" stroke-linecap="round"/>
  <path d="M287 96 l9 9 l17 -19" fill="none" stroke="ACC" stroke-width="6" stroke-linecap="round" stroke-linejoin="round"/>
  <g fill="#ffffff"><path d="M24 120 l4 10 l10 4 l-10 4 l-4 10 l-4 -10 l-10 -4 l10 -4z" opacity=".9"/><path d="M392 228 l3 7 l7 3 l-7 3 l-3 7 l-3 -7 l-7 -3 l7 -3z" opacity=".7"/></g>
</svg>"""


def render_lobby():
    th = THEMES[ss.theme]
    st.markdown(LOBBY_CSS, unsafe_allow_html=True)
    st.markdown(f"""
<div class='lb-nav'><div class='brand'><i>S</i><div>Swift<span>Stat</span></div></div>
<div class='meta'><span>v{C.APP_VERSION}</span><span>Capstone Design · Group 4</span><span>President University</span></div></div>
<div class='lb-hero'>
  <div>
    <span class='eb'>{LB('Guided statistics for student research', 'Statistik terpandu untuk riset mahasiswa')}</span>
    <h1>{LB('From raw data to a result you can <em>defend.</em>', 'Dari data mentah ke hasil yang bisa kamu <em>pertahankan.</em>')}</h1>
    <p>{LB('Upload your questionnaire or experiment file. SwiftStat finds data problems, asks what you want to compare, picks a test whose assumptions hold, explains the result in plain words and writes the APA paragraph — with every step on record for your supervisor.',
           'Upload file kuesioner atau eksperimenmu. SwiftStat menemukan masalah data, menanyakan apa yang ingin kamu bandingkan, memilih uji yang asumsinya terpenuhi, menjelaskan hasilnya dengan bahasa sederhana dan menulis paragraf APA — setiap langkah tercatat untuk dosen pembimbing.')}</p>
    <div class='lb-badges'>
      <span><b>45/45</b> {LB('statistics verified', 'statistik terverifikasi')}</span>
      <span><b>31/31</b> {LB('advisor rules passed', 'aturan advisor lolos')}</span>
      <span><b>6</b> {LB('languages', 'bahasa')}</span>
      <span><b>Rp 0</b> · {LB('no account, no install', 'tanpa akun, tanpa instal')}</span>
    </div>
  </div>
  <div class='lb-art'>{LOBBY_ART.replace('ACC', th['accent']).replace('DEEP', th['deep'])}
    <div class='lb-chip' style='left:0;top:34px'><i>✓</i>Welch t-test · {LB('assumptions met', 'asumsi terpenuhi')}</div>
    <div class='lb-chip c2' style='right:4px;top:206px'><i>α</i>Cronbach's α = .757</div>
    <div class='lb-chip c3' style='left:26px;bottom:6px'><i>!</i>{LB('3 data issues found — you decide', '3 masalah data — kamu yang putuskan')}</div>
  </div>
</div>""", unsafe_allow_html=True)

    st.write("")
    b1, b2, b3 = st.columns([1.1, 1.1, 2.4])
    if b1.button(LB("Start my analysis", "Mulai analisis"), type="primary", icon=":material/rocket_launch:", use_container_width=True, key="lb_start"):
        go_to("upload")
    if b2.button(LB("Try with demo data", "Coba dengan data demo"), icon=":material/play_arrow:", use_container_width=True, key="lb_demo"):
        ss.file_bytes, ss.file_name, ss.raw = sample_csv_bytes(), "swiftstat_demo_students.csv", None
        go_to("upload")
    b3.markdown(f"<div class='lb-cta-note'>{LB('Takes about 10 minutes. Your file stays in this session only.', 'Sekitar 10 menit. File kamu hanya ada di sesi ini.')}</div>",
                unsafe_allow_html=True)
    lang = b3.selectbox(t("language"), LANG_KEYS, index=LANG_KEYS.index(ss.lang), format_func=lambda k: LANGS[k],
                        key="lb_lang", label_visibility="collapsed")
    if lang != ss.lang:
        ss.lang = lang
        st.rerun()

    steps = [
        (LB("Upload", "Upload"), LB("CSV or Excel, up to 10,000 × 50. Delimiter, header and sheet detected.", "CSV atau Excel, hingga 10.000 × 50. Delimiter, header dan sheet terdeteksi.")),
        (LB("Variables", "Variabel"), LB("Every column typed — numeric, Likert, category, ID — with the reason shown.", "Setiap kolom diberi tipe — numerik, Likert, kategori, ID — beserta alasannya.")),
        (LB("Data quality", "Kualitas data"), LB("Missing values, typos, outliers, duplicates. Nothing changes without your OK.", "Missing, typo, outlier, duplikat. Tidak ada yang berubah tanpa persetujuanmu.")),
        (LB("Explore", "Eksplorasi"), LB("Descriptives and charts chosen for each variable type.", "Statistik deskriptif dan grafik sesuai tipe variabel.")),
        (LB("Reliability", "Reliabilitas"), LB("Cronbach's α per scale and item validity against the r-table.", "Cronbach's α per skala dan validitas item terhadap r-tabel.")),
        (LB("Smart insights", "Insight otomatis"), LB("Every pair scanned, Holm-corrected so chance findings drop out.", "Semua pasangan dipindai, dikoreksi Holm agar temuan kebetulan tersaring.")),
        (LB("Analyse", "Analisis"), LB("Recommended test with decision path, assumption checks and effect size.", "Uji yang direkomendasikan dengan jalur keputusan, cek asumsi dan effect size.")),
        (LB("Report", "Laporan"), LB("One PDF: data changes, analyses, explanations and the R code to reproduce them.", "Satu PDF: perubahan data, analisis, penjelasan dan kode R untuk mereproduksinya.")),
    ]
    feats = [
        ("1", LB("Clean data, with consent", "Data bersih, dengan persetujuan"), LB("Issues are found automatically, previewed row by row and logged. Typos are never merged in bulk.", "Masalah ditemukan otomatis, dipratinjau per baris dan dicatat. Typo tidak pernah digabung massal.")),
        ("2", LB("The right test, explained", "Uji yang tepat, dijelaskan"), LB("Rule-based advisor: question first, then assumptions. You see why each test was chosen.", "Advisor berbasis aturan: pertanyaan dulu, lalu asumsi. Kamu lihat alasan tiap uji dipilih.")),
        ("3", LB("No silent switches", "Tidak ada ganti diam-diam"), LB("If a fallback test would answer a different question (means → ranks), SwiftStat tells you first.", "Jika uji pengganti menjawab pertanyaan berbeda (rata-rata → peringkat), SwiftStat memberi tahu dulu.")),
        ("4", LB("Write-up ready", "Siap ditulis"), LB("Five-part plain-language explanation and an APA results paragraph for every analysis.", "Penjelasan lima bagian dan paragraf hasil format APA untuk setiap analisis.")),
        ("5", LB("Supervisor-proof", "Siap dicek dosen"), LB("Transparency record with the equivalent R call — any result can be reproduced outside SwiftStat.", "Transparency record dengan perintah R setara — hasil bisa direproduksi di luar SwiftStat.")),
        ("6", LB("Plan before you collect", "Rencanakan sebelum ambil data"), LB("Sample-size planner (t, r, ANOVA, χ², regression, Slovin) and a guide to every test.", "Kalkulator ukuran sampel (t, r, ANOVA, χ², regresi, Slovin) dan panduan setiap uji.")),
    ]
    yes, no, part = "<span class='y'>✓</span>", "<span class='n'>—</span>", "<span class='p'>" + LB("partly", "sebagian") + "</span>"
    cmp_rows = [
        (LB("Checks your data and logs every change", "Cek data dan catat setiap perubahan"), no, part, no, part, yes),
        (LB("Recommends a test from your question and data", "Rekomendasi uji dari pertanyaan dan data"), no, no, no, part, yes),
        (LB("Warns when a test changes the hypothesis", "Peringatan jika uji mengubah hipotesis"), no, no, no, no, yes),
        (LB("Plain-language explanation + APA paragraph", "Penjelasan sederhana + paragraf APA"), no, part, part, yes, yes),
        (LB("Rule-based and reproducible", "Berbasis aturan dan bisa direproduksi"), part, yes, yes, no, yes),
        (LB("Free, browser, no install", "Gratis, di browser, tanpa instal"), no, no, part, part, yes),
    ]
    st.markdown(f"""
<div class='lb-sec'><div class='k'>{LB('Why it exists', 'Kenapa SwiftStat dibuat')}</div>
<h2>{LB('Students do the statistics alone.', 'Mahasiswa mengerjakan statistik sendirian.')}</h2>
<div class='sub'>{LB('We interviewed students and surveyed those who analyse their own thesis and coursework data. The same three problems kept coming back.', 'Kami mewawancarai dan menyurvei mahasiswa yang menganalisis data skripsi dan tugasnya sendiri. Tiga masalah yang sama terus muncul.')}</div>
<div class='lb-stats'>
 <div class='lb-stat'><div class='v'>9<small>/10</small></div><div class='l'>{LB('were unsure which statistical test to use', 'bingung memilih uji statistik yang tepat')}</div></div>
 <div class='lb-stat'><div class='v'>9<small>/10</small></div><div class='l'>{LB('found results hard to interpret and report', 'kesulitan menafsirkan dan melaporkan hasil')}</div></div>
 <div class='lb-stat'><div class='v'>7<small>/10</small></div><div class='l'>{LB('named data preparation as the hardest or most frequent problem', 'menyebut persiapan data sebagai masalah tersulit atau tersering')}</div></div>
</div><div class='lb-src'>{LB('Source: SwiftStat stakeholder questionnaire (n = 10) and five interviews, Sep 2026. Small sample — direction, not prevalence.', 'Sumber: kuesioner pemangku kepentingan SwiftStat (n = 10) dan lima wawancara, Sep 2026. Sampel kecil — menunjukkan arah, bukan prevalensi.')}</div></div>

<div class='lb-sec'><div class='k'>{LB('How it works', 'Cara kerja')}</div>
<h2>{LB('Eight steps. One decision at a time.', 'Delapan langkah. Satu keputusan setiap kali.')}</h2>
<div class='sub'>{LB('Each step asks one question, shows why it suggests what it suggests, and never moves on without you.', 'Setiap langkah menanyakan satu hal, menunjukkan alasan sarannya, dan tidak lanjut tanpa kamu.')}</div>
<div class='lb-steps'>""" + "".join(f"<div class='lb-step'><div class='n'>{i}</div><b>{a}</b><span>{b}</span></div>" for i, (a, b) in enumerate(steps, 1)) + f"""</div></div>

<div class='lb-sec'><div class='k'>{LB('What makes it different', 'Apa bedanya')}</div>
<h2>{LB('Smart where it helps. Transparent everywhere.', 'Pintar di tempat yang perlu. Transparan di semua tempat.')}</h2>
<div class='lb-feats'>""" + "".join(f"<div class='lb-feat'><div class='ic'>{n}</div><b>{a}</b><span>{b}</span></div>" for n, a, b in feats) + f"""</div></div>

<div class='lb-sec'><div class='k'>{LB('Compared with what students use today', 'Dibanding yang dipakai mahasiswa sekarang')}</div>
<h2>{LB('It fills the gap the others leave.', 'Mengisi celah yang ditinggalkan yang lain.')}</h2>
<table class='lb-cmp'><thead><tr><th></th><th>Excel</th><th>SPSS</th><th>JASP / jamovi</th><th>{LB('AI chat', 'Chat AI')}</th><th class='us'>SwiftStat</th></tr></thead><tbody>
""" + "".join(f"<tr><td>{r[0]}</td><td>{r[1]}</td><td>{r[2]}</td><td>{r[3]}</td><td>{r[4]}</td><td class='us'>{r[5]}</td></tr>" for r in cmp_rows) + f"""
</tbody></table><div class='lb-src'>{LB('“Partly” = only on request or only in some versions.', '“Sebagian” = hanya jika diminta atau hanya di sebagian versi.')} {LB('Based on the team’s benchmark of five tools (Capstone report, Table 2.4).', 'Berdasarkan benchmark lima alat oleh tim (laporan Capstone, Tabel 2.4).')}</div></div>

<div class='lb-sec'><div class='k'>{LB('Verified, not just claimed', 'Terverifikasi, bukan sekadar klaim')}</div>
<h2>{LB('Numbers you can trust.', 'Angka yang bisa dipercaya.')}</h2>
<div class='lb-trust'>
 <div><div class='v'>45/45</div><div class='l'>{LB('statistics match an independent exact reference (max error 1.7 × 10⁻¹³)', 'statistik cocok dengan referensi eksak independen (galat maks 1,7 × 10⁻¹³)')}</div></div>
 <div><div class='v'>31/31</div><div class='l'>{LB('method-advisor decision cases follow the written rules', 'kasus keputusan advisor mengikuti aturan tertulis')}</div></div>
 <div><div class='v'>4.2–6.0%</div><div class='l'>{LB('false-positive rate of the advisor’s decisions vs nominal 5% (simulation)', 'tingkat positif palsu keputusan advisor vs nominal 5% (simulasi)')}</div></div>
 <div><div class='v'>14/14</div><div class='l'>{LB('values identical to an independent run on a 60-respondent survey file', 'nilai identik dengan perhitungan independen pada file survei 60 responden')}</div></div>
</div></div>

<div class='lb-sec'><div class='k'>{LB('Privacy', 'Privasi')}</div>
<h2>{LB('Your data is yours.', 'Datamu milikmu.')}</h2>
<div class='lb-priv'>
 <div><b>{LB('Session-only', 'Hanya selama sesi')}</b><br>{LB('Files are processed in memory for your session and never written to disk or sent to other services. They are removed when you close the tab, press “Clear my data”, or after 30 idle minutes.', 'File diproses di memori selama sesimu dan tidak pernah ditulis ke disk atau dikirim ke layanan lain. File dihapus saat tab ditutup, menekan “Hapus data”, atau setelah 30 menit tidak aktif.')}</div>
 <div><b>{LB('No account, no tracking', 'Tanpa akun, tanpa pelacakan')}</b><br>{LB('No sign-up and usage statistics switched off. Please do not upload names, phone numbers or student IDs — SwiftStat does not need them.', 'Tanpa daftar dan statistik penggunaan dimatikan. Jangan upload nama, nomor HP atau NIM — SwiftStat tidak membutuhkannya.')}</div>
</div></div>

<div class='lb-foot'><span>SwiftStat v{C.APP_VERSION} · Capstone Design Group 4 · Industrial Engineering, President University</span>
<span>Andhika · Al Razi · Bella · Chisya · Helena · Yuliana — {LB('Lecturer', 'Dosen')}: Johan Krisnanto Runtuk, Ph.D.</span></div>
""", unsafe_allow_html=True)
    if st.button(LB("Start my analysis", "Mulai analisis") + " →", type="primary", key="lb_start2"):
        go_to("upload")


if step == "lobby":
    render_lobby()

elif step == "upload":
    st.markdown(f"<div class='ss-eyebrow'>{t('step_of', n=1, total=8)}</div><div class='ss-title' style='font-size:1.5rem'>{t('start_title')}</div>",
                unsafe_allow_html=True)
    c1, c2 = st.columns([3, 2], gap="large")
    with c1:
        up = st.file_uploader(t("upload_label", mb=C.MAX_FILE_MB), type=["csv", "xlsx"])
        if up is not None and up.name != ss.last_upload:
            ss.file_bytes, ss.file_name, ss.last_upload, ss.raw = up.getvalue(), up.name, up.name, None
    with c2:
        card("<b>" + t("privacy_title") + "</b> " + t("privacy_text", m=C.SESSION_IDLE_MINUTES))
        st.markdown("**" + t("no_data") + "**")
        if st.button(t("try_demo"), type="primary", icon=":material/play_arrow:"):
            ss.file_bytes, ss.file_name, ss.raw = sample_csv_bytes(), "swiftstat_demo_students.csv", None
        with st.expander(t("accepts_title")):
            st.markdown(t("accepts_body", rmin=C.MIN_ROWS, rmax=f"{C.MAX_ROWS:,}", cmin=C.MIN_COLS, cmax=C.MAX_COLS, mb=C.MAX_FILE_MB))
    if ss.file_bytes is not None:
        opts = {}
        st.markdown(f"#### {t('file_options')}")
        oc1, oc2, oc3 = st.columns(3)
        try:
            if ss.file_name.lower().endswith(".xlsx"):
                opts["sheet"] = oc1.selectbox(t("sheet"), list_sheets(ss.file_bytes, ss.lang))
            else:
                d = oc1.selectbox(t("delimiter"), ["auto", ",", ";"], format_func=lambda v: t("auto") if v == "auto" else v)
                opts["delimiter"] = None if d == "auto" else d
            hdr = oc2.selectbox(t("header_row"), ["auto"] + [str(i) for i in range(1, C.HEADER_SEARCH_ROWS + 1)],
                                format_func=lambda v: t("auto") if v == "auto" else v)
            opts["header_row"] = None if hdr == "auto" else int(hdr) - 1
            oc3.markdown("<div style='height:1.75rem'></div>", unsafe_allow_html=True)
            auto_demo = ss.raw is None and ss.file_name.startswith("swiftstat_demo")
            if oc3.button(t("load_file"), type="primary") or auto_demo:
                with timed("Load + type suggestion", "load_and_quality"):
                    df, info = load_dataset(ss.file_bytes, ss.file_name, lang=ss.lang, **opts)
                    ss.raw, ss.info, ss.work = df, info, df.copy()
                    ss.types_df = T.classify_all(df, ss.lang)
                    ss.types_confirmed, ss.change_log, ss.resolved, ss.analyses, ss.insights = False, [], {}, [], None
                st.toast(t("loaded"), icon=":material/check_circle:")
        except EnvelopeError as e:
            card(f"<b>{e.reason}</b><br>{t('next_step')}: {e.next_step}", "bad")
    if ss.raw is not None:
        info = ss.info
        m1, m2, m3, m4 = st.columns(4)
        m1.metric(t("rows"), f"{info.n_rows:,}")
        m2.metric(t("columns"), info.n_cols)
        metric(m3, t("file"), info.file_type.upper(), f"{info.size_kb:.0f} KB", delta_color="off")
        m4.metric(t("header_row"), info.header_row)
        if info.renamed_columns:
            st.warning(t("renamed") + ": " + "; ".join(f"'{a}' → '{b}'" for a, b in info.renamed_columns))
        if ss.file_name.startswith("swiftstat_demo"):
            with st.expander(t("seeded_title")):
                st.markdown("\n".join(f"- {s}" for s in SEEDED_ISSUES))
        st.markdown(f"#### {t('preview')}")
        show_df(ss.raw.head(30), height=340)
        if st.button(t("continue_to", step=t("nav_variables")) + " →", type="primary"):
            go_to("variables")

# ============================================================== 2 variables
elif step == "variables":
    step_header(2, t("vars_title"), t("vars_sub"))
    need_upload()
    tdf = ss.types_df.copy()
    tdf["suggested_l"] = tdf["suggested"].map(lambda k: pick(TYPE_NAMES, k))
    tdf["type_l"] = tdf["type"].map(lambda k: pick(TYPE_NAMES, k))
    label2code = {pick(TYPE_NAMES, k): k for k in T.TYPES}
    view = tdf[["column", "suggested_l", "type_l", "reason", "missing", "examples"]]
    try:
        edited = st.data_editor(view, hide_index=True, width="stretch", height=min(60 + 36 * len(view), 620),
                                column_config={
                                    "column": st.column_config.TextColumn(t("col_column"), disabled=True),
                                    "suggested_l": st.column_config.TextColumn(t("col_suggested"), disabled=True),
                                    "type_l": st.column_config.SelectboxColumn(t("col_choice"), options=list(label2code), required=True),
                                    "reason": st.column_config.TextColumn(t("col_reason"), disabled=True, width="large"),
                                    "missing": st.column_config.NumberColumn(t("col_missing"), disabled=True),
                                    "examples": st.column_config.TextColumn(t("col_examples"), disabled=True)},
                                key=f"types_editor_{ss.lang}")
    except Exception:
        edited = st.data_editor(view, hide_index=True, key=f"types_editor_{ss.lang}2")
    new_types = edited["type_l"].map(label2code)
    if st.button(t("confirm_types"), type="primary", icon=":material/check:"):
        for col, old, new in zip(tdf["column"], tdf["suggested"], new_types):
            if old != new:
                ss.change_log.append({"time": datetime.now().strftime("%H:%M:%S"), "issue": t("type_reclassified"), "column": col,
                                      "action": f"{old} → {new}", "rows_affected": 0, "before": old, "after": new,
                                      "data_changed": t("no_interp"), "changed": False})
        ss.types_df["type"] = new_types.values
        ss.types_confirmed = True
        go_to("quality")
    st.caption(t("changed_types", n=int((new_types.values != tdf["suggested"].values).sum())))
    with st.expander(t("rules_title")):
        st.markdown(t("rules_body", omin=C.ORDINAL_MIN_LEVELS, omax=C.ORDINAL_MAX_LEVELS, cmax=C.CATEGORICAL_MAX_LEVELS))

# ============================================================== 3 quality
elif step == "quality":
    step_header(3, t("qual_title"), t("qual_sub"))
    need_types()
    sig = (len(ss.change_log), len(ss.resolved), ss.work.shape, ss.lang)
    if ss.get("_issues_sig") != sig:
        with timed("Quality check", "load_and_quality"):
            ss._issues = Q.detect(ss.work, types_map(), ss.lang)
        ss._issues_sig = sig
    issues = ss._issues
    open_issues = [i for i in issues if i.key not in ss.resolved]
    score = Q.quality_score(ss.work, open_issues)
    m1, m2, m3, m4 = st.columns(4)
    m1.metric(t("health"), f"{score:.1f}%", help=t("health_help"))
    m2.metric(t("issues_found"), len(issues))
    m3.metric(t("still_open"), len(open_issues))
    m4.metric(t("changes_applied"), sum(1 for e in ss.change_log if e.get("changed")))
    st.progress(min(score / 100, 1.0))
    bulk = [i for i in open_issues if i.kind != "typo"]
    if any(i.kind == "typo" for i in open_issues):
        st.caption(t("typo_manual"))
    if bulk and st.button(t("apply_defaults"), icon=":material/done_all:"):
        for it in bulk:
            code = Q.options(it.kind, ss.lang)[0][0]
            ss.work, entry = Q.apply_option(ss.work, it, code, ss.lang)
            ss.change_log.append(entry)
            ss.resolved[it.key] = code
        st.rerun()
    if not issues:
        card(t("no_issues"), "ok")
    for it in issues:
        is_done = it.key in ss.resolved
        icon = ":material/check_circle:" if is_done else ":material/error_outline:"
        with st.expander(f"{icon} {Q.title(it.kind, ss.lang)} — {it.column} ({it.count})", expanded=not is_done and it.kind != "outlier"):
            st.write(it.detail)
            show_df(Q.preview_rows(ss.work, it, label=t("row_in_file")))
            opts = Q.options(it.kind, ss.lang)
            if is_done:
                st.success(t("decision_recorded") + ": " + dict(opts).get(ss.resolved[it.key], ss.resolved[it.key]))
            else:
                pick_lbl = st.radio(t("how_handle"), [o[1] for o in opts], key=f"opt_{it.key}")
                if st.button(t("confirm"), key=f"btn_{it.key}", type="primary"):
                    code = [o[0] for o in opts if o[1] == pick_lbl][0]
                    ss.work, entry = Q.apply_option(ss.work, it, code, ss.lang)
                    ss.change_log.append(entry)
                    ss.resolved[it.key] = code
                    st.rerun()
    st.subheader(t("change_log"))
    if ss.change_log:
        log = pd.DataFrame(ss.change_log).drop(columns=["changed"], errors="ignore")
        show_df(log, hide_index=True)
        c1, c2 = button_row(2)
        dl(c1, "dl_log", log.to_csv(index=False).encode(), "swiftstat_change_log.csv")
        dl(c2, "dl_clean", ss.work.to_csv(index=False).encode(), "swiftstat_cleaned.csv")
    else:
        st.caption(t("no_decisions"))

# ============================================================== 4 explore
elif step == "explore":
    step_header(4, t("exp_title"), t("exp_sub"))
    need_types()
    td, tm = typed(), types_map()
    usable = [c for c, k in tm.items() if k != "identifier"]
    tab1, tab2, tab3, tab4 = st.tabs([t("tab_one"), t("tab_overview"), t("tab_groups"), t("tab_map")])
    with tab1:
        col = st.selectbox(t("variable"), usable)
        k = tm[col]
        s = td[col]
        left, right = st.columns([1, 2])
        if k == "numeric":
            d = M.describe_numeric(s)
            left.dataframe(pd.Series(d, name=col).map(lambda v: f"{v:.3f}" if isinstance(v, float) else v))
            v = s.dropna()
            ch = right.radio(t("chart"), ["hist", "box", "qq"], horizontal=True,
                             format_func=lambda c: {"hist": t("histogram"), "box": t("boxplot"), "qq": "Q-Q"}[c])
            if ch == "hist":
                fig = px.histogram(v, nbins=30)
            elif ch == "box":
                fig = px.box(v, points="outliers")
            else:
                (osm, osr), (sl, ic, _) = stats.probplot(v, dist="norm")
                fig = go.Figure([go.Scatter(x=osm, y=osr, mode="markers", name="data"),
                                 go.Scatter(x=osm, y=sl * np.array(osm) + ic, mode="lines", name="normal")])
                fig.update_layout(xaxis_title=t("theoretical_q"), yaxis_title=t("sample_q"))
            fig.update_layout(showlegend=False, height=380)
            with right:
                show_fig(fig)
            c = A.normality(v, col, ss.alpha)
            right.markdown(f"{t('normality')}: {pill(c.status)} {c.detail}", unsafe_allow_html=True)
        elif k in ("ordinal", "categorical"):
            d = M.describe_ordinal(s) if k == "ordinal" else M.describe_categorical(s)
            left.dataframe(pd.Series(d, name=col).astype(str))
            ft = M.frequency_table(s)
            left.dataframe(ft)
            fig = px.bar(ft.reset_index(), x=ft.reset_index().columns[0], y="Frequency", text="Percent")
            fig.update_layout(height=380, xaxis_title=col)
            with right:
                show_fig(fig)
        elif k == "date":
            left.write({"n": int(s.notna().sum()), "min": str(s.min()), "max": str(s.max())})
    with tab2:
        rows = []
        for c, k in tm.items():
            if k == "identifier":
                continue
            s = td[c]
            r = {t("variable"): c, t("col_type"): pick(TYPE_NAMES, k), "n": int(s.notna().sum()), t("col_missing"): int(s.isna().sum())}
            if k == "numeric":
                r.update({"Mean": s.mean(), "SD": s.std(), "Median": s.median(), "Min": s.min(), "Max": s.max()})
            elif k == "ordinal" and pd.api.types.is_numeric_dtype(s):
                r.update({"Median": s.median(), "Min": s.min(), "Max": s.max()})
            else:
                r.update({"Mode": s.mode().iloc[0] if s.notna().any() else ""})
            rows.append(r)
        show_df(pd.DataFrame(rows), hide_index=True)
    with tab3:
        cats = cols_of("categorical")
        nums = [c for c in cols_of("numeric", "ordinal") if pd.api.types.is_numeric_dtype(td[c])]
        if cats and nums:
            g1, g2 = st.columns(2)
            gcol = g1.selectbox(t("group_by"), cats, key="ex_g")
            ycol = g2.selectbox(t("summarise"), nums, key="ex_y")
            dd = td[[gcol, ycol]].dropna()
            show_df(dd.groupby(gcol)[ycol].agg(["count", "mean", "std", "median", "min", "max"]).round(3))
            fig = px.box(dd, x=gcol, y=ycol, points="all", color=gcol)
            fig.update_layout(height=380, showlegend=False)
            show_fig(fig)
        if len(cats) >= 2:
            st.markdown("**" + t("crosstab") + "**")
            c1, c2 = st.columns(2)
            a = c1.selectbox(t("rows"), cats, key="ct_a")
            b = c2.selectbox(t("columns"), [c for c in cats if c != a], key="ct_b")
            ct = pd.crosstab(td[a], td[b], margins=True)
            pct = pd.crosstab(td[a], td[b], normalize="index").mul(100).round(1)
            show_df(ct)
            st.caption(t("row_pct"))
            show_df(pct)
    with tab4:
        nums = [c for c in cols_of("numeric", "ordinal") if pd.api.types.is_numeric_dtype(td[c])]
        if len(nums) >= 2:
            cm = td[nums].corr(method="spearman")
            fig = px.imshow(cm, text_auto=".2f", color_continuous_scale="RdBu", zmin=-1, zmax=1, aspect="auto")
            fig.update_layout(height=540)
            show_fig(fig)
            st.caption(t("map_caption"))
        else:
            st.info(t("need_two_num"))

# ============================================================== 5 reliability
elif step == "reliability":
    step_header(5, t("rel_title"), t("rel_sub"))
    need_types()
    td = typed()
    cand = [c for c in cols_of("ordinal", "numeric") if pd.api.types.is_numeric_dtype(td[c])]
    # v0.6.3: group Likert items into scales by their common name prefix (KP1..KP4 -> "KP")
    groups = {}
    for c_ in cand:
        if types_map()[c_] != "ordinal":
            continue
        m_ = re.match(r"^(.*?)[\s_.\-]*\d+$", str(c_))
        if m_ and m_.group(1):
            groups.setdefault(m_.group(1), []).append(c_)
    groups = {g: v for g, v in groups.items() if len(v) >= 2}
    if groups:
        rows_ = []
        for g, its in groups.items():
            s_, tb_ = REL.item_analysis(td[its], ss.alpha, True, ss.lang)
            vc_ = tb_.columns[5]
            nbad = int(tb_[vc_].astype(str).str.startswith(("Not", "Tidak")).sum())
            rows_.append({t("rel_scale_col"): g, t("rel_items_n"): len(its), "Cronbach's α": round(s_["alpha"], 3),
                          t("rel_label_col"): s_["label"], t("rel_valid_col"): f"{len(its) - nbad}/{len(its)}"})
        st.markdown(f"**{t('rel_overview')}**")
        show_df(pd.DataFrame(rows_), hide_index=True)
        opts_ = list(groups) + ["__custom__"]
        grp = st.radio(t("rel_scale"), opts_, horizontal=True,
                       format_func=lambda g: t("rel_custom") if g == "__custom__" else f"{g} ({len(groups[g])})")
        default = groups[grp] if grp != "__custom__" else []
        items = st.multiselect(t("rel_items"), cand, default=default, key=f"rel_items_{grp}")
    else:
        default = [c for c in cand if types_map()[c] == "ordinal"][:8]
        items = st.multiselect(t("rel_items"), cand, default=default)
    c1, c2 = st.columns(2)
    method = c1.radio(t("rel_method"), ["corrected", "uncorrected"],
                      format_func=lambda v: t("rel_corrected") if v == "corrected" else t("rel_uncorrected"))
    if len(items) < 2:
        st.info(t("rel_need2"))
        st.stop()
    summ, table = REL.item_analysis(td[items], ss.alpha, method == "corrected", ss.lang)
    m1, m2, m3, m4 = st.columns(4)
    metric(m1, "Cronbach's α", f"{summ['alpha']:.3f}", summ["label"], delta_color="off")
    m2.metric(t("rel_items_n"), summ["k"])
    metric(m3, "n", summ["n"], f"{summ['excluded']} {t('excluded')}" if summ["excluded"] else None, delta_color="off")
    metric(m4, t("rel_rtable"), f"{summ['r_table']:.3f}", f"α = {ss.alpha:g}, df = {summ['n'] - 2}", delta_color="off")
    show_df(table.round(3), hide_index=True)
    valid_col = table.columns[5]
    bad = table.loc[table[valid_col].str.startswith(("Not", "Tidak")), table.columns[0]].tolist()
    if bad:
        card(t("rel_bad", items=", ".join(bad)), "warn")
    else:
        card(t("rel_all_valid"), "ok")
    card(t("rel_interp", a=f"{summ['alpha']:.3f}", lbl=summ["label"], k=summ["k"], n=summ["n"]))
    st.caption(t("rel_note"))
    st.subheader(t("rel_make_score"))
    s1, s2, s3 = st.columns([2, 1, 1])
    name = s1.text_input(t("rel_score_name"), value="scale_score")
    how = s2.radio(t("rel_how"), ["mean", "sum"], format_func=lambda v: t("mean") if v == "mean" else t("sum"), horizontal=True)
    s3.write("")
    if s3.button(t("rel_create"), type="primary", icon=":material/add:"):
        if name in ss.work.columns:
            st.error(t("name_exists"))
        else:
            vals = td[items].mean(axis=1, skipna=False) if how == "mean" else td[items].sum(axis=1, skipna=False)
            ss.work[name] = vals.map(lambda v: "" if pd.isna(v) else f"{v:.4f}")
            ss.types_df = pd.concat([ss.types_df, pd.DataFrame([{"column": name, "suggested": "numeric", "type": "numeric",
                                     "reason": t("rel_reason", how=how, items=", ".join(items)), "missing": int(vals.isna().sum()),
                                     "examples": ""}])], ignore_index=True)
            ss.change_log.append({"time": datetime.now().strftime("%H:%M:%S"), "issue": t("rel_make_score"), "column": name,
                                  "action": f"{how}({', '.join(items)})", "rows_affected": int(vals.notna().sum()),
                                  "before": "", "after": f"{vals.mean():.3f}", "data_changed": t("yes"), "changed": True})
            st.success(t("rel_created", name=name))

# ============================================================== 6 insights
elif step == "insights":
    step_header(6, t("ins_title"), t("ins_sub"))
    need_types()
    if st.button(t("ins_scan"), type="primary", icon=":material/search:"):
        with timed("Smart insights scan", "analysis"):
            ss.insights = INS.scan(typed(), types_map())
    res = ss.insights
    if res is None:
        st.info(t("ins_hint"))
    elif res.empty:
        st.info(t("ins_none"))
    else:
        only_sig = st.toggle(t("ins_only_sig"), value=True)
        view = res[res["p_holm"] < ss.alpha] if only_sig else res
        st.caption(t("ins_count", n=len(res), k=int((res["p_holm"] < ss.alpha).sum())))
        for i, r in view.head(15).iterrows():
            kind = "<em>" + {"relationship": "Relationship", "difference": "Difference", "association": "Association"}[r["kind"]] + "</em>"
            sentence = t("ins_" + r["kind"], a=r["a"], b=r["b"], m=r["measure"], e=f"{r['effect']:.2f}",
                         s=pick(UI, "size_" + r["size"]) if ("size_" + r["size"]) in UI else r["size"])
            c1, c2 = st.columns([5, 1])
            _fp = A.fmt_p(r['p_holm']); _ph = f"p (Holm) {_fp}" if str(_fp).lstrip().startswith("<") else f"p (Holm) = {_fp}"
            _sent = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", sentence)
            c1.markdown(f"<div class='ss-ins'>{kind}&nbsp; {_sent}<br><small>n = {r['n']} · {_ph}</small></div>", unsafe_allow_html=True)
            if c2.button(t("ins_analyse"), key=f"ins_{i}"):
                if r["kind"] == "relationship":
                    ss.prefill = {"q": "relationship", "x": r["a"], "y": r["b"]}
                elif r["kind"] == "difference":
                    ss.prefill = {"q": "difference", "group": r["a"], "y": r["b"]}
                else:
                    ss.prefill = {"q": "association", "x": r["a"], "y": r["b"]}
                go_to("analyse")
        st.caption(t("ins_caveat"))

# ============================================================== 7 analyse
elif step == "analyse":
    step_header(7, t("an_title"), t("an_sub"))
    need_types()
    td, tm = typed(), types_map()
    pf = ss.prefill or {}
    open_n = len([i for i in Q.detect(ss.work, tm, ss.lang) if i.key not in ss.resolved and i.kind != "outlier"])
    if open_n:
        card(t("open_issues", n=open_n), "warn")
    qkeys = list(QUESTIONS.keys())
    q = st.radio(t("an_q"), qkeys, index=qkeys.index(pf.get("q", "relationship")), format_func=lambda k: pick(QUESTIONS, k))
    num_like, cats = cols_of("numeric", "ordinal"), cols_of("categorical")

    def sel(container, label, options, key):
        options = list(options)
        idx = options.index(pf[key]) if pf.get(key) in options else 0
        return container.selectbox(label, options, index=idx, key=f"an_{q}_{key}") if options else None

    kw = {}
    c1, c2, c3 = st.columns(3)
    if q == "relationship":
        kw["x"] = sel(c1, t("var_x"), num_like, "x")
        kw["y"] = sel(c2, t("var_y"), [c for c in num_like if c != kw["x"]], "y")
    elif q == "difference":
        kw["y"] = sel(c1, t("outcome"), num_like, "y")
        kw["group"] = sel(c2, t("grouping"), cats + [c for c in cols_of("ordinal") if td[c].nunique() <= C.MAX_GROUPS and c != kw["y"]], "group")
        if tm.get(kw["y"]) == "numeric":
            kw["target"] = c3.radio(t("an_target"), list(TARGETS), format_func=lambda k: pick(TARGETS, k), help=t("an_target_help"))
    elif q == "association":
        kw["x"] = sel(c1, t("var_a"), cats, "x")
        kw["y"] = sel(c2, t("var_b"), [c for c in cats if c != kw["x"]], "y")
    elif q == "prediction":
        nums = cols_of("numeric")
        kw["y"] = sel(c1, t("outcome_num"), nums, "y")
        kw["predictors"] = c2.multiselect(t("predictors"), [c for c in nums + cols_of("ordinal") if c != kw["y"]])
    elif q == "paired":
        kw["x"] = sel(c1, t("meas1"), num_like, "x")
        kw["y"] = sel(c2, t("meas2"), [c for c in num_like if c != kw["x"]], "y")
        kw["target"] = c3.radio(t("an_compare"), list(TARGETS), format_func=lambda k: pick(TARGETS, k))
    ss.independence = st.checkbox(t("independence"), value=ss.independence)
    if any(v in (None, []) for v in kw.values()):
        st.info(t("choose_vars"))
        st.stop()
    with timed("Assumption checks + recommendation", "analysis"):
        rec = R.recommend(q, td, tm, ss.alpha, independence=ss.independence, lang=ss.lang, **kw)
    st.subheader(t("an_rec"))
    if rec.blocked:
        card(f"<b>{t('cannot_run')}</b> {rec.blocked}<br>{t('cannot_run_next')}", "bad")
        st.stop()
    lc, rc = st.columns([3, 2])
    with lc:
        card(f"<span class='ss-step'>{t('recommended')}</span><h3 style='margin:2px 0'>{M.METHOD_NAMES[rec.method]}</h3>"
             + (f"<span class='ss-pill rev'>{t('robust_kept')}</span>" if rec.robustness_used else ""), "ok")
        st.markdown("**" + t("why_path") + "**")
        st.markdown("<ol>" + "".join(f"<li>{p}</li>" for p in rec.path) + "</ol>", unsafe_allow_html=True)
    with rc:
        st.markdown("**" + t("assump_checks") + "**")
        for c in rec.checks:
            st.markdown(f"{pill(c.status)} **{pick(CHECKS, c.name)}** · {c.applies_to}<br><small>{c.detail}</small>", unsafe_allow_html=True)
    if rec.question_change:
        p_, a_ = rec.question_change
        pq, aq, ch = R.question_change(rec.question_change, ss.lang)
        card(f"<b>{t('qc_title', a=M.METHOD_NAMES[p_], b=M.METHOD_NAMES[a_])}</b><br><b>{M.METHOD_NAMES[p_]}</b>: {pq}<br>"
             f"<b>{M.METHOD_NAMES[a_]}</b>: {aq}<br><b>{ch}</b>", "warn" if R.changes_question(rec.question_change) else "")
    for w_ in rec.warnings:
        st.warning(w_)
    st.subheader(t("run"))
    options = list(dict.fromkeys([rec.method] + rec.alternatives))
    chosen = st.selectbox(t("method"), options, format_func=lambda m: M.METHOD_NAMES[m] + (f" ({t('recommended').lower()})" if m == rec.method else ""))
    overridden = chosen != rec.method
    if overridden:
        st.warning(t("override_warn", a=M.METHOD_NAMES[chosen], b=M.METHOD_NAMES[rec.method]))
        key = (rec.method, chosen) if (rec.method, chosen) in R.QUESTION_CHANGE else (chosen, rec.method)
        if key in R.QUESTION_CHANGE:
            st.caption(t("question_check") + ": " + R.question_change(key, ss.lang)[2])
    if st.button(t("run_analysis"), type="primary", icon=":material/play_arrow:"):
        a = ss.alpha
        with timed(f"Analysis: {M.METHOD_NAMES[chosen]}", "analysis"):
            if q in ("relationship", "paired"):
                res = M.METHODS[chosen](td[kw["x"]], td[kw["y"]], a)
                chart = ("scatter", {"x": td[kw["x"]], "y": td[kw["y"]], "xl": kw["x"], "yl": kw["y"]})
            elif q == "difference":
                res = M.METHODS[chosen](td[kw["y"]], td[kw["group"]], a)
                dd = pd.DataFrame({"y": td[kw["y"]], "g": td[kw["group"]]}).dropna()
                chart = ("box", {str(l): dd.loc[dd["g"] == l, "y"].to_numpy() for l in dd["g"].unique()})
            elif q == "association":
                res = M.METHODS[chosen](td[kw["x"]], td[kw["y"]], a)
                chart = ("bar", res.table)
            else:
                res = M.ols(td[kw["y"]], td[kw["predictors"]].apply(pd.to_numeric, errors="coerce"), a)
                chart = ("resid", {"fitted": res.extra["fitted"], "resid": res.extra["resid"]})
            sens = []
            for sm in rec.sensitivity:
                if sm != chosen:
                    sens.append(M.METHODS[sm](td[kw["y"]], td[kw["group"]], a) if q == "difference" else M.METHODS[sm](td[kw["x"]], td[kw["y"]], a))
        ss.last_result = dict(res=res, chart=chart, sens=sens, rec=rec, chosen=chosen, overridden=overridden, q=q, kw=kw)
        ss.prefill = None
    lr = ss.get("last_result")
    if lr and lr["q"] == q:
        res, chart, sens = lr["res"], lr["chart"], lr["sens"]
        st.divider()
        st.subheader(f"{t('result')} — {res.method}")
        m1, m2, m3, m4 = st.columns(4)
        metric(m1, res.statistic_name, f"{res.statistic:.3f}", f"df {res.df}" if res.df else None, delta_color="off")
        metric(m2, "p-value", A.fmt_p(res.p), t("significant") if res.p < ss.alpha else t("not_significant"),
                  delta_color="normal" if res.p < ss.alpha else "off")
        metric(m3, res.effect_name or "Effect", f"{res.effect:.3f}", pick(UI, "size_" + res.effect_label) if ("size_" + res.effect_label) in UI else res.effect_label, delta_color="off")
        metric(m4, t("n_used"), res.n_used, f"{res.n_excluded} {t('excluded')}" if res.n_excluded else None, delta_color="off")
        g1, g2 = st.columns([3, 2])
        kind, data = chart
        if kind == "scatter":
            dd = pd.DataFrame({data["xl"]: data["x"], data["yl"]: data["y"]}).dropna()
            fig = px.scatter(dd, x=data["xl"], y=data["yl"])
            if len(dd) > 2:
                b1, b0 = np.polyfit(dd[data["xl"]], dd[data["yl"]], 1)
                xs = np.linspace(dd[data["xl"]].min(), dd[data["xl"]].max(), 50)
                fig.add_trace(go.Scatter(x=xs, y=b0 + b1 * xs, mode="lines", name="fit"))
        elif kind == "box":
            long = pd.concat([pd.DataFrame({"group": k, "value": v}) for k, v in data.items()])
            fig = px.box(long, x="group", y="value", points="all", color="group")
        elif kind == "bar":
            pct = (data.div(data.sum(axis=1), axis=0) * 100).reset_index().melt(id_vars=data.index.name or "a")
            fig = px.bar(pct, x=pct.columns[0], y="value", color=pct.columns[1], barmode="stack", labels={"value": "%"})
        else:
            fig = px.scatter(x=data["fitted"], y=data["resid"], labels={"x": "Fitted", "y": "Residual"})
            fig.add_hline(y=0)
        fig.update_layout(height=380, showlegend=kind == "bar")
        with g1:
            show_fig(fig)
        with g2:
            if res.table is not None:
                show_df(res.table.round(4))
            if res.ci:
                st.caption(f"{res.ci_label}: [{res.ci[0]:.3f}, {res.ci[1]:.3f}]")
        ex = explanation(res, ss.alpha, lr["rec"].warnings, lr["rec"].robustness_used, ss.lang)
        st.markdown("#### " + t("plain_expl"))
        for k_ in ("what", "n", "result", "direction", "caveat"):
            st.markdown(ex[k_])
        labels = {"x": lr["kw"].get("x", ""), "y": lr["kw"].get("y", ""), "group": lr["kw"].get("group", "")}
        para = thesis_paragraph(res, ss.alpha, ss.lang, labels)
        tc1, tc2 = st.columns(2)
        with tc1:
            st.markdown("**" + t("apa_line") + "**")
            st.code(apa_sentence(res), language=None, wrap_lines=True)
        with tc2:
            st.markdown("**" + t("thesis_para") + "**")
            st.code(para, language=None, wrap_lines=True)
        sens_txt = ""
        if sens:
            st.markdown("#### " + t("sensitivity"))
            for s_ in sens:
                agree = (s_.p < ss.alpha) == (res.p < ss.alpha)
                sens_txt += f"{s_.method}: {s_.statistic_name} = {s_.statistic:.3f}, p = {A.fmt_p(s_.p)}. "
                card(f"<b>{s_.method}</b> — {s_.statistic_name} = {s_.statistic:.3f}, p = {A.fmt_p(s_.p)}"
                     + (f", CI [{s_.ci[0]:.3f}, {s_.ci[1]:.3f}]" if s_.ci else "") + "<br>"
                     + (t("same_conclusion", a=ss.alpha) if agree else t("diff_conclusion")), "ok" if agree else "warn")
        if res.method in ("One-way ANOVA", "Welch ANOVA", "Kruskal–Wallis H test") and res.p < ss.alpha:
            with st.expander(t("posthoc"), icon=":material/compare_arrows:"):
                show_df(M.tukey_hsd(td[lr["kw"]["y"]], td[lr["kw"]["group"]]).round(4))
                st.caption(t("posthoc_note"))
        tr = transparency_record(res, ss.alpha, lr["rec"].checks, ss.change_log, lr["rec"].path, lr["overridden"],
                                 M.METHOD_NAMES[lr["rec"].method], ss.lang)
        with st.expander(t("transparency"), icon=":material/receipt_long:"):
            show_df(tr, hide_index=True)
        if st.button(t("add_report"), type="primary", icon=":material/note_add:"):
            qc = None
            if lr["rec"].question_change:
                pq, aq, ch = R.question_change(lr["rec"].question_change, ss.lang)
                qc = f"{pq} → {aq}. {ch}"
            rep_lang = ss.lang if ss.lang in ("en", "id", "ms", "es") else "en"
            ss.analyses.append({
                "title": f"{res.method} — " + ", ".join(str(v) for v in lr["kw"].values() if isinstance(v, str) and v not in TARGETS),
                "apa": apa_sentence(res), "explanation": explanation(res, ss.alpha, lr["rec"].warnings, lr["rec"].robustness_used, rep_lang),
                "paragraph": thesis_paragraph(res, ss.alpha, rep_lang, labels),
                "checks": pd.DataFrame([c.as_row() for c in lr["rec"].checks]),
                "transparency": transparency_record(res, ss.alpha, lr["rec"].checks, ss.change_log, lr["rec"].path,
                                                    lr["overridden"], M.METHOD_NAMES[lr["rec"].method], rep_lang),
                "table": res.table if isinstance(res.table, pd.DataFrame) else None,
                "chart_kind": kind, "chart_data": data, "sensitivity": sens_txt or None, "question_change": qc})
            st.toast(t("added"), icon=":material/check_circle:")

# ============================================================== 8 report
elif step == "report":
    step_header(8, t("rep_title"), t("rep_sub"))
    need_upload()
    if not ss.analyses:
        st.info(t("rep_empty"))
    for i, a in enumerate(ss.analyses):
        c1, c2 = st.columns([6, 1])
        c1.markdown(f"**{i + 1}. {a['title']}**  \n{a['apa']}")
        if c2.button(t("remove"), key=f"rm{i}"):
            ss.analyses.pop(i)
            st.rerun()
    st.divider()
    if ss.lang in ("zh", "ja"):
        st.caption(t("rep_lang_note"))
    rep_lang = ss.lang if ss.lang in ("en", "id", "ms", "es") else "en"
    if st.button(t("build_pdf"), type="primary", icon=":material/picture_as_pdf:", disabled=not ss.types_confirmed):
        info = ss.info
        meta = {t("file"): info.file_name, t("rows_cols") + " (1)": f"{info.n_rows} × {info.n_cols}",
                t("rows_cols") + " (2)": f"{ss.work.shape[0]} × {ss.work.shape[1]}", "α": f"{ss.alpha:g}",
                t("independence_short"): t("yes") if ss.independence else t("no"), "n": str(len(ss.analyses))}
        issues = Q.detect(ss.raw, types_map(), rep_lang)
        idf = pd.DataFrame([{"Issue": Q.title(i.kind, rep_lang), "Column": i.column, "Count": i.count,
                             "Decision": dict(Q.options(i.kind, rep_lang)).get(ss.resolved.get(i.key), "open")} for i in issues])
        with timed("PDF report", "report"):
            pdf = build_pdf(meta, ss.types_df, idf, ss.change_log, ss.analyses, rep_lang)
        ss.pdf_built = True
        dl(st, "dl_pdf", pdf, f"SwiftStat_report_{datetime.now():%Y%m%d_%H%M}.pdf", mime="application/pdf", type="primary")
    c1, c2, c3 = button_row(3)
    if ss.change_log:
        dl(c1, "dl_log", pd.DataFrame(ss.change_log).drop(columns=["changed"], errors="ignore").to_csv(index=False).encode(),
                           "swiftstat_change_log.csv")
    dl(c2, "dl_clean", ss.work.to_csv(index=False).encode(), "swiftstat_cleaned.csv")
    if ss.analyses:
        txt = "\n\n".join(f"{i + 1}. {a['title']}\n{a['apa']}\n{a.get('paragraph', '')}" for i, a in enumerate(ss.analyses))
        dl(c3, "dl_paras", txt.encode("utf-8"), "swiftstat_results_paragraphs.txt")

# ============================================================== sample size
elif step == "samplesize":
    step_header(None, t("ss_title"), t("ss_sub"))
    c1, c2 = st.columns(2)
    alpha = c1.select_slider("α", options=[0.01, 0.05, 0.10], value=0.05, key="ss_alpha")
    power = c2.select_slider(t("ss_power"), options=[0.7, 0.8, 0.85, 0.9, 0.95], value=0.8)
    tabs = st.tabs([t("ss_two"), t("ss_corr"), t("ss_anova"), t("ss_chi"), t("ss_reg"), "Slovin"])
    size_opts = {"small": t("size_small"), "medium": t("size_medium"), "large": t("size_large"), "custom": t("ss_custom")}

    def effect_input(tab, key, presets, label):
        lvl = tab.radio(t("ss_effect"), list(size_opts), index=1, horizontal=True, format_func=lambda v: size_opts[v], key=f"lvl_{key}")
        if lvl == "custom":
            return tab.number_input(label, value=presets["medium"], min_value=0.01, max_value=5.0, step=0.01, key=f"num_{key}")
        return presets[lvl]

    with tabs[0]:
        d = effect_input(tabs[0], "t", {"small": 0.2, "medium": 0.5, "large": 0.8}, "Cohen's d")
        r_ = PW.n_two_groups(d, alpha, power)
        st.markdown(f"<div class='ss-big'>{r_['n1']} + {r_['n2']} = {r_['total']}</div>", unsafe_allow_html=True)
        st.caption(t("ss_two_res", d=d, n=r_["n1"], p=f"{r_['power']:.3f}"))
        ns, pw = PW.power_curve_two_groups(d, alpha, max(60, int(r_["n1"] * 2)))
        fig = px.line(x=ns, y=pw, labels={"x": t("ss_per_group"), "y": t("ss_power")})
        fig.add_hline(y=power, line_dash="dash")
        fig.update_layout(height=320)
        show_fig(fig)
    with tabs[1]:
        r = effect_input(tabs[1], "r", {"small": 0.1, "medium": 0.3, "large": 0.5}, "r")
        st.markdown(f"<div class='ss-big'>{PW.n_correlation(r, alpha, power)['total']}</div>", unsafe_allow_html=True)
        st.caption(t("ss_corr_res", r=r))
    with tabs[2]:
        k = st.number_input(t("ss_groups"), 3, 10, 3)
        f = effect_input(tabs[2], "f", {"small": 0.10, "medium": 0.25, "large": 0.40}, "Cohen's f")
        r_ = PW.n_anova(f, int(k), alpha, power)
        st.markdown(f"<div class='ss-big'>{r_['per_group']} × {int(k)} = {r_['total']}</div>", unsafe_allow_html=True)
        st.caption(t("ss_anova_res", f=f))
    with tabs[3]:
        dfc = st.number_input("df = (r − 1)(c − 1)", 1, 30, 1)
        w = effect_input(tabs[3], "w", {"small": 0.1, "medium": 0.3, "large": 0.5}, "Cohen's w")
        st.markdown(f"<div class='ss-big'>{PW.n_chi_square(w, int(dfc), alpha, power)['total']}</div>", unsafe_allow_html=True)
        st.caption(t("ss_chi_res", w=w))
    with tabs[4]:
        kp = st.number_input(t("ss_predictors"), 1, 20, 3)
        f2 = effect_input(tabs[4], "f2", {"small": 0.02, "medium": 0.15, "large": 0.35}, "Cohen's f²")
        st.markdown(f"<div class='ss-big'>{PW.n_regression(f2, int(kp), alpha, power)['total']}</div>", unsafe_allow_html=True)
        st.caption(t("ss_reg_res", f2=f2))
    with tabs[5]:
        N = st.number_input(t("ss_population"), 10, 10_000_000, 1000)
        e = st.select_slider(t("ss_margin"), options=[0.01, 0.02, 0.05, 0.10], value=0.05)
        st.markdown(f"<div class='ss-big'>{PW.slovin(int(N), e)}</div>", unsafe_allow_html=True)
        card(t("ss_slovin_note"), "warn")
    st.caption(t("ss_footer"))

# ============================================================== guide
elif step == "guide":
    step_header(None, t("guide_title"), t("guide_sub"))
    rows = []
    for key in R.QUESTION_CHANGE:
        pq, aq, ch = R.question_change(key, ss.lang)
        rows.append({t("g_primary"): M.METHOD_NAMES[key[0]], t("g_primary_q"): pq, t("g_alt"): M.METHOD_NAMES[key[1]],
                     t("g_alt_q"): aq, t("g_changes"): ch})
    show_df(pd.DataFrame(rows), hide_index=True, height=420)
    st.subheader(t("g_methods"))
    st.markdown(t("g_methods_table"))
    st.subheader(t("g_normality"))
    st.markdown(t("g_normality_body", n=C.ROBUST_MIN_N_PER_GROUP, s=C.ROBUST_MAX_ABS_SKEW, k=C.ROBUST_MAX_ABS_EXCESS_KURT,
                  o=f"{C.ROBUST_MAX_OUTLIER_SHARE:.0%}"))
    st.subheader(t("g_glossary"))
    for term in GLOSSARY:
        with st.expander(term):
            st.write(pick(GLOSSARY, term))

# ============================================================== privacy & performance
elif step == "privacy":
    step_header(None, t("priv_title"), t("priv_sub"))
    c1, c2 = st.columns(2)
    with c1:
        st.subheader(t("priv_holds"))
        held = []
        for k in ["raw", "work", "types_df", "change_log", "analyses", "perf"]:
            v = ss.get(k)
            if isinstance(v, pd.DataFrame):
                held.append({"Item": k, "Size": f"{v.shape[0]}×{v.shape[1]}", "KB": round(v.memory_usage(deep=True).sum() / 1024)})
            elif isinstance(v, list):
                held.append({"Item": k, "Size": str(len(v)), "KB": "—"})
        show_df(pd.DataFrame(held), hide_index=True)
        st.markdown(t("priv_controls"))
        if ss.raw is not None and st.button(t("clear_now"), type="primary", key="clear_priv", icon=":material/delete:"):
            clear_session("cleared_manual")
            st.rerun()
    with c2:
        st.subheader(t("perf_title"))
        if ss.perf:
            p = pd.DataFrame(ss.perf)
            p["ok"] = np.where(p["target_s"].isna(), "—", np.where(p["seconds"] <= p["target_s"], "Met", "Not met"))
            show_df(p, hide_index=True)
            dl(st, "dl_timing", p.to_csv(index=False).encode(), "swiftstat_timing.csv")
        else:
            st.caption(t("perf_empty"))
        st.caption(t("perf_targets", tg=" · ".join(f"{k.replace('_', ' ')} ≤ {v:g} s" for k, v in C.PERF_TARGETS_S.items())))

step_footer()
