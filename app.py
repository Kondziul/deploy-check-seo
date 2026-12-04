# -*- coding: utf-8 -*-
"""
===============================================================================
 DEPLOY CHECK SEO – porównanie crawli Screaming Frog PRZED vs PO wdrożeniu
===============================================================================

Aplikacja Streamlit, która porównuje dwa eksporty Screaming Frog SEO Spider
(Internal -> All, CSV) i pokazuje, co zmieniło się po deployu:
ocena deployu, przepływy statusów, usunięte/nowe URL-e, podpowiedzi
przekierowań 301, strony-sieroty, zmiany on-page oraz raporty do pobrania.

URUCHOMIENIE
    pip install -r requirements.txt
    streamlit run app.py

KONFIGURACJA (.streamlit/config.toml) – większy limit uploadu:
    [server]
    maxUploadSize = 1000
    maxMessageSize = 1000

PLIKI WEJŚCIOWE
    Eksport "Internal -> All" z kolumną typu strony z Custom Extraction
    (nazwa kolumny: `page_type` lub `page_type 1`). Pliki można wgrać
    w panelu bocznym albo położyć obok app.py (lub w folderze `dane/`)
    z nazwami zaczynającymi się od PRZED i PO, np. PRZED_lekki.csv / PO_lekki.csv.

MAPA PLIKU (sekcje od góry do dołu)
    1. KONFIGURACJA      – progi oceny deployu, listy kolumn, polskie nazwy
    2. WCZYTYWANIE       – czytanie CSV, wykrywanie kolumny page_type
    3. NARZĘDZIA         – normalizacja wartości, etykiety, filtry
    4. ANALIZA           – porównanie crawli (wszystkie tabele w jednym "bundle")
    5. OCENA DEPLOYU     – reguły 🟢/🟡/🔴 (tu dodajesz nowe reguły)
    6. PRZEKIEROWANIA    – automatyczne podpowiedzi celów 301
    7. WYKRESY           – funkcje Plotly
    8. RAPORTY           – Excel dla zespołu, Excel 301, HTML dla zarządu
    9. INTERFEJS         – układ aplikacji i zakładki (tu dodajesz nowe zakładki)
===============================================================================
"""

from __future__ import annotations

import hashlib
import html as html_lib
import io
import math
import re
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# =============================================================================
# 1. KONFIGURACJA
# =============================================================================

# --- Progi oceny deployu (zmień, jeśli ocena jest zbyt surowa lub zbyt łagodna) ---
PROG_NOWE_BLEDY_CZERWONY = 10          # ile wspólnych URL-i z 200 -> 4xx/5xx daje 🔴
PROG_DEINDEKSACJA_CZERWONY_PROC = 5.0  # % wspólnych stron indeksowalnych, które straciły indeksowalność -> 🔴
PROG_USUNIETE_CZERWONY_PROC = 5.0      # % indeksowalnych stron PRZED, które zniknęły -> 🔴
PROG_SIEROTY_ZOLTY_PROC = 10.0         # wzrost liczby sierot o tyle % (i min. 10 stron) -> 🟡
PROG_CZAS_ODPOWIEDZI_ZOLTY_PROC = 30.0 # wzrost średniego czasu odpowiedzi o tyle % -> 🟡
PROG_WORD_COUNT_DOMYSLNY = 20          # domyślny próg zmiany liczby słów (±%)
PROG_AUTO_301 = 0.5                    # od jakiej pewności propozycja 301 trafia od razu do kolumny docelowej

# Kolumny wczytywane z pliku (reszta jest pomijana – mniej pamięci, szybsze działanie)
ANALYSIS_COLUMNS = [
    "Address", "Content Type", "Status Code", "Status", "Indexability", "Indexability Status",
    "Title 1", "Meta Description 1", "H1-1", "H2-1", "Meta Robots 1", "Canonical Link Element 1",
    "Redirect URL", "Redirect Type", "Word Count", "Crawl Depth", "Inlinks", "Unique Inlinks",
    "Response Time", "Hash", "Crawl Timestamp", "page_type",
]
NUMERIC_COLUMNS = ["Status Code", "Word Count", "Crawl Depth", "Inlinks", "Unique Inlinks", "Response Time"]
CRITICAL_COLUMNS = ["Status Code", "Indexability", "Indexability Status", "Redirect URL",
                    "Canonical Link Element 1", "Meta Robots 1"]
ONPAGE_COLUMNS = ["Title 1", "Meta Description 1", "H1-1", "H2-1"]

# Kolumna typu strony: `page_type` (plik po Jupyterze) albo `page_type 1` (Custom Extraction w SF)
PAGE_TYPE_PATTERN = re.compile(r"^page[ _-]?type( \d+)?$", re.IGNORECASE)
HEAVY_COLUMNS = ["cały html 1", "wpis blogowy 1"]

# Polskie nazwy kolumn w interfejsie i raportach
COL_PL = {
    "Address": "Adres URL", "Content Type": "Typ zawartości", "Status Code": "Kod HTTP",
    "Status": "Status HTTP", "Indexability": "Indeksowalność",
    "Indexability Status": "Status indeksowalności", "Title 1": "Title",
    "Meta Description 1": "Meta Description", "H1-1": "H1", "H2-1": "H2",
    "Meta Robots 1": "Meta Robots", "Canonical Link Element 1": "Canonical",
    "Redirect URL": "URL przekierowania", "Redirect Type": "Typ przekierowania",
    "Word Count": "Liczba słów", "Crawl Depth": "Głębokość kliknięć",
    "Inlinks": "Linki przychodzące", "Unique Inlinks": "Unikalne linki przychodzące",
    "Response Time": "Czas odpowiedzi (s)", "page_type": "Typ strony",
}

SUF_B, SUF_A = " PRZED", " PO"
MISSING = "(brak)"
COLOR_B, COLOR_A = "#94A3B8", "#2563EB"
COLOR_MAP = {"PRZED": COLOR_B, "PO": COLOR_A}
COLOR_RED, COLOR_GREEN, COLOR_AMBER = "#DC2626", "#16A34A", "#D97706"
MAX_ROWS_DISPLAY = 10_000
EXCEL_MAX_ROWS = 1_048_575

_ST_VERSION = tuple(int(p) for p in re.findall(r"\d+", st.__version__)[:2])
STRETCH = {"width": "stretch"} if _ST_VERSION >= (1, 50) else {"use_container_width": True}
LAZY_DOWNLOADS = _ST_VERSION >= (1, 55)  # download_button z funkcją generującą plik dopiero po kliknięciu


def pl(col: str) -> str:
    return COL_PL.get(col, col)


# =============================================================================
# 2. WCZYTYWANIE DANYCH
# =============================================================================

def _detect_separator(open_source, encoding: str) -> tuple[str, list[str]]:
    """Separator ',' z fallbackiem na ';' – zwraca separator i nagłówek."""
    for sep in (",", ";"):
        try:
            header = pd.read_csv(open_source(), sep=sep, nrows=0, encoding=encoding)
        except UnicodeDecodeError:
            raise
        except Exception:
            continue
        cols = [str(c) for c in header.columns]
        if len(cols) > 1 and any(c.strip() == "Address" for c in cols):
            return sep, cols
    raise ValueError("Brak kolumny 'Address' – to nie wygląda na eksport Screaming Frog 'Internal -> All'.")


def _read_crawl(open_source) -> tuple[pd.DataFrame, dict]:
    """Czyta tylko potrzebne kolumny i porządkuje typy. Zwraca (dane, informacje o pliku)."""
    last_error = None
    for encoding in ("utf-8-sig", "cp1250"):
        try:
            sep, header = _detect_separator(open_source, encoding)
            by_name = {c.strip(): c for c in header}
            pt_candidates = [c for c in header if PAGE_TYPE_PATTERN.match(c.strip())]
            usecols = [by_name[c] for c in ANALYSIS_COLUMNS if c in by_name and c != "page_type"]
            usecols += [c for c in pt_candidates if c not in usecols]
            df = pd.read_csv(open_source(), sep=sep, encoding=encoding, usecols=usecols,
                             dtype=str, low_memory=False, on_bad_lines="warn")
            break
        except UnicodeDecodeError as exc:
            last_error = exc
    else:
        raise ValueError(f"Nie udało się odczytać pliku (kodowanie): {last_error}")

    df.columns = [c.strip() for c in df.columns]

    # page_type: pierwsza niepusta z kandydatów (np. `page_type`, `page_type 1`)
    page_type = pd.Series(np.nan, index=df.index, dtype="object")
    for c in [c.strip() for c in pt_candidates]:
        vals = df[c].astype("object").str.strip()
        vals = vals.where(vals.notna() & (vals != ""), np.nan)
        page_type = page_type.where(page_type.notna(), vals)
        if c != "page_type":
            df = df.drop(columns=c)
    df["page_type"] = page_type

    for col in ANALYSIS_COLUMNS:
        if col not in df.columns:
            df[col] = np.nan
    for col in ANALYSIS_COLUMNS:
        if col in NUMERIC_COLUMNS:
            s = df[col].astype("object").astype(str).str.strip().str.replace(",", ".", regex=False)
            df[col] = pd.to_numeric(s, errors="coerce")
        else:
            s = df[col].astype("object")
            df[col] = s.where(s.notna(), np.nan)

    df["Address"] = df["Address"].astype("object").str.strip()
    df = df[df["Address"].notna() & (df["Address"] != "")]
    df = df.drop_duplicates(subset="Address", keep="first")[ANALYSIS_COLUMNS].reset_index(drop=True)

    ts = pd.to_datetime(df["Crawl Timestamp"], errors="coerce")
    info = {
        "separator": sep,
        "page_type_column": pt_candidates[0].strip() if pt_candidates else None,
        "heavy_columns": [c for c in HEAVY_COLUMNS if c in by_name],
        "crawl_date": ts.min().strftime("%d.%m.%Y %H:%M") if ts.notna().any() else None,
        "domain": _main_domain(df["Address"]),
    }
    return df, info


def _main_domain(addresses: pd.Series) -> str:
    hosts = addresses.head(5000).map(lambda u: urlsplit(str(u)).netloc)
    return hosts.mode().iloc[0] if len(hosts) else ""


@st.cache_data(show_spinner=False, max_entries=6)
def load_uploaded(file_key: str, _uploaded_file) -> tuple[pd.DataFrame, dict]:
    """Plik z uploadu. Cache po identyfikatorze pliku (bez hashowania zawartości)."""
    def opener():
        _uploaded_file.seek(0)
        return _uploaded_file
    return _read_crawl(opener)


@st.cache_data(show_spinner=False, max_entries=6)
def load_local(path: str, mtime: float) -> tuple[pd.DataFrame, dict]:
    """Plik lokalny. Cache po ścieżce i dacie modyfikacji."""
    return _read_crawl(lambda: path)


def find_local_pairs() -> list[tuple[Path, Path]]:
    """Szuka par PRZED*.csv / PO*.csv obok app.py, w folderze `dane/` i w bieżącym katalogu."""
    app_dir = Path(__file__).resolve().parent
    dirs = []
    for d in (app_dir, app_dir / "dane", Path.cwd()):
        if d.is_dir() and d not in dirs:
            dirs.append(d)
    pairs = []
    for d in dirs:
        for before in sorted(d.glob("PRZED*.csv")):
            after = d / ("PO" + before.name[len("PRZED"):])
            if after.is_file():
                pairs.append((before, after))
    return pairs


# =============================================================================
# 3. NARZĘDZIA: normalizacja, etykiety, filtry
# =============================================================================

_NULL_STRINGS = {"", "nan", "none", "null", "<na>", "nat"}


def _fmt_number(x) -> str:
    x = float(x)
    return str(int(x)) if np.isfinite(x) and x.is_integer() else f"{x:.10g}"


def normalize(s: pd.Series) -> pd.Series:
    """Wspólna postać tekstowa do porównań: 200.0 == 200 == '200', NaN == '' == 'nan', bez nadmiarowych spacji."""
    txt = s.astype("object")
    txt = txt.where(txt.notna(), "").astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    txt = txt.where(~txt.str.lower().isin(_NULL_STRINGS), "")
    num = pd.to_numeric(txt.where(txt != "", np.nan), errors="coerce")
    out = txt.astype("object")
    mask = num.notna()
    if mask.any():
        out.loc[mask] = num.loc[mask].map(_fmt_number)
    return out.astype(str)


def label(s: pd.Series) -> pd.Series:
    """Etykieta do wykresów/filtrów: liczby bez '.0', puste jako '(brak)'."""
    out = normalize(s)
    return out.where(out != "", MISSING).astype("object")


def status_group(code) -> str:
    if code is None or pd.isna(code) or code == 0:
        return "Brak odpowiedzi"
    code = int(code)
    if code == 200:
        return "200 OK"
    if 200 <= code < 300:
        return "2xx inne"
    if 300 <= code < 400:
        return "3xx przekierowanie"
    if 400 <= code < 500:
        return "4xx błąd"
    if code >= 500:
        return "5xx błąd serwera"
    return "Inny"


def is_html(df: pd.DataFrame) -> pd.Series:
    return df["Content Type"].astype("object").fillna("").astype(str).str.lower().str.startswith("text/html")


def is_indexable(df: pd.DataFrame) -> pd.Series:
    idx = df["Indexability"].astype("object").fillna("").astype(str).str.strip().str.lower()
    return (idx == "indexable") & (df["Status Code"] == 200)


def is_error(df: pd.DataFrame) -> pd.Series:
    return df["Status Code"].between(400, 599)


def is_orphan(df: pd.DataFrame) -> pd.Series:
    """Sierota = indeksowalna strona HTML bez żadnego linku wewnętrznego (np. znaleziona tylko w sitemapie)."""
    no_links = df["Inlinks"].fillna(0) == 0
    not_home = df["Crawl Depth"].fillna(-1) != 0
    return is_html(df) & is_indexable(df) & no_links & not_home


def to_int(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").round().astype("Int64")


def pct(part, whole) -> float:
    return (part / whole * 100.0) if whole else 0.0


def apply_filters(df: pd.DataFrame, content_types, page_types, search: str) -> pd.DataFrame:
    mask = pd.Series(True, index=df.index)
    if content_types is not None:
        mask &= label(df["Content Type"]).isin(content_types)
    if page_types is not None:
        mask &= label(df["page_type"]).isin(page_types)
    if search:
        mask &= df["Address"].astype(str).str.contains(search, case=False, regex=False, na=False)
    return df.loc[mask]


def resource_family(content_type: str) -> str:
    ct = str(content_type).lower()
    if ct.startswith("text/html"):
        return "HTML"
    if ct.startswith("image/"):
        return "Obrazy"
    if "css" in ct:
        return "CSS"
    if "javascript" in ct or "ecmascript" in ct:
        return "JavaScript"
    if "pdf" in ct:
        return "PDF"
    if "xml" in ct:
        return "XML"
    if "font" in ct:
        return "Fonty"
    return "Inne"


def crawl_config_warnings(full_b: pd.DataFrame, full_a: pd.DataFrame) -> list[str]:
    """Wykrywa różnice w konfiguracji crawli (np. obrazy w jednym crawlu, a w drugim nie)."""
    fb = full_b["Content Type"].map(resource_family).value_counts()
    fa = full_a["Content Type"].map(resource_family).value_counts()
    warnings = []
    for fam in sorted(set(fb.index) | set(fa.index)):
        if fam == "HTML":
            continue
        nb, na_ = int(fb.get(fam, 0)), int(fa.get(fam, 0))
        if (nb >= 10 and na_ == 0) or (na_ >= 10 and nb == 0):
            gdzie = "tylko PRZED" if na_ == 0 else "tylko PO"
            warnings.append(f"{fam}: {nb} PRZED vs {na_} PO ({gdzie}) – crawle mogły mieć różną konfigurację, "
                            f"więc porównanie tych zasobów może być mylące.")
    return warnings


# =============================================================================
# 4. ANALIZA – wszystkie wyniki porównania w jednym słowniku "bundle"
# =============================================================================

def compute_bundle(przed: pd.DataFrame, po: pd.DataFrame, candidates_po: pd.DataFrame) -> dict:
    addr_b, addr_a = set(przed["Address"]), set(po["Address"])
    removed = przed[~przed["Address"].isin(addr_a)]
    new = po[~po["Address"].isin(addr_b)]
    common = przed.merge(po, on="Address", how="inner", suffixes=(SUF_B, SUF_A))
    has_pt = bool(przed["page_type"].notna().any() or po["page_type"].notna().any())

    def mean_or_nan(s):
        return float(s.mean()) if s.notna().any() else np.nan

    orph_b, orph_a = is_orphan(przed), is_orphan(po)
    kpi = {
        "total_b": len(przed), "total_a": len(po), "common": len(common),
        "removed": len(removed), "new": len(new),
        "indexable_b": int(is_indexable(przed).sum()), "indexable_a": int(is_indexable(po).sum()),
        "errors_b": int(is_error(przed).sum()), "errors_a": int(is_error(po).sum()),
        "orphans_b": int(orph_b.sum()), "orphans_a": int(orph_a.sum()),
        "wc_b": mean_or_nan(przed["Word Count"]), "wc_a": mean_or_nan(po["Word Count"]),
        "rt_b": mean_or_nan(przed["Response Time"]), "rt_a": mean_or_nan(po["Response Time"]),
        "removed_indexable": int(is_indexable(removed).sum()),
        "removed_indexable_linked": int((is_indexable(removed) & (removed["Inlinks"].fillna(0) > 0)).sum()),
        "new_indexable": int(is_indexable(new).sum()),
    }

    # --- Krytyczne zmiany SEO na wspólnych URL-ach ---
    changed = {c: (normalize(common[c + SUF_B]) != normalize(common[c + SUF_A])).to_numpy()
               for c in CRITICAL_COLUMNS}
    any_changed = np.logical_or.reduce(list(changed.values())) if len(common) else np.zeros(0, bool)
    src = common.loc[any_changed]
    crit = pd.DataFrame({pl("Address"): src["Address"].to_numpy()})
    if has_pt:
        crit[pl("page_type")] = src["page_type" + SUF_A].to_numpy()
    names = np.full(len(src), "", dtype=object)
    for c in CRITICAL_COLUMNS:
        names = np.where(changed[c][any_changed], names + pl(c) + ", ", names)
    crit["Zmienione parametry"] = pd.Series(names, dtype="object").str.rstrip(", ").to_numpy()
    for c in CRITICAL_COLUMNS:
        vb, va = src[c + SUF_B], src[c + SUF_A]
        if c == "Status Code":
            vb, va = to_int(vb), to_int(va)
        crit[pl(c) + SUF_B] = vb.to_numpy()
        crit[pl(c) + SUF_A] = va.to_numpy()
    crit[pl("Inlinks") + SUF_B] = to_int(src["Inlinks" + SUF_B]).to_numpy()
    # kolumny pomocnicze "_" – do filtrów, nie trafiają do widoku ani eksportu
    crit["_sc_b"], crit["_sc_a"] = src["Status Code" + SUF_B].to_numpy(), src["Status Code" + SUF_A].to_numpy()
    crit["_idx_b"] = normalize(src["Indexability" + SUF_B]).str.lower().to_numpy()
    crit["_idx_a"] = normalize(src["Indexability" + SUF_A]).str.lower().to_numpy()
    for c in CRITICAL_COLUMNS:
        crit[f"_chg_{c}"] = changed[c][any_changed]
    crit = crit.sort_values(pl("Inlinks") + SUF_B, ascending=False, na_position="last").reset_index(drop=True)

    sc_b, sc_a = common["Status Code" + SUF_B], common["Status Code" + SUF_A]
    idx_b = normalize(common["Indexability" + SUF_B]).str.lower()
    idx_a = normalize(common["Indexability" + SUF_A]).str.lower()
    kpi["new_errors_common"] = int(((sc_b == 200) & sc_a.between(400, 599)).sum())
    kpi["new_404_common"] = int(((sc_a == 404) & (sc_b != 404)).sum())
    kpi["deindexed_common"] = int(((idx_b == "indexable") & (idx_a == "non-indexable")).sum())
    kpi["indexable_common_b"] = int((idx_b == "indexable").sum())
    kpi["canonical_robots_changes"] = int((changed["Canonical Link Element 1"] | changed["Meta Robots 1"]).sum()) \
        if len(common) else 0

    # --- Usunięte / nowe ---
    rem_cols = ["Address"] + (["page_type"] if has_pt else []) + ["Status Code", "Indexability", "Title 1", "Inlinks"]
    new_cols = ["Address"] + (["page_type"] if has_pt else []) + ["Status Code", "Indexability", "Title 1", "Crawl Depth", "Inlinks"]
    removed_tbl = removed[rem_cols].sort_values("Inlinks", ascending=False, na_position="last").copy()
    new_tbl = new[new_cols].sort_values(["Crawl Depth", "Address"], na_position="last").copy()
    for tbl in (removed_tbl, new_tbl):
        for c in ("Status Code", "Inlinks", "Crawl Depth"):
            if c in tbl.columns:
                tbl[c] = to_int(tbl[c])
    new_tbl["Sierota (brak linków)"] = np.where(is_orphan(new).to_numpy(), "TAK", "")
    removed_tbl = removed_tbl.rename(columns=pl).reset_index(drop=True)
    new_tbl = new_tbl.rename(columns=pl).reset_index(drop=True)

    # --- Sieroty ---
    orph_po = po.loc[orph_a]
    was_orphan = set(przed.loc[orph_b, "Address"])
    status = np.where(~orph_po["Address"].isin(addr_b), "Nowa strona bez linków",
                      np.where(orph_po["Address"].isin(was_orphan), "Sierota także PRZED", "Utraciła linki po deployu"))
    orphans = pd.DataFrame({pl("Address"): orph_po["Address"].to_numpy()})
    if has_pt:
        orphans[pl("page_type")] = orph_po["page_type"].to_numpy()
    orphans["Status sieroty"] = status
    orphans[pl("Title 1")] = orph_po["Title 1"].to_numpy()
    order = {"Utraciła linki po deployu": 0, "Nowa strona bez linków": 1, "Sierota także PRZED": 2}
    orphans = orphans.sort_values("Status sieroty", key=lambda s: s.map(order)).reset_index(drop=True)
    kpi["orphans_lost_links"] = int((status == "Utraciła linki po deployu").sum())
    kpi["orphans_new_pages"] = int((status == "Nowa strona bez linków").sum())
    kpi["orphans_fixed"] = int((orph_b & przed["Address"].isin(set(po.loc[~orph_a, "Address"]))).sum())

    # --- Zmiany on-page (format długi: jeden wiersz = jeden tag na jednym URL-u) ---
    parts = []
    for c in ONPAGE_COLUMNS:
        nb, na_ = normalize(common[c + SUF_B]), normalize(common[c + SUF_A])
        m = (nb != na_).to_numpy()
        if not m.any():
            continue
        sub = common.loc[m]
        b_vals, a_vals = nb[m].to_numpy(), na_[m].to_numpy()
        part = pd.DataFrame({
            pl("Address"): sub["Address"].to_numpy(),
            "Tag": pl(c),
            "Typ zmiany": np.select([b_vals == "", a_vals == ""], ["Dodano", "Usunięto"], "Zmieniono"),
            "Wartość PRZED": b_vals, "Wartość PO": a_vals,
        })
        if has_pt:
            part.insert(1, pl("page_type"), sub["page_type" + SUF_A].to_numpy())
        parts.append(part)
    onpage = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame(
        columns=[pl("Address")] + ([pl("page_type")] if has_pt else []) +
        ["Tag", "Typ zmiany", "Wartość PRZED", "Wartość PO"])

    # --- Liczba słów ---
    wb, wa = common["Word Count" + SUF_B], common["Word Count" + SUF_A]
    valid = wb.notna() & wa.notna()
    wsrc, wb_v, wa_v = common.loc[valid], wb[valid].astype(float), wa[valid].astype(float)
    diff = wa_v - wb_v
    wordcount = pd.DataFrame({pl("Address"): wsrc["Address"].to_numpy()})
    if has_pt:
        wordcount[pl("page_type")] = wsrc["page_type" + SUF_A].to_numpy()
    wordcount["Liczba słów PRZED"] = wb_v.round().astype("Int64").to_numpy()
    wordcount["Liczba słów PO"] = wa_v.round().astype("Int64").to_numpy()
    wordcount["Różnica (słowa)"] = diff.round().astype("Int64").to_numpy()
    wordcount["Zmiana %"] = np.round(np.where(wb_v > 0, diff / wb_v.where(wb_v > 0, np.nan) * 100, np.nan), 1)

    # --- Lista do przekierowań 301 (z automatycznymi podpowiedziami) ---
    rem_html = removed[is_html(removed) & (removed["Status Code"] == 200)]
    new404 = common[(common["Status Code" + SUF_A] == 404) & (common["Status Code" + SUF_B] != 404)]
    sources = pd.concat([
        pd.DataFrame({"Stary_URL": rem_html["Address"], "Powod": "Usunięty po deployu",
                      "Dawny_Title": rem_html["Title 1"], "Typ_strony": rem_html["page_type"],
                      "Inlinks_PRZED": to_int(rem_html["Inlinks"])}),
        pd.DataFrame({"Stary_URL": new404["Address"], "Powod": "Nowy błąd 404",
                      "Dawny_Title": new404["Title 1" + SUF_B], "Typ_strony": new404["page_type" + SUF_B],
                      "Inlinks_PRZED": to_int(new404["Inlinks" + SUF_B])}),
    ], ignore_index=True)
    redirects = suggest_redirects(sources, candidates_po)
    redirects = redirects.sort_values("Inlinks_PRZED", ascending=False, na_position="last").reset_index(drop=True)

    # --- Top alerty (raport HTML) ---
    alerts = pd.concat([
        pd.DataFrame({"Typ alertu": "Usunięta podstrona", "Adres URL": removed["Address"].to_numpy(),
                      "Typ strony": removed["page_type"].to_numpy(),
                      "Kod HTTP PRZED": to_int(removed["Status Code"]).to_numpy(),
                      "Linki przychodzące PRZED": to_int(removed["Inlinks"]).to_numpy()}),
        pd.DataFrame({"Typ alertu": "Nowy błąd 404", "Adres URL": new404["Address"].to_numpy(),
                      "Typ strony": new404["page_type" + SUF_B].fillna(new404["page_type" + SUF_A]).to_numpy(),
                      "Kod HTTP PRZED": to_int(new404["Status Code" + SUF_B]).to_numpy(),
                      "Linki przychodzące PRZED": to_int(new404["Inlinks" + SUF_B]).to_numpy()}),
    ], ignore_index=True)
    alerts = alerts.sort_values("Linki przychodzące PRZED", ascending=False, na_position="last").head(25)
    if not has_pt:
        alerts = alerts.drop(columns=["Typ strony"])

    bundle = {
        "przed": przed, "po": po, "has_pt": has_pt, "kpi": kpi, "critical": crit,
        "removed": removed_tbl, "new": new_tbl, "orphans": orphans, "onpage": onpage,
        "wordcount": wordcount, "redirects": redirects, "alerts": alerts.reset_index(drop=True),
        "removed_raw": removed, "new_raw": new,
    }
    bundle["issues"] = evaluate_deploy(bundle)
    return bundle


@st.cache_resource(show_spinner=False, max_entries=3)
def get_bundle(signature: str, _przed, _po, _candidates) -> dict:
    """Cache wyników dla zestawu plików + filtrów (bez kopiowania dużych ramek)."""
    return compute_bundle(_przed, _po, _candidates)


def wordcount_changes(wc: pd.DataFrame, threshold: float) -> pd.DataFrame:
    p = wc["Zmiana %"]
    big = (p.abs() > threshold) | (p.isna() & (wc["Liczba słów PRZED"] == 0) & (wc["Liczba słów PO"] > 0))
    out = wc.loc[big.fillna(False)]
    return out.sort_values("Zmiana %", key=lambda s: s.abs(), ascending=False, na_position="first").reset_index(drop=True)


# =============================================================================
# 5. OCENA DEPLOYU – reguły 🟢 / 🟡 / 🔴
#    Każda reguła dodaje "kwestię" z poziomem: red, yellow, info lub ok.
#    Nowa reguła = kolejny blok `if` dopisujący słownik do listy `issues`.
# =============================================================================

def evaluate_deploy(b: dict) -> list[dict]:
    k = b["kpi"]
    issues = []

    def add(level, title, detail, action=""):
        issues.append({"poziom": level, "tytul": title, "opis": detail, "dzialanie": action})

    n = k["new_errors_common"]
    if n:
        add("red" if n >= PROG_NOWE_BLEDY_CZERWONY else "yellow",
            f"{n} istniejących stron zwraca teraz błąd 4xx/5xx",
            "Strony działały przed deployem (kod 200), a po deployu zwracają błąd.",
            "Przywrócić strony albo dodać przekierowania 301 (zakładka „Przekierowania 301”).")

    n = k["deindexed_common"]
    if n:
        share = pct(n, k["indexable_common_b"])
        add("red" if share >= PROG_DEINDEKSACJA_CZERWONY_PROC else "yellow",
            f"{n} stron straciło indeksowalność ({share:.1f}% wspólnych)",
            "Zmiana Indexable → Non-Indexable (noindex, canonical na inny adres, przekierowanie lub błąd).",
            "Sprawdzić w zakładce „Krytyczne SEO”, czy zmiana była zamierzona.")

    n = k["removed_indexable"]
    if n:
        share = pct(n, k["indexable_b"])
        add("red" if share >= PROG_USUNIETE_CZERWONY_PROC else "yellow",
            f"{n} indeksowalnych stron zniknęło z serwisu ({share:.1f}%)",
            f"Z tego {k['removed_indexable_linked']} miało linki wewnętrzne przed deployem.",
            "Zmapować przekierowania 301 – aplikacja podpowiada cele automatycznie.")

    growth = k["orphans_a"] - k["orphans_b"]
    if growth >= 10 and pct(growth, max(k["orphans_b"], 1)) >= PROG_SIEROTY_ZOLTY_PROC:
        add("yellow", f"Przybyło {growth} stron-sierot (bez linków wewnętrznych)",
            f"{k['orphans_b']} → {k['orphans_a']}. Nowe strony bez linków: {k['orphans_new_pages']}, "
            f"strony, które utraciły linki: {k['orphans_lost_links']}.",
            "Podlinkować strony z kategorii / listingów (zakładka „Sieroty”).")

    if k["canonical_robots_changes"]:
        add("yellow", f"{k['canonical_robots_changes']} stron ma zmieniony canonical lub meta robots",
            "Takie zmiany wpływają na to, co Google indeksuje.",
            "Zweryfikować z zespołem deweloperskim, czy zmiana była celowa.")

    if k["rt_b"] and not pd.isna(k["rt_b"]) and not pd.isna(k["rt_a"]):
        growth_rt = pct(k["rt_a"] - k["rt_b"], k["rt_b"])
        if growth_rt >= PROG_CZAS_ODPOWIEDZI_ZOLTY_PROC:
            add("yellow", f"Średni czas odpowiedzi wzrósł o {growth_rt:.0f}%",
                f"{k['rt_b']:.3f} s → {k['rt_a']:.3f} s.", "Sprawdzić wydajność serwera po deployu.")

    if k["new"]:
        add("ok", f"{k['new']} nowych adresów, z czego {k['new_indexable']} indeksowalnych", "Nowa treść w serwisie.")
    if k["errors_a"] < k["errors_b"]:
        add("ok", f"Mniej błędów 4xx/5xx: {k['errors_b']} → {k['errors_a']}", "")
    if k["orphans_fixed"]:
        add("ok", f"{k['orphans_fixed']} stron przestało być sierotami", "Otrzymały linki wewnętrzne.")
    return issues


def verdict(issues: list[dict]) -> tuple[str, str, str]:
    """Zwraca (poziom, emoji+nazwa, zdanie podsumowania)."""
    levels = {i["poziom"] for i in issues}
    n_attention = sum(i["poziom"] in ("red", "yellow") for i in issues)
    if "red" in levels:
        return "red", "🔴 Wymaga działań", "Deploy wprowadził krytyczne problemy SEO – potrzebne są poprawki."
    if "yellow" in levels:
        return "yellow", "🟡 Do weryfikacji", f"Deploy bez krytycznych problemów, ale {n_attention} kwestii wymaga sprawdzenia."
    return "green", "🟢 OK", "Deploy przebiegł bez problemów SEO."


# =============================================================================
# 6. PODPOWIEDZI PRZEKIEROWAŃ 301
#    Dla każdego usuniętego URL-a szukamy najbardziej podobnej istniejącej strony
#    (słowa z adresu i tytułu, ważone rzadkością słowa; bonus za ten sam typ strony).
#    Gdy nic nie pasuje: folder nadrzędny, a w ostateczności strona główna.
# =============================================================================

_STOPWORDS = {
    # hiszpański / angielski / polski – częste słowa bez znaczenia dla dopasowania
    "de", "la", "el", "los", "las", "del", "y", "en", "con", "sin", "para", "por", "un", "una", "a", "al",
    "the", "and", "of", "for", "with", "to", "in", "i", "w", "z", "na", "do", "dla", "www", "html", "php",
}


def _tokens(text) -> set[str]:
    if text is None or (isinstance(text, float) and np.isnan(text)):
        return set()
    t = unicodedata.normalize("NFKD", str(text).lower())
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    return {w for w in re.split(r"[^a-z0-9]+", t) if len(w) > 1 and w not in _STOPWORDS}


def _url_tokens(url) -> set[str]:
    return _tokens(urlsplit(str(url)).path.replace("/", " "))


def suggest_redirects(sources: pd.DataFrame, candidates: pd.DataFrame) -> pd.DataFrame:
    out = sources.copy()
    cols_out = ["Proponowany_URL", "Pewnosc_proc", "Metoda_propozycji"]
    if out.empty or candidates.empty:
        for c in cols_out:
            out[c] = pd.Series(dtype="object")
        out["Docelowy_URL_301"] = ""
        return out

    cand = candidates.reset_index(drop=True)
    cand_urls = cand["Address"].tolist()
    cand_set = set(cand_urls)
    cand_pt = cand["page_type"].tolist()
    cand_links = cand["Inlinks"].fillna(0).tolist()
    cand_tokens = [_url_tokens(u) | _tokens(t) for u, t in zip(cand_urls, cand["Title 1"])]

    n = len(cand_tokens)
    df_count = Counter(t for toks in cand_tokens for t in toks)
    idf = {t: math.log((n + 1) / (c + 0.5)) for t, c in df_count.items()}
    postings = defaultdict(list)
    for i, toks in enumerate(cand_tokens):
        for t in toks:
            if df_count[t] <= max(50, 0.3 * n):  # bardzo częste słowa nie wybierają kandydatów
                postings[t].append(i)

    def weight(toks):
        return sum(idf.get(t, math.log(n + 1)) for t in toks)

    homepage_cache = {}
    proposals, scores, methods = [], [], []
    for url, title, ptype in zip(out["Stary_URL"], out["Dawny_Title"], out["Typ_strony"]):
        toks = _url_tokens(url) | _tokens(title)
        pool = {i for t in toks for i in postings.get(t, ())}
        best_i, best_score = None, 0.0
        for i in pool:
            if cand_urls[i] == url:
                continue
            inter = toks & cand_tokens[i]
            union = toks | cand_tokens[i]
            score = weight(inter) / weight(union) if union else 0.0
            if isinstance(ptype, str) and ptype == cand_pt[i]:
                score = min(1.0, score + 0.15)
            if score > best_score or (score == best_score and best_i is not None and cand_links[i] > cand_links[best_i]):
                best_i, best_score = i, score
        if best_i is not None and best_score >= 0.15:
            proposals.append(cand_urls[best_i]); scores.append(round(best_score * 100)); methods.append("Podobieństwo adresu i tytułu")
            continue
        # fallback: najbliższy istniejący folder nadrzędny
        parts = urlsplit(str(url))
        segments = [s for s in parts.path.split("/") if s]
        parent = None
        while segments:
            segments.pop()
            for variant in ("/" + "/".join(segments), "/" + "/".join(segments) + "/"):
                candidate = f"{parts.scheme}://{parts.netloc}{variant if segments else '/'}"
                if candidate in cand_set and segments:
                    parent = candidate
                    break
            if parent:
                break
        if parent:
            proposals.append(parent); scores.append(30); methods.append("Folder nadrzędny")
        else:
            home = homepage_cache.setdefault(parts.netloc, f"{parts.scheme}://{parts.netloc}/")
            proposals.append(home); scores.append(10); methods.append("Strona główna (brak lepszego dopasowania)")

    out["Proponowany_URL"] = proposals
    out["Pewnosc_proc"] = scores
    out["Metoda_propozycji"] = methods
    out["Docelowy_URL_301"] = [p if s >= PROG_AUTO_301 * 100 else "" for p, s in zip(proposals, scores)]
    return out


# =============================================================================
# 7. WYKRESY (Plotly)
# =============================================================================

def _layout(fig: go.Figure, height: int = 420) -> go.Figure:
    fig.update_layout(height=height, legend_title_text="", margin=dict(t=60, b=40, l=40, r=20),
                      plot_bgcolor="rgba(0,0,0,0)", font=dict(size=13),
                      yaxis=dict(gridcolor="rgba(128,128,128,0.18)"))
    return fig


def _sort_key(v):
    try:
        return (0, float(v))
    except (TypeError, ValueError):
        return (1, str(v))


def fig_compare(lb: pd.Series, la: pd.Series, title: str, xlabel: str, numeric: bool = False,
                top_n: int | None = None) -> go.Figure:
    """Grupowany wykres słupkowy PRZED vs PO dla rozkładu jednej cechy."""
    counts = pd.concat([lb.value_counts(), la.value_counts()], axis=1, keys=["PRZED", "PO"]).fillna(0).astype(int)
    order = sorted(counts.index, key=_sort_key) if numeric else list(counts.max(axis=1).sort_values(ascending=False).index)
    if top_n and len(order) > top_n and not numeric:
        order, title = order[:top_n], f"{title} (top {top_n})"
    counts = counts.loc[order]
    counts.index = counts.index.map(str)
    counts.index.name = xlabel
    long = counts.reset_index().melt(id_vars=xlabel, var_name="Stan", value_name="Liczba URL-i")
    fig = px.bar(long, x=xlabel, y="Liczba URL-i", color="Stan", barmode="group", text="Liczba URL-i",
                 color_discrete_map=COLOR_MAP, title=title,
                 category_orders={xlabel: [str(o) for o in order], "Stan": ["PRZED", "PO"]})
    fig.update_traces(textposition="outside", cliponaxis=False)
    fig.update_xaxes(type="category")
    return _layout(fig)


SANKEY_DIMENSIONS = {"Kod HTTP": "Status Code", "Indeksowalność": "Indexability", "Typ strony": "page_type"}


def fig_sankey(przed: pd.DataFrame, po: pd.DataFrame, dimension: str, hide_stable: bool) -> go.Figure | None:
    """Przepływ URL-i między stanem PRZED i PO (w tym nowe i usunięte)."""
    col = SANKEY_DIMENSIONS[dimension]
    m = przed[["Address", col]].merge(po[["Address", col]], on="Address", how="outer",
                                      suffixes=(SUF_B, SUF_A), indicator=True)
    if col == "Status Code":
        left = m[col + SUF_B].map(status_group)
        right = m[col + SUF_A].map(status_group)
    else:
        left, right = label(m[col + SUF_B]), label(m[col + SUF_A])
    left = left.where(m["_merge"] != "right_only", "Nie było PRZED (nowy)")
    right = right.where(m["_merge"] != "left_only", "Brak PO (usunięty)")
    flows = pd.DataFrame({"z": left.to_numpy(), "do": right.to_numpy()}).value_counts().reset_index(name="n")
    if hide_stable:
        flows = flows[flows["z"] != flows["do"]]
    if flows.empty:
        return None

    left_nodes = sorted(flows["z"].unique(), key=lambda v: (v == "Nie było PRZED (nowy)", str(v)))
    right_nodes = sorted(flows["do"].unique(), key=lambda v: (v == "Brak PO (usunięty)", str(v)))
    special = {"Nie było PRZED (nowy)": "🆕 Nowe URL-e", "Brak PO (usunięty)": "🗑️ Usunięte URL-e"}
    nodes = [special.get(v, f"PRZED: {v}") for v in left_nodes] + [special.get(v, f"PO: {v}") for v in right_nodes]
    li = {v: i for i, v in enumerate(left_nodes)}
    ri = {v: i + len(left_nodes) for i, v in enumerate(right_nodes)}

    def link_color(src, dst):
        bad = ("Brak PO", "4xx", "5xx", "Non-Indexable", "Brak odpowiedzi")
        if any(b in str(dst) for b in bad) and src != dst:
            return "rgba(220,38,38,0.45)"
        if src == "Nie było PRZED (nowy)":
            return "rgba(22,163,74,0.45)"
        if src == dst:
            return "rgba(148,163,184,0.35)"
        return "rgba(217,119,6,0.45)"

    def node_color(name):
        if "Usunięte" in name or "4xx" in name or "5xx" in name or "Non-Indexable" in name:
            return COLOR_RED
        if "Nowe URL-e" in name:
            return COLOR_GREEN
        return COLOR_B if name.startswith("PRZED") else COLOR_A

    fig = go.Figure(go.Sankey(
        arrangement="snap",
        node=dict(label=nodes, color=[node_color(n_) for n_ in nodes], pad=18, thickness=18,
                  hovertemplate="%{label}<br>%{value} URL-i<extra></extra>"),
        link=dict(source=[li[z] for z in flows["z"]], target=[ri[d] for d in flows["do"]],
                  value=flows["n"].tolist(), color=[link_color(z, d) for z, d in zip(flows["z"], flows["do"])],
                  hovertemplate="%{source.label} → %{target.label}<br>%{value} URL-i<extra></extra>"),
    ))
    title = f"Przepływ URL-i PRZED → PO według: {dimension}" + (" (bez stron bez zmian)" if hide_stable else "")
    fig.update_layout(title=title, height=max(380, 40 * max(len(left_nodes), len(right_nodes)) + 120),
                      margin=dict(t=60, b=20, l=20, r=20), font=dict(size=13))
    return fig


def fig_new_removed_by_type(b: dict) -> go.Figure | None:
    if not b["has_pt"]:
        return None
    nb = label(b["new_raw"]["page_type"]).value_counts()
    rb = label(b["removed_raw"]["page_type"]).value_counts()
    df = pd.concat([nb, rb], axis=1, keys=["Nowe", "Usunięte"]).fillna(0).astype(int)
    if df.empty:
        return None
    df = df.loc[df.sum(axis=1).sort_values(ascending=False).index]
    df.index.name = "Typ strony"
    long = df.reset_index().melt(id_vars="Typ strony", var_name="Zmiana", value_name="Liczba URL-i")
    fig = px.bar(long, x="Typ strony", y="Liczba URL-i", color="Zmiana", barmode="group", text="Liczba URL-i",
                 color_discrete_map={"Nowe": COLOR_GREEN, "Usunięte": COLOR_RED},
                 title="Nowe i usunięte URL-e według typu strony")
    fig.update_traces(textposition="outside", cliponaxis=False)
    return _layout(fig, 400)


def build_figures(b: dict) -> dict:
    przed, po = b["przed"], b["po"]
    figs = {
        "status": fig_compare(label(przed["Status Code"]), label(po["Status Code"]),
                              "Rozkład kodów HTTP – PRZED vs PO", "Kod HTTP", numeric=True),
        "indexability": fig_compare(label(przed["Indexability"]), label(po["Indexability"]),
                                    "Indeksowalność – PRZED vs PO", "Indeksowalność"),
        "indexability_status": fig_compare(label(przed["Indexability Status"]), label(po["Indexability Status"]),
                                           "Powód braku indeksowalności – PRZED vs PO", "Status indeksowalności", top_n=15),
        "depth": fig_compare(label(przed["Crawl Depth"]), label(po["Crawl Depth"]),
                             "Głębokość kliknięć – PRZED vs PO", "Głębokość kliknięć", numeric=True),
        "new_removed": fig_new_removed_by_type(b),
        "sankey_report": fig_sankey(przed, po, "Kod HTTP", hide_stable=True),
    }
    if b["has_pt"]:
        figs["structure"] = fig_compare(label(przed["page_type"]), label(po["page_type"]),
                                        "Struktura serwisu według typu strony – PRZED vs PO", "Typ strony", top_n=20)
    else:
        figs["structure"] = fig_compare(label(przed["Content Type"]), label(po["Content Type"]),
                                        "Rozkład typów zawartości – PRZED vs PO", "Typ zawartości", top_n=15)
    return figs


def fig_orphans_by_type(b: dict) -> go.Figure | None:
    if not b["has_pt"]:
        return None
    ob = label(b["przed"].loc[is_orphan(b["przed"]), "page_type"])
    oa = label(b["po"].loc[is_orphan(b["po"]), "page_type"])
    if ob.empty and oa.empty:
        return None
    return fig_compare(ob, oa, "Strony-sieroty według typu strony – PRZED vs PO", "Typ strony")


def fig_wordcount_scatter(wc: pd.DataFrame, threshold: float, max_points: int = 30_000) -> go.Figure:
    data = wc.dropna(subset=["Liczba słów PRZED", "Liczba słów PO"]).copy()
    if len(data) > max_points:
        data = data.sample(max_points, random_state=42)
    data["Liczba słów PRZED"] = data["Liczba słów PRZED"].astype(float)
    data["Liczba słów PO"] = data["Liczba słów PO"].astype(float)
    p = data["Zmiana %"]
    big = ((p.abs() > threshold) | (p.isna() & (data["Liczba słów PRZED"] == 0) & (data["Liczba słów PO"] > 0))).fillna(False)
    hi, lo = f"Zmiana > ±{threshold:g}%", f"Zmiana ≤ ±{threshold:g}%"
    data["Kategoria"] = np.where(big, hi, lo)
    fig = px.scatter(data, x="Liczba słów PRZED", y="Liczba słów PO", color="Kategoria",
                     hover_data={pl("Address"): True, "Zmiana %": True},
                     color_discrete_map={hi: COLOR_RED, lo: COLOR_B}, render_mode="webgl", opacity=0.7,
                     title="Liczba słów PRZED vs PO (punkt na przekątnej = bez zmian)")
    if len(data):
        mx = float(max(data["Liczba słów PRZED"].max(), data["Liczba słów PO"].max(), 1))
        fig.add_trace(go.Scatter(x=[0, mx], y=[0, mx], mode="lines", name="Bez zmian",
                                 line=dict(color="#64748B", dash="dash", width=1)))
    return _layout(fig, 500)


# =============================================================================
# 8. RAPORTY: Excel (zespół), Excel 301 (deweloperzy), HTML (zarząd)
# =============================================================================

HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(color="9C0006", bold=True)
EDIT_FILL = PatternFill("solid", fgColor="FFF2CC")


def _clean_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    out = df[[c for c in df.columns if not str(c).startswith("_")]].head(EXCEL_MAX_ROWS).copy()
    for col in out.columns:
        s = out[col]
        if str(s.dtype) == "Int64":
            out[col] = s.astype("object").where(s.notna(), None)
        elif s.dtype == object or pd.api.types.is_string_dtype(s):
            s = s.astype("object")
            m = s.notna()
            s.loc[m] = s.loc[m].astype(str).map(lambda v: ILLEGAL_CHARACTERS_RE.sub("", v))
            out[col] = s
    return out


def _style_sheet(ws, df: pd.DataFrame, editable_cols: tuple[str, ...] = ()) -> None:
    """Pogrubione nagłówki z tłem, zamrożony wiersz, szerokości ≤ 60, czerwone 404 / Non-Indexable."""
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    for i, col in enumerate(df.columns, start=1):
        vals = df[col].astype("object")
        max_len = int(vals.where(vals.notna(), "").astype(str).str.len().max()) if len(vals) else 0
        ws.column_dimensions[get_column_letter(i)].width = max(8, min(max(max_len, len(str(col))) + 2, 60))
        if col in editable_cols:
            for (cell,) in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=i, max_col=i):
                cell.fill = EDIT_FILL
    for i, col in enumerate(df.columns, start=1):
        if not str(col).startswith(("Kod HTTP", "Indeksowalność")):
            continue
        for (cell,) in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=i, max_col=i):
            v = cell.value
            if v is not None and (v == 404 or str(v).strip() == "404" or str(v).strip().lower() == "non-indexable"):
                cell.fill, cell.font = RED_FILL, RED_FONT
    ws.auto_filter.ref = ws.dimensions


def build_excel(sheets: dict[str, pd.DataFrame], editable: dict[str, tuple] | None = None) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, df in sheets.items():
            clean = _clean_for_excel(df)
            clean.to_excel(writer, sheet_name=name[:31], index=False, na_rep="")
            _style_sheet(writer.sheets[name[:31]], clean, (editable or {}).get(name, ()))
    return buf.getvalue()


def kpi_table(b: dict, wc_count: int) -> pd.DataFrame:
    k = b["kpi"]

    def r(x):
        return None if x is None or pd.isna(x) else round(float(x), 3)

    rows = [
        ("Wszystkie adresy", k["total_b"], k["total_a"]),
        ("Strony wspólne (w obu crawlach)", k["common"], k["common"]),
        ("Usunięte URL-e", k["removed"], 0),
        ("Nowe URL-e", 0, k["new"]),
        ("Strony indeksowalne (Indexable + 200)", k["indexable_b"], k["indexable_a"]),
        ("Błędy 4xx / 5xx", k["errors_b"], k["errors_a"]),
        ("Strony-sieroty (bez linków wewnętrznych)", k["orphans_b"], k["orphans_a"]),
        ("Średnia liczba słów", r(k["wc_b"]), r(k["wc_a"])),
        ("Średni czas odpowiedzi (s)", r(k["rt_b"]), r(k["rt_a"])),
        ("Wspólne URL-e z krytyczną zmianą SEO", None, len(b["critical"])),
        ("Nowe błędy 4xx/5xx na wspólnych URL-ach", None, k["new_errors_common"]),
        ("Zmiany tagów on-page", None, len(b["onpage"])),
        ("URL-e ze znaczną zmianą liczby słów", None, wc_count),
        ("Pozycje do przekierowań 301", None, len(b["redirects"])),
    ]
    df = pd.DataFrame(rows, columns=["Metryka", "PRZED", "PO"])
    df["Różnica"] = [None if (x is None or y is None or pd.isna(x) or pd.isna(y)) else round(y - x, 3)
                     for x, y in zip(df["PRZED"], df["PO"])]
    return df


def issues_table(issues: list[dict]) -> pd.DataFrame:
    names = {"red": "🔴 Krytyczne", "yellow": "🟡 Do weryfikacji", "ok": "🟢 Pozytywne", "info": "ℹ️ Informacja"}
    return pd.DataFrame([{"Poziom": names[i["poziom"]], "Kwestia": i["tytul"], "Szczegóły": i["opis"],
                          "Rekomendowane działanie": i["dzialanie"]} for i in issues],
                        columns=["Poziom", "Kwestia", "Szczegóły", "Rekomendowane działanie"])


def redirects_for_export(df: pd.DataFrame) -> pd.DataFrame:
    cols = ["Stary_URL", "Powod", "Dawny_Title", "Typ_strony", "Inlinks_PRZED", "Proponowany_URL",
            "Pewnosc_proc", "Metoda_propozycji", "Docelowy_URL_301"]
    return df[[c for c in cols if c in df.columns]]


def build_team_excel(b: dict, wc: pd.DataFrame, redirects: pd.DataFrame) -> bytes:
    return build_excel({
        "Podsumowanie_KPI": kpi_table(b, len(wc)),
        "Ocena_deployu": issues_table(b["issues"]),
        "Krytyczne_Zmiany_SEO": b["critical"],
        "Usuniete_URL": b["removed"],
        "Nowe_URL": b["new"],
        "Przekierowania_301": redirects_for_export(redirects),
        "Sieroty": b["orphans"],
        "Zmiany_Tagow_OnPage": b["onpage"],
        "Zmiany_Tresci_WordCount": wc,
    }, editable={"Przekierowania_301": ("Docelowy_URL_301",)})


def build_redirects_excel(redirects: pd.DataFrame) -> bytes:
    return build_excel({"Mapowanie_301": redirects_for_export(redirects)},
                       editable={"Mapowanie_301": ("Docelowy_URL_301",)})


def _n(v) -> str:
    if v is None or v is pd.NA or (isinstance(v, float) and np.isnan(v)):
        return "—"
    return f"{int(round(v)):,}".replace(",", " ")


def build_management_html(b: dict, figs: dict, meta: dict) -> bytes:
    """Jednostronicowy raport dla zarządu: ocena, kilka liczb, kwestie z działaniami, 2 wykresy, top alerty."""
    k = b["kpi"]
    level, verdict_name, verdict_text = verdict(b["issues"])
    badge = {"red": "#B91C1C", "yellow": "#B45309", "green": "#15803D"}[level]
    badge_bg = {"red": "#FEE2E2", "yellow": "#FEF3C7", "green": "#DCFCE7"}[level]

    def delta(bv, av, good_up=True):
        d = av - bv
        if d == 0:
            return '<span class="d n">bez zmian</span>'
        good = (d > 0) == good_up
        return f'<span class="d {"g" if good else "b"}">{"+" if d > 0 else "−"}{_n(abs(d))}</span>'

    cards = [
        ("Strony indeksowalne", f'{_n(k["indexable_b"])} → {_n(k["indexable_a"])}', delta(k["indexable_b"], k["indexable_a"]),
         "Strony, które Google może pokazać w wynikach."),
        ("Nowe strony", _n(k["new"]), "", f'Z tego indeksowalnych: {_n(k["new_indexable"])}.'),
        ("Usunięte strony", _n(k["removed"]), "", f'Indeksowalnych z linkami: {_n(k["removed_indexable_linked"])}.'),
        ("Błędy 4xx / 5xx", f'{_n(k["errors_b"])} → {_n(k["errors_a"])}', delta(k["errors_b"], k["errors_a"], good_up=False),
         "Strony, które nie działają dla użytkownika i Google."),
        ("Strony bez linków", f'{_n(k["orphans_b"])} → {_n(k["orphans_a"])}', delta(k["orphans_b"], k["orphans_a"], good_up=False),
         "Trudniej je znaleźć użytkownikom i robotom."),
    ]
    cards_html = "".join(f'<div class="card"><div class="lbl">{html_lib.escape(t)}</div><div class="val">{v}</div>'
                         f'<div>{d}</div><div class="hint">{html_lib.escape(h)}</div></div>' for t, v, d, h in cards)

    icons = {"red": "🔴", "yellow": "🟡", "ok": "🟢", "info": "ℹ️"}
    attention = [i for i in b["issues"] if i["poziom"] in ("red", "yellow")]
    positive = [i for i in b["issues"] if i["poziom"] == "ok"]
    issues_html = "".join(
        f'<li><b>{icons[i["poziom"]]} {html_lib.escape(i["tytul"])}</b><br><span class="muted">{html_lib.escape(i["opis"])}</span>'
        + (f'<br>➜ {html_lib.escape(i["dzialanie"])}' if i["dzialanie"] else "") + "</li>" for i in attention
    ) or "<li>Brak kwestii wymagających uwagi.</li>"
    positive_html = "".join(f'<li>{icons["ok"]} {html_lib.escape(i["tytul"])}</li>' for i in positive)

    charts, first = [], True
    for key in ("sankey_report", "new_removed"):
        fig = figs.get(key)
        if fig is not None:
            charts.append('<div class="chart">' + fig.to_html(full_html=False, include_plotlyjs="cdn" if first else False) + "</div>")
            first = False

    al = b["alerts"].head(10)
    if len(al):
        head = "".join(f"<th>{html_lib.escape(c)}</th>" for c in al.columns)
        rows = []
        for _, row in al.iterrows():
            cells = []
            for c in al.columns:
                v = row[c]
                txt = "—" if v is None or v is pd.NA or (isinstance(v, float) and np.isnan(v)) else str(v)
                cells.append(f"<td>{html_lib.escape(txt)}</td>")
            rows.append("<tr>" + "".join(cells) + "</tr>")
        alerts_html = f'<table><thead><tr>{head}</tr></thead><tbody>{"".join(rows)}</tbody></table>'
    else:
        alerts_html = "<p>Brak usuniętych stron i nowych błędów 404. 🎉</p>"

    doc = f"""<!DOCTYPE html>
<html lang="pl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Raport po deployu – {html_lib.escape(meta['domain'])}</title>
<style>
 body{{margin:0;font-family:-apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;color:#0F172A;background:#F8FAFC;line-height:1.5}}
 .wrap{{max-width:1040px;margin:0 auto;padding:32px 24px 56px}}
 h1{{margin:0;font-size:26px}} h2{{font-size:18px;margin:32px 0 12px}}
 .muted{{color:#64748B}} .meta{{color:#64748B;font-size:14px;margin-top:4px}}
 .verdict{{margin:22px 0;padding:18px 22px;border-radius:14px;background:{badge_bg};border-left:6px solid {badge}}}
 .verdict .v{{font-size:22px;font-weight:700;color:{badge}}} .verdict p{{margin:4px 0 0;font-size:16px}}
 .cards{{display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:12px}}
 .card{{background:#fff;border:1px solid #E2E8F0;border-radius:12px;padding:14px 16px}}
 .lbl{{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:#64748B}}
 .val{{font-size:21px;font-weight:700;margin:2px 0;font-variant-numeric:tabular-nums;white-space:nowrap}}
 .hint{{font-size:12px;color:#64748B;margin-top:6px}}
 .d{{font-size:12px;font-weight:600;padding:2px 8px;border-radius:999px}}
 .d.g{{background:#DCFCE7;color:#15803D}} .d.b{{background:#FEE2E2;color:#B91C1C}} .d.n{{background:#F1F5F9;color:#64748B}}
 ul{{padding-left:20px}} li{{margin-bottom:10px}}
 .chart{{background:#fff;border:1px solid #E2E8F0;border-radius:12px;padding:6px;margin-bottom:14px}}
 table{{width:100%;border-collapse:collapse;background:#fff;font-size:13px;border:1px solid #E2E8F0}}
 th{{background:#1F3A5F;color:#fff;text-align:left;padding:8px}} td{{padding:7px 8px;border-top:1px solid #E2E8F0;word-break:break-word}}
 footer{{margin-top:36px;font-size:12px;color:#94A3B8}}
</style></head><body><div class="wrap">
<h1>Raport SEO po deployu – {html_lib.escape(meta['domain'])}</h1>
<div class="meta">Crawl PRZED: <b>{html_lib.escape(meta['date_b'] or '—')}</b> · Crawl PO: <b>{html_lib.escape(meta['date_a'] or '—')}</b>
 · Zakres: {html_lib.escape(meta['filters'])}</div>
<div class="verdict"><div class="v">{verdict_name}</div><p>{html_lib.escape(verdict_text)}</p></div>
<h2>Najważniejsze liczby</h2><div class="cards">{cards_html}</div>
<h2>Co wymaga uwagi</h2><ul>{issues_html}</ul>
{f'<h2>Co poszło dobrze</h2><ul>{positive_html}</ul>' if positive_html else ''}
<h2>Jak zmienił się serwis</h2>{''.join(charts)}
<h2>Najważniejsze strony do zabezpieczenia (top 10)</h2>
<p class="muted">Usunięte strony i nowe błędy 404, posortowane według liczby linków wewnętrznych przed deployem.</p>
{alerts_html}
<footer>Wygenerowano {datetime.now().strftime('%d.%m.%Y %H:%M')} na podstawie crawli Screaming Frog SEO Spider.</footer>
</div></body></html>"""
    return doc.encode("utf-8")


# =============================================================================
# 9. INTERFEJS
# =============================================================================

def show_table(df: pd.DataFrame, height: int | None = None) -> None:
    visible = df[[c for c in df.columns if not str(c).startswith("_")]]
    if len(visible) > MAX_ROWS_DISPLAY:
        st.caption(f"Pokazano {MAX_ROWS_DISPLAY:,} z {len(visible):,} wierszy – pełna lista jest w raporcie Excel."
                   .replace(",", " "))
        visible = visible.head(MAX_ROWS_DISPLAY)
    kwargs = dict(hide_index=True, **STRETCH)
    if height:
        kwargs["height"] = height
    st.dataframe(visible, **kwargs)


def show_chart(fig) -> None:
    if fig is not None:
        st.plotly_chart(fig, **STRETCH)


def fmt(v, decimals: int = 0) -> str:
    if v is None or pd.isna(v):
        return "—"
    return f"{v:,.{decimals}f}".replace(",", " ")


def dlt(b, a, decimals: int = 0):
    if b is None or a is None or pd.isna(b) or pd.isna(a):
        return None
    return round(a - b, decimals) if decimals else int(round(a - b))


def download(label_: str, make_bytes, file_name: str, mime: str, key: str) -> None:
    """Przycisk pobierania; w nowszym Streamlit plik powstaje dopiero po kliknięciu."""
    st.download_button(label_, data=make_bytes if LAZY_DOWNLOADS else make_bytes(),
                       file_name=file_name, mime=mime, key=key, type="primary")


XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def sidebar_and_data():
    """Panel boczny: pliki i filtry. Zwraca wszystko, czego potrzebuje reszta aplikacji, albo None."""
    with st.sidebar:
        st.header("📁 Crawle")
        up_b = st.file_uploader("PRZED deployem (CSV)", type=["csv"], key="up_b")
        up_a = st.file_uploader("PO deployu (CSV)", type=["csv"], key="up_a")
        pairs = find_local_pairs()
        if pairs:
            st.caption("Pliki w folderze aplikacji:")
            for i, (pb, pa) in enumerate(pairs):
                if st.button(f"📂 {pb.name} / {pa.name}", key=f"pair_{i}"):
                    st.session_state["local_pair"] = (str(pb), str(pa))

    if up_b is not None and up_a is not None:
        key_b = f"up:{getattr(up_b, 'file_id', up_b.name)}:{up_b.size}"
        key_a = f"up:{getattr(up_a, 'file_id', up_a.name)}:{up_a.size}"
        loaders = (lambda: load_uploaded(key_b, up_b), lambda: load_uploaded(key_a, up_a))
        names = (up_b.name, up_a.name)
    elif st.session_state.get("local_pair"):
        pb, pa = (Path(p) for p in st.session_state["local_pair"])
        if not (pb.is_file() and pa.is_file()):
            st.session_state.pop("local_pair")
            return None
        mb, ma = pb.stat().st_mtime, pa.stat().st_mtime
        key_b, key_a = f"local:{pb}:{mb}", f"local:{pa}:{ma}"
        loaders = (lambda: load_local(str(pb), mb), lambda: load_local(str(pa), ma))
        names = (pb.name, pa.name)
    else:
        return None

    try:
        with st.spinner("Wczytuję crawle…"):
            full_b, info_b = loaders[0]()
            full_a, info_a = loaders[1]()
    except Exception as exc:  # noqa: BLE001
        st.error(f"❌ Nie udało się wczytać plików: {exc}")
        st.stop()

    with st.sidebar:
        st.caption(f"PRZED: **{fmt(len(full_b))}** URL-i · PO: **{fmt(len(full_a))}** URL-i")
        st.divider()
        st.header("🎛️ Filtry")
        ct_options = sorted(set(label(full_b["Content Type"])) | set(label(full_a["Content Type"])))
        if st.checkbox("Wszystkie typy zasobów", value=False,
                       help="Domyślnie analizowane są tylko strony HTML. Zaznacz, by objąć też obrazy, CSS, JS itd."):
            ct_filter = None
        else:
            default = [c for c in ct_options if c.lower().startswith("text/html")]
            ct_filter = st.multiselect("Content Type", ct_options, default=default) or None
        pt_filter = None
        if full_b["page_type"].notna().any() or full_a["page_type"].notna().any():
            pt_options = sorted(set(label(full_b["page_type"])) | set(label(full_a["page_type"])))
            pt_filter = st.multiselect("Typ strony", pt_options, default=[], help="Puste = wszystkie") or None
        else:
            st.caption("ℹ️ Brak kolumny `page_type` – dodaj Custom Extraction w Screaming Frogu (instrukcja w README).")
        search = st.text_input("🔎 Fragment adresu URL", placeholder="np. /blog/").strip()

    return dict(full_b=full_b, full_a=full_a, info_b=info_b, info_a=info_a, names=names,
                key_b=key_b, key_a=key_a, ct=ct_filter, pt=pt_filter, search=search)


def render_welcome() -> None:
    if find_local_pairs():
        st.info("⬅️ Wgraj dwa pliki CSV (PRZED i PO) w panelu bocznym albo wybierz pliki z folderu aplikacji.")
    else:
        st.info("⬅️ Wgraj dwa pliki CSV (PRZED i PO) w panelu bocznym.")
    st.markdown("""
**Czego potrzebujesz:** dwóch eksportów Screaming Frog *Internal → All* (CSV) – sprzed deployu i po nim.

**Co dostaniesz:**
- 🟢🟡🔴 automatyczną ocenę deployu z listą rzeczy do sprawdzenia,
- przepływ URL-i PRZED → PO (co się zepsuło, co zniknęło, co doszło),
- listę przekierowań 301 z **automatycznie podpowiedzianymi** adresami docelowymi,
- analizę stron-sierot, zmian tagów i treści,
- raport HTML dla zarządu i Excel dla zespołu.

**Typ strony:** jeśli crawl ma kolumnę `page_type` (Custom Extraction `//html/@data-page-type`),
wszystkie analizy dostaną podział na typy stron.
""")


def main() -> None:
    st.set_page_config(page_title="Deploy Check SEO", page_icon="🔍", layout="wide")
    st.title("🔍 Deploy Check SEO")

    ctx = sidebar_and_data()
    if ctx is None:
        st.caption("Porównanie crawli Screaming Frog przed i po wdrożeniu.")
        render_welcome()
        return

    info_b, info_a = ctx["info_b"], ctx["info_a"]
    st.caption(f"**{info_a['domain'] or info_b['domain']}** · crawl PRZED: {info_b['crawl_date'] or ctx['names'][0]}"
               f" · crawl PO: {info_a['crawl_date'] or ctx['names'][1]}")
    for info, nm in ((info_b, ctx["names"][0]), (info_a, ctx["names"][1])):
        if info["heavy_columns"]:
            st.info(f"ℹ️ {nm}: pominięto ciężkie kolumny {', '.join(info['heavy_columns'])}. "
                    "Na przyszłość wystarczy Custom Extraction w Screaming Frogu.")
    for w in crawl_config_warnings(ctx["full_b"], ctx["full_a"]):
        st.warning("⚠️ " + w)

    przed = apply_filters(ctx["full_b"], ctx["ct"], ctx["pt"], ctx["search"])
    po = apply_filters(ctx["full_a"], ctx["ct"], ctx["pt"], ctx["search"])
    full_a = ctx["full_a"]
    candidates = full_a[is_html(full_a) & is_indexable(full_a)][["Address", "page_type", "Title 1", "Inlinks"]]
    filters_desc = (f"Content Type: {'wszystkie' if ctx['ct'] is None else ', '.join(ctx['ct'])}; "
                    f"typ strony: {'wszystkie' if ctx['pt'] is None else ', '.join(ctx['pt'])}; "
                    f"fraza w URL: {ctx['search'] or '—'}")
    signature = hashlib.md5(f"{ctx['key_b']}|{ctx['key_a']}|{ctx['ct']}|{ctx['pt']}|{ctx['search']}".encode()).hexdigest()

    with st.spinner("Porównuję crawle…"):
        b = get_bundle(signature, przed, po, candidates)
    k = b["kpi"]

    # --- Pasek KPI ---
    c = st.columns(6)
    c[0].metric("Wszystkie adresy", fmt(k["total_a"]), dlt(k["total_b"], k["total_a"]), help=f"PRZED: {fmt(k['total_b'])}")
    c[1].metric("Strony wspólne", fmt(k["common"]), f"{pct(k['common'], k['total_b']):.1f}% adresów PRZED",
                delta_color="off")
    c[2].metric("Usunięte URL-e", fmt(k["removed"]),
                f"{pct(k['removed'], k['total_b']):.1f}% adresów PRZED" if k["removed"] else None, delta_color="inverse")
    c[3].metric("Nowe URL-e", fmt(k["new"]), f"{pct(k['new'], k['total_b']):.1f}% względem PRZED" if k["new"] else None)
    c[4].metric("Strony indeksowalne", fmt(k["indexable_a"]), dlt(k["indexable_b"], k["indexable_a"]),
                help=f"Indexable + kod 200. PRZED: {fmt(k['indexable_b'])}")
    c[5].metric("Błędy 4xx / 5xx", fmt(k["errors_a"]), dlt(k["errors_b"], k["errors_a"]), delta_color="inverse",
                help=f"PRZED: {fmt(k['errors_b'])}")

    # --- Ocena deployu ---
    level, vname, vtext = verdict(b["issues"])
    {"red": st.error, "yellow": st.warning, "green": st.success}[level](f"**Ocena deployu: {vname}** – {vtext}")

    figs = build_figures(b)
    tabs = st.tabs(["📊 Przegląd", "🚨 Krytyczne SEO", "🗑️ Usunięte i nowe", "🔀 Przekierowania 301",
                    "🕸️ Sieroty", "✍️ On-page i treść", "📥 Raporty"])

    # ---------------------------------------------------------------- Przegląd
    with tabs[0]:
        st.subheader("Ocena deployu – szczegóły")
        it = issues_table(b["issues"])
        if len(it):
            show_table(it)
        else:
            st.success("Nie wykryto żadnych zmian wymagających uwagi.")
        st.caption("Progi oceny można zmienić na początku pliku app.py (sekcja KONFIGURACJA).")

        st.subheader("Przepływ URL-i PRZED → PO")
        s1, s2 = st.columns([1, 1])
        dim_opts = ["Kod HTTP", "Indeksowalność"] + (["Typ strony"] if b["has_pt"] else [])
        dim = s1.radio("Wymiar", dim_opts, horizontal=True, key="sankey_dim")
        hide = s2.toggle("Ukryj URL-e bez zmian", value=True, key="sankey_hide",
                         help="Pokazuje tylko to, co się zmieniło – stabilne strony zasłaniają resztę.")
        fig = fig_sankey(b["przed"], b["po"], dim, hide)
        if fig is None:
            st.success("Brak zmian w tym wymiarze. ✅")
        else:
            show_chart(fig)
            st.caption("Czerwone: zniknęło lub się zepsuło · zielone: nowe · pomarańczowe: inna zmiana · szare: bez zmian.")

        show_chart(figs["new_removed"])
        show_chart(figs["status"])
        show_chart(figs["structure"])
        l, r = st.columns(2)
        with l:
            show_chart(figs["indexability"])
        with r:
            show_chart(figs["indexability_status"])
        show_chart(figs["depth"])
        m = st.columns(4)
        m[0].metric("Śr. liczba słów PRZED", fmt(k["wc_b"]))
        m[1].metric("Śr. liczba słów PO", fmt(k["wc_a"]), dlt(k["wc_b"], k["wc_a"], 1))
        m[2].metric("Śr. czas odpowiedzi PRZED", f"{fmt(k['rt_b'], 3)} s")
        m[3].metric("Śr. czas odpowiedzi PO", f"{fmt(k['rt_a'], 3)} s", dlt(k["rt_b"], k["rt_a"], 3), delta_color="inverse")

    # ---------------------------------------------------------------- Krytyczne SEO
    with tabs[1]:
        crit = b["critical"]
        st.subheader(f"Wspólne URL-e z krytyczną zmianą: {fmt(len(crit))}")
        st.caption("Zmiana co najmniej jednego z: " + ", ".join(pl(c_) for c_ in CRITICAL_COLUMNS) + ".")
        quick = {
            "Wszystkie zmiany": lambda d: pd.Series(True, index=d.index),
            "200 → 404": lambda d: (d["_sc_b"] == 200) & (d["_sc_a"] == 404),
            "200 → 4xx / 5xx": lambda d: (d["_sc_b"] == 200) & d["_sc_a"].between(400, 599),
            "200 → 3xx (nowe przekierowania)": lambda d: (d["_sc_b"] == 200) & d["_sc_a"].between(300, 399),
            "Indexable → Non-Indexable": lambda d: (d["_idx_b"] == "indexable") & (d["_idx_a"] == "non-indexable"),
            "Non-Indexable → Indexable": lambda d: (d["_idx_b"] == "non-indexable") & (d["_idx_a"] == "indexable"),
        }
        f1, f2 = st.columns([1, 2])
        q = f1.selectbox("Szybki filtr", list(quick))
        params = f2.multiselect("Tylko zmiany parametru", [pl(c_) for c_ in CRITICAL_COLUMNS], help="Puste = dowolny")
        view = crit.loc[quick[q](crit).fillna(False)] if len(crit) else crit
        if params and len(view):
            sel = [c_ for c_ in CRITICAL_COLUMNS if pl(c_) in params]
            view = view.loc[np.logical_or.reduce([view[f"_chg_{c_}"].to_numpy(bool) for c_ in sel])]
            shown = sel
        else:
            shown = [c_ for c_ in CRITICAL_COLUMNS if len(view) and view[f"_chg_{c_}"].any()]
        cols = [pl("Address")] + ([pl("page_type")] if b["has_pt"] else []) + ["Zmienione parametry"]
        for c_ in shown:
            cols += [pl(c_) + SUF_B, pl(c_) + SUF_A]
        cols.append(pl("Inlinks") + SUF_B)
        st.markdown(f"**W widoku: {fmt(len(view))}**")
        if len(view):
            show_table(view[cols], height=520)
        else:
            st.success("Brak URL-i spełniających kryteria. ✅")

    # ---------------------------------------------------------------- Usunięte i nowe
    with tabs[2]:
        l, r = st.columns(2)
        with l:
            st.subheader(f"🗑️ Usunięte: {fmt(len(b['removed']))}")
            st.caption("Były PRZED, nie ma ich PO. Najpierw strony z największą liczbą linków.")
            if len(b["removed"]):
                show_table(b["removed"], 560)
            else:
                st.success("Nic nie zniknęło. ✅")
        with r:
            st.subheader(f"🆕 Nowe: {fmt(len(b['new']))}")
            st.caption("Nie było ich PRZED, są PO. Kolumna „Sierota” = brak linków wewnętrznych.")
            if len(b["new"]):
                show_table(b["new"], 560)
            else:
                st.info("Brak nowych adresów.")

    # ---------------------------------------------------------------- Przekierowania 301
    with tabs[3]:
        red = b["redirects"]
        st.subheader(f"🔀 Mapa przekierowań 301: {fmt(len(red))} pozycji")
        st.caption(
            "Usunięte strony HTML (kod 200 PRZED) i nowe błędy 404. Aplikacja proponuje cel na podstawie podobieństwa "
            f"adresu i tytułu. Propozycje z pewnością ≥ {PROG_AUTO_301 * 100:.0f}% są od razu wpisane jako cel – "
            "edytuj kolumnę **Docelowy URL 301** bezpośrednio w tabeli, a zmiany trafią do eksportu.")
        if len(red):
            edited = st.data_editor(
                redirects_for_export(red), key=f"editor_301_{signature}", hide_index=True, **STRETCH, height=520,
                disabled=[c_ for c_ in red.columns if c_ != "Docelowy_URL_301"],
                column_config={
                    "Stary_URL": st.column_config.LinkColumn("Stary URL"),
                    "Powod": "Powód", "Dawny_Title": "Dawny title", "Typ_strony": "Typ strony",
                    "Inlinks_PRZED": st.column_config.NumberColumn("Linki PRZED", format="%d"),
                    "Proponowany_URL": st.column_config.LinkColumn("Propozycja"),
                    "Pewnosc_proc": st.column_config.ProgressColumn("Pewność", min_value=0, max_value=100, format="%d%%"),
                    "Metoda_propozycji": "Metoda",
                    "Docelowy_URL_301": st.column_config.TextColumn("Docelowy URL 301 ✏️"),
                })
            st.session_state["redirects_edited"] = (signature, edited)
            filled = (edited["Docelowy_URL_301"].fillna("").astype(str).str.strip() != "").sum()
            st.caption(f"Uzupełnione cele: {filled} z {len(edited)}.")
            download("⬇️ Pobierz mapę 301 (.xlsx)", lambda: build_redirects_excel(edited),
                     f"mapowanie_301_{datetime.now():%Y%m%d}.xlsx", XLSX, "dl_301_tab")
        else:
            st.success("Nie ma czego przekierowywać. ✅")

    # ---------------------------------------------------------------- Sieroty
    with tabs[4]:
        st.subheader("🕸️ Strony-sieroty")
        st.caption("Indeksowalne strony HTML, do których nie prowadzi żaden link wewnętrzny – crawler znalazł je "
                   "np. tylko w sitemapie. Użytkownicy i Google trudno do nich trafiają.")
        m = st.columns(4)
        m[0].metric("Sieroty PO", fmt(k["orphans_a"]), dlt(k["orphans_b"], k["orphans_a"]), delta_color="inverse",
                    help=f"PRZED: {fmt(k['orphans_b'])}")
        m[1].metric("Utraciły linki po deployu", fmt(k["orphans_lost_links"]))
        m[2].metric("Nowe strony bez linków", fmt(k["orphans_new_pages"]))
        m[3].metric("Przestały być sierotami", fmt(k["orphans_fixed"]))
        show_chart(fig_orphans_by_type(b))
        if len(b["orphans"]):
            statuses = st.multiselect("Status", ["Utraciła linki po deployu", "Nowa strona bez linków", "Sierota także PRZED"],
                                      default=["Utraciła linki po deployu", "Nowa strona bez linków"])
            show_table(b["orphans"][b["orphans"]["Status sieroty"].isin(statuses)], 480)
        else:
            st.success("Brak stron-sierot. ✅")

    # ---------------------------------------------------------------- On-page i treść
    with tabs[5]:
        onpage = b["onpage"]
        st.subheader(f"Zmiany tagów: {fmt(len(onpage))}")
        g1, g2 = st.columns(2)
        tag = g1.selectbox("Tag", ["Wszystkie"] + [pl(c_) for c_ in ONPAGE_COLUMNS])
        types = g2.multiselect("Typ zmiany", ["Zmieniono", "Dodano", "Usunięto"], default=["Zmieniono", "Dodano", "Usunięto"])
        view = onpage if tag == "Wszystkie" else onpage[onpage["Tag"] == tag]
        view = view[view["Typ zmiany"].isin(types)] if types else view
        if len(view):
            show_table(view, 420)
        else:
            st.success("Brak zmian. ✅")

        st.divider()
        st.subheader("📝 Objętość treści")
        thr = st.slider("Próg zmiany liczby słów (±%)", 5, 100, PROG_WORD_COUNT_DOMYSLNY, 5, key="wc_thr")
        wc = wordcount_changes(b["wordcount"], thr)
        st.markdown(f"**Strony ze zmianą > ±{thr}%: {fmt(len(wc))}** (z {fmt(len(b['wordcount']))} wspólnych)")
        if len(wc):
            show_table(wc, 360)
        if len(b["wordcount"]):
            show_chart(fig_wordcount_scatter(b["wordcount"], thr))

    # ---------------------------------------------------------------- Raporty
    with tabs[6]:
        thr = st.session_state.get("wc_thr", PROG_WORD_COUNT_DOMYSLNY)
        wc = wordcount_changes(b["wordcount"], thr)
        saved = st.session_state.get("redirects_edited")
        redirects = saved[1] if saved and saved[0] == signature else b["redirects"]
        meta = {"domain": info_a["domain"] or info_b["domain"], "date_b": info_b["crawl_date"],
                "date_a": info_a["crawl_date"], "filters": filters_desc}
        stamp = datetime.now().strftime("%Y%m%d")
        st.subheader("📥 Raporty")
        st.caption(f"Obejmują bieżący zakres filtrów: {filters_desc}.")
        r1, r2, r3 = st.columns(3)
        with r1:
            st.markdown("#### 👔 Dla zarządu")
            st.caption("Jedna strona HTML: ocena deployu, kluczowe liczby, co wymaga uwagi, 2 wykresy, top 10 stron. "
                       "Gotowa do wysłania mailem.")
            download("⬇️ Raport dla zarządu (.html)", lambda: build_management_html(b, figs, meta),
                     f"raport_deploy_{stamp}.html", "text/html", "dl_mgmt")
        with r2:
            st.markdown("#### 🧑‍💻 Dla zespołu SEO")
            st.caption("Excel z 9 arkuszami: KPI, ocena, krytyczne zmiany, usunięte, nowe, 301, sieroty, on-page, treść.")
            download("⬇️ Pełny audyt (.xlsx)", lambda: build_team_excel(b, wc, redirects),
                     f"audyt_deploy_{stamp}.xlsx", XLSX, "dl_team")
        with r3:
            st.markdown("#### 🛠️ Dla deweloperów")
            st.caption("Mapa przekierowań 301 z propozycjami i Twoimi poprawkami z zakładki „Przekierowania 301”.")
            download("⬇️ Mapa 301 (.xlsx)", lambda: build_redirects_excel(redirects),
                     f"mapowanie_301_{stamp}.xlsx", XLSX, "dl_301")


if __name__ == "__main__":
    main()
