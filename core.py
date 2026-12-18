"""Jádro appky pro sjednocení filtračních parametrů v Shoptet exportu.

Žádná logika tu není napevno pro konkrétního dodavatele: seskupení je jen návrh,
o všem rozhoduje uživatel a výsledek se ukládá do profilu (JSON).
"""
from __future__ import annotations

import io
import json
import re
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation

import pandas as pd

PREFIX = "filteringProperty:"
NBSP = "\u00a0"

# --------------------------------------------------------------------------
# Jednotky: jednotka -> (rodina, faktor k základní jednotce rodiny)
# --------------------------------------------------------------------------
_UNITS: dict[str, tuple[str, Decimal]] = {}


def _add(family: str, items: dict[str, str]) -> None:
    for u, f in items.items():
        _UNITS[u] = (family, Decimal(f))


_add("délka", {"mm": "1", "cm": "10", "m": "1000", "km": "1000000"})
_add("hmotnost", {"mg": "0.001", "g": "1", "kg": "1000", "t": "1000000"})
_add("čas", {"s": "1", "sek": "1", "min": "60", "min.": "60", "h": "3600", "hod": "3600"})
_add("výkon", {"W": "1", "kW": "1000", "MW": "1000000"})
_add("objem", {"ml": "1", "cm³": "1", "cm3": "1", "l": "1000", "L": "1000", "m³": "1000000", "m3": "1000000"})
_add("energie", {"Wh": "1", "kWh": "1000", "J": "1", "kJ": "1000"})
_add("napětí", {"mV": "0.001", "V": "1", "kV": "1000"})
_add("proud", {"mA": "0.001", "A": "1"})
_add("kapacita", {"mAh": "0.001", "Ah": "1"})
_add("tlak", {"Pa": "0.00001", "kPa": "0.01", "MPa": "10", "bar": "1"})
_add("frekvence", {"Hz": "1", "kHz": "1000"})

_UNITS_LOWER = {k.lower(): k for k in _UNITS if k.lower() not in {"mw", "l"}}


def canon_unit(u: str) -> str | None:
    """Vrátí kanonický zápis známé jednotky nebo None."""
    u = (u or "").replace(NBSP, " ").strip()
    if not u:
        return None
    if u in _UNITS:
        return u
    return _UNITS_LOWER.get(u.lower())


def unit_family(u: str | None) -> str | None:
    return _UNITS[u][0] if u in _UNITS else None


def unit_factor(src: str, dst: str) -> Decimal | None:
    """Číslo, kterým se vynásobí hodnota ve `src`, aby byla v `dst`."""
    if src == dst:
        return Decimal(1)
    if src in _UNITS and dst in _UNITS and _UNITS[src][0] == _UNITS[dst][0]:
        return _UNITS[src][1] / _UNITS[dst][1]
    return None


def known_units() -> list[str]:
    return sorted(_UNITS, key=lambda x: (unit_family(x), _UNITS[x][1]))


# --------------------------------------------------------------------------
# Načítání
# --------------------------------------------------------------------------
_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def _col_index(ref: str) -> int:
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


def load_xlsx_stream(fileobj) -> pd.DataFrame:
    """Úsporné načtení xlsx: čte XML po částech a drží v paměti jen neprázdné buňky.

    Běžné knihovny (openpyxl, calamine) si celý list rozbalí do paměti, což u exportu
    s tisíci sloupci znamená stovky MB až GB RAM. Funguje se standardní knihovnou;
    pokud je k dispozici lxml, je rychlejší.
    """
    import zipfile

    try:
        from lxml import etree as ET  # rychlejší

        fast = True
    except ImportError:
        import xml.etree.ElementTree as ET

        fast = False

    with zipfile.ZipFile(fileobj) as z:
        names = z.namelist()
        sheet_path = None
        try:
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            rid = wb.find(f"{_NS}sheets")[0].get(
                "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            )
            rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            for r in rels.iter(f"{_REL}Relationship"):
                if r.get("Id") == rid:
                    t = r.get("Target")
                    sheet_path = t.lstrip("/") if t.startswith("/") else "xl/" + t
        except Exception:
            pass
        if sheet_path not in names:
            sheet_path = next(n for n in sorted(names) if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))

        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            with z.open("xl/sharedStrings.xml") as f:
                for _, el in ET.iterparse(f, events=("end",)):
                    if el.tag == f"{_NS}si":
                        # přímé <t> a <r>/<t>; text z <rPh> (fonetika) se nebere
                        parts = [t.text or "" for t in el.findall(f"{_NS}t")]
                        parts += [t.text or "" for t in el.findall(f"{_NS}r/{_NS}t")]
                        shared.append("".join(parts))
                        el.clear()

        rows: list[dict[int, str]] = []
        sheet_data = None
        with z.open(sheet_path) as f:
            for ev, el in ET.iterparse(f, events=("start", "end")):
                if ev == "start":
                    if el.tag == f"{_NS}sheetData":
                        sheet_data = el
                    continue
                if el.tag != f"{_NS}row":
                    continue
                d: dict[int, str] = {}
                for c in el.findall(f"{_NS}c"):
                    t = c.get("t")
                    if t == "inlineStr":
                        val = "".join(x.text or "" for x in c.iter(f"{_NS}t"))
                    else:
                        v = c.find(f"{_NS}v")
                        if v is None or v.text is None:
                            continue
                        val = shared[int(v.text)] if t == "s" else v.text
                    if val != "":
                        d[_col_index(c.get("r"))] = val
                rows.append(d)
                el.clear()
                if sheet_data is not None:
                    if fast:
                        while el.getprevious() is not None:
                            del sheet_data[0]
                    else:
                        sheet_data.clear()

    if not rows:
        return pd.DataFrame()
    import numpy as np

    header_row = rows[0]
    ncol = max(max(r) for r in rows if r) + 1
    header = [header_row.get(j, f"sloupec_{j + 1}") for j in range(ncol)]
    body = rows[1:]
    del rows
    arr = np.full((len(body), ncol), "", dtype=object)  # jeden blok, prázdné buňky sdílejí jeden objekt
    for i, r in enumerate(body):
        for j, v in r.items():
            arr[i, j] = v
    del body
    return pd.DataFrame(arr, columns=header, copy=False)


def load_table(data, filename: str) -> pd.DataFrame:
    """Načte xlsx (úsporně po částech) nebo csv. Vše jako text, bez NaN.

    `data` jsou bajty nebo soubor (např. UploadedFile ze Streamlitu).
    """
    name = filename.lower()
    if name.endswith((".xlsx", ".xlsm")):
        src = io.BytesIO(data) if isinstance(data, (bytes, bytearray)) else data
        try:
            df = load_xlsx_stream(src)
        except Exception as e:
            size = getattr(src, "size", None) or (len(src.getbuffer()) if hasattr(src, "getbuffer") else 0)
            if size > 30_000_000:
                raise ValueError(f"Soubor se nepodařilo načíst úsporným způsobem ({type(e).__name__}: {e}).") from e
            if hasattr(src, "seek"):
                src.seek(0)
            df = pd.read_excel(src, engine="calamine", dtype=str, na_filter=False)
    elif name.endswith(".xls"):
        df = pd.read_excel(io.BytesIO(data) if isinstance(data, (bytes, bytearray)) else data, engine="calamine", dtype=str, na_filter=False)
    else:
        raw = bytes(data) if isinstance(data, (bytes, bytearray)) else data.read()
        text = None
        for enc in ("utf-8-sig", "cp1250"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("CSV se nepodařilo přečíst (zkoušeno UTF-8 a Windows-1250).")
        first = text.split("\n", 1)[0]
        sep = max([";", ",", "\t"], key=first.count)
        df = pd.read_csv(io.StringIO(text), sep=sep, dtype=str, keep_default_na=False)
    df = df.fillna("")
    df.columns = [str(c) for c in df.columns]
    return df


def param_columns(df: pd.DataFrame) -> list[str]:
    return [c for c in df.columns if c.startswith(PREFIX)]


def short(col: str) -> str:
    return col[len(PREFIX):] if col.startswith(PREFIX) else col


# --------------------------------------------------------------------------
# Parsování hodnot
# --------------------------------------------------------------------------
_NUM = re.compile(r"^\s*([-+]?\d+(?:[ \u00a0]\d{3})*(?:[.,]\d+)?)\s*(.*?)\s*$", re.S)


@dataclass
class Part:
    raw: str
    number: Decimal | None = None
    unit_raw: str = ""
    unit: str | None = None  # kanonická známá jednotka

    @property
    def numeric(self) -> bool:
        return self.number is not None


def parse_cell(value: str) -> list[Part]:
    """Rozdělí buňku podle ';' (Shoptet takto ukládá víc hodnot) a rozparsuje čísla."""
    parts: list[Part] = []
    for raw in str(value).split(";"):
        raw = raw.strip()
        if not raw:
            continue
        m = _NUM.match(raw)
        if m:
            num_txt = m.group(1).replace(NBSP, "").replace(" ", "").replace(",", ".")
            try:
                num = Decimal(num_txt)
            except InvalidOperation:
                parts.append(Part(raw))
                continue
            unit_raw = m.group(2)
            parts.append(Part(raw, num, unit_raw, canon_unit(unit_raw)))
        else:
            parts.append(Part(raw))
    return parts


def fmt_number(d: Decimal, decimal: str = "comma") -> str:
    s = format(d.normalize(), "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    if s in ("-0", ""):
        s = "0"
    return s.replace(".", ",") if decimal == "comma" else s


_DEC_DOT = re.compile(r"(?<![\d.,])(\d+)\.(\d+)(?![\d.,])")
_DEC_COMMA = re.compile(r"(?<![\d.,])(\d+),(\d+)(?![\d.,])")


def fix_decimal(text: str, mode: str) -> str:
    """mode: 'comma' (tečka→čárka), 'dot' (čárka→tečka), 'keep'."""
    if not text or mode == "keep":
        return text
    if mode == "comma":
        return _DEC_DOT.sub(r"\1,\2", text)
    return _DEC_COMMA.sub(r"\1.\2", text)


# --------------------------------------------------------------------------
# Statistika sloupců
# --------------------------------------------------------------------------
def column_stats(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    rows = []
    for c in cols:
        s = df[c].astype(str).str.strip()
        s = s[s != ""]
        units: dict[str, int] = {}
        numeric = 0
        decimals = {"comma": 0, "dot": 0}
        for v in s.head(3000):
            for p in parse_cell(v):
                if p.numeric:
                    numeric += 1
                    if p.unit:
                        units[p.unit] = units.get(p.unit, 0) + 1
                    num_txt = p.raw[: len(p.raw) - len(p.unit_raw)] if p.unit_raw else p.raw
                    if "," in num_txt:
                        decimals["comma"] += 1
                    if "." in num_txt:
                        decimals["dot"] += 1
        main = max(units, key=units.get) if units else unit_from_name(c)
        rows.append(
            {
                "sloupec": c,
                "název": short(c),
                "vyplněno": int(len(s)),
                "jednotka": main,
                "více_jednotek": len(units) > 1,
                "čárka": decimals["comma"],
                "tečka": decimals["dot"],
                "číselné": numeric,
            }
        )
    return pd.DataFrame(rows)


# --------------------------------------------------------------------------
# Návrh seskupení (jen návrh, rozhoduje uživatel)
# --------------------------------------------------------------------------
DEFAULT_SYNONYMS = {"vaha": "hmotnost", "hmotnosti": "hmotnost"}


def _strip_accents(s: str) -> str:
    s = unicodedata.normalize("NFKD", s)
    return "".join(ch for ch in s if not unicodedata.combining(ch))


_BRACKET = re.compile(r"[(\[]([^)\]]*)[)\]]")


def _unit_like(inner: str) -> bool:
    inner = inner.strip()
    if not inner:
        return True
    low = _strip_accents(inner.lower()).strip(". ")
    # (Max) / (Min), (45°), (4,0 Ah) jsou upřesnění, ne jednotka
    if low in {"max", "min"} or re.search(r"[\d°]", inner):
        return False
    if canon_unit(inner):
        return True
    toks = re.split(r"[^\w]+", _strip_accents(inner.lower()))
    toks = [t for t in toks if t]
    return len(toks) <= 3 and all(len(t) <= 4 for t in toks)


_NOT_TRAILING = {"min", "max", "t", "s", "h", "a"}


def unit_from_name(col: str) -> str:
    """Jednotka z názvu sloupce: „Hmotnost (kg)“, „váha [kg]“, „Hmotnost g“."""
    name = short(col)
    for m in reversed(list(_BRACKET.finditer(name))):
        u = canon_unit(m.group(1).strip())
        if u:
            return u
    toks = [t for t in re.split(r"[\s,;/]+", _BRACKET.sub(" ", name).strip()) if t]
    if len(toks) >= 2 and toks[-1].lower() not in _NOT_TRAILING:
        return canon_unit(toks[-1]) or ""
    return ""


def name_key(col: str, synonyms: dict[str, str] | None = None) -> str:
    syn = DEFAULT_SYNONYMS | (synonyms or {})
    name = short(col)
    name = _BRACKET.sub(lambda m: " " if _unit_like(m.group(1)) else f" {m.group(1)} ", name)
    name = name.lower().replace("ø", " prumer ").replace("⌀", " prumer ")
    name = _strip_accents(name)
    toks = [t for t in re.split(r"[^a-z0-9]+", name) if t]
    if len(toks) >= 2 and toks[-1] not in _NOT_TRAILING and canon_unit(toks[-1]):
        toks = toks[:-1]  # koncová jednotka („Hmotnost kg“)
    toks = [syn.get(t, t) for t in toks]
    return " ".join(sorted(toks))


def similar_keys(a: str, b: str) -> bool:
    from rapidfuzz import fuzz

    if a == b:
        return True
    ta, tb = a.split(), b.split()
    if not ta or len(ta) != len(tb) or fuzz.ratio(a, b) < 88:
        return False
    da = {t for t in ta if any(ch.isdigit() for ch in t)}
    db = {t for t in tb if any(ch.isdigit() for ch in t)}
    return da == db and all(fuzz.ratio(x, y) >= 82 for x, y in zip(ta, tb))


def match_to_masters(masters: list[str], candidates: list[str], synonyms: dict[str, str] | None = None) -> dict[str, list[str]]:
    """Ke každému hlavnímu sloupci najde podobné kandidáty (jen návrh)."""
    mk = {m: name_key(m, synonyms) for m in masters}
    res: dict[str, list[str]] = {m: [] for m in masters}
    for c in candidates:
        kc = name_key(c, synonyms)
        for m, k in mk.items():
            if c != m and similar_keys(k, kc):
                res[m].append(c)
                break
    return res


def suggest_groups(cols: list[str], synonyms: dict[str, str] | None = None, threshold: int = 88) -> list[list[str]]:
    """Seskupí sloupce s (téměř) stejným názvem. Vrací jen skupiny o 2+ sloupcích."""
    from rapidfuzz import fuzz

    keys = {c: name_key(c, synonyms) for c in cols}
    parent = {c: c for c in cols}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    by_key: dict[str, list[str]] = {}
    for c, k in keys.items():
        by_key.setdefault(k, []).append(c)
    for members in by_key.values():
        for m in members[1:]:
            union(members[0], m)

    # překlepy / drobné varianty: stejný počet slov a každé slovo podobné
    uniq = list(by_key)
    toks = {k: k.split() for k in uniq}
    from rapidfuzz import process

    if len(uniq) > 1:
        scores = process.cdist(uniq, uniq, scorer=fuzz.ratio, score_cutoff=threshold, workers=-1)
        n = len(uniq)
        for i in range(n):
            for j in range(i + 1, n):
                if scores[i][j] and len(toks[uniq[i]]) == len(toks[uniq[j]]):
                    di = {t for t in toks[uniq[i]] if any(ch.isdigit() for ch in t)}
                    dj = {t for t in toks[uniq[j]] if any(ch.isdigit() for ch in t)}
                    if di == dj and all(fuzz.ratio(a, b) >= 82 for a, b in zip(toks[uniq[i]], toks[uniq[j]])):
                        union(by_key[uniq[i]][0], by_key[uniq[j]][0])

    groups: dict[str, list[str]] = {}
    for c in cols:
        groups.setdefault(find(c), []).append(c)
    return [g for g in groups.values() if len(g) > 1]


# --------------------------------------------------------------------------
# Profil
# --------------------------------------------------------------------------
def empty_profile() -> dict:
    return {
        "version": 1,
        "synonyms": {},
        "groups": [],  # viz níže
        "decimal": {"default": "keep", "columns": {}},
        "ignored_columns": [],
        "conflict_rule": "target",  # target | source
        "clear_sources": True,
    }


def new_group(target: str, sources: list[dict] | None = None, locked: bool = True) -> dict:
    return {
        "target": target,
        "locked": locked,
        "target_unit": "",  # '' = neměnit / bez jednotky
        "sources": sources or [],  # [{"col": str, "unit": str, "factor": str|None}]
    }


def validate_profile(profile: dict) -> list[str]:
    """Zámek hlavního parametru: hlavní sloupec nesmí být zdrojem jinde."""
    errs = []
    targets = {g["target"]: g for g in profile["groups"] if g.get("locked", True)}
    seen_target = set()
    for g in profile["groups"]:
        if g["target"] in seen_target:
            errs.append(f"Sloupec „{short(g['target'])}“ je hlavní ve dvou skupinách.")
        seen_target.add(g["target"])
        for s in g["sources"]:
            if s["col"] == g["target"]:
                errs.append(f"Sloupec „{short(s['col'])}“ je zároveň hlavní i zdrojový.")
            if s["col"] in targets and targets[s["col"]] is not g:
                errs.append(
                    f"Sloupec „{short(s['col'])}“ je uzamčený jako hlavní, nelze ho přepsat do „{short(g['target'])}“."
                )
    return errs


def load_profile(data: bytes | str) -> dict:
    p = json.loads(data)
    base = empty_profile()
    base.update(p)
    return base


def dump_profile(profile: dict) -> str:
    return json.dumps(profile, ensure_ascii=False, indent=2)


def diff_columns(profile: dict, cols: list[str]) -> dict:
    """Co je v souboru nové oproti profilu a co z profilu v souboru chybí."""
    known = set()
    for g in profile["groups"]:
        known.add(g["target"])
        known.update(s["col"] for s in g["sources"])
    known.update(profile.get("ignored_columns", []))
    colset = set(cols)
    return {
        "nove": [c for c in cols if c not in known],
        "chybi": sorted(k for k in known if k not in colset),
    }


# --------------------------------------------------------------------------
# Aplikace profilu
# --------------------------------------------------------------------------
@dataclass
class Report:
    copied: int = 0
    converted: int = 0
    unconverted: list = field(default_factory=list)  # (kód, zdroj, hodnota, důvod)
    conflicts: list = field(default_factory=list)  # (kód, cíl, hodnota cíle, zdroj, hodnota zdroje)
    decimal_changes: int = 0
    changed_rows: int = 0
    cleared_sources: list = field(default_factory=list)
    dropped_empty: list = field(default_factory=list)


def convert_value(value: str, src_unit: str, dst_unit: str, factor: str | None, decimal: str) -> tuple[str, bool, str]:
    """Převede hodnotu do jednotky cíle. Vrací (text, převedeno?, důvod_nepřevodu)."""
    parts = parse_cell(value)
    if not parts:
        return "", False, ""
    if len(parts) > 1:
        # více hodnot v jedné buňce (nebo ';' místo ',') – automaticky nepřepočítávat
        return str(value).strip(), False, "více hodnot v buňce, zkontrolovat ručně"
    out, converted, problem = [], False, ""
    for p in parts:
        if not p.numeric:
            out.append(p.raw)
            continue
        unit = p.unit or (canon_unit(src_unit) if not p.unit_raw else None)
        if p.unit_raw and not p.unit:
            # neznámá jednotka / text za číslem (např. „- 13 mm“, „1/4"“) – nechat jak je
            out.append(p.raw)
            problem = f"neznámá jednotka „{p.unit_raw}“"
            continue
        if not dst_unit:
            out.append(p.raw)
            continue
        fac = None
        if factor not in (None, ""):
            try:
                fac = Decimal(str(factor).replace(",", "."))
            except InvalidOperation:
                fac = None
        if unit and canon_unit(dst_unit):
            f = unit_factor(unit, canon_unit(dst_unit))
            if f is None:
                out.append(p.raw)
                problem = f"jednotku {unit} nelze převést na {dst_unit}"
                continue
            fac = f if (fac is None or p.unit_raw) else fac
        elif fac is None:
            fac = Decimal(1)
        val = p.number * fac
        if fac != 1:
            converted = True
        out.append(f"{fmt_number(val, decimal)} {dst_unit}".strip())
    return "; ".join(out) if len(out) > 1 else out[0], converted, problem


def apply_profile(df: pd.DataFrame, profile: dict) -> tuple[pd.DataFrame, Report]:
    """Provede sloučení, převod jednotek a úpravu oddělovačů. Původní df se nemění."""
    errs = validate_profile(profile)
    if errs:
        raise ValueError("; ".join(errs))
    rep = Report()
    out = df.copy(deep=False)  # sloupce, které měníme, si kopírujeme zvlášť
    code = out["code"] if "code" in out.columns else pd.Series(range(len(out)), index=out.index)
    dec_default = profile["decimal"].get("default", "keep")
    dec_cols = profile["decimal"].get("columns", {})
    changed = pd.Series(False, index=out.index)
    cleared_cols: list[str] = []

    for g in profile["groups"]:
        tgt = g["target"]
        if tgt not in out.columns:
            continue
        out[tgt] = out[tgt].copy()
        tgt_unit = g.get("target_unit", "")
        dec = dec_cols.get(tgt, dec_default)
        dec_out = dec if dec != "keep" else "comma"
        for s in g["sources"]:
            col = s["col"]
            if col not in out.columns:
                continue
            src_vals = out[col]
            mask_src = src_vals.str.strip() != ""
            tgt_empty = out[tgt].str.strip() == ""
            for idx in out.index[mask_src]:
                v = src_vals.at[idx]
                new, conv, problem = convert_value(v, s.get("unit", ""), tgt_unit, s.get("factor"), dec_out)
                if problem:
                    rep.unconverted.append((code.at[idx], short(col), v, problem))
                if tgt_empty.at[idx]:
                    out.at[idx, tgt] = new
                    tgt_empty.at[idx] = False
                    rep.copied += 1
                    rep.converted += int(conv)
                    changed.at[idx] = True
                else:
                    cur = out.at[idx, tgt]
                    if cur.strip() != new.strip():
                        rep.conflicts.append((code.at[idx], short(tgt), cur, short(col), v))
                        if profile.get("conflict_rule") == "source":
                            out.at[idx, tgt] = new
                            changed.at[idx] = True
            if profile.get("clear_sources", True):
                if mask_src.any():
                    changed |= mask_src
                out[col] = ""
                cleared_cols.append(col)
                rep.cleared_sources.append(col)

    # desetinné oddělovače (po sloučení, na všech parametrových sloupcích s nastavením)
    for c in param_columns(out):
        mode = dec_cols.get(c, dec_default)
        if mode == "keep":
            continue
        before = out[c]
        nz = before.index[before != ""]
        if len(nz) == 0:
            continue
        fixed = before.loc[nz].map(lambda x: fix_decimal(x, mode))
        diff_idx = nz[(fixed != before.loc[nz]).to_numpy()]
        if len(diff_idx):
            col = before.copy()
            col.loc[diff_idx] = fixed.loc[diff_idx]
            out[c] = col
            rep.decimal_changes += len(diff_idx)
            changed.loc[diff_idx] = True

    # nbsp → mezera (Shoptet filtr pak seskupí „2,8 kg“ a „2,8 kg“ dohromady)
    for c in param_columns(out):
        has = out[c].str.contains(NBSP, regex=False)
        if has.any():
            fixed = out[c].str.replace(NBSP, " ", regex=False)
            changed |= has
            out[c] = fixed

    rep.changed_rows = int(changed.sum())
    out.attrs["changed_mask"] = changed
    out.attrs["cleared_cols"] = cleared_cols
    return out, rep


def build_export(
    result: pd.DataFrame,
    profile: dict,
    only_changed: bool = True,
    drop_empty: bool = True,
    keep_cleared: bool = True,
) -> tuple[pd.DataFrame, dict]:
    """Připraví tabulku k importu do Shoptetu.

    keep_cleared: sloupce, které se sloučily, zůstanou v souboru PRÁZDNÉ, aby je import
    z produktů opravdu vyčistil. Úplně prázdné sloupce se vyhodí.
    """
    cleared = set(result.attrs.get("cleared_cols", []))
    changed = result.attrs.get("changed_mask")
    base = [c for c in result.columns if not c.startswith(PREFIX)]
    params = param_columns(result)
    keep = list(base)
    empty_cols, kept_cleared = [], []
    for c in params:
        filled = (result[c].str.strip() != "").any()
        if filled:
            keep.append(c)
        elif c in cleared and keep_cleared:
            keep.append(c)
            kept_cleared.append(c)
        elif drop_empty:
            empty_cols.append(c)
        else:
            keep.append(c)
    exp = result[keep]
    if only_changed and changed is not None:
        exp = exp[changed.reindex(exp.index, fill_value=False)]
    return exp, {"empty_cols": empty_cols, "cleared_cols": kept_cleared}


def to_xlsx_bytes(df: pd.DataFrame, sheet: str = "Export produktů") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter", engine_kwargs={"options": {"constant_memory": True}}) as xw:
        df.to_excel(xw, sheet_name=sheet, index=False)
    return buf.getvalue()


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False, sep=";").encode("utf-8-sig")
