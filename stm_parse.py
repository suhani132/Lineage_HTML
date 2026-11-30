"""Parse the STM workbook into a lineage JSON model.

Layout expected (per the STM_MVP_SOURCES.xlsx convention):
  * "Overview" sheet: header row starting with "Source System", one row per object.
    Source System / Bronze Table cells may be merged (blank on continuation rows).
  * One sheet per source: repeated sections of
        "<Object Name>  (<object_id>)"
        "Total: ... | Silver: ... "            (ignored, recomputed from rows)
        "Bronze: <table>  |  Silver: <table>"  (also supports "| Gold: <table>")
        header row containing column names (#, Source Column, Bronze Column, Silver Column, etc.)
        numbered or unnumbered field rows
Columns are located flexibly by header name, preserving validated custom extra columns while
filtering out ghost/auto-generated/blank columns.
"""
import re
import sys
import json
import datetime as dt
from pathlib import Path

import openpyxl

SECTION_RE = re.compile(r"^(?P<name>.+?)\s*\((?P<id>obj_[^)]+)\)\s*$")
TABLES_RE = re.compile(r"Bronze:\s*(?P<bronze>\S+)\s*\|\s*Silver:\s*(?P<silver>\S+)(?:\s*\|\s*Gold:\s*(?P<gold>\S+))?", re.IGNORECASE)

FIELD_COLS = {
    "#": "n",
    "no": "n",
    "no.": "n",
    "num": "n",
    "number": "n",
    "source column": "src",
    "source col": "src",
    "source": "src",
    "src": "src",
    "source column name": "src",
    "source type": "srcType",
    "source datatype": "srcType",
    "source data type": "srcType",
    "src type": "srcType",
    "bronze column": "bronze",
    "bronze col": "bronze",
    "bronze": "bronze",
    "bronze column name": "bronze",
    "bronze type": "bronzeType",
    "bronze datatype": "bronzeType",
    "bronze data type": "bronzeType",
    "silver column": "silver",
    "silver col": "silver",
    "silver": "silver",
    "silver column name": "silver",
    "silver type": "silverType",
    "silver datatype": "silverType",
    "silver data type": "silverType",
    "gold column": "gold",
    "gold col": "gold",
    "gold": "gold",
    "gold column name": "gold",
    "gold type": "goldType",
    "gold datatype": "goldType",
    "gold data type": "goldType",
    "target column": "gold",
    "target type": "goldType",
    "pk": "pk",
    "primary key": "pk",
    "is pk": "pk",
    "primary key?": "pk",
    "excluded": "excluded",
    "exclude": "excluded",
    "is excluded": "excluded",
    "excluded?": "excluded",
    "trim": "trim",
    "trim?": "trim",
    "trim whitespace": "trim",
    "transformation expression": "expr",
    "transformation": "expr",
    "transform expression": "expr",
    "transform": "expr",
    "expression": "expr",
    "expr": "expr",
    "mapping expression": "expr",
    "rule": "expr",
}
FLAG_KEYS = {"pk", "excluded", "trim"}

# Valid Databricks / Delta and Microsoft Fabric (Lakehouse / Warehouse / T-SQL) data types
VALID_BASE_TYPES = {
    # Databricks & Spark SQL types
    "string", "int", "integer", "bigint", "smallint", "tinyint", "float", "double",
    "decimal", "numeric", "boolean", "bool", "timestamp", "timestamp_ntz", "timestamp_ltz",
    "date", "binary", "void", "null", "long", "short", "byte",
    # Microsoft Fabric / T-SQL / Warehouse types
    "datetime", "datetime2", "smalldatetime", "time", "datetimeoffset",
    "varchar", "nvarchar", "char", "nchar", "text", "ntext",
    "bit", "real", "money", "smallmoney", "uniqueidentifier", "varbinary", "image",
}

PARAM_TYPE_RE = re.compile(
    r"^(?:"
    r"(?:decimal|numeric)\s*\(\s*\d+\s*(?:,\s*\d+\s*)?\)|"
    r"(?:varchar|nvarchar|char|nchar|varbinary|binary)\s*\(\s*(?:\d+|max)\s*\)|"
    r"(?:datetime2|datetimeoffset|time)\s*\(\s*\d+\s*\)|"
    r"(?:array|map|struct)\s*<.+>"
    r")$",
    re.IGNORECASE,
)

TYPE_COL_KEYS = {"srcType", "bronzeType", "silverType", "goldType"}


def is_valid_type(t):
    """Check if a datatype is a recognized Databricks/Delta or Fabric datatype."""
    if not t or not str(t).strip():
        return True
    s = str(t).strip().lower()
    if s in VALID_BASE_TYPES:
        return True
    if PARAM_TYPE_RE.match(s):
        return True
    return False

# Patterns matching auto-generated, unnamed, ghost, or formula error Excel column headers
IGNORED_COLUMN_PATTERNS = [
    re.compile(r"^unnamed(\s*:\s*\d+)?$", re.IGNORECASE),
    re.compile(r"^column\s*\d+$", re.IGNORECASE),
    re.compile(r"^col\s*\d+$", re.IGNORECASE),
    re.compile(r"^__empty(_\d+)?$", re.IGNORECASE),
    re.compile(r"^_?f\d+$", re.IGNORECASE),
    re.compile(r"^(none|null|nan|undefined)$", re.IGNORECASE),
    re.compile(r"^\d+$"),  # purely numeric headers like "1", "2"
    re.compile(r"^[_\-\s.]+$"),  # purely punctuation/whitespace like "_", "-", "."
    re.compile(r"^#(ref|value|name\?|n/a|null!|num!|div/0!)", re.IGNORECASE),
    re.compile(r"^="),  # formula artifacts
]


def _s(v):
    return "" if v is None else str(v).strip()


def _num(v):
    if isinstance(v, (int, float)):
        return int(v)
    try:
        return int(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None


def is_valid_custom_column_header(name):
    """Check if header name is a legitimate custom column rather than an auto-generated or ghost header."""
    s = _s(name)
    if not s or len(s) < 2:
        return False
    for pat in IGNORED_COLUMN_PATTERNS:
        if pat.match(s):
            return False
    return True


def extract_table_names(text):
    """Extract table mappings like 'Bronze: <table> | Silver: <table> | Gold: <table>'."""
    out = {}
    m = TABLES_RE.search(text)
    if m:
        if m.group("bronze"):
            out["bronze"] = m.group("bronze").strip()
        if m.group("silver"):
            out["silver"] = m.group("silver").strip()
        if m.group("gold"):
            out["gold"] = m.group("gold").strip()
    # Also fallback to general regex finditer
    for match in re.finditer(r"(Bronze|Silver|Gold|Target)\s*:\s*([^\s|]+)", text, re.IGNORECASE):
        k = match.group(1).lower()
        if k not in out:
            out[k] = match.group(2).strip()
    return out


def is_header_row(r):
    """Determine whether a given row represents table column headers."""
    cells = [_s(c).lower() for c in r if c is not None]
    if "#" in cells or "no" in cells or "no." in cells:
        return True
    has_src = any("source" in c and "column" in c for c in cells) or any(c == "source" for c in cells)
    has_tgt = any("bronze" in c or "silver" in c or "gold" in c for c in cells)
    return has_src and has_tgt


def parse_overview(ws):
    rows = list(ws.iter_rows(values_only=True))
    hdr_idx = None
    for i, r in enumerate(rows):
        row_str = " ".join(_s(c).lower() for c in r if c is not None)
        if "source system" in row_str:
            hdr_idx = i
            break
    if hdr_idx is None:
        return {}, ""
    hdr = [_s(h).lower() for h in rows[hdr_idx]]
    col = {h: i for i, h in enumerate(hdr) if h}
    title = _s(rows[0][0]) if rows else ""
    out, system, bronze = {}, "", ""
    for r in rows[hdr_idx + 1:]:
        get = lambda k: r[col[k]] if k in col and col[k] < len(r) else None
        oid = _s(get("object id"))
        if not oid:
            continue
        system = _s(get("source system")) or system
        b = _s(get("bronze table"))
        bronze = b or bronze
        total_val = _num(get("total fields") or get("silver fields"))
        out[oid] = {
            "system": system,
            "name": _s(get("object")),
            "bronze": bronze,
            "silver": _s(get("silver table")),
            "gold": _s(get("gold table")),
            "rowCount": _num(get("row count")),
            "total": total_val,
        }
    return out, title


def parse_source_sheet(ws):
    objects, cur, cols, extra_cols = [], None, None, {}
    for r_cells in ws.iter_rows(values_only=False):
        r = [c.value for c in r_cells]
        first = _s(r[0]) if r else ""
        if not any(_s(c) for c in r):
            continue

        # Check for section header: "<Object Name> (<object_id>)"
        section_match = None
        for c in r[:3]:
            m = SECTION_RE.match(_s(c))
            if m and not isinstance(c, (int, float)):
                section_match = m
                break

        if section_match:
            cur = {
                "id": section_match["id"].strip(),
                "name": section_match["name"].strip(),
                "sheet": ws.title,
                "bronze": "",
                "silver": "",
                "gold": "",
                "fields": [],
            }
            objects.append(cur)
            cols = None
            extra_cols = {}
            continue

        if cur is None:
            continue

        # Check for table definitions
        row_joined = " | ".join(_s(c) for c in r if c is not None)
        t_dict = extract_table_names(row_joined)
        if t_dict:
            if "bronze" in t_dict:
                cur["bronze"] = t_dict["bronze"]
            if "silver" in t_dict:
                cur["silver"] = t_dict["silver"]
            if "gold" in t_dict:
                cur["gold"] = t_dict["gold"]
            continue

        # Check for column header row
        if is_header_row(r):
            cols = {}
            extra_cols = {}
            for i, h in enumerate(r):
                h_str = _s(h)
                if not h_str:
                    continue
                key = FIELD_COLS.get(h_str.lower())
                if key:
                    cols[key] = i
                elif is_valid_custom_column_header(h_str):
                    extra_cols[h_str] = i
            continue

        # Field row parsing
        if cols:
            # Check row index / data presence
            n_idx = cols.get("n")
            n_val = r[n_idx] if n_idx is not None and n_idx < len(r) else None
            num = _num(n_val)

            has_data = any(_s(r[cols[k]]) for k in ("src", "bronze", "silver", "gold") if k in cols and cols[k] < len(r))
            if num is None and not has_data:
                continue

            f = {
                "extra": {},
                "sheet": ws.title,
                "objId": cur["id"],
                "cells": {},
                "typeValid": {},
            }
            for key, i in cols.items():
                v = r[i] if i < len(r) else None
                if key in FLAG_KEYS:
                    f[key] = _s(v).upper() in ("Y", "YES", "TRUE", "1", "X")
                elif key == "n":
                    f[key] = num if num is not None else len(cur["fields"]) + 1
                else:
                    f[key] = _s(v)

                if key in TYPE_COL_KEYS and i < len(r_cells):
                    coord = r_cells[i].coordinate
                    f["cells"][key] = coord
                    f[key + "Cell"] = coord

            # Collect only validated custom extra columns with non-empty values
            for col_name, i in extra_cols.items():
                v = r[i] if i < len(r) else None
                if v is not None and _s(v):
                    f["extra"][col_name] = _s(v)

            if f.get("excluded") or f.get("silver", "").startswith("—"):
                f["excluded"] = True
                f["silver"] = ""
                f["silverType"] = ""
            if f.get("gold", "").startswith("—"):
                f["gold"] = ""
                f["goldType"] = ""

            for tk in ("srcType", "bronzeType", "silverType", "goldType"):
                t_val = f.get(tk)
                if t_val:
                    is_v = is_valid_type(t_val)
                    f[tk + "Valid"] = is_v
                    f["typeValid"][tk] = is_v
                else:
                    f[tk + "Valid"] = True
                    f["typeValid"][tk] = True

            cur["fields"].append(f)

    return objects


def parse_workbook(path):
    path = Path(path).resolve()
    wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
    overview, title = ({}, "")
    if "Overview" in wb.sheetnames:
        overview, title = parse_overview(wb["Overview"])

    systems, order = {}, []
    has_any_gold = False
    for ws in wb.worksheets:
        if ws.title == "Overview":
            continue
        sheet_title = _s(ws.cell(1, 1).value)
        for obj in parse_source_sheet(ws):
            ov = overview.get(obj["id"], {})
            system = ov.get("system") or re.sub(r"^STM\s*[—-]\s*", "", sheet_title) or ws.title
            obj["bronze"] = obj["bronze"] or ov.get("bronze", "")
            obj["silver"] = obj["silver"] or ov.get("silver", "")
            obj["gold"] = obj.get("gold") or ov.get("gold", "")
            obj["rowCount"] = ov.get("rowCount")
            fs = obj["fields"]
            has_gold = bool(obj["gold"]) or any(bool(f.get("gold")) for f in fs)
            if has_gold:
                has_any_gold = True
            obj["hasGold"] = has_gold
            invalid_count = sum(
                1 for f in fs
                for tk in ("srcType", "bronzeType", "silverType", "goldType")
                if not f.get(tk + "Valid", True)
            )
            obj["stats"] = {
                "total": len(fs),
                "silver": sum(1 for f in fs if not f.get("excluded")),
                "gold": sum(1 for f in fs if f.get("gold")),
                "excluded": sum(1 for f in fs if f.get("excluded")),
                "pks": sum(1 for f in fs if f.get("pk")),
                "transformed": sum(1 for f in fs if f.get("expr")),
                "typeCast": sum(1 for f in fs if not f.get("excluded") and f.get("silverType")
                                and f.get("silverType") != f.get("bronzeType")),
                "invalidTypes": invalid_count,
            }
            if system not in systems:
                systems[system] = {"name": system, "objects": []}
                order.append(system)
            systems[system]["objects"].append(obj)

    st = path.stat()
    total_invalid = sum(o["stats"].get("invalidTypes", 0) for s in systems.values() for o in s["objects"])
    return {
        "title": title or "Source-to-Target Mapping",
        "file": path.name,
        "filePath": str(path),
        "mtime": st.st_mtime,
        "loadedAt": dt.datetime.now().isoformat(timespec="seconds"),
        "hasGold": has_any_gold,
        "invalidTypes": total_invalid,
        "systems": [systems[s] for s in order],
    }


if __name__ == "__main__":
    data = parse_workbook(sys.argv[1])
    json.dump(data, sys.stdout, indent=1, ensure_ascii=False)
