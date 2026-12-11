#!/usr/bin/env python3
"""
ActiveBOM costing tool
======================
Reads an Altium ActiveBOM document (*.BomDoc), works out per-board quantities from
the project's schematics, queries the Digi-Key (Product Information API v4) and
Mouser (Search API v1) APIs, and writes a costed Excel BOM with:

  * a Digi-Key column block and a Mouser column block (part no., stock, unit price,
    extended price, lead time, MOQ, link)
  * the most cost-effective option per line at the build quantity
  * an alternative part when neither distributor can supply the full quantity
    from stock (or the part is obsolete / NRND)
  * a trusted-manufacturer flag on every chosen and alternative part

The original .BomDoc is never modified.

Usage
-----
  python bom_costing.py "C:/path/Project.BomDoc" --build-qty 100
  python bom_costing.py Project.BomDoc --build-qty 250 --attrition 2 --out costed.xlsx
  python bom_costing.py Project.BomDoc --build-qty 10 --quantities ActiveBOM_export.csv
  python bom_costing.py Project.BomDoc --build-qty 10 --dry-run      # parse only, no API calls

Credentials (env vars override settings.json):
  DIGIKEY_CLIENT_ID, DIGIKEY_CLIENT_SECRET, MOUSER_API_KEY

Requires: Python 3.9+, requests, openpyxl, olefile (pip install requests openpyxl olefile)
"""
from __future__ import annotations

import argparse
import configparser
import csv
import datetime as _dt
import io
import json
import math
import os
import re
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Optional

HERE = Path(__file__).resolve().parent
TOOL_VERSION = "1.0.0"

# --------------------------------------------------------------------------------------
# Altium record helpers (BomDoc / SchDoc share the |KEY=VALUE| record syntax)
# --------------------------------------------------------------------------------------

def _decode(raw: bytes) -> str:
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("cp1252", errors="replace")


def parse_record(line: str) -> dict[str, str]:
    """Parse '|RECORD=X|KEY=VAL|...' into a dict with upper-case keys.
    %UTF8%KEY entries override their plain counterparts."""
    rec: dict[str, str] = {}
    utf8: dict[str, str] = {}
    for part in line.strip().strip("\x00").split("|"):
        if not part or "=" not in part:
            continue
        k, v = part.split("=", 1)
        k = k.strip().upper()
        if k.startswith("%UTF8%"):
            utf8[k[6:]] = v
        else:
            rec[k] = v
    rec.update(utf8)
    return rec


def parse_param_list(s: str) -> dict[str, str]:
    """COMPONENTPARAMETERS / CUSTOMPARAMETERS: CSV of Name=Value (quoted when needed)."""
    out: dict[str, str] = {}
    if not s:
        return out
    try:
        fields = next(csv.reader(io.StringIO(s), quotechar='"', skipinitialspace=False))
    except (StopIteration, csv.Error):
        fields = s.split(",")
    for f in fields:
        if "=" in f:
            k, v = f.split("=", 1)
            out[k.strip()] = v.strip()
    return out


# --------------------------------------------------------------------------------------
# BomDoc parsing
# --------------------------------------------------------------------------------------

@dataclass
class BomLine:
    index: int
    design_item_id: str
    unique_id: str
    item_type: str
    description: str
    comment: str
    params: dict[str, str]
    part_choices: list[dict[str, str]] = field(default_factory=list)
    mpn: str = ""
    manufacturer: str = ""
    mpn_source: str = ""
    alt_choices: list[tuple[str, str]] = field(default_factory=list)  # (mfr, mpn) other BomDoc choices
    supplier_pns: dict[str, str] = field(default_factory=dict)        # {'digikey': pn, 'mouser': pn}
    designators: list[str] = field(default_factory=list)
    qty_per_board: Optional[int] = None
    qty_source: str = ""
    notes: list[str] = field(default_factory=list)
    passive: Optional["PassiveSpec"] = None
    issues: list[str] = field(default_factory=list)     # missing-data findings (Needs Data sheet)
    fixes: list[str] = field(default_factory=list)      # suggested fixes in Altium
    action: str = ""                                    # what the tool did about the missing data
    skip_reason: str = ""                               # set in --strict mode
    wants_suggestion: bool = False                      # no exact part identified -> propose part + alternative


MPN_KEY_RE = re.compile(r"^(manufacturer[ _]?part[ _]?(number|no\.?)|mfr[ _.]?(part[ _]?)?(number|no\.?|#)|mpn|part[ _]?number)[ _]?(\d*)$", re.I)
MFR_KEY_RE = re.compile(r"^(manufacturer|manufacturer[ _]name|mfr|mfg)[ _]?(\d*)$", re.I)
SUPPLIER_KEY_RE = re.compile(r"^supplier[ _]?(\d*)$", re.I)
SUPPLIER_PN_KEY_RE = re.compile(r"^supplier[ _]?part[ _]?(number|no\.?)[ _]?(\d*)$", re.I)
NO_BOM_KINDS = ("no bom", "graphical", "mechanical")


def _dist_key(name: str) -> Optional[str]:
    n = (name or "").lower().replace("-", "").replace(" ", "")
    if "digikey" in n:
        return "digikey"
    if "mouser" in n:
        return "mouser"
    return None


def parse_bomdoc(path: Path) -> tuple[dict[str, str], list[BomLine]]:
    raw = path.read_bytes()
    header: dict[str, str] = {}
    lines: list[BomLine] = []
    cur: Optional[BomLine] = None
    for rawline in raw.splitlines():
        if not rawline.strip():
            continue
        rec = parse_record(_decode(rawline))
        kind = rec.get("RECORD", "")
        if kind == "BOM":
            header = rec
        elif kind == "CatalogItem":
            params = parse_param_list(rec.get("COMPONENTPARAMETERS", ""))
            params.update(parse_param_list(rec.get("CUSTOMPARAMETERS", "")))
            cur = BomLine(
                index=len(lines) + 1,
                design_item_id=rec.get("DESIGNITEMID", ""),
                unique_id=rec.get("UNIQUEID", ""),
                item_type=rec.get("ITEMTYPE", ""),
                description=rec.get("DESCRIPTION", "") or params.get("Description", ""),
                comment=rec.get("USERCOMMENTS", "") or params.get("Comment", ""),
                params=params,
            )
            lines.append(cur)
        elif kind == "PartChoice" and cur is not None:
            cur.part_choices.append(rec)
    for ln in lines:
        _resolve_mpn(ln)
    # drop no-BOM components
    kept = []
    for ln in lines:
        kind = ln.params.get("Component Kind", "").lower() + " " + ln.params.get("Component Type", "").lower()
        if any(k in kind for k in NO_BOM_KINDS):
            continue
        kept.append(ln)
    for i, ln in enumerate(kept, 1):
        ln.index = i
    return header, kept


def _resolve_mpn(ln: BomLine) -> None:
    choices: list[tuple[str, str]] = []
    seen = set()
    # 1) PartChoice records (ActiveBOM manufacturer links / solutions)
    for pc in ln.part_choices:
        mpn = pc.get("MANUFACTURERPARTNO", "").strip()
        mfr = pc.get("MANUFACTURER", "").strip()
        sup = _dist_key(pc.get("SUPPLIER", ""))
        spn = pc.get("SUPPLIERPARTNO", "").strip()
        if sup and spn and sup not in ln.supplier_pns:
            ln.supplier_pns[sup] = spn
        if mpn and mpn.upper() not in seen:
            seen.add(mpn.upper())
            choices.append((mfr, mpn))
    src = "BomDoc part choice" if choices else ""
    # 2) Component parameters
    if not choices:
        mpns: dict[str, str] = {}
        mfrs: dict[str, str] = {}
        sups: dict[str, str] = {}
        spns: dict[str, str] = {}
        for k, v in ln.params.items():
            if not v or v == "*":
                continue
            if (m := SUPPLIER_PN_KEY_RE.match(k)):
                spns[m.group(2) or "1"] = v
            elif (m := MPN_KEY_RE.match(k)):
                mpns[m.group(5) or "1"] = v
            elif (m := SUPPLIER_KEY_RE.match(k)):
                sups[m.group(1) or "1"] = v
            elif (m := MFR_KEY_RE.match(k)):
                mfrs[m.group(2) or "1"] = v
        for idx in sorted(mpns, key=lambda x: int(x) if x.isdigit() else 99):
            mpn = mpns[idx].strip()
            if mpn.upper() not in seen:
                seen.add(mpn.upper())
                choices.append((mfrs.get(idx, mfrs.get("1", "")).strip(), mpn))
        for idx, s in sups.items():
            d = _dist_key(s)
            if d and idx in spns and d not in ln.supplier_pns:
                ln.supplier_pns[d] = spns[idx].strip()
        if choices:
            src = "component parameter"
    # 3) No MPN: the engine decides (supplier PN / parametric passive / Design Item ID)
    if not choices:
        src = "Supplier part number only" if ln.supplier_pns else "none"
    if choices:
        ln.manufacturer, ln.mpn = choices[0]
        ln.alt_choices = choices[1:]
    ln.mpn_source = src


def analyse_missing_data(lines: list[BomLine], strict: bool) -> None:
    """Run after quantities are known. Records missing data, decides the lookup strategy,
    and in strict mode marks lines that must not be guessed."""
    for ln in lines:
        ln.passive = build_passive_spec(ln) if not ln.mpn else None
        if not ln.mpn:
            if ln.supplier_pns:
                ln.issues.append("No manufacturer part number - only a distributor part number")
                ln.fixes.append("Add 'Manufacturer Part Number 1' and 'Manufacturer 1' parameters")
                ln.action = "Priced via distributor part number"
            elif ln.passive and ln.passive.kind != "unsupported":
                sp = ln.passive
                ln.issues.append(f"No MPN - generic {sp.kind_label.lower()} ({sp.describe()})")
                real_missing = [m for m in sp.missing if "optional" not in m]
                if real_missing:
                    ln.issues.append("Missing: " + ", ".join(real_missing)
                                     + (" - can't search" if not sp.usable else
                                        " - required in strict mode" if strict else
                                        " - matched any rating, check it's adequate"))
                opt = [m.replace(" (optional)", "") for m in sp.missing if "optional" in m]
                if opt:
                    ln.issues.append("Not specified (search won't filter on it): " + ", ".join(opt))
                ln.fixes.append("Add an MPN, or 'Value', 'Package'/'Case'"
                                + (", 'Voltage' and 'Dielectric'" if sp.kind == "cap" else
                                   ", 'Tolerance'" if sp.kind == "res" else "") + " parameters")
                if strict and not sp.complete:
                    ln.skip_reason = "strict: generic passive spec incomplete (" + ", ".join(real_missing) + ")"
                elif sp.usable:
                    ln.action = "Searched by value/package (parametric match)"
                else:
                    ln.action = "Searched by Design Item ID (passive spec incomplete)"
            else:
                ln.issues.append("No MPN - " + ln.passive.missing[0] if ln.passive
                                 else "No MPN, manufacturer or supplier part number")
                ln.fixes.append("Add 'Manufacturer Part Number 1' and 'Manufacturer 1' parameters "
                                "(or a Manufacturer link in ActiveBOM)")
                if strict:
                    ln.skip_reason = "strict: no MPN"
                else:
                    ln.action = "Searched by Design Item ID - result may be the wrong part"
        elif not ln.manufacturer:
            ln.issues.append("MPN has no manufacturer - search not filtered by manufacturer")
            ln.fixes.append("Add 'Manufacturer 1' parameter")
            if strict:
                ln.skip_reason = "strict: MPN without manufacturer"
            else:
                ln.action = "Searched by MPN only (any manufacturer)"
        ln.wants_suggestion = (not ln.mpn and not ln.supplier_pns) or (bool(ln.mpn) and not ln.manufacturer)
        if ln.qty_per_board is None:
            ln.issues.append("Quantity not found in schematics (assumed 1/board)")
            ln.fixes.append("Check Design Item ID/Comment match the schematic, or use --quantities")
            if not ln.action:
                ln.action = "Assumed quantity 1/board"
        if not ln.description:
            ln.issues.append("No description")
        if ln.skip_reason:
            ln.action = ("Not costed (strict mode) - suggested part + alternative proposed for review"
                         if ln.wants_suggestion else "Skipped (strict mode)")


# --------------------------------------------------------------------------------------
# Quantities: from the project's schematics, or an ActiveBOM export
# --------------------------------------------------------------------------------------

def find_prjpcb(bomdoc: Path, explicit: Optional[str]) -> Optional[Path]:
    if explicit:
        return Path(explicit)
    cands = sorted(bomdoc.parent.glob("*.PrjPcb")) + sorted(bomdoc.parent.glob("*.prjpcb"))
    for c in cands:
        try:
            if bomdoc.name.lower() in c.read_text(errors="ignore").lower():
                return c
        except OSError:
            pass
    return cands[0] if cands else None


def schdocs_from_prjpcb(prj: Path) -> list[Path]:
    cp = configparser.ConfigParser(strict=False, interpolation=None)
    cp.optionxform = str
    text = prj.read_bytes().decode("utf-8", errors="replace").lstrip("\ufeff")
    cp.read_string(text)
    out = []
    for sec in cp.sections():
        if sec.lower().startswith("document"):
            p = cp[sec].get("DocumentPath", "")
            if p.lower().endswith(".schdoc"):
                out.append((prj.parent / p.replace("\\", os.sep)).resolve())
    return out


def read_schdoc_records(path: Path) -> list[dict[str, str]]:
    data = path.read_bytes()
    recs: list[dict[str, str]] = []
    if data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":  # OLE compound file (binary SchDoc)
        import olefile  # type: ignore
        with olefile.OleFileIO(str(path)) as ole:
            stream = ole.openstream("FileHeader").read()
        i = 0
        while i + 4 <= len(stream):
            ln = int.from_bytes(stream[i:i + 3], "little")
            typ = stream[i + 3]
            i += 4
            chunk = stream[i:i + ln]
            i += ln
            # binary records (e.g. pins) still occupy an index slot for OWNERINDEX
            recs.append(parse_record(_decode(chunk.rstrip(b"\x00"))) if typ == 0 else {})
    else:  # ASCII SchDoc
        for rawline in data.splitlines():
            if rawline.strip():
                recs.append(parse_record(_decode(rawline)))
    return recs


def schematic_components(schdocs: list[Path]) -> tuple[list[dict], list[str]]:
    """Return [{designator, design_item_id, libref, comment}] (one per designator)."""
    comps: dict[str, dict] = {}
    warnings: list[str] = []
    for sd in schdocs:
        if not sd.exists():
            warnings.append(f"Schematic not found: {sd}")
            continue
        try:
            recs = read_schdoc_records(sd)
        except Exception as e:  # noqa: BLE001
            warnings.append(f"Could not read {sd.name}: {e}")
            continue
        if not recs:
            continue
        objs = recs[1:] if "HEADER" in recs[0] else recs
        local: dict[int, dict] = {}
        for idx, r in enumerate(objs):
            if r.get("RECORD") == "1":
                kind = (r.get("COMPONENTKINDVERSION3") or r.get("COMPONENTKINDVERSION2")
                        or r.get("COMPONENTKIND") or "0")
                local[idx] = {
                    "design_item_id": r.get("DESIGNITEMID", "") or r.get("LIBREFERENCE", ""),
                    "libref": r.get("LIBREFERENCE", ""),
                    "params": {},
                    "designator": "",
                    "no_bom": kind in ("2", "4", "5"),
                    "sheet": sd.name,
                }
        for r in objs:
            rt = r.get("RECORD")
            if rt not in ("34", "41"):
                continue
            try:
                owner = int(r.get("OWNERINDEX", "-1"))
            except ValueError:
                continue
            c = local.get(owner)
            if c is None:
                continue
            if rt == "34":
                c["designator"] = r.get("TEXT", "")
            else:
                c["params"][r.get("NAME", "")] = r.get("TEXT", "")
        for c in local.values():
            if c["no_bom"] or not c["designator"]:
                continue
            cm = c["params"].get("Comment", "")
            if cm.startswith("="):
                cm = c["params"].get(cm[1:], cm)
            c["comment"] = cm
            key = c["designator"].upper()
            comps.setdefault(key, c)  # multi-part components share a designator
    return list(comps.values()), warnings


def assign_quantities_from_schematics(lines: list[BomLine], comps: list[dict]) -> list[str]:
    warnings = []
    by_pair: dict[tuple[str, str], list[BomLine]] = {}
    by_id: dict[str, list[BomLine]] = {}
    for ln in lines:
        by_pair.setdefault((ln.design_item_id.lower(), ln.comment.lower()), []).append(ln)
        by_id.setdefault(ln.design_item_id.lower(), []).append(ln)
    unmatched = []
    for c in comps:
        did = c["design_item_id"].lower()
        tgt = by_pair.get((did, c.get("comment", "").lower()))
        if not tgt:
            cand = by_id.get(did) or by_id.get(c["libref"].lower())
            tgt = cand if cand and len(cand) == 1 else None
        if not tgt:
            unmatched.append(c["designator"])
            continue
        tgt[0].designators.append(c["designator"])
    for ln in lines:
        if ln.designators:
            ln.designators.sort(key=_natural_key)
            ln.qty_per_board = len(ln.designators)
            ln.qty_source = "schematic"
    if unmatched:
        warnings.append(f"{len(unmatched)} schematic designators could not be matched to a BomDoc line: "
                        + ", ".join(sorted(unmatched, key=_natural_key)[:40]))
    return warnings


def _natural_key(s: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def assign_quantities_from_export(lines: list[BomLine], path: Path) -> list[str]:
    rows = _read_table(path)
    if not rows:
        return [f"No rows read from {path.name}"]
    hdr = {h.lower().strip(): h for h in rows[0].keys()}

    def col(*names):
        for n in names:
            for h_l, h in hdr.items():
                if h_l == n or h_l.startswith(n):
                    return h
        return None

    c_qty = col("quantity", "qty")
    c_des = col("designator")
    c_mpn = col("manufacturer part number", "mpn", "mfr part")
    c_did = col("design item id", "name", "libref", "library ref")
    c_cmt = col("comment", "value")
    if not c_qty:
        return [f"No Quantity column in {path.name}"]
    by_mpn = {ln.mpn.upper(): ln for ln in lines if ln.mpn}
    by_pair = {(ln.design_item_id.lower(), ln.comment.lower()): ln for ln in lines}
    by_id: dict[str, list[BomLine]] = {}
    for ln in lines:
        by_id.setdefault(ln.design_item_id.lower(), []).append(ln)
    miss = 0
    for r in rows:
        try:
            q = int(float(str(r.get(c_qty, "")).strip() or 0))
        except ValueError:
            continue
        ln = None
        if c_mpn and r.get(c_mpn):
            ln = by_mpn.get(str(r[c_mpn]).strip().upper())
        if not ln and c_did:
            did = str(r.get(c_did, "")).strip().lower()
            ln = by_pair.get((did, str(r.get(c_cmt, "") if c_cmt else "").strip().lower()))
            if not ln and len(by_id.get(did, [])) == 1:
                ln = by_id[did][0]
        if not ln:
            miss += 1
            continue
        ln.qty_per_board = (ln.qty_per_board or 0) + q if ln.qty_source == "export" else q
        ln.qty_source = "export"
        if c_des and r.get(c_des):
            ln.designators = [d.strip() for d in re.split(r"[,\s]+", str(r[c_des])) if d.strip()]
    return [f"{miss} rows in {path.name} did not match a BomDoc line"] if miss else []


def _read_table(path: Path) -> list[dict]:
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        it = ws.iter_rows(values_only=True)
        header = None
        rows = []
        for row in it:
            vals = ["" if v is None else str(v) for v in row]
            if header is None:
                if any(v.lower().strip() in ("quantity", "qty") for v in vals):
                    header = vals
                continue
            if any(vals):
                rows.append(dict(zip(header, vals)))
        return rows
    text = path.read_bytes().decode("utf-8-sig", errors="replace")
    lines = text.splitlines()
    start = next((i for i, l in enumerate(lines) if re.search(r"\b(quantity|qty)\b", l, re.I)), 0)
    sample = lines[start] if lines else ""
    delim = "\t" if sample.count("\t") > sample.count(",") else (";" if sample.count(";") > sample.count(",") else ",")
    return list(csv.DictReader(lines[start:], delimiter=delim))


# --------------------------------------------------------------------------------------
# Generic passives: build a spec from value / package / rating parameters
# --------------------------------------------------------------------------------------

PKG_CODES = ("01005", "0201", "0402", "0603", "0805", "1206", "1210", "1812", "2010", "2512")
PKG_RE = re.compile(r"(?<!\d)(01005|0201|0402|0603|0805|1206|1210|1812|2010|2512)(?!\d)")
IPC_METRIC_RE = re.compile(r"(?:RES|CAP|IND)C(\d{4})X", re.I)
METRIC_TO_IMPERIAL = {"0402": "01005", "0603": "0201", "1005": "0402", "1608": "0603", "2012": "0805",
                      "3216": "1206", "3225": "1210", "4532": "1812", "5025": "2010", "6332": "2512"}
DIELECTRIC_RE = re.compile(r"\b(X5R|X7R|X7S|X6S|X8R|C0G|COG|NP0|NPO|Y5V|Z5U)\b", re.I)
DIELECTRIC_OK = {  # spec -> acceptable dielectrics (equal or better)
    "X5R": {"X5R", "X7R", "X7S", "X6S", "X8R"}, "X6S": {"X6S", "X7R", "X7S", "X8R"},
    "X7S": {"X7S", "X7R", "X8R"}, "X7R": {"X7R", "X8R"}, "X8R": {"X8R"},
    "C0G": {"C0G"}, "Y5V": {"Y5V", "Z5U", "X5R", "X7R", "X7S", "X6S"}, "Z5U": {"Z5U", "Y5V", "X5R", "X7R"},
}
VOLT_RE = re.compile(r"(?<![\w.])(\d+(?:\.\d+)?)\s*V(?:DC)?(?![A-Za-z0-9])", re.I)
TOL_RE = re.compile(r"±?\s*(\d+(?:\.\d+)?)\s*%")
VAL_RE = re.compile(r"(?<![A-Za-z0-9.\-/])(\d+)(?:[.,](\d+))?(?:([pnuµμmkKMGR])(\d+)|\s*([pnuµμmkKMGR])?)\s*(ohms?|Ω|F|H)?"
                    r"(?![A-Za-z0-9])", re.I)
PREFIX = {"p": 1e-12, "n": 1e-9, "u": 1e-6, "µ": 1e-6, "μ": 1e-6, "m": 1e-3, "k": 1e3, "K": 1e3,
          "M": 1e6, "G": 1e9, "R": 1.0, "r": 1.0, "": 1.0}
SPEC_PARAM_KEYS = {
    "value": ("value", "resistance", "capacitance", "inductance"),
    "package": ("package", "case", "size", "package / case", "package/case", "case code", "footprint"),
    "voltage": ("voltage", "rated voltage", "voltage rating", "voltage - rated", "working voltage"),
    "tolerance": ("tolerance",),
    "dielectric": ("dielectric", "temperature coefficient", "tempco"),
}


@dataclass
class PassiveSpec:
    kind: str                       # res | cap | ind | unsupported
    kind_label: str
    value: Optional[float] = None   # ohms / farads / henries
    package: str = ""
    voltage: Optional[float] = None
    tolerance: Optional[float] = None
    dielectric: str = ""
    missing: list[str] = field(default_factory=list)

    @property
    def usable(self) -> bool:       # enough to search with (non-strict)
        return self.kind in ("res", "cap", "ind") and self.value is not None and bool(self.package)

    @property
    def complete(self) -> bool:     # enough for strict mode
        return self.usable and not (self.kind == "cap" and self.voltage is None)

    def describe(self) -> str:
        bits = [fmt_value(self.value, self.kind) if self.value is not None else "?", self.package or "?"]
        if self.tolerance is not None:
            bits.append(f"{self.tolerance:g}%")
        if self.voltage is not None:
            bits.append(f"{self.voltage:g}V")
        if self.dielectric:
            bits.append(self.dielectric)
        return f"{self.kind_label} " + " ".join(bits)


def _iter_values(text: str, kind: str, strict_units: bool = False):
    """Yield component values found in text. strict_units: require a prefix or unit (for descriptions)."""
    if kind in ("cap", "ind"):
        text = text.replace("UF", "uF").replace("NF", "nF").replace("PF", "pF").replace("UH", "uH") \
                   .replace("NH", "nH").replace("MH", "mH")
    for m in VAL_RE.finditer(text):
        ip, frac, trail, unit = m.group(1), m.group(2), m.group(4), (m.group(6) or "")
        pre = m.group(3) or m.group(5) or ""
        unit_l = unit.lower()
        whole = m.group(0).strip()
        if not pre and not unit and (whole in PKG_CODES or whole in METRIC_TO_IMPERIAL):
            continue
        if not pre and not unit and text[m.end():m.end() + 1] == "/":   # e.g. 1/16 W
            continue
        if kind == "res":
            if unit and unit_l not in ("ohm", "ohms", "ω"):
                continue
            if pre and pre not in "kKMGRrm":
                continue
            if strict_units and not pre and not unit:
                continue
        elif kind == "cap":
            if unit and unit_l != "f":
                continue
            if pre.lower() not in ("p", "n", "u", "µ", "μ") and not (unit_l == "f" and pre in ("", "m")):
                continue
        elif kind == "ind":
            if unit and unit_l != "h":
                continue
            if pre.lower() not in ("p", "n", "u", "µ", "μ", "m") and unit_l != "h":
                continue
            if pre == "M":
                pre = "m"
        else:
            continue
        if trail and not frac:
            num = float(f"{ip}.{trail}")
        else:
            num = float(f"{ip}.{frac}") if frac else float(ip)
            if trail:
                continue
        yield num * PREFIX.get(pre if kind == "res" else pre.lower() if pre != "M" else "m", 1.0)


def parse_value(text: str, kind: str, strict_units: bool = False) -> Optional[float]:
    return next(_iter_values(text or "", kind, strict_units), None)


def fmt_value(v: float, kind: str) -> str:
    if kind == "res":
        if v >= 1e6:
            return f"{v / 1e6:g}M"
        if v >= 1e3:
            return f"{v / 1e3:g}K"
        return f"{v:g}"
    if kind == "cap":
        return f"{v * 1e12:g}PF" if v <= 1e-8 else f"{v * 1e6:g}UF"
    if kind == "ind":
        return f"{v * 1e9:g}NH" if v < 1e-6 else f"{v * 1e6:g}UH"
    return str(v)


def find_package(*texts: str) -> str:
    for t in texts:
        if not t:
            continue
        if (m := IPC_METRIC_RE.search(t)) and m.group(1) in METRIC_TO_IMPERIAL:
            return METRIC_TO_IMPERIAL[m.group(1)]
        if (m := PKG_RE.search(t)):
            return m.group(1)
    return ""


def norm_dielectric(d: str) -> str:
    d = d.upper().replace("COG", "C0G").replace("NPO", "C0G").replace("NP0", "C0G")
    return d


def passive_kind(ln: "BomLine") -> tuple[str, str]:
    pref = ""
    if ln.designators:
        m = re.match(r"[A-Za-z]+", ln.designators[0])
        pref = m.group(0).upper() if m else ""
    text = f"{ln.design_item_id} {ln.description} {ln.params.get('Library Reference', '')}".lower()
    if pref in ("FB", "FL") or "ferrite" in text or "bead" in text:
        return "unsupported", "Ferrite bead"
    if pref in ("RN", "RA") or "array" in text or "network" in text:
        if pref.startswith("R") or "res" in text:
            return "unsupported", "Resistor array"
    if any(w in text for w in ("electrolytic", "tantalum", "polymer", "alum", "supercap", "film cap")):
        return "unsupported", "Non-ceramic capacitor"
    if pref == "R" or re.search(r"\bres(istor)?s?\b|\bres_|^res", text):
        return "res", "Resistor"
    if pref == "C" or re.search(r"\bcap(acitor)?s?\b|\bcap_|^cap|mlcc|ceramic", text):
        return "cap", "Capacitor"
    if pref == "L" or re.search(r"\binductor\b|\bind_|^ind", text):
        return "ind", "Inductor"
    return "", ""


def build_passive_spec(ln: "BomLine") -> Optional[PassiveSpec]:
    kind, label = passive_kind(ln)
    if not kind:
        return None
    spec = PassiveSpec(kind=kind, kind_label=label)
    if kind == "unsupported":
        spec.missing.append(f"{label}s can't be matched on value alone - add an MPN")
        return spec
    plow = {k.lower().strip(): v for k, v in ln.params.items() if v and v != "*"}

    def pget(field_):
        for k in SPEC_PARAM_KEYS[field_]:
            if plow.get(k):
                return plow[k]
        return ""

    free = " ".join(x for x in (ln.comment, ln.description, ln.design_item_id) if x)
    did = "" if re.match(r"^(CMP|PRT|CPN|PN)[-_]", ln.design_item_id, re.I) else ln.design_item_id
    spec.value = next((v for v in (parse_value(pget("value"), kind), parse_value(ln.comment, kind, True),
                                   parse_value(did, kind, True), parse_value(ln.description, kind, True))
                       if v is not None), None)
    spec.package = find_package(pget("package"), plow.get("footprint", ""), ln.comment, ln.design_item_id,
                                ln.description)
    vtxt = pget("voltage") or free
    if (m := VOLT_RE.search(vtxt)):
        spec.voltage = float(m.group(1))
    ttxt = pget("tolerance") or free
    if (m := TOL_RE.search(ttxt)):
        spec.tolerance = float(m.group(1))
    if (m := DIELECTRIC_RE.search(pget("dielectric") + " " + free)):
        spec.dielectric = norm_dielectric(m.group(1))
    if spec.value is None:
        spec.missing.append("value")
    if not spec.package:
        spec.missing.append("package size (e.g. 0603)")
    if kind == "cap" and spec.voltage is None:
        spec.missing.append("voltage rating")
    if kind == "cap" and not spec.dielectric:
        spec.missing.append("dielectric (optional)")
    if kind == "res" and spec.tolerance is None:
        spec.missing.append("tolerance (optional)")
    return spec


def offer_matches_spec(o: "Offer", spec: PassiveSpec) -> bool:
    desc = o.description or ""
    if spec.value is None:
        return False
    vals = list(_iter_values(desc, spec.kind, strict_units=True))
    if not any(abs(v - spec.value) <= spec.value * 0.005 + 1e-15 for v in vals):
        return False
    pk = find_package(desc)
    if spec.package and pk != spec.package:
        return False
    if spec.tolerance is not None:
        tols = [float(t) for t in TOL_RE.findall(desc)]
        if tols and min(tols) > spec.tolerance + 1e-9:
            return False
    if spec.voltage is not None:
        vs = [float(v) for v in VOLT_RE.findall(desc)]
        if not vs or max(vs) < spec.voltage:
            return False
    if spec.dielectric:
        ds = {norm_dielectric(d) for d in DIELECTRIC_RE.findall(desc)}
        if ds and not (ds & DIELECTRIC_OK.get(spec.dielectric, {spec.dielectric})):
            return False
        if not ds:
            return False
    return True


def passive_keywords(spec: PassiveSpec) -> tuple[str, str]:
    """(Digi-Key keyword, Mouser keyword)"""
    v = fmt_value(spec.value, spec.kind)
    if spec.kind == "res":
        tol = f" {spec.tolerance:g}%" if spec.tolerance is not None else ""
        return f"RES {v} OHM{tol} {spec.package}", f"{v.lower()}ohm {spec.package} resistor"
    if spec.kind == "cap":
        volt = f" {spec.voltage:g}V" if spec.voltage is not None else ""
        diel = f" {spec.dielectric}" if spec.dielectric else ""
        return f"CAP CER {v}{volt}{diel} {spec.package}", f"{v.lower()}{volt}{diel} {spec.package} MLCC"
    return f"IND {v} {spec.package}", f"{v.lower()} {spec.package} inductor"


# --------------------------------------------------------------------------------------
# Settings, trusted manufacturers, cache
# --------------------------------------------------------------------------------------

DEFAULT_SETTINGS = {
    "currency": "USD",
    "digikey": {"client_id": "", "client_secret": "", "locale_site": "ZA", "locale_language": "en",
                "locale_currency": "USD", "base_url": "https://api.digikey.com", "skip_digireel": True},
    "mouser": {"api_key": "", "base_url": "https://api.mouser.com"},
    "fx_rates_to_target": {},   # e.g. {"ZAR": 0.059, "EUR": 1.12}  -> 1 ZAR = 0.059 USD
    "cache_hours": 12,
    "max_alternatives_checked": 6,
    "prefer_trusted_for_best": True,
    "default_distributor": "both",   # "both" | "digikey" | "mouser" - used when --distributor is not given
    "output_dir": "",                # folder for the costed .xlsx when --out-dir is not given; "" = next to the BomDoc
}

DISTRIBUTOR_CHOICES = ("both", "digikey", "mouser")
DISTRIBUTOR_LABELS = {"both": "Digi-Key + Mouser", "digikey": "Digi-Key only", "mouser": "Mouser only"}
_DISTRIBUTOR_ALIASES = {"both": "both", "all": "both", "digikey": "digikey", "digi-key": "digikey", "dk": "digikey",
                        "mouser": "mouser", "mo": "mouser"}


def parse_distributor(value: Optional[str]) -> Optional[str]:
    """Normalise a distributor choice ('Digi-Key', 'dk', 'Mouser', 'both', ...); None if unrecognised."""
    return _DISTRIBUTOR_ALIASES.get(re.sub(r"[\s_]+", "", str(value or "").lower()))


def load_settings(path: Optional[str]) -> dict:
    s = json.loads(json.dumps(DEFAULT_SETTINGS))
    p = Path(path) if path else HERE / "config" / "settings.json"
    if p.exists():
        user = json.loads(p.read_text(encoding="utf-8"))
        for k, v in user.items():
            if isinstance(v, dict) and isinstance(s.get(k), dict):
                s[k].update(v)
            else:
                s[k] = v
    s["digikey"]["client_id"] = os.getenv("DIGIKEY_CLIENT_ID", s["digikey"]["client_id"])
    s["digikey"]["client_secret"] = os.getenv("DIGIKEY_CLIENT_SECRET", s["digikey"]["client_secret"])
    s["mouser"]["api_key"] = os.getenv("MOUSER_API_KEY", s["mouser"]["api_key"])
    return s


_STRIP_WORDS = re.compile(r"\b(inc|incorporated|corp|corporation|co|company|ltd|limited|llc|gmbh|ag|sa|bv|nv|plc|"
                          r"kk|group|holdings|electronics|electronic|technology|technologies|semiconductors?|"
                          r"americas|america|north|usa|international|intl|components|devices|industries|"
                          r"manufacturing|mfg)\b")


def norm_mfr(name: str) -> str:
    import unicodedata
    n = unicodedata.normalize("NFKD", name or "").encode("ascii", "ignore").decode().lower().replace("&", " and ")
    n = re.sub(r"[^a-z0-9 ]+", " ", n)
    n = _STRIP_WORDS.sub(" ", n)
    return re.sub(r"\s+", " ", n).strip()


class TrustedList:
    def __init__(self, path: Path):
        data = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {"manufacturers": []}
        self.entries: list[tuple[str, list[str]]] = []
        for m in data.get("manufacturers", []):
            aliases = [norm_mfr(a) for a in [m["name"], *m.get("aliases", [])]]
            self.entries.append((m["name"], [a for a in aliases if a]))

    def match(self, mfr: str) -> Optional[str]:
        n = norm_mfr(mfr)
        if not n:
            return None
        for name, aliases in self.entries:
            for a in aliases:
                if n == a or n.startswith(a + " ") or a.startswith(n + " ") or (len(a) > 4 and a in n):
                    return name
        return None


class Cache:
    def __init__(self, path: Path, hours: float, enabled: bool = True):
        self.path, self.ttl, self.enabled = path, hours * 3600, enabled
        self.data: dict[str, Any] = {}
        if enabled and path.exists():
            try:
                self.data = json.loads(path.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                self.data = {}

    def get(self, key: str):
        if not self.enabled:
            return None
        e = self.data.get(key)
        if e and time.time() - e["t"] < self.ttl:
            return e["v"]
        return None

    def put(self, key: str, val: Any):
        if self.enabled:
            self.data[key] = {"t": time.time(), "v": val}

    def save(self):
        if self.enabled:
            self.path.write_text(json.dumps(self.data), encoding="utf-8")


# --------------------------------------------------------------------------------------
# Offers & distributor clients
# --------------------------------------------------------------------------------------

@dataclass
class Offer:
    distributor: str          # "Digi-Key" | "Mouser"
    dist_pn: str
    mpn: str
    manufacturer: str
    description: str
    stock: int
    moq: int
    mult: int
    breaks: list[tuple[int, float]]   # (qty, unit price) ascending, in `currency`
    currency: str
    lead_weeks: Optional[float]
    lifecycle: str
    url: str
    packaging: str = ""
    # computed for a given need
    order_qty: int = 0
    unit_price: Optional[float] = None
    ext_price: Optional[float] = None
    ext_price_target: Optional[float] = None
    fx_note: str = ""

    def price_for(self, need: int, fx: dict, target: str) -> None:
        q = max(need, self.moq or 1)
        m = self.mult or 1
        q = int(math.ceil(q / m) * m)
        self.order_qty = q
        self.unit_price = None
        for bq, p in self.breaks:
            if q >= bq:
                self.unit_price = p
        if self.unit_price is None and self.breaks:
            # need below first break (should not happen once MOQ is applied) - use first break
            bq, p = self.breaks[0]
            self.order_qty, self.unit_price = max(q, bq), p
        self.ext_price = round(self.unit_price * self.order_qty, 4) if self.unit_price is not None else None
        if self.ext_price is None:
            self.ext_price_target = None
        elif not self.currency or self.currency.upper() == target.upper():
            self.ext_price_target = self.ext_price
        else:
            rate = fx.get(self.currency.upper())
            if rate:
                self.ext_price_target = round(self.ext_price * rate, 4)
                self.fx_note = f"converted {self.currency}->{target} @ {rate}"
            else:
                self.ext_price_target = self.ext_price
                self.fx_note = f"NO FX RATE for {self.currency}; compared unconverted"

    @property
    def unit_price_target(self) -> Optional[float]:
        if self.ext_price_target is None or not self.order_qty:
            return None
        return self.ext_price_target / self.order_qty

    @property
    def is_risky_lifecycle(self) -> bool:
        lc = (self.lifecycle or "").lower()
        return any(w in lc for w in ("obsolete", "discontinued", "end of life", "eol", "not recommended", "nrnd", "last time"))


def norm_mpn(s: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", (s or "").upper())


def parse_price(s: Any) -> Optional[float]:
    if isinstance(s, (int, float)):
        return float(s)
    t = re.sub(r"[^\d,.]", "", str(s or ""))
    if not t:
        return None
    if "," in t and "." in t:
        if t.rfind(",") > t.rfind("."):
            t = t.replace(".", "").replace(",", ".")
        else:
            t = t.replace(",", "")
    elif "," in t:
        whole, _, frac = t.rpartition(",")
        t = t.replace(",", ".") if (len(frac) != 3 or whole in ("", "0")) else t.replace(",", "")
    try:
        return float(t)
    except ValueError:
        return None


def parse_int(s: Any) -> int:
    if isinstance(s, (int, float)):
        return int(s)
    m = re.search(r"\d[\d,\s.]*", str(s or ""))
    return int(re.sub(r"[^\d]", "", m.group(0))) if m else 0


class Throttle:
    def __init__(self, min_interval: float):
        self.min_interval, self.last = min_interval, 0.0

    def wait(self):
        d = time.time() - self.last
        if d < self.min_interval:
            time.sleep(self.min_interval - d)
        self.last = time.time()


class DigiKey:
    name = "Digi-Key"

    def __init__(self, cfg: dict, cache: Cache, session=None):
        import requests
        self.cfg, self.cache = cfg, cache
        self.s = session or requests.Session()
        self.token: Optional[str] = None
        self.token_exp = 0.0
        self.throttle = Throttle(0.55)
        self.enabled = bool(cfg.get("client_id") and cfg.get("client_secret"))

    def _auth(self):
        if self.token and time.time() < self.token_exp - 60:
            return
        r = self.s.post(f"{self.cfg['base_url']}/v1/oauth2/token", data={
            "client_id": self.cfg["client_id"], "client_secret": self.cfg["client_secret"],
            "grant_type": "client_credentials"}, timeout=30)
        r.raise_for_status()
        j = r.json()
        self.token, self.token_exp = j["access_token"], time.time() + int(j.get("expires_in", 600))

    def _headers(self):
        self._auth()
        return {"Authorization": f"Bearer {self.token}", "X-DIGIKEY-Client-Id": self.cfg["client_id"],
                "X-DIGIKEY-Locale-Site": self.cfg.get("locale_site", "ZA"),
                "X-DIGIKEY-Locale-Language": self.cfg.get("locale_language", "en"),
                "X-DIGIKEY-Locale-Currency": self.cfg.get("locale_currency", "USD"),
                "Content-Type": "application/json", "Accept": "application/json"}

    def _req(self, method: str, path: str, body: Optional[dict] = None) -> Optional[dict]:
        for attempt in range(4):
            self.throttle.wait()
            r = self.s.request(method, f"{self.cfg['base_url']}{path}", headers=self._headers(),
                               json=body, timeout=45)
            if r.status_code == 429:
                time.sleep(int(r.headers.get("Retry-After", 5 * (attempt + 1))))
                continue
            if r.status_code == 401 and attempt == 0:
                self.token = None
                continue
            if r.status_code == 404:
                return None
            r.raise_for_status()
            return r.json()
        raise RuntimeError(f"Digi-Key rate limited on {path}")

    def keyword(self, keywords: str, limit: int = 10, in_stock: bool = False) -> dict:
        key = f"dk:kw:{keywords}:{limit}:{in_stock}:{self.cfg.get('locale_currency')}"
        if (c := self.cache.get(key)) is not None:
            return c
        body: dict[str, Any] = {"Keywords": keywords, "Limit": limit, "Offset": 0}
        if in_stock:
            body["FilterOptionsRequest"] = {"SearchOptions": ["InStock"]}
            body["SortOptions"] = {"Field": "Price", "SortOrder": "Ascending"}
        j = self._req("POST", "/products/v4/search/keyword", body) or {}
        self.cache.put(key, j)
        return j

    def substitutions(self, dkpn: str) -> list[dict]:
        key = f"dk:sub:{dkpn}"
        if (c := self.cache.get(key)) is not None:
            return c
        from urllib.parse import quote
        j = self._req("GET", f"/products/v4/search/{quote(dkpn, safe='')}/substitutions") or {}
        subs = j.get("ProductSubstitutes", []) or []
        self.cache.put(key, subs)
        return subs

    def offers_from_products(self, products: list[dict]) -> list[Offer]:
        out = []
        cur = self.cfg.get("locale_currency", "USD")
        for p in products:
            mfr = (p.get("Manufacturer") or {}).get("Name", "")
            mpn = p.get("ManufacturerProductNumber", "")
            desc = (p.get("Description") or {}).get("ProductDescription", "")
            lc = (p.get("ProductStatus") or {}).get("Status", "")
            if p.get("Discontinued"):
                lc = lc or "Discontinued"
            lead = p.get("ManufacturerLeadWeeks")
            try:
                lead_w = float(lead) if lead not in (None, "") else None
            except ValueError:
                lead_w = None
            url = p.get("ProductUrl", "")
            variations = p.get("ProductVariations") or []
            for v in variations:
                pkg = (v.get("PackageType") or {}).get("Name", "")
                if self.cfg.get("skip_digireel", True) and "digi-reel" in pkg.lower() and len(variations) > 1:
                    continue
                breaks = sorted((int(b["BreakQuantity"]), float(b["UnitPrice"]))
                                for b in (v.get("StandardPricing") or []) if b.get("UnitPrice") is not None)
                out.append(Offer(
                    distributor=self.name, dist_pn=v.get("DigiKeyProductNumber", ""), mpn=mpn, manufacturer=mfr,
                    description=desc,
                    stock=int(v.get("QuantityAvailableforPackageType", p.get("QuantityAvailable", 0)) or 0),
                    moq=int(v.get("MinimumOrderQuantity", 1) or 1), mult=1, breaks=breaks, currency=cur,
                    lead_weeks=lead_w, lifecycle=lc, url=url, packaging=pkg))
            if not variations:
                up = p.get("UnitPrice")
                out.append(Offer(self.name, "", mpn, mfr, desc, int(p.get("QuantityAvailable", 0) or 0), 1, 1,
                                 [(1, float(up))] if up else [], cur, lead_w, lc, url))
        return out

    def search_mpn(self, mpn: str) -> list[Offer]:
        j = self.keyword(mpn, limit=10)
        prods = j.get("ExactMatches") or []
        if not prods:
            q = norm_mpn(mpn)
            prods = [p for p in (j.get("Products") or [])
                     if norm_mpn(p.get("ManufacturerProductNumber")) == q
                     or any(norm_mpn(v.get("DigiKeyProductNumber")) == q for v in (p.get("ProductVariations") or []))]
        return self.offers_from_products(prods)


class Mouser:
    name = "Mouser"

    def __init__(self, cfg: dict, cache: Cache, session=None):
        import requests
        self.cfg, self.cache = cfg, cache
        self.s = session or requests.Session()
        self.throttle = Throttle(2.1)   # 30 calls / minute
        self.enabled = bool(cfg.get("api_key"))

    def _post(self, path: str, body: dict) -> dict:
        for attempt in range(4):
            self.throttle.wait()
            r = self.s.post(f"{self.cfg['base_url']}{path}", params={"apiKey": self.cfg["api_key"]},
                            json=body, timeout=45, headers={"Accept": "application/json"})
            if r.status_code == 429:
                time.sleep(10 * (attempt + 1))
                continue
            r.raise_for_status()
            j = r.json()
            errs = j.get("Errors") or []
            if errs:
                msg = "; ".join(e.get("Message", str(e)) for e in errs)
                if "too many" in msg.lower() or "exceeded" in msg.lower():
                    time.sleep(10 * (attempt + 1))
                    continue
                raise RuntimeError(f"Mouser API error: {msg}")
            return j
        raise RuntimeError("Mouser rate limited")

    def part(self, pn: str) -> list[dict]:
        key = f"mo:pn:{pn}"
        if (c := self.cache.get(key)) is not None:
            return c
        j = self._post("/api/v1/search/partnumber",
                       {"SearchByPartRequest": {"mouserPartNumber": pn, "partSearchOptions": "Exact"}})
        parts = (j.get("SearchResults") or {}).get("Parts") or []
        self.cache.put(key, parts)
        return parts

    def keyword(self, kw: str, records: int = 20, in_stock: bool = True) -> list[dict]:
        key = f"mo:kw:{kw}:{records}:{in_stock}"
        if (c := self.cache.get(key)) is not None:
            return c
        j = self._post("/api/v1/search/keyword", {"SearchByKeywordRequest": {
            "keyword": kw, "records": records, "startingRecord": 0,
            "searchOptions": "InStock" if in_stock else "None"}})
        parts = (j.get("SearchResults") or {}).get("Parts") or []
        self.cache.put(key, parts)
        return parts

    def offers_from_parts(self, parts: list[dict]) -> list[Offer]:
        out = []
        for p in parts:
            if not p.get("MouserPartNumber") or p.get("MouserPartNumber", "").upper() in ("N/A", "NOT ASSIGNED"):
                continue
            breaks, cur = [], ""
            for b in p.get("PriceBreaks") or []:
                pr = parse_price(b.get("Price"))
                if pr is not None:
                    breaks.append((int(b.get("Quantity", 1)), pr))
                    cur = b.get("Currency", cur)
            breaks.sort()
            stock = parse_int(p.get("AvailabilityInStock")) if p.get("AvailabilityInStock") else parse_int(
                p.get("Availability") if "stock" in str(p.get("Availability", "")).lower() else 0)
            lt = str(p.get("LeadTime") or "")
            lead_w = None
            if (m := re.search(r"(\d+)\s*day", lt, re.I)):
                lead_w = round(int(m.group(1)) / 7, 1)
            elif (m := re.search(r"(\d+)\s*week", lt, re.I)):
                lead_w = float(m.group(1))
            out.append(Offer(
                distributor=self.name, dist_pn=p.get("MouserPartNumber", ""), mpn=p.get("ManufacturerPartNumber", ""),
                manufacturer=p.get("Manufacturer", ""), description=p.get("Description", ""), stock=stock,
                moq=parse_int(p.get("Min")) or 1, mult=parse_int(p.get("Mult")) or 1, breaks=breaks, currency=cur,
                lead_weeks=lead_w, lifecycle=p.get("LifecycleStatus") or "", url=p.get("ProductDetailUrl", ""),
                packaging=", ".join(a.get("PackagingType", "") for a in (p.get("ProductAttributes") or [])
                                    if a.get("AttributeName") == "Packaging")))
            out[-1].__dict__["suggested_replacement"] = p.get("SuggestedReplacement") or ""
        return out

    def search_mpn(self, mpn: str) -> list[Offer]:
        offers = self.offers_from_parts(self.part(mpn))
        exact = [o for o in offers if norm_mpn(o.mpn) == norm_mpn(mpn)]
        return exact or offers[:0]


# --------------------------------------------------------------------------------------
# Selection logic
# --------------------------------------------------------------------------------------

STATUS_OK = "OK - in stock"
STATUS_PARTIAL = "Partial stock"
STATUS_NOSTOCK = "No stock"
STATUS_NOTFOUND = "Not found"
STATUS_NOPRICE = "No price"
STATUS_SKIPPED = "Needs data - skipped"
STATUS_SUGGEST = "Needs data - suggestion only"
STATUS_DRYRUN = "dry run"


def best_offer(offers: list[Offer], need: int, trusted: TrustedList, prefer_trusted: bool) -> tuple[Optional[Offer], str]:
    priced = [o for o in offers if o.ext_price_target is not None]
    if not offers:
        return None, STATUS_NOTFOUND
    if not priced:
        return max(offers, key=lambda o: o.stock), STATUS_NOPRICE
    full = [o for o in priced if o.stock >= o.order_qty]

    def key(o: Offer):
        lead = o.lead_weeks if o.lead_weeks is not None else 999
        t = 0 if (not prefer_trusted or trusted.match(o.manufacturer)) else 1
        return (t, o.ext_price_target, lead, -o.stock)

    if full:
        return min(full, key=key), STATUS_OK
    some = [o for o in priced if o.stock > 0]
    if some:
        return max(some, key=lambda o: (o.stock, -o.ext_price_target)), STATUS_PARTIAL
    return min(priced, key=lambda o: (o.lead_weeks if o.lead_weeks is not None else 999, o.ext_price_target)), STATUS_NOSTOCK


def cheapest_by_dist(offers: list[Offer], dist: str, trusted: Optional[TrustedList] = None,
                     prefer_trusted: bool = True) -> Optional[Offer]:
    """Representative offer per distributor: cheapest (trusted first) that covers the need from stock,
    else the one with most stock, else cheapest."""
    o = [x for x in offers if x.distributor == dist and x.ext_price_target is not None]
    if not o:
        o2 = [x for x in offers if x.distributor == dist]
        return max(o2, key=lambda x: x.stock) if o2 else None
    full = [x for x in o if x.stock >= x.order_qty]
    if full:
        def k(x):
            t = 0 if (not prefer_trusted or not trusted or trusted.match(x.manufacturer)) else 1
            return (t, x.ext_price_target)
        return min(full, key=k)
    stocked = [x for x in o if x.stock > 0]
    if stocked:
        return max(stocked, key=lambda x: x.stock)
    return min(o, key=lambda x: x.ext_price_target)


@dataclass
class LineResult:
    line: BomLine
    need: int
    offers: list[Offer] = field(default_factory=list)
    dk: Optional[Offer] = None
    mo: Optional[Offer] = None
    best: Optional[Offer] = None
    status: str = ""
    alt: Optional[Offer] = None
    alt_source: str = ""
    alt_note: str = ""
    errors: list[str] = field(default_factory=list)
    parametric: bool = False
    suggested: Optional[Offer] = None      # proposed part for a line with missing MPN/manufacturer
    suggest_source: str = ""

    def recommendation(self) -> tuple[str, Optional[Offer]]:
        b, a = self.best, self.alt
        if self.status == STATUS_SKIPPED:
            return "Fix missing data (see Needs Data sheet)", None
        if self.status == STATUS_SUGGEST:
            s_ = self.suggested
            return (f"Review suggested {s_.manufacturer} {s_.mpn} / alt "
                    f"{(self.alt.manufacturer + ' ' + self.alt.mpn) if self.alt else 'none'} - add MPN in Altium"), None
        if self.suggested and self.status == STATUS_OK and b is self.suggested:
            alt = f"; alt {self.alt.manufacturer} {self.alt.mpn}" if self.alt else ""
            risk = f"; lifecycle risk: {b.lifecycle}" if b.is_risky_lifecycle else ""
            return f"Buy {b.distributor} {b.dist_pn} (suggested {b.manufacturer} {b.mpn} - verify{alt}{risk})", b
        if self.status == STATUS_OK and b and not b.is_risky_lifecycle:
            if self.parametric:
                return f"Buy {b.distributor} {b.dist_pn} ({b.manufacturer} {b.mpn}) - generic match, check specs", b
            return f"Buy {b.distributor} {b.dist_pn}", b
        if a:
            return f"Use alternative {a.mpn} from {a.distributor}", a
        if self.status == STATUS_OK and b:
            return f"Buy {b.distributor} {b.dist_pn} (lifecycle risk: {b.lifecycle})", b
        if self.status == STATUS_PARTIAL and b:
            return f"Partial: {b.stock} of {self.need} in stock at {b.distributor} - split order or source elsewhere", b
        if self.status == STATUS_NOSTOCK and b:
            lead = f"{b.lead_weeks:g} wks" if b.lead_weeks is not None else "lead time unknown"
            return f"Backorder {b.distributor} {b.dist_pn} ({lead})", b
        return "Manual sourcing required", None


class Engine:
    def __init__(self, settings: dict, trusted: TrustedList, dk: Optional[DigiKey], mo: Optional[Mouser]):
        self.s, self.trusted, self.dk, self.mo = settings, trusted, dk, mo
        self.target = settings["currency"]
        self.fx = {k.upper(): float(v) for k, v in (settings.get("fx_rates_to_target") or {}).items()}

    def offers_for(self, mpn: str, mfr: str, supplier_pns: Optional[dict] = None, errors: Optional[list] = None) -> list[Offer]:
        offers: list[Offer] = []
        supplier_pns = supplier_pns or {}
        clients = [(c, k) for c, k in ((self.dk, "digikey"), (self.mo, "mouser")) if c and c.enabled]
        pending = []
        for client, skey in clients:
            try:
                got = client.search_mpn(mpn) if mpn else []
                if not got and supplier_pns.get(skey):
                    got = client.search_mpn(supplier_pns[skey])
                if got:
                    offers.extend(got)
                else:
                    pending.append(client)
            except Exception as e:  # noqa: BLE001
                if errors is not None:
                    errors.append(f"{client.name}: {e}")
        # no MPN, but one distributor resolved its own part number -> use that MPN at the other one
        if not mpn and offers and pending:
            derived = offers[0].mpn
            for client in pending:
                try:
                    offers.extend(client.search_mpn(derived))
                except Exception as e:  # noqa: BLE001
                    if errors is not None:
                        errors.append(f"{client.name}: {e}")
        if mfr:
            nm = norm_mfr(mfr)
            match = [o for o in offers if nm and (nm in norm_mfr(o.manufacturer) or norm_mfr(o.manufacturer) in nm)]
            if match:
                offers = match
        return offers

    def parametric_offers(self, spec: "PassiveSpec", errors: list, exclude: Optional[set] = None) -> list[Offer]:
        """In-stock offers from both distributors whose description matches the passive spec."""
        dk_kw, mo_kw = passive_keywords(spec)
        offs: list[Offer] = []
        if self.dk and self.dk.enabled:
            try:
                offs += self.dk.offers_from_products(self.dk.keyword(dk_kw, limit=50, in_stock=True).get("Products") or [])
            except Exception as e:  # noqa: BLE001
                errors.append(f"Digi-Key parametric search: {e}")
        if self.mo and self.mo.enabled:
            try:
                offs += self.mo.offers_from_parts(self.mo.keyword(mo_kw, 50, True))
            except Exception as e:  # noqa: BLE001
                errors.append(f"Mouser parametric search: {e}")
        exclude = exclude or set()
        return [o for o in offs if norm_mpn(o.mpn) not in exclude and offer_matches_spec(o, spec)]

    def price(self, offers: list[Offer], need: int):
        for o in offers:
            o.price_for(need, self.fx, self.target)

    def run_line(self, ln: BomLine, build_qty: int, attrition: float) -> LineResult:
        qpb = ln.qty_per_board if ln.qty_per_board is not None else 1
        need = int(math.ceil(qpb * build_qty * (1 + attrition / 100.0)))
        res = LineResult(line=ln, need=need)
        if need <= 0:
            res.status = "Qty 0 - skipped"
            return res
        if ln.skip_reason and not ln.wants_suggestion:
            res.status = STATUS_SKIPPED
            return res
        if ln.skip_reason:
            # strict: don't cost it, but still propose a part + alternative for the engineer to review
            if ln.mpn:
                res.offers = self.offers_for(ln.mpn, "", None, res.errors)
            elif ln.passive and ln.passive.usable:
                res.offers = self.parametric_offers(ln.passive, res.errors)
                res.parametric = True
            self.price(res.offers, need)
            self.suggest(res)
            res.status = STATUS_SUGGEST if res.suggested else STATUS_SKIPPED
            res.best = None
            return res
        if ln.mpn or ln.supplier_pns:
            res.offers = self.offers_for(ln.mpn, ln.manufacturer, ln.supplier_pns, res.errors)
        elif ln.passive and ln.passive.usable:
            res.offers = self.parametric_offers(ln.passive, res.errors)
            res.parametric = True
            ln.mpn_source = f"Value/package match: {ln.passive.describe()}"
        else:
            res.offers = self.offers_for(ln.design_item_id, "", None, res.errors)
            ln.mpn_source = "Design Item ID search (no MPN) - verify"
        self.price(res.offers, need)
        pt = self.s.get("prefer_trusted_for_best", True)
        res.dk = cheapest_by_dist(res.offers, "Digi-Key", self.trusted, pt)
        res.mo = cheapest_by_dist(res.offers, "Mouser", self.trusted, pt)
        res.best, res.status = best_offer(res.offers, need, self.trusted, self.s.get("prefer_trusted_for_best", True))
        if ln.wants_suggestion:
            self.suggest(res)
            if res.suggested:
                res.best, res.status = res.suggested, STATUS_OK
                pt = self.s.get("prefer_trusted_for_best", True)
                res.dk = cheapest_by_dist(res.offers, "Digi-Key", self.trusted, pt)
                res.mo = cheapest_by_dist(res.offers, "Mouser", self.trusted, pt)
                return res
        lifecycle_risk = res.best is not None and res.best.is_risky_lifecycle
        if res.status != STATUS_OK or lifecycle_risk:
            self.find_alternative(res)
            if lifecycle_risk and not res.alt_note:
                res.alt_note = f"Lifecycle: {res.best.lifecycle}"
        return res

    def description_offers(self, res: LineResult, exclude: set) -> list[Offer]:
        """In-stock, trusted-manufacturer offers found by searching the line's description.
        If the line names a package size, results must have the same one."""
        ln = res.line
        text = ln.description or ln.comment
        if not text or len(text) < 4:
            return []
        pkg = find_package(ln.description, ln.comment, ln.params.get("Footprint", ""), ln.design_item_id)
        offs: list[Offer] = []
        if self.dk and self.dk.enabled:
            try:
                offs += self.dk.offers_from_products(self.dk.keyword(text, limit=25, in_stock=True).get("Products") or [])
            except Exception as e:  # noqa: BLE001
                res.errors.append(f"Digi-Key description search: {e}")
        if self.mo and self.mo.enabled:
            try:
                offs += self.mo.offers_from_parts(self.mo.keyword(text, 25, True))
            except Exception as e:  # noqa: BLE001
                res.errors.append(f"Mouser description search: {e}")
        out = []
        for o in offs:
            if norm_mpn(o.mpn) in exclude or not self.trusted.match(o.manufacturer):
                continue
            if pkg and find_package(o.description) not in ("", pkg):
                continue
            out.append(o)
        return out

    def suggest(self, res: LineResult) -> None:
        """For lines with no MPN (or no manufacturer): propose a part and an alternative from a
        different manufacturer, both able to ship the full quantity from stock."""
        ln, need = res.line, res.need
        pools: list[tuple[list[Offer], str]] = []
        if res.offers:
            basis = ("same MPN, any manufacturer" if ln.mpn else
                     f"value/package match: {ln.passive.describe()}" if res.parametric and ln.passive else
                     "Design Item ID match")
            pools.append((res.offers, basis))
        if ln.passive and ln.passive.usable and not res.parametric and not ln.mpn:
            offs = self.parametric_offers(ln.passive, res.errors)
            self.price(offs, need)
            pools.append((offs, f"value/package match: {ln.passive.describe()}"))
        cands: list[tuple[Offer, str]] = []
        for offs, basis in pools:
            cands += [(o, basis) for o in offs if o.ext_price_target is not None and o.stock >= o.order_qty]
        if all(c[0].is_risky_lifecycle for c in cands) and (ln.passive is None or not ln.passive.usable):
            offs = self.description_offers(res, exclude={norm_mpn(ln.mpn)} if ln.mpn else set())
            self.price(offs, need)
            cands += [(o, "description match") for o in offs
                      if o.ext_price_target is not None and o.stock >= o.order_qty]
        if not cands:
            res.alt_note = "No in-stock part found to suggest - manual sourcing needed"
            return
        # obsolete / EOL / NRND parts are only suggested when no active part is in stock
        active = [c for c in cands if not c[0].is_risky_lifecycle]
        if active:
            cands = active
        pt = self.s.get("prefer_trusted_for_best", True)

        def key(c):
            o = c[0]
            return (0 if (not pt or self.trusted.match(o.manufacturer)) else 1, o.ext_price_target,
                    o.lead_weeks if o.lead_weeks is not None else 999)

        cands.sort(key=key)
        # one entry per manufacturer+MPN (cheapest distributor offer wins)
        seen, uniq = set(), []
        for c in cands:
            k = (norm_mfr(c[0].manufacturer), norm_mpn(c[0].mpn))
            if k not in seen:
                seen.add(k)
                uniq.append(c)
        res.suggested, res.suggest_source = uniq[0]
        first_mfr = norm_mfr(res.suggested.manufacturer)
        alt = next((c for c in uniq[1:] if norm_mfr(c[0].manufacturer) != first_mfr), None) \
            or (uniq[1] if len(uniq) > 1 else None)
        if alt:
            res.alt, res.alt_source = alt[0], f"Second suggestion ({alt[1]})"
            res.alt_note = ("Different manufacturer" if norm_mfr(alt[0].manufacturer) != first_mfr
                            else "Same manufacturer - no other maker found in stock") + " - verify before use"
            if not self.trusted.match(alt[0].manufacturer):
                res.alt_note += "; NOT on trusted list"
        else:
            res.alt_note = "Only one in-stock match found"
        if res.suggested.is_risky_lifecycle:
            res.alt_note += f"; suggested part lifecycle: {res.suggested.lifecycle} (no active part in stock)"
        ln.mpn_source = f"SUGGESTED ({res.suggest_source}) - verify"
        if res.suggest_source == "description match":
            res.alt_note += "; description-based: check form/fit/function & footprint"

    def find_alternative(self, res: LineResult) -> None:
        need = res.need
        tried: set[str] = {norm_mpn(res.line.mpn)}
        cands: list[tuple[Offer, str]] = []
        maxn = int(self.s.get("max_alternatives_checked", 6))

        def consider(mpn: str, mfr: str, source: str):
            if len(tried) > maxn + 1 or not mpn or norm_mpn(mpn) in tried:
                return
            tried.add(norm_mpn(mpn))
            offs = self.offers_for(mpn, mfr, errors=res.errors)
            self.price(offs, need)
            b, st = best_offer(offs, need, self.trusted, True)
            if b and st == STATUS_OK:
                cands.append((b, source))

        # 1) other manufacturer choices already in the BomDoc
        for mfr, mpn in res.line.alt_choices:
            consider(mpn, mfr, "BomDoc alternate part choice")
        # 2) Digi-Key substitutes
        if self.dk and self.dk.enabled:
            dkpns = [o.dist_pn for o in res.offers if o.distributor == "Digi-Key" and o.dist_pn]
            if dkpns:
                try:
                    subs = self.dk.substitutions(dkpns[0])
                except Exception as e:  # noqa: BLE001
                    subs = []
                    res.errors.append(f"Digi-Key substitutions: {e}")
                subs.sort(key=lambda x: 0 if self.trusted.match((x.get("Manufacturer") or {}).get("Name", "")) else 1)
                for sub in subs:
                    consider(sub.get("ManufacturerProductNumber", ""), (sub.get("Manufacturer") or {}).get("Name", ""),
                             f"Digi-Key substitute ({sub.get('SubstituteType', '')})".replace(" ()", ""))
        # 3) Mouser suggested replacement
        for o in res.offers:
            rep = o.__dict__.get("suggested_replacement")
            if rep:
                consider(rep, "", "Mouser suggested replacement")
        # 4) Generic passive: value/package match (same spec, any trusted manufacturer)
        if not cands and not res.parametric:
            spec = res.line.passive or build_passive_spec(res.line)
            if spec and spec.usable:
                offs = self.parametric_offers(spec, res.errors, exclude=tried)
                self.price(offs, need)
                b, st = best_offer(offs, need, self.trusted, True)
                if b and st == STATUS_OK:
                    cands.append((b, f"Value/package match ({spec.describe()})"))
        # 5) Description keyword search (trusted manufacturers, in stock) - needs engineering review
        if not cands:
            desc = next((o.description for o in res.offers if o.distributor == "Digi-Key" and o.description), "") \
                or next((o.description for o in res.offers if o.description), "") or res.line.description
            if desc and self.dk and self.dk.enabled:
                try:
                    j = self.dk.keyword(desc, limit=20, in_stock=True)
                    offs = self.dk.offers_from_products(j.get("Products") or [])
                    offs = [o for o in offs if norm_mpn(o.mpn) not in tried and self.trusted.match(o.manufacturer)]
                    self.price(offs, need)
                    b, st = best_offer(offs, need, self.trusted, True)
                    if b and st == STATUS_OK:
                        cands.append((b, "Digi-Key keyword match on description"))
                except Exception as e:  # noqa: BLE001
                    res.errors.append(f"Digi-Key keyword alt search: {e}")
            if not cands and desc and self.mo and self.mo.enabled:
                try:
                    offs = self.mo.offers_from_parts(self.mo.keyword(desc, 20, True))
                    offs = [o for o in offs if norm_mpn(o.mpn) not in tried and self.trusted.match(o.manufacturer)]
                    self.price(offs, need)
                    b, st = best_offer(offs, need, self.trusted, True)
                    if b and st == STATUS_OK:
                        cands.append((b, "Mouser keyword match on description"))
                except Exception as e:  # noqa: BLE001
                    res.errors.append(f"Mouser keyword alt search: {e}")
        if cands:
            cands.sort(key=lambda c: (0 if self.trusted.match(c[0].manufacturer) else 1,
                                      0 if "keyword" not in c[1] else 1, c[0].ext_price_target))
            res.alt, res.alt_source = cands[0]
            if res.alt_source.startswith("Value/package"):
                res.alt_note = "Same value/package/ratings from description - check specs & footprint"
            elif "keyword" in res.alt_source:
                res.alt_note = "Description-based match: VERIFY form/fit/function & footprint before use"
            else:
                res.alt_note = "Verify footprint/specs before substituting"
        else:
            res.alt_note = "No in-stock alternative found - manual sourcing needed"


# --------------------------------------------------------------------------------------
# Excel output
# --------------------------------------------------------------------------------------

def write_xlsx(path: Path, results: list[LineResult], meta: dict, warnings: list[str], trusted: TrustedList):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    cur = meta["currency"]
    wb = Workbook()
    ws = wb.active
    ws.title = "Costed BOM"

    groups = [
        ("BOM (from ActiveBOM)", "305496", ["Line", "Designators", "Qty / Board", "Qty Source", "Required Qty",
                                            "Description", "Comment", "Manufacturer", "MPN", "MPN Source",
                                            "Trusted Mfr", "Data Issues"]),
        ("Digi-Key", "C8102E", ["DK Part No.", "DK Mfr / MPN", "DK Stock", f"DK Unit ({cur})", f"DK Ext. Cost ({cur})",
                                "DK Order Qty", "DK MOQ", "DK Lead (wks)", "DK Lifecycle", "DK Link"]),
        ("Mouser", "1F5FA6", ["Mouser Part No.", "Mouser Mfr / MPN", "Mouser Stock", f"Mouser Unit ({cur})", f"Mouser Ext. Cost ({cur})",
                              "Mouser Order Qty", "Mouser MOQ", "Mouser Lead (wks)", "Mouser Lifecycle", "Mouser Link"]),
        ("Best Option", "2E7D32", ["Best Distributor", "Best Part No.", f"Best Unit ({cur})",
                                   f"Best Ext. Cost ({cur})", "Stock Status", "Saving vs Other",
                                   "Recommendation", f"Planned Ext. Cost ({cur})"]),
        ("Alternative (when no stock / EOL)", "B26A00", ["Alt Manufacturer", "Alt MPN", "Alt Trusted",
                                                         "Alt Distributor", "Alt Dist. Part No.", "Alt Stock",
                                                         f"Alt Unit ({cur})", f"Alt Ext. Cost ({cur})",
                                                         "Alt Lead (wks)", "Alt Source", "Alt Note", "Alt Link"]),
        ("Notes", "616161", ["Notes / Errors"]),
    ]
    thin = Side(style="thin", color="BFBFBF")
    col = 1
    headers = []
    for title, color, cols in groups:
        ws.cell(row=1, column=col, value=title)
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + len(cols) - 1)
        c = ws.cell(row=1, column=col)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(horizontal="center")
        for i, h in enumerate(cols):
            hc = ws.cell(row=2, column=col + i, value=h)
            hc.font = Font(bold=True, color="FFFFFF")
            hc.fill = PatternFill("solid", fgColor=color)
            hc.alignment = Alignment(wrap_text=True, vertical="center")
            headers.append(h)
        col += len(cols)

    def o_cells(o: Optional[Offer]):
        if not o:
            return ["", "", "", None, None, None, None, None, "", ""]
        return [o.dist_pn, f"{o.manufacturer} {o.mpn}".strip(), o.stock, _r(o.unit_price_target), _r(o.ext_price_target, 2), o.order_qty, o.moq,
                o.lead_weeks, o.lifecycle, o.url]

    status_fill = {STATUS_OK: "C8E6C9", STATUS_PARTIAL: "FFE0B2", STATUS_NOSTOCK: "FFCDD2",
                   STATUS_NOTFOUND: "E0E0E0", STATUS_NOPRICE: "E0E0E0", STATUS_SKIPPED: "FFF59D",
                   STATUS_SUGGEST: "FFF59D"}
    r = 3
    for res in results:
        ln, b, a = res.line, res.best, res.alt
        saving = None
        if res.dk and res.mo and res.dk.ext_price_target is not None and res.mo.ext_price_target is not None \
                and res.status == STATUS_OK and res.dk.stock >= res.dk.order_qty and res.mo.stock >= res.mo.order_qty:
            saving = _r(abs(res.dk.ext_price_target - res.mo.ext_price_target), 2)
        sug = res.suggested
        mfr_shown = ln.manufacturer or (sug.manufacturer if sug else b.manufacturer if b else "")
        notes = list(ln.notes) + res.errors
        for o in (res.dk, res.mo):
            if o and o.fx_note and "NO FX" in o.fx_note:
                notes.append(f"{o.distributor}: {o.fx_note}")
        if ln.action and not ln.skip_reason:
            notes.insert(0, ln.action)
        if ln.skip_reason:
            notes.insert(0, ln.skip_reason)
        mpn_shown = ln.mpn or (sug.mpn if sug else b.mpn if b and b.ext_price_target is not None else "")
        row = [ln.index, ", ".join(ln.designators), ln.qty_per_board if ln.qty_per_board is not None else 1,
               ln.qty_source or "assumed", res.need, ln.description, ln.comment, mfr_shown, mpn_shown, ln.mpn_source,
               ("Yes" if trusted.match(mfr_shown) else "No") if mfr_shown else "Unknown",
               f"{len(ln.issues)} - see Needs Data" if ln.issues else ""]
        row += o_cells(res.dk) + o_cells(res.mo)
        row += [b.distributor if b and b.ext_price_target is not None else "", b.dist_pn if b else "",
                _r(b.unit_price_target) if b else None, _r(b.ext_price_target, 2) if b else None, res.status, saving]
        rec_txt, rec_o = res.recommendation()
        row += [rec_txt, _r(rec_o.ext_price_target, 2) if rec_o else None]
        if a:
            row += [a.manufacturer, a.mpn, "Yes" if trusted.match(a.manufacturer) else "No", a.distributor, a.dist_pn,
                    a.stock, _r(a.unit_price_target), _r(a.ext_price_target, 2), a.lead_weeks, res.alt_source,
                    res.alt_note, a.url]
        else:
            row += ["", "", "", "", "", None, None, None, None, "", res.alt_note, ""]
        row += ["; ".join(notes)]
        for ci, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=ci, value=v)
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            h = headers[ci - 1]
            if "Unit (" in h:
                cell.number_format = "#,##0.0000"
            elif "Ext. Cost" in h or h == "Saving vs Other":
                cell.number_format = "#,##0.00"
            elif h.endswith("Link") and v:
                cell.hyperlink = v
                cell.value = "open"
                cell.font = Font(color="0563C1", underline="single")
        st_col = headers.index("Stock Status") + 1
        ws.cell(row=r, column=st_col).fill = PatternFill("solid", fgColor=status_fill.get(res.status, "FFFFFF"))
        tcol = headers.index("Trusted Mfr") + 1
        if ws.cell(row=r, column=tcol).value == "No":
            ws.cell(row=r, column=tcol).fill = PatternFill("solid", fgColor="FFF9C4")
        if ln.issues:
            ws.cell(row=r, column=headers.index("Data Issues") + 1).fill = PatternFill("solid", fgColor="FFF59D")
        r += 1
    last = r - 1
    ws.freeze_panes = "C3"
    widths = {"Description": 34, "Comment": 14, "Designators": 22, "MPN": 22, "Manufacturer": 18, "Notes / Errors": 50,
              "Alt Note": 36, "Recommendation": 40, "Data Issues": 16, "DK Mfr / MPN": 26, "Mouser Mfr / MPN": 26, "Alt Source": 26, "Alt MPN": 20, "Alt Manufacturer": 16, "MPN Source": 16}
    for i, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = widths.get(h, 13 if "Part No" not in h else 20)
    ws.row_dimensions[2].height = 32
    if last >= 3:
        ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}{last}"

    # ---- Summary sheet
    sm = wb.create_sheet("Summary")
    L = lambda h: get_column_letter(headers.index(h) + 1)  # noqa: E731
    rng = lambda h: f"'Costed BOM'!{L(h)}3:{L(h)}{max(last, 3)}"  # noqa: E731
    rows = [
        ("Project BomDoc", meta["bomdoc"]),
        ("Build quantity (boards)", meta["build_qty"]),
        ("Attrition / overage %", meta["attrition"]),
        ("Currency", cur),
        ("Distributor(s) queried", meta.get("distributor", "")),
        ("Run at", meta["run_at"]),
        ("BOM lines", len(results)),
        ("", ""),
        ("Lines fully in stock (best option)", f'=COUNTIF({rng("Stock Status")},"{STATUS_OK}")'),
        ("Lines partial stock", f'=COUNTIF({rng("Stock Status")},"{STATUS_PARTIAL}")'),
        ("Lines no stock", f'=COUNTIF({rng("Stock Status")},"{STATUS_NOSTOCK}")'),
        ("Lines not found", f'=COUNTIF({rng("Stock Status")},"{STATUS_NOTFOUND}")'),
        ("Lines with an alternative proposed", f'=COUNTIF({rng("Alt MPN")},"?*")'),
        ("Lines from non-trusted manufacturers", f'=COUNTIF({rng("Trusted Mfr")},"No")'),
        ("Lines with missing BOM data (see Needs Data)", f'=COUNTIF({rng("Data Issues")},"?*")'),
        ("Lines not costed for missing data (strict mode)", f'=COUNTIF({rng("Stock Status")},"Needs data*")'),
        ("Generic passives matched by value/package", sum(1 for x in results if x.parametric)),
        ("Lines with a suggested part (no MPN / manufacturer)", sum(1 for x in results if x.suggested)),
        ("", ""),
        (f"Planned total - best option, or alternative where no stock ({cur})",
         f'=SUM({rng(f"Planned Ext. Cost ({cur})")})'),
        (f"Planned cost per board ({cur})", "=IFERROR(B{PLANNED}/B2,0)"),
        (f"Best-mix total, original parts only ({cur})", f'=SUM({rng(f"Best Ext. Cost ({cur})")})'),
        (f"Best-mix spend at Digi-Key ({cur})",
         f'=SUMIF({rng("Best Distributor")},"Digi-Key",{rng(f"Best Ext. Cost ({cur})")})'),
        (f"Best-mix spend at Mouser ({cur})",
         f'=SUMIF({rng("Best Distributor")},"Mouser",{rng(f"Best Ext. Cost ({cur})")})'),
        (f"All-Digi-Key total ({cur}) *", f'=SUM({rng(f"DK Ext. Cost ({cur})")})'),
        (f"All-Mouser total ({cur}) *", f'=SUM({rng(f"Mouser Ext. Cost ({cur})")})'),
        (f"Alternatives total ({cur})", f'=SUM({rng(f"Alt Ext. Cost ({cur})")})'),
        ("", ""),
        ("* single-distributor totals only include lines that distributor lists; check stock columns.", ""),
        ("Prices exclude shipping, duties/VAT and Digi-Reel/reeling fees.", ""),
    ]
    rows.insert(2, ("Mode", "strict (missing data not guessed)" if meta.get("strict") else "normal"))
    planned_row = next(i for i, (k, _) in enumerate(rows, 1) if k.startswith("Planned total"))
    rows = [(k, v.replace("{PLANNED}", str(planned_row)) if isinstance(v, str) else v) for k, v in rows]
    for i, (k, v) in enumerate(rows, 1):
        sm.cell(row=i, column=1, value=k).font = Font(bold=k.startswith("Planned"))
        c = sm.cell(row=i, column=2, value=v)
        if isinstance(v, str) and v.startswith(("=SUM", "=IFERROR")):
            c.number_format = "#,##0.00"
    sm.column_dimensions["A"].width = 48
    sm.column_dimensions["B"].width = 60

    # ---- Needs Data sheet
    nd = wb.create_sheet("Needs Data", 1)
    nd_hdr = ["Line", "Designators", "Design Item ID", "Comment", "Description", "Footprint", "Missing / Issues",
              "What the tool did", "Result",
              "Suggested Mfr", "Suggested MPN", "Suggested from", f"Suggested Unit ({cur})", "Suggested Stock",
              "Alt Mfr", "Alt MPN", "Alt from", f"Alt Unit ({cur})", "Alt Stock", "Basis / caution",
              "Suggested fix in Altium"]
    nd.append(nd_hdr)
    for i in range(1, len(nd_hdr) + 1):
        c = nd.cell(row=1, column=i)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="8D6E00")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for res in results:
        ln = res.line
        if not ln.issues:
            continue
        result = res.status
        if res.best and res.best.ext_price_target is not None and res.status != STATUS_SKIPPED:
            result += f": {res.best.manufacturer} {res.best.mpn} @ {res.best.distributor}"
        if res.alt:
            result += f" | alt {res.alt.manufacturer} {res.alt.mpn}"
        sg = res.suggested
        al = res.alt if sg else None
        fix = "\n".join(dict.fromkeys(ln.fixes))
        if sg:
            fix = (f"Set 'Manufacturer 1' = {sg.manufacturer}, 'Manufacturer Part Number 1' = {sg.mpn} "
                   f"(after checking it)\n") + fix
        nd.append([ln.index, ", ".join(ln.designators), ln.design_item_id, ln.comment, ln.description,
                   ln.params.get("Footprint", ""), "\n".join(ln.issues), ln.action or "-", result,
                   sg.manufacturer if sg else "", sg.mpn if sg else "",
                   f"{sg.distributor} {sg.dist_pn}" if sg else "", _r(sg.unit_price_target) if sg else None,
                   sg.stock if sg else None,
                   al.manufacturer if al else "", al.mpn if al else "",
                   f"{al.distributor} {al.dist_pn}" if al else "", _r(al.unit_price_target) if al else None,
                   al.stock if al else None,
                   (res.suggest_source + ("; " + res.alt_note if res.alt_note else "")) if sg else res.alt_note,
                   fix])
        for c in nd[nd.max_row]:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    if nd.max_row == 1:
        nd.append(["", "", "", "", "", "", "No missing data found"])
    for i, w in enumerate([6, 18, 20, 14, 30, 18, 46, 34, 40, 18, 22, 24, 12, 10, 18, 22, 24, 12, 10, 40, 50], 1):
        nd.column_dimensions[get_column_letter(i)].width = w
    nd.freeze_panes = "B2"

    # ---- Notes sheet
    ns = wb.create_sheet("Run Notes")
    ns.append(["Run warnings / assumptions"])
    ns["A1"].font = Font(bold=True)
    for w in warnings:
        ns.append([w])
    ns.column_dimensions["A"].width = 140
    write_bom_summary(wb, results, meta)
    wb.save(path)


def best_choice(res: LineResult) -> tuple[Optional[Offer], str]:
    """The part the tool would buy for this line, plus a short note."""
    if res.status == STATUS_DRYRUN:
        return None, "Dry run - not queried"
    if res.status == STATUS_SUGGEST and res.suggested:
        note = "Suggestion only (strict mode) - not costed"
        if res.suggested.is_risky_lifecycle:
            note += f"; lifecycle risk: {res.suggested.lifecycle}"
        return res.suggested, note
    rec_txt, rec_o = res.recommendation()
    if rec_o is None:
        return None, rec_txt
    ln = res.line
    same = bool(ln.mpn) and norm_mpn(rec_o.mpn) == norm_mpn(ln.mpn)
    if res.suggested is rec_o:
        note = ("Manufacturer chosen (none in BomDoc) - verify" if ln.mpn
                else "Suggested (no MPN in BomDoc) - verify")
    elif res.status == STATUS_OK and same:
        note = "BomDoc part - in stock"
    elif rec_o is res.alt:
        note = f"Alternative ({res.status.lower()} for BomDoc part) - verify"
    elif res.parametric:
        note = "Generic value/package match - verify"
    elif res.status == STATUS_OK:
        note = "In stock"
    else:
        note = rec_txt
    if rec_o.is_risky_lifecycle and "lifecycle" not in note.lower():
        note += f"; lifecycle risk: {rec_o.lifecycle}"
    if not ln.mpn and ln.supplier_pns:
        note += "; BomDoc had only " + ", ".join(f"{k} PN {v}" for k, v in ln.supplier_pns.items())
    return rec_o, note


def write_bom_summary(wb, results: list[LineResult], meta: dict) -> None:
    """First sheet: BOM in the Sportable layout (designators, description, quantities, two
    manufacturer/MPN pairs - BomDoc values and the tool's best choice - and costing)."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    cur, build, att = meta["currency"], meta["build_qty"], meta["attrition"]
    ws = wb.create_sheet("BOM Summary", 0)
    wb.active = 0
    att_txt = f" + {att:g}%" if att else ""
    headers = ["Designator", "Description", "Quantity", f"QTY {build}{att_txt}",
               "Manufacturer 1", "Manufacturer Part Number 1", "Manufacturer 2", "Manufacturer Part Number 2",
               "Distributor", "Distributor Part Number", "Order Qty", f"Unit Price ({cur})", f"Ext. Price ({cur})",
               "Stock", "Lead (wks)", "Note"]
    font = Font(name="Tahoma", size=10)
    bold = Font(name="Tahoma", size=10, bold=True)
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="D3D3D3")
    diff_fill = PatternFill("solid", fgColor="FFF2CC")    # best choice differs from BomDoc
    warn_fill = PatternFill("solid", fgColor="F8CBAD")    # nothing to buy / not costed
    wrap = Alignment(wrap_text=True, vertical="center")
    centre = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = font, hdr_fill, wrap, border
    ws.row_dimensions[1].height = 26.4

    def first_des(res: LineResult):
        return _natural_key(res.line.designators[0]) if res.line.designators else [chr(126)]

    r = 2
    for res in sorted(results, key=first_des):
        ln = res.line
        o, note = best_choice(res)
        qpb = ln.qty_per_board if ln.qty_per_board is not None else 1
        if ln.qty_per_board is None:
            note += "; qty/board assumed 1"
        order_qty = o.order_qty if o and o.ext_price_target is not None else None
        costed = o is not None and res.status != STATUS_SUGGEST and o.ext_price_target is not None
        row = [", ".join(ln.designators), ln.description or ln.comment, qpb,
               f"=C{r}*{build}+ROUNDUP(C{r}*{build}*{att / 100:g},0)" if att else f"=C{r}*{build}",
               ln.manufacturer, ln.mpn,
               o.manufacturer if o else "", o.mpn if o else "",
               o.distributor if o else "", o.dist_pn if o else "", order_qty,
               _r(o.unit_price_target) if costed else None,
               f"=K{r}*L{r}" if costed else None,
               o.stock if o else None, o.lead_weeks if o else None, note]
        for ci, v in enumerate(row, 1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font, c.border = font, border
            c.alignment = centre if ci in (3, 4, 11, 14, 15) else wrap
            if ci == 12:
                c.number_format = "#,##0.0000"
            elif ci == 13:
                c.number_format = "#,##0.00"
        # red = nothing that can ship the full order qty from stock, or not costed
        can_ship = costed and o.order_qty is not None and o.stock >= o.order_qty
        if res.status == STATUS_DRYRUN:
            pass
        elif not can_ship:
            for ci in (7, 8, 16):
                ws.cell(row=r, column=ci).fill = warn_fill
        elif not ln.mpn or norm_mpn(o.mpn) != norm_mpn(ln.mpn):
            for ci in (7, 8):
                ws.cell(row=r, column=ci).fill = diff_fill
        if o is not None and o.url:
            c = ws.cell(row=r, column=10)
            c.hyperlink = o.url
            c.font = Font(name="Tahoma", size=10, color="0563C1", underline="single")
        ws.row_dimensions[r].height = 26.4
        r += 1
    last = r - 1
    # totals
    ws.cell(row=r, column=12, value="Total").font = bold
    t = ws.cell(row=r, column=13, value=f"=SUM(M2:M{max(last, 2)})")
    t.font, t.number_format = bold, "#,##0.00"
    ws.cell(row=r + 1, column=12, value="Per board").font = bold
    pb = ws.cell(row=r + 1, column=13, value=f"=IFERROR(M{r}/{build},0)")
    pb.font, pb.number_format = bold, "#,##0.00"
    ws.cell(row=r + 3, column=1, value=(
        "Manufacturer 1 / MPN 1 = values in the BomDoc.  Manufacturer 2 / MPN 2 = the tool's best choice "
        "(cheapest in-stock option, trusted manufacturers first). Yellow = best choice differs from the BomDoc; "
        "red = nothing suitable in stock or not costed. Prices exclude shipping, duties/VAT.")).font = \
        Font(name="Tahoma", size=9, italic=True)
    widths = [79, 62, 12, 13, 26, 28, 26, 28, 12, 26, 10, 13, 14, 10, 10, 48]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(last, 1)}"


def _r(v: Optional[float], nd: int = 4):
    return None if v is None else round(v, nd)


# --------------------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------------------

def main(argv: Optional[list[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Cost an Altium ActiveBOM against Digi-Key and Mouser")
    ap.add_argument("bomdoc", help="Path to the .BomDoc file")
    ap.add_argument("--build-qty", type=int, required=True, help="Number of boards to build")
    ap.add_argument("--attrition", type=float, default=0.0, help="Extra %% to order per line (default 0)")
    ap.add_argument("--prjpcb", help="Path to .PrjPcb (default: auto-detect next to the BomDoc)")
    ap.add_argument("--quantities", help="Optional ActiveBOM/Report Manager export (csv/xlsx) to take quantities from")
    ap.add_argument("--out", help="Output .xlsx (default: <BomDoc name>_costed[_DigiKey|_Mouser]_<YYYYMMDD_HHMMSS>.xlsx "
                                  "in the output folder)")
    ap.add_argument("--out-dir", help="Folder to save the costed .xlsx in, created if missing "
                                      "(default: settings.json 'output_dir', else next to the BomDoc). "
                                      "A bare --out file name is placed in this folder.")
    ap.add_argument("--config", help="settings.json path (default: config/settings.json next to this script)")
    ap.add_argument("--trusted", help="trusted_manufacturers.json path")
    ap.add_argument("--no-cache", action="store_true", help="Ignore and don't write the API cache")
    ap.add_argument("--dry-run", action="store_true", help="Parse BomDoc + quantities only; no API calls")
    ap.add_argument("--strict", action="store_true",
                    help="Don't guess: skip lines with no MPN (unless a complete generic passive spec) "
                         "or no manufacturer; list them on the Needs Data sheet")
    ap.add_argument("--distributor", type=lambda v: parse_distributor(v) or v, choices=DISTRIBUTOR_CHOICES,
                    help="Distributor(s) to query: digikey, mouser or both "
                         "(default: settings.json 'default_distributor', else both)")
    ap.add_argument("--only-digikey", action="store_true", help="Same as --distributor digikey")
    ap.add_argument("--only-mouser", action="store_true", help="Same as --distributor mouser")
    args = ap.parse_args(argv)
    if args.only_digikey and args.only_mouser:
        ap.error("--only-digikey and --only-mouser are mutually exclusive")
    flag_choice = "digikey" if args.only_digikey else "mouser" if args.only_mouser else None
    if args.distributor and flag_choice and args.distributor != flag_choice:
        ap.error(f"--distributor {args.distributor} conflicts with --only-{flag_choice}")

    bomdoc = Path(args.bomdoc).expanduser().resolve()
    if not bomdoc.exists():
        print(f"BomDoc not found: {bomdoc}", file=sys.stderr)
        return 2
    settings = load_settings(args.config)
    distributor = args.distributor or flag_choice
    if distributor is None:
        distributor = parse_distributor(settings.get("default_distributor"))
        if distributor is None:
            print(f"Ignoring invalid default_distributor {settings.get('default_distributor')!r} in settings; "
                  "using both.", file=sys.stderr)
            distributor = "both"
    use_dk, use_mo = distributor in ("both", "digikey"), distributor in ("both", "mouser")
    print(f"Distributor(s): {DISTRIBUTOR_LABELS[distributor]}")
    trusted = TrustedList(Path(args.trusted) if args.trusted else HERE / "config" / "trusted_manufacturers.json")
    warnings: list[str] = []

    header, lines = parse_bomdoc(bomdoc)
    print(f"Parsed {len(lines)} BOM lines from {bomdoc.name}")
    if not lines:
        print("No CatalogItem records found - is this an ActiveBOM .BomDoc saved by Altium 18+?", file=sys.stderr)
        return 3

    # Quantities
    if args.quantities:
        warnings += assign_quantities_from_export(lines, Path(args.quantities))
    else:
        prj = find_prjpcb(bomdoc, args.prjpcb)
        if prj and prj.exists():
            try:
                sch = schdocs_from_prjpcb(prj)
                comps, w = schematic_components(sch)
                warnings += w
                warnings += assign_quantities_from_schematics(lines, comps)
                print(f"Read {len(comps)} placed components from {len(sch)} schematic(s) in {prj.name}")
            except ImportError:
                warnings.append("olefile not installed - cannot read binary SchDocs (pip install olefile). "
                                "Quantities assumed 1; or pass --quantities <ActiveBOM export>.")
            except Exception as e:  # noqa: BLE001
                warnings.append(f"Schematic quantity extraction failed: {e}")
        else:
            warnings.append("No .PrjPcb found next to the BomDoc - quantities assumed 1. "
                            "Pass --prjpcb or --quantities.")
    analyse_missing_data(lines, args.strict)
    needs = [ln for ln in lines if ln.issues]
    if needs:
        warnings.append(f"{len(needs)} lines have missing BOM data - see the Needs Data sheet"
                        + (f" ({sum(1 for l in needs if l.skip_reason)} skipped in strict mode)" if args.strict else ""))
    unknown = [ln for ln in lines if ln.qty_per_board is None]
    if unknown:
        warnings.append(f"{len(unknown)} lines have no quantity (assumed 1/board): "
                        + ", ".join(f"#{l.index} {l.mpn or l.design_item_id}" for l in unknown[:30]))
    warnings.append("Multi-channel / repeated sheets and assembly variants are NOT expanded; check quantities "
                    "for those designs against Altium's own BOM.")

    dist_tag = {"digikey": "_DigiKey", "mouser": "_Mouser"}.get(distributor, "")
    out_dir_setting = args.out_dir or settings.get("output_dir") or ""
    out_dir = (Path(os.path.expandvars(out_dir_setting)).expanduser().resolve()
               if str(out_dir_setting).strip() else None)
    if args.out:
        out = Path(args.out).expanduser()
        # A bare file name goes into the output folder; a path with its own folder is used as given.
        if out_dir is not None and not out.is_absolute() and out.parent == Path("."):
            out = out_dir / out
    else:
        out = (out_dir or bomdoc.parent) / f"{bomdoc.stem}_costed{dist_tag}_{_dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"
    out = out.resolve()
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        print(f"Cannot create output folder {out.parent}: {e}", file=sys.stderr)
        return 2
    if out_dir is not None:
        print(f"Output folder: {out.parent}")
    meta = {"bomdoc": str(bomdoc), "build_qty": args.build_qty, "attrition": args.attrition,
            "currency": settings["currency"], "strict": args.strict, "distributor": DISTRIBUTOR_LABELS[distributor], "run_at": _dt.datetime.now().strftime("%Y-%m-%d %H:%M")}

    cache = Cache(HERE / ".bom_api_cache.json", settings.get("cache_hours", 12), enabled=not args.no_cache)
    dk = mo = None
    if not args.dry_run:
        if use_dk:
            dk = DigiKey(settings["digikey"], cache)
            if not dk.enabled:
                warnings.append("Digi-Key credentials missing - Digi-Key columns left blank.")
        if use_mo:
            mo = Mouser(settings["mouser"], cache)
            if not mo.enabled:
                warnings.append("Mouser API key missing - Mouser columns left blank.")
        if not ((dk and dk.enabled) or (mo and mo.enabled)):
            need = {"both": "DIGIKEY_CLIENT_ID/DIGIKEY_CLIENT_SECRET and/or MOUSER_API_KEY",
                    "digikey": "DIGIKEY_CLIENT_ID/DIGIKEY_CLIENT_SECRET", "mouser": "MOUSER_API_KEY"}[distributor]
            print(f"No credentials for {DISTRIBUTOR_LABELS[distributor]}. Set {need}, or fill config/settings.json "
                  "(or choose another --distributor). Use --dry-run to test parsing.", file=sys.stderr)
            return 4
    else:
        warnings.append("Dry run - no distributor data requested.")

    engine = Engine(settings, trusted, dk, mo)
    results: list[LineResult] = []
    try:
        for ln in lines:
            if args.dry_run:
                qpb = ln.qty_per_board if ln.qty_per_board is not None else 1
                results.append(LineResult(line=ln, need=int(math.ceil(qpb * args.build_qty * (1 + args.attrition / 100))),
                                          status=STATUS_SKIPPED if ln.skip_reason else STATUS_DRYRUN))
                continue
            print(f"  [{ln.index}/{len(lines)}] {ln.mpn or ln.design_item_id} ...", end="", flush=True)
            res = engine.run_line(ln, args.build_qty, args.attrition)
            results.append(res)
            print(f" {res.status}" + (f" -> {res.best.distributor}" if res.best and res.best.ext_price_target is not None else "")
                  + (f" | alt {res.alt.mpn}" if res.alt else ""))
            if ln.index % 10 == 0:
                cache.save()
    finally:
        cache.save()

    fx_missing = sorted({o.currency for r_ in results for o in r_.offers if o.fx_note.startswith("NO FX")})
    if fx_missing:
        warnings.append(f"Prices returned in {', '.join(fx_missing)} but no fx_rates_to_target set in settings.json "
                        f"- cross-distributor comparison is unconverted for those lines.")
    write_xlsx(out, results, meta, warnings, trusted)
    print(f"\nWrote {out}")
    for w in warnings:
        print("  ! " + w)
    return 0


if __name__ == "__main__":
    sys.exit(main())
