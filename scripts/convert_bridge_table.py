#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Convert highway bridge or tunnel schedules (.xls/.xlsx/.xlsm) into EICAD structure files (*.GZX).

Usage:
    python convert_bridge_table.py <input.xls|xlsx|xlsm> [options]

The script auto-detects whether the source is a bridge schedule or a tunnel schedule
(or forces it with --type bridge|tunnel). It reads multi-section schedules (e.g. several
route sections stacked in one sheet, vertically/horizontally merged headers, merged
cells), maps each structure onto the EICAD GZX fields (10 fields for bridges, 5 fields
for tunnels), and writes:
  1. a converted .xlsx workbook (GZX-format table + per-route sheets + notes)
  2. one <route>.GZX text file per route (GBK/GB18030 encoded, ready for EICAD)

Route files follow the industry rule: the code before 'K' in a chainage (Y3K, Y4K,
Z1K, ...) denotes the route; plain 'K' means the K line. Each route gets its own .GZX.

Dependencies: xlrd (for .xls), openpyxl (for .xlsx/.xlsm input and .xlsx output).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from collections import OrderedDict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

try:
    import xlrd
except ImportError:
    xlrd = None
try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None


# --------------------------------------------------------------------------- #
# Data model
# --------------------------------------------------------------------------- #

@dataclass
class TableData:
    name: str
    values: list[list[Any]]
    formats: dict[tuple[int, int], str]
    covered: dict[tuple[int, int], tuple[int, int]]  # (r,c) -> merge anchor (ar,ac)
    anchors: set[tuple[int, int]]

    def raw(self, r: int, c: int) -> Any:
        if 0 <= r < len(self.values) and 0 <= c < len(self.values[r]):
            return self.values[r][c]
        return None

    def anchor(self, r: int, c: int) -> Any:
        """Return value only when (r,c) is the top-left cell of its merged region."""
        if (r, c) in self.covered:
            return None
        return self.raw(r, c)

    def fmt(self, r: int, c: int) -> str:
        return self.formats.get((r, c), "") or ""


@dataclass
class Bridge:
    route: str
    route_code: str = ""
    seq: str = ""
    name: str = ""
    center_chainage: str = ""
    start_chainage: str = ""
    end_chainage: str = ""
    total_length: str = ""
    span_all: str = ""
    remark: str = ""
    structure_parts: list[str] = field(default_factory=list)
    segments: list[dict[str, Any]] = field(default_factory=list)
    code: str = "0"
    skew: str = "0"
    abut_start: str = "4"
    abut_end: str = "4"
    span_desc: str = ""
    structure_desc: str = ""
    center_pos: str = ""
    default_height: str = "2.5"
    gzx_line: str = ""
    warnings: list[str] = field(default_factory=list)


@dataclass
class Tunnel:
    route: str
    route_code: str = ""
    seq: str = ""
    name: str = ""
    original_name: str = ""
    chainage_range: str = ""
    start_chainage: str = ""
    end_chainage: str = ""
    length: str = ""
    height: str = ""
    remark: str = ""
    code: str = "3"
    gzx_line: str = ""
    warnings: list[str] = field(default_factory=list)
    source_row: int = 0


# --------------------------------------------------------------------------- #
# Low-level readers
# --------------------------------------------------------------------------- #

def _build_merge_maps(merged_ranges, values):
    covered, anchors = {}, set()
    nrows = len(values)
    ncols = max((len(row) for row in values), default=0)
    for r1, r2, c1, c2 in merged_ranges:
        for r in range(r1, min(r2 + 1, nrows)):
            for c in range(c1, min(c2 + 1, ncols)):
                if (r, c) == (r1, c1):
                    anchors.add((r, c))
                else:
                    covered[(r, c)] = (r1, c1)
    return covered, anchors


def _pick_sheet(book, sheet):
    if sheet is None:
        return book.sheet_by_index(0) if hasattr(book, "sheet_by_index") else book.worksheets[0]
    if isinstance(sheet, int):
        return book.sheet_by_index(sheet) if hasattr(book, "sheet_by_index") else book.worksheets[sheet]
    if hasattr(book, "sheet_by_name"):
        return book.sheet_by_name(sheet)
    return book[sheet]


def read_xls(path: Path, sheet=None) -> TableData:
    if xlrd is None:
        raise RuntimeError("需要 xlrd 读取 .xls 文件：python -m pip install xlrd")
    book = xlrd.open_workbook(str(path), formatting_info=True)
    sheet = _pick_sheet(book, sheet)
    values = [[sheet.cell_value(r, c) for c in range(sheet.ncols)] for r in range(sheet.nrows)]
    formats = {}
    for r in range(sheet.nrows):
        for c in range(sheet.ncols):
            xf = book.xf_list[sheet.cell_xf_index(r, c)]
            formats[(r, c)] = book.format_map[xf.format_key].format_str
    # xlrd merged_cells uses exclusive upper bounds (rlo, rhi, clo, chi)
    merged = [(r1, r2 - 1, c1, c2 - 1) for r1, r2, c1, c2 in sheet.merged_cells]
    covered, anchors = _build_merge_maps(merged, values)
    return TableData(sheet.name, values, formats, covered, anchors)


def read_xlsx(path: Path, sheet=None) -> TableData:
    if openpyxl is None:
        raise RuntimeError("需要 openpyxl 读取 .xlsx 文件：python -m pip install openpyxl")
    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=False)
    sheet = _pick_sheet(wb, sheet)
    values = [[cell.value for cell in row] for row in sheet.iter_rows()]
    formats = {(r, c): cell.number_format for r, row in enumerate(sheet.iter_rows())
               for c, cell in enumerate(row)}
    merged = []
    for rng in sheet.merged_cells.ranges:
        merged.append((rng.min_row - 1, rng.max_row - 1, rng.min_col - 1, rng.max_col - 1))
    covered, anchors = _build_merge_maps(merged, values)
    return TableData(sheet.title, values, formats, covered, anchors)


def load_table(path: Path, sheet=None) -> TableData:
    ext = path.suffix.lower()
    if ext == ".xls":
        return read_xls(path, sheet)
    if ext in (".xlsx", ".xlsm"):
        return read_xlsx(path, sheet)
    raise ValueError(f"不支持的输入格式: {ext}（仅支持 .xls / .xlsx / .xlsm）")


# --------------------------------------------------------------------------- #
# Value / chainage helpers
# --------------------------------------------------------------------------- #

EXCEL_ERRORS = {"#REF!", "#VALUE!", "#DIV/0!", "#N/A", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}


def fmt_num(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return ""
    if isinstance(v, (int, float)):
        if abs(v - round(v)) < 1e-9:
            return str(int(round(v)))
        return f"{v:.6f}".rstrip("0").rstrip(".")
    s = str(v).strip()
    if s.upper() in EXCEL_ERRORS:
        return ""
    return re.sub(r"\s+", " ", s)


def parse_chainage(value: Any, fmt: str = "") -> str:
    """Convert chainage to plain metres as EICAD expects (e.g. 2812, 12258.4, -338)."""
    if value is None or value == "":
        return ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        v = float(value)
        # A custom "K"0+000.000 format still stores plain metres in the cell.
        if "K" in fmt or "k" in fmt:
            return fmt_num(v)
        return fmt_num(v)
    s = str(value).strip()
    if not s:
        return ""
    # Strip route prefix before K: Y3K82+049 -> 82+049, Y4K92+557 -> 92+557
    s = re.sub(r"^[A-Za-z0-9]{1,6}[Kk](?=-?\d)", "", s)
    # K12+258.400 / K-0+338.000 / C25376.589 / 25376.589
    m = re.match(r"^[CKck]?\s*(-?\d+)\s*\+\s*(\d+(?:\.\d+)?)$", s)
    if m:
        km, meters = int(m.group(1)), float(m.group(2))
        return fmt_num(km * 1000 + meters if km >= 0 else km * 1000 - meters)
    m = re.match(r"^[Cc]\s*(-?\d+(?:\.\d+)?)$", s)
    if m:
        return fmt_num(float(m.group(1)))
    try:
        return fmt_num(float(s))
    except ValueError:
        return s


def chainage_prefix(value: Any, fmt: str = "") -> str:
    """Return the route code written before 'K' in a chainage.

    'K75+082' / format '"K"0+000.000' -> '' (default K line)
    'Y4K92+450' / format '"Y4K"0+000.000' -> 'Y4'
    """
    if isinstance(value, str):
        s = value.strip()
        m = re.match(r"^([A-Za-z0-9]{1,6})\s*[Kk]\s*[-+]?\d", s)
        if m:
            code = m.group(1).upper()
            return "" if code == "K" else code
        return ""
    m = re.search(r'"([^"]*?[Kk])"', fmt or "")
    if m:
        code = re.sub(r"[Kk]\s*$", "", m.group(1)).upper()
        return code
    return ""


def has_default_k_format(fmt: str) -> bool:
    """True when a numeric chainage cell uses the plain '"K"' number format."""
    return bool(re.search(r'"K"', fmt or ""))


def parse_chainage_range(value: Any) -> tuple[str, str]:
    """Split a tunnel chainage range like 'K69+668 ～ K73+091' into (start, end) text."""
    s = fmt_num(value)
    if not s:
        return "", ""
    s = re.sub(r"\s*[～~•—–至到]\s*", "～", s)
    if "～" in s:
        left, right = s.split("～", 1)
    else:
        parts = re.split(r"\s+-\s+", s)
        if len(parts) >= 2:
            left, right = parts[0], "-".join(parts[1:])
        else:
            return s, ""
    return left.strip(), right.strip()


def detect_prefix_column(table: TableData, section: dict[str, Any]) -> int | None:
    """Find an unlabeled column holding short route codes (K / Y3 / Y4 / Z1 ...)."""
    cols = section["cols"]
    protected = {c for c in cols.values() if c is not None}
    for c in range(max((len(row) for row in table.values), default=0)):
        if c in protected:
            continue
        vals = [fmt_num(table.anchor(r, c)) for r in range(section["data_start"], section["data_end"])]
        non_empty = [v for v in vals if v]
        if len(non_empty) < 3:
            continue
        if all(re.fullmatch(r"[A-Za-z0-9]{1,4}K?", v) for v in non_empty) and "K" in {
                v.upper() for v in non_empty}:
            return c
    return None


def convert_span_string(text: str) -> tuple[str, list[tuple[int, float, float | None]]]:
    """Convert a Chinese bridge span string to EICAD n*L[*h] notation.

    Returns (eicad_string, expanded_spans) where expanded_spans lists
    (count, span_length, optional_height) in bridge order.
    """
    if not text:
        return "", []
    s = str(text).strip()
    s = s.replace("×", "*").replace("x", "*").replace("X", "*")
    s = re.sub(r"[\(\)（）\[\]　\s]", "", s)
    s = s.strip("+")
    tokens = [t for t in s.split("+") if t]
    out_tokens = []
    spans = []
    for tok in tokens:
        parts = tok.split("*")
        try:
            if len(parts) == 1:
                n, length, height = 1, float(parts[0]), None
                out_tokens.append(fmt_num(length))
            elif len(parts) == 2:
                n, length, height = int(float(parts[0])), float(parts[1]), None
                out_tokens.append(f"{n}*{fmt_num(length)}")
            elif len(parts) == 3:
                a, b, c = float(parts[0]), float(parts[1]), float(parts[2])
                # Source table triple product "联数×每联跨数×跨径" (e.g. 3×5×30 -> 15*30).
                # Distinguish from EICAD's "n*L*h" where the 3rd factor is beam height (< 5 m).
                is_unit_span_product = (c >= 5 and c >= b and a == int(a) and b == int(b))
                if is_unit_span_product:
                    n, length, height = int(a) * int(b), c, None
                    out_tokens.append(f"{n}*{fmt_num(length)}")
                else:
                    n, length, height = int(a), b, c
                    out_tokens.append(f"{n}*{fmt_num(length)}*{fmt_num(height)}")
            else:
                raise ValueError("too many '*'")
        except ValueError:
            raise ValueError(f"无法解析跨径片段: {tok!r}（原文: {text!r}）")
        if n <= 0 or length <= 0:
            raise ValueError(f"跨径/跨数非法: {tok!r}")
        spans.append((n, length, height))
    return "+".join(out_tokens), spans


def center_position(center: str, start: str, spans: list[tuple[int, float, float | None]],
                    mode: str = "length") -> str:
    """Compute EICAD 中心位置参数: span-coordinate of the bridge centre from its start.

    mode='length' (default, user's established rule):
        Let T = sum(n_i * L_i) be the total span length and H = T / 2 (or the
        centre-chainage offset when consistent). Find the first span j (0-based idx)
        whose cumulative end exceeds H, then
            中心位置 = idx + (H - cumulative_length_before_span) / L_j
        i.e. linear interpolation inside that span, rounded to 2 decimals.
        Examples: 9*40 -> 4.50; 2*40+65+120+65+4*40 -> 3.83; 7*40+80+172+200+172+80 -> 8.77.
    mode='span_mid' (legacy): quantize to the middle of the span containing H (idx + 0.5).
    """
    if not spans:
        return ""
    total = sum(n * L for n, L, _ in spans)
    if total <= 0:
        return ""
    target = total / 2
    try:
        c, s = float(center), float(start)
        offset = c - s
        if 0 < offset <= total + 1e-6:
            target = offset
    except (TypeError, ValueError):
        pass
    if target <= 0:
        return "0.5" if mode == "span_mid" else "0.00"
    cum, idx = 0.0, 0
    for n, L, _ in spans:
        for _k in range(n):
            if cum + L > target + 1e-9:
                if mode == "span_mid":
                    return fmt_num(idx + 0.5)
                return f"{idx + (target - cum) / L:.2f}"
            cum += L
            idx += 1
    if mode == "span_mid":
        return fmt_num(max(0.5, idx - 0.5))
    return f"{idx:.2f}"


# --------------------------------------------------------------------------- #
# Section / header / bridge parsing
# --------------------------------------------------------------------------- #

# Each role maps to priority-ordered keyword groups; earlier groups win
# regardless of column order (e.g. "对应EICAD偏角" before "右偏角").
HEADER_RULES = [
    ("seq", (("序号",),)),
    ("name", (("桥梁名称", "桥名", "构造物名称"),)),
    ("center", (("中心桩号",),)),
    ("start", (("起点桩号",),)),
    ("end", (("终点桩号",),)),
    ("span_all", (("孔数及跨径", "孔数-孔径", "孔数孔径", "全桥跨径", "跨径组合", "跨径描述"),)),
    ("span_seg", (("分联",),)),
    ("width", (("桥梁宽度", "桥宽"),)),
    ("seg_length", (("桥梁长度", "桥长"),)),
    ("total_length", (("桥梁总长度", "桥梁总长", "总长度"),)),
    ("structure", (("上部构造", "上部结构", "结构型式", "结构形式"),)),
    ("skew", (("对应EICAD偏角", "EICAD偏角", "斜交角"), ("右偏角", "偏角", "交角"))),
    ("abut_start", (("起点桥台长", "起点桥台"),)),
    ("abut_end", (("终点桥台长", "终点桥台"),)),
    ("height", (("梁高",),)),
    ("remark", (("备注", "与K线比"),)),
]


def match_col(labels: list[str], keyword_groups: tuple[tuple[str, ...], ...],
              exclude: tuple[str, ...] = ()) -> int | None:
    for keywords in keyword_groups:
        for idx, lab in enumerate(labels):
            if not lab:
                continue
            compact = re.sub(r"\s+", "", lab)
            if any(x in compact for x in exclude):
                continue
            if any(kw in compact for kw in keywords):
                return idx
    return None


def map_columns(labels: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for role, groups in HEADER_RULES:
        exclude = ()
        if role == "seg_length":
            exclude = ("总长度", "总长")
        found = match_col(labels, groups, exclude)
        if found is not None:
            mapping[role] = found
    return mapping


TUNNEL_HEADER_RULES = [
    ("seq", (("序号", "编号"),)),
    ("name", (("隧道名称", "隧道名", "构造物名称"),)),
    ("chainage_range", (("起迄桩号", "起讫桩号", "起止桩号", "起终点桩号", "桩号范围", "桩号区间"),)),
    ("start", (("起点桩号", "进口桩号"),)),
    ("end", (("终点桩号", "出口桩号"),)),
    ("length", (("隧道长度", "洞长", "长度"),)),
    ("height", (("隧道高度", "洞高", "净高", "限界高度", "建筑限界"),)),
    ("type", (("隧道类型", "洞型", "车道"),)),
    ("remark", (("备注",),)),
]


def map_tunnel_columns(labels: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for role, groups in TUNNEL_HEADER_RULES:
        found = match_col(labels, groups)
        if found is not None:
            mapping[role] = found
    return mapping


def detect_table_type(table: TableData) -> str:
    """Auto-detect whether the source is a tunnel schedule or a bridge schedule."""
    tokens = []
    for row in table.values[:8]:
        for v in row:
            s = fmt_num(v)
            if s:
                tokens.append(s)
    text = " ".join(tokens)
    tunnel_hits = sum(1 for kw in ("隧道名称", "隧道名", "起迄桩号", "起讫桩号",
                                  "起止桩号", "起终点桩号", "隧道长度", "洞长")
                      if kw in text)
    bridge_hits = sum(1 for kw in ("桥梁名称", "桥名", "孔数", "跨径", "上部构造", "上部结构")
                      if kw in text)
    if tunnel_hits and tunnel_hits >= bridge_hits:
        return "tunnel"
    if not bridge_hits and "隧道" in text:
        return "tunnel"
    return "bridge"


def merged_val(table: TableData, r: int, c: int | None) -> str:
    """Like cell_val, but inherit the anchor value for cells inside a merged region."""
    if c is None:
        return ""
    anchor = table.covered.get((r, c), (r, c))
    return fmt_num(table.raw(*anchor))


def is_title_row(table: TableData, r: int) -> bool:
    for c in range(min(3, len(table.values[r]))):
        v = table.anchor(r, c)
        if isinstance(v, str) and ("一览表" in v or "桥梁工程" in v) and len(v.strip()) < 80:
            # main data columns should be empty on a title row
            filled = sum(1 for cc in range(1, min(14, len(table.values[r])))
                         if table.raw(r, cc) not in (None, ""))
            if filled <= 1:
                return True
    return False


def extract_route(title: str, sheet_name: str) -> str:
    m = re.search(r"[（(]([^（()）]+)[）)]", title)
    if m:
        return m.group(1).strip()
    return sheet_name.strip() or "默认路线"


def find_sections(table: TableData) -> list[dict[str, Any]]:
    nrows = len(table.values)
    ncols = max((len(row) for row in table.values), default=0)
    title_rows = [r for r in range(nrows) if is_title_row(table, r)]
    sections = []
    if not title_rows:
        labels = [""] * ncols
        all_keywords = {kw for _role, groups in HEADER_RULES for kws in groups for kw in kws}
        header_end = 0
        for r in range(min(3, nrows)):
            row_vals = [fmt_num(table.raw(r, c)) for c in range(ncols)]
            kw_hits = sum(1 for lab in row_vals if any(k in lab for k in all_keywords))
            continuation = any(ar <= header_end for (rr, _cc), (ar, _ac) in table.covered.items() if rr == r)
            if kw_hits >= 1 or continuation:
                header_end = r
                for c, lab in enumerate(row_vals):
                    if lab:
                        labels[c] = lab
            elif r > 0:
                break
        sections.append({"route": extract_route("", table.name), "title_row": -1,
                         "header_start": 0, "header_end": header_end,
                         "labels": labels, "cols": map_columns(labels),
                         "data_start": header_end + 1, "data_end": nrows})
        return sections

    for i, tr in enumerate(title_rows):
        title = fmt_num(table.raw(tr, 0))
        route = extract_route(title, table.name)
        header_start = tr + 1
        header_end = header_start
        # collect up to 3 rows of header (skip blank separator rows)
        labels = [""] * ncols
        all_keywords = {kw for _role, groups in HEADER_RULES for kws in groups for kw in kws}
        for r in range(header_start, min(header_start + 4, nrows)):
            row_vals = [fmt_num(table.raw(r, c)) for c in range(ncols)]
            kw_hits = sum(1 for lab in row_vals if any(k in lab for k in all_keywords))
            # a row vertically merged from a header row is also part of the header
            continuation = any(ar <= header_end for (rr, _cc), (ar, _ac) in table.covered.items() if rr == r)
            if not any(row_vals) and not continuation:
                continue
            if kw_hits >= 1 or continuation:
                header_end = r
                for c, lab in enumerate(row_vals):
                    if lab:
                        labels[c] = lab  # deepest sub-header wins
            elif r > header_start:
                break
        data_start = header_end + 1
        data_end = title_rows[i + 1] if i + 1 < len(title_rows) else nrows
        sections.append({"route": route, "title_row": tr, "title": title,
                         "header_start": header_start, "header_end": header_end,
                         "labels": labels, "cols": map_columns(labels),
                         "data_start": data_start, "data_end": data_end})
    return sections


def cell_val(table: TableData, r: int, c: int | None, chainage: bool = False) -> str:
    if c is None:
        return ""
    v = table.anchor(r, c)
    if v in (None, ""):
        return ""
    if chainage:
        return parse_chainage(v, table.fmt(r, c))
    return fmt_num(v)


def is_summary_row(table: TableData, r: int, cols: dict[str, int]) -> bool:
    for c in range(min(4, len(table.values[r]))):
        v = table.anchor(r, c)
        if isinstance(v, str) and ("合计" in v or "小计" in v or "总计" in v):
            return True
    # A row with no data in any mapped column is blank/irrelevant
    for c in set(cols.values()):
        if table.anchor(r, c) not in (None, ""):
            return False
    return True


def parse_section_bridges(table: TableData, section: dict[str, Any]) -> list[Bridge]:
    cols = section["cols"]
    if "name" not in cols:
        return []
    prefix_col = detect_prefix_column(table, section)
    section["prefix_col"] = prefix_col
    chainage_cols = [cols.get(k) for k in ("start", "center", "end") if cols.get(k) is not None]
    groups: list[Bridge] = []
    cur: Bridge | None = None
    for r in range(section["data_start"], section["data_end"]):
        if is_summary_row(table, r, cols):
            continue
        name = cell_val(table, r, cols["name"])
        is_new = bool(name) and (r, cols["name"]) not in table.covered
        if is_new:
            seq = cell_val(table, r, cols.get("seq"))
            if not seq and cols.get("seq") is not None:
                anchor_rc = table.covered.get((r, cols["seq"]))
                if anchor_rc:
                    seq = fmt_num(table.raw(*anchor_rc))
            # Route code from K-prefix (industry rule: letters before K denote the line).
            route_code = ""
            for c in chainage_cols:
                code = chainage_prefix(table.anchor(r, c), table.fmt(r, c))
                if code:
                    route_code = code
                    break
            if not route_code and prefix_col is not None:
                route_code = fmt_num(table.anchor(r, prefix_col)).upper()
            if not route_code and section.get("title_row", -1) == -1 and any(
                    has_default_k_format(table.fmt(r, c)) for c in chainage_cols):
                route_code = "K"
            cur = Bridge(
                route=section["route"],
                route_code=route_code,
                seq=seq,
                name=name,
                center_chainage=cell_val(table, r, cols.get("center"), chainage=True),
                total_length=cell_val(table, r, cols.get("total_length")),
                span_all=cell_val(table, r, cols.get("span_all")),
                remark=cell_val(table, r, cols.get("remark")),
            )
            groups.append(cur)
        if cur is None:
            continue
        seg = {
            "row": r + 1,
            "start": cell_val(table, r, cols.get("start"), chainage=True),
            "end": cell_val(table, r, cols.get("end"), chainage=True),
            "span_seg": cell_val(table, r, cols.get("span_seg")),
            "width": cell_val(table, r, cols.get("width")),
            "length": cell_val(table, r, cols.get("seg_length")),
            "structure": cell_val(table, r, cols.get("structure")),
            "skew": cell_val(table, r, cols.get("skew")),
            "abut_start": cell_val(table, r, cols.get("abut_start")),
            "abut_end": cell_val(table, r, cols.get("abut_end")),
            "height": cell_val(table, r, cols.get("height")),
        }
        # Only append meaningful segment rows (skip rows belonging to other columns/summaries)
        has_span = bool(seg["span_seg"] or seg["start"] or seg["end"] or seg["structure"])
        if has_span:
            cur.segments.append(seg)
            if seg["structure"] and seg["structure"] not in cur.structure_parts:
                cur.structure_parts.append(seg["structure"])
        if not cur.start_chainage:
            cur.start_chainage = seg["start"]
        if seg["end"]:
            cur.end_chainage = seg["end"]
    return groups


def dedupe_bridges(bridges: list[Bridge]) -> tuple[list[Bridge], int]:
    """Remove duplicate representations of the same bridge on the same route."""
    best: dict[tuple[str, str], Bridge] = OrderedDict()
    removed = 0
    for b in bridges:
        key = (b.route, b.name, b.center_chainage)
        if key in best:
            old = best[key]
            # prefer the record with more 分联 detail (more segments)
            if len(b.segments) > len(old.segments) or (
                    len(b.segments) == len(old.segments) and len(b.span_all) > len(old.span_all)):
                best[key] = b
                removed += 1
            else:
                removed += 1
        else:
            best[key] = b
    return list(best.values()), removed


# --------------------------------------------------------------------------- #
# GZX field mapping
# --------------------------------------------------------------------------- #

def build_bridges(table: TableData, cfg: dict[str, Any]) -> tuple[list[Bridge], dict[str, Any]]:
    sections = find_sections(table)
    for sec in sections:
        if cfg.get("route_name") and sec.get("title_row", -1) == -1:
            sec["route"] = cfg["route_name"]
        for role, spec in cfg.get("column_map", {}).items():
            if isinstance(spec, str) and spec.strip().isalpha():
                from openpyxl.utils import column_index_from_string
                sec["cols"][role] = column_index_from_string(spec.strip().upper()) - 1
            elif isinstance(spec, int):
                sec["cols"][role] = spec
    raw_bridges: list[Bridge] = []
    for sec in sections:
        raw_bridges.extend(parse_section_bridges(table, sec))
    bridges, removed = dedupe_bridges(raw_bridges)

    for b in bridges:
        # Per-bridge route code (letters before K) takes precedence over the section title
        if b.route_code:
            code = b.route_code.upper()
            b.route = code if code.endswith("线") else code + "线"
        segs = b.segments
        if not b.start_chainage and segs:
            b.start_chainage = segs[0]["start"]
        if not b.start_chainage and b.center_chainage and b.total_length:
            try:
                b.start_chainage = fmt_num(float(b.center_chainage) - float(b.total_length) / 2)
            except ValueError:
                pass
        if not b.end_chainage and segs:
            b.end_chainage = segs[-1]["end"]

        # structure code: 0 = full width, 4 = left carriageway, 5 = right carriageway
        if cfg["split_mode"] == "auto":
            if "左幅" in b.name:
                b.code = "4"
            elif "右幅" in b.name:
                b.code = "5"
            else:
                b.code = "0"
        else:
            b.code = "0"

        # span description
        span_source = b.span_all or "+".join(s["span_seg"] for s in segs if s["span_seg"])
        try:
            b.span_desc, spans = convert_span_string(span_source)
        except ValueError as exc:
            b.warnings.append(str(exc))
            spans = []
        if not b.span_desc:
            b.warnings.append("缺少跨径描述")

        # structure description
        if cfg["structure_mode"] == "primary" and segs:
            weighted: dict[str, float] = {}
            for s in segs:
                st = s["structure"]
                if not st:
                    continue
                try:
                    w = float(s["length"] or 0)
                except ValueError:
                    w = 0.0
                weighted[st] = weighted.get(st, 0.0) + w
            b.structure_desc = max(weighted, key=weighted.get) if weighted else "+".join(b.structure_parts)
        else:
            b.structure_desc = "+".join(b.structure_parts)
        if not b.structure_desc and cfg.get("inherit_structure"):
            donor = next((x for x in bridges if x.name == b.name and x.structure_desc
                          and (not b.span_desc or x.span_desc == b.span_desc)), None)
            if donor:
                b.structure_desc = donor.structure_desc
                b.warnings.append(f"上部构造沿用{donor.route}同名桥")
        if not b.structure_desc:
            b.structure_desc = "未填"
            b.warnings.append("源表缺少上部构造，已填占位符「未填」，需补充")

        # skew / abutments / height: use source table value when available, else config default
        def first_source(key: str) -> str:
            for s in segs:
                if s.get(key):
                    return s[key]
            return ""

        b.skew = first_source("skew") or cfg["skew"]
        b.abut_start = first_source("abut_start") or cfg["abut_start"]
        b.abut_end = first_source("abut_end") or cfg["abut_end"]
        b.default_height = first_source("height") or cfg["height"]

        mode = cfg.get("center_pos_mode", "length")
        if mode == "span_half" and spans:
            b.center_pos = fmt_num(sum(n for n, _L, _h in spans) / 2)
        elif spans:
            b.center_pos = center_position(b.center_chainage, b.start_chainage, spans,
                                           mode="span_mid" if mode == "span_mid" else "length")
        else:
            b.center_pos = cfg.get("center_pos_fallback", "")
            b.warnings.append("缺少跨径描述，无法计算中心位置参数")

        b.name = re.sub(r"\s+", "", b.name)
        b.structure_desc = re.sub(r"\s+", "", b.structure_desc)
        b.gzx_line = " ".join([
            b.code, b.name, b.start_chainage or "0", b.skew, b.abut_start, b.abut_end,
            b.span_desc, b.structure_desc, b.center_pos or "0.5", b.default_height,
        ])
    stats = {
        "sections": [s["route"] for s in sections],
        "raw_bridges": len(raw_bridges),
        "deduped": removed,
        "bridges": len(bridges),
        "warnings": sum(len(b.warnings) for b in bridges),
    }
    return bridges, stats


# --------------------------------------------------------------------------- #
# Tunnel schedule parsing & mapping
# --------------------------------------------------------------------------- #

def parse_section_tunnels(table: TableData, section: dict[str, Any]) -> list[Tunnel]:
    cols = section["cols"]
    if "name" not in cols:
        return []
    prefix_col = detect_prefix_column(table, section)
    section["prefix_col"] = prefix_col
    tunnels: list[Tunnel] = []
    for r in range(section["data_start"], section["data_end"]):
        name = cell_val(table, r, cols["name"])
        cr = cell_val(table, r, cols.get("chainage_range"))
        start_txt = cell_val(table, r, cols.get("start"))
        end_txt = cell_val(table, r, cols.get("end"))
        if cr and not (start_txt and end_txt):
            s_txt, e_txt = parse_chainage_range(cr)
            start_txt = start_txt or s_txt
            end_txt = end_txt or e_txt
        if not name or not start_txt:
            continue
        if any(k in name for k in ("合计", "小计", "总计")):
            continue
        # Route code from the chainage prefix before 'K' (industry rule)
        code = chainage_prefix(start_txt)
        if not code:
            code = chainage_prefix(end_txt)
        if not code and prefix_col is not None:
            code = fmt_num(table.anchor(r, prefix_col)).upper()
        if not code and section.get("title_row", -1) == -1 and any(
                has_default_k_format(table.fmt(r, c)) for c in cols.values() if c is not None):
            code = "K"
        seq = cell_val(table, r, cols.get("seq"))
        if not seq and cols.get("seq") is not None:
            anchor_rc = table.covered.get((r, cols["seq"]))
            if anchor_rc:
                seq = fmt_num(table.raw(*anchor_rc))
        tunnels.append(Tunnel(
            route=section["route"],
            route_code=code,
            seq=seq,
            name=name,
            chainage_range=cr or f"{start_txt}～{end_txt}",
            start_chainage=parse_chainage(start_txt),
            end_chainage=parse_chainage(end_txt),
            length=cell_val(table, r, cols.get("length")),
            height=cell_val(table, r, cols.get("height")),
            remark=merged_val(table, r, cols.get("remark")),
            source_row=r + 1,
        ))
    return tunnels


def build_tunnels(table: TableData, cfg: dict[str, Any]) -> tuple[list[Tunnel], dict[str, Any]]:
    sections = find_sections(table)
    for sec in sections:
        if cfg.get("route_name") and sec.get("title_row", -1) == -1:
            sec["route"] = cfg["route_name"]
        sec["cols"] = map_tunnel_columns(sec["labels"])
        for role, spec in cfg.get("column_map", {}).items():
            if isinstance(spec, str) and spec.strip().isalpha():
                from openpyxl.utils import column_index_from_string
                sec["cols"][role] = column_index_from_string(spec.strip().upper()) - 1
            elif isinstance(spec, int):
                sec["cols"][role] = spec
    raw_tunnels: list[Tunnel] = []
    for sec in sections:
        raw_tunnels.extend(parse_section_tunnels(table, sec))

    tunnels: list[Tunnel] = []
    for t in raw_tunnels:
        if t.route_code:
            code = t.route_code.upper()
            t.route = code if code.endswith("线") else code + "线"
        elif not cfg.get("route_name") and not t.route.endswith("线"):
            # Plain 'K69+668' chainage on an untitled sheet belongs to the K line
            t.route = "K线"
        # EICAD tunnel codes: 3 = full tunnel, 6 = left tube, 7 = right tube
        mode = cfg.get("tunnel_code_mode", "name")
        text = t.name + " " + t.remark
        if mode == "route":
            rc = t.route_code.upper()
            t.code = "6" if rc.startswith("Z") else ("7" if rc.startswith("Y") else "3")
        elif mode == "all3":
            t.code = "3"
        elif any(k in text for k in ("左幅", "左线", "左洞")):
            t.code = "6"
        elif any(k in text for k in ("右幅", "右线", "右洞")):
            t.code = "7"
        else:
            t.code = "3"

        try:
            diff = float(t.end_chainage) - float(t.start_chainage)
        except (TypeError, ValueError):
            diff = None
        src_len = t.length
        if cfg.get("tunnel_length_source") == "chainage" and diff is not None:
            t.length = fmt_num(diff)
        elif not src_len and diff is not None:
            t.length = fmt_num(diff)
        if src_len and diff is not None:
            try:
                if abs(float(src_len) - diff) > 0.01:
                    t.warnings.append(f"源表长度 {src_len} 与起终点桩号差 {fmt_num(diff)} 不一致，请复核")
            except ValueError:
                pass
        if not t.length:
            t.warnings.append("缺少隧道长度")
        t.height = t.height or cfg["tunnel_height"]
        base_name = re.sub(r"\s+", "", t.name)
        t.original_name = re.sub(r"[（(]\d+(?:\.\d+)?[mM][）)]$", "", base_name)
        # EICAD tunnel name appends its length, e.g. "二铺塘隧道(363m)"
        t.name = f"{t.original_name}({t.length}m)" if t.length else t.original_name
        t.gzx_line = " ".join([t.code, t.name, t.start_chainage or "0", t.length or "0", t.height])
        tunnels.append(t)
    stats = {
        "type": "tunnel",
        "sections": [s["route"] for s in sections],
        "tunnels": len(tunnels),
        "warnings": sum(len(t.warnings) for t in tunnels),
    }
    return tunnels, stats


# --------------------------------------------------------------------------- #
# Output writers
# --------------------------------------------------------------------------- #

GZX_FIELDS = [
    ("构造物代号", "0整幅 / 4左幅 / 5右幅"),
    ("桥名", "桥梁名称，不含空格"),
    ("起点桩号", "米，如 2812 或 C2992；负桩号直接写 -338"),
    ("斜交角", "度或度d分'秒\"，如 0 或 0d00'00\"；优先取源表"),
    ("起点桥台长", "米，优先取源表，默认 4"),
    ("终点桥台长", "米，优先取源表，默认 4"),
    ("跨径描述字符", "n*L[*h]+...，中文×转*，去除括号"),
    ("上部结构描述字符", "源表上部构造，多个分联用 + 连接"),
    ("中心位置参数", "从桥梁起点起算的跨数（跨内按长度线性插值，保留2位小数），如 4.50；总跨长一半落在第j跨则填(j-1)+跨内比例"),
    ("默认梁高", "米，优先取源表，默认 2.5，需按设计复核"),
]

TUNNEL_GZX_FIELDS = [
    ("构造物代号", "3整幅 / 6左幅(纵断实线) / 7右幅(纵断虚线)"),
    ("隧道名", "隧道名称，不含空格"),
    ("起点桩号", "米，如 68668；加 C 表示中心桩号"),
    ("长度", "米，优先取源表长度列；与起终点桩号差不一致时提示复核"),
    ("高度", "米，优先取源表高度列；缺失时采用默认隧道高度 5，需按设计复核"),
]

TUNNEL_OUTPUT_HEADERS = [
    "路线", "序号", "构造物代号", "隧道名称", "起点桩号", "终点桩号",
    "隧道长度(m)", "隧道高度(m)", "原始起迄桩号", "备注", "源表行号",
    "GZX数据行", "校验提示",
]

OUTPUT_HEADERS = [
    "路线", "序号", "构造物代号", "桥名", "起点桩号", "斜交角",
    "起点桥台长", "终点桥台长", "跨径描述字符", "上部结构描述字符",
    "中心位置参数", "默认梁高", "GZX数据行",
    "中心桩号(源表)", "终点桩号(源表)", "桥梁总长度(源表)",
    "原始孔数及跨径", "分联上部构造组合", "起点行号", "校验提示",
]


def tunnel_row(t: Tunnel) -> list[Any]:
    return [
        t.route, t.seq, t.code, t.name, t.start_chainage, t.end_chainage,
        t.length, t.height, t.chainage_range, t.remark, t.source_row,
        t.gzx_line, "；".join(t.warnings),
    ]


def bridge_row(b: Bridge) -> list[Any]:
    return [
        b.route, b.seq, b.code, b.name, b.start_chainage, b.skew,
        b.abut_start, b.abut_end, b.span_desc, b.structure_desc,
        b.center_pos, b.default_height, b.gzx_line,
        b.center_chainage, b.end_chainage, b.total_length,
        b.span_all, "+".join(b.structure_parts),
        str(b.segments[0]["row"]) if b.segments else "",
        "；".join(b.warnings),
    ]


def _style_sheet(ws, header_row: int, nrows: int, ncols: int, widths: list[int], freeze: str = "A2"):
    head_fill = PatternFill("solid", fgColor="1F4E78")
    head_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10)
    thin = Side(style="thin", color="D9E1F2")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, ncols + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.fill = head_fill
        cell.font = head_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(c)].width = widths[c - 1] if c <= len(widths) else 16
    ws.row_dimensions[header_row].height = 30
    for r in range(header_row + 1, header_row + nrows + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=(c in (9, 10, 13)))
            if isinstance(cell.value, str) and re.fullmatch(r"-?\d+(\.\d+)?", cell.value):
                cell.number_format = "@"
    ws.freeze_panes = freeze
    if nrows > 0:
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(ncols)}{header_row + nrows}"


def write_xlsx(bridges: list[Bridge], cfg: dict[str, Any], out_path: Path) -> None:
    if openpyxl is None:
        raise RuntimeError("需要 openpyxl 写出 .xlsx 文件：python -m pip install openpyxl")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GZX转换结果"
    ws.append(OUTPUT_HEADERS)
    for b in bridges:
        ws.append(bridge_row(b))
    widths = [10, 8, 12, 26, 14, 14, 12, 12, 42, 34, 14, 12, 90, 14, 14, 16, 40, 34, 10, 26]
    _style_sheet(ws, 1, len(bridges), len(OUTPUT_HEADERS), widths)

    # One sheet per route with the exact 10 GZX fields, in order
    routes = list(OrderedDict.fromkeys(b.route for b in bridges))
    gzx_headers = [f[0] for f in GZX_FIELDS]
    for route in routes:
        name = re.sub(r"[\\/*?:\[\]]", "_", route)[:31]
        if name == "GZX转换结果":
            name += "_明细"
        s = wb.create_sheet(name)
        s.append(gzx_headers)
        for b in [x for x in bridges if x.route == route]:
            s.append([b.code, b.name, b.start_chainage, b.skew, b.abut_start, b.abut_end,
                      b.span_desc, b.structure_desc, b.center_pos, b.default_height])
        _style_sheet(s, 1, sum(1 for x in bridges if x.route == route), 10,
                     [12, 28, 15, 14, 13, 13, 46, 36, 15, 13])

    # Summary sheet
    sm = wb.create_sheet("路线汇总")
    sm.append(["路线", "桥梁数", "起点桩号范围", "说明"])
    for route in routes:
        bs = [x for x in bridges if x.route == route]
        starts = [x.start_chainage for x in bs if x.start_chainage]
        rng = f"{min(starts, key=lambda x: float(x))} ~ {max(starts, key=lambda x: float(x))}" if starts else ""
        sm.append([route, len(bs), rng, "按路线单独输出 .GZX 文件，避免桩号体系混用"])
    _style_sheet(sm, 1, len(routes), 4, [14, 12, 32, 50])

    # Rules & assumptions sheet
    nt = wb.create_sheet("规则与参数说明")
    nt.append(["GZX字段序号", "字段名称", "填写规则 / 来源", "本次默认参数"])
    for i, (fname, desc) in enumerate(GZX_FIELDS, 1):
        nt.append([i, fname, desc, ""])
    nt.append([])
    nt.append(["本次转换参数", "值", "说明", ""])
    for k, label, note in [
        ("skew", "斜交角", "优先取源表；源表无该列时默认 0"),
        ("abut_start", "起点桥台长", "优先取源表；源表无该列时默认 4 m"),
        ("abut_end", "终点桥台长", "优先取源表；源表无该列时默认 4 m"),
        ("height", "默认梁高", "优先取源表；源表无该列时默认 2.5 m，建议按设计复核"),
        ("split_mode", "左右幅识别", "auto：桥名含左幅→代号4，右幅→代号5，其余→0"),
        ("structure_mode", "上部构造", "join：多个分联类型用 + 连接；primary：取长度占比最大的类型"),
    ]:
        nt.append([label, str(cfg.get(k, "")), note, ""])
    nt.append([])
    nt.append(["路线分文件规则", "桩号中 K 之前的代号（如 Y3K、Y4K、Y5K、Y7K、Z1K）表示该构造物所属路线；"
                              "K 前无代号时默认 K 线。每条路线单独输出一份 .GZX 文件，不混放。", "", ""])
    nt.append(["中心位置算法", "从桥梁起点按跨径长度累加到全桥跨径总长一半（H=T/2，或中心桩号−起点桩号）；"
                             "落在第 j 跨时，中心位置 = (j−1) + (H−该跨之前累计长度)/该跨跨径，保留 2 位小数。", "", ""])
    nt.append(["数据口径提示", "源表「桥梁总长度」在 K6/Z1/Z2 线部分行采用半幅口径（约为全桥跨径总长的一半）；"
                             "本次转换以「起点/终点桩号」和「孔数及跨径」为准，输出全桥跨径。", "", ""])
    nt.append(["重要提示", "GZX 文件为 GBK/GB18030 编码文本，每行 10 个字段以空格分隔；"
                          "桩号、桥台长、梁高为构造物绘图参数，请结合设计图纸复核后再导入 EICAD。", "", ""])
    _style_sheet(nt, 1, 0, 4, [16, 40, 62, 16], freeze="A2")
    for r in range(1, nt.max_row + 1):
        for c in range(1, 5):
            nt.cell(row=r, column=c).alignment = Alignment(vertical="center", wrap_text=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))


def write_tunnel_xlsx(tunnels: list[Tunnel], cfg: dict[str, Any], out_path: Path) -> None:
    if openpyxl is None:
        raise RuntimeError("需要 openpyxl 写出 .xlsx 文件：python -m pip install openpyxl")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GZX转换结果"
    ws.append(TUNNEL_OUTPUT_HEADERS)
    for t in tunnels:
        ws.append(tunnel_row(t))
    widths = [10, 8, 12, 24, 14, 14, 14, 14, 40, 32, 10, 60, 40]
    _style_sheet(ws, 1, len(tunnels), len(TUNNEL_OUTPUT_HEADERS), widths)

    routes = list(OrderedDict.fromkeys(t.route for t in tunnels))
    gzx_headers = [f[0] for f in TUNNEL_GZX_FIELDS]
    for route in routes:
        name = re.sub(r"[\\/*?:\[\]]", "_", route)[:31]
        if name == "GZX转换结果":
            name += "_明细"
        s = wb.create_sheet(name)
        s.append(gzx_headers)
        for t in [x for x in tunnels if x.route == route]:
            s.append([t.code, t.name, t.start_chainage, t.length, t.height])
        _style_sheet(s, 1, sum(1 for x in tunnels if x.route == route), 5,
                     [12, 28, 16, 14, 14])

    sm = wb.create_sheet("路线汇总")
    sm.append(["路线", "隧道数", "起点桩号范围", "说明"])
    for route in routes:
        ts = [x for x in tunnels if x.route == route]
        starts = [x.start_chainage for x in ts if x.start_chainage]
        rng = (f"{min(starts, key=lambda x: float(x))} ~ {max(starts, key=lambda x: float(x))}"
               if starts else "")
        sm.append([route, len(ts), rng, "按路线单独输出 .GZX 文件，避免桩号体系混用"])
    _style_sheet(sm, 1, len(routes), 4, [14, 12, 32, 50])

    nt = wb.create_sheet("规则与参数说明")
    nt.append(["GZX字段序号", "字段名称", "填写规则 / 来源", "本次默认参数"])
    for i, (fname, desc) in enumerate(TUNNEL_GZX_FIELDS, 1):
        nt.append([i, fname, desc, ""])
    nt.append([])
    nt.append(["本次转换参数", "值", "说明", ""])
    for label, key, note in [
        ("隧道高度", "tunnel_height", "源表无高度列时采用默认 5 m，需按设计复核"),
        ("隧道长度口径", "tunnel_length_source", "column=优先源表长度列；chainage=按终点−起点桩号重算"),
        ("左右幅代号", "tunnel_code_mode", "name=按名称/备注含左/右幅判 6/7，其余 3；route=Z*→6、Y*→7；all3=统一 3"),
    ]:
        nt.append([label, str(cfg.get(key, "")), note, ""])
    nt.append([])
    nt.append(["路线分文件规则", "桩号中 K 之前的代号（如 Y3K、Y4K、Y5K、Z1K）表示该构造物所属路线；"
                              "K 前无代号时默认 K 线。每条路线单独输出一份 .GZX 文件，不混放。", "", ""])
    nt.append(["起迄桩号拆分", "「起迄桩号」列按 ～ / ~ / 至 / - 拆为起点与终点；起点桩号取米数写入 GZX，"
                             "终点桩号保留在表格中供长度核对。", "", ""])
    nt.append(["重要提示", "隧道 GZX 文件为 GBK/GB18030 编码文本，每行 5 个字段："
                          "代号 隧道名 起点桩号 长度 高度；请结合设计图纸复核后再导入 EICAD。", "", ""])
    _style_sheet(nt, 1, 0, 4, [16, 40, 66, 16], freeze="A2")
    for r in range(1, nt.max_row + 1):
        for c in range(1, 5):
            nt.cell(row=r, column=c).alignment = Alignment(vertical="center", wrap_text=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))


COMBINED_HEADERS = [
    "路线", "构造物类型", "序号", "构造物代号", "构造物名称", "起点桩号", "终点桩号",
    "跨径描述字符", "上部结构描述字符", "中心位置参数", "默认梁高",
    "隧道长度(m)", "隧道高度(m)", "备注", "GZX数据行", "校验提示",
]

COMBINED_ROUTE_HEADERS = [
    "类型", "构造物代号", "构造物名称", "起点桩号", "终点桩号",
    "跨径描述字符", "上部结构描述字符", "中心位置参数", "默认梁高",
    "隧道长度(m)", "隧道高度(m)", "GZX数据行",
]


def start_sort_key(rec: Bridge | Tunnel) -> float:
    try:
        return float(rec.start_chainage)
    except (TypeError, ValueError):
        return float("inf")


def combined_row(rec: Bridge | Tunnel) -> list[Any]:
    if isinstance(rec, Tunnel):
        return [rec.route, "隧道", rec.seq, rec.code, rec.name, rec.start_chainage,
                rec.end_chainage, "", "", "", "", rec.length, rec.height, rec.remark,
                rec.gzx_line, "；".join(rec.warnings)]
    return [rec.route, "桥梁", rec.seq, rec.code, rec.name, rec.start_chainage,
            rec.end_chainage, rec.span_desc, rec.structure_desc, rec.center_pos,
            rec.default_height, "", "", rec.remark, rec.gzx_line,
            "；".join(rec.warnings)]


def combined_route_row(rec: Bridge | Tunnel) -> list[Any]:
    if isinstance(rec, Tunnel):
        return ["隧道", rec.code, rec.name, rec.start_chainage, rec.end_chainage,
                "", "", "", "", rec.length, rec.height, rec.gzx_line]
    return ["桥梁", rec.code, rec.name, rec.start_chainage, rec.end_chainage,
            rec.span_desc, rec.structure_desc, rec.center_pos, rec.default_height,
            "", "", rec.gzx_line]


def write_combined_xlsx(bridges: list[Bridge], tunnels: list[Tunnel],
                        cfg: dict[str, Any], out_path: Path) -> None:
    """Write a single workbook with bridges and tunnels merged by route and chainage."""
    if openpyxl is None:
        raise RuntimeError("需要 openpyxl 写出 .xlsx 文件：python -m pip install openpyxl")
    records = list(bridges) + list(tunnels)
    routes = list(OrderedDict.fromkeys(r.route for r in records))
    ordered = sorted(records, key=lambda r: (routes.index(r.route), start_sort_key(r)))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GZX转换结果"
    ws.append(COMBINED_HEADERS)
    for r in ordered:
        ws.append(combined_row(r))
    _style_sheet(ws, 1, len(ordered), len(COMBINED_HEADERS),
                 [10, 10, 8, 12, 28, 14, 14, 42, 34, 14, 12, 14, 14, 30, 72, 34])

    # Detailed bridge / tunnel sheets for source-value auditing
    if bridges:
        bs = wb.create_sheet("桥梁明细")
        bs.append(OUTPUT_HEADERS)
        for b in bridges:
            bs.append(bridge_row(b))
        _style_sheet(bs, 1, len(bridges), len(OUTPUT_HEADERS),
                     [10, 8, 12, 26, 14, 14, 12, 12, 42, 34, 14, 12, 90,
                      14, 14, 16, 40, 34, 10, 26])
    if tunnels:
        ts = wb.create_sheet("隧道明细")
        ts.append(TUNNEL_OUTPUT_HEADERS)
        for t in tunnels:
            ts.append(tunnel_row(t))
        _style_sheet(ts, 1, len(tunnels), len(TUNNEL_OUTPUT_HEADERS),
                     [10, 8, 12, 26, 14, 14, 14, 14, 40, 32, 10, 60, 40])

    # One sheet per route, bridges and tunnels interleaved by chainage
    for route in routes:
        name = re.sub(r"[\\/*?:\[\]]", "_", route)[:31]
        if name == "GZX转换结果":
            name += "_明细"
        s = wb.create_sheet(name)
        s.append(COMBINED_ROUTE_HEADERS)
        recs = sorted([r for r in records if r.route == route], key=start_sort_key)
        for r in recs:
            s.append(combined_route_row(r))
        _style_sheet(s, 1, len(recs), len(COMBINED_ROUTE_HEADERS),
                     [10, 12, 28, 14, 14, 42, 34, 14, 12, 14, 14, 72])

    sm = wb.create_sheet("路线汇总")
    sm.append(["路线", "桥梁数", "隧道数", "构造物总数", "起点桩号范围", "说明"])
    for route in routes:
        recs = [r for r in records if r.route == route]
        starts = [r.start_chainage for r in recs if r.start_chainage]
        rng = (f"{min(starts, key=lambda x: float(x))} ~ {max(starts, key=lambda x: float(x))}"
               if starts else "")
        sm.append([route, sum(1 for r in recs if isinstance(r, Bridge)),
                   sum(1 for r in recs if isinstance(r, Tunnel)), len(recs), rng,
                   "同一路线的桥梁与隧道整合到一个 .GZX 文件，按起点桩号升序排列"])
    _style_sheet(sm, 1, len(routes), 6, [14, 12, 12, 14, 32, 58])

    nt = wb.create_sheet("规则与参数说明")
    nt.append(["项目", "规则 / 取值", "说明", ""])
    for label, value, note in [
        ("桥隧整合规则", "同一路线合并输出", "按桩号 K 前代号判定路线；桥梁(10字段)与隧道(5字段)按起点桩号升序写入同一个 <路线>.GZX"),
        ("路线分文件规则", "K 前代号即路线", "K69+668→K线；Y3K82+049→Y3线；Y4K92+557→Y4线；Z1K90+184→Z1线"),
        ("隧道命名规则", "名称末尾追加 (长度m)", '如「二铺塘隧道(363m)」，长度取源表隧道长度列；名称不含空格以免破坏 GZX 字段分隔'),
        ("隧道高度", str(cfg.get("tunnel_height", "5")), "源表无高度列时采用默认 5 m，需按设计复核"),
        ("隧道长度口径", str(cfg.get("tunnel_length_source", "column")), "column=优先源表长度列；chainage=按终点−起点桩号重算"),
        ("桥梁默认参数", f"斜交角 {cfg.get('skew','0')}，桥台长 {cfg.get('abut_start','4')}/{cfg.get('abut_end','4')}，梁高 {cfg.get('height','2.5')}",
         "源表有对应列/数据时优先取源表；需按设计复核"),
        ("编码与格式", "GBK/GB18030，CRLF", "每行以空格分隔；桥梁 10 字段、隧道 5 字段，导入 EICAD 前请复核设计值"),
    ]:
        nt.append([label, value, note, ""])
    _style_sheet(nt, 1, 0, 4, [18, 48, 72, 12], freeze="A2")
    for r in range(1, nt.max_row + 1):
        for c in range(1, 5):
            nt.cell(row=r, column=c).alignment = Alignment(vertical="center", wrap_text=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))


def write_gzx_files(records: list[Bridge] | list[Tunnel], cfg: dict[str, Any],
                    out_dir: Path, sort_within_route: bool = False) -> list[Path]:
    template = Path(cfg["template"])
    header_lines = []
    if template.exists():
        raw = template.read_bytes()
        for enc in ("gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            text = ""
        for line in text.splitlines():
            s = line.strip()
            if s.startswith("//") or not s:
                header_lines.append(line.rstrip())
    written = []
    routes = list(OrderedDict.fromkeys(r.route for r in records))
    gzx_dir = out_dir / "GZX"
    gzx_dir.mkdir(parents=True, exist_ok=True)
    expected_names = {re.sub(r"[\\/*?:\[\]]", "_", route) + ".GZX" for route in routes}
    for old in gzx_dir.glob("*.GZX"):
        if old.name not in expected_names:
            old.unlink()
    for route in routes:
        fname = re.sub(r"[\\/*?:\[\]]", "_", route) + ".GZX"
        path = gzx_dir / fname
        recs = [r for r in records if r.route == route]
        if sort_within_route:
            recs = sorted(recs, key=start_sort_key)
        lines = list(header_lines) + [r.gzx_line for r in recs]
        path.write_bytes(("\r\n".join(lines) + "\r\n").encode("gb18030", errors="replace"))
        written.append(path)
    return written


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #

def route_matches(route: str, wanted: list[str]) -> bool:
    """Match a route against user-supplied filters (exact or prefix, '线' suffix ignored)."""
    norm = re.sub(r"线$", "", route.strip()).upper()
    for w in wanted:
        key = re.sub(r"线$", "", w.strip()).upper()
        if not key:
            continue
        if norm == key or norm.startswith(key):
            return True
    return False


def parse_args(argv=None):
    p = argparse.ArgumentParser(description="将桥梁/隧道一览表转换为 EICAD 构造物文件(*.GZX)")
    p.add_argument("inputs", nargs="+",
                   help="源桥梁/隧道一览表，可同时传多个文件（如桥梁表 + 隧道表，自动按路线整合）")
    p.add_argument("--type", choices=["auto", "bridge", "tunnel"], default=None,
                   help="源表类型：auto=自动识别(默认)；bridge=桥梁表(10字段)；tunnel=隧道表(5字段)")
    p.add_argument("--output-dir", default=None, help="输出目录（默认与源文件同目录）")
    p.add_argument("--xlsx-name", default=None, help="输出表格文件名（默认 <源文件名>_GZX格式.xlsx）")
    p.add_argument("--template", default=None, help="空白.GZX 模板路径（默认使用 skill 内置 assets/空白.GZX）")
    p.add_argument("--config", default=None, help="JSON 配置文件，可覆盖默认参数")
    p.add_argument("--sheet", default=None, help="源工作表名称或从 0 起的序号（默认第 1 张表）")
    p.add_argument("--route-name", default=None, help="无分节标题时指定路线名（默认用工作表名称）")
    p.add_argument("--routes", default=None,
                   help="只输出指定路线，逗号分隔；支持前缀匹配，如 'K,Z1,Z2' 或 'K6线,Z1线,Z2线'")
    p.add_argument("--column-map", default=None,
                   help='JSON 列覆盖，如 \'{"abut_start":"R","abut_end":"S"}\'（列字母或 0 起序号）')
    p.add_argument("--center-pos-mode", choices=["length", "span_half", "span_mid"], default=None,
                   help="中心位置参数算法：length=跨径总长一半的线性跨位(默认，保留2位小数)；"
                        "span_half=总跨数/2；span_mid=所在跨跨中(x.5)")
    p.add_argument("--abutment-start", type=float, default=None, help="起点桥台长(m)")
    p.add_argument("--abutment-end", type=float, default=None, help="终点桥台长(m)")
    p.add_argument("--skew", default=None, help="斜交角，如 0d00'00\"")
    p.add_argument("--height", type=float, default=None, help="默认梁高(m)")
    p.add_argument("--split-mode", choices=["auto", "none"], default=None, help="左/右幅代号识别")
    p.add_argument("--structure-mode", choices=["join", "primary"], default=None, help="上部构造写法")
    p.add_argument("--inherit-structure", action="store_true",
                   help="源表缺少上部构造时，沿用其他路线同名桥的上部构造（需人工复核）")
    p.add_argument("--tunnel-height", type=float, default=None,
                   help="隧道默认高度(m)，源表无高度列时使用，默认 5")
    p.add_argument("--tunnel-length-source", choices=["column", "chainage"], default=None,
                   help="隧道长度口径：column=优先源表长度列(默认)；chainage=按终点−起点桩号重算")
    p.add_argument("--tunnel-code-mode", choices=["name", "route", "all3"], default=None,
                   help="隧道代号：name=按名称/备注含左/右幅判6/7其余3(默认)；route=Z*→6、Y*→7；all3=统一3")
    p.add_argument("--no-gzx", action="store_true", help="只输出表格，不生成 .GZX 文件")
    return p.parse_args(argv)


def main(argv=None) -> int:
    args = parse_args(argv)
    skill_dir = Path(__file__).resolve().parent.parent
    cfg: dict[str, Any] = {
        "template": str(skill_dir / "assets" / "空白.GZX"),
        "abut_start": "4",
        "abut_end": "4",
        "skew": "0",
        "height": "2.5",
        "split_mode": "auto",
        "structure_mode": "join",
        "inherit_structure": False,
        "center_pos_mode": "length",
        "tunnel_height": "5",
        "tunnel_length_source": "column",
        "tunnel_code_mode": "name",
    }
    if args.config:
        cfg.update(json.loads(Path(args.config).read_text(encoding="utf-8")))
    if args.abutment_start is not None:
        cfg["abut_start"] = fmt_num(args.abutment_start)
    if args.abutment_end is not None:
        cfg["abut_end"] = fmt_num(args.abutment_end)
    if args.skew is not None:
        cfg["skew"] = args.skew
    if args.height is not None:
        cfg["height"] = fmt_num(args.height)
    if args.split_mode is not None:
        cfg["split_mode"] = args.split_mode
    if args.structure_mode is not None:
        cfg["structure_mode"] = args.structure_mode
    if args.inherit_structure:
        cfg["inherit_structure"] = True
    if args.center_pos_mode is not None:
        cfg["center_pos_mode"] = args.center_pos_mode
    if args.route_name is not None:
        cfg["route_name"] = args.route_name
    if args.column_map:
        cfg["column_map"] = json.loads(args.column_map)
    if args.template is not None:
        cfg["template"] = args.template
    if args.tunnel_height is not None:
        cfg["tunnel_height"] = fmt_num(args.tunnel_height)
    if args.tunnel_length_source is not None:
        cfg["tunnel_length_source"] = args.tunnel_length_source
    if args.tunnel_code_mode is not None:
        cfg["tunnel_code_mode"] = args.tunnel_code_mode

    srcs = [Path(x).resolve() for x in args.inputs]
    out_dir = Path(args.output_dir).resolve() if args.output_dir else srcs[0].parent
    out_dir.mkdir(parents=True, exist_ok=True)
    sheet = int(args.sheet) if args.sheet is not None and str(args.sheet).isdigit() else args.sheet
    wanted = [x.strip() for x in args.routes.split(",") if x.strip()] if args.routes else None
    default_name = (f"{srcs[0].stem}_桥隧整合_GZX格式.xlsx" if len(srcs) > 1
                    else f"{srcs[0].stem}_GZX格式.xlsx")
    xlsx_name = args.xlsx_name or default_name
    xlsx_path = out_dir / xlsx_name

    bridges: list[Bridge] = []
    tunnels: list[Tunnel] = []
    input_types = []
    for src in srcs:
        table = load_table(src, sheet)
        table_type = args.type if args.type and args.type != "auto" else detect_table_type(table)
        input_types.append(f"{src.name}:{table_type}")
        if table_type == "tunnel":
            recs, _st = build_tunnels(table, cfg)
            tunnels.extend(recs)
        else:
            recs, _st = build_bridges(table, cfg)
            bridges.extend(recs)

    if wanted:
        bridges = [b for b in bridges if route_matches(b.route, wanted)]
        tunnels = [t for t in tunnels if route_matches(t.route, wanted)]

    sort_within_route = bool(bridges and tunnels)
    if bridges and tunnels:
        write_combined_xlsx(bridges, tunnels, cfg, xlsx_path)
        records: list[Bridge] | list[Tunnel] = list(bridges) + list(tunnels)
        stats = {"type": "combined", "bridges": len(bridges), "tunnels": len(tunnels),
                 "structures": len(bridges) + len(tunnels),
                 "routes": list(OrderedDict.fromkeys(r.route for r in records)),
                 "warnings": sum(len(r.warnings) for r in records)}
    elif tunnels:
        write_tunnel_xlsx(tunnels, cfg, xlsx_path)
        records = list(tunnels)
        stats = {"type": "tunnel", "tunnels": len(tunnels),
                 "routes": list(OrderedDict.fromkeys(t.route for t in tunnels)),
                 "warnings": sum(len(t.warnings) for t in tunnels)}
    else:
        write_xlsx(bridges, cfg, xlsx_path)
        records = list(bridges)
        stats = {"type": "bridge", "bridges": len(bridges),
                 "routes": list(OrderedDict.fromkeys(b.route for b in bridges)),
                 "warnings": sum(len(b.warnings) for b in bridges)}
    if wanted:
        stats["routes_filter"] = wanted

    gzx_files = [] if args.no_gzx else write_gzx_files(records, cfg, out_dir,
                                                        sort_within_route=sort_within_route)

    print(json.dumps({
        "inputs": [str(s) for s in srcs],
        "input_types": input_types,
        "xlsx": str(xlsx_path),
        "gzx_files": [str(p) for p in gzx_files],
        "stats": stats,
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
