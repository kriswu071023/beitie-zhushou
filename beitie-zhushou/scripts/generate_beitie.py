#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""根据 815 报告厅座位表 Excel 生成背贴 Word 文档。

每页 A4 竖版 3 个名字，100pt 方正小标宋简体；按左/中/右区分页；
空白座位保留空格，整页全空则跳过；最后一排人少时横向拼页。
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
FONT = "方正小标宋简体"

SEAT_RE = re.compile(r"^\s*(\d+)\s*排\s*[-—－–]\s*(\d+)\s*号\s*$")
FONT_RPR = f'<w:rFonts w:ascii="{FONT}" w:eastAsia="{FONT}"/>'
FONT_RPR_HINT = f'<w:rFonts w:hint="eastAsia" w:ascii="{FONT}" w:eastAsia="{FONT}"/>'
BORDERS = (
    '<w:tblBorders>'
    '<w:top w:val="single" w:color="auto" w:sz="4" w:space="0"/>'
    '<w:left w:val="single" w:color="auto" w:sz="4" w:space="0"/>'
    '<w:bottom w:val="single" w:color="auto" w:sz="4" w:space="0"/>'
    '<w:right w:val="single" w:color="auto" w:sz="4" w:space="0"/>'
    '<w:insideH w:val="single" w:color="auto" w:sz="4" w:space="0"/>'
    '<w:insideV w:val="single" w:color="auto" w:sz="4" w:space="0"/>'
    '</w:tblBorders>'
)
CELL_MARGINS = (
    '<w:tblCellMar>'
    '<w:top w:w="0" w:type="dxa"/>'
    '<w:left w:w="108" w:type="dxa"/>'
    '<w:bottom w:w="0" w:type="dxa"/>'
    '<w:right w:w="108" w:type="dxa"/>'
    '</w:tblCellMar>'
)
ROW_OPEN = (
    '<w:tr><w:tblPrEx>' + BORDERS + CELL_MARGINS + '</w:tblPrEx>'
    '<w:trPr><w:trHeight w:val="4535" w:hRule="atLeast"/></w:trPr>'
    '<w:tc><w:tcPr><w:tcW w:w="7937" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>'
)
ROW_CLOSE = '</w:tc></w:tr>'

BLANK_P = (
    '<w:p><w:pPr><w:jc w:val="center"/><w:rPr>' + FONT_RPR +
    '<w:sz w:val="200"/><w:szCs w:val="200"/></w:rPr></w:pPr></w:p>'
)

DEFAULT_LAYOUT = {
    "hall": "815报告厅",
    "blocks": [
        {
            "name": "左区",
            "seats": [1, 2, 3, 4, 5, 6],
            "main_rows": 13,
            "fixed_tiers": [[1, 2, 3], [4, 5, 6], [7, 8]],
            "chunk_from": 9,
        },
        {
            "name": "中区",
            "seats": [7, 8, 9, 10, 11, 12, 13],
            "main_rows": 14,
            "fixed_tiers": [[1, 2, 3], [4, 5, 6], [7, 8, 9], [10, 11, 12], [13, 14]],
            "chunk_from": 15,
        },
        {
            "name": "右区",
            "seats": [14, 15, 16, 17, 18, 19],
            "main_rows": 13,
            "fixed_tiers": [[1, 2, 3], [4, 5, 6], [7, 8]],
            "chunk_from": 9,
        },
    ],
    "guest_appendix": {"name": "嘉宾补充", "blocks": ["左区"]},
}


def q(tag: str) -> str:
    return f"{{{XLSX_NS}}}{tag}"


def col_to_num(ref: str) -> int:
    m = re.match(r"([A-Z]+)", ref)
    if not m:
        raise ValueError(f"无效单元格引用: {ref}")
    n = 0
    for ch in m.group(1):
        n = n * 26 + (ord(ch) - 64)
    return n


def normalize_name(raw) -> str | tuple[str, str] | None:
    """两字姓名加两个空格；带括号的拆成 (姓名, 括号) 两行。"""
    if raw is None:
        return None
    s = str(raw).replace("\r", "").strip()
    if not s:
        return None
    if "\n" in s:
        lines = [x.strip() for x in s.split("\n") if x.strip()]
        if not lines:
            return None
        base = re.sub(r"\s+", "", lines[0])
        suffix = "".join(lines[1:]).strip()
        return (base, suffix) if suffix else normalize_name(base)
    m = re.match(r"^(.*?)(（.*）|\(.*\))$", s)
    if m:
        return (re.sub(r"\s+", "", m.group(1)), m.group(2).strip())
    t = re.sub(r"\s+", "", s)
    if len(t) == 2:
        return f"{t[0]}  {t[1]}"
    return t


def find_sheet_path(z: zipfile.ZipFile, sheet_name: str | None = None) -> str:
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    sheets = wb.find(q("sheets"))
    if sheets is None or len(sheets) == 0:
        raise ValueError("Excel 中没有工作表")
    rid = None
    for sh in sheets:
        if sheet_name is None or sh.attrib.get("name") == sheet_name:
            rid = sh.attrib.get(f"{{{REL_NS}}}id")
            break
    if rid is None:
        raise ValueError(f"找不到工作表: {sheet_name}")
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = None
    for rel in rels:
        if rel.attrib.get("Id") == rid:
            target = rel.attrib.get("Target")
            break
    if not target:
        raise ValueError("找不到工作表文件")
    target = target.lstrip("/")
    if not target.startswith("xl/"):
        target = "xl/" + target
    return target


def read_xlsx(path: Path, sheet_name: str | None = None):
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root:
                shared.append("".join(t.text or "" for t in si.iter(q("t"))))
        sheet_path = find_sheet_path(z, sheet_name)
        ws = ET.fromstring(z.read(sheet_path))
        cells: dict[tuple[int, int], str] = {}
        for row in ws.find(q("sheetData")):
            r = int(row.attrib["r"])
            for c in row.findall(q("c")):
                ref = c.attrib.get("r")
                if not ref:
                    continue
                cn = col_to_num(ref)
                t = c.attrib.get("t")
                v = c.find(q("v"))
                inline = c.find(q("is"))
                if t == "s" and v is not None and v.text is not None:
                    val = shared[int(v.text)]
                elif t == "inlineStr" and inline is not None:
                    val = "".join(x.text or "" for x in inline.iter(q("t")))
                elif v is not None:
                    val = v.text or ""
                else:
                    val = ""
                cells[(r, cn)] = val
    return cells


def parse_seat_table(cells: dict[tuple[int, int], str]):
    labels = []
    for (r, c), v in cells.items():
        m = SEAT_RE.match((v or "").strip())
        if m:
            labels.append((int(m.group(1)), int(m.group(2)), r, c))
    if not labels:
        raise ValueError("未找到座位号（如“1排-01号”），请确认表结构")

    label_rows = {r for _, _, r, _ in labels}
    by_row: dict[int, list[tuple[int, int]]] = {}
    for _, seat_no, r, c in labels:
        by_row.setdefault(r, []).append((c, seat_no))
    best_row = max(by_row, key=lambda r: len(by_row[r]))
    col_seat = dict(by_row[best_row])

    names: dict[int, dict[int, object]] = {}
    conflicts = []
    for row_no, seat_no, r, c in labels:
        # 以列位置为准：个别行（如左区7排）的座位号标签会整体错位一格
        logical_seat = col_seat.get(c, seat_no)
        nm = None if (r + 1) in label_rows else normalize_name(cells.get((r + 1, c)))
        slot = names.setdefault(row_no, {})
        if logical_seat in slot and slot[logical_seat] != nm:
            conflicts.append(f"{row_no}排-{logical_seat:02d}号")
        slot[logical_seat] = nm

    guest_row = None
    for (r, _), v in cells.items():
        if (v or "").strip() == "嘉宾席":
            guest_row = r if guest_row is None else min(guest_row, r)
    guests: dict[int, object] = {}
    unknown_guests = []
    if guest_row is not None:
        for (r, c), v in cells.items():
            if r != guest_row:
                continue
            s = (v or "").strip()
            if not s or s == "嘉宾席":
                continue
            seat = col_seat.get(c)
            if seat is None:
                unknown_guests.append(s)
                continue
            nm = normalize_name(s)
            if nm is not None:
                guests[seat] = nm

    info = {
        "labels": len(labels),
        "conflicts": conflicts,
        "unknown_guests": unknown_guests,
    }
    return names, guests, info


def pad3(vals):
    vals = list(vals)[:3]
    return vals + [None] * (3 - len(vals))


def build_sections(names, guests, layout):
    sections = []

    for block in layout["blocks"]:
        seats = block["seats"]
        pages = []

        def emit_tier(tier):
            for seat in seats:
                vals = []
                for row in tier:
                    vals.append(guests.get(seat) if row == "guest" else names.get(row, {}).get(seat))
                if any(v is not None for v in vals):
                    pages.append(pad3(vals))

        def emit_horizontal(row):
            vals = [names.get(row, {}).get(seat) for seat in seats]
            vals = [v for v in vals if v is not None]
            for i in range(0, len(vals), 3):
                pages.append(pad3(vals[i:i + 3]))

        for tier in block.get("fixed_tiers", []):
            emit_tier(tier)

        start = block.get("chunk_from", 1)
        if block.get("guest_tier"):
            if any(guests.get(seat) for seat in seats):
                emit_tier(block["guest_tier"])
                start = 3
            else:
                start = 1

        main_rows = block.get("main_rows", 13)
        for row in range(start, main_rows + 1, 3):
            emit_tier(list(range(row, min(row + 3, main_rows + 1))))

        max_row = 0
        for row, row_names in names.items():
            if row > main_rows and any(row_names.get(seat) is not None for seat in seats):
                max_row = max(max_row, row)
        if max_row > main_rows:
            extra = list(range(main_rows + 1, max_row + 1))
            for i in range(0, len(extra), 3):
                chunk = extra[i:i + 3]
                if len(chunk) == 1:
                    emit_horizontal(chunk[0])
                else:
                    emit_tier(chunk)

        if pages:
            sections.append({"name": block["name"], "pages": pages})

    appendix = layout.get("guest_appendix")
    if appendix:
        ap_pages = []
        for block_name in appendix.get("blocks", []):
            block = next(b for b in layout["blocks"] if b["name"] == block_name)
            vals = [guests[s] for s in block["seats"] if s in guests]
            for i in range(0, len(vals), 3):
                ap_pages.append(pad3(vals[i:i + 3]))
        if ap_pages:
            sections.append({"name": appendix.get("name", "嘉宾补充"), "pages": ap_pages})

    page_no = 1
    for sec in sections:
        sec["start"] = page_no
        sec["end"] = page_no + len(sec["pages"]) - 1
        page_no += len(sec["pages"])
    return sections


def normal_p(text: str) -> str:
    return (
        '<w:p><w:pPr><w:jc w:val="center"/><w:rPr>' + FONT_RPR +
        '<w:sz w:val="200"/><w:szCs w:val="200"/></w:rPr></w:pPr>'
        '<w:r><w:rPr>' + FONT_RPR_HINT +
        '<w:sz w:val="200"/><w:szCs w:val="200"/></w:rPr>'
        '<w:t xml:space="preserve">' + escape(text) + '</w:t></w:r></w:p>'
    )


def special_p(base: str, suffix: str) -> str:
    p1 = (
        '<w:p><w:pPr><w:jc w:val="center"/><w:rPr>' + FONT_RPR_HINT +
        '<w:sz w:val="144"/><w:szCs w:val="144"/></w:rPr></w:pPr>'
        '<w:r><w:rPr>' + FONT_RPR_HINT +
        '<w:sz w:val="144"/><w:szCs w:val="144"/></w:rPr>'
        '<w:t xml:space="preserve">' + escape(base) + '</w:t></w:r></w:p>'
    )
    p2 = (
        '<w:p><w:pPr><w:jc w:val="center"/><w:rPr>' + FONT_RPR +
        '<w:sz w:val="200"/><w:szCs w:val="200"/></w:rPr></w:pPr>'
        '<w:r><w:rPr>' + FONT_RPR_HINT +
        '<w:sz w:val="112"/><w:szCs w:val="112"/></w:rPr>'
        '<w:t xml:space="preserve">' + escape(suffix) + '</w:t></w:r></w:p>'
    )
    return p1 + p2


def make_row(value) -> str:
    if value is None:
        content = BLANK_P
    elif isinstance(value, tuple):
        content = special_p(value[0], value[1])
    else:
        content = normal_p(value)
    return ROW_OPEN + content + ROW_CLOSE


def write_docx(template: Path, out_path: Path, rows_xml: str):
    with zipfile.ZipFile(template) as zi:
        xml = zi.read("word/document.xml").decode("utf-8")
        tbl_start = xml.find("<w:tbl>")
        if tbl_start < 0:
            raise ValueError("模板中未找到表格")
        m = re.search(r"<w:tr(?:\s|>)", xml[tbl_start:])
        if not m:
            raise ValueError("模板表格中没有行")
        first_tr = tbl_start + m.start()
        tbl_end = xml.find("</w:tbl>", first_tr)
        if tbl_end < 0:
            raise ValueError("模板表格不完整")
        new_xml = xml[:first_tr] + rows_xml + xml[tbl_end:]
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zo:
            for item in zi.infolist():
                data = zi.read(item.filename)
                if item.filename == "word/document.xml":
                    data = new_xml.encode("utf-8")
                zo.writestr(item, data)


def name_text(value) -> str:
    if isinstance(value, tuple):
        return value[0] + value[1]
    return str(value)


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    for i in range(2, 1000):
        candidate = path.with_name(f"{path.stem}({i}){path.suffix}")
        if not candidate.exists():
            return candidate
    raise FileExistsError(f"输出文件已存在且无法重命名: {path}")


def default_output_name(now: datetime, hall: str = "815报告厅") -> str:
    m = re.match(r"^(\d+)", hall)
    prefix = m.group(1) if m else hall
    return (
        f"{prefix}背贴{now.year % 100:02d}年{now.month}月{now.day}日 "
        f"{now.hour:02d}时{now.minute:02d}分修改.docx"
    )


def verify_with_word(path: Path):
    path = Path(path).resolve()
    ps = (
        "$ErrorActionPreference='Stop';"
        "$w=New-Object -ComObject Word.Application;"
        "$w.Visible=$false;$w.DisplayAlerts=0;"
        f"$d=$w.Documents.Open('{str(path).replace(chr(39), chr(39) * 2)}',$false,$true);"
        "$p=$d.ComputeStatistics(2);"
        "$d.Close($false);$w.Quit();"
        "[Console]::Out.Write($p)"
    )
    try:
        r = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
            capture_output=True, text=True, timeout=180,
        )
        if r.returncode != 0:
            return None, (r.stderr or r.stdout).strip()
        return int(r.stdout.strip()), None
    except Exception as exc:
        return None, str(exc)


def load_layout(path: str | None):
    if path:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    default_path = Path(__file__).resolve().parent.parent / "references" / "layout-815.json"
    if default_path.exists():
        return json.loads(default_path.read_text(encoding="utf-8"))
    return DEFAULT_LAYOUT


def main() -> int:
    parser = argparse.ArgumentParser(description="根据座位表生成背贴 docx")
    parser.add_argument("xlsx", help="座位表 xlsx 路径")
    parser.add_argument("--outdir", help="输出目录，默认与座位表同目录")
    parser.add_argument("--name", help="输出文件名，默认按日期时间生成")
    parser.add_argument("--template", help="模板 docx 路径")
    parser.add_argument("--layout", help="布局 JSON 路径")
    parser.add_argument("--sheet", help="工作表名，默认第一个工作表")
    parser.add_argument("--print-pages", action="store_true", help="打印每页3格内容")
    parser.add_argument("--json", action="store_true", help="以 JSON 输出摘要")
    parser.add_argument("--verify", action="store_true", help="调用 Word 验证页数")
    parser.add_argument("--dry-run", action="store_true", help="只生成页面计划，不写 docx")
    args = parser.parse_args()

    xlsx = Path(args.xlsx)
    if not xlsx.exists():
        print(f"错误：找不到座位表 {xlsx}", file=sys.stderr)
        return 1

    if args.template:
        template = Path(args.template)
    else:
        template = Path(__file__).resolve().parent.parent / "assets" / "背贴模板.docx"
    if not template.exists():
        print(f"错误：找不到模板 {template}", file=sys.stderr)
        return 1

    try:
        cells = read_xlsx(xlsx, args.sheet)
        names, guests, parse_info = parse_seat_table(cells)
        layout = load_layout(args.layout)
        sections = build_sections(names, guests, layout)
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1

    seat_count = sum(1 for row in names.values() for v in row.values() if v is not None)
    total_pages = sum(len(sec["pages"]) for sec in sections)
    total_names = sum(1 for sec in sections for page in sec["pages"] for v in page if v is not None)

    used_guest_seats = set()
    for block in layout["blocks"]:
        if block.get("guest_tier") and any(guests.get(s) for s in block["seats"]):
            used_guest_seats.update(s for s in block["seats"] if s in guests)
    appendix = layout.get("guest_appendix")
    if appendix:
        for block_name in appendix.get("blocks", []):
            block = next(b for b in layout["blocks"] if b["name"] == block_name)
            used_guest_seats.update(s for s in block["seats"] if s in guests)
    unused_guests = [name_text(guests[s]) for s in sorted(guests) if s not in used_guest_seats]
    expected = seat_count + len(used_guest_seats)

    warnings = []
    if total_names != expected:
        warnings.append(
            f"名字数量不一致：输出 {total_names}，应为 {expected}"
            f"（座位 {seat_count} + 嘉宾背贴 {len(used_guest_seats)}）"
        )
    if parse_info["conflicts"]:
        warnings.append("座位号重复且姓名不同：" + "、".join(parse_info["conflicts"]))
    if parse_info["unknown_guests"]:
        warnings.append("有嘉宾未匹配到座位列：" + "、".join(parse_info["unknown_guests"]))
    for row, row_names in names.items():
        for seat, value in row_names.items():
            if isinstance(value, str) and len(value.replace(" ", "")) > 4:
                warnings.append(f"名字较长，可能超出格子：{row}排-{seat:02d}号 {value}")

    counter = Counter()
    for sec in sections:
        for page in sec["pages"]:
            for value in page:
                if value is not None:
                    counter[name_text(value)] += 1
    duplicates = {k: v for k, v in counter.items() if v > 1}

    summary = {
        "output": None,
        "source": str(xlsx),
        "template": str(template),
        "total_pages": total_pages,
        "total_rows": total_pages * 3,
        "total_names": total_names,
        "seat_names": seat_count,
        "guest_names": len(used_guest_seats),
        "guests_unused": unused_guests,
        "sections": [
            {
                "name": sec["name"],
                "pages": len(sec["pages"]),
                "start": sec["start"],
                "end": sec["end"],
                "names": sum(1 for page in sec["pages"] for v in page if v is not None),
            }
            for sec in sections
        ],
        "warnings": warnings,
        "duplicates": duplicates,
    }

    if args.print_pages:
        page_no = 1
        plan = []
        for sec in sections:
            for page in sec["pages"]:
                plan.append({
                    "page": page_no,
                    "section": sec["name"],
                    "slots": [name_text(v) if v is not None else "" for v in page],
                })
                page_no += 1
        summary["page_plan"] = plan

    if not args.json and args.print_pages:
        page_no = 1
        for sec in sections:
            print(f"--- {sec['name']} ---")
            for page in sec["pages"]:
                slots = [name_text(v) if v is not None else "（空）" for v in page]
                print(f"{page_no:>3}  " + " | ".join(slots))
                page_no += 1
        print()

    if args.dry_run:
        if args.json:
            print(json.dumps(summary, ensure_ascii=False, indent=2))
        else:
            print("（dry-run：未写入 docx）")
        return 0

    outdir = Path(args.outdir) if args.outdir else xlsx.parent
    outdir.mkdir(parents=True, exist_ok=True)
    out_name = args.name if args.name else default_output_name(datetime.now(), layout.get("hall", ""))
    if not out_name.lower().endswith(".docx"):
        out_name += ".docx"
    out_path = unique_path(outdir / out_name).resolve()

    rows_xml = "".join(make_row(v) for sec in sections for page in sec["pages"] for v in page)
    try:
        write_docx(template, out_path, rows_xml)
    except PermissionError:
        print(f"错误：无法写入 {out_path}，请先关闭 Word 中打开的该文件", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"错误：写入 docx 失败：{exc}", file=sys.stderr)
        return 1

    summary["output"] = str(out_path)

    if args.verify:
        count, err = verify_with_word(out_path)
        if count is None:
            warnings.append(f"Word 页数校验失败：{err}")
        elif count != total_pages:
            warnings.append(f"Word 实际页数 {count}，预期 {total_pages}")
        else:
            summary["word_pages"] = count

    if args.json:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    else:
        print(f"已生成：{out_path}")
        print(f"总页数：{total_pages}（每页3格，共 {total_pages * 3} 格）")
        print(f"名字数：{total_names}（座位 {seat_count} + 嘉宾背贴 {len(used_guest_seats)}）")
        if unused_guests:
            print("未做背贴的嘉宾（台卡）：" + "、".join(unused_guests))
        print("分区：")
        for sec in summary["sections"]:
            print(f"  {sec['name']}：第 {sec['start']}-{sec['end']} 页（{sec['pages']} 页，{sec['names']} 个名字）")
        if duplicates:
            print("同名不同座位：" + "，".join(f"{k}×{v}" for k, v in duplicates.items()))
        for warning in warnings:
            print(f"提示：{warning}")
        if "word_pages" in summary:
            print(f"Word 校验页数：{summary['word_pages']}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
