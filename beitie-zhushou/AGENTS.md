# beitie-zhushou — 打印背贴排版助手

Portable skill for generating Chinese A4 chair-back name tags (背贴) from a seat-table Excel file.

## Read first

- `SKILL.md` — full layout rules and CLI options.
- `references/layout-815.json` — block and seat layout for 815报告厅.

## Run

```bash
python scripts/generate_beitie.py "<seat-table.xlsx>" --verify

# Zone / row mode
python scripts/generate_beitie.py "<seat-table.xlsx>" --zones 中左 --order row --verify
```

- `--zones` accepts 左/中/右, combinations such as 左中/中右/左右, or 全区.
- `--order row` keeps all names of one physical row together (3 per page), ordered left → center → right. `--order tier` is the default 3-row grouping.
- Output: one `.docx` next to the xlsx, named `<hall>背贴YY年M月D日 HH时MM分修改.docx`; zone/row runs append suffixes such as `-左中-按排`.
- Requires Python 3.10+; uses the standard library only.
- `--verify` uses Microsoft Word COM and only works on Windows. Omit it on macOS/Linux.
- Font: 方正小标宋简体. If it is not installed, the document still generates but the viewer substitutes the font.

## Key rules

- A4 portrait, 3 names per page, 100pt font, centered.
- Blocks print in this order: left → center → right → guest appendix.
- Blank seats keep a blank cell; only fully blank pages are skipped.
- 815 center rows 13-14 form one group; left/right rows use wall-based groups.
- Only left-block guests need tags; center/right guests are desk cards (names come from the seat table).
- Two-character names get two spaces; parenthetical names use 72pt + 56pt on two lines.

Do not change the layout without reading `SKILL.md` and `references/layout-815.json`.
