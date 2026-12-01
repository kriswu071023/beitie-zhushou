# beitie-zhushou / 打印背贴排版助手

Generate printable A4 chair-back name tags (背贴) from a seat-table Excel file.

根据报告厅座位表 Excel 生成可直接打印裁切的 A4 背贴 Word 文档。

## Quick start / 快速开始

```bash
python scripts/generate_beitie.py "座位表.xlsx" --verify
```

Output / 输出：座位表同目录下生成 `815背贴YY年M月D日 HH时MM分修改.docx`。

## Package contents / 包内容

| File | Purpose |
| --- | --- |
| `SKILL.md` | Agent Skill instructions (skills-compatible tools) |
| `AGENTS.md` | Short execution guide for Codex and other coding agents |
| `使用说明.md` / `使用说明.pdf` | Human guide in Chinese, with rules and precautions |
| `scripts/generate_beitie.py` | Generator script, Python 3.10+, standard library only |
| `assets/背贴模板.docx` | A4 three-row template |
| `references/layout-815.json` | 815报告厅 block/seat layout |

## Compatibility / 兼容性

- Qoder / Claude and other Agent Skill tools: install `beitie-zhushou.skill` or copy this folder into the skills directory.
- Codex / other coding agents: read `AGENTS.md`, then run the script.
- Chat-only tools (DeepSeek, Wordbuddy, etc.): upload `使用说明.pdf` and the seat-table Excel; follow the guide. The document is standard `.docx` and opens in Word, WPS and LibreOffice.
- `--verify` is Windows + Word only. The `.docx` generation works on Windows, macOS and Linux with Python 3.10+.
- Font recommendation: 方正小标宋简体. Without it, the viewer substitutes a font; check before printing.

## Docs / 文档

- `使用说明.pdf` — recommended for sharing with classmates and teachers.
- `使用说明.md` — same content in Markdown.
- `SKILL.md` — full layout rules and CLI reference.
