# beitie-zhushou / 打印背贴排版助手

根据报告厅座位表 Excel 生成可直接打印裁切的 A4 背贴 Word 文档。

国内镜像：<https://gitee.com/kriswu071023/beitie-zhushou>

- 每页 3 个名字，100pt 方正小标宋简体
- 左/中/右区分页，空位留空，整页空跳过
- 可只打左/中/右或组合；按排模式同排 3 人一页（`--zones 中左 --order row`）
- 13/14 排合并，两字姓名加空格，括号名两行
- 输出标准 `.docx`，Word / WPS / LibreOffice 可用

## 下载

| 文件 | 用途 |
| --- | --- |
| `beitie-zhushou.zip` | 完整 Skill 包，推荐 |
| `beitie-zhushou.skill` | Qoder / Claude 安装包 |
| `beitie-zhushou-使用说明.pdf` | 中文使用说明 |

## 给 AI 的拉取指令

把下面这句话发给支持联网和代码执行的 AI。

GitHub：

> 下载 `https://raw.githubusercontent.com/kriswu071023/beitie-zhushou/main/beitie-zhushou.zip`，解压后按 `SKILL.md` 安装并使用。

Gitee（国内校园网优先）：

> 下载 `https://gitee.com/kriswu071023/beitie-zhushou/raw/main/beitie-zhushou.zip`，解压后按 `SKILL.md` 安装并使用。

## 安装

- Qoder / Claude：拖入 `.skill`，或解压后把 `beitie-zhushou` 文件夹放进 skills 目录。
- Codex / 编码 Agent：解压后读 `AGENTS.md`，运行 `python scripts/generate_beitie.py "座位表.xlsx"`。
- 普通对话工具：上传 `beitie-zhushou-使用说明.pdf` 和座位表。

## 分区 / 按排

```bash
python scripts/generate_beitie.py "座位表.xlsx" --zones 中左 --order row --verify
```

- `--zones`：`左` / `中` / `右` / `左中` / `中右` / `左右` / `全区`
- `--order row`：同一排 3 人一页，排内左→中→右；默认 `tier` 是原来的 3 排分组。

## 环境

- Python 3.10+，只用标准库。
- `--verify` 仅 Windows + Word；其他系统去掉该参数。
- 字体建议安装“方正小标宋简体”，否则查看器会替换字体。

## 隐私

文档已脱敏，不含真实姓名；成品背贴 docx 不在仓库中。
