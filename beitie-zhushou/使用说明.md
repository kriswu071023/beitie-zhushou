# 打印背贴排版助手（beitie-zhushou）· 使用说明与注意事项

## 一、这个工具做什么

输入一份报告厅座位表 Excel，输出一份可直接打印的 A4 背贴 Word 文档：

- A4 竖版，每页 3 个名字；
- 名字 100pt 方正小标宋简体，居中；
- 页面横线是裁切线，打印后裁成 3 条，一条贴一把椅子；
- 一次生成一份合并文档，文件名自动带日期和时间；
- 可选只打左/中/右或任意组合；`--order row` 按物理排连续分页，同一排 3 人一页，裁完这一摞就是这一排。

当前按 815 报告厅规则配置：左区、中区、右区、嘉宾补充。

## 二、文件清单

Skill 包（`.skill` / `.zip`，本质都是 ZIP）解压后：

```
beitie-zhushou/
├── SKILL.md                 # Agent Skill 主文件（AI 读取）
├── AGENTS.md                # Codex 等编码 Agent 的最短执行指令
├── README.md                # 中英文快速说明
├── 使用说明.md               # 本说明
├── 使用说明.pdf              # 本说明的 PDF 版，适合发给同学/老师
├── scripts/
│   └── generate_beitie.py   # 生成脚本（Python 3.10+，只用标准库）
├── assets/
│   └── 背贴模板.docx          # A4 三行模板（字体、边框、页边距）
└── references/
    └── layout-815.json      # 815 报告厅分区规则
```

## 三、安装 / 打开方式

### Qoder、Claude 等支持 Agent Skill 的工具

把 `beitie-zhushou.skill` 拖进对话框安装；或解压后把整个 `beitie-zhushou` 文件夹放到用户 Skill 目录：

- Qoder：`C:\Users\<用户名>\.qoder-cn\skills\`
- Claude：按对应客户端的 Skills 目录放置

安装后如当前会话未识别，重启会话或执行 `/skills reload`。

### Codex 或其他编码 Agent

解压后把 `beitie-zhushou` 文件夹放进项目，或直接让 Agent 读取该文件夹。先读 `AGENTS.md`，它会指向 `SKILL.md` 和生成脚本。

### DeepSeek、Wordbuddy 等普通对话工具

上传 `使用说明.pdf` 和座位表 Excel，按说明操作。若工具支持代码执行，让它运行：

```bash
python scripts/generate_beitie.py "座位表.xlsx"
```

若只支持对话、不能执行代码，可让 AI 按 PDF 里的规则给出排版结果，或改用能运行 Python 的工具。

## 四、怎么用

### 对话方式

1. 把座位表 Excel 发给 AI；
2. 说“按 815 规则做背贴”，或输入 `/beitie-zhushou`；
3. AI 会在座位表同目录生成 `815背贴YY年M月D日 HH时MM分修改.docx`；
4. 查看 AI 报告的页数、分区、台卡嘉宾、同名提示。

### 命令行方式

```powershell
cd beitie-zhushou
python scripts/generate_beitie.py "D:\Qoder WORK\座位表（815报告厅）12.1日19点34分.xlsx" --verify
```

常用参数：

| 参数 | 作用 |
| --- | --- |
| `--print-pages` | 打印每页 3 格内容清单，核对用 |
| `--dry-run` | 只算页面计划，不写 docx |
| `--json` | 输出 JSON 摘要 |
| `--outdir` / `--name` | 指定输出目录 / 文件名 |
| `--sheet` | 指定工作表，默认第一个 |
| `--template` | 指定模板 docx |
| `--layout` | 指定布局 JSON |
| `--verify` | 调用 Word 校验页数（仅 Windows） |
| `--zones` | 只打部分分区：`左`/`中`/`右`/`左中`/`中右`/`左右`/`全区`，默认全区 |
| `--order` | `tier` 按 3 排分组（默认）；`row` 按物理排连续分页 |

### 分区 / 按排打印

默认是“全区 + 按 3 排分组”。如果只想打某区、组合区，或让同一排的人连续排在一摞纸上：

```powershell
# 只打左区，按排
python scripts/generate_beitie.py "座位表.xlsx" --zones 左 --order row --verify

# 中+左 合并成一份，排内按左→中→右
python scripts/generate_beitie.py "座位表.xlsx" --zones 中左 --order row --verify

# 全区，按排
python scripts/generate_beitie.py "座位表.xlsx" --zones 全区 --order row --verify

# 只打中区，保持原来的分组
python scripts/generate_beitie.py "座位表.xlsx" --zones 中 --order tier --verify
```

- `--zones` 支持 `左`、`中`、`右`、`左中`/`中左`、`中右`/`右中`、`左右`、`全区`/`全`/`all`；英文 `left,center,right` 也可以。
- `--order row`：每页 3 个名字同属一排，按左→中→右连续排；一排 14 人就连续 5 页（3+3+3+3+2），整页全空跳过。空位保留，左区嘉宾仍放最后的“嘉宾补充”。
- `--order tier`：原规则，按左/中/右区、每 3 排一组；默认。
- 多区合并成一份文件；文件名自动加 `-左中`、`-全区`、`-按排` 等后缀。

## 五、815 排版规则

- 分区顺序：左区 → 中区 → 右区 → 嘉宾补充。
- 左区：`1-3排`、`4-6排`、`7-8排`、`9-11排`、`12-13排`，每列一页。
- 中区：`1-3排`、`4-6排`、`7-9排`、`10-12排`、`13-14排`，每列一页；13、14 排合并减少空白。
- 右区：`1-3排`、`4-6排`、`7-8排`、`9-11排`、`12-13排`，每列一页。
- 嘉宾：只有左区嘉宾做背贴（嘉宾补充页，名单以座位表为准）。
- 中区 6 位、右区 2 位嘉宾用台卡，不做背贴（名单以座位表为准）。
- 空位保留，整页全空才跳过。
- 两字姓名中间加两个空格；括号名第一行 72pt、第二行 56pt。
- 8 排只出现一次，不重复贴。
- 按排模式（`--order row`）：每页 3 个名字同属一排，排内左→中→右；13/14 排不再合并，各自按排输出；空位保留，整页全空跳过；8 排仍只出现一次。
- 多区合并成一份；组合写法 `左中`/`中左` 都按左→中排，`中右`/`右中` 都按中→右排，`左右` 按左→右排。

以 12.1 座位表为例：默认分组为左区 1-29 页、中区 30-64 页、右区 65-88 页、嘉宾补充 89 页，共 89 页；全区按排 80 页；左中按排 68 页；左区按排 27 页。换表后页码会按规则重新计算，以运行结果为准。

## 六、输出文件名

示例：`815背贴26年12月1日 22时38分修改.docx`

- 分区/按排模式会自动加后缀，如 `815背贴26年12月2日 17时36分修改-左中-按排.docx`、`...-全区-按排.docx`。
- Windows 文件名不能含半角冒号，所以用“时/分”；
- 重复运行不会覆盖旧文件，会自动加 `(2)`、`(3)`。

## 七、换座位表 / 换报告厅

1. 排数、列数变化：直接运行，脚本按“每列 3 个一页、整页空跳过、常规排之外的单排横排”处理。
2. 换报告厅：复制 `references/layout-815.json` 修改，运行时加 `--layout 新布局.json`：
   - `hall`：厅名（输出文件名前缀取开头数字）；
   - `blocks[].seats`：各区座位号；
   - `blocks[].main_rows`：常规排数；
   - `blocks[].fixed_tiers`：固定分组；
   - `blocks[].chunk_from`：从第几排开始按 3 排一组；
   - `guest_appendix`：末尾嘉宾补充页取哪些区。
3. 换模板：加 `--template 新模板.docx`。
4. 指定输出：`--outdir`、`--name`。

## 八、注意事项（重要）

1. 字体：打印电脑必须安装“方正小标宋简体”。没有该字体会被替换，打印前务必目检。
2. Word：`--verify` 需要本机安装 Word，且只在 Windows 可用；没有 Word 也能生成 docx，但请手动核对页数。
3. Python：需要 Python 3.10 或更高版本；脚本只用标准库，不需要 pip 安装任何东西。
4. 文件占用：docx 正在 Word 中打开时无法写入，先关闭再运行。
5. 同名提示：脚本会列出“同名不同座位”（例如同一姓名出现在两个座位），需人工确认是同一人还是重名。
6. 座位标签错位：脚本按列位置映射，个别行标签整体错位（如左区 7 排）不会排错。
7. 台卡嘉宾：中区、右区嘉宾不打印；如果以后也要背贴，在 layout 里配置 `guest_tier` 或 `guest_appendix`。
8. 13/14 排：默认分组按列合并为 `[13排, 14排, 空]`；按排模式不合并，第 13 排、第 14 排分别输出。
9. 打印：A4、100% 比例，不要选“适应页面”；裁切线是表格横线。
10. 输出目录默认是座位表所在目录；不要改模板的页面设置，否则行高和页数会变。

## 九、兼容性说明

| 工具 / 环境 | 推荐用法 |
| --- | --- |
| Qoder | 拖入 `beitie-zhushou.skill` 安装，或复制文件夹到 `.qoder-cn/skills/` |
| Claude（支持 Skills） | 安装 `beitie-zhushou.skill` 或复制到 Skills 目录 |
| Codex / 编码 Agent | 解压后读 `AGENTS.md`，按里面的命令执行 |
| DeepSeek / Wordbuddy / 普通对话 | 上传 `使用说明.pdf` + 座位表；支持代码执行时运行脚本 |
| Word / WPS / LibreOffice | 直接打开生成的 `.docx`；建议安装方正小标宋简体 |
| Windows | 全功能，可用 `--verify` |
| macOS / Linux | 可生成 docx，不能用 `--verify`；字体缺失会替换 |

`.skill` 和 `.zip` 内容完全相同；只接受 ZIP 的工具用 `.zip`，Qoder 用 `.skill` 更直接。

## 十、分享给同学 / 老师

- 会装 Skill 的同学：发 `beitie-zhushou.skill`（Qoder/Claude）或 `beitie-zhushou.zip`（其他工具）。
- 只想看说明的老师：发 `beitie-zhushou-使用说明.pdf`。
- 需要直接改代码的同学：给 `beitie-zhushou.zip`，解压后看 `AGENTS.md`、`SKILL.md`、`scripts/generate_beitie.py`。

## 十一、生成后验收

- 总页数、各分区页码范围；按排模式检查每排页码范围、每排第一页是否从该排左侧开始；
- 每区首页、左区 01 号墙位页、中区 13/14 合并页、嘉宾补充页；
- 台卡嘉宾人数是否为 8；
- 是否有同名提示；
- 字体是否为方正小标宋简体，裁切线是否完整。

## 十二、常见问题

- 提示“找不到模板”：确认 `assets/背贴模板.docx` 在 Skill 目录内，或用 `--template` 指定。
- 提示“未找到座位号”：座位表标签需形如 `1排-01号`。
- 页数与预期不符：先 `--print-pages` 看页面计划，再检查标签行和姓名行是否成对。
- 生成文件打不开或页数不对：用 Word 打开检查，或加 `--verify` 重新生成。
- macOS / Linux 报 Word 相关错误：去掉 `--verify` 即可。
