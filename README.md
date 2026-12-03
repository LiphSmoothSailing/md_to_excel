# Markdown ↔ Excel 转换工具集

> 版权所有 © 李鹏虎 (Li Penghu)　保留所有权利
> 仅供个人学习与非商业用途；商业使用须经作者书面同意。
> 作者邮箱：gs_lipenghu@qq.com

本项目以 Skill 的形式提供 Markdown 与 Excel 之间的双向转换，包括两类版式：

- **设计书版式**（`doubao-design-doc-excel` 系列）：遵循 `design_template.xlsx`，适用于
  API 設計書 / 要件定義書 / 詳細設計書 / 详细设计书。**所有设计书转换一律使用本模板，不得改用其他模板或另起版式。**
- **普通版式**（`md-to-excel-plain` / `excel-to-md-plain`）：不使用模板，只把 Markdown 表格转成 Excel 表格，
  其余内容保持 Markdown 源码。

---

## 技能一览

| 技能 | 方向 | 用途 | 主脚本 |
| --- | --- | --- | --- |
| `doubao-design-doc-excel` | MD → 设计书 Excel | 按模板版式生成设计书，mermaid 渲染为图片 | `md_to_design_excel.py` |
| `doubao-design-doc-excel` | 校验 | 回读设计书 Excel，对照模板检查版式 | `verify_design_excel.py` |
| `doubao-design-doc-excel-to-md` | 设计书 Excel → MD | 把按模板生成的设计书还原为 Markdown | `design_excel_to_md.py` |
| `md-to-excel-plain` | MD → 普通 Excel | 表格转 Excel 表格，其余内容保持源码 | `md_to_plain_excel.py` |
| `excel-to-md-plain` | 普通 Excel → MD | 带边框的表格区域还原为 Markdown 表格 | `excel_to_md_plain.py` |

各技能的详细流程与约束见对应目录下的 `SKILL.md`。

---

## 目录结构

```
md_to_excel/
├── output/                                   # 转换产物默认输出目录
├── temp/                                     # 临时文件 / 验证脚本（可随时清理）
├── .agents/skills/
│   ├── doubao-design-doc-excel/              # MD → 设计书 Excel
│   │   ├── SKILL.md
│   │   ├── assets/design_template.xlsx       # 版式基准模板（唯一权威，勿改）
│   │   └── scripts/
│   │       ├── md_to_design_excel.py         # 转换脚本（MD / blocks JSON）
│   │       └── verify_design_excel.py        # 版式校验脚本
│   ├── doubao-design-doc-excel-to-md/        # 设计书 Excel → MD
│   │   ├── SKILL.md
│   │   ├── scripts/design_excel_to_md.py
│   │   └── tests/test_design_excel_to_md.py
│   ├── md-to-excel-plain/                    # MD → 普通 Excel
│   │   ├── SKILL.md
│   │   ├── scripts/md_to_plain_excel.py
│   │   └── tests/test_md_to_plain_excel.py
│   └── excel-to-md-plain/                    # 普通 Excel → MD
│       ├── SKILL.md
│       ├── scripts/excel_to_md_plain.py
│       └── tests/test_excel_to_md_plain.py
├── requirements.txt                          # Python 依赖清单
├── LICENSE
└── README.md                                 # 本文件
```

输出目录约定（各脚本缺省值，可用参数覆盖）：

| 用途 | 位置 | 覆盖参数 |
| --- | --- | --- |
| 设计书模板（唯一权威） | Skill 内 `assets/design_template.xlsx` | `--template` |
| 设计书 / 普通 Excel 产物 | `./output/<源文件名>.xlsx` | `--output` |
| Markdown 产物 | `./output/<源文件名>.md` | `--output` |
| mermaid 中间文件 / 临时脚本 | `./temp/` | — |

所有缺省路径都相对于**当前工作目录**，目录不存在时会自动创建。

---

## 环境要求

| 组件 | 版本 | 用途 | 是否必需 |
| --- | --- | --- | --- |
| Python | 3.8 及以上 | 运行全部脚本 | 必需 |
| openpyxl | 3.1 及以上 | 读写 `.xlsx` | 必需 |
| Pillow | 10.0 及以上 | 嵌入图片、读取嵌入图片 | 含图片时必需 |
| Node.js | 18 及以上（建议 LTS） | 运行 mermaid-cli | 仅设计书含 mermaid 图时需要 |
| `@mermaid-js/mermaid-cli`（`mmdc`） | 最新版 | 把 mermaid 渲染为 PNG | 同上 |

检查环境：

```powershell
python --version
node --version
npm --version
```

### 安装 Python 依赖

在 `md_to_excel` 目录下执行：

```powershell
pip install -r requirements.txt
```

`requirements.txt` 内容：

```
openpyxl>=3.1      # 生成 Excel（必需）
Pillow>=10.0       # 嵌入图片 / Mermaid 渲染图（嵌图必需）
```

### 安装 Mermaid 渲染工具（可选）

Mermaid 是文本描述语言，Excel 无法直接显示，需要先用 `mermaid-cli` 渲染为 PNG 再嵌入。

1. 安装 Node.js：从 https://nodejs.org 下载 **LTS** 版本，安装时保持勾选「Add to PATH」，安装后重启终端。
2. 安装 mermaid-cli：

   ```powershell
   npm install -g @mermaid-js/mermaid-cli
   ```

   首次安装会下载 Chromium 内核（约几百 MB），请保持联网。
3. 新开一个终端，验证：

   ```powershell
   mmdc --version
   ```

**不需要 Mermaid 时可跳过本节。** 此时设计书中的 ` ```mermaid ` 代码块会降级为普通代码块，
内容不丢失，只是不渲染成图。降级时脚本会在 stderr 输出一行 `warning`，其中包含 mmdc 的首条错误信息，
便于排查（例如 Chromium 启动失败）。

---

## 使用方法

### 一、设计书：MD → 设计书 Excel（`doubao-design-doc-excel`）

#### 推荐：交给大模型 Agent 执行

在豆包等 Agent 中直接下达任务即可，Agent 会读取技能并按版式铁律执行：

> 请按照 .agents/skills/doubao-design-doc-excel/ 技能将 XXXXX.md 转换成 excel

Agent 会自动完成：加载模板、保留前 6 行头部、列宽与模板一致、长内容用合并单元格承载、
渲染表格与代码、mermaid 渲染为图片嵌入，并运行校验脚本。

#### 方式 1：直接转换 Markdown（保留原文语言）

```powershell
python .agents\skills\doubao-design-doc-excel\scripts\md_to_design_excel.py --input <源.md>
```

指定输出与标题：

```powershell
python .agents\skills\doubao-design-doc-excel\scripts\md_to_design_excel.py `
  --input <源.md> --output <目标.xlsx> --title "<A1标题>"
```

- 缺省输出 `./output/<源文件名>.xlsx`，文档标题（A1）取首个 `#` 标题。
- **同名输出会被直接覆盖**（本脚本没有 `--force` 保护），转换前请确认目标文件可以覆盖。

#### 方式 2：渲染 blocks JSON（适合先翻译或整理内容）

当需要把 Markdown 翻译后再转换（专业术语、代码、URL、文件路径、页面文案原样保留）时，
先整理为 blocks JSON，再渲染：

```powershell
python .agents\skills\doubao-design-doc-excel\scripts\md_to_design_excel.py `
  --blocks <blocks.json> --output <目标.xlsx> --sheet-name "<sheet名>"
```

blocks JSON 为列表，元素按序渲染：

```json
[
  ["chapter", "1. ドキュメント概要"],
  ["table", ["項目", "内容"], [["機能", "キャンセル"], ["対象ページ", "cancel.php"]]],
  ["note", "正文段落，可含 \\n 多行"],
  ["code", "代码 / JSON 示例"]
]
```

| 类型 | 格式 | 说明 |
| --- | --- | --- |
| `chapter` | `["chapter", "文本"]` | 章节标题（深灰底白字） |
| `section` | `["section", "文本"]` | 子节标题（浅灰底） |
| `table` | `["table", [表头...], [[行...], ...]]` | 表格，超过 3 列时第 4 列起并入第 3 列 |
| `note` | `["note", "文本"]` | 正文段落，`\n` 为段内换行 |
| `code` | `["code", "文本"]` | 代码 / JSON 示例（浅灰底 Consolas） |
| `mermaid` | `["mermaid", "代码"]` | 流程图，渲染为图片；失败时降级为代码文本 |

脚本会校验 block 的类型与结构，非法输入会直接报错并指出下标位置，例如 `blocks[1]: 未知的 block 类型 'tabel'`。

#### 表格单元格的特殊写法

- `<br>`（大小写不敏感，可写 `<br/>`）→ 单元格内换行
- `\|` → 单元格内的 `|`

md 输入与 blocks 输入规则一致。

#### 参数一览

| 参数 | 说明 |
| --- | --- |
| `--input` | 输入 Markdown 路径（与 `--blocks` 二选一） |
| `--blocks` | blocks JSON 路径（与 `--input` 二选一） |
| `--output` | 输出 xlsx 路径（缺省：`./output/<源文件名>.xlsx`） |
| `--template` | 模板路径（缺省：Skill 内 `assets/design_template.xlsx`） |
| `--title` | A1 文档标题（缺省：MD 模式取首个 `#`，blocks 模式保留模板标题） |
| `--sheet-name` | sheet 名（缺省：取 A1 标题，截断 31 字符） |

#### 转换后校验

```powershell
python .agents\skills\doubao-design-doc-excel\scripts\verify_design_excel.py `
  --output <目标.xlsx> [--sheet-name <期望sheet名>] [--template <模板.xlsx>]
```

退出码 0 = 全部通过，1 = 有失败项。检查内容：

- 单 sheet 且可见；sheet 名与 `--sheet-name` 一致（若给出）
- 列宽、`defaultColWidth` 与模板完全一致
- 前 6 行的合并区、值（仅 A1 标题与 `#REF!` 清理两处允许差异）、行高与模板一致
- 第 7 行起没有残留的模板行高；合并区互不重叠
- 报告嵌入图片的数量（信息项）

脚本不校验内容完整性，章节数与关键表格数据需人工抽查。

#### 版式铁律（转换时不可违反）

1. **保留模板前 6 行头部**：标题、サービス名 / 案件名 / 作成日 / 作成者 / 更新日 / 更新者信息区、
   プロジェクト種別 / ID / 予定工数 / リリース予定日及复选框区，值、样式、合并、行高原样保留；
   模板自带的 `=#REF!` 断链公式清空值但保留样式；模板首 sheet 原为 hidden，必须改为 visible。
2. **列宽与模板完全一致，绝不改列宽**：默认列宽 0.8cm（≈4.3 字符）；显式列宽仅
   `A=3.25`、`AF=4.5`、`AG=3.25`。
3. **长内容一律用合并单元格承载**：内容从第 7 行起，按模板列段合并，禁止拉宽列或拆列。
4. **配色与字体沿用模板体系**：章节标题深灰 `FF666666` 底白字 Meiryo 11 粗体；子节 `FFD9D9D9` 底
   Meiryo 10 粗体；表头深灰底白字 + thin 黑边框；数据 Meiryo 9 + thin 黑边框；代码 `FFF2F2F2` 底 Consolas 10；
   正文 Meiryo 10 无填充。
5. **输出单 sheet**：只保留一个设计书 sheet，且可见。

内容区列段（B..BC，1-based）：

| 表格列数 | 列段合并 |
| --- | --- |
| 2 / 3 列 | 动态分配：按各列「表头 + 数据」的最大显示宽度占比切分 B..BC，不改任何列宽 |
| 1 列 / 章节 / 正文 / 代码 | `B:BC`（约 682） |

### 二、设计书：设计书 Excel → MD（`doubao-design-doc-excel-to-md`）

把按上面版式生成的设计书还原为 Markdown。识别依据是单元格的样式（底色、字体、边框、合并区），
所以只适用于本模板生成的文件。

```powershell
python .agents\skills\doubao-design-doc-excel-to-md\scripts\design_excel_to_md.py `
  --input <源.xlsx> [--output <目标.md>] [--force]
```

| 参数 | 说明 |
| --- | --- |
| `--input` | 输入 xlsx（design_template 版式，必需） |
| `--output` | 输出 md（缺省：`./output/<源文件名>.md`） |
| `--force` | 输出已存在时允许覆盖（缺省拒绝） |

还原规则：

| Excel 样式 | Markdown |
| --- | --- |
| A1 标题 | `# 标题` |
| 深灰底的整行合并（章节） | `## 章节` |
| 浅灰底的整行合并（子节） | `### 子节` |
| 带细边框的连续行（表格） | GFM 管道表格，单元格换行 → `<br>`，`|` → `\|` |
| 浅灰底 + Consolas（代码） | 代码围栏，JSON 自动标 `json` |
| 其余整行合并文字（正文） | 段落，多行按行还原 |
| 内嵌图片 | 导出 PNG 到 `<输出名>_images/`，并以相对路径 `![流程图 N](...)` 引用 |

第 1–6 行的模板头部（サービス名、作成者等）不进入正文，保存为 HTML 注释 `<!-- 版式头部（模板信息） ... -->`。

**无法还原的信息**（生成时已丢失，Excel 中不存在）：

- mermaid 源码：只能导出图片，不能还原为代码块
- 行内反引号与 `**粗体**`：生成时已去除
- 表格对齐标记：统一输出为 `---`
- 超过 3 列的表格：第 4 列起已并入第 3 列，无法拆回
- 第 4 级及以下标题：已降为子节，还原为 `###`

### 三、普通版式：MD → Excel（`md-to-excel-plain`）

只把 Markdown 管道表格转为 Excel 表格，其余内容（标题、段落、列表、代码块、分隔线等）
以 Markdown 源码原文写入单元格，不加模板版式。

```powershell
python .agents\skills\md-to-excel-plain\scripts\md_to_plain_excel.py --input <源.md> --verify
```

| 参数 | 说明 |
| --- | --- |
| `--input` | 输入 Markdown 路径（UTF-8，必需） |
| `--output` | 输出 xlsx（缺省：`./output/<源文件名>.xlsx`） |
| `--sheet-name` | sheet 名（缺省取源文件名，超 31 字符截断） |
| `--font` | 字体名（缺省 `宋体`） |
| `--font-size` | 字号（缺省 `11`） |
| `--blank-lines` | 空行处理：`keep`（缺省，源里几个空行就留几个）/ `collapse`（连续空行合并为一行）/ `drop`（全部删除） |
| `--excel-table` | 把每张表注册为真正的 Excel 表格对象（ListObject，带筛选）。与 `--merge-layout` **互斥** |
| `--merge-layout` | 固定基础列宽模式：所有列等宽（`--base-col-width`），每张表按内容合并基础列为宽单元格，表与表之间互不影响列宽 |
| `--base-col-width` | `--merge-layout` 下的基础列宽（缺省 `10`） |
| `--min-col-width` | 自适应列宽下限（缺省 `5`） |
| `--max-col-width` | 自适应列宽上限（缺省 `60`，超出部分自动换行） |
| `--strip-bold` | 把 `**bold**` 渲染为真粗体并删除 `**`；反引号内的 `**` 不动。缺省保留 `**` 原文 |
| `--verify` | 生成后回读 xlsx 校验：非表格行逐行一致、表格行数一致；失败时退出码 1 |
| `--force` | 输出文件已存在时允许覆盖（缺省拒绝，避免误盖其他产物） |

要点：

- 表格单元格中的 `<br>` 转为单元格内换行；`\|` 还原为 `|`。
- 标题行保留 `#`，与正文同字体、同字号，不加粗。
- 非表格行不换行，文字会溢出到右侧空白单元格，即使 A 列很窄也能完整显示。
- **默认输出 `./output/<源文件名>.xlsx` 与设计书转换的默认输出同名**，目标已存在时会报错退出，需要覆盖时加 `--force`，或用 `--output` 另存为 `<源文件名>.plain.xlsx`。
- 以 `=` 开头的文字按纯文本保存，不会被 Excel 当成公式执行。

### 四、普通版式：普通 Excel → MD（`excel-to-md-plain`）

与 `md-to-excel-plain` 互逆：把带细边框的单元格区域还原为 Markdown 表格，A 列无边框的文本行原样写回。

```powershell
python .agents\skills\excel-to-md-plain\scripts\excel_to_md_plain.py --input <源.xlsx> [--output <目标.md>] [--force]
```

| 参数 | 说明 |
| --- | --- |
| `--input` | 输入 xlsx 路径（必需） |
| `--output` | 输出 md（缺省：`./output/<源文件名>.md`） |
| `--force` | 输出已存在时允许覆盖（缺省拒绝） |

还原规则：

- 表格识别：A 列有细左边框的连续行视为一张表，第一行为表头。
- 对齐标记根据表头与数据单元格的水平对齐反推。
- 单元格内的 `|` 转义为 `\|`，单元格内换行还原为 `<br>`。
- 粗体 run 包回 `**...**`；标题行与表头的结构性加粗不包 `**`。
- 合并区按表头的锚点列还原，多出的空列不进入表格。
- 只读取第一个 active sheet；不读取字体颜色、填充、列宽、行高。

---

## 验证（各技能自测）

修改脚本后请运行对应的自测。每个自测退出码 0 表示全部通过。

```powershell
# 普通版式：MD → Excel（可选参数：真实 md 路径，用于逐格对照）
python .agents\skills\md-to-excel-plain\tests\test_md_to_plain_excel.py [真实md路径]

# 普通版式：Excel → MD
python .agents\skills\excel-to-md-plain\tests\test_excel_to_md_plain.py

# 设计书：Excel → MD（往返校验，依赖 doubao-design-doc-excel 生成测试文件）
python .agents\skills\doubao-design-doc-excel-to-md\tests\test_design_excel_to_md.py [真实md路径]
```

---

## 版权声明

本软件仅供个人学习与非商业用途使用。未经作者书面同意，不得用于任何商业目的
（包括但不限于销售、集成到商业产品、提供商业服务等）。如需商业授权，请先联系作者征得同意。

作者：李鹏虎　邮箱：gs_lipenghu@qq.com
