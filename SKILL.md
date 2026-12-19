---
name: academic-ppt-template-adapter
description: Apply an academic .pptx template to a paper or research material and deliver an editable, evidence-mapped talk deck - real template inheritance (slides placed on the template's own layouts, placeholder geometry from layout/slideMaster, theme fonts and colours by reference), per-slide claim/evidence mapping with verbatim quotes and line locators, fitted font ladder with overflow records, speaker notes with timing, template/layout audit, deterministic SVG previews and optional PDF/PNG export, all from one standard-library command (result.json, slides.md, deck.json, deck.pptx, previews/, evidence map, notes, QA, template_check.md, render_log.json, changes.md).
---

# 学术 PPT 模板与格式适配（模板继承 + 版式约束 + 证据映射 + 导出记录）

一条命令把论文/研究材料套进**给定的 .pptx 模板**：克隆模板包、保留母版/版式/主题、移除模板自带样本页，
在模板自己的版式上逐页写 `<p:ph>` 占位符（几何取 layout→slideMaster 继承，字体/配色引用 theme），
按版心试算字号阶梯并记录每步收缩，同时给出页级主张、逐字证据引句与原文字号行号、讲稿/备注、
SVG 确定性预览与可选 PDF/PNG 原生导出记录。纯标准库，不联网、不读时钟、无随机数，同输入两次运行逐字节一致。

## 1. 何时使用 / 何时不用

适用：给定论文/研究材料（文本/PDF）+ 真实 `.pptx/.potx` 模板（或只给画幅/主题约束）+ 听众、场合、时长、页数，
需要交付「模板真实套用 + 页级证据映射 + 可编辑 deck + 预览/导出记录」的学术汇报 PPT。
不适用：论文精读笔记、数据重算、科研绘图、投稿排版。本 Skill 只做**模板适配、页序组织、取舍、编辑与映射**：
不新增事实、不改数值、不编造引文；所有上页陈述保留原文逐字片段；不谎称已渲染未渲染的预览。

## 2. 输入与路径契约

| 路径 | 必需 | 含义 |
|---|---|---|
| `/input/case.json` | 是 | 案例主文件：`case_id`、汇报约束（听众/场合/目标/时长/页数）、可选 `template`/`模板` 路径、可选论文文本、可选 `output_contract` |
| `/input/materials/` | 预期 | 论文与研究材料（`.md/.txt/.json/.csv/.tex` 等）；`.pdf` 在系统有 `pdftotext` 时自动提取，否则如实降级 |
| `/input/templates/`、`/input/materials/*.pptx`、`/input/materials/*.potx` | 可选 | 模板文件；`case.json` 的 `template`/`模板`/`母版` 字段指向的相对路径优先 |
| `/app/work/` | 是 | 工作目录（只建目录，不作交付物） |
| `/app/output/` | 是 | 产物目录：全部产物写在这里，`result.json` 必须存在 |
| `/skills/weekly-skill/` | 是 | 本 Skill 安装位置；脚本在 `scripts/` 下 |

模板定位顺序：`case.json` 中键名含 `template|模板|母版` 的字符串 → 相对 `case.json` 目录/`materials/`/`templates/` 解析 →
`materials/` 与 `templates/` 下第一个 `.pptx/.potx/.ppt`。找不到或损坏 → 内置主题版式降级（见 5.6）。

### 2.1 提交包根文件

| 文件 | 内容 |
|---|---|
| `SKILL.md` | 本文件；YAML frontmatter 含 `name` 与 `description` |
| `SUBMISSION.md` | 提交说明，三段小标题：好任务 / 好作品 / 好效果 |
| `GITHUB_URL.txt` | 第一行作品公开仓库地址，第二行包内相对路径 `SKILL.md` |
| `scripts/` | 六个标准库脚本（第 3 节） |
| `example/` | 作者自造样例与其真跑产物：E01（无模板→内置主题降级）与 T01（含合成模板→模板继承），均为自编数据，非任何评测案例 |

包内只放文本文件（`.md/.py/.json/.txt/.svg`），不放 pdf/docx/pptx/png 等二进制，不写账号、密码或令牌。

## 3. 资源清单

| 文件 | 作用 | 依赖 |
|---|---|---|
| `scripts/deck_plan.py` | case 元信息、章节/句子识别、页级规划（主张/要点/讲稿/时长/强度）、证据映射、问答准备、模板初检 | 标准库 `json os re zipfile xml.etree` |
| `scripts/template_engine.py` | 解析模板（sldSz/母版/版式占位符/主题字体色/母版字号）、选版式、几何解析、字号阶梯与溢出试算、克隆模板包写出每页占位符、结构自检 | 标准库 `math os re zipfile xml.etree` |
| `scripts/svg_preview.py` | 由版式几何模型确定性渲染逐页 SVG 预览（1280px 宽，EMU 等比缩放，主题主色强调） | 标准库 `xml.sax.saxutils` |
| `scripts/pptx_writer.py` | 无模板时以纯标准库写内置主题 `.pptx`（标题页 + 内容页，固定时间戳） | 标准库 `zipfile re xml.sax.saxutils` |
| `scripts/run_case.py` | **唯一入口**：一次运行落盘全部产物；任何异常也写契约同形 `result.json`（`status=partial`） | 上述四个 |
| `scripts/verify_outputs.py` | 独立复核器（不 import 内核）：产物齐全、计数一致、引句回原文行、主张/要点/数字有据、时长、pptx 结构（模板模式下 sldId↔slide↔layout↔占位符继承链、样本页清除）、SVG 预览存在合法 | 标准库 |

无第三方包、无需安装步骤；没有 pandas/numpy/python-pptx/LibreOffice 也能跑出全部文本产物与 `deck.pptx`/SVG 预览。

## 4. 调用方式

```bash
python3 /skills/weekly-skill/scripts/run_case.py \
  --case /input/case.json --work /app/work --out /app/output
```

| 参数 | 默认 | 作用 |
|---|---|---|
| `--case` | 自动查找 | 省略时依次尝试 `/input/case.json` → `/app/work/case.json` → `./case.json` → `./input/case.json` |
| `--work` | `/app/work` | 工作目录 |
| `--out` | `/app/output` | 产物目录（全部产物写在这里） |

退出码：`0` = 产物集合已写齐（正常 `status=ok`，降级 `status=partial`，看 `status`/`issue_code`/`uncertainties` 而非退出码）。

## 5. 产物与字段契约

`/app/output/` 下产物（`outputs` 字段记录相对路径）：

| 文件 | 内容 |
|---|---|
| `result.json` | 主结果：`case_id`、`task_type`、`skill_version`、`status`（`ok`/`partial`）、`title`、`audience`、`occasion`、`goal`、`duration_minutes`、`slide_limit`、`slides[]`（id/role/title/claim/bullets/evidence/strength/seconds/notes）、`backup_slides[]`、`evidence[]`、`qa[]`、`template`、`template_inheritance`（模式/版式映射/继承字号/阶梯/移除样本页数/预览文件/溢出调整）、`render`、`outputs`、`counts`（slides/backup_slides/evidence/qa/total_seconds）、`uncertainties[]`、`sources`、`reproducibility` |
| `deck.json` | 可编辑页级结构（与 `result.json` 的 slides/evidence/qa 一致），供脚本或 Agent 二次修改 |
| `deck.pptx` | 可编辑演示文件；模板可用时为**模板继承版**（见 5.4），否则内置主题版；写出失败时 `outputs.deck_pptx=null` 并写入 `uncertainties` |
| `previews/slide-NN.svg` | 逐页确定性 SVG 预览（模板模式必有；每页一个，几何与 pptx 同一模型） |
| `deck.pdf`、`previews/slide-NN.png` | 仅当 PATH 中存在 `soffice/libreoffice`（及 `pdftoppm`）并成功导出时生成并在 `outputs.deck_pdf`、`render.preview_files` 登记 |
| `slides.md` | 人读大纲：每页主张、要点、强度、秒数、讲稿、证据编号 |
| `speaker_notes.md` | 逐页讲稿与过渡句（含建议秒数） |
| `evidence_map.md` / `evidence_map.json` | 页级证据映射：证据 ID、所属页、文件:行、章节、原文逐字引句 |
| `qa_prep.md` | 预判追问（局限/方法/数据/机制/定位）与口径、引用原文 |
| `template_check.md` | 模板与版式检查：模板文件/画幅/母版·版式·样本页/主题/母版字号；生成模式；字号阶梯；版式选择；逐页几何继承与溢出试算表；收缩记录；导出与预览状态；问题清单 |
| `render_log.json` | 渲染与版本记录：`mode`（`template_inheritance`/`builtin_theme`）、`preview_status`、`preview_files`、`export_status`（`exported`/`unavailable`/`failed`/`not_attempted`）、`export_note`、`native_export.attempted`、字体、模板、`slides_written`、`bytes`、`removed_sample_slides`、`layouts`、`overflow_adjustments` |
| `changes.md` | 取舍记录：哪些原文句未上正文页及理由；仅组织压缩、不新增事实 |
| `summary.md` | 一页摘要与逐页一览 |
| `run-log.json` | 各步骤计数与状态（含 `apply_template`、`render_previews`；无时间戳） |

### 5.1 页级规划规则

- **页数**：`slide_limit`（case 显式给出）或 `round(时长分钟 × 1.2)`，夹在 5–20；结果页 = `min(4, max(1, 页数上限 − 5))`，固定页 = 封面 + 背景与问题 + 数据与方法 + 局限与边界 + 结论与要点。
- **每页一个主张**：`claim` 是原文关键句的逐字前缀（≤46 字，超出加 `…`，不改写）。
- **要点**：≤3 条（备用页 ≤4 条），为同节其他原句/首从句的逐字片段（≤38 字），与主张去重。
- **证据强度**：含限定词（可能/或许/尚需/有待/提示/…）→「限定」；含数值且含结果提示 →「较强」；仅结果提示 →「中等」；否则「弱」。
- **时长**：非封面页按权重（背景 1.0 / 方法 1.2 / 结果 1.25 / 局限 1.0 / 结论 0.8）分得 `92% × 时长` 的时间，按 5 秒取整、单向不超总时长。
- **讲稿/备注**：格式「本页要讲清：…… 依据见原文「文件」第 N 行（章节）。可补充：……。 过渡：下一页「标题」。」；过渡句按实际下一页标题填写。
- **备用页**：`backup_slides` 汇总含数值的高分原句，供答问引用，不计时，不写入 `deck.pptx`。

### 5.2 证据映射规则（不可编造）

- 每条 `evidence[]`：`{id, slide, file, line, section, section_heading, quote, kind}`；`quote` 必须是对应文件第 `line` 行（允许跨行 ±1）的**连续逐字子串**；`file` 是相对案例目录的路径（如 `materials/paper.md`）。
- 幻灯片主张、要点、问答要点中的**每个数字**都必须出现在其证据引句里；找不到就不写。
- 无法找到原文依据时：`qa` 对应条目留空引句并写明「原文未明确」，同时记入 `uncertainties`，不虚构。
- 独立复核：`python3 scripts/verify_outputs.py --case /input/case.json --out /app/output` 逐条验证以上约束，`problems: 0` 表示产物自洽。

### 5.3 问答准备

预判 1–6 问，标签：`局限`、`方法`、`数据`、`机制`、`定位`。每问 1 条口径要点 + 证据 ID；`qa_prep.md` 末尾列对应原文引句。

### 5.4 模板继承与格式适配契约（有模板时）

- **克隆模板包**：保留模板的 `[Content_Types].xml`、`ppt/presentation.xml`、母版、全部版式、主题、媒体与 `docProps`；移除模板自带样本页（`ppt/slides/slideN.xml` 及其 rels、`ppt/notesSlides/*` 及对应 Override/Relationship），按生成的页数重建 `sldIdLst` 与关系；`sldId` 从 256 递增，新 `rId` 取现有最大编号之后不冲突值。`app.xml` 的 `<Slides>` 同步更新为生成页数。
- **版式选择**：封面优先 `type="title"` 且含 `ctrTitle` 的版式；正文优先含标题占位符 + 单个内容占位符（`body/obj/tx`，排除 `title/ctrTitle/subTitle/dt/ftr/sldNum/hdr`）的版式，`obj`>`tx`>单内容>其他；无合适内容版式时退回 `blank` 版式并显式文本框补齐（记 `问题清单`）。
- **占位符继承**：每页只用 `<p:ph type=… idx=…>` 写标题/副标题/正文，形状不带几何（`<p:spPr/>`），由 PowerPoint 沿 `slide → slideLayout → slideMaster → theme1.xml` 继承位置、字号、字体与配色；正文主张用 `<a:schemeClr val="accent1"/>`、页脚用 `tx1`、文字不写死字体颜色，沿用 `+mj-lt/+mn-lt` 主题字体。
- **几何解析**：占位符矩形取 layout 同名/同 idx 占位符的 `a:xfrm`；layout 无 xfrm 时取 master 占位符 xfrm；都没有才用内置比例框。几何来源逐形状记录为 `layout`/`master`/`default`/`computed`。
- **字号阶梯**：以母版 `titleStyle/bodyStyle` 默认字号为上限，封面标题 ≤36pt、副标题 ≤20pt；正文标题 ≤28pt、主张 ≤min(0.72×标题,20)pt、要点 ≤min(0.56×标题,16)pt；页脚 9pt；下限标题 18pt、主张 12pt、要点 11pt。
- **溢出试算与收缩**：按版心宽估算行数（CJK 1.0 / 空格 0.32 / 西文 0.55 字宽）与行高（1.22×字号 + 0.28×段间），超出可用高度则每步降 1pt（到下限为止，最多 24 步）；每次缩放写入 `template_check.md` 收缩记录与 `render.overflow_adjustments`；仍溢出则记 `问题清单` 与 `uncertainties`（不压到不可读、不隐瞒）。
- **页脚**：右下角确定性文本框「Sxx · 第 i/N 页 · 建议 s 秒」（封面无秒数），不覆盖版式占位符。
- **标题页副标题**：由听众 · 场合、目标（时长 · 正文页数）组成，使用版式 `subTitle` 占位符；版式无副标题占位符时显式文本框写在默认副标题框内并记录。

### 5.5 导出渲染与预览契约（位图/外部渲染器铁律）

- **落盘顺序**：全部文本产物（含 `deck.json`、`template_check.md`、`render_log.json`）与首版 `result.json` 必须在尝试位图/PDF 转换**之前**写完；转换只更新 `render_log.json`、`template_check.md` 与 `result.json` 的渲染字段。
- **SVG 预览**：模板模式下逐页 `previews/slide-NN.svg` 由同一几何模型确定性渲染（与 pptx 同坐标、同字号、同换行估计），不依赖外部工具；`render.preview_status` 记 `svg_rendered`。
- **原生导出**：仅在 `deck.pptx` 写出成功后尝试；依次查找 `soffice`、`libreoffice`（`--headless --convert-to pdf --outdir <out>`），**总预算 60 秒、单个转换器 ≤15 秒**（`shutil.which` 跳过不存在者，超时/非零退出/异常只记录不抛出）；PDF 成功后若有 `pdftoppm` 再在剩余预算内导出 PNG（≤15 秒）。成功：`export_status=exported`、`outputs.deck_pdf=deck.pdf`、`previews/slide-N.png` 追加进 `preview_files`、`preview_status` 追加 `+native_png`。无转换器：`export_status=unavailable`；转换器失败/超时：`export_status=failed`。绝不因导出失败影响其余产物。
- **诚实记录**：未成功导出时绝不声称已渲染 PDF/PNG；`render_log.json` 的 `native_export.attempted` 列出每个工具的结果（`not_found`/`ok`/`rc_N`/`TimeoutExpired` 等）。

### 5.6 异常处理与降级（不确定性写入 `uncertainties`）

以下每种异常的处理方式与不确定性记录：

| 情形 | 行为 |
|---|---|
| 找不到 `case.json` | `issue_code=missing_case`，写契约同形 `result.json`（`status=partial`）+ `slides.md`/`summary.md`/`run-log.json` |
| `case.json` 非法 JSON / 非对象 | `issue_code=invalid_json` / `invalid_case`，同上，退出码 0（产物不空） |
| 无材料文本/PDF 提取失败 | 先试 case 内嵌长文本；仍无 → `no_material_text`；PDF 失败写 `uncertainties` 并继续其余材料 |
| 文本无章节标题 | 按位置比例分配前 22% 背景 / 22–48% 方法 / 48–86% 结果 / 其余讨论 |
| 未提供模板 | 内置主题版式（`mode=builtin_theme`）；`status=ok`，`template_check.md` 如实写「未提供」 |
| 模板损坏/缺母版或版式 | `status=partial`；写问题清单与 `uncertainties`；降级内置主题版式并提供全部内容产物 |
| 版式缺所需占位符 | 该形状改用显式文本框（`default` 几何或 `subTitle` 默认框），记 `问题清单` |
| 最小字号仍溢出 | 保留文本不截断，记 `问题清单`/`uncertainties` 与 `fits=false` 记录 |
| `deck.pptx` 写出异常 | `outputs.deck_pptx=null` + `uncertainties`，其余产物照常 |
| 导出转换器缺失/超时 | 降级为 `export_status=unavailable/failed`，SVG 预览仍在，全部产物不丢 |
| 可选 `output_contract` | 声明的字段名若不同，按别名映射在 `result.json` 顶层暴露（如 `pages→slides`、`citations→evidence`），并记 `contract_fields` |

## 6. 最小示例（作者自造）

**E01（无模板→内置主题）**：`example/public-task/E01/case.json`（听众=课题组组会，8 分钟，≤10 页）
+ `materials/paper.md`（自编 5 节短文：海藻糖预处理乳酸片球菌冻干存活率）。

```bash
python3 scripts/run_case.py --case example/public-task/E01/case.json --work /tmp/w --out /tmp/o
python3 scripts/verify_outputs.py --case example/public-task/E01/case.json --out /tmp/o   # problems: 0
```
真跑（`example/outputs/E01/` 随包）：`status=ok`、`mode=builtin_theme`；正文 9 页 + 备用 1 页；证据 28 条全部回查原文行号；问答 5 问；总时长 440 秒 ≤ 8 分钟；`preview_status=not_rendered`。

**T01（含模板→模板继承）**：`example/public-task/T01/case.json` + `templates/corporate_template.pptx`
（由 `example/public-task/T01/make_demo_template.py` 确定性生成：1 母版 3 版式、主题 `Aptos Display / 等线 Light`、主色 `C0504D`、2 页样本页）+ `materials/paper.md`。

```bash
python3 example/public-task/T01/make_demo_template.py example/public-task/T01/templates/corporate_template.pptx
python3 scripts/run_case.py --case example/public-task/T01/case.json --work /tmp/w2 --out /tmp/o2
python3 scripts/verify_outputs.py --case example/public-task/T01/case.json --out /tmp/o2   # problems: 0
```
真跑（`example/outputs/T01/` 随包）：`status=ok`、`mode=template_inheritance`；封面落 `slideLayout1.xml (title)`、正文落 `slideLayout2.xml (obj)`；2 页样本页被替换；9 页 `previews/slide-01..09.svg`；`export_status=unavailable`（本机无 soffice/libreoffice，如实记录）；同输入连跑两次全部产物（含 `deck.pptx`、SVG）md5 逐字节一致。

## 7. 适用边界与已知局限

- 组织方式是**抽取式**的：主张、要点、引句均为原文逐字片段；文档无章节标题/无标点时页序按比例估计，可能弱于人工结构判断。
- 模板继承覆盖标题/副标题/正文占位符与主题字体色、常用内容版式；不套用图片占位符、SmartArt、图表对象与动画，多媒体/图表图片按文本要点呈现。
- 字号为按估算行高收缩的确定性阶梯，非 PowerPoint 自动排版引擎的精确测量；`template_check.md` 给出每次试算的预计/可用高度供复核。
- 原生 PDF/PNG 导出取决于运行环境是否有 `soffice/libreoffice`（及 `pdftoppm`）；无则只提供确定性 SVG 预览并如实记 `unavailable`。
- 不覆盖论文精读、数据重算、科研绘图与正式排版；不替作者下新结论。
