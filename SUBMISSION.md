# SUBMISSION

## 好任务

学术汇报里最常见的一步不是“写幻灯片”，而是**把论文套进一份给定的模板**：论文是连续叙述，模板是离散的母版/版式/占位符约束。
现有 Agent 的典型失败正是题面列出的那几条：论文原文整段粘进默认模板、母版与版式没有真正继承；文本框溢出后把字号压到不可读；
图表与图号错位；只修好封面和前三页；导出后字体被替换、图片丢失。结果“像一份 PPT”，却进不了真实科研流程。
本题要求做一个可被 Agent 调用的 Skill，在 3 个固定案例上交付：**模板被真实套用（继承链可查）、页内内容与源论文逐字对得上、
版式与导出结果可按记录复跑并逐页核对**的学术汇报。

## 好作品

本提交是纯标准库、单命令、确定性的 Skill（`scripts/run_case.py`），输入 `/input/case.json`、`/input/materials/` 与可选模板
（`case.json` 的 `template` 字段或 `/input/templates/`、`materials/*.pptx`），一次运行在 `/app/output` 写齐全部产物：

- **模板继承写出**（`scripts/template_engine.py`）：克隆模板包、保留母版/版式/主题/媒体，移除模板自带样本页，按生成页数重建
  `sldIdLst` 与关系；每页只写 `<p:ph>` 占位符（`ctrTitle/subTitle/title/body`），几何由 `slide → slideLayout → slideMaster`
  继承，字体与配色用 `+mj-lt/+mn-lt`、`schemeClr accent1/tx1` 引用 `theme1.xml`；按版式占位符结构选版式（封面用 title 版式、
  正文用单内容占位符版式、缺失时回退 master 几何或显式文本框）；按版心宽估算行数与行高，超出则按 1pt 步长下调字号并逐条记录
  收缩（含下限与“仍溢出”告警）。
- **页级证据映射**：每条证据 `{id, slide, file, line, section, quote}` 的 `quote` 是对应原文文件该行的逐字片段；
  每页 1 条主张 + ≤3 条要点、每个数字都能在引句中找到；讲稿带建议秒数与下一页过渡；5 类预判问答（局限/方法/数据/机制/定位）
  全部挂证据编号。
- **可核验的交付件**：`result.json`、`deck.json`、`deck.pptx`、`previews/slide-NN.svg`（与 pptx 同一几何模型的确定性预览）、
  `slides.md`、`speaker_notes.md`、`evidence_map.md/.json`、`qa_prep.md`、`template_check.md`（逐页几何来源/初始→最终字号/
  预计与可用高度/收缩记录/导出状态/问题清单）、`render_log.json`（模式、预览、导出、`native_export.attempted`）、
  `changes.md`、`summary.md`、`run-log.json`；`verify_outputs.py` 独立复核（不 import 内核），`problems: 0`。
- **导出与预览**：全部文本产物与首版 `result.json` 先落盘，再在总预算 60 s、单转换器 ≤15 s 内尝试 `soffice/libreoffice`
  导出 PDF（有 `pdftoppm` 再导 PNG）；缺失/超时/失败只降级记录（`unavailable`/`failed`），不影响其余产物。
- **异常路径**：缺 case、坏 JSON、无材料、模板损坏、版式缺占位符、最小字号仍溢出、pptx 写出失败、转换器超时均有明确降级与
  `uncertainties` 说明；坏输入也写契约同形 `result.json`（`status=partial`），输出目录不空。

## 好效果

**真实运行证据**（作者自造样例，非评测案例；产物全文在 `example/outputs/E01/` 与 `example/outputs/T01/`）：

- **T01（含模板）**：`status=ok`、`mode=template_inheritance`；合成模板 1 母版 3 版式、2 页样本页被移除；9 页正文：封面落
  `slideLayout1.xml (title)`、S02–S09 落 `slideLayout2.xml (obj)`；主题字体/主色 `C0504D` 继承进每页预览；证据 28 条全部
  回查原文行号；问答 5 问；总时长 440 秒 ≤ 8 分钟；`verify_outputs.py` `problems: 0`；同输入连跑两次全部产物（含 `deck.pptx`、
  9 个 SVG）md5 逐字节一致。
- **E01（无模板）**：走内置主题降级路径，`status=ok`、`mode=builtin_theme`，同一套 12 件文本产物 + `deck.pptx`，
  两次运行 md5 一致。
- **异常与降级实测**：模板损坏 → `status=partial` + 内置主题 + 明确 `uncertainties`；版式缺内容占位符 → 显式文本框回退并逐页记
  问题清单；版心压到 1.0 in 高 → 6 页触发 1–3 步字号收缩并全部回落到版心内；无 `soffice/libreoffice` → `export_status=unavailable`
  + SVG 预览；转换器挂起 → 15.4 s 被超时截断、`export_status=failed`、全部产物仍在；转换器成功 → `exported`、
  `outputs.deck_pdf=deck.pdf`。

**有无对比（对照说明，不是平台评分）**：让基础 Agent 直接把论文段落贴进默认模板，常见结果是母版未被继承、页内文字无原文行号、
字号靠人工压小、导出状态靠声称；本 Skill 把“模板是否被真实套用、每句话/每个数字能否回到原文某行、字号为何是这个值、导出到底
成没成”变成随包复核器能机械核对的结构化记录，第三方无需相信自述即可逐页复跑。

**已知边界（如实声明）**：不依赖 pandas/numpy/python-pptx/LibreOffice；不处理图片占位符、SmartArt、图表对象与动画；
字号收缩基于估算行高而非 PowerPoint 排版引擎实测；原生 PDF/PNG 导出取决于运行环境是否安装 soffice/libreoffice；
样例为作者自编，正式效果以平台固定 3 案例的对照结果为准。
