# 模板与版式检查

- 模板文件：`corporate_template.pptx`
- 画幅：16:9（模板 sldSz 12192000x6858000 EMU）
- 母版/版式：1 个母版、3 个版式；模板自带样本页 2 页（已被替换为按版式生成的正文页）
- 主题：Synthetic Corporate；字体 西文 `Aptos Display` / 中文 `等线 Light`（minor `Aptos` / `等线`）；主色 `C0504D`
- 母版默认字号（字号阶梯上限来源）：标题 44 pt / 正文 28 pt
- 生成模式：**模板继承**——每页 XML 只写 `<p:ph>` 占位符，几何取自 slideLayout（缺失时回退 slideMaster），字体与颜色以 `+mj-lt/+mn-lt`、`schemeClr` 引用 theme1.xml；样例文本均来自版式继承链。
- 字号阶梯：封面标题 36 pt / 副标题 20 pt；正文标题 28 pt / 主张 20 pt / 要点 15 pt，在版心内按预计行高逐步下调（每步 1 pt，含下限）
- 版式选择：封面 → `ppt/slideLayouts/slideLayout1.xml`；正文 → `ppt/slideLayouts/slideLayout2.xml`；空白回退 → `ppt/slideLayouts/slideLayout3.xml`

## 逐页版面核对（几何继承 + 字号阶梯 + 溢出试算）

| 页 | 版式 | 形状 | 占位符 | 几何来源 | 版心(in) | 初始→最终字号(pt) | 步数 | 预计/可用高度(pt) | 结论 |
|---|---|---|---|---|---|---|---|---|---|
| S01 | slideLayout1.xml | title | ctrTitle | layout | 10.00×2.61 | 36→36 | 0 | 98/181 | 通过 |
| S01 | slideLayout1.xml | subtitle | subTitle | layout | 10.00×1.81 | 20/20→20/20 | 0 | 84/123 | 通过 |
| S01 | slideLayout1.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |
| S02 | slideLayout2.xml | title | title | layout | 9.00×1.25 | 28→28 | 0 | 42/83 | 通过 |
| S02 | slideLayout2.xml | body | body | layout | 9.00×4.95 | 20/15/15→20/15/15 | 0 | 99/349 | 通过 |
| S02 | slideLayout2.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |
| S03 | slideLayout2.xml | title | title | layout | 9.00×1.25 | 28→28 | 0 | 42/83 | 通过 |
| S03 | slideLayout2.xml | body | body | layout | 9.00×4.95 | 20/15/15→20/15/15 | 0 | 99/349 | 通过 |
| S03 | slideLayout2.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |
| S04 | slideLayout2.xml | title | title | layout | 9.00×1.25 | 28→28 | 0 | 42/83 | 通过 |
| S04 | slideLayout2.xml | body | body | layout | 9.00×4.95 | 20/15/15→20/15/15 | 0 | 99/349 | 通过 |
| S04 | slideLayout2.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |
| S05 | slideLayout2.xml | title | title | layout | 9.00×1.25 | 28→28 | 0 | 42/83 | 通过 |
| S05 | slideLayout2.xml | body | body | layout | 9.00×4.95 | 20/15/15→20/15/15 | 0 | 99/349 | 通过 |
| S05 | slideLayout2.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |
| S06 | slideLayout2.xml | title | title | layout | 9.00×1.25 | 28→28 | 0 | 42/83 | 通过 |
| S06 | slideLayout2.xml | body | body | layout | 9.00×4.95 | 20/15→20/15 | 0 | 77/349 | 通过 |
| S06 | slideLayout2.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |
| S07 | slideLayout2.xml | title | title | layout | 9.00×1.25 | 28→28 | 0 | 42/83 | 通过 |
| S07 | slideLayout2.xml | body | body | layout | 9.00×4.95 | 20→20 | 0 | 30/349 | 通过 |
| S07 | slideLayout2.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |
| S08 | slideLayout2.xml | title | title | layout | 9.00×1.25 | 28→28 | 0 | 42/83 | 通过 |
| S08 | slideLayout2.xml | body | body | layout | 9.00×4.95 | 20/15→20/15 | 0 | 77/349 | 通过 |
| S08 | slideLayout2.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |
| S09 | slideLayout2.xml | title | title | layout | 9.00×1.25 | 28→28 | 0 | 42/83 | 通过 |
| S09 | slideLayout2.xml | body | body | layout | 9.00×4.95 | 20/15→20/15 | 0 | 52/349 | 通过 |
| S09 | slideLayout2.xml | footer | textbox | computed | 4.53×0.41 | -→9 | 0 | 0/0 | 固定页脚 |

## 收缩记录

- 无（全部形状按初始阶梯字号一次落入版心）

## 导出与预览

- 预览：svg_rendered（9 页，`previews/slide-NN.svg`，由同一版式几何模型确定性渲染）
- 原生导出：unavailable（PATH 中无 soffice/libreoffice（soffice:not_found,libreoffice:not_found）；已提供确定性 SVG 预览）

## 问题清单

- 无（模板约束与逐页版面均在阈值内）

