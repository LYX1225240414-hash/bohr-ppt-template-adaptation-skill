# 自造练习样例（E01 / T01）

两个样例均为作者自编（海藻糖预处理乳酸片球菌冻干存活率，数据为虚构），用于说明输入格式与验证完整流程；
**不是任何正式评测案例，也不含正式案例的输入或答案**。

## E01 · 无模板（走内置主题降级路径）

- `public-task/E01/case.json`：听众=课题组组会，场次=组会进展汇报，8 分钟，≤10 页，目标=讲清问题/方法/结果/局限并准备机制类追问。
- `public-task/E01/materials/paper.md`：自编 5 节短文（摘要/引言/材料与方法/结果/讨论/结论）。

```bash
python3 scripts/run_case.py --case example/public-task/E01/case.json --work /tmp/w --out /tmp/o
python3 scripts/verify_outputs.py --case example/public-task/E01/case.json --out /tmp/o   # problems: 0
```

`outputs/E01/` 是真跑产物（`deck.pptx` 为二进制未随包，运行即生成；无模板故无 SVG 预览）。
真跑计数：`status=ok`、`mode=builtin_theme`；正文 9 页 + 备用 1 页；证据 28 条；问答 5 问；总时长 440 秒（≤ 8×60）。
同一输入连跑两次，全部产物（含 `deck.pptx`）md5 逐字节一致。

## T01 · 含模板（走模板继承路径）

- `public-task/T01/make_demo_template.py`：确定性生成合成模板 `templates/corporate_template.pptx`
  （1 母版、3 版式：Title Slide / Title and Content / Blank；主题字体 Aptos Display / 等线 Light；主色 C0504D；2 页样本页）。
  模板是二进制，**不随包**，按需生成。
- `public-task/T01/case.json`：同 E01 约束，另用 `"template": "templates/corporate_template.pptx"` 指向模板。
- `public-task/T01/materials/paper.md`：与 E01 相同的自编短文。

```bash
python3 example/public-task/T01/make_demo_template.py example/public-task/T01/templates/corporate_template.pptx
python3 scripts/run_case.py --case example/public-task/T01/case.json --work /tmp/w2 --out /tmp/o2
python3 scripts/verify_outputs.py --case example/public-task/T01/case.json --out /tmp/o2   # problems: 0
```

`outputs/T01/` 是真跑产物（`deck.pptx` 与生成的模板不随包）：`status=ok`、`mode=template_inheritance`；
封面落 `slideLayout1.xml (title)`、正文落 `slideLayout2.xml (obj)`；模板 2 页样本页被替换为 9 页正文；
`previews/slide-01..09.svg` 为确定性几何预览；本机无 soffice/libreoffice，`export_status=unavailable` 如实记录；
同输入连跑两次全部产物（含 `deck.pptx`、SVG）md5 逐字节一致。示例输出中所有引句均可在 `materials/paper.md` 的标注行逐字回查。
