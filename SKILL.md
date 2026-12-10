---
name: paper2deck-skill
description: 将研究论文与科研材料转化为可编辑的学术演示文稿。支持论文主线提炼、逐页证据定位、引用原文回证、数字回证、模板探查与适配、PPTX 构建、结构校验及 PDF/PNG 预览。Use when asked to turn a research paper or scientific material into an academic slide deck with traceable claims and editable output.
---

# paper2deck — 论文转学术 PPT

核心交付是 `result.json` 中结构化、可复核的逐页内容，以及可编辑 PPTX。PDF/PNG 预览、模板审计和验证报告用于检查最终文件。不得用预制答案替代平台提供的真实论文与案例输入。

## 0. 执行协议

1. 首先读取 `/input/case.json` 和（如有）`task.md`，识别 `case_id`、输入材料及 `output_contract`。
2. 立即在 `/app/output/result.json` 写入骨架：保留 `case_id`，并按原样包含 `output_contract` 的全部字段；若契约定义了处理中状态，只能使用其允许的枚举值。后续只补充字段值，不删除原字段。
3. 以实际文件内容为事实依据。不得根据文件名、标签或领域常识补造论文数据、模板属性、软件状态或运行结果。
4. 先产出完整的可评估部分，再迭代修正；每个阶段都应尽早写盘，防止运行中断造成无结果。
5. 如果材料缺失、解析失败或软件不可用，分别记录状态和原因；可以交付部分结果，但不能把未执行的检查写成通过。
6. 写盘后验证 JSON 可解析，并检查 `output_contract` 的所有原始字段仍然存在。
7. `scripts/` 与 SKILL.md 同目录（平台安装后为 `/skills/weekly-skill/scripts`）。若当前目录是 `/app/work`，请用绝对路径 `/skills/weekly-skill/scripts/*.py` 执行本文件中的命令，不要假定脚本在 `/app/work` 下。
8. 听众、时长与页数约束以 `case.json`/`task.md` 的实际规定为准。规定了页数上限时必须把该上限传入构建前闸门 `--max-slides`；不得自行假设人数、分钟数或页数。
9. `result.json` 在链路末端用 `assemble_result.py` 机械装配（见第 5 节），不要手写；装配后回读确认可解析且契约字段无缺失。
10. 预算有限时按此优先级落盘：`result.json` 骨架 → `deck.json` + `evidence_map.jsonl` → PPTX → 预览 → 报告回填。任何阶段中断都应留下可评估的部分结果。

## 1. 输入、模板与论文提取

```bash
ls -la /input/
cat /input/case.json
python3 scripts/probe_template.py /input/template.pptx --out /app/work/template_report.json
python3 scripts/extract_pdf.py /input/paper.pdf --outdir /app/work/extracted --page-render
```

- 没有模板时跳过模板探查，并在 `result.json` 中记录 `template.file=null`。
- `probe_template.py` 优先使用 `python-pptx`；不可用时使用标准库 OOXML 探查，提取版式、占位符、页面尺寸、主题字体和主题色。探查失败必须落盘失败报告。
- `extract_pdf.py` 优先使用 PyMuPDF，随后尝试 `pdftotext`。成功时必须生成 `paper_text.txt` 与 `manifest.json`；旧输出会在新运行前清理，避免误用上次运行的残留文件。
- `--page-render` 用于导出含图表引用、矢量图或扫描内容的整页 PNG。若论文是扫描件且没有可用 OCR，不得声称已完成 OCR；应保留页图并将文本提取状态标为受限。
- 每条论文事实使用页码、章节或图表编号定位。原文提取不完整时，引用回证状态应为 `incomplete`，而不是 `pass`。

## 2. 主线规划与证据映射

产出 `/app/work/deck.json` 和 `/app/work/evidence_map.jsonl`。以下仅为结构示意，不是正式案例答案：

```json
{
  "deck_meta": {"title": "示意标题"},
  "slides": [
    {
      "no": 1,
      "role": "title",
      "layout": "title",
      "title": "示意标题",
      "subtitle": "示意副标题",
      "notes": "示意演讲备注，实际备注需结合该页内容撰写。"
    },
    {
      "no": 2,
      "role": "result",
      "layout": "bullets",
      "title": "示意结果主张",
      "bullets": ["示意要点"],
      "notes": "示意备注。"
    },
    {
      "no": 3,
      "role": "result",
      "layout": "bullets+figure",
      "title": "示意图表页",
      "bullets": ["示意要点"],
      "figure": {"path": "/app/work/extracted/figures/fig_p4_1.png",
                 "crop": [0.0, 0.63, 0.0, 0.02],
                 "caption": "Figure 1　示意图注（含图号、面板说明与来源页码）"},
      "notes": "示意备注。"
    }
  ]
}
```

每条 evidence 建议包含 `slide_no`、`claim`、`type`、`locator` 和 `quote`。`quote` 必须是来源材料中的原文片段；不要为了让页面通过验证而改写或调整引文。

- 按“研究问题 → 方法 → 关键结果 → 局限 → 结论”组织叙事，不要逐章机械搬运。
- 一页聚焦一个主要主张；正文要点尽量控制在 5 条以内。
- 关键数字、单位、方法名和结论应能定位到来源。图示的视觉内容不能替代数值原文证据。
- 页面引用论文图/表/公式时，用 `figure_ref` 字段或在正文显式写 "Figure N / Table N / 图 N / 表 N"；构建前闸门会与论文中实际出现的编号核对，引用不存在的编号或图号错位判 `fail`。
- 演讲备注应补充过渡、解释和可能的问题，不要简单重复页面文字。
- 若 `case.json`/`task.md` 规定了页数上限（如固定时长对应的页数），先按上限规划页数；超限时合并弱页或把支撑细节移入备注，并在 `uncertainty` 记录取舍。
- **版式与内容必须匹配**：`figure` 版式只有一块图区，不要再放 `bullets`（闸门判 `fail`；构建器会兜底改为左右分栏并记日志）；`table` 版式同理。要图配文请用 `bullets+figure`。
- **图片路径写相对路径**：`figure.path` 优先写相对 `deck.json` 所在目录的路径（如 `extracted/figures/fig_p4_1.png`），构建器按「plan 目录 → 当前目录」解析；不要写死工作区前缀（如 `q6run/work/...`），换目录运行就会找不到图。图片不存在时两条构建路径都会直接报错，不会静默产出缺图 deck。
- **多面板图默认读不出**：整张 6–9 面板的图缩到半栏宽时面板标签只有 4–6pt。只讲其中 1–3 个面板时，用 `figure.crop=[l,t,r,b]`（0–1 比例，如 `[0,0.63,0,0.02]` 只保留底部一行）放大关键面板，并在图注里写明保留的是哪几个面板；裁剪只是显示范围，不改变原始图片文件。
- **引文回证的写法**：`quote` 从 `paper_text.txt` 原样复制。若两段原文不相邻，用省略号 `…` 分隔，每段仍需逐字出现；行内括注（如 `(Figure S13 )`、`[ 33, 34 ]`）可省略，图号本身另由 `figure_table_gate` 核对。PDF 双栏的软连字符（`immunosenes- cence`）与下标空格（`F2 -Ast@NGs`）已在比对时归一化，不必手工删改原文。

## 3. 构建前证据闸门

```bash
python3 scripts/pptx_verify.py PLAN /app/work/deck.json \
  --paper /app/work/extracted/paper_text.txt \
  --evidence /app/work/evidence_map.jsonl \
  --max-slides <case规定的页数上限，无上限则省略> \
  --out /app/work/gate_report.json
```

- `quote_gate` 检查 evidence 中的引文是否在论文文本中逐字出现（空白归一化后比较）。比对按四级进行：严格逐字 → 去软连字符/下标空格 → 去行内括注 → 省略号分片；报告里 `match_modes` 记录每条用的是哪一级。词句、数字和单位仍必须原样出现，省略括注不等于允许改写。
- `coverage_gate` 检查页面数字是否能在同页证据中找到支持；当前规则重点检查百分数、小数和带单位数字，纯整数不纳入该规则以降低误报。
- `figure_table_gate` 检查 deck 引用的图/表/公式编号是否确实出现在论文中，拦截引用不存在的图与图号错位。
- `page_count_gate`（提供 `--max-slides` 时）检查计划页数是否超过 case 规定的上限，超限判 `fail` 并阻止构建。
- 页面卫生同时检查：备注缺失/过短/复述正文、单页要点超过 5 条、单页字符超预算，以及版式与内容冲突（`figure`/`table` 版式带要点、`figure` 版式缺图、`table` 版式缺行）。
- 验证器先写报告，再返回退出码：`0=pass/warn`、`1=fail`、`2=incomplete`。必须检查 JSON 报告中的 `summary.verdict` 和各闸门状态，不能只看退出码。
- `fail` 表示发现具体不一致；`incomplete` 表示必需输入缺失或不可读，检查没有真正完成。若来源缺失，仍可继续生成标明限制的部分结果，但不得宣称证据已核验。

## 4. PPTX 构建、校验与预览

```bash
python3 scripts/pptx_build.py /app/work/deck.json /app/output/deck.pptx \
  /input/template.pptx --report /app/work/template_report.json \
  --log /app/output/layout_log.json

python3 scripts/pptx_verify.py /app/output/deck.pptx /app/work/deck.json \
  --paper /app/work/extracted/paper_text.txt \
  --evidence /app/work/evidence_map.jsonl \
  --out /app/output/verify_report.json

python3 scripts/fit_audit.py /app/output/deck.pptx \
  --deck /app/work/deck.json --report /app/work/template_report.json \
  --log /app/output/layout_log.json --out /app/output/fit_audit.json

python3 scripts/render_preview.py /app/output/deck.pptx \
  --outdir /app/output/previews --log /app/output/render_log.json
```
- 有 `python-pptx` 时优先使用模板版式和占位符；对非 16:9 模板只缩放本 Skill 自行添加的文本框与图片几何，占位符几何保持由模板版式继承，避免把继承几何改写为错误的显式坐标。
- 页码：模板版式含 `sldNum` 占位符时按该几何写入真实页码域（`a:fld type="slidenum"`），否则用右下角兜底；标题页不加。没有页码会让"页脚要求"失分，也让逐页定位变难。
- 版面密度：构建前预算在缩字之外还会**上调**字号（18→20→22→24，不超过 24pt），内容稀薄时正文垂直居中，避免整页下半部留白；每次决策写入 `layout_log.json` 的 `body_font_pt`/`fill_ratio`/`vertical_anchor`。
- 表格：表头显式填主题色底 + 白字（表格样式默认会把表头填成深色，若再强制深灰正文色就是深底深字，投影读不出）；正文行交替浅底。
- 图注紧贴图片实际下沿，而不是固定贴到图区底部，裁剪或窄图时不会留下大片空白。
- 没有 `python-pptx` 时，标准库构建器会保留原模板的母版、主题、版式集合和主题资源，将可编辑页面移入模板包，并按页面类型选择版式；文本与图形的位置使用 Skill 的备用几何布局。项目符号同时写入 `marL`/`indent`（否则符号与首字重叠、换行不悬挂缩进）。日志必须如实记录 `template_applied`、所选版式和继承级别，不能把备用文本框说成占位符继承。
- 如果模板包无法解析或合并失败，才降级为独立学术版式，并将 `template_applied=false` 写入日志。
- `fit_audit.py` 在有 `python-pptx` 时使用其读取 PPTX；没有时使用标准库 OOXML 审计。它检查版式、字体、颜色、文字和继承级别。`--baseline` 是可选的参考 PPTX 对照，只能使用真实、同输入条件下的参考产物；不要把同一 Skill 自己生成的无模板版本冒充平台基础 Agent 基线。
- 渲染顺序为可用的 `office-renderer` CLI、LibreOffice、PowerPoint COM；PNG 优先使用 `pdftoppm`，随后尝试 `mutool`、Ghostscript 或 PyMuPDF。每次运行先清理同名旧预览，并检查输出文件确实存在且非空。
- 渲染状态：`ok` 表示 PDF 与 PNG 均生成；`pdf_only_no_png` 表示 PDF 已生成但 PNG 失败；`no_renderer` 表示没有成功生成 PDF。不要手工伪造预览或渲染状态。

## 5. result.json 定稿

**优先用脚本机械装配，不要手写大段 JSON**（手写易漏 `output_contract` 字段，漏字段直接不达标）：

```bash
python3 scripts/assemble_result.py --case /input/case.json \
  --deck /app/work/deck.json --evidence /app/work/evidence_map.jsonl \
  --gate /app/work/gate_report.json --verify /app/output/verify_report.json \
  --fit /app/output/fit_audit.json --render /app/output/render_log.json \
  --pptx /app/output/deck.pptx --pdf /app/output/previews/deck.pdf \
  --png-dir /app/output/previews --out /app/output/result.json
```

脚本行为：按 `output_contract` 的字段建骨架（契约里的常量值原样保留），再从各阶段报告填充；`status` 由"PPTX 是否存在 / 渲染状态 / 闸门 verdict"推导；`degrade_chain` 与 `uncertainty` 从报告里的 `warnings`、`gate_notes` 汇总；额外写一个 `skill_evidence` 记录输入状态与契约缺字段清单。退出码 `1` 表示契约字段缺失，必须补齐后重跑。

保留 `output_contract` 的全部原始字段，并在其允许的结构中补充：

- `case_id`：来自真实输入。
- `deliverable.slides`：逐页包含角色、标题、要点、图表引用、备注及 evidence 定位（`assemble_result.py` 从 deck.json + evidence_map.jsonl 合并生成）。
- `template`：模板路径、探查报告、`template_applied` 和实际继承方式。
- `gates`：构建前与构建后的 `quote_gate`、`coverage_gate`、`figure_table_gate`、`page_count_gate` 状态及失败项。
- `verification`：`layout_log.json`、`verify_report.json`、`fit_audit.json` 的实际结果。
- `render`：PDF、PNG 路径和真实渲染状态。
- `degrade_chain`：记录探查、构建、验证、渲染中发生的降级及原因。
- `uncertainty`、`changelog`：记录来源不确定性、人工判断和重要取舍。
- `status`：严格使用 `output_contract` 允许的枚举值。若契约允许，可用 `complete` 表示必要产物与必需检查均完成、`partial` 表示仅部分交付、`failed` 表示构建失败、`blocked` 表示缺少必要输入；若契约不允许这些值，不得自行增加。
- 装配后必须回读 JSON 确认可解析，并核对 `skill_evidence.contract_missing` 为空。

## 6. 增益与效率证据

```bash
python3 scripts/gain_evidence.py --result /app/output/result.json \
  --paper /app/work/extracted/paper_text.txt --write
```

- 脚本统计实际页面数、证据覆盖、引文回证、数字回证和未解决核对项。
- `manual_review_items` 是未解决核对项的结构化计数代理，不是人工耗时、返工次数或节省工时。
- 只有取得同一案例、同等输入条件下真实基础 Agent 的 `result.json` 时，才使用 `--baseline-result` 计算结构化核对项代理差异。没有真实 baseline 时，`baseline_comparison.status` 必须为 `not_measured`，不得用“每页固定三项”等人为乘数推算收益。
- 平台记录的模型请求、工具调用、运行时间和基础 Agent 对照结果，应以平台记录为准；Skill 自述不能替代平台测评。

## 7. 闸门状态定义

- `enforced`：该检查已实际执行。
- `skipped_not_provided`：必需参数未提供。
- `not_found`：指定文件不存在。
- `unreadable`：文件存在但无法读取或解析。
- `incomplete`：至少一个必需证据闸门未执行，不能判为通过。

## 8. 异常处置

| 情形 | 处置 |
|---|---|
| 模板缺失或损坏 | 探查失败报告落盘；使用独立学术版式并记录 `template_applied=false` |
| `python-pptx` 缺失 | 使用标准库 OOXML 模板保留构建器；记录所选版式与备用几何布局 |
| 模板版式不合适 | 选择最接近的版式；记录实际布局和文本框降级，不宣称占位符继承 |
| 模板占位符不足（缺标题/正文槽位） | 能用多少用多少；缺失槽位改用文本框承载，`fit_audit` 记录占位符使用数与文本框降级数 |
| PDF 文本提取失败 | 尝试 `pdftotext`；若仍失败，保留页级图像并标记文本证据闸门 `incomplete` |
| 加密/带密码 PDF | `extract_pdf.py` 报 `encrypted_or_password_protected_pdf`；不得跳过提取，在 `result.json` 记录，请求密码或未锁版本后重试 |
| 模板主题字体在目标环境缺失 | 记录 `fit_audit` 的 `fonts_used` 与预览渲染器的替换迹象；保留可编辑文件，在 `uncertainty` 登记字体风险，必要时用模板未指定的通用字体回退并如实记录 |
| 图表为矢量图/图片公式或未提取到独立图片 | 使用 `--page-render` 导出相关页面 PNG 并保留页码定位；图片公式与图表同按页内图像证据处理，不得当作可搜索文本 |
| 计划页数超过 case 上限 | `--max-slides` 闸门阻止构建；合并弱页、把支撑细节移入备注后重跑，取舍写入 `uncertainty` |
| 引文或数字回证失败 | 修正页面内容或 evidence；不得修改原文引文来迁就页面。`quote_not_found_in_paper` 会给出 `hint` 与 `how_to_fix`：先把 `paper_text.txt` 里对应段落原样复制，再用 `…` 连接不相邻片段 |
| 图/表引用与论文不符 | `figure_table_missing` 列出 deck 里有、论文里没有的编号；核对是否图号错位（如把补充图 S13 写成 Figure 13），改正后重跑 |
| 页面要点压住图片/表格 | 闸门判 `fail`（`layout_mismatch`）；改用 `bullets+figure`，或把文字移入备注。构建器也会兜底改为分栏并写 `layout_promoted` 日志，但那只是防重叠，不是版式最优解 |
| 多面板图在投影上读不出 | 用 `figure.crop` 只保留要讲的面板，并在图注注明保留的面板编号；不要靠放大整张图挤占正文 |
| 模板没有页码/页脚 | 构建器按模板 `sldNum` 几何补页码域；若模板连占位符都没有，则在右下角兜底并在 `uncertainty` 记"模板未提供页脚" |
| 只有 PowerPoint 没有 LibreOffice | COM 路径已用绝对路径 `SaveAs`（相对路径会抛 `com_error`）；若仍失败，按 `no_renderer` 如实降级为 `partial`，不要伪造预览 |
| PDF/PNG 渲染失败 | 保存可编辑 PPTX 和已完成的结构化结果，状态标记 `partial` |
| baseline 缺失 | 不推算基线收益；将 baseline comparison 标记 `not_measured` |

## 9. 最小调用自检

以下命令只验证 Skill 自带示例和脚本接口，不是正式案例结果：

```bash
python3 -c "import sys; print(sys.version)"
python3 scripts/probe_template.py --help
python3 scripts/extract_pdf.py --help
python3 scripts/pptx_verify.py --help
python3 scripts/pptx_build.py --help
python3 scripts/pptx_minimal.py examples/minimal_deck.json /tmp/paper2deck-smoke.pptx
python3 scripts/render_preview.py /tmp/paper2deck-smoke.pptx --outdir /tmp/paper2deck-smoke-preview
python3 scripts/gain_evidence.py --help
python3 scripts/assemble_result.py --help
```
