# paper2deck-skill — 论文转学术 PPT

将研究论文与科研材料转化为可编辑的学术演示文稿，重点保证叙事主线、来源证据、模板适配、文件可编辑性和导出可检查性。

## 文件结构

```text
SKILL.md
README.md
CHANGELOG.md
SOURCE_ATTRIBUTION.md
SOURCE_MANIFEST.json
examples/
  minimal_deck.json
tests/
  test_regressions.py
scripts/（10 个脚本）
  probe_template.py
  extract_pdf.py
  pptx_verify.py
  layout_budget.py
  pptx_build.py
  pptx_minimal.py
  fit_audit.py
  render_preview.py
  gain_evidence.py
  assemble_result.py
```

## 主要能力

- **论文提取**：PyMuPDF 优先，`pdftotext` 备用；页面锚点写入 `paper_text.txt`，图片和页面渲染信息写入 `manifest.json`；加密/带密码 PDF 会被识别并如实报告，而不是静默失败。
- **模板探查**：优先使用 `python-pptx`；缺失时用标准库 OOXML 读取版式、占位符、页面尺寸、主题字体与颜色。
- **版式预算**：构建前按文字宽度估算行数与所需高度，内容多时沿 18→16→14→12→11→10pt 阶梯缩字号，缩到底仍溢出时提示裁剪；内容少时反向上调到 20/22/24pt 并垂直居中，避免整页下半部留白；长标题同样检测并降级。
- **证据校验**：构建前和构建后执行引文原文回证（四级匹配：严格→去断字→去行内括注→省略号分片）、页面证据覆盖、高风险数字检查、图/表/公式编号存在性核对、页数上限闸门（`--max-slides`）与版式-内容冲突检查；未执行的检查不会被标为通过。
- **PPTX 构建**：优先使用 `python-pptx` 的模板占位符（正文要点交给模板列表样式渲染，避免双重项目符号）；无该依赖时使用标准库 OOXML，将可编辑幻灯片合并进原模板包，保留母版、主题和版式，并记录备用几何布局。4:3 等非 16:9 模板下只缩放自建形状，占位符保持继承几何。页码按模板 `sldNum` 几何写成真实页码域；表头显式主题色底 + 白字；图注紧贴图片下沿；支持 `figure.crop` 只放关键面板。
- **模板审计**：支持 `python-pptx` 和 raw-XML 两种读取路径，检查版式、字体、颜色、文本和继承状态；新增逐页几何体检（图片被文字压住、内容越界、字号不可读），避免"元数据都对、页面实际重叠"却判 pass。页脚页码不会被误报为页面正文。
- **预览渲染**：尝试 office-renderer、LibreOffice、PowerPoint COM；PNG 尝试 pdftoppm、mutool、Ghostscript 或 PyMuPDF。PowerPoint 路径统一用绝对路径 `SaveAs`（相对路径会抛 `com_error`）。无可用渲染器时如实报告。
- **结果装配**：`assemble_result.py` 按 `output_contract` 建骨架并机械填充，保留全部原始字段与 `case_id`，`status` 由真实产物与闸门推导，附 `skill_evidence` 记录输入状态与契约缺字段清单。
- **增益指标**：报告证据覆盖和未解决核对项的结构化计数代理，与闸门同口径。没有真实 baseline 文件时不计算或宣称收益。

## 依赖与降级

- Python 3.8+；核心构建、模板 raw-XML 探查、raw-XML 审计和验证可使用标准库。
- 可选依赖：`python-pptx`（更完整的占位符操作）、PyMuPDF（PDF 文本/页面渲染）、Pillow（图片尺寸辅助）、LibreOffice/office-renderer/pdftoppm 等（预览渲染）。
- 不依赖外部 CDN 或网络。脚本不自动安装软件包。
- 仅当 PPTX 文件确实生成并可读取时，才记录构建成功；模板合并失败会明确降级为独立版式。

## 调用流程

1. 读取 `/input/case.json` 和 `task.md`，按原样保留 `output_contract` 全字段并先写 `result.json` 骨架（末端由 `assemble_result.py` 机械装配，避免手写漏字段）。
2. 探查模板、提取论文文本与页面图像。
3. 生成 `deck.json` 与 `evidence_map.jsonl`。
4. 运行构建前证据闸门；检查 `pass`、`fail` 或 `incomplete`，不要只看进程退出码。
5. 构建 PPTX，运行构建后验证、模板审计和 PDF/PNG 预览。
6. 将真实结果、来源定位、降级原因和不确定性回填到 `result.json`。
7. 只有存在真实 baseline 输出时才进行结构化增益对照；平台测评数据以平台记录为准。

详细输入输出约定、命令、异常处理与自检步骤见 [SKILL.md](SKILL.md)。

## 已知边界

- `pptx_minimal.py` 的标准库模板路径保留原模板母版、主题、版式和主题资源，但页面内部使用备用几何位置；它不等同于 `python-pptx` 的逐个占位符填充。实际使用情况写入 `layout_log.json` 和 `fit_audit.json`。
- `layout_budget.py` 的换行估算按 CJK≈1.0em、拉丁≈0.55em 近似，缩字号是构建前的确定性预检，不是字体度量的精确渲染。
- 纯扫描 PDF 无 OCR 依赖时只能保留页面图像和页码定位，不能声称已提取正文；加密 PDF 会被识别并如实报告。
- `render_preview.py` 的状态以实际 PDF/PNG 文件为准；没有渲染器时只能交付可编辑 PPTX 与结构化结果，并标记 `partial`。
- `gain_evidence.py` 的人工核对项是计数代理，不是人工时间或效率提升的实测值。

## 最小自检

```bash
python3 scripts/pptx_minimal.py examples/minimal_deck.json /tmp/paper2deck-smoke.pptx
python3 scripts/render_preview.py /tmp/paper2deck-smoke.pptx --outdir /tmp/paper2deck-smoke-preview
python3 -c "import sys; sys.path.insert(0,'scripts'); import layout_budget as LB; assert LB.measure_lines('a'*100, 10.0, 18) > 1"
python3 scripts/pptx_verify.py PLAN examples/minimal_deck.json --max-slides 2 --out /tmp/paper2deck-gate.json
python3 scripts/gain_evidence.py --help
python3 scripts/assemble_result.py --help
python3 -m unittest discover -s tests -v
```
