# 学术 PPT 模板与格式适配：方法、接口与异常处理

## 1. 适用范围

本 Skill 将实际论文、图表和研究材料写入指定 PPT 模板，或对已有演示稿进行受控适配，交付可继续编辑的 PPTX、内嵌备注、页级证据、真实 PDF/PNG 和版本记录。重点是母版/版式/占位符的真实继承、格式约束、图表等比适配和整册一致性，而不是制作一个外观近似的静态截图。

不用于论文写作、无来源科研绘图或脱离实际模板的视觉设计。不随附二进制模板；正式运行时使用组织方提供的真实模板和起始稿。所有科学内容、页数和格式要求以当前 `case.json` 与实际 `task.md` 为准。

## 2. 依赖与运行目录

- Python 3.10+；
- `python-pptx 1.0.2`：模板、布局、占位符和备注读写；
- `PyMuPDF 1.26.7`：PDF 页级索引和栅格化；
- `Pillow >=10,<13`：图片尺寸和联系表；
- LibreOffice/soffice：真实 PPTX→PDF；
- fontconfig 的 `fc-match`/`fc-list`：字体解析风险信号；实际 PDF 字体仍由渲染报告核对。

优先使用预装兼容版本，缺失时执行 `python3 -m pip install -r requirements.txt`。Python 包来自 PyPI，LibreOffice 和 fontconfig 来自实际环境。脚本不需要凭据或网络服务；不得声称未调用的工具可用。

正式评测输入位于 `/input`，工作目录为 `/app/work`，交付目录为 `/app/output`。保留 `case_id` 和 `output_contract` 的全部字段、嵌套路径及类型。

## 3. 尽早保存与不可变基线

```bash
mkdir -p /app/work/versions /app/output/previews
python3 "$SKILL_DIR/scripts/finalize.py" init \
  --case /input/case.json --out /app/output/result.json
```

`init` 只生成保守骨架，专用或嵌套契约需由 Agent 按实际结构修正。模板和起始稿只读，所有修改写入新版本。首个可打开版本立即复制到 `/app/output/presentation.pptx`，但保持 `partial`。最后 90–120 秒用于重绑、导出和终检，不开始非必要改版。

## 4. 建立论文与图表来源索引

```bash
python3 "$SKILL_DIR/scripts/source_index.py" index \
  --pdf SRC1=/input/actual-paper.pdf --out /app/work/source_index.json
python3 "$SKILL_DIR/scripts/source_index.py" clip \
  --pdf /input/actual-paper.pdf --page 7 --bbox 54,180,540,610 \
  --dpi 200 --out /app/work/assets/figure-3.png
```

保留源哈希、1 起始 PDF 页码、文本块与 PDF point 坐标。多栏顺序、上标、负号、希腊字母、图号和表格关联需结合源页图像核对。扫描页按需 OCR 并标 `extraction: ocr`，未解决的数值和符号不上页。

`bbox` 为 `x0,y0,x1,y1`，单位 PDF point。图表裁切须保留坐标轴、图例、单位、比例尺、面板标签和必要图注。位图无法可靠取数时引用原图，不生成冒充源数据的替代图。

## 5. 建立真实模板清单

```bash
python3 "$SKILL_DIR/scripts/template_audit.py" inspect \
  --template /input/actual-template.pptx \
  --out /app/work/template_manifest.json
```

清单包含：

- 模板哈希、页面尺寸和实际布局 `partname`；
- 每个布局的占位符 `idx`、类型和几何；
- 主题字体、主题色及主题部件哈希；
- 母版、布局、备注母版和主题的受保护部件哈希；
- 显式字体名称。

选择布局时按内容角色和占位符签名，不仅凭布局序号或名称。`layout_index` 只用于当前实际模板；跨模板序号不具可移植性。若需用名称，`layout_name` 必须唯一匹配。页脚、日期和页码可能由布局/母版继承而不是复制为页面占位符，应以最终渲染确认，不能仅因页面 XML 未出现就补画一套。

## 6. 编写带格式约束的页面计划

`slide_plan.json` 顶层含 `format_rules` 和 `slides`。示例：

```json
{
  "format_rules": {
    "min_explicit_font_pt": 18,
    "min_image_ppi": 120,
    "authorized_font_fallbacks": {"实际字体": ["获授权的替代字体"]}
  },
  "slides": [
    {
      "key": "s01",
      "role": "result",
      "title": "页级主张",
      "layout_index": 3,
      "bullets": [{"text": "有来源的正文", "evidence_ids": ["EV-s01-c01"]}],
      "images": [{"path": "/app/work/assets/figure.png", "box": [7.0, 1.6, 5.5, 3.5], "caption": "图注", "evidence_ids": ["EV-s01-c01"]}],
      "notes": "内嵌讲稿",
      "evidence": [{"id": "EV-s01-c01", "source_id": "SRC1", "pdf_page": 7, "quote": "逐字证据"}],
      "uncertainty": []
    }
  ]
}
```

`format_rules` 只能来自任务、模板或明确授权；示例中的阈值不能套用于正式案例。`min_explicit_font_pt` 只检查显式设置的字号，继承字号需通过渲染复核。`authorized_font_fallbacks` 不得用来掩盖未授权字体替换。

图片 `box` 为 `[left,top,width,height]`，单位英寸。`deck_tool.py` 默认按比例完整放入容器，不拉伸。若确需裁切，必须记录 crop 并检查可见区域；可用 `allowed_bleed_shapes` 明确允许特定背景出血，用 `allow_title_reposition` 明确允许特定页标题位置变化。这些例外应少量且有理由。

证据记录需给出 `source_id`、源哈希（可得时）、PDF 页、章节/图表/坐标、逐字 `quote` 和提取方式。正文、图注和备注均不得改变数字、单位、图号或结论强度。结构文字可用 `structural`，任务给定文字可用 `task_instruction`，推断必须标明并列出事实依据。

## 7. 生成或受控编辑

新稿：

```bash
python3 "$SKILL_DIR/scripts/deck_tool.py" build \
  --template /input/actual-template.pptx --plan /app/work/slide_plan.json \
  --expected-slides ACTUAL_REQUIRED_COUNT \
  --out /app/work/versions/v001.pptx \
  --inspection-out /app/work/v001_inspection.json \
  --evidence-out /app/work/v001_evidence.json
```

`build` 删除模板示例页但保留真实母版、布局和主题，再从实际布局建页。只有新建页面才直接填充占位符。槽位不足时依次尝试更合适的真实布局、减少页内内容或在页数允许时拆页；不得压成不可读小字或改母版硬塞。

已有稿使用 `deck_tool.py edit` 和 `assets/edit_job.example.json` 的声明式任务。按持久化 `slide_id`、`shape_name` 或 `placeholder_idx` 定位，并设置基线和目标文本哈希。跨 run 富文本替换会失败而非压平格式。删除、加页、重排和图片添加必须显式记录。

## 8. 格式与继承审计

将当前最佳版本复制为 `/app/output/presentation.pptx`，再执行：

```bash
python3 "$SKILL_DIR/scripts/template_audit.py" check \
  --template /input/actual-template.pptx \
  --deck /app/output/presentation.pptx \
  --plan /app/work/slide_plan.json \
  --expected-slides ACTUAL_REQUIRED_COUNT \
  --out /app/output/template_format_audit.json
```

审计内容：

1. PPTX ZIP 完整性、页数和页面尺寸。
2. 最终每页布局是否等于计划选中的实际模板布局，占位符是否属于该布局。
3. 既有母版、布局、主题和备注母版是否被修改或删除；新增部件单独标记。`existing_template_parts_unchanged` 必须为真。
4. 文字和图表是否越界；背景出血必须显式允许。
5. 显式字号是否低于实际规则；同版式标题几何是否一致。
6. 图片可见区域与容器纵横比、裁切、有效 PPI 和图像哈希。
7. 显式字体的 `fc-match` 解析及授权回退；该结果只是风险信号。

对裁切图片，检查使用可见区域纵横比：

$$
r_{visible}=\frac{w_{px}(1-crop_{left}-crop_{right})}{h_{px}(1-crop_{top}-crop_{bottom})}
$$

将其与形状纵横比比较，相对偏差超过 1% 报 `image_aspect_distortion`。该检查允许正确裁切，不允许无记录拉伸。有效 PPI 低于规则时给出警告，最终仍需查看坐标轴、图例和文字是否可读。

审计失败时修复具体问题；警告不能直接忽略。新增备注母版及其主题可能是原模板无备注母版时的必要变化，但必须在版本记录中说明并检查渲染。

## 9. 真实渲染与批量一致性复核

```bash
python3 "$SKILL_DIR/scripts/render_audit.py" \
  --deck /app/output/presentation.pptx --output-dir /app/output \
  --expected-slides ACTUAL_REQUIRED_COUNT \
  --report-out /app/output/render_report.json
```

实际查看 `contact_sheet.png` 和所有警告页，必要时查看逐页全尺寸 PNG。核对：

- 从封面到结论的标题位置、页脚、页码、留白和字号层级；
- 字体替换、缺字、公式符号、文本溢出和行距异常；
- 图片丢失、拉伸、错误裁切、图号与正文引用错位；
- PDF 页数、页面比例、PPTX 可见文本与 PDF 文本差异；
- 备注是否嵌入最终 PPTX，`speaker_notes.md` 是否从最终文件导出。

每次修改后重跑模板审计、证据绑定、diff 和渲染。`deck_tool.py diff` 区分受保护部件的 `added`、`removed`、`modified`，并报告 `existing_protected_parts_unchanged`。晚到修改会使旧 PDF/PNG 失效；时间不足时回退最近通过版本。

## 10. 最终契约和状态

最终保存后重绑证据：

```bash
python3 "$SKILL_DIR/scripts/deck_tool.py" bind \
  --deck /app/output/presentation.pptx --plan /app/work/slide_plan.json \
  --out /app/output/evidence_map.json
python3 "$SKILL_DIR/scripts/finalize.py" check \
  --case /input/case.json --result /app/output/result.json \
  --deck /app/output/presentation.pptx \
  --evidence /app/output/evidence_map.json \
  --source-index /app/work/source_index.json \
  --render-report /app/output/render_report.json \
  --output-dir /app/output --report-out /app/output/contract_report.json
```

建议同时交付 `slide_plan.json`、`template_manifest.json`、`template_format_audit.json`、`change_records.json`、`slide_diff.json`、`qa`（若任务要求）及真实预览。最终 PPTX 的哈希必须同时匹配证据映射和渲染报告。

状态：

- `complete`：强制产物和硬检查通过，只有已记录的非阻塞不确定性。
- `partial`：有可用稿，但模板继承、字体、图表、证据或真实渲染仍有未满足项。
- `failed`：未形成可用演示稿。

## 11. 异常处理

| 异常 | 处理 |
|---|---|
| 模板缺版式/占位符 | 选择其他真实布局或经授权添加普通文本框；记录 `template_insufficient`，不伪称占位符继承 |
| 标题过长/文本溢出 | 压缩内容、换布局或按允许页数拆页；不无限缩字号 |
| 字体缺失 | 记录声明、`fc-match` 和实际 PDF 字体；仅使用授权回退，未解决则 `partial` |
| 图表源文件失效 | 回到实际 PDF 原图裁切；无可用图则用文字证据并标 `material_missing` |
| 图片分辨率不足 | 保留原比例，记录 PPI 和可读性限制；不靠放大或生成图掩盖 |
| 批量修改破坏后续页 | 停止事务，按 diff 回退最近通过版本 |
| 导出失败 | 保留 PPTX/证据，用干净 renderer profile 重试一次；仍失败则 `partial` |
| 预算不足 | 保存最佳可用版本和具体未满足项，不开始无法复核的新美化 |

材料缺失、无法判断和运行失败分别标为 `material_missing`、`indeterminate`、`runtime_failure`。

## 12. 最小合成示例

`assets/slide_plan.example.json` 为两页合成模板适配示例：第一页使用双内容布局并等比放置图片，第二页为限制页。机制、数值、图片路径和格式阈值均为接口演示，不是正式案例。

```bash
python3 "$SKILL_DIR/scripts/template_audit.py" inspect \
  --template /path/to/real-template.pptx --out /tmp/template-manifest.json
python3 "$SKILL_DIR/scripts/deck_tool.py" build \
  --template /path/to/real-template.pptx \
  --plan "$SKILL_DIR/assets/slide_plan.example.json" --expected-slides 2 \
  --out /tmp/example.pptx --inspection-out /tmp/example-inspection.json \
  --evidence-out /tmp/example-evidence.json
python3 "$SKILL_DIR/scripts/template_audit.py" check \
  --template /path/to/real-template.pptx --deck /tmp/example.pptx \
  --plan "$SKILL_DIR/assets/slide_plan.example.json" --expected-slides 2 \
  --out /tmp/example-template-audit.json
```

示意输出为两页可编辑 PPTX、内嵌备注、页级证据和模板格式审计。只有实际执行后文件才存在；调用前必须将示例图片路径替换为实际合成图片。
