---
name: template-faithful-academic-slides
description: 将真实论文和图表套入指定 PPT 模板，或对起始稿进行可复核的格式适配；适用于母版/版式/占位符继承、主题字体与颜色、版心和字号约束、图表等比缩放与裁切、整册一致性、内嵌备注、页级证据和真实 PDF/PNG 检查。不用于脱离实际模板的纯美化、论文写作、无来源科研绘图或以静态截图冒充可编辑 PPT。
---

# 模板忠实且证据可追溯的学术 PPT

## 必须遵守

1. 读取实际 `case.json`、`task.md`、论文、模板和起始稿。页数、格式、字体、导出要求和 `output_contract` 以当前任务为准；示例阈值不得套用到正式案例。
2. 真实继承模板，而非仿制外观。保留既有母版、布局、主题和页脚；最终每页必须能回查实际布局 `partname`，占位符必须属于该布局。
3. 科学内容、数字、图号、图注和备注与来源一致。论文图优先使用真实 PDF 裁切，不生成替代数据图，不通过拉伸填满容器。
4. 最终 PPTX 可编辑且备注内嵌；PDF 和逐页 PNG 必须从最终保存的 PPTX 实际导出。晚到修改会使旧证据和旧预览失效。
5. 尽早保存 `partial`。最终 `result.json` 保留原始 `case_id` 和 `output_contract` 全部字段、路径及类型；模板继承、证据或渲染有未满足硬要求时不得报告 `complete`。

完整字段、依赖、命令、异常处理和最小示例见 [references/method.md](references/method.md)。`assets/` 仅含明确标记的合成接口示例，不含正式答案或二进制模板。

## 执行流程

设 `$SKILL_DIR` 为本文件所在目录，正式评测使用 `/input`、`/app/work`、`/app/output`。

### 1. 建立部分结果与真实来源索引

```bash
mkdir -p /app/work/versions /app/output/previews
python3 "$SKILL_DIR/scripts/finalize.py" init --case /input/case.json --out /app/output/result.json
python3 "$SKILL_DIR/scripts/source_index.py" index --pdf SRC1=/input/actual-paper.pdf --out /app/work/source_index.json
```

保留模板和起始稿为不可变基线。PDF 低文本页按需 OCR 并目视核对数值、符号和图号；用 `source_index.py clip` 裁切原图，保留坐标轴、图例、单位、比例尺和面板标签。首个可打开版本立即复制到输出，但保持 `partial`。

### 2. 建立模板清单并选择真实布局

```bash
python3 "$SKILL_DIR/scripts/template_audit.py" inspect --template /input/actual-template.pptx --out /app/work/template_manifest.json
```

读取页面尺寸、布局 partname、占位符 idx/type/几何、主题字体/颜色和受保护部件哈希。按内容角色和占位符签名选择布局，不假定不同模板的布局序号相同。页脚和页码可能由母版继承，不要在页面中重复补画。

### 3. 编写页面计划和格式规则

`slide_plan.json` 中每页指定 `key`、`role`、`title`、真实布局、正文、图表、内嵌备注、证据和不确定性。正文条目用 `evidence_ids` 绑定证据，备注不得引入无来源的新主张。

`format_rules.min_explicit_font_pt`、`min_image_ppi` 和 `authorized_font_fallbacks` 只能来自任务、模板或明确授权。图片 `box` 使用英寸，默认等比完整放入；裁切须保留可见证据。背景出血和标题 reposition 必须逐页显式允许，不能作为全局规避规则。

### 4. 从模板生成或受控编辑

```bash
python3 "$SKILL_DIR/scripts/deck_tool.py" build --template /input/actual-template.pptx --plan /app/work/slide_plan.json --expected-slides ACTUAL_REQUIRED_COUNT --out /app/work/versions/v001.pptx --inspection-out /app/work/v001_inspection.json --evidence-out /app/work/v001_evidence.json
```

已有稿使用 `deck_tool.py edit`，以持久化 slide ID、形状和前置哈希限定修改。跨 run 富文本替换会安全失败。槽位不足时更换真实布局、压缩或按允许页数拆页，不以小字、越界或修改母版硬塞。每次修改记录原因、版本和回退目标。

### 5. 执行模板与整册格式审计

```bash
python3 "$SKILL_DIR/scripts/template_audit.py" check --template /input/actual-template.pptx --deck /app/output/presentation.pptx --plan /app/work/slide_plan.json --expected-slides ACTUAL_REQUIRED_COUNT --out /app/output/template_format_audit.json
```

检查包完整性、页面尺寸、布局继承、占位符归属、既有模板部件哈希、内容越界、显式字号、同版式标题一致性、图片可见区域纵横比/裁切/PPI 和字体回退风险。既有模板部件被修改或删除、图片纵横比失真、内容越界均为错误。新增备注母版及主题可以是必要变化，但必须记录并复核。`fc-match` 只是风险信号，实际字体以 PDF/PNG 为准。

### 6. 重绑证据并真实渲染

```bash
python3 "$SKILL_DIR/scripts/deck_tool.py" bind --deck /app/output/presentation.pptx --plan /app/work/slide_plan.json --out /app/output/evidence_map.json
python3 "$SKILL_DIR/scripts/deck_tool.py" diff --before /input/actual-start.pptx --after /app/output/presentation.pptx --out /app/output/slide_diff.json
python3 "$SKILL_DIR/scripts/render_audit.py" --deck /app/output/presentation.pptx --output-dir /app/output --expected-slides ACTUAL_REQUIRED_COUNT --report-out /app/output/render_report.json
```

生成任务没有起始稿时比较相邻版本。实际查看联系表和逐页 PNG，检查封面至结论的标题、页脚、页码、留白、字号、字体、公式和图片。`speaker_notes.md` 从最终 PPTX 备注导出。每次改稿后重跑模板审计、绑定、diff 和渲染；时间不足时回退最近通过版本。

### 7. 最终契约检查

保留 `slide_plan.json`、`template_manifest.json`、`template_format_audit.json`、`change_records.json`、来源、状态和不确定性，运行：

```bash
python3 "$SKILL_DIR/scripts/finalize.py" check --case /input/case.json --result /app/output/result.json --deck /app/output/presentation.pptx --evidence /app/output/evidence_map.json --source-index /app/work/source_index.json --render-report /app/output/render_report.json --output-dir /app/output --report-out /app/output/contract_report.json
```

逐页对照源文与引文，确认数字、图号、图注、结论强度和限制未改变。自动检查不能认证科学质量或实际视觉效果。

## 异常处理

- 缺版式/占位符：使用其他真实布局或授权普通文本框，标 `template_insufficient`，不伪称继承。
- 文本溢出：压缩、换布局或按允许页数拆页，不无限缩字号。
- 字体缺失：记录声明、fc-match 和实际 PDF 字体；仅使用授权回退，未解决则 `partial`。
- 图表源失效或位图无数据：回到真实 PDF 原图或使用文字证据，不估数、不生成替代图。
- 图片分辨率不足：保持比例并记录 PPI/可读性限制，不靠放大掩盖。
- 批量修改回归或前置哈希不符：停止事务并回退最近通过版本。
- 渲染失败：保留 PPTX/证据，用干净 renderer profile 重试一次；仍失败则 `partial`。
- 预算不足：保存最佳可用版本和具体未满足项，不开始无法复核的新美化。
