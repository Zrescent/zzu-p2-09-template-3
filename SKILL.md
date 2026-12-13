---
name: academic-ppt-template-adapter
description: 将真实学术 PPT 源稿适配到指定 PPTX 模板的母版、版式和占位符，统一字体、字号、段距、主题色、页脚页码与图表几何，并交付可编辑 PPTX、逐页证据、备注、真实 PDF/PNG 预览和版本记录。用于学术幻灯片模板套用、格式适配、长标题/双图/缺槽位降级和渲染复核；读取 /input/case.json、task.md 与实际材料，在 /app/work 处理，在 /app/output 交付。
---

# 学术 PPT 模板与格式适配

## 触发与边界

用于已有 PPTX 源稿和真实 PPTX 模板的格式适配。源稿可以是待整册规范的演示文稿，模板可以独立提供；只有一个 PPTX 时，将其同时视为源稿与模板并在副本上适配。不得把整页替换为图片，不得改写科学结论、数字、图号、单位、引用或原始讲稿。没有源稿、模板不可读、页数指令冲突时明确报告，不补造成果。

## 输入发现与检查表

1. 读取 `/input/case.json`、`/input/task.md`；存在 `environment/resources.yaml` 时一并读取，检查实际工具。`case.json` 必须含可识别的 `case_id`；`output_contract` 可以是任意 JSON 值，结果中原样保留其全部字段。
2. 枚举输入文件并记录路径、大小和 SHA-256。优先使用 case 中键名含 `source`、`draft`、`original` 的 PPTX 路径作为源稿，键名含 `template`、`master` 的 PPTX 路径作为模板；无显式路径时按文件名线索发现。两个以上候选无法消歧则停止为 `input_ambiguous`。忽略 `~$` 锁文件。
3. 记录听众、时长、目标页数、逐页计划、页脚文本、编辑范围与禁止改动项。可选 `slide_plan` 是对象数组，每项支持 `source_slide`（1 起）、`layout`（版式名）和 `purpose`；只有明确给出计划才选择、复制或重排源页。`target_pages`/`slide_count`/`page_count` 与现有页数不一致且无计划时，保留内容并列出人工确认事项，不擅自删页或造页。
4. 先解析源稿和模板的页面尺寸、master、layout、placeholder 类型与 idx、主题字体和颜色、文本样式、页脚及页码。建立对象清单：源页/对象 ID、原始文本与讲稿哈希、图表/图片、目标版式与槽位、变更及未改内容。

## 执行顺序

在已安装位置运行，不依赖开发目录：

```bash
python /skills/weekly-skill/scripts/run_case.py \
  --input-dir /input --work-dir /app/work --output-dir /app/output
```

1. 在 `/app/work` 复制源稿；所有编辑针对副本。模板与源稿不同包时，以真实模板包为基底，保留其 master/layout/theme，仅克隆源稿 slide、notes、媒体和图表等关系；slideLayout 与 notesMaster 重定向到模板现有部件，不重编或新建模板母版。模板示例页只移除演示列表引用，不混入成品。
2. 按显式 `slide_plan` 或内容需求选择实际版式。标题优先 TITLE/CENTER_TITLE；正文优先 BODY/OBJECT；图片优先 PICTURE，其次 OBJECT/BODY。匹配以实际 `idx` 为准，不把集合位置当 idx，不凭版式名称猜测槽位。
3. 将原有文本、图片和图形框映射到槽位，保留原 XML 内容、运行级格式、链接、图号、单位、引用和 notes。无对应槽位时保留原对象并采用可编辑的独立框降级，记录 `missing_slot`，不删除内容。
4. 从模板 theme/master/layout 解析中英文字体、主题色和标题/正文/其他文本字号阶梯。应用 run 级中英文字体与角色字号，保留粗斜体、上下标、超链接和字段。字体未安装时不声称渲染一致，记录请求字体、检测到的替代和受影响页。
5. 标题过长时逐级降字号至模板/策略下限，再在版心允许范围内扩展标题框；仍可能溢出则保留全文、记录 `overflow_risk`，不得截断或擅自改写。双图无两个槽位时在版心内并排布置，保持各自宽高比。
6. 图片采用 contain：清除既有裁剪，按原始像素宽高比缩入目标槽位并居中；不裁坐标轴、图例、标注。表格、原生图表、SmartArt 和 OLE 保留可编辑对象；缺少可靠几何时记录而不猜造。
7. 从实际 layout 克隆页脚/页码占位符；仅 case 或源稿提供页脚文本时设置页脚。页码使用 PowerPoint 字段，不写死为普通文本。重复占位符合并报告。
8. 尽早保存 `/app/output/adapted.pptx` 和首版 `result.json`。随后重开 PPTX，检查 slide→layout→master 关系、包内关系目标、对象与文本/备注保留、页数、占位符映射、图片裁剪和越界。
9. 使用 `soffice`/`libreoffice` 的 headless Impress PDF 导出，并通过隔离的 LibreOffice 用户配置避免复用外部会话。随后用 Poppler 生成 `preview/slide-*.png`，用 `pdftotext -bbox-layout` 检查词级页面越界并生成总览图。正式包不依赖 Windows、PowerShell、COM 或 Microsoft PowerPoint；渲染器缺一时记为 skipped/unavailable，保留可编辑 PPTX、结构报告和 `partial` 结果，不伪造预览，不把静态检查写成渲染通过。
10. 逐页查看真实 PNG，核对长标题、双图、图例与轴、字体替换、重叠、页脚页码和母版装饰；将人工/视觉确认写入 `render_review.json`。LibreOffice 与 PowerPoint 的自动缩字和换行可能不同，交付前若存在高风险页，要求用目标 PowerPoint 环境复核。

## 输出

- `adapted.pptx`：原生可编辑演示文稿。
- `adapted.pdf`、`preview/slide-*.png`、`preview/contact-sheet.png`：工具可用时的真实预览。
- `slide_evidence.json`：逐页源对象、目标版式/槽位、内容哈希、备注状态、变更和偏差。
- `template_inventory.json`：模板全部 master/layout、placeholder 类型与 idx、几何、主题字体/颜色和文本样式阶梯。
- `versions.json`：输入与成品版本、哈希、依赖和变更记录。
- `validation.json`、`render_report.json`、`render_review.json`：结构、渲染与逐页复核状态。
- `result.json`：保留 `case_id` 和原始 `output_contract`，另含状态、文件、来源、局限、变更、验证和人工确认事项。`completed` 仅用于必需产物和结构检查完成；缺预览或存在未解决内容/页数缺口时使用 `partial`，输入或执行失败使用 `failed` 并给出阶段。

## 自测与最小合成示例

开发自测位于包外 `checks/`，正式运行不读取它。最小输入为含一页源稿的 PPTX 和含 TITLE/BODY/PICTURE 版式的 PPTX 模板，case 至少为：

```json
{"case_id":"MIN-001","output_contract":{"pptx":"adapted.pptx"},"audience":"研究生","duration_minutes":10}
```

运行后预期得到可重开的 `adapted.pptx`、逐页证据、版本与校验记录；是否有 PDF/PNG 取决于本机渲染工具。异常路径必须生成保留原契约的 `result.json`，而非只写终端错误。
