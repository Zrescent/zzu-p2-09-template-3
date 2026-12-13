# Academic PPT Template Adapter

将已有学术 PPTX 源稿适配到真实 PPTX 模板，保留可编辑对象、原始文本和讲稿，输出槽位证据、结构校验、版本记录及真实 PDF/PNG 预览。入口为 `scripts/run_case.py`，完整执行规则见 `SKILL.md`。

## 环境与安装

- Python 3.10 或更高版本；本地实际验证为 Python 3.12.14、python-pptx 1.0.2。
- Python 依赖：`python -m pip install -r requirements.txt`。
- PDF 渲染：LibreOffice Impress（`soffice` 或 `libreoffice`），支持 Linux 的 `/usr/bin/soffice`、`/usr/bin/libreoffice` 等标准位置；运行时使用隔离的 LibreOffice 用户配置，不依赖 Windows、PowerShell、COM 或 Microsoft PowerPoint。
- PNG 和词框检查：Poppler 的 `pdftoppm`、`pdftotext`。
- 无渲染软件时仍生成 PPTX 和结构报告，但状态为 `partial`，不会伪造 PDF/PNG。

## 最小输入

`/input/case.json`：

```json
{
  "case_id": "MIN-001",
  "source_pptx": "source.pptx",
  "template_pptx": "template.pptx",
  "output_contract": {
    "pptx": "adapted.pptx",
    "preview": "preview/"
  },
  "audience": "研究生",
  "duration_minutes": 10,
  "target_pages": 1,
  "footer_text": "课题汇报"
}
```

`/input/task.md` 写明编辑范围和禁止改动项；`source.pptx`、`template.pptx` 为实际文件。只提供一个 PPTX 时，它在副本上同时作为源稿和模板。多个 PPTX 无法按 case 键名或文件名消歧时返回 `input_ambiguous`，不任意选稿。

可选逐页计划：

```json
"slide_plan": [
  {"source_slide": 1, "layout": "Title and Content", "purpose": "研究问题"},
  {"source_slide": 2, "layout": "Two Content", "purpose": "双图对照"}
]
```

计划支持选择和不重复的重排。未给计划时按标题、正文和视觉对象需求对实际版式评分。目标页数与源稿不一致且无明确计划时，保留内容并请求人工确认。

## 调用

安装到 `/skills/weekly-skill` 后：

```bash
python /skills/weekly-skill/scripts/run_case.py \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output \
  --dpi 120
```

脚本位置可任意迁移，资源通过 `__file__` 定位。正常及部分完成返回 0；结构校验失败返回 1；输入或执行失败返回 2，并尽可能写 `result.json`。

## 输出

- `adapted.pptx`：原生文本框、图片、表格、图表和讲稿保持可编辑。
- `adapted.pdf`、`preview/slide-N.png`、`contact-sheet.png`：当前成品真实渲染，工具可用时生成。
- `slide_evidence.json`：源对象 ID、文本/图片哈希、目标 layout/idx/type、字体事件、长标题与缺槽位降级、备注哈希和逐页偏差。
- `template_inventory.json`：全部 master/layout、placeholder 类型与 idx、槽位几何、主题字体/颜色和文本字号段距。
- `validation.json`：ZIP、OPC 内部关系、slide→layout→master、原对象文本/图片/讲稿、几何和裁剪检查。
- `render_report.json`：实际渲染器、命令返回码、PDF/PNG 页数、逐页词框越界。
- `render_review.json`：逐页视觉复核清单，脚本不会自行标记视觉通过。
- `versions.json`：源稿/模板/成品哈希、依赖、版本和回退方法。
- `result.json`：原样保留 `case_id` 与 `output_contract`，记录文件、来源、状态、局限、变更及人工确认事项。

## 方法与限制

独立模板作为包基底，保留真实母版体系；源稿 slide/notes/media/chart 关系克隆后，layout 与 notesMaster 指向模板现有部件。槽位按实际类型和 idx 匹配，而非按形状顺序猜测。图片清除裁剪并等比包含；长标题只缩字/扩框，不截断；缺槽位保留原对象并记录可编辑降级。

文本换行估算不是 PowerPoint 排版引擎，PDF 词框也不能证明图内语义、轴或图例完整；必须逐页查看 PNG。复杂 SmartArt、动画、嵌入 OLE、批注作者映射和宏不在无损保证范围内，宏不会执行。主题字体未安装时记录实际替代；LibreOffice 与 PowerPoint 可能存在换行和自动缩字差异。输出契约中的额外语义要求由调用 agent 对照 `task.md` 复核，脚本不以固定文件名替代科学判断。
