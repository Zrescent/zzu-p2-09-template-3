# SUBMISSION

## 好任务

学术 PPT 模板适配同时涉及科学内容保真和 OOXML 继承关系。仅替换字体或把页面渲染成图片，会破坏可编辑性、讲稿、图表关系及后续复用；仅按版式名称填文本，又会忽略真实 placeholder 类型与 idx、latent 页脚页码、图片裁剪和缺槽位。该任务要求把源稿对象、模板槽位、成品页和逐页证据连成可审计链路，并以真实渲染检验长标题、双图和异常版式，具有明确的科研汇报复用价值。

## 好作品

作品提供可迁移的独立 Skill 与文本实现，入口、依赖、最小输入、失败分支和输出契约均在包内。不同包时以真实模板为基底，克隆源稿 slide、notes、媒体和图表关系，保留模板 master/layout/theme；随后按实际类型与 idx 映射对象。主题样式解析覆盖 master 的 titleStyle/bodyStyle/otherStyle 与 layout 覆盖，字体事件、段距、主题色和动态页码均留痕。

图片采用无裁剪 contain，长标题按模板字号阶梯缩字并在版心内扩框，双图优先实际视觉槽位，缺槽位保留原对象并采用分区降级。结构验证独立于对象适配，真实渲染独立于静态验证；`result.json` 原样保留原始契约，不以文件存在代替内容、关系或视觉检查。

开发前核验的三个 GitHub 原始项目均为 MIT 许可，仅借鉴方法，未复制代码或执行其脚本。项目链接、commit、核验文件、限制和采用决定记录在包外 `checks/github-references.md`。

## 好效果

合成自测从迁移后的 `checks/installed/weekly-skill` 独立运行，覆盖正常自动选版式、长标题加横纵双图、无标题/正文/图片槽位以及缺 PPTX 输入。正式包只调用 LibreOffice/soffice 和 Poppler，不含 Windows 专用脚本；本机无 LibreOffice，三个包内适配路径均如实返回 `partial`、`render=skipped`，同时保留 PPTX、结构报告、证据和版本。结构断言覆盖 slide→layout→master、包内关系、源对象文本/图片与讲稿保留、图号/单位/引用保留、图片零裁剪、长标题完整且估算适配、缺槽位记录和失败契约保留。包外 checks 另用只读、禁用宏的 PowerPoint 对三份成品独立导出 PDF/PNG；人工查看确认图例与坐标轴完整、无双图裁切或缺槽位重叠，页脚页码可见。外部复核不改写包内 `partial` 状态。

这些结果仅证明明示合成 fixture 的当前实现行为，不构成正式案例成绩。未进行平台三案例对照，未测量或声称分数、白板增益和提速比例。本机未执行 Linux LibreOffice 渲染，正式环境须以 `render_report.json` 的实际工具和返回码为准。复杂 SmartArt、动画、OLE、批注作者、宏及所有真实字体环境仍需按输入复核；运行时的 `render_review.json` 默认等待逐页视觉确认。
