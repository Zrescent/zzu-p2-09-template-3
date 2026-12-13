# Notice

本提交包的脚本、说明和合成自测为本题独立实现，未复制外部仓库代码，也未捆绑第三方二进制、字体、模板、密钥或预制答案。

方法调研参考以下原始项目及其 MIT LICENSE（核验 commit 见开发目录 `checks/github-references.md`）：

- scanny/python-pptx，278b47b1dedd5b46ee84c286e77cdfb0bf4594be。
- singerla/pptx-automizer，7b8bc72508c14c99298f814b1a2f44bc1aeecd0a。
- scale-venture-partners/overset，752ee67ac175a5c6035ef69b5be045a68f56ef49。

`python-pptx`、Pillow、lxml、fonttools 作为安装依赖使用，各自许可证随依赖分发。LibreOffice 和 Poppler 是可选外部渲染工具，不随包分发；正式包不调用 Windows 专用 COM/PowerShell 助手。外部项目仅用于确认占位符继承、图片 cover 裁剪风险以及真实渲染/词框检查方法；本包没有复制其实现，因此未附带其代码版权通知。
