# 叠看 · PPTX Compare

[在浏览器里试用 / Live demo](https://daijx-ai.github.io/pptx-compare/) · [Mac / Python 下载](https://daijx-ai.github.io/pptx-compare/pptx-compare.zip) · [示例报告](https://daijx-ai.github.io/pptx-compare/example.html)

拿到改过的演示文稿，怎么确认其他页有没有跟着变？打开页面就能看到一对合成样例。左右拖动橙色分隔线，看原第 4 页的图在改版第 3 页消失。选第 2 页可以找到 128 变成 182 的地方。

[标题改动获准，单位却从万元变成元](https://daijx-ai.github.io/pptx-compare/?case=unit) · [同名背景图片被替换](https://daijx-ai.github.io/pptx-compare/?case=background) · [图表缓存的 Q4 数值变化](https://daijx-ai.github.io/pptx-compare/?case=cached)

1. 依次选择原版和改版，或把两份文件一起拖到网页上。核对文件顺序，必要时点 ⇄。支持两份 PPTX 或两张 PNG、JPEG、WebP 图片。
2. 展开「选填」填写计划改字的原始页码，如 `1,3`。单填页码只允许通过名称或占位符识别的标题、副标题改字。其他文字请填原页码和对象编号，如 `1#3`，可用逗号分隔。独立文本框的单位或范围仍需复核。数字、正负号、金额、比例、常见数量单位和小数点变化仍需复核。即使 128 → 182 与改标题发生在同一页，也会单独提示。增删元素、移动、缩放、样式和换页仍会提示。
3. 点页码切换，或用左右方向键。点击具体元素的变动说明会切到并排视图，标出对应的范围。展开画布后按 Esc 返回。
4. 如有导出图，两边分别选择所有页的图片，文件名按各自版本的顺序以 1 起的连续页码结尾，包含隐藏页。两边用同一环境和同一分辨率。请自行确认对应版本。

直接背景图片按实际引用的文件内容核对，不识别图中文字。图表按系列和点编号核对缓存的分类与原始值。没有完整缓存时提示无法核对，不推算数据，不读取嵌入 Excel。

网页在本机读取文件。无文件上传、第三方脚本、云端解析、持久存储或分析统计。访问在线版时，静态页面和样例由 GitHub Pages 提供。离线可将整个 `docs` 目录保存在一起，直接用新版浏览器打开 `index.html`。网页需要原生 ZIP 解压流、Canvas 和 Web Crypto 支持。没有安装 PowerPoint 也能用。

**适用范围**　PPTX 单份最多 64 MiB、120 页。每张本地图片最多 24 MiB、2000 万像素。外链、宏、嵌入对象及部分复杂文件会停止解析。暂不支持 PDF。PPTX 结构示意仅近似显示普通元素。网页按内容和页面 ID 尝试配对，重复页、母版、特殊字体、组、图表、动画和重建的文件可能漏报或误配。对重要文件请在原软件复核。

像素对照基于缩放到 1440 × 960 范围内的预览。RGB 任一通道差值超过 32 即标出，位置未变的改字框之外至少 24 个点且占整页 0.05% 才单独提示明显差异。框内重排、细节和颜色微调可能漏报。只比对可提取文字中的数字及相邻常用符号，不理解指标含义。相同数字换了业务含义、中文大写金额和图片里的数字需人工确认。图片不做 OCR。在线和 Python 模式采用不同预览尺寸，百分比可能不同。

## English

Open the [demo](https://daijx-ai.github.io/pptx-compare/), then drop a pair of PPTX files or two pictures. Switch languages in the header. Drag the divider, step through matched slides, or highlight changed areas. Use 1 for recognized titles and subtitles on slide 1, or 1#3 for a specific text box. Units and scope still require review. Chart comparisons read cached values only. Numeric changes still require review, even on those pages. Optional numbered slide exports enable a visual comparison. Files stay in the browser. PPTX previews approximate layout and cannot certify PowerPoint fidelity. PDF is unsupported.

For an offline HTML report, extract the [toolkit](docs/pptx-compare.zip). On a Mac with Python 3.10+ double-click the unsigned `对比幻灯片.command` script. It opens the report next to the revised file. For CLI use run the following in the repository root.

```sh
python3 compare.py before.pptx after.pptx
python3 compare.py demo/before.pptx demo/after.pptx --expect-text 1 --png demo/before demo/after -o review.html
```

Structure checks need only Python 3.10+. PNG comparison also needs Pillow. Exit 0 means no unexpected changes within scope, 1 means review needed, 2 means incomplete. New reports never overwrite existing files.

## Development

The maintained browser source is in `docs/`. GitHub Pages serves that directory from main. The two synthetic PPTX files and their exported slide images in `demo/` are embedded in `docs/demo.js` for offline use. `tests/check.py` compares those bytes and the downloadable files with their sources. The synthetic files were produced with PptxGenJS and pngjs, then exported with LibreOffice and Poppler. These tools, Pillow, and the CI compiler are not bundled. The page uses only native browser APIs and system fonts.

```sh
npx --yes --package typescript@5.9.3 tsc --allowJs --checkJs --noEmit --target es2022 docs/*.js
node tests/check.cjs
python3 tests/check.py
```
