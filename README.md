# ppt-studio

<!-- techdou-show:begin -->

[English](README.en.md)

![ppt-studio 项目配图](.github/readme/techdou-show.webp)

<!-- techdou-show:end -->

在本机制作、编辑和导出演示文稿、课件与海报。PPTD 工作流默认交付可继续编辑的项目目录和由 python-pptx 导出的 PowerPoint 文件。生成、渲染和查看可在本地完成。

## 特性

- 用 YAML 格式的 PPTD 描述主题、版式、元素和位置。每页放在独立的 `.page` 文件中，便于修改。[PPTD 格式](reference/pptd.md)
- 默认交付自包含目录（`.pptd`、`pages/`、`media/` 与引用资源）以及 `.pptx`。本地导出默认每页使用淡入转场。
- 支持新建、编辑已有 PPTX、根据图片、PDF 或网页重建页面，以及从教材或讲义 Markdown 批量生成课件。
- 导出时可生成原生可编辑的数学公式。柱状、折线、面积、饼、环形、散点、雷达、气泡图通过 Plotly 和 Kaleido 渲染为图片。
- 在本机导出逐页图片和总览图检查版式。浏览器查看器可翻页并直接保存小范围文本改动。

## 工作原理

[SKILL.md](SKILL.md) 是 Agent 的入口。Agent 读取素材，判断是新建、编辑还是重建，按 [PPTD 规范](reference/pptd.md)组织主题、页面和媒体，再导出文件并检查。复用用户指定的模板和风格，旧稿只修改授权范围。

## 目录结构

- [reference/](reference/) 保存 [PPTD 格式](reference/pptd.md)、[字体](reference/fonts.md)、[字号与排版](reference/typography.md)、[形状](reference/shapes.md)、[海报](reference/general-poster.md)和[场景索引](reference/slides_categories.md)。
- [scripts/](scripts/) 包含 [PPTX 导出](scripts/export_pptx.py)、[本地引擎](scripts/export_pptx_local.py)、[图片导出](scripts/export_images.py)、[讲义转换](scripts/handout_to_pptx.py)、[公式转换](scripts/latex_omml.py)与 [页面文本工具](scripts/page_text_tool.py)。
- [ui/server.mjs](ui/server.mjs) 启动本地查看器，[ui/app/](ui/app/) 保存前端文件。

## 安装

将仓库安装到宿主支持的技能目录。此处使用当前 GitHub 仓库地址，按宿主修改目标目录。

```bash
git clone https://github.com/techdou-cli/ppt-studio.git ~/.agents/skills/ppt-studio
pip install -r ~/.agents/skills/ppt-studio/scripts/requirements.txt
```

| 功能 | 依赖 |
| --- | --- |
| 导出 PPTX | python-pptx 1.0+、PyYAML |
| 可编辑公式 | latex2mathml、lxml 与 Office 的 `MML2OMML.XSL` |
| 图表 | Plotly、Kaleido、matplotlib。Kaleido 出图需要本机 Chrome 或 Chromium |
| 逐页渲染与总览 | Windows 上的 Microsoft PowerPoint COM，Pillow 拼图。可选 LibreOffice 和 Poppler 作渲染备选 |
| 查看器 | Node.js 18+，无需安装 npm 包 |

## 使用

从仓库根目录运行以下脚本，并替换示例路径。Agent 可加载 [SKILL.md](SKILL.md) 后执行同一流程。

### 导出 PPTX

```bash
python scripts/export_pptx.py "/abs/path/<项目名>/<项目名>.pptd" \
  --output "/abs/path/<项目名>/<项目名>.pptx" --force
```

`--force` 会覆盖已有输出文件。若需要关闭每页的淡入转场，指定 `--transition none`。校验项目资源路径、页数及预期转场后再交付。

### 逐页图片检查

```bash
python scripts/export_images.py "/abs/path/<项目名>/<项目名>.pptd" \
  --output "/abs/path/<项目名>/.qa-images" --force
```

图片输出为 `pages/1.png` 等文件和 `overview.jpg`。`--force` 允许重建输出图片目录内的 `pages/`。PowerPoint COM 只关闭脚本打开的演示文稿，保留 PowerPoint 应用进程。

没有 PowerPoint 时，可用 LibreOffice 和 `pdftoppm` 渲染，并检查字体替换、换行和公式字号带来的差异。若也无法渲染，则检查页面结构并在交付时注明。

```bash
soffice --headless --convert-to pdf --outdir "/tmp/<项目名>-qa" "<项目名>.pptx"
pdftoppm -png -r 110 "/tmp/<项目名>-qa/<项目名>.pdf" "/tmp/<项目名>-qa/page"
```

### 讲义批量转课件

```bash
python scripts/handout_to_pptx.py --input "第1课讲义.md" --out "第01课-课名.pptx" \
  --label "小学 · 40 分钟" --author "课程名"

python scripts/handout_to_pptx.py --input-dir "<讲义根目录>" --out-dir "<输出根目录>" \
  --label "小学 · 40 分钟"
```

讲义使用 H1 作为课名，H2 划分环节，图片放在相关正文附近。批量模式按含有 `第*课讲义.md` 的数字子目录处理，输出沿用对应目录结构。需要逐页调整布局、图表或动画时，可改用 PPTD 工作流。

### 本地查看器

```bash
node ui/server.mjs --project "/abs/path/<项目名>" --port 55280
```

打开 [本地查看器](http://127.0.0.1:55280/)查看总览、翻页或预览单页。侧栏保存文本会写回项目里的 `.page` 文件，重新导出预览后可看到变化。位置、颜色和字号等版式参数通过编辑 `.page` 调整。

## LaTeX 公式

让由 `$$…$$` 或 `\(…\)` 包裹的公式独占一个文本元素或段落，导出时转换成原生 Office Math Markup Language（OMML）。以下示例的字号为 18 pt。

```yaml
- elementType: text
  elementId: formula-1
  bounds: [60, 130, 840, 90]
  content:
    text: '$$\hat{p}_k = \frac{1+s_k\mu_k}{2+s_k}$$'
    fontSize: 18
```

普通文字和公式混排在同一段时，会按文本导出。转换失败时也会回退为文本并打印 `WARN`。检查导出告警，并用 PowerPoint 确认显示和编辑。成品 DOCX/PPTX 的批量占位符注入由 `omml-formula-skill` 处理。

## 环境变量

| 变量 | 作用 |
| --- | --- |
| `PPT_STUDIO_MML2OMML` | 指定 Office 的 `MML2OMML.XSL` 路径，覆盖自动定位 |
| `PPT_STUDIO_FA_SVGS` | 指定 Font Awesome SVG 目录。默认向上搜索 `assets/fa/node_modules/@fortawesome/fontawesome-free/svgs` |

## 已知限制

- 瀑布、热力、矩形树图、旭日和蜡烛图输出占位框。
- 图标可使用可用的 Font Awesome 资源。内置近似映射约含 60 个图标，找不到映射时使用星形符号。
- 贝塞尔曲线按折线渲染。缺少指定字体（例如 MiSans）时回退本机字体。
- LibreOffice 的预览可能忽略公式字号，按约 18 pt 显示。其他字形和换行差异也需按目标宿主复核。

## 许可

保留所有权利，尚未指定开源许可证。需要在自有项目中使用时，请先通过仓库 issue 联系。

## Changelog

### v3.2.0 (2026-09-30)

- 本地导出把公式字号写入 `a:rPr sz`，例如 18 pt 写为 `1800`。原发布记录验证了两种公式定界符以及 28、18、14 pt，LibreOffice 预览仍可按默认字号显示。
- 技能说明补充独占文本元素的 OMML 公式规则、布置空间、字形回退与导出告警，并明确已有 Office 文件批量补公式的工作流。
- 增加 LibreOffice 转 PDF 后使用 `pdftoppm` 导图的视觉检查备选。
