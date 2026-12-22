---
name: ppt-craft
description: >-
  模板尊重型、视觉优先、全题材通用的原生可编辑 PPT 制作与润色技能。适用于高校述职与评优答辩、学术组会与论文开题、商业与竞赛路演、教学课件及年度总结规划等 PPTX 制作、改版与视觉验收任务。严格沿用原模板与真实配色，强调“图是主角、字大而精、每页单一视觉焦点、易于二次编辑”，并配套 template inspect / audit / render / trim-bg CLI 验收闭环。
---

# PPT Craft — 模板尊重型原生可编辑 PPT 制作与润色技能

## Overview

本技能将高完成度 PPT 制作沉淀为可复用工作流：在**严格尊重原模板视觉基因**与**严守内容事实边界**的前提下，产出版式灵动多样、字大少而清晰、图表为绝对主角、且方便演讲者后期一键改字与贴图的 PowerPoint 原生 `.pptx` 演示文稿。

**适用场景**：
- 基于已有学校/机构/企业 `.pptx` 模板制作或重构答辩、述职、汇报、总结、路演、课件；
- 无现成模板时，按题材选用克制的三色视觉系统从零搭建 16:9 原生可编辑演示文稿；
- 对现有 `.pptx` 做“去文字墙、去套盒化、明确视觉焦点、优化换行与间距、补全可拖拽照片占位”的润色升级。

**不适用场景**：
- 仅需要纯文字演讲提纲、大纲草案或单张静态海报（海报走图像生成与设计流程）。

## Dependencies

- **`creative-qa`**：交付前的视觉感知验收原则（严禁只看退出码或文件大小，必须实际看图验收并诚实标注未验证项）。
- **`image-generator`**（可选、克制使用）：仅当确实需要纯白底、无文字的概念烘托插图（如轨道背景纹、主题示意线稿）时按需调用；**不滥用 AI 装饰图抢占实景照片位**。
- **本机 CLI 依赖**：`python3`（`python-pptx`、`Pillow`、`numpy`、`pymupdf`）与 LibreOffice（`soffice`）。

## 五大核心风格铁律（详规见 `references/style-preferences.md`）

1. **模板至上，不另起炉灶**
   - 有模板时：封面、目录、正文版式（原生标题占位符、装饰短线、底边、页码）、封底**一律直接复用原模板**，严禁自建“新模板”覆盖原设计。
   - 真实色值直接从模板 `slideLayouts/*.xml` 与 `theme1.xml` 提取。**模板配色优先级高于通用需求文档中的泛化色系描述**（如模板为红金，则全文禁用违和蓝）。
2. **图是主角，字是显眼的配角**
   - 杜绝文字墙与大段说明文，正文以**总结式短语**为主。拉开字号层级：页标题 `24–28pt`、核心数字 `34–44pt`、小标题 `14–16pt`、正文要点 `11.5–14pt`。
   - **严守事实锁**：只凝练表达，不篡改原作者逻辑与篇幅，不擅自加造副标题、注释、排名、荣誉或成果数量。
3. **版式灵动多样，每页单一视觉焦点**
   - 相邻正文页必须切换视觉结构（详见 `references/layout-archetypes.md`），杜绝全篇同款矩形卡片。
   - **主次分明不喧宾夺主**：每页仅给真正需要强调的**主角模块**加显性描边或强色底；次要模块去掉边框，靠极浅底色与留白自然分层。不要把简短信息硬拆成多个小框。
4. **编辑极致友好，为实景照片留空**
   - 文字、图形、流程、数据均使用 **PowerPoint 原生可编辑元素**，禁止将整页内容渲染成死图。
   - 照片占位框统一做成**单一原生虚线圆角矩形**（提示文字内嵌于形状自身 `text_frame`），单击即可整体选中、拖动、缩放或替换为真实照片。
   - 尽量减少硬回车 `\n`，让修改文字时能自然换行。
5. **跨平台字体锁 + “程序审计 + 逐页看图”硬验收**
   - 每个文本 run 必须同时写入 `<a:latin>` 与 `<a:ea>` 字体，保证 Windows PowerPoint 与 macOS 一致显示。
   - 交付前必须完成 `audit`（程序核查）+ `render`（带 `fonts.conf` 映射中文字体的高清 PDF→PNG 渲染）+ `read_file` **逐页目视检查**。大改润色时建议保留 `v1_基础修改版.pptx` 与 `v2_全面润色版.pptx`。

## Standard 5-Phase Workflow

### Phase 0 — 解析模板与锁定事实
1. 若提供了模板 `.pptx`，先运行 `scripts/ppt_tool.py inspect` 提取尺寸、母版版式列表、占位符坐标、主题字体与真实 RGB 配色。
2. 通读输入文档（`.docx` / `.pdf` / 截图 / 口头要点），建立不可更改的事实清单（页数、板块名、核心数字、专有名词、项目状态、汇报人/日期），并写成 `facts.json` 供 Phase 3 自动审计。
3. 若输入要求与模板配色或用户最新指示冲突，**以用户最新明确指示和模板真实视觉语言为准**。

### Phase 1 — 题材路由与防重复版式编排
1. 读取 `references/genre-modes.md` 匹配题材（高校述职/答辩、学术组会/开题、商业/竞赛路演、教学课件、年度总结规划），确定节奏、视觉密度与无模板时的三色回退方案。
2. 读取 `references/layout-archetypes.md`，为每页正文分配**互不重复的视觉原型**，并明确每页唯一的“视觉主角”。
3. 提前规划真实照片占位位置；只在确实增益处极克制地规划 0–2 张纯白底无字概念插图。

### Phase 2 — 编写脚本生成原生可编辑 PPTX
1. 用 `python-pptx` 编写可复现的 `build_ppt.py`（便于后期按意见定点改字、保留 v1/v2）。
2. 复用 `references/style-preferences.md` 中的标准辅助函数：
   - 显式双字体 XML（`<a:latin>` + `<a:ea>`）；
   - 去阴影（`<a:effectLst/>`）；
   - 安全删页（先 `prs.part.drop_rel(rId)` 再移除 `sldIdLst` 节点）与无损移页（重排 `sldIdLst` 保留封底）；
   - 单一原生圆角虚线照片占位框。
3. 若生成了纯白底辅助插图，先用 `scripts/ppt_tool.py trim-bg` 转为平滑透明边缘并紧裁多余白边，再用 `read_file` 看图确认无文字、无违和色。

### Phase 3 — 双重验收（程序审计 + 逐页看图）
1. 运行 `scripts/ppt_tool.py audit` 检查页数、事实覆盖、模板残留字符、禁用色系（如 `--forbid-blue`）、最小字号与图片/占位框分布。
2. 运行 `scripts/ppt_tool.py render`（自动生成项目内 `fonts.conf` 映射中文字体）导出逐页 150 DPI PNG。
3. 用 `read_file` **逐页查看所有修改过的页面 PNG**，重点检查：
   - 是否有单字孤行换行、文字压边/溢出或元素遮挡；
   - 是否留白舒适、层级清晰、焦点唯一不喧宾夺主；
   - 照片占位是否大气整洁、比例协调。

### Phase 4 — 有限次针对性润色与版本交付
1. 对检查发现的问题做 **1–2 轮**针对性修正（修间距、字号、框高、对齐），重跑 `render` 并用 `read_file` 复检修复页。
2. 若在用户或老师修改稿基础上继续润色，保留基准版（`v1`）与润色版（`v2`），交付时给出可点击文件链接、关键改动清单与如实标注的未验证项（如跨设备 WPS 缺字体显示效果）。

## Utility Scripts (`scripts/ppt_tool.py`)

所有命令默认将结构化结果写入文件（`--output` 或 `--outdir`），终端只输出精炼摘要。

```bash
TOOL=<this-skill-folder>/scripts/ppt_tool.py

# 1. 解析模板版式、占位符坐标与真实 RGB 配色
python3 "$TOOL" inspect template.pptx --output /tmp/ppt_inspect.json

# 2. 自动审计页数、事实清单、残留占位词、禁用蓝色与字号下限
python3 "$TOOL" audit deck.pptx --output /tmp/ppt_audit.json \
  --facts facts.json --forbid-blue --min-font 10.5

# 3. 映射中文字体并导出指定或全部页面为高清 PNG（供 read_file 逐页看图）
python3 "$TOOL" render deck.pptx --outdir ./qa_renders --dpi 150
python3 "$TOOL" render deck.pptx --outdir ./qa_renders --slides 1,3-5

# 4. 对纯白底概念插图做平滑去白底与紧裁
python3 "$TOOL" trim-bg raw.jpg --output assets/clean.png --pad 14
```

`facts.json` 格式示例：

```json
{
  "expected_slides": 8,
  "per_slide": {
    "1": ["2026", "年度述职评优答辩"],
    "3": ["6024", "1320.8", "3/92", "1/45"],
    "8": ["谢谢大家"]
  }
}
```

## Common Pitfalls

- **只设 `run.font.name` 漏写 `<a:ea>`**：Windows PowerPoint 会将中文回退到宋体/默认字体，导致行高和换行错乱。必须同时写 `a:latin` 和 `a:ea`。
- **macOS LibreOffice 直接渲染中文变成方框**：必须在 `soffice` 前挂载包含中文字体别名的 `FONTCONFIG_FILE`（`ppt_tool.py render` 已自动内置）。
- **多形状拼装照片占位框**：图标 + 边框 + 文本框拆成 5–6 个独立对象，老师拖动或删除极易遗漏碎片。一律使用单一形状内嵌文字。
- **删页不调 `drop_rel`**：会导致 PPTX 关系表残留失效引用，PowerPoint 打开时报错修复。
- **所有并列框都加粗描边**：视觉噪点重且焦点分散。只给唯一核心主角描边，其余去框留白。
- **遗漏单字孤行**：长句在窄框内易把最后一个字（如“目”“线”“践》”）孤零零挤到下一行。渲染看图后必须微调框宽、字号或 phrasing 消除。
