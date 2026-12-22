# PPT 风格偏好与工程细则（Style Preferences）

本文档沉淀用户经实战确认的 PPT 审美与工程偏好。制作任何题材的演示文稿时均应优先遵循；用户有最新明确要求时以最新要求为准。

## 1. 模板尊重原则

- **封面、目录、结尾页**：只要原模板已提供对应页面，**直接沿用原页面**，仅替换标题、副标题、汇报人、日期、章节名与副标题等必要文字，不删掉原模板封底（除非用户明确要求严格截断页数）。
- **正文页**：直接复用原模板的正文版式（例如 `标题和内容（一般样式）`），保留原生标题占位符位置与色系、装饰短线、底部标识条与页码风格；只删除空白默认提示占位符（如 `编辑母版文本样式`）。
- **安全删页与重排**：
  ```python
  def delete_slide(prs, idx):
      sldIdLst = prs.slides._sldIdLst
      sldId = sldIdLst[idx]
      prs.part.drop_rel(sldId.rId)
      sldIdLst.remove(sldId)

  def move_slide_to_end(prs, idx):
      sldIdLst = prs.slides._sldIdLst
      el = sldIdLst[idx]
      sldIdLst.remove(el)
      sldIdLst.append(el)
  ```
- **模板视觉优先于通用需求**：例如需求文档写“深蓝科技风”，但用户指定红金校徽模板时，全文必须统一为模板红金体系，严禁混入蓝色。

## 2. 色彩纪律

- **有模板时**：运行 `ppt_tool.py inspect`，直接提取 `slideLayouts/*.xml` 中实际渲染出的主色与辅色（注意：PowerPoint 模板的实际视觉主色常写在 layout 形状里，而不一定与 `theme1.xml` 的 `accent1` 一致）。
- **无模板时**：采用克制的 **60 / 30 / 10 三色系统**：
  - `60%` 干净留白底色（`#FFFFFF` 或暖白 `#FAF8F5`）；
  - `30%` 深中性主色/柔和浅底块（炭灰 `#1F2329` / `#50555E` + 极浅色块）；
  - `10%` 品牌/题材主色 + 1 个协调辅色（如：深红 + 香槟金 / 墨青 + 暖沙 / 藏青 + 琥珀 / 石墨 + 鼠尾草绿）。
- **语义状态标签**（仅用于极小胶囊标签，不喧宾夺主）：保持低饱和、高对比，并与主色系和谐共存（例如红金体系下：`进行中/在研` 用主红浅底、`过渡/待结题` 用暖琥珀浅底、`完成/已结题` 用低饱和松绿浅底，**零违和蓝**）。

## 3. 字号层级与跨平台字体锁

| 层级 | 建议字号 | 字重与用途 |
|---|---:|---|
| 封面主标题 | `40–46 pt` | Bold，单行或匀称两行 |
| 封面副标题 | `22–28 pt` | Bold / Regular，明显弱于主标题 |
| 正文页标题 | `24–28 pt` | Bold，直接填模板标题占位符，尽量单行 |
| 核心 KPI 大数字 | `34–44 pt` | Bold（拉丁/数字用 `Arial` 或现代无衬线），辅以 `12–15pt` 单位 |
| 模块/卡片小标题 | `14–16.5 pt` | Bold，精炼总结式短语 |
| 正文总结要点 | `11.5–14 pt` | Regular，少字、短句、易远距离扫读 |
| 胶囊标签 / 注释 / 占位提示 | `9.5–11 pt` | 仅限辅助标注，禁止大段正文低于 `11pt` |

**强制双字体 XML 写法**（防止 Windows/macOS 字体回退错乱）：

```python
from pptx.util import Pt
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

def set_run_font(run, size_pt=13, bold=False, color=None, latin="Arial", ea="微软雅黑"):
    run.font.name = latin
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    for tag, typeface in (("a:latin", latin), ("a:ea", ea)):
        el = OxmlElement(tag)
        el.set("typeface", typeface)
        rPr.append(el)
```

- **去阴影**：新增扁平形状统一写入空的 `<a:effectLst/>`，避免主题继承脏阴影。
- **不插无必要硬回车**：长短句优先靠框宽自然折行，便于演讲者改字时不出现奇怪断行。

## 4. 视觉聚焦与防套盒规范

- **一页一主角**：有 3–4 个并列模块且需突出某 1 项时，**只给那 1 项加主色描边 + 柔色底 + 稍大高度/字号**，其余模块一律去描边、用浅底色或细分割线自然承载。
- **拒绝过度嵌套**：不要在卡片里面再套两个白底小框放两三行字；能合并成简洁单流排布的就合并。
- **拒绝全页统一黑框**：多用左侧窄色带、顶边细彩条、极浅暖灰底块与充分留白区分信息组。
- **消除孤字换行**：每页导出 PNG 后必查行尾，若出现 1–2 字孤行（如“线”“目”“安全”），优先调宽文本框、微调字号或精简连接词。

## 5. 单一形状照片占位框规范

禁止用“外框 + 梯形 + 矩形 + 圆环 + 文本框”拼装多碎片占位图；一律使用**单一原生圆角矩形**，将文字直接写入形状自身的 `text_frame`：

```python
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

def add_photo_slot(slide, x, y, w, h, label, bg, border_color, title_color, accent_color, muted_color):
    sh = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    sh.fill.solid()
    sh.fill.fore_color.rgb = bg
    sh.line.color.rgb = border_color
    sh.line.width = Pt(1.35)
    # 设虚线 <a:prstDash val="dash"/>，并清空 <a:effectLst/> 去阴影
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.10)
    tf.margin_top = tf.margin_bottom = Inches(0.08)

    for idx, (txt, sz, bld, clr, after_pt) in enumerate([
        ("▣  照片占位", 10.2, True, accent_color, 5),
        (label, 11.8 if w >= 2.3 else 10.8, True, title_color, 5),
        ("单击可拖动调整或替换为实景照", 9.0, False, muted_color, 0),
    ]):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(after_pt)
        r = p.add_run()
        r.text = txt
        set_run_font(r, size_pt=sz, bold=bld, color=clr)
    return sh
```

- 留足贴图空间，不在照片区硬塞装饰性 AI 小图。

## 6. AI 辅助插图克制准则

- 默认**能不用就不用**（实景照片、数据图、清晰原生矢量结构图更可信）。
- 仅在中心架构底纹、抽象理念页等确需视觉呼吸感时，生成 **0–2 张**辅助图，且提示词必须写明：
  - 纯平 `#FFFFFF` 白底无缝延伸至四边（无框、无暗底、无阴影）；
  - 严格锁定模板色值，明确列出禁用色；
  - 零文字、零字母、零数字、零水印。
- 插入前必经 `ppt_tool.py trim-bg` 去白底透明化 + 紧裁白边，并用 `read_file` 看图核验。

## 7. 版本管理与交付透明度

- 结构大改与审美润色并存时，保留两个独立文件：
  - `<主题>_v1_基础修改版.pptx`（只落实结构/内容指令）；
  - `<主题>_v2_全面润色版.pptx`（在 `v1` 基础上完成视觉精修）。
- 交付说明中必须提供可点击文件链接、核验结论，并如实注明未验证项（如未在 Windows PowerPoint / WPS 实机打开检查字体微差）。
