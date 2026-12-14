# 本地学术PPT生成

## 命令

```powershell
& 'C:\Users\ASUS\.codex\skills\academic_ppt\.venv\Scripts\python.exe' -X utf8 'C:\Users\ASUS\.codex\skills\academic_ppt\scripts\academic_generate.py' '<outline.json绝对路径>' '<新文件.pptx绝对路径>'
```

`style`为1—4，默认1（深蓝科技）。生成器从原生模板空白框架复制页面；不访问网络、不读取凭据、不扣页额度。已存在的输出文件会被拒绝覆盖。

## 输入示例

```json
{
  "title": "论文答辩",
  "style": 4,
  "design": {"aspect_ratio": "16:9", "page_count": 3},
  "pages": [
    {"title":"实验设计", "panel_layout":"main_side", "panels":[{"title":"目标","frame":"top_band","content":"定位测试图中的新类目标"},{"title":"标注","frame":"outline","content":"仅用基础类别训练"},{"title":"指标","frame":"side_band","content":"比较平均精度"}], "highlights":["基础类别"], "source":"论文任务定义"},
    {"title":"方法设计", "assets":[{"path":"method.png", "caption":"方法总览"}], "body_frame":"dashed", "content":["先按类别筛选候选区域","再以局部特征定位目标"], "highlights":["局部特征"], "source":"论文方法图"},
    {"title":"实验结果", "evidence_groups":[{"table":{"columns":["方法","指标"],"rows":[["基线","填入已核对值"],["本文","填入已核对值"]]},"body_heading":"比较条件","frame_style":3,"body_frame":"tab_outline","content":"两种方法采用相同类别划分"}], "highlights":["相同类别划分"], "source":"论文实验表"}
  ]
}
```

## 字段与版式

- `pages`非空，长度即最终页数。`design.page_count`可省略；给出时必须匹配。不自动添加结构页。
- `kind: cover`采用同套封面框架，默认渲染`title`及“汇报人：XXX”“汇报时间：XXX”。可提供`presenter`、`report_time`字符串替换值，例如`{"kind":"cover","title":"报告标题","presenter":"张三","report_time":"2026年12月"}`；缺失、空白或null均显示`XXX`，不自动填当前日期或论文作者。字段值不需要重复“汇报人：”前缀。两项信息由`cover_metadata`复制本套原生对象；不新建近似框。省略`content`、副标题、卡片、说明及页码；额外封面内容需定制布局，旧`cover_details`不再用来追加通用文字，以免覆盖原生信息栏。`thanks`按实际需要安排。`kind: agenda/chapter`使用竖向导航框架，`content`为1—6项列表，`active_index`从1起用对应模板红色高亮当前项。
- 其余`kind`采用正文框架。`lead`（顶部引导）与`takeaway`（底部结论）各自可选，可以均不提供。缺失、`null`、空串或纯空白不会生成条带，也不占位。不要为统一版式自动补齐。`content`为字符串或字符串数组；`source`为必要的简短来源，详细引用放`notes`。
- 每个内容页须提供`highlights:["关键词","关键数值"]`，由作者按本页语义挑选实际出现的精确短语，通常1—3处；不是自动猜测“最大数字”或全段染色。生成器在排版与字体设置完成后调用`highlight_slide`，保留原文本、字号、字重、段落、项目符号和边框，仅改匹配片段为模板强调红。正文、原生列表、组合中的文字和表格均可匹配。缺少重点、找不到短语或短语只在受保护白字中时会报错，须调整词语或版面；不静默生成全蓝黑的内容页。封面不强制红色，保持模板标题色。
- `highlight_slide` 排除页标题、来源和页码，并保护白字。图页在可编辑的图外解读中标红，不为此添加总结条，不改变原图内部颜色。
- `panels`绘制2—4个并列分区，`flow.nodes`绘制2—4个顺序节点。每项有`title`，正文使用`content`或`items`之一；`items`中的两三点可用`marker:"circled"`、`"triangle"`、`"roman"`、`"alpha"`等形式。`frame`从所选风格配置中选择；`flow.arrow`可选块箭头、双折或连接线。具体规则见[组件规范](components.md)。流程不强制给标题加编号。
- 页面级`items`用于单一列表，支持同样的`marker`和`item_relation`；与`panels`、`flow`、`content`、`assets`、`table`互斥。默认按自然行高和条间距排布，不把两个短条目平均拉开到整页上下；`lead`与`takeaway`仍分别按需使用。
- `section_number`和`numbered`仅兼容旧章节/卡片编号，用户未要求时不添加；它们不替代分区内部的`items`标记。全套页码仍统一输出，去除模板页码域与占位符，避免双页码。
- `assets` 最多四张，须配图外解读。相对路径按 outline 所在目录解析。每张包含 `path` 和可选 `caption`。保持原比例及必要标注，不用局部图冒充全图。
- `table.columns`和`table.rows`生成原生可编辑表格，行列必须完整对应。基础布局支持至多6列、8条数据行；超出时使用自定义脚本，不能删减数据来满足限制。`highlight_row`以表头为0、数据行从1起强调；表头用Bold，数据正文保持Medium。
- 多图或图表混排用 `evidence_groups`；复杂原生图表、完整用户新模板及超密集布局可定制。普通 `assets` 仍支持多图各自带图注
- `theme.font_body`默认`思源黑体 CN Medium`，`theme.font_title`默认`思源黑体 CN Bold`。旧`theme.font`不用于覆盖这两个角色。一句话或一段正文（包括lead/takeaway）用正文角色；标题与简短标签用标题角色。`(正文)`/`(标题)`仅表示Office角色，不加入字体名。配色以所选模板为准；单独修改accent不等于替换整套模板颜色。
- 所有逐页字段完整写入演讲者备注。原始论文图片保持位图；正文、表格和新增形状保持可编辑。模板框架中的装饰图可以是原图，不将整页截图充当PPT。

## 扩展与兼容

内容页标题写主题词组。所有图片页必须提供非空的图外正文解读：`assets` 用页级 `content`，`evidence_groups` 用组内 `content`。单有 `caption` 不够。生成器拒绝明显句式、纯图页、相邻页出现重复家族、整套不足五种分区框；其他陈述句及解读是否有实质含义在大纲和渲染阶段复核

底部总结使用 `takeaway_layout(page)` 返回实际文案与框位；与顶部共用 22 pt 测宽、80% 下限和两行上限。框的下边缘固定，正文区随一行、两行或完全取消自动调整。保留时用原模板底栏、居中白字和对称内距。不要根据原始 `takeaway` 字符串预留空间。自定义排版遵循相同的框型与总结验收规则

**说明框**：`content` 为字符串或短句数组，句数按内容决定。`body_heading` 可不写，为空不生成标题或标题栏。`frame_style` 为借用框形的编号，默认等于报告风格；`body_frame` 取该编号 JSON 中有可见框体的名称，例如 `frame_style: 4, body_frame: "dashed"`。跨风格时只对框体和标题装饰应用当前主色；正文、标记和论文图片不借色。定制调用 `body_section(..., heading=None, frame_style=4, frame='dashed')`

**多组证据**：`evidence_groups` 含 1–4 组，每组提供 `path`（图）或 `table`（原生表），两者择一。每组的 `content` 是自己的解读，`body_heading`、`body_frame`、`frame_style` 均可省。页级 `evidence_layout` 可选 `columns`（并排）、`rows`（逐行图文相邻）或 `grid`。`lead`、`takeaway`、红色重点和备注照常使用；不要再同时传页级 `content`、`table`、`assets`、`items`、`panels` 或 `flow`。选布局以实际投影可读为准，若图例太小，就减少同页分组或改为定制布局

```json
{"title":"两种光照条件的检测结果","evidence_layout":"rows","evidence_groups":[{"path":"case-a.png","content":"示例 A 的检测结果","body_frame":"dashed","frame_style":4},{"path":"case-b.png","content":["示例 B 的检测结果","与 A 的关键差异"]}],"highlights":["关键差异"]}
```

定制正文页用 `header_text(slide,theme,box,value)` 生成 36 pt 页顶标题。用 `lead, box = lead_layout(page)` 取得**最终显示文案及框位**；仅当 `box is not None` 时复制 `native_band` 并调用 `header_text(slide,theme,box,lead,lead=True)`。不要据原始 `page['lead']` 预留高度；正文从 `content_area(page)` 开始。短句省略后，重新检查可见信息与红色重点，避免只在被省略的总结中给出关键条件。`lead_box(page)` 是只返回框位的简写，也可能为 `None`

以最大宽度 12.27 英寸、22 pt 计算：不足可用行宽 80% 省略；能放下一行时优先合并；超过一行按语义断开，最多两行，放不下须改写。保留的框宽随最长行收紧，左右内边距各 0.10 英寸，单行框高 0.50、双行 0.91 英寸。生成器优先用本机思源黑体 CN Medium 测宽，缺字体时估宽；最终须检查 PowerPoint 是否出现额外折行或孤字。全部可见文字和重点完成后调用 `finish_slide_copy(slide)` 清理段末句号。正文的短句提示由作者按意义处理，不自动截断或改写科研数据

定制封面在复制第1页空白框架、添加标题后调用`academic_components.cover_metadata(slide, theme, presenter='XXX', report_time='XXX')`，不要直接复用历史“只标题”封面。保留原组件组、边框、装饰及配色；时间框来自同套原封面的辅助文字对象，替换示例内容。返回对象均可编辑，并带`academic-source`来源记录；重复调用会报错，避免叠加两套信息。姓名或日期过长时按源组件调整宽高并实际预览，不删除字段。

四套风格的`theme.text`与`theme.muted`默认均从风格配置读取`000000`。普通文字、图注、来源及页码都用黑色；`muted`仅为兼容字段，不再使用灰色字体。定制脚本也应将`INK`、`MUTED`设为`000000`，不要复用历史脚本的灰蓝色。保持标题蓝、重点红、深色底白字；不要对整页图片或非文字对象执行灰色替换。

定制脚本在完成当前页的文字、字体、来源及页码后执行`highlight_slide(slide, theme, keywords)`；导入自`academic_native`，`theme.style`须为当前风格。用于单个对象时调用`highlight_text(shape, keywords, theme)`，返回已命中的词语集合；跨多个run的短语也能保留原格式。把页标题、来源和页码命名为上述保留名称，避免误标红。后续不要再次用整段颜色覆盖已标红的片段；保存后检查每个内容页实际存在红色文字。

基础生成器的`panels`和`flow`会按同组内容估算合适高度，避免短内容撑成通栏高框；这只是排版起点，不保证所有页面疏密合理。纯文字很短、图表和讲解长度差异较大或主体仍显单薄时，改用定制脚本，按内容设置图文宽度、字号、横/竖布局及对齐位置，不靠空框或重复总结填满画布。

定制脚本可用`content_area(page)`取得取消未用上下条带后的正文范围。`base`应只固定标题/模板，单独按需添加`lead`；`finish`应只处理页码、来源及备注，不能无条件添加`takeaway`。直接调用`card`时传入的尺寸仍按原样保留，应由作者根据内容调整。调用`item_list(..., spacing='spread')`只用于确有等距对齐需求的图文对应布局，默认`auto`保持自然条间距。

定制脚本可导入`academic_generate.clone_slide`，从`assets/shells/style-N.pptx`的封面/目录/正文（第1/2/3页）复制框架，添加任务所需原生对象，最后移除三个母版示例页。保留原始主题和图片关系。精确复用复杂版式时读取`assets/style-library.json`中的`reference_deck`和`source_slide_roles`，在工作副本修改源页，不修改资产原件。

分区边框/标题装饰、页内标记与箭头必须通过`academic_components`或`academic_native.copy_object`复制本风格原模板对象，不调用`add_shape`/`add_connector`新建近似组件。可修改尺寸、形状、方向、文字及编号格式；保留原稿细节与来源记录。不存在合适来源时使用无框布局，不静默合成替代品。自定义脚本先调用`set_theme_fonts`，所有新文本用`apply_font`或`write_text(..., role='body'/'title')`设置角色。调用`clear_template_page_numbers(prs)`后使用`page_number`，不要保留双页码。组件API与示例见[组件规范](components.md)。

旧`scripts/local_generate.py`保留为不套模板的简易兼容工具，支持16:9/4:3；新任务默认使用academic_generate.py。`workflow.json`仍描述本地规划、生成、验证、交付，不包含云端提交。

## 验证

字体容量估计只能提前拒绝过长内容，不能替代渲染。Windows可用PowerPoint COM打开工作副本、`SaveAs(pdf_path,32)`导出PDF，关闭该副本而不退出用户的PowerPoint会话。逐页及整套缩略图核对标题、正文末行、图片边缘、表格、页脚和疏密；检查上下句是否有独立价值、主图是否过小、空框及空白列是否占据主体。内容偏少时先重排，再决定是否补充论文中必要的证据；不增加无关文字凑版面。
