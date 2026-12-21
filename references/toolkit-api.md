# `scripts/ppt_toolkit.py` API 速查表

在生成或重构 PPT 时直接 `from scripts import ppt_toolkit as tk`（或 `import ppt_toolkit as tk`），无需通读源码即可调用以下全套去阴影、双字体（宋体 + Times New Roman）、纯黑清晰排版原语。

## 1. 色盘与画布初始化

- `pick_palette_for_content(topic_or_text="", primary_hex=None) -> Palette`: **推荐配色入口**——若用户指定 `primary_hex` 自动走 `build_custom_palette`，否则按内容从 9 套参考配色（`burgundy_dignified` 酒红庄重 / `slate_restrained` 石板克制 / `emerald_steady` 墨绿沉稳 / `sage_refined` 灰绿高级 / `violet_pro` 深紫专业 / `cobalt_strategy` 青蓝商策 / `charcoal_rational` 炭灰理性 / `ochre_warm` 赭棕温润 / `olive_pragmatic` 橄榄务实）自动匹配；兼容原有 7 套色盘（含 `anthropic_editorial`）
- `set_font_mode(mode="songti")`: 全局字体档位——中文选 `"songti"`（默认，宋体）或 `"yahei"`（微软雅黑），**英文与数字统一 `Times New Roman`，全局默认加粗**（`≤ 14pt` 斜体文献出处自动不加粗）；纯英文 Anthropic 风格可选 `"english_anthropic"`
- `build_custom_palette(primary_hex, warm_paper=True) -> Palette`: 根据用户指定主色自动推导低饱和协调色盘（`surface_hi` 自动锁定强调色同色系极浅暖白，零红配绿）
- `new_presentation() -> Presentation`: 创建 16:9 (`13.333 × 7.5 in`) 空演示文稿（清零默认作者元数据）
- `save_presentation(prs, path_or_name, out_dir=None) -> str`: **推荐保存入口**——自动去阴影并落盘至独立输出目录（优先 `$TTING_PPT_OUTPUT_DIR`，否则自动创建 `~/Desktop/ppt-output`，无桌面时回落 `~/ppt-output`），且自动拦截向技能目录内的写入
- `resolve_output_path(path_or_name, out_dir=None) -> str`: 解析中间产物/图片缓存路径至独立输出目录，杜绝污染技能目录
- `add_blank_slide(prs, palette) -> Slide`: 添加铺满 `palette.paper` 纸底的空白页
- `strip_all_shadows(prs)`: 全局清零默认主题投影（所有内置原语已自动调用）

## 2. 轻量布局网格与图文装裱（告别手算坐标）

- `content_box(has_takeaway=False, section_tag=False) -> (l, t, w, h)`: 返回页眉下方的安全内容区矩形（留足底部呼吸或重点条空间）
- `split_columns(box, ratios=(1, 1), gap=0.36) -> List[box]`: 将任意区域按比例水平切分为多栏（如 `(0.56, 0.44)` 图文黄金分割）
- `split_rows(box, ratios=(1, 1), gap=0.26) -> List[box]`: 将任意区域按比例垂直切分为多行
- `place_picture_fit(slide, img_path, l, t, w, h, palette=None, pad_plane_hex=None, padding=0.14, caption=None, citation=None)`: 等比缩放不拉伸地居中置入图片，可选 `≥16pt` 黑字标题与 `12pt` 斜体出处

## 3. 页眉、文本与柔弧质感构件（支持 `framed` 框体版 / `frameless` 无框画册版）

- `add_header(slide, title, palette, page_num=None)`: 经典导航页眉（`26pt` 偶数、**4–10 字纯黑概括短标题**，默认锁死不标红、**彻底无小眉标** + 右上纯黑页码 + 全宽 `0.75pt` 极细基准线）
- `add_editorial_header(slide, title, sections, active_section, palette, page_num=None)`: **无框画册版专属页眉**——左侧 `24pt` 纯黑短标题 + 右上轻量章节进度导航 + 页码 + 全宽 `0.75pt` 极细基准线
- `add_editorial_footer(slide, takeaway, citation, palette, highlight_phrase=None, font_pt=18.0)`: **无框画册版底脚**（仅用于无强结论的过渡/说明页）；**凡包含全页核心重点结论句的页面，即使在无框版中也优先用细边框柔弧焦点框（`add_takeaway_contrast(..., mode="light")`，零左竖条）框出重点结论，右侧配 `12pt` 无框斜体出处**
- `add_textbox(slide, l, t, w, h, text_or_runs, size_pt=18.0, color_hex="#141414", bold=None, italic=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.22)`: 双字体文本框，**默认纯黑 `18pt` 偶数加粗**（自动规整为偶数 `pt`，`≤ 14pt` 斜体出处自动不加粗），自动解析 `_{sub}` / `^{sup}` 为原生 OOXML 上下标
- `add_badge_circle(slide, left, top, size, text, fill_hex, font_pt=16.0, text_hex="#FFFFFF")`: **内嵌文字圆标**（编号直接写进圆标形状本身，完美居中且零重叠告警）
- `APPROVED_CARD_STYLES` / `pick_part_card_style(part_index=0, seed=None, exclude=()) -> str`: **21 款精选柔弧质感框体库**，按 Part 选定 1 款，确保**同一 Part 与同一页内风格完全统一**
- `add_card_with_text(slide, l, t, w, h, title, body, palette, variant="layered", highlight=False, body_pt=16.0, title_pt=None, center=True, badge_text=None) -> (il, it, iw, ih)`: **推荐一站式卡片助手**——一步完成画框 + 排字，自动保底偶数 pt（正文 `≥ 16pt` 纯黑、小标题 `≥ 正文 + 2pt` 加粗）、上下左右居中，支持传短句列表自动分段，兼容全部 21 款框体（含 `soft_band` 眉带 `18pt` 居中）
- `add_textured_card(slide, l, t, w, h, palette, variant="layered", highlight=False, radius=0.10, tag_text=None, badge_text=None) -> (il, it, iw, ih)`: 底层框体渲染（仅当卡片内放图片或图表时调用；放文字优先用 `add_card_with_text`）
- `add_hairline(slide, x1, y1, x2, y2, color_hex, weight_pt=0.75, dashed=False)`: 极细分割线

## 4. 全套虚化背景、醒目重点条与章节/收尾页

- `add_blurred_backdrop(slide, img_path, palette, anchor="right", opacity=0.11, blur_radius=4.8, fade_start=0.56, fade_end=0.94, tint_strength=0.18, cache_path=None)`: **内容定制虚化边缘背景图**（取自本套论文/项目无文字真实主视觉，**默认铺设至全套每一页**，封面 `opacity=0.18`、内页 `opacity=0.10–0.12`；传 `cache_path` 全套高速复用；使用虚化背景时不再叠加 `add_art_accent`）
- `make_blurred_backdrop(img_path, palette, out_path, ...) -> str`: 预生成 16:9 虚化边缘背景 PNG
- **精炼结论卡（按需使用，严禁一根竖线 + 无边框纯色条）**：
  - `add_takeaway_contrast(slide, summary_text, palette, top=6.38, left=0.72, width=11.89, height=0.70, mode="light", highlight_phrase=None, font_pt=20.0)`: `mode="light"` 为**自动保底高度 `≥ 0.68"` 的细边框柔弧白底卡 + 强调色微圆点 + 偶数 `20pt`（保底 `≥ 18pt`）加粗重点结论**（零左竖线与无边框纯色条）；`mode="dark"` 为深色满铺反白（仅限关键转折页点睛，每套 0–1 页）
  - `add_takeaway_side_card(slide, l, t, w, h, label_text, summary_text, palette, card_style="nested")`: 侧栏重点锚点卡（传 `label_text=None` 即无标签模式）
  - *(旧接口 `add_takeaway_kelly` 仅作向后兼容保留，新稿禁用四字标签)*
- `add_split_dark_panel(slide, palette, side="left", ratio=0.50, bg_hex=None) -> (dark_box, light_box)`: **50/50 全幅深色撞色分栏**（默认用 `palette.primary` 满铺半屏反白，每套限 1–2 个关键转折页）
- `add_split_showcase_panel(slide, box, palette, left_ratio=0.40, gap=0.38, panel_hex=None, card_style=None) -> (left_box, right_inner_box)`: **40/60 左无框论点 + 右嵌入式哑光展板**（右侧浅灰底托嵌纯白展示卡）
- `add_accent_bullets(slide, l, t, w, h, items, palette, font_pt=18.0, dot_hex=None, text_hex="#141414", highlight_indices=())`: **强调色实心小圆点列表**（`0.11"` `palette.accent` 圆点 + 纯黑/反白短句，每页限 3–5 条）
- `add_section_divider(slide, section_num, title, palette, subtitle=None, outline_items=None, active_index=0, tone="warm_gray")`: 非对称画册章节扉页（默认 `tone="warm_gray"` 深一档哑光暖灰底，可选 `"deep_primary"` 或 `"paper"`；`subtitle` 保持 `None`）
- `add_standalone_qa_slide(slide, palette, title="感谢聆听", qa_label="Q & A", subtitle_lines=None, hero_img_path=None, ...)`: **推荐独立致谢 / Q&A 终屏**——与封面左文右图首尾呼应，严格与「总结与展望」分离（`lint` 已硬拦截总结与 Q&A 混页）
- `add_closing_qa_slide(slide, header_title, contributions, outlook_items, palette, card_style="soft_band", dark_mode=False, ...)`: *(旧版合并型终屏，仅作兼容保留；新稿须将总结展望与独立 Q&A 终屏拆成两页)*
- `add_cover_visual(slide, l, t, w, h, palette, motif="ranking_funnel")`: 无生图工具时的课题语义纯矢量封面主视觉（可选 `"ranking_funnel"` / `"molecular_network"` / `"layered_strata"` / `"trajectory_curve"`）
- `add_anthropic_staircase_decor(slide, corner="bottom_right", color_hex="#141414", steps=4)`: 纯英文 Anthropic 封面签名黑色阶梯几何装饰
- `add_anthropic_black_closing(slide, title="Thank You", subtitle="Questions & Discussion Welcome", footer=None, accent_hex="#D97757")`: 纯英文 Anthropic 纯黑收尾终屏（与封面黑色阶梯首尾呼应）

## 5. 2.5D 立体漏斗、全标数图表与信息图原语

- `add_3d_funnel(slide, l, t, w, h, stages, palette, card_style="layered", title=None, cache_dir=None, highlight_index=None)`: **3 / 4 / 5 层 2.5D 哑光立体漏斗**（`stages`: 3–5 组 `(metric_str, concise_label)`，自动按主题色盘超采样渲染，数字精准居中于每层桶身，右侧仅留极简黑字标题、零灰色备注；仅在显式传 `highlight_index` 时标亮对应层）
- `add_grouped_bar_chart(slide, l, t, w, h, chart_title, categories, series, palette, max_val=None, y_unit=None, value_fmt="{:.1f}", card_style="layered")`: 柔弧质感框装裱的多系列分组柱图（**全柱顶标数**、纯黑文字、无顶部粗短横线）
- `add_horizontal_bar_chart(slide, l, t, w, h, chart_title, items, palette, max_val=None)`: 水平对比柱图（`items`: `(label, val, val_str, opt_hex)`）
- `add_diverging_bar_chart(slide, l, t, w, h, chart_title, items, palette, max_abs=None)`: 正负双向零轴柱图
- `add_line_chart(slide, l, t, w, h, chart_title, x_labels, series, palette, ...)`: 多系列折线/趋势图
- `add_scatter_chart(slide, l, t, w, h, chart_title, points, palette, ...)`: 二维散点 / 帕累托权衡图
- `add_architecture_flow(slide, l, t, w, h, stages, palette, feedback_label=None, card_style="layered", highlight_index=None)`: 3–5 阶段机理/系统拓扑流（统一质感框 + 单色内嵌数字圆标递进 + 极细开口箭头与干净断线闭环 + **仅按实质重点传 `highlight_index` 标亮对应阶段，禁机械末步标红** + 纯黑正文）
- `add_mini_flow(slide, l, t, w, h, nodes, palette, highlight_last=False, highlight_index=None)`: **横向 3–4 节点微流程链**（Tier-3 框内逻辑图，圆标编号 + 极细开口箭头连接 + 纯黑正文；仅按实质重点传 `highlight_index` 或 `highlight_last=True`）
- `add_paired_contrast(slide, l, t, w, h, pairs, palette, left_header="既有参考方案", right_header="本课题适配方案", card_style="layered")`: **左原文 → 右本课题适配对照链**（Tier-3 对照图，2–4 组 `(dimension_tag, left_text, right_text)` + 居中极细开口箭头桥接 + 纯黑正文）
- `add_radial_hub_list(slide, l, t, w, h, hub_value, hub_label, items, palette, card_style="nested", highlight_index=None)`: **圆环枢纽拆解图**（防折行大圆核心 + 右侧单色质感卡垂直居中黑字列表，**仅按实质重点传 `highlight_index`，禁默认机械标红最后一项**）
- `add_open_editorial_columns(slide, l, t, w, h, items, palette, card_style="layered", highlight_index=None)`: 质感柔弧多栏卡（全纯黑正文，仅在显式传 `highlight_index` 时高亮对应栏）
- `add_two_stage_cycle(slide, l, t, w, h, stage1, stage2, palette, card_style="layered")`: 两阶段耦合机制图（全纯黑正文）
- `add_milestone_timeline(slide, l, t, w, h, steps, palette, staggered=False, highlight_index=None)`: 水平编号节点时间轨（仅限严格按年份递增的里程碑，全纯黑正文；**文献综述页改用原文真图展陈**）
- `add_gantt_chart(slide, l, t, w, h, chart_title, columns, tasks, palette)`: 多阶段甘特进度轨
- `add_comparison_matrix(slide, l, t, w, h, col_headers, col_Notes, criteria_rows, palette, label_col_width=2.45, highlight_col=None)`: 实质状态对比矩阵（仅在显式传 `highlight_col` 时铺设高亮列底纹）
- `add_three_line_table(...)`: 原生三线表（仅用于纯参数/配置/元信息表，严禁用于数值对比）
- `add_sequence_or_code_block(..., font_size_pt=16.0)`: 细边框浅暖石色柔弧代码/序列卡片（偶数 `16pt`，无左侧竖线）

## 6. 原图提取、融纸与自动预览质检

- `crop_pdf_figure(pdf_path, page_index, crop_box_norm, out_path, dpi=320, blend_paper_hex=None)`: `≥300 DPI` 裁切 PDF 子图（`pymupdf` 不可用时在 macOS 自动回退原生 JXA `PDFKit` 320 DPI 渲染裁切；白底图放纯白卡片内传 `None`，放纸底传 `palette.paper` 自动正片叠底融纸）
- `multiply_onto_paper(img_path, paper_hex, out_path)`: 将白底图无缝正片叠底融纸
- CLI 一键预览与自动质检（`lint_deck` 自动扫描：**AI 中点 `·` 句式**、**`XXX：XXXX` 冒号贴标签（白名单豁免封面名片与公式）**、**`为什么/为何/如何` 设问发语**、**四字八股结论标签与元叙事旁白词**、**小标题+解释小字双行套娃**、**总结与致谢/Q&A 混页**、**浅灰正文色检测**、**非偶数 `pt` 字号与未拆分中英 run**、**左侧/短粗装饰色条与实心三角楔形滥用**、**卡片内文字贴顶/贴底偏位**、泄露元术语、Unicode 伪上下标、`<16pt` 小字、单字孤行、纵向溢出、图形压字、默认阴影残留、同页混搭框体、虚化背景与艺术微装点冲突、以及退役的 `double_rule` 纯字结语）：
  ```bash
  PYTHONDONTWRITEBYTECODE=1 python3 scripts/ppt_toolkit.py lint <deck.pptx>
  PYTHONDONTWRITEBYTECODE=1 python3 scripts/ppt_toolkit.py preview <deck.pptx> <out_dir>
  ```
