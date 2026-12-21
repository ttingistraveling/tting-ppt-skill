---
name: tting-ppt-skill
description: 规划、制作、美化与迭代高级展演型 PPT（`.pptx`），适用于学术汇报、研究答辩、项目提案、方案汇报与数据报告。支持从论文 PDF、文档、数据、一句话主题或已有 `.pptx` 出发，完成叙事规划、自动配色排版、按需生图配图及代码质检与渲染验收。
---

# 高级展演型 PPT 规划与美学设计体系

**用户当前明确要求与最新文件永远优先于本技能**；围绕同一份 PPT 的改字、调版、补图直接推进，不反复重问已确认偏好。

## 1. 工作流路由

| 输入类型 | 执行策略 |
|---|---|
| **实质素材（论文 PDF / 文档 / 大纲 / 数据）** | 先执行第 0 步内容分析器（[content-analyzer.md](references/content-analyzer.md)）：含 PDF/多文件先跑 `scripts/analyze_workspace.py` 盘点骨架、数据与 Tier-1 原图页码；**先聊透，再动工（叙事脚本优先于视觉出稿）**——学术类按因果链（**说明问题 → 分析问题 → 回顾解法 → 提出解法 → 实验结果 → 实验结论 → 主要参考文献 → 独立致谢**），**产品/工具/Skill 介绍类必含「快速上手 / 使用方式」页（痛点 → 架构与原理 → 特色能力 → 快速上手与指令示例 → 场景交付 → 总结展望 → 独立致谢/Q&A 终屏）**，按需裁剪；先与用户对齐逐页「核心论点 → 因果推导链路 → 必需证据图/辅助图形 → 跨页衔接」，**严禁只对齐外壳就急着写代码出稿**，防止跳步、跨节剧透或平铺总结框 |
| **修改已有 `.pptx` 或指定页** | 以最新文件为唯一基底，**锁定用户指定图片与强调文字**，局部微调不重做整套；**逐页迭代时每次只单独输出该单页 `.pptx`**，全部定稿后再一键合并终稿 |
| **仅一句话主题或模糊想法** | 给逐页结构草案与推荐色盘，仅追问 1–2 个关键缺口（[conversation-planning.md](references/conversation-planning.md)） |
| **继续做剩余页** | 沿用本套色盘与统一虚化背景，连续两页不重复版式骨架 |

## 2. 核心审美硬红线（当代艺术画册基调 × 代码防呆）

> **全局审美基调（贯穿所有配色与主题）**：遵循**当代艺术画廊美学**——留白即构成（拒绝塞满画布）、非对称画册平衡（主次体量反差、连续页不复读）、画廊级装裱（把图表与插画当作展品呈现，零廉价装饰）。

### A. 文案与信息密度（零 AI 痕迹）
- **四类 AI 句式零容忍**：禁中点 `·` 拼接；禁 `XXX：XXXX` 冒号贴标签（仅封面名片、尾页链接、出处及比值/公式豁免）；禁 `为什么 / 为何 / 如何` 设问发语（标题与小标一律陈述句或名词短语）；禁元叙事旁白（如 `瓶颈引出`、`承上启下`、`本页总结`）。
- **极简短句 × 零备注（严禁任何颜色的“小标题 + 解释小字”双行套娃）**：每条仅留 **1 个核心短句**并独立分行，**严禁先写一句小标题、再在下面补一行解释小字（无论灰色还是黑色，`lint` 已硬拦截）**；删除一切解释性备注、Logo/图下冗余分工说明与 PPT 自我说明。
- **页眉与结论解耦**：页眉只做 **4–10 字纯黑导航短标题**（不标红、**绝不加任何顶部小眉标**）；核心判断统一下沉至页底无标签结论框。

### B. 配色、字体与字号（优先用 `ppt_toolkit.py` 默认锁死）
- **配色**：用户指定主色用 `build_custom_palette(hex)`；未指定时调用 `pick_palette_for_content(主题)` 从 **9 套参考配色**按内容自动匹配（灰绿高级体系优先配 **Claude 橙 `#D97757` / 深字 `#C25632`** 作强调色，**禁用发黄强调色**，全套图标、漏斗、甘特图、分隔线及 3D 渲染素材均须统一去黄）。同组编号单色统一，**严禁红配绿**（代码已自动防呆）。
- **双字体 × 自动拆 run × 全局加粗 × 偶数 pt × 实质重点高亮**：中文选 `set_font_mode("songti")`（默认宋体）或 `set_font_mode("yahei")`（微软雅黑），**英文与数字一律 `Times New Roman`**（PPTX 文本框由 `ppt_toolkit.py` 自动拆分为独立 `en-US` / `zh-CN` run 以杜绝 WPS/Mac 回落；**自绘 PNG 流程图与图表也必须做中英混排渲染**，严禁英文数字用中文字体糊弄）；标题与正文**默认纯黑 `#141414` + 全局加粗**（仅右下角 `≤ 14pt` 斜体深灰 `#4A5256` 文献出处不加粗）；**强调色（`palette.accent` / `highlight=True`）必须忠于本页真正的实质核心重点（如关键技术破局点、核心创新模块或核心数据），严禁不经内容判断就机械“默认标红最后一项/末步”**——重点在中间就亮中间，各步平等就全员统一不强行标亮；上下标用 `_{sub}` / `^{sup}` 写原生 OOXML。字号一律**偶数 pt**：正文 `≥ 18pt`（紧凑卡片 `≥ 16pt`），卡片小标题 `≥ 正文 + 2pt`，结论框 `20pt`，封面名片 `≥ 20pt`。

### C. 装裱、版式与零冗余装饰
- **双档位任选（确认单中标明，全套严格统一）**：`framed`（柔弧质感框体，默认，21 款风格 **Part 内统一、跨 Part 轮换**；**框内严禁再套纯色小框、描边小文本框或短粗装饰横线**）或 `frameless`（极简无框画册，砍掉常规卡片边框、白底图正片叠底融纸、右上轻量章节导航）；**无论哪档，结果页与核心判断页底部必用克制焦点框（`add_takeaway_contrast`，高 `≥ 0.68"`）收束结论**。
- **绝对禁用装饰与生硬边框**：**严禁高亮卡片使用生硬黑色/深墨绿边框**（改用与强调色和谐过渡的柔和浅色细框，如 `#E2A893`）；**严禁对非流程/并列关系模块滥用箭头**，也严禁全套千篇一律复用呆板的实心三角形楔形（真实流程处改用极细开口折线箭头或横向里程碑时间轴图，非流程并列卡片靠编号与留白自然分层）；严禁左侧装饰竖条/竖杠、严禁短粗装饰横线、严禁骑边无字色坨（`pill_top`/`pill_bottom`）、严禁伪进度条、严禁无边框纯色灰底块、全局零默认阴影。
- **逻辑驱动版式**：
  - 优先调用 `add_card_with_text` 一步完成卡片与文字（自动偶数 pt、小标题 +2pt、上下左右居中）；
  - **背景/文献综述页**：严禁跨节剧透，须按「流行病学证据图 → 现有疗法/靶点/痛点 → 新靶点需求 → 目标靶点」逐环推进；废除四点时间轴，改为 **2–3 幅原文真图并排 + 每图 1 句结果短句与出处 + 底部结论框**；
  - **宽幅复杂原图/架构图**：给足 **65%–75% 主画幅**，严禁硬塞小扁框；**窄栏位严禁硬塞超高密度综述大图**，优先裁取信息聚焦、字号清晰的单一原理子图；自定义路线图与散点图内投影等效字号须足够大（拒绝蚂蚁字）；
  - **技术路线页**须体现真实输入/输出数据流与真实闭环（严禁假闭环与复读标题）；**科研筛选验证**优先用科学机制插画与真实曲线（仅商业/漏斗转化场景用 `add_3d_funnel`），**阶段进度安排**优先用横向串联流程轨替代僵硬甘特表格；
  - **封面与目录彻底分离**：封面极简画册构图（**主标题上方严禁放“某某答辩/汇报”小眉标，底部不放 `01/02/03` 目录条**，正式汇报目录独立成第 2 页；仅保留主标题 + `≥ 20pt` 名片 + 右侧定制主视觉，**禁贴论文截图**）；学术答辩可在终屏前附独立「主要参考文献」页，**总结展望与致谢/Q&A 必须彻底分离成独立终屏（优先调用 `add_standalone_qa_slide`，严禁混在同一页，`lint` 已硬拦截）**。

### D. 主动调用生图工具绘制内容插画、留白主题装点 & 统一虚化背景
- **三档画风选择（制作前确认单中标明，未指定时按主题自动推荐，内容插画与留白装点均走同一选定画风）**：
  - **学术风（Nature / Cell / PyMOL，硬核科研首选）**：顶刊机理图或 PyMOL / ChimeraX 3D 蛋白/分子渲染，哑光柔和光照、纯白底无文字乱码（见 [scientific-illustration.md](references/scientific-illustration.md)）；
  - **手绘风（编辑部纸感手绘）**：低饱和纸感钢笔线条与淡彩块面（见 [anthropic-illustration.md](references/anthropic-illustration.md)）；
  - **当代艺术构成风**：色域平涂、版画或剪纸几何抽象意象，适合创意提案、人文与画册级封面/留白装点。
- **生图工具与代码绘图的严格分界（硬红线）**：
  - **允许代码绘制**：精确数值图表（柱/折/散点/分布图）与纯文字技术路线/架构流程图（保证坐标精准与中文零乱码）；
  - **严禁代码手搓概念简笔画**：凡涉及生物分子、蛋白口袋构象、筛选机制、SPR 传感、细胞或实验装置等**概念示意图**，严禁用 Python PIL / PPT 几何圆圈与线条凑数，必须调用 `image-generator` 生成 **Nature / Cell / PyMOL / BioRender 级无文字纯白底学术插画**，再由代码装裱加字。
- **优先调用内置生图工具**（如 `image-generator` / Gemini 生图工具）按「首尾丰满、内页克制」节奏铺设视觉：
  1. **封面与独立致谢 / Q&A 终屏（元素更丰满、首尾呼应）**：围绕课题核心对象生成干净无文字的主题主视觉与丰满装点元素，占据留白视觉焦点区（同时可作为全套右置虚化背景母图，封面 `opacity=0.16–0.20`、内页 `0.10–0.12`）；
  2. **正文内页留白区主题装点（点到为止、绝不压字）**：在每页空白边缘/角落，用同一画风生成的轻量主题元素或淡化虚化背景融纸点缀（`multiply_onto_paper`），与正文保持安全呼吸距；
  3. **机理对比 / 概念拆解 / 缺图页（优先绘制）**：遇到「旧方案 vs 新方案」、核心原理或素材无图页，主动调用生图工具绘制贴合内容的插图。
- **生图失败 / 限额耗尽处理协议（强制执行）**：若生图工具调用失败（如**额度耗尽、403/网络受限或当前环境无生图工具**），**严禁静默降级或拿纯文字框/论文截图凑数**；必须先明确告知用户失败原因，并询问用户选择：
  - **A. 输出对应画风可直接复制的中英双版生图 Prompt**（含画幅与白底融纸要求），由用户外部生成后发回嵌入；
  - **B. 由助手改用高清矢量代码绘出精致科学示意图 / 克制几何装点**后继续成稿。

### E. 全页及局部均必有真实视觉图（严禁任何区域纯文字堆叠）
- **不仅整页要有图，任一子栏/卡片区都禁止沦为纯文字堆叠或空洞四字口号框**，每一逻辑块都应由真实实验图、真实数据分布图、分子组装/切分图或科学机制矢量图承载：
  - **Tier 1（首选）**：论文/PDF 原图 `≥ 300 DPI` 单裁去杂边，按原图长宽比匹配卡片，**每幅实验图配 1 句直述结果的短句** + 斜体出处；
  - **Tier 2（次选）**：全标数矢量图表（柱/折/散点/发散条/2.5D 漏斗/甘特图）；
  - **Tier 3（仅作辅助）**：`add_mini_flow` / `add_paired_contrast` 只能配合真图或手绘示意图，不能单独撑页。

## 3. 构建、输出隔离与质检收口

1. **输出目录隔离（严禁写入技能目录）**：统一调用 `save_presentation(prs, "xxx.pptx")` 保存至独立输出目录（默认自动创建桌面 `~/Desktop/ppt-output`，无桌面回落 `~/ppt-output`，支持环境变量 `TTING_PPT_OUTPUT_DIR` 覆盖；向技能目录写入会被自动拦截重定向）。
2. **先 `lint` 清零，再 `preview` 终检**（CLI 已内置自动探测含 `python-pptx` + `Pillow` 的 Python 解释器；运行自定义生成脚本前可用 `python3 scripts/ppt_toolkit.py which-python` 获取可用解释器路径，或执行 `python3 -m pip install -r requirements.txt`）：
   ```bash
   PYTHONDONTWRITEBYTECODE=1 python3 scripts/ppt_toolkit.py lint <deck.pptx>
   PYTHONDONTWRITEBYTECODE=1 python3 scripts/ppt_toolkit.py preview <deck.pptx> <preview_dir>
   ```
   先跑毫秒级 `lint` 清零全部 `❌`/`⚠️`，再跑 `preview` 肉眼抽查/逐页确认渲染 PNG 无偏位、压字与留白失衡后交付。

## 4. 按需查阅的专题参考（只读当前任务分支所需文档）

| 场景 | 参考文档 |
|---|---|
| 多文件/论文第 0 步分析与因果链 | [references/content-analyzer.md](references/content-analyzer.md)、`scripts/analyze_workspace.py` |
| 调用 `ppt_toolkit.py` 查函数签名 | [references/toolkit-api.md](references/toolkit-api.md) |
| 从零规划大纲或模糊主题 | [references/conversation-planning.md](references/conversation-planning.md) |
| **纯英文 Anthropic 编辑部风格** | [references/anthropic-editorial.md](references/anthropic-editorial.md) |
| 学术风生图 Prompt（Nature / Cell / PyMOL） | [references/scientific-illustration.md](references/scientific-illustration.md) |
| 手绘风生图 Prompt（编辑部纸感手绘） | [references/anthropic-illustration.md](references/anthropic-illustration.md) |
| 论文裁图、多子图、公式与序列 | [references/paper-figures-and-formulas.md](references/paper-figures-and-formulas.md) |
| 动态色盘选型与基础版式库 | [references/visual-language.md](references/visual-language.md) |
| 去框化构成、现当代艺术装饰与避坑正反例 | [references/graphic-structure-and-decoration.md](references/graphic-structure-and-decoration.md) |
| 编辑部去框构图与 16:9 横版转译案例 | [references/sec-layout-study.md](references/sec-layout-study.md) |
| 数据图表选型与播放可读性检查 | [references/charts-and-readability.md](references/charts-and-readability.md) |
| 方法、机制与公式页精简正反例 | [references/concise-method-slides.md](references/concise-method-slides.md) |
