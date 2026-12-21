# tting-ppt-skill｜高级展演型 PPT 规划与美学设计 Skill

面向学术汇报、研究答辩、开题立项、项目提案与数据报告的高级展演型 PowerPoint（`.pptx`）设计与生成 Agent Skill。支持从论文 PDF、多文件工作区、实验数据、一句话主题或已有 `.pptx` 出发，完成**因果叙事重构 → 领域自适应大师配色 → 原论文高清裁图融纸 / 原生生图装裱 → 双字体精准排版 → 代码级 `lint` 与渲染终检**全流程交付。

**[下载最新版技能安装包（tting-ppt-skill.zip）](https://github.com/ttingistraveling/tting-ppt-skill/releases/latest/download/tting-ppt-skill.zip)** · [查看版本记录](https://github.com/ttingistraveling/tting-ppt-skill/releases)

> [!IMPORTANT]
> ### 客户端限定声明（仅推荐使用 Antigravity 与 Claude）
> **本技能限定仅推荐使用 Google Antigravity 与 Claude（Claude Code / Claude Desktop / Claude.ai）制作，不推荐使用 Codex。**
>
> - **推荐平台**：**Google Antigravity**、**Claude（Claude Code / Claude Desktop / Claude.ai）**
> - **不推荐 Codex（效果不佳）**：高水准展演型 PPT 高度依赖多轮叙事对齐、原生高审美生图调度（科学机理插图与编辑部纸感手绘）、版面留白呼吸感把控以及渲染图肉眼视觉终检。实测 Codex 受限于纯代码惯性与视觉审美短板，极易跳过生图模型用几何多边形硬拼廉价“伪手绘剪贴画”或排出死白失衡版面，整体出品效果明显不佳。因此本仓库**仅面向 Antigravity 与 Claude 维护和推荐**，不提供 Codex 安装支持。

---

## 核心特性

| 维度 | 设计与工程实现 |
| --- | --- |
| **当代艺术画册级审美** | 内置 `framed`（21 款柔弧质感框体，Part 内统一、跨 Part 轮换）与 `frameless`（极简无框微差色阶画册）双档装裱体系；全局零默认阴影、零廉价装饰竖条与套娃框 |
| **16 套领域自适应色盘** | 涵盖霍克尼生物医药、凯利×蒙德里安 AI 系统、莫兰迪人文、李禹焕矿物、瑞士国际商业、纯英文 Anthropic Editorial 等色盘，支持指定任意主色自动去黄推导协调色阶 |
| **原生双字体精准混排** | 中文默认宋体（`Songti SC`，可选微软雅黑）× 英文/数字 `Times New Roman`，底层自动拆分为独立 `zh-CN` / `en-US` OOXML Run 杜绝 WPS/Mac 字体回落；支持 `_{sub}` / `^{sup}` 原生上下标 |
| **因果叙事与原图矿藏盘点** | `scripts/analyze_workspace.py` 一键扫描文档骨架、CSV 数据及 PDF 论文 `Fig./Scheme` 页码；支持 `≥ 300 DPI` 单裁论文子图并正片叠底（`multiply`）无缝融入画册底纸 |
| **三档插画与全标数图表** | 支持学术风（*Nature* / *Cell* / PyMOL）、编辑部纸感手绘风、当代艺术构成风生图融合；内置分组柱图、水平/双向条形图、折线、散点、2.5D 哑光漏斗、拓扑架构流与三线表原语 |
| **代码级质检与预览闭环** | `ppt_toolkit.py lint` 毫秒级硬拦截 AI 八股句式（中点拼接、冒号贴标签、设问发语、双行解释套娃）、字号违规、单字孤行与图形压字；`preview` 一键输出 `1600px` 逐页 PNG 与总览样张 |

## 画册级版式与风格示意

![多元当代艺术画册级正例总览](references/preferred-multimaster-overview.jpg)

| 16:9 编辑部横版转译样张 | 精简方法与公式页样张 |
| --- | --- |
| ![16:9 横版转译样张](references/sec-editorial-preferred.png) | ![精简方法页样张](references/concise-method-preferred.png) |

---

## 安装与启动（仅限 Antigravity 与 Claude）

### 方式一：命令行一键克隆（Antigravity / Claude Code）

```bash
# Google Antigravity
git clone https://github.com/ttingistraveling/tting-ppt-skill.git ~/.agents/skills/tting-ppt-skill

# Claude Code
git clone https://github.com/ttingistraveling/tting-ppt-skill.git ~/.claude/skills/tting-ppt-skill
```

安装完成后安装 Python 排版依赖：

```bash
python3 -m pip install -r ~/.agents/skills/tting-ppt-skill/requirements.txt
# 若安装在 Claude Code，将路径替换为 ~/.claude/skills/tting-ppt-skill/requirements.txt
```

> **macOS 原生加速说明**：在 macOS 上，即使未安装 `PyMuPDF` 或 LibreOffice，`ppt_toolkit.py` 也会自动调用系统原生 `PDFKit` 完成 `320 DPI` 论文矢量级裁图，并通过 `qlmanage` 生成高清逐页预览图。

### 方式二：下载 Release 安装包（适配 Claude Desktop / Claude.ai / 手动安装）

1. 下载顶部 **[tting-ppt-skill.zip](https://github.com/ttingistraveling/tting-ppt-skill/releases/latest/download/tting-ppt-skill.zip)**。
2. 按所用客户端放置或上传：

| 推荐客户端 | 安装位置 / 导入方式 |
| --- | --- |
| **Google Antigravity** | 解压后将 `tting-ppt-skill` 文件夹放入 `~/.agents/skills/`（确保 `~/.agents/skills/tting-ppt-skill/SKILL.md` 存在） |
| **Claude Code** | 解压后将 `tting-ppt-skill` 文件夹放入 `~/.claude/skills/`（确保 `~/.claude/skills/tting-ppt-skill/SKILL.md` 存在） |
| **Claude Desktop / Claude.ai** | 在 `Settings → Capabilities → Skills` 中直接上传 `tting-ppt-skill.zip` |

---

## 复制一句话开始

**从论文 PDF / 开题报告制作学术答辩 PPT**

> 请用 `tting-ppt-skill` 读取当前文件夹下的论文 PDF 和补充数据，先盘点高价值原图并给我一份逐页因果叙事确认单，采用学术风与经典柔弧装裱，确认后再生成答辩 PPT。

**从项目文档或大纲制作方案提案**

> 帮我根据这份项目方案文档做一套 12 页左右的立项汇报 PPT，主色希望偏沉稳灰绿配暖陶土橙，先对齐每页核心论点与图表组织方式。

**一句话主题快速构思**

> 我准备做一场 15 分钟的「大环肽药物筛选与结构优化」组会汇报，面向药学研究生，请先帮我规划逐页结构草案与推荐色盘。

**精修已有 `.pptx` 指定页面**

> 请基于桌面最新的汇报初稿 `.pptx`，保留第 4 页原有实验曲线图，把右侧大段文字重排成精炼对比结构并单独输出这一页供我确认。

---

## 标准工作流与内置工具链

1. **输出目录自动隔离**：所有生成的 `.pptx` 与预览缓存默认保存至 `~/Desktop/ppt-output`（可通过环境变量 `TTING_PPT_OUTPUT_DIR` 自定义），代码层硬拦截向技能目录内写入文件。
2. **工作区素材与论文原图盘点**：
   ```bash
   PYTHONDONTWRITEBYTECODE=1 python3 scripts/analyze_workspace.py <workspace_dir>
   ```
3. **自动排版质检（Lint）与高清渲染终检（Preview）**：
   ```bash
   PYTHONDONTWRITEBYTECODE=1 python3 scripts/ppt_toolkit.py lint <deck.pptx>
   PYTHONDONTWRITEBYTECODE=1 python3 scripts/ppt_toolkit.py preview <deck.pptx> <preview_dir>
   ```

## 目录结构

```text
tting-ppt-skill/
├── SKILL.md                      # 技能主入口规范与工作流路由
├── README.md                     # 项目说明与安装指南（限定 Antigravity & Claude）
├── requirements.txt              # Python 运行依赖清单
├── LICENSE                       # MIT 开源许可证
├── scripts/
│   ├── ppt_toolkit.py            # 双字体排版、16 套色盘、图表原语、PDF 裁图融纸与 lint/preview CLI
│   └── analyze_workspace.py      # 多文档大纲、CSV 数据与 PDF 原图页码盘点器
├── references/                   # 按需加载的专题审美与版式参考库
│   ├── content-analyzer.md       # 第 0 步因果叙事重构 SOP
│   ├── toolkit-api.md            # ppt_toolkit.py 全函数签名速查表
│   ├── conversation-planning.md  # 多场景叙事规划与逐页共创指南
│   ├── visual-language.md        # 动态色盘体系与核心版式母版库
│   ├── graphic-structure-and-decoration.md
│   ├── scientific-illustration.md
│   ├── anthropic-illustration.md
│   ├── anthropic-editorial.md
│   ├── paper-figures-and-formulas.md
│   ├── charts-and-readability.md
│   ├── concise-method-slides.md
│   └── sec-layout-study.md
└── tests/
    └── smoke_test.py             # 链接完整性、隐私洁净度与端到端生成/质检自测脚本
```

## 许可与说明

本项目代码与文档采用 [MIT License](LICENSE) 开源。生成演示文稿时请遵守所引用学术文献、图像资产及目标字体的原始版权规范；请勿将含个人隐私或未公开科研数据的源文件提交至公开仓库。
