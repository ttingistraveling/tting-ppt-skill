# 顶刊学术风科学插图生图指南（Nature / Cell / PyMOL，按需加载）

当 PPT 主题为生物医药、结构生物学、药物研发、材料化学或硬核学术答辩，且用户选用**学术风（Nature / Cell / PyMOL）**时加载本指南。

## 1. 两类核心学术画风

### A. Nature / Cell 顶刊机理与概念图风格
- **适用**：封面主视觉、细胞/信号通路、多尺度递送/催化机制、旧方案 vs 新方案对比示意图。
- **视觉要点**：
  - 干净纯白背景（`pure white #FFFFFF background`），方便 `multiply_onto_paper` 无缝融纸或置入纯白卡片；
  - 哑光细腻质感（matte editorial scientific illustration），柔和环境光遮蔽（soft ambient occlusion），**严禁廉价高光塑料 3D 反光或霓虹发光**；
  - 低饱和协调科研配色（贴合当前 PPT 色盘主色与撞色，不超过 3–4 种主色）；
  - **纯视觉无文字构图**（文字统一回 PPT 用原生双字体添加；注意传给生图工具的 Prompt **必须采用 100% 纯正向描述**，切勿写入反向否定触发词以免激活交叉注意力反画出伪标签）。

### B. PyMOL / ChimeraX 3D 分子与蛋白渲染风格
- **适用**：蛋白口袋、配体结合构象、大环肽/小分子对接、纳米颗粒/晶体结构主视觉。
- **视觉要点**：
  - 蛋白骨架采用半透明浅灰/淡蓝分子表面（translucent molecular surface）叠加清晰螺旋/折叠卡通彩带（ribbon / cartoon representation）；
  - 核心配体/活性位点用鲜明克制的球棍模型（ball-and-stick）以当前色盘强调色点睛，辅以极细虚线氢键/相互作用提示；
  - 正交或轻微景深视角、纯净白底、哑光射线追踪质感（PyMOL ray-traced matte studio lighting），纯几何与分子形态呈现（文字标注统一在 PPT 层叠加）。

## 2. 即用型纯正向英文 Prompt 骨架（按课题替换 `{...}`，遵循纯正向防反噬规范）

- **Nature / Cell 机理图模板**：
  > `Publication-grade pure visual scientific artwork in the style of Nature and Cell journal figures, depicting {CORE_BIOLOGICAL_OR_CHEMICAL_MECHANISM} solely through clean biological forms and physical shapes. Smooth matte vector-3D hybrid rendering with soft ambient occlusion, restrained low-saturation editorial palette ({PRIMARY_COLOR} and {ACCENT_COLOR}), balanced focal composition surrounded by a 15% clean breathing margin on an unblemished solid pure white #FFFFFF background.`

- **PyMOL 3D 蛋白/分子渲染模板**：
  > `High-resolution structural biology molecular visualization in PyMOL and ChimeraX ray-traced studio style, depicting {PROTEIN_AND_LIGAND_INTERACTION} purely as clean three-dimensional molecular geometry. Semi-transparent pale molecular surface enclosing smooth secondary-structure ribbons in muted {PRIMARY_COLOR}, with the focal ligand rendered in crisp {ACCENT_COLOR} ball-and-stick and delicate dashed hydrogen-bond lines. Soft matte studio lighting, subtle depth of field, centered with generous clean breathing whitespace on a solid pure white #FFFFFF background.`

## 3. 嵌入与虚化背景规范
- 置入纸底时调用 `multiply_onto_paper()` 消除白底补丁；
- 作为全套虚化背景母图时直接传给 `add_blurred_backdrop(..., anchor="right", fade_start=0.52–0.56)`；
- 若生图调用失败或限额耗尽，按 `SKILL.md` 规定立即告知用户并让其选择「给中英双版 Prompt」或「改用矢量代码绘制」。
