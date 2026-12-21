# 纯英文 Anthropic 编辑部风格体系（按需加载）

仅当用户制作**纯英文演示文稿**并选用 Anthropic 编辑部风格时加载本指南（日常中文汇报无需读取）。

## 1. 字体与色盘初始化

```python
tk.set_font_mode("english_anthropic")          # Goga Bold 几何粗体标题 × Georgia 衬线正文
palette = tk.PALETTES["anthropic_editorial"]   # 暖纸底 #F5F3EC + 标志橙 #D97757 + 灰底分隔 #DEDBD1
```

## 2. 专属视觉规范与组件

- **标志橙圆点列表**：`add_accent_bullets(...)`，`#D97757` 实心圆点搭配纯黑/反白短句（每页 3–5 条）。
- **10 色固定顺序编号色板**：`ANTHROPIC_NUMBER_COLORS`（1 珊瑚 → 2 琥珀 → 3 橄榄 → 4 鼠尾草 → 5 蓝绿 → 6 石板蓝 → 7 靛蓝 → 8 梅紫 → 9 赤陶 → 10 深灰），顺序不可打乱且左右对照严格匹配。
- **双分栏变体**：
  - 50/50 深色撞色分栏：`add_split_dark_panel(...)`；
  - 40/60 左论点 + 右嵌入式展示板：`add_split_showcase_panel(...)`。
- **章节分隔与流程图**：`#DEDBD1` 哑光灰底章节扉页（`add_section_divider(..., tone="warm_gray")`）；流程图注释使用 `ANTHROPIC_FLOW_FONT`（`quano-regular`）。
- **首尾呼应**：封面配黑色阶梯装饰（`add_anthropic_staircase_decor`），终屏用纯黑反白收尾（`add_anthropic_black_closing`）。
- **手绘插画提示词**：配套手绘插画风格与生图规范见 [anthropic-illustration.md](anthropic-illustration.md)。
