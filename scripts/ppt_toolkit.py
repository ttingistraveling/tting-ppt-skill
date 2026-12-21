#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tting-ppt-skill: Core Presentation Visual & Typographic Toolkit
===============================================================
Provides deterministic, editorial-grade primitives for PowerPoint (.pptx) generation
optimized for Google Antigravity and Claude (Claude Code / Claude Desktop):
  1. Topic-adaptive artist palettes + automatic 4%-8% tonal surface planes (anti-sparse-desert)
  2. Dual-font OOXML writer (Chinese: Songti SC, Latin/Digits: Times New Roman) + real sub/superscripts
  3. Layout & grid helpers (`content_box`, `split_columns`, `split_rows`, `place_picture_fit`)
  4. De-boxed architectural primitives: borderless tonal planes, subtle 0.7pt hairlines,
     drafting grids, explicit V-head open arrows, Calder Bézier arcs, 3 takeaway variants,
     `add_architecture_flow`, `add_stepped_funnel`
  5. Editorial vector charts (`add_horizontal_bar_chart`, `add_diverging_bar_chart`,
     `add_grouped_bar_chart`, `add_line_chart`, `add_scatter_chart`) & native three-line tables
  6. High-DPI PDF figure cropping & seamless paper multiply-blending (for paper plots & generated illustrations)
  7. CLI slide renderer & QA linter (`python3 scripts/ppt_toolkit.py preview <deck.pptx> <out_dir>`)

Usage as CLI:
  python3 scripts/ppt_toolkit.py lint path/to/deck.pptx
  python3 scripts/ppt_toolkit.py preview path/to/deck.pptx /tmp/ppt_preview
  python3 scripts/ppt_toolkit.py which-python
"""

from __future__ import annotations
import argparse
import colorsys
import glob
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Tuple, Union

sys.dont_write_bytecode = True

def _candidate_pythons() -> List[str]:
    cands: List[str] = []
    env_py = os.environ.get("TTING_PPT_PYTHON", "").strip()
    if env_py:
        cands.append(os.path.expanduser(env_py))
    venv = os.environ.get("VIRTUAL_ENV", "").strip()
    if venv:
        cands.append(os.path.join(venv, "bin", "python3"))
        cands.append(os.path.join(venv, "Scripts", "python.exe"))
    cands.extend([
        "/opt/homebrew/bin/python3",
        "/usr/local/bin/python3",
        os.path.expanduser("~/.pyenv/shims/python3"),
        os.path.expanduser("~/miniforge3/bin/python3"),
        os.path.expanduser("~/miniconda3/bin/python3"),
        os.path.expanduser("~/anaconda3/bin/python3"),
    ])
    return cands


try:
    from PIL import Image, ImageChops, ImageEnhance, ImageFilter
    from pptx import Presentation
except ImportError as _imp_err:
    if __name__ == "__main__" and not os.environ.get("TTING_PPT_REEXEC"):
        _cur_real = os.path.realpath(sys.executable)
        for _cand in _candidate_pythons():
            if os.path.isfile(_cand) and os.access(_cand, os.X_OK) and os.path.realpath(_cand) != _cur_real:
                _probe = subprocess.run(
                    [_cand, "-c", "import PIL, pptx"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
                if _probe.returncode == 0:
                    os.environ["TTING_PPT_REEXEC"] = "1"
                    os.environ["PYTHONDONTWRITEBYTECODE"] = "1"
                    os.execv(_cand, [_cand, "-B", __file__, *sys.argv[1:]])
    raise ImportError(
        f"{_imp_err}. Install required dependencies with: python3 -m pip install -r requirements.txt"
    ) from _imp_err
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt


# ---------------------------------------------------------------------------
# 1. Aesthetic Palettes & Automatic Tonal Surface Plane Derivation
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class Palette:
    name: str
    paper: str          # Slide background warm/cool archival paper
    surface_a: str      # Primary tonal plane (4%-7% darker than paper, borderless)
    surface_b: str      # Secondary tonal plane (subtle cool/sage/sand shift)
    surface_hi: str     # Soft semantic highlight wash (e.g. achieved state / active row)
    hairline: str       # 0.65-0.75pt long divider line (low contrast, NEVER harsh dark blue)
    ink: str            # Primary body/title dark ink
    muted_ink: str      # Secondary label ink
    primary: str        # Core mechanism / primary accent
    accent: str         # Breakthrough / delta callout accent
    positive: str       # Verified / achieved check color


PALETTES: Dict[str, Palette] = {
    # David Hockney: Crisp biomedical, molecular discovery, clean innovation
    "hockney_bio": Palette(
        name="hockney_bio",
        paper="#F5F6F3",
        surface_a="#EAECE7",
        surface_b="#E3ECE9",
        surface_hi="#FAF0EC",
        hairline="#CFD5CE",
        ink="#1C2628",
        muted_ink="#5A686A",
        primary="#2B5B6C",
        accent="#CE5A47",
        positive="#356850",
    ),
    # Ellsworth Kelly x Mondrian: AI architecture, systems, mathematical order
    "kelly_ai": Palette(
        name="kelly_ai",
        paper="#F4F2EC",
        surface_a="#EAE6DC",
        surface_b="#E4E8EC",
        surface_hi="#FAEEEB",
        hairline="#D3CEC2",
        ink="#1A212B",
        muted_ink="#5C626B",
        primary="#224472",
        accent="#C84B31",
        positive="#38665A",
    ),
    # Giorgio Morandi: Humanities, social sciences, pedagogy, methodology (de-yellowed warm terracotta accent)
    "morandi_humanities": Palette(
        name="morandi_humanities",
        paper="#F6F2EA",
        surface_a="#ECE6DA",
        surface_b="#E6E9E2",
        surface_hi="#EFE3DD",
        hairline="#D6CFC2",
        ink="#241F1E",
        muted_ink="#68605B",
        primary="#5E3A43",
        accent="#D97757",
        positive="#556857",
    ),
    # Yayoi Kusama x Matisse: Creative pitch, interdisciplinary storytelling (de-yellowed celadon positive)
    "kusama_creative": Palette(
        name="kusama_creative",
        paper="#F6F3EB",
        surface_a="#ECE7DB",
        surface_b="#E5E8EE",
        surface_hi="#F2E5DC",
        hairline="#D5CEC0",
        ink="#191919",
        muted_ink="#5E5B55",
        primary="#224472",
        accent="#D44832",
        positive="#3D6862",
    ),
    # Lee Ufan: Materials, energy, hardware, earth & physical sciences
    "leeufan_mineral": Palette(
        name="leeufan_mineral",
        paper="#F3F2ED",
        surface_a="#E8E6DE",
        surface_b="#E2E7EA",
        surface_hi="#F8F1EA",
        hairline="#CFCBC0",
        ink="#1E2321",
        muted_ink="#5D6360",
        primary="#2B4C3F",
        accent="#B86B35",
        positive="#3F6070",
    ),
    # Swiss International: Finance, strategy, rigorous data reporting
    "swiss_business": Palette(
        name="swiss_business",
        paper="#F6F6F8",
        surface_a="#ECEEEF",
        surface_b="#E5E9EE",
        surface_hi="#F8EEEC",
        hairline="#D2D6DC",
        ink="#182230",
        muted_ink="#5A6675",
        primary="#1F3652",
        accent="#A84438",
        positive="#346357",
    ),
    # Anthropic Editorial: Pure-English decks (Goga Bold + Georgia, #D97757 coral, #DEDBD1 divider)
    "anthropic_editorial": Palette(
        name="anthropic_editorial",
        paper="#F5F3EC",
        surface_a="#DEDBD1",
        surface_b="#ECE9E0",
        surface_hi="#FBF5F2",
        hairline="#D5D0C3",
        ink="#141414",
        muted_ink="#5A5854",
        primary="#141414",
        accent="#D97757",
        positive="#5E7354",
    ),
    # --- 9 Curated Reference Palettes (同色系 + 撞色, auto-selected by content when unspecified) ---
    # 酒红庄重: 高管汇报、商业计划书、竞标提案
    "burgundy_dignified": Palette(
        name="burgundy_dignified",
        paper="#FAF7F7",
        surface_a="#F3E6E8",
        surface_b="#F3DFE3",
        surface_hi="#EDF5F3",
        hairline="#DECBD0",
        ink="#141414",
        muted_ink="#5E4F53",
        primary="#6B2737",
        accent="#2E7D6B",
        positive="#A6455A",
    ),
    # 石板克制: 周报月报、内控简报、流程导图
    "slate_restrained": Palette(
        name="slate_restrained",
        paper="#F6F7F8",
        surface_a="#EAECEF",
        surface_b="#E2E6EA",
        surface_hi="#FDF1E8",
        hairline="#CFD5DC",
        ink="#141414",
        muted_ink="#5A646E",
        primary="#34495E",
        accent="#D35400",
        positive="#6C7A89",
    ),
    # 墨绿沉稳: 战略复盘、企业内训、生物医药/生态（去黄：陶土珊瑚橙强调）
    "emerald_steady": Palette(
        name="emerald_steady",
        paper="#F5F8F6",
        surface_a="#E8F0EC",
        surface_b="#DDEBE4",
        surface_hi="#FCF2EE",
        hairline="#C9DBD2",
        ink="#141414",
        muted_ink="#4D6158",
        primary="#1E4D3B",
        accent="#C85A3A",
        positive="#3A7D5F",
    ),
    # 灰绿高级: 高端提案、品牌策略、材料能源（去黄：Claude 橙 #D97757 强调）
    "sage_refined": Palette(
        name="sage_refined",
        paper="#F6F7F6",
        surface_a="#E8ECEA",
        surface_b="#DBE2DF",
        surface_hi="#FDF3EE",
        hairline="#CBD4D0",
        ink="#141414",
        muted_ink="#53635E",
        primary="#2F4540",
        accent="#D97757",
        positive="#5A7A70",
    ),
    # 深紫专业: 咨询报告、行业分析、培训课件、方法论（去黄：暖陶土 #D97757 强调）
    "violet_pro": Palette(
        name="violet_pro",
        paper="#F7F6FA",
        surface_a="#ECE8F4",
        surface_b="#E2DCEF",
        surface_hi="#FDF3EE",
        hairline="#D4CCE4",
        ink="#141414",
        muted_ink="#5B546B",
        primary="#3B2E5A",
        accent="#D97757",
        positive="#6B5B95",
    ),
    # 青蓝商策: 商务提案、数据看板、项目汇报、AI系统
    "cobalt_strategy": Palette(
        name="cobalt_strategy",
        paper="#F5F7FA",
        surface_a="#E7EEF5",
        surface_b="#D8E2EE",
        surface_hi="#FDF3F0",
        hairline="#C9D6E4",
        ink="#141414",
        muted_ink="#506073",
        primary="#1F3A5F",
        accent="#E8927C",
        positive="#3D689E",
    ),
    # 炭灰理性: 财务报表、竞品分析、数据图表、实验评测
    "charcoal_rational": Palette(
        name="charcoal_rational",
        paper="#F6F7F8",
        surface_a="#E9ECEF",
        surface_b="#DCE1E6",
        surface_hi="#FAEEED",
        hairline="#CDD4DC",
        ink="#141414",
        muted_ink="#5A636E",
        primary="#2C3E50",
        accent="#C0392B",
        positive="#5D6D7E",
    ),
    # 赭棕温润: 品牌方案、年度总结、项目规划、人文社科
    "ochre_warm": Palette(
        name="ochre_warm",
        paper="#F8F5F2",
        surface_a="#EFE8E2",
        surface_b="#E8DFDA",
        surface_hi="#EDF2F8",
        hairline="#DCD1C9",
        ink="#141414",
        muted_ink="#665852",
        primary="#5D4037",
        accent="#34558B",
        positive="#8D6E63",
    ),
    # 橄榄务实: 运营复盘、项目进度、案例拆解
    "olive_pragmatic": Palette(
        name="olive_pragmatic",
        paper="#F7F8F3",
        surface_a="#ECEFE4",
        surface_b="#E5EAD8",
        surface_hi="#FAEEED",
        hairline="#D5DCC4",
        ink="#141414",
        muted_ink="#5C634C",
        primary="#4A5D23",
        accent="#C0504D",
        positive="#7A8C4F",
    ),
}

# Fixed 10-color Anthropic numbered sequence (1 Coral -> 2 Amber -> 3 Olive -> ... -> 10 Charcoal)
ANTHROPIC_NUMBER_COLORS: Tuple[str, ...] = (
    "#D97757",  # 1 Coral
    "#D4933E",  # 2 Amber
    "#7A8A47",  # 3 Olive
    "#5A8A6E",  # 4 Sage
    "#3E7E8A",  # 5 Teal
    "#4A6FA5",  # 6 Slate Blue
    "#5D5D9B",  # 7 Indigo
    "#8C587A",  # 8 Plum
    "#A85B48",  # 9 Terracotta
    "#4A4946",  # 10 Charcoal
)
ANTHROPIC_FLOW_FONT: str = "quano-regular"


def hex_to_rgb_tuple(hex_str: str) -> Tuple[int, int, int]:
    h = hex_str.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def rgb(hex_str: str) -> RGBColor:
    r, g, b = hex_to_rgb_tuple(hex_str)
    return RGBColor(r, g, b)


def build_custom_palette(primary_hex: str, warm_paper: bool = True) -> Palette:
    """Derive a harmonious low-saturation editorial palette from any user-specified hex color."""
    r, g, b = [c / 255.0 for c in hex_to_rgb_tuple(primary_hex)]
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    # Tame overly neon user colors into editorial pigment range
    s_prim = min(max(s, 0.25), 0.58)
    l_prim = min(max(l, 0.24), 0.42)

    def hls_hex(hh: float, ll: float, ss: float) -> str:
        rr, gg, bb = colorsys.hls_to_rgb(hh % 1.0, min(max(ll, 0.0), 1.0), min(max(ss, 0.0), 1.0))
        return f"#{int(rr * 255):02X}{int(gg * 255):02X}{int(bb * 255):02X}"

    paper = "#F5F3EC" if warm_paper else "#F5F6F8"
    surface_a = "#EAE6DC" if warm_paper else "#EAECEF"
    hairline = "#D3CEC2" if warm_paper else "#D0D5DC"
    accent_h = (h + 0.42) % 1.0
    # Strict de-yellowing guard: avoid yellow/mustard accent band (36°-72°, h in [0.10, 0.20])
    if 0.10 <= accent_h <= 0.20:
        accent_h = 0.045  # warm coral-terracotta
    pos_h = (h + 0.28) % 1.0
    if 0.10 <= pos_h <= 0.20:
        pos_h = 0.42  # sage/celadon
    return Palette(
        name="custom_user",
        paper=paper,
        surface_a=surface_a,
        surface_b=hls_hex(h, 0.90, 0.16),
        surface_hi=hls_hex(accent_h, 0.95, 0.28),
        hairline=hairline,
        ink="#141414",
        muted_ink="#5D6268",
        primary=hls_hex(h, l_prim, s_prim),
        accent=hls_hex(accent_h, 0.46, 0.56),
        positive=hls_hex(pos_h, 0.36, 0.38),
    )


_CONTENT_PALETTE_RULES: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    ("burgundy_dignified", ("高管", "商业计划", "竞标", "投融资", "路演", "executive", "pitch", "bid")),
    ("emerald_steady", ("战略", "生物", "医药", "药物", "蛋白", "分子", "靶点", "基因", "细胞", "生态", "内训", "bio", "drug", "protein", "clinical")),
    ("sage_refined", ("高端", "品牌策略", "材料", "能源", "碳", "硬件", "制造", "material", "energy", "luxury")),
    ("violet_pro", ("咨询", "行业分析", "培训", "课件", "方法论", "前沿", "理论", "consulting", "course", "research")),
    ("cobalt_strategy", ("商务", "提案", "看板", "项目汇报", "AI", "模型", "算法", "系统", "架构", "软件", "平台", "agent", "llm", "system")),
    ("charcoal_rational", ("财务", "报表", "竞品", "数据", "评测", "基准", "审计", "finance", "benchmark", "analytics")),
    ("ochre_warm", ("品牌方案", "年度总结", "年终", "项目规划", "人文", "社科", "教育", "文化", "历史", "annual", "humanities")),
    ("olive_pragmatic", ("运营", "复盘", "进度", "案例", "拆解", "落地", "实施", "operations", "case study")),
    ("slate_restrained", ("周报", "月报", "内控", "简报", "流程", "规范", "治理", "weekly", "monthly", "workflow")),
)


def pick_palette_for_content(
    topic_or_text: str = "",
    primary_hex: Optional[str] = None,
    default_key: str = "cobalt_strategy",
) -> Palette:
    """
    Auto-select a curated reference palette based on presentation topic/content when no color is specified.
    - If `primary_hex` is provided, derives a custom palette via `build_custom_palette`.
    - Otherwise matches content keywords against the 9 curated reference palettes.
    """
    if primary_hex:
        return build_custom_palette(primary_hex)
    low = (topic_or_text or "").lower()
    best_key = default_key
    best_score = 0
    for key, keywords in _CONTENT_PALETTE_RULES:
        score = sum(1 for kw in keywords if kw.lower() in low)
        if score > best_score:
            best_score = score
            best_key = key
    return PALETTES.get(best_key, PALETTES[default_key])


# ---------------------------------------------------------------------------
# 2. Dual-Font OOXML Typography & True Subscript / Superscript Engine
# ---------------------------------------------------------------------------

FONT_MODES: Dict[str, Tuple[str, str, str, str]] = {
    # (title_ea, title_latin, body_ea, body_latin)
    # Chinese: Songti SC or Microsoft YaHei (default bold); Latin & digits: always Times New Roman
    "songti": ("Songti SC", "Times New Roman", "Songti SC", "Times New Roman"),
    "yahei": ("Microsoft YaHei", "Times New Roman", "Microsoft YaHei", "Times New Roman"),
    "academic_serif": ("Songti SC", "Times New Roman", "Songti SC", "Times New Roman"),
    "editorial_contrast": ("Microsoft YaHei", "Times New Roman", "Microsoft YaHei", "Times New Roman"),
    "english_anthropic": ("Songti SC", "Goga Bold", "Songti SC", "Georgia"),
}
_ACTIVE_FONT_MODE: str = "songti"


def set_font_mode(mode: str = "songti") -> None:
    """
    Switch global typography pairing:
      - 'songti' / 'academic_serif' (default): Songti SC + Times New Roman (default bold)
      - 'yahei' / 'editorial_contrast': Microsoft YaHei + Times New Roman (default bold)
      - 'english_anthropic': Pure-English Goga Bold + Georgia
    """
    global _ACTIVE_FONT_MODE
    if mode not in FONT_MODES:
        raise ValueError(f"Unknown font_mode {mode!r}; choose from {sorted(FONT_MODES)}")
    _ACTIVE_FONT_MODE = mode


def _resolve_fonts(is_title: bool = False) -> Tuple[str, str]:
    t_ea, t_lat, b_ea, b_lat = FONT_MODES.get(_ACTIVE_FONT_MODE, FONT_MODES["songti"])
    return (t_ea, t_lat) if is_title else (b_ea, b_lat)


def set_dual_font(
    run,
    size_pt: float,
    color_hex: str,
    bold: Optional[bool] = None,
    italic: bool = False,
    sub: bool = False,
    sup: bool = False,
    ea_font: Optional[str] = None,
    latin_font: Optional[str] = None,
    is_title: bool = False,
    lang: Optional[str] = None,
) -> None:
    """Enforce dual-script typography (Songti SC / Microsoft YaHei + Times New Roman), even pt size, + default bold (citations unbold)."""
    def_ea, def_lat = _resolve_fonts(is_title=is_title)
    ea = ea_font or def_ea
    lat = latin_font or def_lat

    even_pt = float(max(12, int(round(float(size_pt) / 2.0) * 2)))
    eff_bold = (not (italic and even_pt <= 14.0)) if bold is None else bool(bold)
    run.font.size = Pt(even_pt)
    run.font.bold = eff_bold
    run.font.italic = italic
    run.font.color.rgb = rgb(color_hex)
    run.font.name = lat

    rPr = run._r.get_or_add_rPr()
    if lang:
        rPr.set("lang", lang)
    for tag in ("a:latin", "a:ea", "a:cs"):
        existing = rPr.find(qn(tag))
        if existing is not None:
            rPr.remove(existing)
    rPr.append(parse_xml(f'<a:latin {nsdecls("a")} typeface="{lat}"/>'))
    rPr.append(parse_xml(f'<a:ea {nsdecls("a")} typeface="{ea}"/>'))
    rPr.append(parse_xml(f'<a:cs {nsdecls("a")} typeface="{lat}"/>'))

    if sub:
        rPr.set("baseline", "-25000")
    elif sup:
        rPr.set("baseline", "30000")


_SUB_SUP_PATTERN = re.compile(r"(_\{[^}]+\}|\^\{[^}]+\})")
_ASCII_RUN_SPLIT_RE = re.compile(r"([A-Za-z0-9_+/\-&().~–—%:,;=<>^~|×]+)")


def _expand_sub_sup_tokens(text: str, base_opts: dict, default_size: float) -> List[Tuple[str, dict]]:
    """
    Parse `_{sub}` and `^{sup}` into genuine OOXML baseline sub/superscript runs.
    NEVER convert to Unicode sub/superscript glyphs (e.g. ₀, ₅, ₜ), which lack coverage in
    Times New Roman / Songti SC and cause missing-glyph tofu boxes or broken wide spacing in PowerPoint/WPS.
    """
    out: List[Tuple[str, dict]] = []
    for token in _SUB_SUP_PATTERN.split(text):
        if not token:
            continue
        if token.startswith("_{") and token.endswith("}"):
            o = dict(base_opts)
            o.update({"sub": True})
            out.append((token[2:-1], o))
        elif token.startswith("^{") and token.endswith("}"):
            o = dict(base_opts)
            o.update({"sup": True})
            out.append((token[2:-1], o))
        else:
            out.append((token, dict(base_opts)))
    return out


def populate_formatted_text(
    tf,
    text_or_runs: Union[str, Sequence[Tuple[str, dict]]],
    size_pt: float,
    color_hex: str,
    bold: Optional[bool] = None,
    italic: bool = False,
    align=PP_ALIGN.LEFT,
    line_spacing: float = 1.22,
    is_title: bool = False,
) -> None:
    """
    Write text into a TextFrame with automatic `_{sub}` and `^{sup}` parsing (works on both plain
    strings AND rich `(text, opts)` run lists!).
    Example: "双靶点激动 EC_{50} = 1.2 nM (R^{2} = 0.99)"
    """
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing

    if isinstance(text_or_runs, str):
        segments = _expand_sub_sup_tokens(text_or_runs, {}, size_pt)
    else:
        segments = []
        for raw_txt, raw_opts in text_or_runs:
            segments.extend(_expand_sub_sup_tokens(raw_txt, raw_opts, size_pt))

    current_p = p
    for raw_txt, opts in segments:
        lines = raw_txt.split("\n")
        for line_idx, part in enumerate(lines):
            if line_idx > 0:
                current_p = tf.add_paragraph()
                current_p.alignment = align
                current_p.line_spacing = line_spacing
            if part:
                def_ea, def_lat = _resolve_fonts(is_title=opts.get("is_title", is_title))
                for seg in _ASCII_RUN_SPLIT_RE.split(part):
                    if not seg:
                        continue
                    is_ascii = all(ord(ch) < 128 or ch in "–—×" for ch in seg) and any(
                        ch.isalnum() or ch in "%-+./()~–—:,;=<>^|×" for ch in seg
                    )
                    r = current_p.add_run()
                    r.text = seg
                    set_dual_font(
                        r,
                        opts.get("size", size_pt),
                        opts.get("color", color_hex),
                        bold=opts.get("bold", bold),
                        italic=opts.get("italic", italic),
                        sub=opts.get("sub", False),
                        sup=opts.get("sup", False),
                        ea_font=def_lat if is_ascii else def_ea,
                        latin_font=def_lat,
                        is_title=opts.get("is_title", is_title),
                        lang="en-US" if is_ascii else "zh-CN",
                    )


# ---------------------------------------------------------------------------
# 3. Presentation & De-Boxed Architectural Slide Primitives
# ---------------------------------------------------------------------------

SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def get_default_output_dir() -> str:
    """Return portable output dir: `$TTING_PPT_OUTPUT_DIR` > `~/Desktop/ppt-output` > `~/ppt-output`."""
    env_dir = os.environ.get("TTING_PPT_OUTPUT_DIR", "").strip()
    if env_dir:
        return os.path.abspath(os.path.expanduser(env_dir))
    desktop = os.path.expanduser("~/Desktop")
    if os.path.isdir(desktop):
        return os.path.join(desktop, "ppt-output")
    return os.path.expanduser("~/ppt-output")


DEFAULT_OUTPUT_DIR = get_default_output_dir()


def resolve_output_path(path_or_name: str, out_dir: Optional[str] = None) -> str:
    """Resolve an output file path into `ppt-output` and block writes inside the skill directory."""
    base_dir = os.path.abspath(os.path.expanduser(out_dir or get_default_output_dir()))
    os.makedirs(base_dir, exist_ok=True)
    if os.path.isabs(path_or_name):
        target = os.path.abspath(path_or_name)
    else:
        target = os.path.abspath(os.path.join(base_dir, path_or_name))
    skill_abs = os.path.abspath(SKILL_ROOT)
    try:
        in_skill = os.path.commonpath([target, skill_abs]) == skill_abs
    except ValueError:
        in_skill = False
    if in_skill:
        redirected = os.path.join(base_dir, os.path.basename(target))
        print(f"[ppt_toolkit] Blocked saving inside skill dir; redirected to {redirected}")
        target = redirected
    os.makedirs(os.path.dirname(target), exist_ok=True)
    return target


def save_presentation(prs: Presentation, path_or_name: str, out_dir: Optional[str] = None) -> str:
    """Strip default theme shadows and save `.pptx` into `~/Desktop/ppt-output` (never inside skill dir)."""
    if not path_or_name.lower().endswith(".pptx"):
        path_or_name = path_or_name + ".pptx"
    dst = resolve_output_path(path_or_name, out_dir=out_dir)
    strip_all_shadows(prs)
    prs.save(dst)
    print(f"[ppt_toolkit] Saved presentation: {dst}")
    return dst


def new_presentation() -> Presentation:
    """Create a 16:9 widescreen presentation (13.333 x 7.5 in) with neutral metadata."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.author = ""
    prs.core_properties.comments = ""
    return prs


def add_blank_slide(prs: Presentation, palette: Palette):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = rgb(palette.paper)
    return slide


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text_or_runs: Union[str, Sequence[Tuple[str, dict]]],
    size_pt: float = 18.0,
    color_hex: str = "#141414",
    bold: Optional[bool] = None,
    italic: bool = False,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    line_spacing: float = 1.22,
    is_title: bool = False,
):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = anchor
    populate_formatted_text(
        tf, text_or_runs, size_pt, color_hex, bold=bold, italic=italic,
        align=align, line_spacing=line_spacing, is_title=is_title,
    )
    return box


def strip_shape_shadow(shape) -> None:
    """
    Strip PowerPoint/Keynote default theme drop shadows (`p:style/a:effectRef idx="2"` -> `idx="0"`,
    plus explicit empty `<a:effectLst/>`) so every plane and hairline lies flat on archival paper.
    """
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    el = shape._element
    style = el.find(qn("p:style"))
    if style is not None:
        eff_ref = style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    spPr = el.find(qn("p:spPr"))
    if spPr is not None:
        eff_lst = spPr.find(qn("a:effectLst"))
        if eff_lst is not None:
            spPr.remove(eff_lst)
        spPr.append(parse_xml(f'<a:effectLst {nsdecls("a")}/>'))


def strip_all_shadows(prs: Presentation) -> None:
    """Apply `strip_shape_shadow` across every shape/connector on every slide in `prs`."""
    for slide in prs.slides:
        for sh in slide.shapes:
            strip_shape_shadow(sh)


def add_hairline(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color_hex: str,
    weight_pt: float = 0.75,
    dashed: bool = False,
):
    """Draw a flat, shadow-free orthogonal hairline or short editorial accent bar."""
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = rgb(color_hex)
    conn.line.width = Pt(weight_pt)
    if dashed:
        ln = conn._element.spPr.ln
        ln.append(parse_xml(f'<a:prstDash {nsdecls("a")} val="dash"/>'))
    strip_shape_shadow(conn)
    return conn


def add_header(
    slide,
    title: str,
    palette: Palette,
    highlight_phrase: Optional[str] = None,
    page_num: Optional[Union[int, str]] = None,
    section_tag: Optional[str] = None,
    allow_header_accent: bool = False,
) -> None:
    """
    Minimalist Slide Header (Navigation-Only):
      - Clean single-line 4-10 char pure-black overview title (25pt bold Songti + Times);
        concrete conclusions belong in `add_takeaway_contrast` instead of the header.
      - NO small eyebrow tags (`section_tag` kept only for signature compatibility and ignored).
      - NO header red highlights by default (`highlight_phrase` ignored unless `allow_header_accent=True`).
      - Clean full-width 0.75pt hairline only.
    """
    black = "#141414"
    title_top = 0.38
    _ = section_tag  # Intentionally ignored: zero small eyebrow tags on content slides.

    if allow_header_accent and highlight_phrase and highlight_phrase in title:
        before, after = title.split(highlight_phrase, 1)
        runs = []
        if before:
            runs.append((before, {"bold": True, "color": black}))
        runs.append((highlight_phrase, {"bold": True, "color": palette.accent}))
        if after:
            runs.append((after, {"bold": True, "color": black}))
        t_box = add_textbox(slide, 0.72, title_top, 11.2, 0.56, runs, 26, black, bold=True, is_title=True)
    else:
        t_box = add_textbox(slide, 0.72, title_top, 11.2, 0.56, title, 26, black, bold=True, is_title=True)
    t_box.name = "slide_header:title"

    if page_num is not None:
        p_str = f"{page_num:02d}" if isinstance(page_num, int) else str(page_num)
        p_box = add_textbox(slide, 11.85, title_top + 0.06, 0.76, 0.38, p_str, 16, black, align=PP_ALIGN.RIGHT)
        p_box.name = "slide_header:page_num"

    rule_y = title_top + 0.60
    add_hairline(slide, 0.72, rule_y, 12.61, rule_y, palette.hairline, weight_pt=0.75)


def add_editorial_header(
    slide,
    title: str,
    sections: Sequence[str],
    active_section: str,
    palette: Palette,
    page_num: Optional[Union[int, str]] = None,
) -> None:
    """
    Frameless Editorial Header:
      - Left: crisp 24.5pt pure-black short navigation title.
      - Right: lightweight section progress bar (active section in palette.accent bold,
        inactive sections in muted #4A5256) + page number + full-width 0.75pt hairline.
    """
    t_box = add_textbox(
        slide, 0.72, 0.36, 7.05, 0.56,
        title, 24, "#141414", bold=True, is_title=True, anchor=MSO_ANCHOR.MIDDLE,
    )
    t_box.name = "slide_header:title"
    sec_widths = [max(0.88, _visual_line_width_in(str(s), 16.0) + 0.24) for s in sections]
    total_w = sum(sec_widths)
    page_reserve = 0.54 if page_num is not None else 0.0
    cur_x = 12.61 - page_reserve - total_w
    for sec, sw in zip(sections, sec_widths):
        is_act = (str(sec) == str(active_section))
        n_box = add_textbox(
            slide,
            cur_x,
            0.38,
            sw,
            0.50,
            str(sec),
            16.0,
            palette.accent if is_act else "#4A5256",
            bold=is_act,
            align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        n_box.name = "slide_header:nav"
        cur_x += sw
    if page_num is not None:
        p_str = f"{page_num:02d}" if isinstance(page_num, int) else str(page_num)
        p_box = add_textbox(
            slide, 12.10, 0.38, 0.51, 0.50,
            p_str, 16.0, "#141414", align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
        )
        p_box.name = "slide_header:page_num"
    add_hairline(slide, 0.72, 0.98, 12.61, 0.98, palette.hairline, weight_pt=0.75)


def add_editorial_footer(
    slide,
    takeaway: Optional[str],
    citation: Optional[str],
    palette: Palette,
    highlight_phrase: Optional[str] = None,
    font_pt: float = 18.0,
) -> None:
    """
    Frameless Editorial Footer:
      - Single 0.75pt full-width hairline separating content from a crisp 1-line takeaway
        on the left and an optional 12pt italic citation on the right (zero box clutter).
    """
    add_hairline(slide, 0.72, 6.46, 12.61, 6.46, palette.hairline, weight_pt=0.75)
    if takeaway:
        if highlight_phrase and highlight_phrase in takeaway:
            parts = takeaway.split(highlight_phrase, 1)
            runs = []
            if parts[0]:
                runs.append((parts[0], {"color": "#141414", "bold": True}))
            runs.append((highlight_phrase, {"color": palette.accent, "bold": True}))
            if parts[1]:
                runs.append((parts[1], {"color": "#141414", "bold": True}))
        else:
            runs = takeaway
        w_take = 8.90 if citation else 11.89
        add_textbox(
            slide, 0.72, 6.50, w_take, 0.62,
            runs, font_pt, "#141414", bold=True, anchor=MSO_ANCHOR.MIDDLE,
        )
    if citation:
        add_textbox(
            slide, 9.55, 6.56, 3.06, 0.48,
            citation, 12, "#4A5256", italic=True,
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
        )


def add_anthropic_staircase_decor(
    slide,
    corner: str = "bottom_right",
    color_hex: str = "#141414",
    steps: int = 4,
    step_w: float = 0.58,
    step_h: float = 0.52,
) -> None:
    """Signature Anthropic geometric black staircase motif for English editorial covers."""
    slide_w, slide_h = 13.333, 7.5
    for i in range(steps):
        w = (steps - i) * step_w
        h = step_h
        if corner == "bottom_right":
            x = slide_w - w
            y = slide_h - (i + 1) * step_h
        elif corner == "top_right":
            x = slide_w - w
            y = i * step_h
        else:
            x = 0.0
            y = slide_h - (i + 1) * step_h
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(color_hex)
        sh.line.fill.background()
        strip_shape_shadow(sh)


def add_anthropic_black_closing(
    slide,
    title: str = "Thank You",
    subtitle: Optional[str] = "Questions & Discussion Welcome",
    footer: Optional[str] = None,
    accent_hex: str = "#D97757",
) -> None:
    """Signature Anthropic pure-black closing screen echoing the cover's black staircase motif."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb("#141414")

    add_textbox(
        slide, 1.05, 2.55, 10.50, 1.15,
        title, 48, "#FFFFFF", bold=True, is_title=True,
    )
    if subtitle:
        add_textbox(
            slide, 1.05, 3.82, 10.50, 0.56,
            subtitle, 22, accent_hex, bold=True,
        )
    if footer:
        add_hairline(slide, 1.05, 4.62, 7.60, 4.62, "#3A3936", weight_pt=0.75)
        add_textbox(
            slide, 1.05, 4.80, 9.50, 0.44,
            footer, 14, "#B8B4AC", italic=True,
        )
    add_anthropic_staircase_decor(slide, corner="bottom_right", color_hex="#262523", steps=3, step_w=0.52, step_h=0.46)


def add_badge_circle(
    slide,
    left: float,
    top: float,
    size: float,
    text: str,
    fill_hex: str,
    font_pt: float = 16.0,
    text_hex: str = "#FFFFFF",
):
    """Circle badge with text embedded directly inside the oval shape (perfect centering, zero overlap)."""
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left), Inches(top), Inches(size), Inches(size))
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(fill_hex)
    sh.line.fill.background()
    strip_shape_shadow(sh)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    populate_formatted_text(tf, text, font_pt, text_hex, bold=True, align=PP_ALIGN.CENTER, line_spacing=1.05)
    return sh


def add_tonal_plane(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_hex: str,
    top_rule_hex: Optional[str] = None,
    top_rule_pt: float = 2.8,
    top_rule_width: Optional[float] = None,
    bottom_rule_hex: Optional[str] = None,
):
    """
    De-boxed Tonal Surface Plane (replaces ugly rounded-rect SaaS cards & empty white deserts).
    Sharp rectangle with ZERO border stroke, optional top short accent rule.
    """
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    rect.fill.solid()
    rect.fill.fore_color.rgb = rgb(fill_hex)
    rect.line.fill.background()
    strip_shape_shadow(rect)
    if top_rule_hex:
        rw = top_rule_width if top_rule_width is not None else width
        add_hairline(slide, left, top, left + rw, top, top_rule_hex, weight_pt=top_rule_pt)
    if bottom_rule_hex:
        add_hairline(slide, left, top + height, left + width, top + height, bottom_rule_hex, weight_pt=0.85)
    return rect


APPROVED_CARD_STYLES: Tuple[str, ...] = (
    # 柔弧浮层系 (#01, #02, #03, #04, #06)
    "layered", "stacked", "layered_bl", "bottom_tray", "layered_dot",
    # 双层套色装裱系 (#07, #09, #11, #12)
    "nested", "nested_polaroid", "double_line", "nested_offset",
    # 柔弧色带微缀系 (#15, #17)
    "dual_foot", "soft_band",
    # 非对称柔弧有机系 (#19, #20, #21, #22, #23, #24)
    "leaf_diag", "leaf_layered", "round_single", "arch_nested", "inv_arch", "snip_round",
    # 徽标嵌合与耳标系（已退役无字骑边色坨 pill_top / pill_bottom）
    "badge_corner", "flag_tr", "ear_left",
    # 手作叠纸系 (#36)
    "tilted_stack",
)


def pick_part_card_style(
    part_index: int = 0,
    seed: Optional[int] = None,
    exclude: Sequence[str] = (),
) -> str:
    """
    Select ONE consistent textured card style for a whole Part / section / diagram from the
    23 user-approved styles (`APPROVED_CARD_STYLES`).
    - Use the SAME returned style across all cards inside a Part or diagram (visual unity).
    - Pass increasing `part_index` (0, 1, 2, ...) across Parts to rotate naturally without repetition.
    """
    import random

    pool = [s for s in APPROVED_CARD_STYLES if s not in exclude]
    if not pool:
        pool = list(APPROVED_CARD_STYLES)
    rng = random.Random(seed if seed is not None else 202504)
    shuffled = list(pool)
    rng.shuffle(shuffled)
    return shuffled[part_index % len(shuffled)]


def add_textured_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    palette: Palette,
    variant: str = "layered",
    highlight: bool = False,
    radius: float = 0.10,
    tag_text: Optional[str] = None,
    badge_text: Optional[str] = None,
    _tag_name: Optional[str] = None,
) -> Tuple[float, float, float, float]:
    """
    Render any of the 23 user-approved non-boxy textured editorial cards (`APPROVED_CARD_STYLES`).
    Returns `(inner_left, inner_top, inner_width, inner_height)` safe content bounds.
    RULE: Keep `variant` IDENTICAL for all cards within the same Part or diagram; use `highlight=True`
    for subtle tonal emphasis on the key/final card.
    """
    ivory = "#FCFBF8"
    soft_b = palette.hairline
    mat_c = palette.surface_hi if highlight else palette.surface_a
    accent_c = palette.accent if highlight else palette.primary
    v = variant if variant in APPROVED_CARD_STYLES else "layered"
    card_tag = _tag_name or f"textured_card:{v}"
    tagged = False

    def _mk(stype, l: float, t: float, w: float, h: float, fill_c: Optional[str] = None,
            line_c: Optional[str] = None, line_pt: float = 0.0, adj=None, rot: float = 0.0):
        nonlocal tagged
        sh = slide.shapes.add_shape(stype, Inches(l), Inches(t), Inches(w), Inches(h))
        if not tagged:
            sh.name = card_tag
            tagged = True
        if fill_c:
            sh.fill.solid()
            sh.fill.fore_color.rgb = rgb(fill_c)
        else:
            sh.fill.background()
        if line_c and line_pt > 0:
            sh.line.color.rgb = rgb(line_c)
            sh.line.width = Pt(line_pt)
        else:
            sh.line.fill.background()
        if adj is not None:
            for i_a, v_a in enumerate(adj):
                try:
                    sh.adjustments[i_a] = v_a
                except Exception:
                    pass
        if rot:
            sh.rotation = rot
        strip_shape_shadow(sh)
        return sh

    if v == "stacked":  # #02 双阶梯叠纸卡
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.11, top + 0.11, width - 0.11, height - 0.11, fill_c=palette.hairline, adj=[radius])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.055, top + 0.055, width - 0.11, height - 0.11, fill_c=mat_c, line_c=soft_b, line_pt=0.55, adj=[radius])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width - 0.11, height - 0.11, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        return (left + 0.22, top + 0.18, max(0.4, width - 0.55), max(0.4, height - 0.47))

    if v == "layered_bl":  # #03 左下青雾浮层
        ox, oy = 0.06, 0.07
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top + oy, width - ox, height - oy, fill_c=palette.surface_hi if highlight else palette.surface_b, adj=[radius])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + ox, top, width - ox, height - oy, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        return (left + ox + 0.22, top + 0.18, max(0.4, width - ox - 0.44), max(0.4, height - oy - 0.36))

    if v == "bottom_tray":  # #04 底托轻抬纸卡
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.04, top + 0.09, width - 0.08, height - 0.09, fill_c=mat_c, adj=[min(0.14, radius + 0.01)])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height - 0.08, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        return (left + 0.24, top + 0.18, max(0.4, width - 0.48), max(0.4, height - 0.44))

    if v == "layered_dot":  # #06 雾绿浮层珠点
        ox, oy = 0.06, 0.07
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + ox, top + oy, width - ox, height - oy, fill_c=palette.surface_hi, adj=[radius])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width - ox, height - oy, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        _mk(MSO_SHAPE.OVAL, left + width - 0.34, top + 0.20, 0.13, 0.13, fill_c=accent_c)
        return (left + 0.22, top + 0.18, max(0.4, width - ox - 0.44), max(0.4, height - oy - 0.36))

    if v == "nested":  # #07 暖石双层套卡 (Style K)
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_c=mat_c, adj=[min(0.16, radius + 0.02)])
        inset = 0.10
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + inset, top + inset, width - 2 * inset, height - 2 * inset, fill_c=ivory, line_c=soft_b, line_pt=0.75, adj=[radius])
        pad = inset + 0.18
        return (left + pad, top + pad, max(0.4, width - 2 * pad), max(0.4, height - 2 * pad))

    if v == "nested_polaroid":  # #09 版画宽底套卡
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_c=mat_c, adj=[min(0.14, radius + 0.01)])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.08, top + 0.08, width - 0.16, height - 0.24, fill_c=ivory, line_c=soft_b, line_pt=0.75, adj=[max(0.06, radius - 0.01)])
        return (left + 0.26, top + 0.22, max(0.4, width - 0.52), max(0.4, height - 0.52))

    if v == "double_line":  # #11 双线宣纸装裱
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_c=ivory, line_c=accent_c if highlight else soft_b, line_pt=0.95, adj=[min(0.14, radius + 0.01)])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.09, top + 0.09, width - 0.18, height - 0.18, fill_c=None, line_c=soft_b, line_pt=0.65, adj=[max(0.06, radius - 0.01)])
        return (left + 0.27, top + 0.23, max(0.4, width - 0.54), max(0.4, height - 0.46))

    if v == "nested_offset":  # #12 偏心双层套卡
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top + 0.06, width - 0.10, height - 0.06, fill_c=mat_c, adj=[min(0.16, radius + 0.02)])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.12, top, width - 0.12, height - 0.10, fill_c=ivory, line_c=soft_b, line_pt=0.80, adj=[radius])
        return (left + 0.34, top + 0.18, max(0.4, width - 0.56), max(0.4, height - 0.44))

    if v == "dual_foot":  # #15 底双色比例条
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        bw = max(0.4, width - 0.44)
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.22, top + height - 0.17, bw * 0.68, 0.07, fill_c=palette.primary, adj=[0.50])
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.22 + bw * 0.72, top + height - 0.17, bw * 0.28, 0.07, fill_c=palette.accent, adj=[0.50])
        return (left + 0.24, top + 0.18, max(0.4, width - 0.48), max(0.4, height - 0.46))

    if v == "soft_band":  # #17 内嵌浅雾眉带（标题严格垂直居中于眉带内，正文位于眉带下方，杜绝压边与红配绿）
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        acc_rgb_sb = hex_to_rgb_tuple(palette.accent)
        hi_band_hex = _rgb_tuple_to_hex(tuple(int(round(255 * 0.90 + acc_rgb_sb[k] * 0.10)) for k in range(3)))
        band_fill = hi_band_hex if highlight else palette.surface_b
        if tag_text:
            band = _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.10, top + 0.10, width - 0.20, 0.46, fill_c=band_fill, adj=[0.24])
            btf = band.text_frame
            btf.margin_left = Inches(0.14)
            btf.margin_right = Inches(0.14)
            btf.margin_top = btf.margin_bottom = 0
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            populate_formatted_text(btf, tag_text, 18, palette.accent if highlight else "#141414", bold=True, align=PP_ALIGN.CENTER)
            return (left + 0.24, top + 0.66, max(0.4, width - 0.48), max(0.4, height - 0.80))
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.12, top + 0.10, width - 0.24, 0.12, fill_c=band_fill, adj=[0.40])
        return (left + 0.24, top + 0.30, max(0.4, width - 0.48), max(0.4, height - 0.44))

    if v == "leaf_diag":  # #19 对角柔弧叶片
        _mk(MSO_SHAPE.ROUND_2_DIAG_RECTANGLE, left, top, width, height, fill_c=ivory, line_c=accent_c if highlight else palette.primary, line_pt=0.95, adj=[0.18, 0.02])
        return (left + 0.26, top + 0.20, max(0.4, width - 0.52), max(0.4, height - 0.40))

    if v == "leaf_layered":  # #20 反手叶片浮层
        ox, oy = 0.06, 0.07
        _mk(MSO_SHAPE.ROUND_2_DIAG_RECTANGLE, left + ox, top + oy, width - ox, height - oy, fill_c=mat_c, adj=[0.02, 0.18])
        _mk(MSO_SHAPE.ROUND_2_DIAG_RECTANGLE, left, top, width - ox, height - oy, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[0.02, 0.18])
        return (left + 0.24, top + 0.20, max(0.4, width - ox - 0.48), max(0.4, height - oy - 0.40))

    if v == "round_single":  # #21 单角大弧折卡（无左侧竖条）
        _mk(MSO_SHAPE.ROUND_1_RECTANGLE, left, top, width, height, fill_c=ivory, line_c=soft_b, line_pt=0.95, adj=[0.22])
        return (left + 0.24, top + 0.18, max(0.4, width - 0.48), max(0.4, height - 0.36))

    if v == "arch_nested":  # #22 展馆套色微拱
        _mk(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, left, top, width, height, fill_c=mat_c, adj=[0.22, 0.04])
        _mk(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, left + 0.09, top + 0.09, width - 0.18, height - 0.18, fill_c=ivory, line_c=soft_b, line_pt=0.75, adj=[0.20, 0.03])
        return (left + 0.28, top + 0.24, max(0.4, width - 0.56), max(0.4, height - 0.46))

    if v == "inv_arch":  # #23 倒拱柔底收口
        _mk(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, left, top, width, height, fill_c=ivory, line_c=soft_b, line_pt=0.95, adj=[0.03, 0.20])
        add_hairline(slide, left + 0.04, top, left + width - 0.04, top, accent_c, weight_pt=2.2)
        return (left + 0.24, top + 0.20, max(0.4, width - 0.48), max(0.4, height - 0.42))

    if v == "snip_round":  # #24 圆弧斜切混搭
        _mk(MSO_SHAPE.SNIP_ROUND_RECTANGLE, left, top, width, height, fill_c=ivory, line_c=accent_c if highlight else palette.positive, line_pt=0.95, adj=[0.16, 0.13])
        return (left + 0.24, top + 0.20, max(0.4, width - 0.48), max(0.4, height - 0.40))

    if v == "pill_top":  # #25 骑边胶囊卡
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top + 0.16, width, height - 0.16, fill_c=ivory, line_c=soft_b, line_pt=0.95, adj=[radius])
        if tag_text:
            pw = min(width - 0.48, max(1.65, _visual_line_width_in(tag_text, 16) + 0.42))
            pl = _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.22, top, pw, 0.34, fill_c=accent_c, adj=[0.50])
            pl.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            populate_formatted_text(pl.text_frame, tag_text, 16, "#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
        else:
            _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.24, top + 0.04, min(1.35, width * 0.35), 0.22, fill_c=accent_c, adj=[0.50])
        return (left + 0.24, top + 0.42, max(0.4, width - 0.48), max(0.4, height - 0.56))

    if v == "badge_corner":  # #26 骑角圆章卡
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.12, top + 0.12, width - 0.12, height - 0.12, fill_c=ivory, line_c=soft_b, line_pt=0.95, adj=[radius])
        bd = _mk(MSO_SHAPE.OVAL, left, top, 0.50, 0.50, fill_c=accent_c)
        if badge_text:
            btf = bd.text_frame
            btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = Inches(0.01)
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            populate_formatted_text(btf, badge_text, 16, "#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            btf.word_wrap = False
        return (left + 0.56, top + 0.24, max(0.4, width - 0.78), max(0.4, height - 0.40))

    if v == "flag_tr":  # #28 右上微旗标
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        fg = _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + width - 1.12, top + 0.14, 0.96, 0.32, fill_c=palette.surface_hi if highlight else palette.surface_b, adj=[0.40])
        if tag_text:
            fg.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            populate_formatted_text(fg.text_frame, tag_text, 16, accent_c, bold=True, align=PP_ALIGN.CENTER)
        return (left + 0.24, top + 0.18, max(0.4, width - 0.48), max(0.4, height - 0.36))

    if v == "ear_left":  # #29 左侧凸耳签
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.16, top, width - 0.16, height, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        ear = _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top + 0.24, 0.44, 0.60, fill_c=accent_c, adj=[0.30])
        if badge_text:
            etf = ear.text_frame
            etf.margin_left = etf.margin_right = etf.margin_top = etf.margin_bottom = Inches(0.01)
            etf.vertical_anchor = MSO_ANCHOR.MIDDLE
            populate_formatted_text(etf, badge_text, 16, "#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            etf.word_wrap = False
        return (left + 0.54, top + 0.18, max(0.4, width - 0.76), max(0.4, height - 0.36))

    if v == "pill_bottom":  # #30 骑底指标胶囊
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height - 0.16, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        bp = _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + width * 0.26, top + height - 0.32, width * 0.48, 0.32, fill_c=mat_c, line_c=soft_b, line_pt=0.70, adj=[0.50])
        if tag_text:
            bp.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            populate_formatted_text(bp.text_frame, tag_text, 16, accent_c, bold=True, align=PP_ALIGN.CENTER)
        return (left + 0.24, top + 0.18, max(0.4, width - 0.48), max(0.4, height - 0.56))

    if v == "tilted_stack":  # #36 微旋双纸叠卡
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.04, top + 0.04, width - 0.08, height - 0.08, fill_c=mat_c, adj=[radius], rot=2.0)
        _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + 0.04, top + 0.04, width - 0.08, height - 0.08, fill_c=ivory, line_c=soft_b, line_pt=0.90, adj=[radius])
        return (left + 0.26, top + 0.20, max(0.4, width - 0.52), max(0.4, height - 0.40))

    # Default: 'layered' (#01 · 柔弧单向浮层, Style G)
    # Soft harmonious accent-tinted hairline for highlight=True (never harsh dark/black border)
    def _soft_tint(hex_c: str, ratio: float = 0.42) -> str:
        hc = hex_c.lstrip("#")
        r, g, b = int(hc[0:2], 16), int(hc[2:4], 16), int(hc[4:6], 16)
        r2 = int(round(r + (255 - r) * ratio))
        g2 = int(round(g + (255 - g) * ratio))
        b2 = int(round(b + (255 - b) * ratio))
        return f"#{r2:02X}{g2:02X}{b2:02X}"

    ox, oy = 0.06, 0.07
    _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left + ox, top + oy, width - ox, height - oy, fill_c=mat_c, adj=[radius])
    _mk(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width - ox, height - oy, fill_c=ivory, line_c=_soft_tint(palette.accent, 0.38) if highlight else soft_b, line_pt=0.95 if highlight else 0.90, adj=[radius])
    return (left + 0.24, top + 0.20, max(0.4, width - ox - 0.48), max(0.4, height - oy - 0.40))


def add_card_with_text(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: Optional[str],
    body: Union[str, Sequence[str], Sequence[Tuple[str, dict]]],
    palette: Palette,
    variant: str = "layered",
    highlight: bool = False,
    body_pt: float = 16.0,
    title_pt: Optional[float] = None,
    center: bool = True,
    badge_text: Optional[str] = None,
    line_spacing: float = 1.22,
) -> Tuple[float, float, float, float]:
    """
    One-call foolproof textured card + typography primitive:
      - Automatically enforces `body_pt >= 16pt`, `title_pt >= body_pt + 2pt` (bold),
        pure-black `#141414` body text, and vertical + horizontal centering inside the card.
      - Works with all 21 `APPROVED_CARD_STYLES` (automatically embeds `title` into top band for `soft_band`).
      - `body` can be a string, a list of short-sentence strings (joined into separate paragraphs),
        or formatted `(text, opts)` run tuples.
    """
    black = "#141414"
    def _even_pt(val: float, floor_even: int) -> float:
        n = max(int(math.ceil(float(val))), floor_even)
        return float(n if n % 2 == 0 else n + 1)

    eff_body_pt = _even_pt(body_pt, 16)
    eff_title_pt = _even_pt(
        title_pt if title_pt is not None else eff_body_pt + 2.0,
        int(eff_body_pt) + 2,
    )
    h_align = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT

    # Normalize body input
    if isinstance(body, (list, tuple)) and body and all(isinstance(x, str) for x in body):
        body_payload: Union[str, Sequence[Tuple[str, dict]]] = "\n".join(x.strip() for x in body if x.strip())
    else:
        body_payload = body  # type: ignore[assignment]

    use_band_title = (variant == "soft_band" and bool(title))
    il, it, iw, ih = add_textured_card(
        slide,
        left,
        top,
        width,
        height,
        palette,
        variant=variant,
        highlight=highlight,
        tag_text=title if use_band_title else None,
        badge_text=badge_text,
    )

    # Extra gentle vertical padding inside inner bounds so text never crowds card edges
    pad_y = min(0.08, ih * 0.08)
    safe_t = it + pad_y
    safe_h = max(0.32, ih - 2 * pad_y)

    if not title or use_band_title:
        if body_payload:
            add_textbox(
                slide, il, safe_t, iw, safe_h, body_payload,
                size_pt=eff_body_pt, color_hex=black,
                align=h_align, anchor=MSO_ANCHOR.MIDDLE, line_spacing=line_spacing,
            )
        return (il, it, iw, ih)

    # Estimate visual heights for title and body so the combined block is vertically centered
    t_lines = max(1, math.ceil(_visual_line_width_in(title, eff_title_pt) / max(iw - 0.04, 0.4)))
    title_h = max(0.34, t_lines * (eff_title_pt / 72.0) * 1.25 + 0.06)

    if isinstance(body_payload, str):
        b_text = body_payload
    else:
        b_text = "".join(str(seg[0]) for seg in body_payload)
    b_paras = [ln for ln in b_text.split("\n") if ln.strip()] or [""]
    b_lines = sum(max(1, math.ceil(_visual_line_width_in(ln, eff_body_pt) / max(iw - 0.04, 0.4))) for ln in b_paras)
    body_h = max(0.34, b_lines * (eff_body_pt / 72.0) * line_spacing + 0.06)

    gap_h = min(0.14, max(0.06, (safe_h - title_h - body_h) * 0.25))
    total_h = title_h + gap_h + body_h

    if total_h <= safe_h:
        start_y = safe_t + (safe_h - total_h) * 0.5
        eff_th = title_h
        eff_bh = body_h
    else:
        start_y = safe_t
        eff_th = min(title_h, safe_h * 0.36)
        gap_h = 0.04
        eff_bh = max(0.28, safe_h - eff_th - gap_h)

    title_color = palette.accent if highlight else palette.primary
    add_textbox(
        slide, il, start_y, iw, eff_th, title,
        size_pt=eff_title_pt, color_hex=title_color, bold=True,
        align=h_align, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15, is_title=True,
    )
    if b_text.strip():
        add_textbox(
            slide, il, start_y + eff_th + gap_h, iw, eff_bh, body_payload,
            size_pt=eff_body_pt, color_hex=black,
            align=h_align, anchor=MSO_ANCHOR.MIDDLE, line_spacing=line_spacing,
        )
    return (il, it, iw, ih)




def add_stratified_profile(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    layers: Sequence[Tuple[float, str, str, str]],
    palette: Palette,
    col_width: float = 2.28,
    phase_a_hex: str = "#C88A5E",
    phase_b_hex: Optional[str] = None,
    top_boundary: Optional[str] = None,
    bottom_boundary: Optional[str] = None,
) -> None:
    """
    Hairline Stratified Cross-Section + Dual-Phase Proportion Bars (replaces heavy stacked dark color bricks):
      - STRICT SEMANTIC RULE: ONLY use when each stratum genuinely represents a 0%-100% two-part
        composition/ratio (e.g., 85% LiF / 15% Li3N -> 50/50 -> 10/90) or physical depth gradient!
        NEVER force unrelated tiers or orders-of-magnitude data funnels (e.g., 480k -> 1,532 -> 75)
        into equal-width 100% proportion bars — use a stepped funnel or scale comparison instead!
      - `layers`: list of `(phase_a_ratio_0_to_1, short_phase_label, layer_title, layer_desc)`
      - Left: crisp hairline cross-section with embedded flat dual-phase proportion bars
      - Right: open-paper editorial annotations aligned cleanly to each stratum with subtle hairlines
    """
    black = "#141414"
    pb_hex = phase_b_hex or palette.primary
    curr_y = top
    if top_boundary:
        add_hairline(slide, left, curr_y, left + col_width, curr_y, palette.muted_ink, weight_pt=0.9, dashed=True)
        add_textbox(slide, left, curr_y + 0.04, col_width, 0.32, top_boundary, 16, black, align=PP_ALIGN.CENTER)
        curr_y += 0.38

    n = max(len(layers), 1)
    bot_reserve = 0.44 if bottom_boundary else 0.0
    strata_h = max(0.6, height - (curr_y - top) - bot_reserve)
    layer_h = strata_h / n

    frame = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(curr_y), Inches(col_width), Inches(strata_h))
    frame.fill.background()
    frame.line.color.rgb = rgb(palette.ink)
    frame.line.width = Pt(0.85)
    strip_shape_shadow(frame)

    bar_pad = 0.20
    bar_w = max(0.3, col_width - 2 * bar_pad)
    bar_h = 0.18
    ann_x = left + col_width + 0.34
    ann_w = max(1.0, width - col_width - 0.34)

    for idx, (ratio_a, phase_lbl, layer_title, layer_desc) in enumerate(layers):
        ly = curr_y + idx * layer_h
        add_textbox(
            slide, left + 0.08, ly + 0.14, col_width - 0.16, 0.36,
            phase_lbl, 16, palette.ink, bold=True, align=PP_ALIGN.CENTER
        )
        ra = min(max(ratio_a, 0.0), 1.0)
        by = ly + min(layer_h - 0.32, 0.60)
        w_a = bar_w * ra
        w_b = bar_w * (1.0 - ra)
        if w_a > 0.01:
            add_tonal_plane(slide, left + bar_pad, by, w_a, bar_h, phase_a_hex)
        if w_b > 0.01:
            add_tonal_plane(slide, left + bar_pad + w_a, by, w_b, bar_h, pb_hex)

        if idx < n - 1:
            add_hairline(slide, left, ly + layer_h, left + col_width, ly + layer_h, palette.hairline, weight_pt=0.75)

        add_textbox(
            slide, ann_x, ly + 0.12, ann_w, 0.36,
            layer_title, 18, black, bold=True
        )
        add_textbox(
            slide, ann_x, ly + 0.52, ann_w, 0.38,
            layer_desc, 16, black
        )
        if idx < n - 1:
            add_hairline(slide, ann_x, ly + layer_h, ann_x + ann_w, ly + layer_h, palette.hairline, weight_pt=0.70)

    if bottom_boundary:
        bot_y = curr_y + strata_h
        add_textbox(slide, left, bot_y + 0.06, col_width, 0.32, bottom_boundary, 16, black, align=PP_ALIGN.CENTER)
        add_hairline(slide, left, bot_y + 0.40, left + col_width, bot_y + 0.40, palette.muted_ink, weight_pt=0.9, dashed=True)


def add_drafting_grid(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    grid_hex: str,
    step: float = 0.36,
    weight_pt: float = 0.55,
) -> None:
    """Agnes Martin architectural fine grid inside a tonal zone or geometric composition."""
    x = left + step
    while x < left + width - 0.05:
        add_hairline(slide, x, top, x, top + height, grid_hex, weight_pt=weight_pt)
        x += step
    y = top + step
    while y < top + height - 0.05:
        add_hairline(slide, left, y, left + width, y, grid_hex, weight_pt=weight_pt)
        y += step


def add_albers_kelly_motif(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    palette: Palette,
) -> None:
    """
    DEPRECATED AS A DEFAULT COVER STAMP — DO NOT reuse this identical nested-square graphic across
    different decks! Use `add_cover_visual(..., motif=...)` or build a bespoke visual matching the
    topic's actual mechanism (ranking funnel, molecular network, layered strata, trajectory curve, etc.).
    """
    add_tonal_plane(slide, left, top, width, height, palette.surface_a)
    add_drafting_grid(slide, left + 0.18, top + 0.18, width - 0.36, height - 0.36, palette.hairline, step=0.40)
    add_tonal_plane(slide, left + width * 0.16, top + height * 0.18, width * 0.56, height * 0.58, palette.primary)
    add_tonal_plane(slide, left + width * 0.34, top + height * 0.34, width * 0.48, height * 0.48, palette.accent)
    add_tonal_plane(slide, left + width * 0.46, top + height * 0.48, width * 0.24, height * 0.24, palette.paper)


def add_cover_visual(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    palette: Palette,
    motif: str = "ranking_funnel",
) -> None:
    """
    Topic-semantic pure-vector cover visual (replaces cookie-cutter nested squares when imagegen
    is unavailable or no Graphical Abstract is provided). Choose a motif that mirrors the core mechanism:
      - 'ranking_funnel':    noisy scattered signal points converging into a ranked affinity gradient
                             (ideal for DEL screening, denoising, retrieval, learning-to-rank)
      - 'molecular_network': asymmetric multi-node graph topology with highlighted pharmacophore core
                             (ideal for drug discovery, GNNs, systems biology, knowledge graphs)
      - 'layered_strata':    architectural dual-phase cross-section & gradient bands
                             (ideal for batteries, materials, membranes, physical chemistry)
      - 'trajectory_curve':  branching evolutionary / optimization trajectories ascending a landscape
                             (ideal for directed evolution, RL, iterative optimization, clinical trends)
    """
    add_tonal_plane(slide, left, top, width, height, palette.surface_a)
    pad = 0.28
    ix, iy = left + pad, top + pad
    iw, ih = width - 2 * pad, height - 2 * pad

    def _dot(cx: float, cy: float, r: float, color_hex: str) -> None:
        oval = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r))
        oval.fill.solid()
        oval.fill.fore_color.rgb = rgb(color_hex)
        oval.line.fill.background()
        strip_shape_shadow(oval)

    if motif == "ranking_funnel":
        # Upper zone: noisy unranked scatter + subtle horizontal hairlines
        add_drafting_grid(slide, ix, iy, iw, ih * 0.42, palette.hairline, step=0.45, weight_pt=0.45)
        scatter = [
            (0.12, 0.08, 0.08, palette.muted_ink), (0.28, 0.19, 0.11, palette.hairline),
            (0.45, 0.11, 0.09, palette.primary),   (0.66, 0.23, 0.13, palette.accent),
            (0.82, 0.12, 0.08, palette.muted_ink), (0.20, 0.31, 0.10, palette.positive),
            (0.54, 0.29, 0.11, palette.primary),   (0.76, 0.34, 0.09, palette.hairline),
            (0.37, 0.24, 0.07, palette.muted_ink), (0.88, 0.27, 0.10, palette.accent),
        ]
        for rx, ry, rad, col in scatter:
            _dot(ix + rx * iw, iy + ry * ih, rad, col)
        # Converging Calder guide arcs into ranked zone
        add_calder_arc(slide, ix + iw * 0.16, iy + ih * 0.38, ix + iw * 0.22, iy + ih * 0.48, ix + iw * 0.34, iy + ih * 0.52, palette.primary, 1.5, arrow_end=True)
        add_calder_arc(slide, ix + iw * 0.84, iy + ih * 0.38, ix + iw * 0.78, iy + ih * 0.48, ix + iw * 0.66, iy + ih * 0.52, palette.accent, 1.5, arrow_end=True)
        # Lower zone: crisp ranked affinity bars ascending in salience
        bar_y0 = iy + ih * 0.56
        bar_specs = [
            (0.92, palette.accent),
            (0.78, palette.primary),
            (0.64, palette.primary),
            (0.50, palette.positive),
            (0.36, palette.surface_b),
            (0.22, palette.hairline),
        ]
        step_y = (ih * 0.42) / len(bar_specs)
        for idx, (frac, col) in enumerate(bar_specs):
            by = bar_y0 + idx * step_y
            add_tonal_plane(slide, ix + iw * 0.04, by, iw * 0.90 * frac, step_y * 0.56, col)

    elif motif == "molecular_network":
        # Asymmetric scientific graph topology with highlighted core cluster
        nodes = [
            (0.22, 0.20, 0.14, palette.surface_b), (0.52, 0.15, 0.18, palette.primary),
            (0.80, 0.26, 0.12, palette.muted_ink), (0.18, 0.52, 0.12, palette.muted_ink),
            (0.46, 0.48, 0.24, palette.accent),    (0.76, 0.56, 0.17, palette.primary),
            (0.30, 0.80, 0.15, palette.positive),  (0.64, 0.82, 0.13, palette.surface_hi),
        ]
        edges = [(0, 1), (1, 2), (0, 3), (1, 4), (2, 5), (3, 4), (4, 5), (3, 6), (4, 6), (4, 7), (5, 7)]
        for a, b in edges:
            x1, y1 = ix + nodes[a][0] * iw, iy + nodes[a][1] * ih
            x2, y2 = ix + nodes[b][0] * iw, iy + nodes[b][1] * ih
            ec = palette.accent if (a == 4 or b == 4) else palette.hairline
            add_hairline(slide, x1, y1, x2, y2, ec, weight_pt=1.5 if ec == palette.accent else 0.9)
        for nx, ny, nr, nc in nodes:
            _dot(ix + nx * iw, iy + ny * ih, nr, nc)

    elif motif == "layered_strata":
        # Dual-phase architectural strata & vertical depth transect
        bands = [
            (0.22, palette.surface_b, 0.85),
            (0.26, palette.surface_hi, 0.55),
            (0.24, palette.primary, 0.30),
            (0.28, palette.ink, 0.10),
        ]
        cy = iy
        for h_frac, bg_c, acc_frac in bands:
            bh = ih * h_frac - 0.08
            add_tonal_plane(slide, ix, cy, iw, bh, bg_c)
            add_tonal_plane(slide, ix + iw * (1.0 - acc_frac), cy + bh * 0.35, iw * acc_frac * 0.85, bh * 0.28, palette.accent)
            cy += ih * h_frac

    else:  # 'trajectory_curve'
        # Branching optimization / evolution trajectories climbing from bottom-left to top-right
        add_drafting_grid(slide, ix, iy, iw, ih, palette.hairline, step=0.52, weight_pt=0.45)
        add_calder_arc(slide, ix + iw * 0.08, iy + ih * 0.86, ix + iw * 0.42, iy + ih * 0.78, ix + iw * 0.88, iy + ih * 0.16, palette.accent, 2.6, arrow_end=True)
        add_calder_arc(slide, ix + iw * 0.08, iy + ih * 0.86, ix + iw * 0.36, iy + ih * 0.52, ix + iw * 0.74, iy + ih * 0.34, palette.primary, 1.8, arrow_end=True)
        add_calder_arc(slide, ix + iw * 0.08, iy + ih * 0.86, ix + iw * 0.54, iy + ih * 0.88, ix + iw * 0.82, iy + ih * 0.58, palette.positive, 1.6, arrow_end=True)
        _dot(ix + iw * 0.08, iy + ih * 0.86, 0.11, palette.ink)
        _dot(ix + iw * 0.88, iy + ih * 0.16, 0.14, palette.accent)


def add_art_accent(
    slide,
    motif: str,
    palette: Palette,
    left: float,
    top: float,
    scale: float = 1.0,
) -> None:
    """
    Restrained Museum-Grade Contemporary Art Micro-Accent (prevents sterile zero-art decks!).
    Rotate across 30%-50% of slides (max 1 per slide, max 1 slide per motif across a deck,
    placed cleanly in open margin/breathing space with ZERO text overlap):
      - 'mondrian': asymmetric orthogonal hairlines + 2 small pure pigment rectangles
      - 'martin':   Agnes Martin serene parallel tonal lines over a soft mist wash
      - 'calder':   Alexander Calder delicate cantilever arc + 2 poised hanging dots
      - 'kelly':    Ellsworth Kelly crisp hard-edge angled pigment wedge
      - 'leeufan':  Lee Ufan Mono-ha mineral dot + short resonant brush bar in open space
      - 'kusama':   Yayoi Kusama restrained micro-constellation (6 graduated dots, NEVER full-slide)
    """
    tag = f"art_accent:{motif}"
    s = max(0.6, min(scale, 1.6))

    def _tag(sh):
        try:
            sh.name = tag
        except Exception:
            pass
        return sh

    def _dot(cx: float, cy: float, r: float, color_hex: str) -> None:
        o = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r))
        o.fill.solid()
        o.fill.fore_color.rgb = rgb(color_hex)
        o.line.fill.background()
        strip_shape_shadow(o)
        _tag(o)

    if motif == "mondrian":
        w, h = 1.10 * s, 0.68 * s
        _tag(add_hairline(slide, left, top + h * 0.42, left + w, top + h * 0.42, palette.ink, weight_pt=1.0))
        _tag(add_hairline(slide, left + w * 0.58, top, left + w * 0.58, top + h, palette.ink, weight_pt=1.0))
        _tag(add_tonal_plane(slide, left + w * 0.58 + 0.02, top, w * 0.40, h * 0.40, palette.accent))
        _tag(add_tonal_plane(slide, left, top + h * 0.44, w * 0.28, h * 0.54, palette.primary))

    elif motif == "martin":
        w, h = 1.25 * s, 0.56 * s
        _tag(add_tonal_plane(slide, left, top, w, h, palette.surface_b))
        for k in range(5):
            ly = top + (k + 0.8) * (h / 5.6)
            _tag(add_hairline(slide, left + 0.08 * s, ly, left + w - 0.08 * s, ly, palette.primary, weight_pt=0.6))

    elif motif == "calder":
        w, h = 1.15 * s, 0.62 * s
        add_calder_arc(
            slide, left, top + h * 0.55, left + w * 0.50, top, left + w, top + h * 0.35,
            palette.ink, weight_pt=1.2, arrow_end=False
        )
        _dot(left + 0.02, top + h * 0.58, 0.075 * s, palette.accent)
        _dot(left + w, top + h * 0.38, 0.055 * s, palette.primary)

    elif motif == "kelly":
        w, h = 0.96 * s, 0.54 * s
        W, H = int(w * 914400), int(h * 914400)
        poly = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h))
        poly.fill.solid()
        poly.fill.fore_color.rgb = rgb(palette.primary)
        poly.line.fill.background()
        strip_shape_shadow(poly)
        _tag(poly)
        spPr = poly._element.spPr
        prst = spPr.find(qn("a:prstGeom"))
        if prst is not None:
            spPr.remove(prst)
        cust = parse_xml(
            f'<a:custGeom {nsdecls("a")}><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
            f'<a:rect l="0" t="0" r="{W}" b="{H}"/>'
            f'<a:pathLst><a:path w="{W}" h="{H}">'
            f'<a:moveTo><a:pt x="{int(W * 0.18)}" y="0"/></a:moveTo>'
            f'<a:lnTo><a:pt x="{W}" y="0"/></a:lnTo>'
            f'<a:lnTo><a:pt x="{int(W * 0.82)}" y="{H}"/></a:lnTo>'
            f'<a:lnTo><a:pt x="0" y="{H}"/></a:lnTo>'
            f'<a:close/></a:path></a:pathLst></a:custGeom>'
        )
        spPr.insert(1, cust)
        _tag(add_tonal_plane(slide, left + w * 0.88, top + h * 0.22, 0.18 * s, 0.18 * s, palette.accent))

    elif motif == "leeufan":
        _dot(left + 0.14 * s, top + 0.24 * s, 0.10 * s, palette.ink)
        _tag(add_tonal_plane(slide, left + 0.36 * s, top + 0.20 * s, 0.52 * s, 0.08 * s, palette.primary))
        _tag(add_tonal_plane(slide, left + 0.94 * s, top + 0.20 * s, 0.18 * s, 0.08 * s, palette.hairline))

    else:  # 'kusama'
        pts = [
            (0.10, 0.30, 0.085, palette.accent),
            (0.32, 0.14, 0.060, palette.primary),
            (0.52, 0.34, 0.070, palette.positive),
            (0.74, 0.18, 0.050, palette.accent),
            (0.92, 0.38, 0.040, palette.primary),
            (0.28, 0.48, 0.038, palette.muted_ink),
        ]
        for dx, dy, r, col in pts:
            _dot(left + dx * s, top + dy * s, r * s, col)


def _add_solid_arrowhead(
    slide,
    tip_x: float,
    tip_y: float,
    angle_rad: float,
    color_hex: str,
    head_len: float = 0.13,
    half_angle_deg: float = 22.0,
) -> None:
    """Draw a crisp solid Swiss-editorial triangular arrowhead (replaces cheap stick-figure V heads)."""
    rad = math.radians(half_angle_deg)
    p1 = (tip_x, tip_y)
    p2 = (tip_x - head_len * math.cos(angle_rad - rad), tip_y - head_len * math.sin(angle_rad - rad))
    p3 = (tip_x - head_len * math.cos(angle_rad + rad), tip_y - head_len * math.sin(angle_rad + rad))
    # Slight inward notch at base for refined editorial silhouette
    notch_d = head_len * 0.80
    p4 = (tip_x - notch_d * math.cos(angle_rad), tip_y - notch_d * math.sin(angle_rad))
    pts = [p1, p2, p4, p3]
    min_x = min(p[0] for p in pts)
    max_x = max(p[0] for p in pts)
    min_y = min(p[1] for p in pts)
    max_y = max(p[1] for p in pts)
    w = max(max_x - min_x, 0.02)
    h = max(max_y - min_y, 0.02)

    def to_emu(val: float) -> int:
        return int(round(val * 914400))

    poly = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(min_x), Inches(min_y), Inches(w), Inches(h))
    poly.name = "open_arrow:head"
    poly.fill.solid()
    poly.fill.fore_color.rgb = rgb(color_hex)
    poly.line.fill.background()
    strip_shape_shadow(poly)
    spPr = poly._element.spPr
    prst = spPr.find(qn("a:prstGeom"))
    if prst is not None:
        spPr.remove(prst)
    W, H = to_emu(w), to_emu(h)
    epts = [(to_emu(px - min_x), to_emu(py - min_y)) for px, py in pts]
    cust = parse_xml(
        f'<a:custGeom {nsdecls("a")}><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
        f'<a:rect l="0" t="0" r="{W}" b="{H}"/>'
        f'<a:pathLst><a:path w="{W}" h="{H}">'
        f'<a:moveTo><a:pt x="{epts[0][0]}" y="{epts[0][1]}"/></a:moveTo>'
        f'<a:lnTo><a:pt x="{epts[1][0]}" y="{epts[1][1]}"/></a:lnTo>'
        f'<a:lnTo><a:pt x="{epts[2][0]}" y="{epts[2][1]}"/></a:lnTo>'
        f'<a:lnTo><a:pt x="{epts[3][0]}" y="{epts[3][1]}"/></a:lnTo>'
        f'<a:close/></a:path></a:pathLst></a:custGeom>'
    )
    spPr.insert(1, cust)


def add_open_arrow(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color_hex: str,
    weight_pt: float = 1.8,
    head_len: float = 0.13,
    head_angle_deg: float = 22.0,
) -> None:
    """Draw a crisp editorial shaft terminating cleanly into a solid tapered geometric arrowhead."""
    angle = math.atan2(y2 - y1, x2 - x1)
    shaft_trim = head_len * 0.72
    dist = math.hypot(x2 - x1, y2 - y1)
    sx2 = x2 - min(shaft_trim, dist * 0.5) * math.cos(angle)
    sy2 = y2 - min(shaft_trim, dist * 0.5) * math.sin(angle)
    add_hairline(slide, x1, y1, sx2, sy2, color_hex, weight_pt=weight_pt)
    _add_solid_arrowhead(slide, x2, y2, angle, color_hex, head_len=head_len, half_angle_deg=head_angle_deg)


def add_calder_arc(
    slide,
    x1: float,
    y1: float,
    cx: float,
    cy: float,
    x2: float,
    y2: float,
    color_hex: str,
    weight_pt: float = 1.8,
    arrow_end: bool = True,
) -> None:
    """Draw a smooth quadratic Bézier curve (Alexander Calder kinetic balance arc) + refined solid arrowhead."""
    min_x, max_x = min(x1, cx, x2), max(x1, cx, x2)
    min_y, max_y = min(y1, cy, y2), max(y1, cy, y2)
    w = max(max_x - min_x, 0.05)
    h = max(max_y - min_y, 0.05)

    def to_emu(val: float) -> int:
        return int(round(val * 914400))

    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(min_x), Inches(min_y), Inches(w), Inches(h))
    sp.fill.background()
    sp.line.color.rgb = rgb(color_hex)
    sp.line.width = Pt(weight_pt)
    strip_shape_shadow(sp)

    spPr = sp._element.spPr
    prst = spPr.find(qn("a:prstGeom"))
    if prst is not None:
        spPr.remove(prst)

    W, H = to_emu(w), to_emu(h)
    p1x, p1y = to_emu(x1 - min_x), to_emu(y1 - min_y)
    pcx, pcy = to_emu(cx - min_x), to_emu(cy - min_y)
    p2x, p2y = to_emu(x2 - min_x), to_emu(y2 - min_y)

    cust = parse_xml(
        f'<a:custGeom {nsdecls("a")}>'
        f'  <a:avLst/>'
        f'  <a:gdLst/>'
        f'  <a:ahLst/>'
        f'  <a:cxnLst/>'
        f'  <a:rect l="0" t="0" r="{W}" b="{H}"/>'
        f'  <a:pathLst>'
        f'    <a:path w="{W}" h="{H}">'
        f'      <a:moveTo><a:pt x="{p1x}" y="{p1y}"/></a:moveTo>'
        f'      <a:quadBezTo>'
        f'        <a:pt x="{pcx}" y="{pcy}"/>'
        f'        <a:pt x="{p2x}" y="{p2y}"/>'
        f'      </a:quadBezTo>'
        f'    </a:path>'
        f'  </a:pathLst>'
        f'</a:custGeom>'
    )
    spPr.insert(1, cust)

    if arrow_end:
        tan_angle = math.atan2(y2 - cy, x2 - cx)
        _add_solid_arrowhead(slide, x2, y2, tan_angle, color_hex, head_len=0.13, half_angle_deg=22.0)


# ---------------------------------------------------------------------------
# 4. Key-Takeaway Primitives (Label-Free Contrast Band Preferred)
# ---------------------------------------------------------------------------

def _rgb_tuple_to_hex(c: Tuple[int, int, int]) -> str:
    return f"#{max(0, min(255, c[0])):02X}{max(0, min(255, c[1])):02X}{max(0, min(255, c[2])):02X}"


def add_takeaway_contrast(
    slide,
    summary_text: Union[str, Sequence[Tuple[str, dict]]],
    palette: Palette,
    top: float = 6.38,
    left: float = 0.72,
    width: float = 11.89,
    height: float = 0.70,
    mode: str = "light",
    highlight_phrase: Optional[str] = None,
    font_pt: float = 20.0,
) -> None:
    """
    Label-Free Complementary Contrast Takeaway Band (PREFERRED default takeaway primitive):
      - ZERO four-character AI cliché badges (e.g. NO '核心要义' / '问题起点' / '因果衔接')!
      - Automatically clamps `height >= 0.68in` and even `font_pt >= 18pt` (default 20pt bold).
      - `mode="light"` (default workhorse): clean hairline-bordered rounded card with subtle
        accent micro-dot (ZERO left vertical accent bar!) + pure black `#141414` statement with
        optional `highlight_phrase` in `palette.accent` bold.
      - `mode="dark"` (key turning-point slides, 1-2 per deck): full-fill deep low-saturation
        contrast pigment (derived from `palette.accent`) + crisp bold pure white `#FFFFFF` statement.
    """
    black = "#141414"
    height = max(float(height), 0.68)
    _f = max(int(math.ceil(float(font_pt))), 18)
    font_pt = float(_f if _f % 2 == 0 else _f + 1)
    acc_rgb = hex_to_rgb_tuple(palette.accent)
    is_dark = (mode == "dark")

    if is_dark:
        bg_rgb = (
            int(round(acc_rgb[0] * 0.88 + 20 * 0.12)),
            int(round(acc_rgb[1] * 0.88 + 14 * 0.12)),
            int(round(acc_rgb[2] * 0.88 + 14 * 0.12)),
        )
        bg_hex = _rgb_tuple_to_hex(bg_rgb)
        bg_shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        bg_shape.name = "takeaway:contrast_dark"
        bg_shape.fill.solid()
        bg_shape.fill.fore_color.rgb = rgb(bg_hex)
        bg_shape.line.fill.background()
        try:
            bg_shape.adjustments[0] = 0.12
        except Exception:
            pass
        strip_shape_shadow(bg_shape)

        add_textbox(
            slide, left + 0.28, top + 0.08, width - 0.56, height - 0.16, summary_text,
            font_pt, "#FFFFFF", bold=True, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.18
        )
    else:
        # Editorial hairline-bordered rounded card (NO AI left-vertical-bar + borderless flat rectangle!)
        bg_shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        bg_shape.name = "takeaway:contrast_light"
        bg_shape.fill.solid()
        bg_shape.fill.fore_color.rgb = rgb("#FFFFFF")
        bg_shape.line.color.rgb = rgb(palette.hairline)
        bg_shape.line.width = Pt(1.0)
        try:
            bg_shape.adjustments[0] = 0.22
        except Exception:
            pass
        strip_shape_shadow(bg_shape)

        dot_d = 0.11
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(left + 0.22), Inches(top + (height - dot_d) * 0.5), Inches(dot_d), Inches(dot_d)
        )
        dot.name = "takeaway:contrast_dot"
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(palette.accent)
        dot.line.fill.background()
        strip_shape_shadow(dot)

        if isinstance(summary_text, str) and highlight_phrase and highlight_phrase in summary_text:
            before, after = summary_text.split(highlight_phrase, 1)
            runs: List[Tuple[str, dict]] = []
            if before:
                runs.append((before, {"color": black, "bold": True}))
            runs.append((highlight_phrase, {"color": palette.accent, "bold": True}))
            if after:
                runs.append((after, {"color": black, "bold": True}))
            content: Union[str, Sequence[Tuple[str, dict]]] = runs
        else:
            content = summary_text

        add_textbox(
            slide, left + 0.46, top + 0.08, width - 0.68, height - 0.16, content,
            font_pt, black, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.18
        )


def add_takeaway_kelly(
    slide,
    label_text: str,
    summary_text: Union[str, Sequence[Tuple[str, dict]]],
    palette: Palette,
    top: float = 6.58,
    badge_hex: Optional[str] = None,
) -> None:
    """Legacy Variant A: Ellsworth Kelly angled badge strip (prefer `add_takeaway_contrast` to avoid 4-char labels)."""
    b_hex = badge_hex or palette.primary
    left, total_w, h = 0.72, 11.89, 0.52
    badge_w, slant = 1.48, 0.16

    # Right soft placard strip
    add_tonal_plane(slide, left + badge_w - slant, top, total_w - badge_w + slant, h, palette.surface_a)

    # Left angled solid polygon (trapezoid via custGeom)
    W, H = int(badge_w * 914400), int(h * 914400)
    S = int(slant * 914400)
    poly = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(badge_w), Inches(h))
    poly.name = "takeaway:kelly"
    poly.fill.solid()
    poly.fill.fore_color.rgb = rgb(b_hex)
    poly.line.fill.background()
    strip_shape_shadow(poly)
    spPr = poly._element.spPr
    prst = spPr.find(qn("a:prstGeom"))
    if prst is not None:
        spPr.remove(prst)
    cust = parse_xml(
        f'<a:custGeom {nsdecls("a")}><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
        f'<a:rect l="0" t="0" r="{W}" b="{H}"/>'
        f'<a:pathLst><a:path w="{W}" h="{H}">'
        f'<a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
        f'<a:lnTo><a:pt x="{W}" y="0"/></a:lnTo>'
        f'<a:lnTo><a:pt x="{W - S}" y="{H}"/></a:lnTo>'
        f'<a:lnTo><a:pt x="0" y="{H}"/></a:lnTo>'
        f'<a:close/>'
        f'</a:path></a:pathLst></a:custGeom>'
    )
    spPr.insert(1, cust)

    add_textbox(
        slide, left, top, badge_w - slant * 0.5, h, label_text, 16, "#FFFFFF",
        bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
    )
    add_textbox(
        slide, left + badge_w + 0.12, top, total_w - badge_w - 0.24, h, summary_text,
        18, "#141414", anchor=MSO_ANCHOR.MIDDLE
    )


def add_takeaway_side_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    label_text: Optional[str],
    summary_text: Union[str, Sequence[Tuple[str, dict]]],
    palette: Palette,
    card_style: str = "nested",
) -> None:
    """Side-column independent soft-matte anchor card (`label_text=None` for label-free mode)."""
    il, it, iw, ih = add_textured_card(
        slide, left, top, width, height, palette,
        variant=card_style, highlight=True, radius=0.10, _tag_name="takeaway:side_card",
    )
    if label_text:
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(il), Inches(it + 0.08), Inches(0.13), Inches(0.13))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(palette.accent)
        dot.line.fill.background()
        strip_shape_shadow(dot)
        add_textbox(slide, il + 0.20, it - 0.02, iw - 0.20, 0.32, label_text, 16, palette.accent, bold=True)
        add_textbox(slide, il, it + 0.34, iw, max(0.40, ih - 0.34), summary_text, 18, "#141414", line_spacing=1.22)
    else:
        add_textbox(slide, il, it, iw, max(0.40, ih), summary_text, 18, "#141414", anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.22)


def add_takeaway_double_rule(
    slide,
    left: float,
    top: float,
    width: float,
    summary_text: Union[str, Sequence[Tuple[str, dict]]],
    palette: Palette,
    height: float = 0.54,
) -> None:
    """Variant C: Open double-hairline editorial conclusion band."""
    top_ln = add_hairline(slide, left, top, left + width, top, palette.primary, weight_pt=1.2)
    top_ln.name = "takeaway:double_rule"
    add_hairline(slide, left, top + height, left + width, top + height, palette.hairline, weight_pt=0.8)
    add_textbox(slide, left + 0.08, top, width - 0.16, height, summary_text, 18, palette.ink, anchor=MSO_ANCHOR.MIDDLE)


# ---------------------------------------------------------------------------
# 5. Native Editable Three-Line Table & Sequence / Code Block
# ---------------------------------------------------------------------------

def _set_cell_borders(cell, top_hex=None, top_pt=0, bottom_hex=None, bottom_pt=0) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:lnTlToBr", "a:lnBlToTr"):
        el = tcPr.find(qn(tag))
        if el is not None:
            tcPr.remove(el)

    def make_ln(tag_name: str, hex_c: Optional[str], pt_w: float):
        if not hex_c or pt_w <= 0:
            return parse_xml(f'<{tag_name} {nsdecls("a")} w="0"><a:noFill/></{tag_name}>')
        w_emu = int(round(pt_w * 12700))
        c = hex_c.lstrip("#")
        return parse_xml(
            f'<{tag_name} {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{c}"/></a:solidFill>'
            f'<a:prstDash val="solid"/></{tag_name}>'
        )

    tcPr.append(make_ln("a:lnL", None, 0))
    tcPr.append(make_ln("a:lnR", None, 0))
    tcPr.append(make_ln("a:lnT", top_hex, top_pt))
    tcPr.append(make_ln("a:lnB", bottom_hex, bottom_pt))


def add_three_line_table(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    rows_data: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[float]],
    palette: Palette,
    font_size_pt: float = 18.0,
    highlight_row: Optional[int] = None,
):
    """
    Create a strict academic three-line native editable table:
      - Strips PowerPoint's default tableStyleId completely
      - Zero vertical lines, zero inner horizontal gridlines
      - Top rule (1.5pt), header bottom rule (0.9pt), bottom rule (1.5pt)
    """
    n_rows = len(rows_data)
    n_cols = len(rows_data[0])
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = shape.table

    # Strip default PowerPoint table style XML so no theme banding/borders leak
    tblPr = tbl._tbl.tblPr
    if tblPr is not None:
        style_id = tblPr.find(qn("a:tableStyleId"))
        if style_id is not None:
            tblPr.remove(style_id)
        for attr in ("bandRow", "bandCol", "firstRow", "lastRow", "firstCol", "lastCol"):
            tblPr.set(attr, "0")

    if col_widths:
        for j, cw in enumerate(col_widths):
            tbl.columns[j].width = Inches(cw)

    for i, row in enumerate(rows_data):
        is_header = i == 0
        is_last = i == n_rows - 1
        is_hi = highlight_row is not None and i == highlight_row

        top_c = palette.ink if is_header else None
        top_w = 1.5 if is_header else 0.0
        bot_c = palette.ink if (is_header or is_last) else None
        bot_w = 0.9 if is_header else (1.5 if is_last else 0.0)

        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            if is_hi:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(palette.surface_hi)
            else:
                cell.fill.background()

            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            _set_cell_borders(cell, top_c, top_w, bot_c, bot_w)

            populate_formatted_text(
                cell.text_frame,
                val,
                font_size_pt,
                palette.primary if is_hi else palette.ink,
                bold=(is_header or is_hi),
                align=PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT,
                line_spacing=1.15,
            )
    return shape


def add_sequence_or_code_block(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    runs_or_text: Union[str, Sequence[Tuple[str, dict]]],
    palette: Palette,
    font_size_pt: float = 16.0,
) -> None:
    """
    De-black-boxed editorial container for code snippets, prompts, or peptide/nucleic sequences:
    Clean hairline-bordered rounded warm stone card (NO dark IDE box, NO single left vertical bar!).
    """
    box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    box.fill.solid()
    box.fill.fore_color.rgb = rgb(palette.surface_a)
    box.line.color.rgb = rgb(palette.hairline)
    box.line.width = Pt(1.0)
    try:
        box.adjustments[0] = 0.14
    except Exception:
        pass
    strip_shape_shadow(box)
    add_textbox(
        slide, left + 0.22, top + 0.10, width - 0.44, height - 0.20,
        runs_or_text, font_size_pt, "#141414", anchor=MSO_ANCHOR.MIDDLE
    )


def add_comparison_matrix(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    col_headers: Sequence[str],
    col_Notes: Optional[Sequence[str]],
    criteria_rows: Sequence[Tuple[str, Sequence[Union[str, bool]]]],
    palette: Palette,
    label_col_width: float = 2.45,
    highlight_col: Optional[int] = None,
) -> None:
    """
    Open-Hairline Academic Comparison Matrix (anti-empty-checkbox wasteland!):
      - Every cell SHOULD pass substantive 4-8 char status text such as:
          '✓ 2,048-bit Morgan', '△ 仅拟合绝对计数', '× 丢弃分子结构'
        NEVER dump isolated bare '✓' / '—' into huge empty cells!
      - Applies ONE continuous borderless `palette.surface_hi` wash ONLY when `highlight_col`
        is explicitly specified (supports negative index like `-1` when opted in; defaults to `None`
        so parallel comparisons are never mechanically highlighted on the last column).
    """
    n_cols = len(col_headers)
    col_w = (width - label_col_width) / max(n_cols, 1)
    header_h = 0.52
    notes_h = 0.72 if col_Notes else 0.0
    n_crit = len(criteria_rows)
    row_h = (height - header_h - notes_h) / max(n_crit, 1)
    hi_idx = (n_cols + highlight_col) if (highlight_col is not None and highlight_col < 0) else highlight_col

    # Continuous vertical tonal wash ONLY for the highlighted/proposed column
    if hi_idx is not None and 0 <= hi_idx < n_cols:
        hx = left + label_col_width + hi_idx * col_w
        add_tonal_plane(slide, hx + 0.04, top, col_w - 0.08, height, palette.surface_hi)
        add_hairline(slide, hx + 0.04, top, hx + col_w - 0.04, top, palette.accent, weight_pt=1.0)

    # Top header strip
    hdr_ln = add_hairline(slide, left, top + header_h, left + width, top + header_h, palette.hairline, weight_pt=0.9)
    hdr_ln.name = "comp_matrix:header"
    for j, ch in enumerate(col_headers):
        cx = left + label_col_width + j * col_w
        is_hi = (hi_idx is not None and j == hi_idx)
        add_textbox(
            slide, cx, top + 0.04, col_w, header_h - 0.08,
            ch, 18, palette.accent if is_hi else palette.primary,
            bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
        )

    # Optional per-column summary strip
    curr_y = top + header_h
    if col_Notes:
        for j, note in enumerate(col_Notes):
            cx = left + label_col_width + j * col_w
            is_hi = (hi_idx is not None and j == hi_idx)
            if not is_hi:
                add_tonal_plane(slide, cx + 0.06, curr_y + 0.07, col_w - 0.12, notes_h - 0.14, palette.surface_a)
            add_textbox(
                slide, cx + 0.10, curr_y + 0.08, col_w - 0.20, notes_h - 0.16,
                note, 16, palette.ink, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15
            )
        curr_y += notes_h
        add_hairline(slide, left, curr_y, left + width, curr_y, palette.hairline, weight_pt=0.75)

    # Substantive status rows (open horizontal hairlines, zero floating green islands)
    for r_i, (crit_label, cells) in enumerate(criteria_rows):
        ry = curr_y + r_i * row_h
        add_textbox(
            slide, left + 0.06, ry, label_col_width - 0.12, row_h,
            crit_label, 18, palette.ink, bold=True, anchor=MSO_ANCHOR.MIDDLE
        )
        for j, val in enumerate(cells):
            cx = left + label_col_width + j * col_w
            is_hi = (hi_idx is not None and j == hi_idx)
            if isinstance(val, bool):
                txt = "✓ 支持" if val else "× 未覆盖"
                col_c = palette.positive if val else "#141414"
                bold_flag = val
            else:
                txt = str(val).strip()
                if txt.startswith("✓"):
                    col_c = palette.accent if is_hi else palette.positive
                    bold_flag = is_hi
                elif txt.startswith("△"):
                    col_c = palette.primary
                    bold_flag = False
                elif txt.startswith(("×", "—")):
                    col_c = "#141414"
                    bold_flag = False
                else:
                    col_c = "#141414"
                    bold_flag = is_hi
            add_textbox(
                slide, cx + 0.08, ry + 0.04, col_w - 0.16, row_h - 0.08,
                txt, 16, col_c, bold=bold_flag, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.16
            )
        add_hairline(slide, left, ry + row_h, left + width, ry + row_h, palette.hairline, weight_pt=0.75)


def add_staircase_matrix(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    col_headers: Sequence[str],
    col_Notes: Optional[Sequence[str]],
    criteria_rows: Sequence[Tuple[str, Sequence[Union[str, bool]]]],
    palette: Palette,
    label_col_width: float = 2.45,
    highlight_col: Optional[int] = None,
) -> None:
    """Alias for `add_comparison_matrix` (now enforces substantive cells instead of empty ✓/— boxes)."""
    add_comparison_matrix(
        slide, left, top, width, height, col_headers, col_Notes, criteria_rows, palette,
        label_col_width=label_col_width, highlight_col=highlight_col,
    )


def add_horizontal_bar_chart(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    chart_title: str,
    items: Sequence[Tuple[str, float, str, Optional[str]]],
    palette: Palette,
    max_val: Optional[float] = None,
    card_style: str = "layered",
) -> None:
    """
    Clean zero-baseline horizontal comparison chart with >=16pt readable labels.
    Wrapped in a unified textured rounded card (ZERO borderless flat gray blocks or short top rules!).
    `items`: sequence of `(label, numeric_value, formatted_value_str, optional_bar_hex)`.
    NOTE: Do NOT write rule words like '零起点' inside `chart_title`!
    """
    il, it, iw, ih = add_textured_card(slide, left, top, width, height, palette, variant=card_style, highlight=False)
    add_textbox(slide, il, it, iw, 0.38, chart_title, 18, "#141414", bold=True, anchor=MSO_ANCHOR.MIDDLE)

    vmax = max_val if max_val is not None else max((v for _, v, _, _ in items), default=1.0) * 1.18
    label_w = 1.30
    axis_x = il + label_w
    bar_max_w = max(0.8, iw - label_w - 1.18)
    body_top = it + 0.48
    body_h = max(0.8, ih - 0.56)
    row_h = body_h / max(len(items), 1)

    add_hairline(slide, axis_x, body_top - 0.04, axis_x, body_top + body_h + 0.02, "#141414", weight_pt=0.9)
    for idx, (lbl, val, val_str, custom_hex) in enumerate(items):
        ry = body_top + idx * row_h
        b_hex = custom_hex or palette.primary
        bw = max(0.06, (val / vmax) * bar_max_w) if vmax > 0 else 0.06
        bh = min(0.30, row_h * 0.54)
        by = ry + (row_h - bh) * 0.5

        add_textbox(
            slide, il, ry, label_w - 0.08, row_h, lbl, 16.0, "#141414",
            bold=True, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE
        )
        bar_sh = add_tonal_plane(slide, axis_x, by, bw, bh, b_hex)
        bar_sh.name = f"chart_bar:hbar_{idx}"
        val_txt_hex = "#141414" if b_hex == palette.muted_ink else b_hex
        add_textbox(
            slide, axis_x + bw + 0.10, ry, 1.05, row_h, val_str, 16.0, val_txt_hex,
            bold=True, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE
        )


def add_diverging_bar_chart(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    chart_title: str,
    items: Sequence[Tuple[str, float, str, Optional[str]]],
    palette: Palette,
    max_abs: Optional[float] = None,
) -> None:
    """
    True Signed Diverging Bar Chart across a crisp zero baseline (negative left, positive right).
    Use this whenever comparing signed metrics such as Spearman correlation ρ_s (e.g., -0.300 vs +0.108)
    so sign reversals are visually truthful rather than faked as tiny stub bars!
    """
    add_tonal_plane(slide, left, top, width, height, palette.surface_a, top_rule_hex=palette.primary, top_rule_width=1.4)
    add_textbox(slide, left + 0.24, top + 0.18, width - 0.48, 0.40, chart_title, 18, palette.ink, bold=True)

    vmax = max_abs if max_abs is not None else max((abs(v) for _, v, _, _ in items), default=1.0) * 1.25
    label_w = 1.38
    plot_left = left + 0.24 + label_w
    plot_w = width - label_w - 0.48
    zero_x = plot_left + plot_w * 0.50
    half_bar_max = plot_w * 0.34
    body_top = top + 0.72
    body_h = height - 0.96
    row_h = body_h / max(len(items), 1)

    add_hairline(slide, zero_x, body_top - 0.04, zero_x, body_top + body_h + 0.04, palette.ink, weight_pt=1.0)
    for idx, (lbl, val, val_str, custom_hex) in enumerate(items):
        ry = body_top + idx * row_h
        b_hex = custom_hex or (palette.accent if val < 0 else palette.muted_ink)
        bw = max(0.06, (abs(val) / vmax) * half_bar_max) if vmax > 0 else 0.06
        bh = min(0.32, row_h * 0.54)
        by = ry + (row_h - bh) * 0.5

        add_textbox(
            slide, left + 0.20, ry, label_w - 0.08, row_h, lbl, 16, palette.ink,
            bold=True, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE
        )
        val_txt_hex = "#141414" if b_hex == palette.muted_ink else b_hex
        if val < 0:
            add_tonal_plane(slide, zero_x - bw, by, bw, bh, b_hex)
            add_textbox(
                slide, max(plot_left, zero_x - bw - 0.98), ry, 0.92, row_h, val_str, 16, val_txt_hex,
                bold=True, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE
            )
        else:
            add_tonal_plane(slide, zero_x, by, bw, bh, b_hex)
            add_textbox(
                slide, zero_x + bw + 0.08, ry, 0.92, row_h, val_str, 16, val_txt_hex,
                bold=True, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE
            )


def add_grouped_bar_chart(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    chart_title: str,
    categories: Sequence[str],
    series: Sequence[Tuple[str, Sequence[float], Optional[str]]],
    palette: Palette,
    max_val: Optional[float] = None,
    y_unit: Optional[str] = None,
    value_fmt: str = "{:.1f}",
    card_style: str = "layered",
) -> None:
    """
    Native Vector Grouped Vertical Bar Chart inside a textured card (NO plain gray slab, NO thick top bar).
      - Labels EVERY bar cleanly on top; pure black labels with accent-colored highlight series.
    """
    black = "#141414"
    il, it, iw, ih = add_textured_card(slide, left, top, width, height, palette, variant=card_style, highlight=False)
    n_ser = max(len(series), 1)
    n_cat = max(len(categories), 1)
    default_cols = [palette.primary, palette.accent, "#7A8C8E", palette.positive]

    add_textbox(slide, il + 0.04, it, iw - 0.08, 0.40, chart_title, 18, black, bold=True)
    leg_y = it + 0.44
    leg_item_w = min(1.80, (iw - 0.12) / n_ser)
    leg_x0 = il + 0.06
    for s_i, (s_name, _, s_hex) in enumerate(series):
        col = s_hex or default_cols[s_i % len(default_cols)]
        lx = leg_x0 + s_i * leg_item_w
        add_tonal_plane(slide, lx, leg_y + 0.08, 0.16, 0.16, col)
        add_textbox(slide, lx + 0.22, leg_y - 0.02, leg_item_w - 0.24, 0.36, s_name, 16, black, bold=(col == palette.accent))

    all_vals = [abs(v) for _, vals, _ in series for v in vals]
    vmax = max_val if max_val is not None else max(all_vals, default=1.0) * 1.24

    plot_l = il + 0.14
    plot_r = il + iw - 0.14
    plot_t = it + (1.06 if y_unit else 0.92)
    plot_b = it + ih - 0.54
    plot_w = max(1.0, plot_r - plot_l)
    plot_h = max(0.8, plot_b - plot_t)

    for frac in (0.5, 1.0):
        gy = plot_b - plot_h * frac
        add_hairline(slide, plot_l, gy, plot_r, gy, palette.hairline, weight_pt=0.6, dashed=True)
    add_hairline(slide, plot_l, plot_b, plot_r, plot_b, black, weight_pt=1.0)
    if y_unit:
        add_textbox(slide, plot_l, plot_t - 0.32, 2.20, 0.32, y_unit, 16, black)

    group_w = plot_w / n_cat
    inner_w = group_w * 0.78
    bar_gap = 0.05
    bar_w = max(0.12, (inner_w - bar_gap * (n_ser - 1)) / n_ser)

    for c_i, cat_lbl in enumerate(categories):
        gx0 = plot_l + c_i * group_w + (group_w - inner_w) * 0.5
        for s_i, (_, vals, s_hex) in enumerate(series):
            val = abs(vals[c_i]) if c_i < len(vals) else 0.0
            col = s_hex or default_cols[s_i % len(default_cols)]
            bh = max(0.06, (val / vmax) * (plot_h - 0.36)) if vmax > 0 else 0.06
            bx = gx0 + s_i * (bar_w + bar_gap)
            by = plot_b - bh
            add_tonal_plane(slide, bx, by, bar_w, bh, col)
            v_str = value_fmt.format(vals[c_i]) if c_i < len(vals) else ""
            lbl_w = max(bar_w + 0.16, 0.46)
            add_textbox(
                slide, bx + bar_w * 0.5 - lbl_w * 0.5, max(plot_t - 0.28, by - 0.36), lbl_w, 0.34,
                v_str, 16, palette.accent if col == palette.accent else black,
                bold=(col == palette.accent), align=PP_ALIGN.CENTER
            )
        add_textbox(
            slide, plot_l + c_i * group_w, plot_b + 0.06, group_w, 0.40,
            cat_lbl, 16, black, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
        )


# ---------------------------------------------------------------------------
# 5b. Layout Grid Helpers, Picture Fit, Line/Scatter Charts, Funnel & Flow
# ---------------------------------------------------------------------------

CONTENT_LEFT = 0.72
CONTENT_RIGHT = 12.61
CONTENT_WIDTH = 11.89


def content_box(
    has_takeaway: bool = False,
    section_tag: bool = False,
) -> Tuple[float, float, float, float]:
    """Return the standard safe content rectangle `(left, top, width, height)` below `add_header`."""
    top = 1.36 if section_tag else 1.24
    bottom = 6.22 if has_takeaway else 7.06
    return (CONTENT_LEFT, top, CONTENT_WIDTH, round(bottom - top, 3))


def split_columns(
    box: Tuple[float, float, float, float],
    ratios: Sequence[float] = (1.0, 1.0),
    gap: float = 0.36,
) -> List[Tuple[float, float, float, float]]:
    """Split a `(left, top, width, height)` box horizontally into proportional column boxes."""
    left, top, width, height = box
    n = len(ratios)
    total_r = sum(ratios) or 1.0
    avail_w = max(0.2, width - gap * max(n - 1, 0))
    out: List[Tuple[float, float, float, float]] = []
    curr_x = left
    for r in ratios:
        cw = avail_w * (r / total_r)
        out.append((round(curr_x, 3), top, round(cw, 3), height))
        curr_x += cw + gap
    return out


def split_rows(
    box: Tuple[float, float, float, float],
    ratios: Sequence[float] = (1.0, 1.0),
    gap: float = 0.26,
) -> List[Tuple[float, float, float, float]]:
    """Split a `(left, top, width, height)` box vertically into proportional row boxes."""
    left, top, width, height = box
    n = len(ratios)
    total_r = sum(ratios) or 1.0
    avail_h = max(0.2, height - gap * max(n - 1, 0))
    out: List[Tuple[float, float, float, float]] = []
    curr_y = top
    for r in ratios:
        rh = avail_h * (r / total_r)
        out.append((left, round(curr_y, 3), width, round(rh, 3)))
        curr_y += rh + gap
    return out


def place_picture_fit(
    slide,
    img_path: str,
    left: float,
    top: float,
    width: float,
    height: float,
    palette: Optional[Palette] = None,
    pad_plane_hex: Optional[str] = None,
    padding: float = 0.14,
    caption: Optional[str] = None,
    citation: Optional[str] = None,
):
    """
    Place an image inside `(left, top, width, height)` preserving exact aspect ratio (zero distortion).
    Optionally mounts it on a borderless tonal plane and adds a >=16pt caption or 12.5pt italic citation.
    """
    if pad_plane_hex:
        add_tonal_plane(slide, left, top, width, height, pad_plane_hex)

    cap_h = 0.40 if caption else 0.0
    cit_h = 0.28 if citation else 0.0
    inner_l = left + padding
    inner_t = top + padding
    inner_w = max(0.2, width - 2 * padding)
    inner_h = max(0.2, height - 2 * padding - cap_h - cit_h)

    with Image.open(img_path) as im:
        iw, ih = im.size
    aspect = iw / max(ih, 1)
    if inner_w / inner_h > aspect:
        draw_h = inner_h
        draw_w = draw_h * aspect
    else:
        draw_w = inner_w
        draw_h = draw_w / aspect

    px = inner_l + (inner_w - draw_w) * 0.5
    py = inner_t + (inner_h - draw_h) * 0.5
    pic = slide.shapes.add_picture(img_path, Inches(px), Inches(py), width=Inches(draw_w), height=Inches(draw_h))
    strip_shape_shadow(pic)

    ink_hex = "#141414"
    cit_hex = "#4A5256"
    curr_y = top + height - cap_h - cit_h - 0.04
    if caption:
        add_textbox(
            slide, left + 0.10, curr_y, width - 0.20, cap_h,
            caption, 16, ink_hex, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
        )
        curr_y += cap_h
    if citation:
        add_textbox(
            slide, left + 0.10, curr_y, width - 0.20, cit_h,
            citation, 12, cit_hex, italic=True, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE
        )
    return pic


def add_line_chart(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    chart_title: str,
    x_labels: Sequence[str],
    series: Sequence[Tuple[str, Sequence[float], Optional[str]]],
    palette: Palette,
    y_min: Optional[float] = None,
    y_max: Optional[float] = None,
    y_unit: Optional[str] = None,
    value_fmt: str = "{:.2f}",
    show_last_labels: bool = True,
) -> None:
    """
    Native Vector Editorial Line / Trend Chart (for scaling laws, training curves, time-series).
      - `x_labels`: tick labels along X axis (e.g., ['R1', 'R2', 'R3', 'R4', 'R5'])
      - `series`: list of `(series_name, values, optional_hex)`; last series emphasized by default.
    """
    add_tonal_plane(slide, left, top, width, height, palette.surface_a, top_rule_hex=palette.primary, top_rule_width=1.4)
    add_textbox(slide, left + 0.24, top + 0.16, width * 0.58, 0.40, chart_title, 18, palette.ink, bold=True)

    n_ser = max(len(series), 1)
    n_pts = max(len(x_labels), 2)
    default_cols = [palette.muted_ink, palette.primary, palette.positive, palette.accent]

    # Compact top-right legend
    leg_w = min(width * 0.44, n_ser * 1.45)
    leg_x0 = left + width - leg_w - 0.22
    leg_item_w = leg_w / n_ser
    for s_i, (s_name, _, s_hex) in enumerate(series):
        col = s_hex or (palette.accent if s_i == n_ser - 1 else default_cols[s_i % (len(default_cols) - 1)])
        lx = leg_x0 + s_i * leg_item_w
        add_hairline(slide, lx, top + 0.34, lx + 0.22, top + 0.34, col, weight_pt=2.6)
        add_textbox(slide, lx + 0.28, top + 0.16, leg_item_w - 0.30, 0.36, s_name, 16, palette.ink, bold=(s_i == n_ser - 1))

    all_vals = [v for _, vals, _ in series for v in vals]
    vmin = y_min if y_min is not None else min(0.0, min(all_vals, default=0.0))
    vmax_raw = max(all_vals, default=1.0)
    vmax = y_max if y_max is not None else (vmax_raw + max((vmax_raw - vmin) * 0.18, 0.1))
    span = max(vmax - vmin, 1e-6)

    plot_l = left + 0.86
    plot_r = left + width - (0.98 if show_last_labels else 0.36)
    plot_t = top + 0.82
    plot_b = top + height - 0.56
    plot_w = max(1.0, plot_r - plot_l)
    plot_h = max(0.8, plot_b - plot_t)

    # Horizontal dashed gridlines & Y ticks (min, mid, max)
    for frac in (0.0, 0.5, 1.0):
        gy = plot_b - plot_h * frac
        yv = vmin + span * frac
        if frac > 0:
            add_hairline(slide, plot_l, gy, plot_r, gy, palette.hairline, weight_pt=0.65, dashed=True)
        add_textbox(
            slide, left + 0.12, gy - 0.18, 0.68, 0.36,
            value_fmt.format(yv), 16, "#141414", align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE
        )
    add_hairline(slide, plot_l, plot_b, plot_r, plot_b, palette.ink, weight_pt=1.0)
    add_hairline(slide, plot_l, plot_t, plot_l, plot_b, palette.ink, weight_pt=1.0)
    if y_unit:
        add_textbox(slide, plot_l + 0.06, plot_t - 0.32, 2.80, 0.32, y_unit, 16, "#141414")

    xs = [plot_l + (plot_w * i / max(n_pts - 1, 1)) for i in range(n_pts)]
    for i, xl in enumerate(x_labels):
        lbl_w = min(1.30, plot_w / max(n_pts - 1, 1) + 0.16)
        add_textbox(
            slide, xs[i] - lbl_w * 0.5, plot_b + 0.06, lbl_w, 0.38,
            xl, 16, palette.ink, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
        )

    for s_i, (_, vals, s_hex) in enumerate(series):
        is_hi = (s_i == n_ser - 1)
        col = s_hex or (palette.accent if is_hi else default_cols[s_i % (len(default_cols) - 1)])
        pts_xy: List[Tuple[float, float]] = []
        for i, v in enumerate(vals[:n_pts]):
            px = xs[i]
            py = plot_b - ((v - vmin) / span) * plot_h
            pts_xy.append((px, py))
        for i in range(len(pts_xy) - 1):
            add_hairline(
                slide, pts_xy[i][0], pts_xy[i][1], pts_xy[i + 1][0], pts_xy[i + 1][1],
                col, weight_pt=2.6 if is_hi else 1.8
            )
        rad = 0.065 if is_hi else 0.050
        for px, py in pts_xy:
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - rad), Inches(py - rad), Inches(2 * rad), Inches(2 * rad))
            dot.fill.solid()
            dot.fill.fore_color.rgb = rgb(col)
            dot.line.fill.background()
            strip_shape_shadow(dot)
        if show_last_labels and pts_xy:
            lx, ly = pts_xy[-1]
            lbl_col = "#141414" if col == palette.muted_ink else col
            add_textbox(
                slide, lx + 0.10, ly - 0.18, 0.84, 0.36,
                value_fmt.format(vals[len(pts_xy) - 1]), 16, lbl_col, bold=is_hi, anchor=MSO_ANCHOR.MIDDLE
            )


def add_scatter_chart(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    chart_title: str,
    points: Sequence[Tuple[float, float, str, bool, Optional[str]]],
    palette: Palette,
    x_label: Optional[str] = None,
    y_label: Optional[str] = None,
    x_range: Optional[Tuple[float, float]] = None,
    y_range: Optional[Tuple[float, float]] = None,
    show_pareto: bool = False,
) -> None:
    """
    Native Vector 2D Scatter / Trade-off / Pareto Frontier Chart.
      - `points`: sequence of `(x, y, label, is_highlight, optional_hex)`
      - `show_pareto`: draws a subtle dashed frontier connecting non-dominated (higher x, higher y) points.
    """
    add_tonal_plane(slide, left, top, width, height, palette.surface_a, top_rule_hex=palette.primary, top_rule_width=1.4)
    add_textbox(slide, left + 0.24, top + 0.16, width - 0.48, 0.40, chart_title, 18, palette.ink, bold=True)

    xs_raw = [p[0] for p in points] or [0.0, 1.0]
    ys_raw = [p[1] for p in points] or [0.0, 1.0]
    if x_range:
        xmin, xmax = x_range
    else:
        xpad = max((max(xs_raw) - min(xs_raw)) * 0.16, 0.1)
        xmin, xmax = min(xs_raw) - xpad, max(xs_raw) + xpad
    if y_range:
        ymin, ymax = y_range
    else:
        ypad = max((max(ys_raw) - min(ys_raw)) * 0.18, 0.1)
        ymin, ymax = min(ys_raw) - ypad, max(ys_raw) + ypad

    xspan = max(xmax - xmin, 1e-6)
    yspan = max(ymax - ymin, 1e-6)

    plot_l = left + 0.64
    plot_r = left + width - 0.36
    plot_t = top + 0.80
    plot_b = top + height - (0.68 if x_label else 0.42)
    plot_w = max(1.0, plot_r - plot_l)
    plot_h = max(0.8, plot_b - plot_t)

    # Subtle midpoint reference crosshairs & axes
    add_hairline(slide, plot_l, plot_t + plot_h * 0.5, plot_r, plot_t + plot_h * 0.5, palette.hairline, weight_pt=0.6, dashed=True)
    add_hairline(slide, plot_l + plot_w * 0.5, plot_t, plot_l + plot_w * 0.5, plot_b, palette.hairline, weight_pt=0.6, dashed=True)
    add_hairline(slide, plot_l, plot_b, plot_r, plot_b, palette.ink, weight_pt=1.0)
    add_hairline(slide, plot_l, plot_t, plot_l, plot_b, palette.ink, weight_pt=1.0)
    if y_label:
        add_textbox(slide, plot_l + 0.08, plot_t - 0.30, 3.0, 0.30, y_label, 16, "#141414")
    if x_label:
        add_textbox(slide, plot_l, plot_b + 0.10, plot_w, 0.36, x_label, 16, "#141414", align=PP_ALIGN.RIGHT)

    def to_xy(xv: float, yv: float) -> Tuple[float, float]:
        return (
            plot_l + ((xv - xmin) / xspan) * plot_w,
            plot_b - ((yv - ymin) / yspan) * plot_h,
        )

    if show_pareto and len(points) >= 2:
        sorted_pts = sorted(points, key=lambda t: (-t[0], -t[1]))
        frontier = []
        best_y = -1e18
        for p in sorted_pts:
            if p[1] >= best_y:
                frontier.append(p)
                best_y = p[1]
        frontier.sort(key=lambda t: t[0])
        for i in range(len(frontier) - 1):
            x1, y1 = to_xy(frontier[i][0], frontier[i][1])
            x2, y2 = to_xy(frontier[i + 1][0], frontier[i + 1][1])
            add_hairline(slide, x1, y1, x2, y2, palette.accent, weight_pt=1.3, dashed=True)

    coords_all = [to_xy(p[0], p[1]) for p in points]
    for idx_p, (xv, yv, lbl, is_hi, custom_hex) in enumerate(points):
        px, py = coords_all[idx_p]
        col = custom_hex or (palette.accent if is_hi else palette.primary)
        rad = 0.095 if is_hi else 0.068
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - rad), Inches(py - rad), Inches(2 * rad), Inches(2 * rad))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(col)
        dot.line.fill.background()
        strip_shape_shadow(dot)
        if lbl:
            lbl_w = min(1.85, max(0.58, _visual_line_width_in(lbl, 16) + 0.12))
            right_blocked = (px + rad + 0.08 + lbl_w > plot_r) or any(
                j != idx_p and (px < ox < px + rad + lbl_w + 0.22) and abs(oy - py) < 0.34
                for j, (ox, oy) in enumerate(coords_all)
            )
            left_blocked = (px - rad - 0.08 - lbl_w < plot_l) or any(
                j != idx_p and (px - rad - lbl_w - 0.22 < ox < px) and abs(oy - py) < 0.34
                for j, (ox, oy) in enumerate(coords_all)
            )
            if not right_blocked:
                lx, ly, al = px + rad + 0.08, max(plot_t, min(plot_b - 0.34, py - 0.17)), PP_ALIGN.LEFT
            elif not left_blocked:
                lx, ly, al = px - rad - 0.08 - lbl_w, max(plot_t, min(plot_b - 0.34, py - 0.17)), PP_ALIGN.RIGHT
            else:
                lx = max(plot_l + 0.02, min(plot_r - lbl_w, px - lbl_w * 0.5))
                ly = max(plot_t, py - rad - 0.36)
                al = PP_ALIGN.CENTER
            add_textbox(
                slide, lx, ly, lbl_w, 0.34,
                lbl, 16, col if is_hi else palette.ink, bold=is_hi, align=al, anchor=MSO_ANCHOR.MIDDLE
            )


def add_stepped_funnel(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    stages: Sequence[Tuple[str, str, str, Optional[float]]],
    palette: Palette,
    col_width: float = 4.20,
    title: Optional[str] = None,
) -> None:
    """
    Architectural Tapered Trapezoid Funnel (ZERO cheap stick arrows!):
      - Each tier is a crisp flat-filled inverted trapezoid whose geometry naturally tapers into
        the next tier across a razor-clean paper gap, paired with open-paper annotations on the right.
      - `stages`: list of `(metric_str, stage_title, stage_desc, optional_width_frac_0_to_1)`.
    """
    curr_y = top
    if title:
        add_textbox(slide, left, curr_y, width, 0.40, title, 18, palette.ink, bold=True)
        curr_y += 0.48

    n = max(len(stages), 1)
    body_h = max(0.8, height - (curr_y - top))
    row_h = body_h / n
    seg_gap = 0.08
    seg_h = max(0.44, row_h - seg_gap)
    ann_x = left + col_width + 0.36
    ann_w = max(1.2, width - col_width - 0.36)

    fracs: List[float] = []
    for idx, (_, _, _, custom_frac) in enumerate(stages):
        f = custom_frac if custom_frac is not None else (1.0 - 0.52 * (idx / max(n - 1, 1)))
        fracs.append(min(max(f, 0.38), 1.0))

    fills = [palette.surface_a, palette.surface_b, palette.primary, palette.primary]
    W_col = int(round(col_width * 914400))
    H_seg = int(round(seg_h * 914400))

    for idx, (metric_str, st_title, st_desc, _) in enumerate(stages):
        ry = curr_y + idx * row_h
        is_end = (idx == n - 1)
        top_f = fracs[idx]
        bot_f = fracs[idx + 1] if not is_end else max(0.32, top_f * 0.80)

        tl_x = int(round(((1.0 - top_f) * 0.5) * W_col))
        tr_x = int(round(((1.0 + top_f) * 0.5) * W_col))
        bl_x = int(round(((1.0 - bot_f) * 0.5) * W_col))
        br_x = int(round(((1.0 + bot_f) * 0.5) * W_col))

        fill_c = fills[min(idx, len(fills) - 1)]
        txt_c = "#FFFFFF" if fill_c in (palette.primary, palette.accent, palette.ink) else palette.ink

        trap = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(ry + seg_gap * 0.5), Inches(col_width), Inches(seg_h))
        trap.fill.solid()
        trap.fill.fore_color.rgb = rgb(fill_c)
        trap.line.fill.background()
        strip_shape_shadow(trap)
        spPr = trap._element.spPr
        prst = spPr.find(qn("a:prstGeom"))
        if prst is not None:
            spPr.remove(prst)
        cust = parse_xml(
            f'<a:custGeom {nsdecls("a")}><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
            f'<a:rect l="0" t="0" r="{W_col}" b="{H_seg}"/>'
            f'<a:pathLst><a:path w="{W_col}" h="{H_seg}">'
            f'<a:moveTo><a:pt x="{tl_x}" y="0"/></a:moveTo>'
            f'<a:lnTo><a:pt x="{tr_x}" y="0"/></a:lnTo>'
            f'<a:lnTo><a:pt x="{br_x}" y="{H_seg}"/></a:lnTo>'
            f'<a:lnTo><a:pt x="{bl_x}" y="{H_seg}"/></a:lnTo>'
            f'<a:close/></a:path></a:pathLst></a:custGeom>'
        )
        spPr.insert(1, cust)

        ttf = trap.text_frame
        ttf.margin_left = Inches(0.04)
        ttf.margin_right = Inches(0.04)
        ttf.margin_top = Inches(0.02)
        ttf.margin_bottom = Inches(0.02)
        ttf.vertical_anchor = MSO_ANCHOR.MIDDLE
        populate_formatted_text(ttf, metric_str, 18, txt_c, bold=True, align=PP_ALIGN.CENTER)
        ttf.word_wrap = False

        add_textbox(
            slide, ann_x, ry + 0.04, ann_w, 0.34,
            st_title, 18, "#141414", bold=True
        )
        add_textbox(
            slide, ann_x, ry + 0.40, ann_w, max(0.36, row_h - 0.48),
            st_desc, 16, "#141414", line_spacing=1.14
        )
        if not is_end:
            add_hairline(slide, ann_x, ry + row_h, ann_x + ann_w, ry + row_h, palette.hairline, weight_pt=0.70)


def add_architecture_flow(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    stages: Sequence[Tuple[str, str, str, Optional[str]]],
    palette: Palette,
    feedback_label: Optional[str] = None,
    card_style: str = "layered",
    highlight_index: Optional[int] = None,
) -> None:
    """
    True Directional Architecture / Roadmap Pipeline (NOT static columns!):
      - Connects consecutive stages with sleek editorial hairline open arrows (ZERO chunky wedge triangles).
      - When `feedback_label` is provided, renders a clean bottom closed-loop return path
        from the final stage back to stage 1 with a paper-break label (zero outlined pill box).
      - Single primary color for routine stages; accent highlight ONLY on `highlight_index` or
        stages passing `palette.accent` (never mechanically defaults to the last stage).
    """
    black = "#141414"
    n = max(len(stages), 1)
    eff_hi = (n + highlight_index) if (highlight_index is not None and highlight_index < 0) else highlight_index
    conn_slot = 0.44
    fb_h = 0.56 if feedback_label else 0.0
    box_h = max(1.4, height - fb_h)
    box_w = (width - conn_slot * max(n - 1, 0)) / n

    centers_x = []
    for idx, (num_str, st_title, spec_txt, acc_hex) in enumerate(stages):
        bx = left + idx * (box_w + conn_slot)
        centers_x.append(bx + box_w * 0.5)
        is_hi = (eff_hi is not None and idx == eff_hi) or (acc_hex == palette.accent)
        col = acc_hex or (palette.accent if is_hi else palette.primary)
        il, it, iw, ih = add_textured_card(
            slide, bx, top, box_w, box_h, palette,
            variant=card_style, highlight=is_hi, radius=0.09
        )
        add_badge_circle(slide, il + 0.02, it + 0.04, 0.42, num_str, col, font_pt=16)
        add_textbox(slide, il + 0.52, it + 0.04, max(0.5, iw - 0.54), 0.42, st_title, 18, palette.accent if is_hi else black, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        add_hairline(slide, il + 0.02, it + 0.58, il + iw - 0.02, it + 0.58, palette.hairline, weight_pt=0.70)
        add_textbox(slide, il + 0.02, it + 0.70, max(0.5, iw - 0.04), max(0.40, ih - 0.76), spec_txt, 16, black, line_spacing=1.35)

        if idx < n - 1:
            next_hi = (eff_hi is not None and (idx + 1) == eff_hi) or (stages[idx + 1][3] == palette.accent)
            arrow_col = palette.accent if next_hi else palette.primary
            mid_y = top + box_h * 0.50
            add_open_arrow(slide, bx + box_w + 0.06, mid_y, bx + box_w + conn_slot - 0.06, mid_y, arrow_col, weight_pt=1.5, head_len=0.11)

    if feedback_label and len(centers_x) >= 2:
        loop_y = top + box_h + 0.28
        x_start, x_end = centers_x[0], centers_x[-1]
        add_hairline(slide, x_end, top + box_h + 0.02, x_end, loop_y, palette.accent, weight_pt=1.4)
        add_hairline(slide, x_start, loop_y, x_end, loop_y, palette.accent, weight_pt=1.4)
        add_open_arrow(slide, x_start, loop_y, x_start, top + box_h + 0.02, palette.accent, weight_pt=1.4, head_len=0.10)
        brk_w = min(width * 0.62, max(3.6, len(feedback_label) * 0.20 + 0.6))
        brk_x = (x_start + x_end - brk_w) * 0.5
        brk = add_tonal_plane(slide, brk_x, loop_y - 0.18, brk_w, 0.36, palette.paper)
        brk.name = "arch_flow:feedback_break"
        add_textbox(slide, brk_x + 0.10, loop_y - 0.18, brk_w - 0.20, 0.36, feedback_label, 16, palette.accent, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_3d_funnel(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    stages: Sequence[Tuple[str, str]],
    palette: Palette,
    card_style: str = "layered",
    title: Optional[str] = None,
    cache_dir: Optional[str] = None,
    highlight_index: Optional[int] = None,
) -> None:
    """
    Publication-grade 2.5D matte ceramic vertical funnel (supports 3, 4, or 5 tiers!).
      - `stages`: 3 to 5 tuples of `(metric_str, concise_label)` — NO gray sub-notes/footnotes!
      - Automatically renders a supersampled 2.5D matte funnel matched to `palette` and centers
        every metric string inside its exact bucket body, with crisp pure-black labels on the right.
      - Highlights a tier in `palette.accent` ONLY when `highlight_index` is explicitly provided.
    """
    from PIL import Image, ImageDraw

    black = "#141414"
    n_tiers = len(stages)
    if n_tiers not in (3, 4, 5):
        raise ValueError(f"add_3d_funnel supports 3, 4, or 5 tiers (got {n_tiers}).")
    eff_hi = (n_tiers + highlight_index) if (highlight_index is not None and highlight_index < 0) else highlight_index

    il, it, iw, ih = add_textured_card(
        slide, left, top, width, height, palette,
        variant=card_style, highlight=False, tag_text=title
    )

    # Monochromatic progression from soft tint of palette.primary -> deep palette.primary (accent only if highlight_index set)
    p_rgb = hex_to_rgb_tuple(palette.primary)
    a_rgb = hex_to_rgb_tuple(palette.accent)
    def _mix(c1, c2, t):
        return tuple(int(c1[k] * (1.0 - t) + c2[k] * t) for k in range(3))

    tier_rgbs = []
    for i in range(n_tiers):
        if eff_hi is not None and i == eff_hi:
            tier_rgbs.append(a_rgb)
        else:
            frac_w = 0.64 * (1.0 - (i / max(1, n_tiers - 1)))
            tier_rgbs.append(_mix(p_rgb, (255, 255, 255), frac_w))

    S = 2
    W, H = 900 * S, 1100 * S
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    px = im.load()
    draw = ImageDraw.Draw(im)

    cx = W / 2.0
    top_m = 90 * S
    bot_m = 68 * S
    gap = (54 if n_tiers == 3 else (46 if n_tiers == 4 else 38)) * S
    tier_h = (H - top_m - bot_m - gap * (n_tiers - 1)) / n_tiers
    w_top_max = 760 * S
    w_bot_min = 250 * S
    centers_norm: List[float] = []

    for i in range(n_tiers):
        t0 = i / n_tiers
        t1 = (i + 0.88) / n_tiers
        wt = w_top_max * (1.0 - t0) + w_bot_min * t0
        wb = w_top_max * (1.0 - t1) + w_bot_min * t1
        y0 = int(top_m + i * (tier_h + gap))
        y1 = int(y0 + tier_h)
        ry_t = max(int(wt * 0.082), int(15 * S))
        ry_b = max(int(wb * 0.082), int(13 * S))
        centers_norm.append(((y0 + ry_t * 0.70 + y1 + ry_b * 0.30) * 0.5) / H)

        base = tier_rgbs[i]
        light = _mix(base, (255, 255, 255), 0.26)
        dark = _mix(base, (18, 28, 32), 0.22)
        cap_fill = _mix(base, (255, 255, 255), 0.36)
        cap_rim = _mix(base, (255, 255, 255), 0.55)
        for y in range(y0, y1 + ry_b + 1):
            if y <= y1:
                frac = (y - y0) / max(1.0, (y1 - y0))
                half_w = (wt * (1.0 - frac) + wb * frac) * 0.5
            else:
                dy = (y - y1) / max(1.0, ry_b)
                if dy >= 1.0:
                    continue
                half_w = (wb * 0.5) * math.sqrt(max(0.0, 1.0 - dy * dy))
            xl = max(0, int(cx - half_w))
            xr = min(W - 1, int(cx + half_w))
            span = max(1.0, xr - xl)
            v_shade = 0.08 * ((y - y0) / max(1.0, (y1 - y0 + ry_b)))
            for x in range(xl, xr + 1):
                u = (x - xl) / span
                if u < 0.32:
                    col = _mix(_mix(base, dark, 0.16), light, u / 0.32)
                else:
                    col = _mix(light, dark, ((u - 0.32) / 0.68) ** 1.15)
                if v_shade > 0:
                    col = _mix(col, dark, v_shade)
                px[x, y] = (*col, 255)
        draw.ellipse([cx - wt * 0.5, y0 - ry_t, cx + wt * 0.5, y0 + ry_t], fill=(*cap_fill, 255), outline=(*cap_rim, 255), width=int(2 * S))
        draw.ellipse([cx - wt * 0.455, y0 - ry_t * 0.68, cx + wt * 0.455, y0 + ry_t * 0.68], fill=(*_mix(base, (255, 255, 255), 0.20), 255))

    if cache_dir:
        os.makedirs(cache_dir, exist_ok=True)
        out_png = os.path.join(cache_dir, f"_funnel_{n_tiers}tier_{palette.name}.png")
    else:
        fd, out_png = tempfile.mkstemp(prefix=f"funnel_{n_tiers}tier_", suffix=".png")
        os.close(fd)
    im.resize((W // S, H // S), Image.Resampling.LANCZOS).save(out_png)

    # Fit exact 900:1100 aspect ratio inside left 56% of card
    max_fw = min(iw * 0.56, ih * (900.0 / 1100.0) * 0.96)
    fun_h = max_fw * (1100.0 / 900.0)
    fun_x = il + 0.04
    fun_y = it + (ih - fun_h) * 0.5
    slide.shapes.add_picture(out_png, Inches(fun_x), Inches(fun_y), width=Inches(max_fw), height=Inches(fun_h))

    for i, (yf, (metric_str, label_str)) in enumerate(zip(centers_norm, stages)):
        cy_pos = fun_y + fun_h * yf
        is_hi = (eff_hi is not None and i == eff_hi)
        lum = 0.299 * tier_rgbs[i][0] + 0.587 * tier_rgbs[i][1] + 0.114 * tier_rgbs[i][2]
        num_hex = black if lum > 155 else "#FFFFFF"
        add_textbox(
            slide, fun_x + 0.14, cy_pos - 0.22, max_fw - 0.28, 0.44,
            metric_str, 18, num_hex, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
        )
        add_textbox(
            slide, fun_x + max_fw + 0.12, cy_pos - 0.26, max(0.8, iw - max_fw - 0.16), 0.52,
            label_str, 18, palette.accent if is_hi else black, bold=True, anchor=MSO_ANCHOR.MIDDLE
        )


def add_radial_hub_list(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    hub_value: str,
    hub_label: str,
    items: Sequence[Tuple[str, str, str, Optional[str]]],
    palette: Palette,
    card_style: str = "nested",
    highlight_index: Optional[int] = None,
) -> None:
    """
    Clean Hub-and-List Breakdown (fixed core circle anti-wrap + single-color textured cards + pure black text):
      - Left: spacious concentric core circle (`hub_value` + `hub_label`) that never wraps 3-digit numbers
      - Right: single primary color textured cards (only `highlight_index` emphasized in accent when specified)
    """
    black = "#141414"
    n = max(len(items), 1)
    eff_hi = (n + highlight_index) if (highlight_index is not None and highlight_index < 0) else highlight_index
    r_out = min(width * 0.27, height * 0.36, 1.58)
    r_in = r_out * 0.85
    cx = left + r_out * 0.50 + 0.02
    cy = top + height * 0.50

    outer_ring = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx - r_out * 0.5), Inches(cy - r_out * 0.5), Inches(r_out), Inches(r_out)
    )
    outer_ring.name = "hub_ring"
    outer_ring.fill.background()
    outer_ring.line.color.rgb = rgb(palette.hairline)
    outer_ring.line.width = Pt(1.2)
    strip_shape_shadow(outer_ring)

    core = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx - r_in * 0.5), Inches(cy - r_in * 0.5), Inches(r_in), Inches(r_in)
    )
    core.fill.solid()
    core.fill.fore_color.rgb = rgb(palette.primary)
    core.line.fill.background()
    strip_shape_shadow(core)
    val_pt = 26 if len(hub_value) <= 4 else 22
    ctf = core.text_frame
    ctf.word_wrap = False
    ctf.margin_left = ctf.margin_right = ctf.margin_top = ctf.margin_bottom = 0
    ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
    populate_formatted_text(
        ctf,
        [(hub_value + "\n", {"size": val_pt, "bold": True, "color": "#FFFFFF"}),
         (hub_label, {"size": 16, "bold": True, "color": "#FFFFFF"})],
        16, "#FFFFFF", align=PP_ALIGN.CENTER, line_spacing=1.12
    )

    list_l = left + r_out + 0.16
    list_w = max(2.0, width - r_out - 0.16)
    row_gap = 0.14
    row_h = (height - row_gap * max(n - 1, 0)) / n

    for idx, raw_item in enumerate(items):
        if len(raw_item) >= 4:
            tag_str, title_str, desc_str, custom_hex = raw_item[0], raw_item[1], raw_item[2], raw_item[3]
            statement = f"{str(title_str).strip()} {str(desc_str).strip()}".strip() if str(desc_str or "").strip() else str(title_str).strip()
        elif len(raw_item) == 3:
            tag_str, statement, custom_hex = str(raw_item[0]), str(raw_item[1]).strip(), raw_item[2]
        else:
            tag_str, statement, custom_hex = f"{idx + 1:02d}", str(raw_item[0]).strip(), None
        ry = top + idx * (row_h + row_gap)
        is_hi = (eff_hi is not None and idx == eff_hi) or (custom_hex == palette.accent)
        col = custom_hex or (palette.accent if is_hi else palette.primary)
        il, it, iw, ih = add_textured_card(slide, list_l, ry, list_w, row_h, palette, variant=card_style, highlight=is_hi)
        badge_d = min(0.38, max(0.32, ih * 0.52))
        add_badge_circle(slide, il + 0.02, it + (ih - badge_d) * 0.5, badge_d, str(tag_str), col, font_pt=16)
        tx = il + badge_d + 0.12
        tw = max(0.6, iw - badge_d - 0.12)
        stmt_pt = 16 if _visual_line_width_in(statement, 18) > (tw - 0.08) else 18
        add_textbox(
            slide, tx, it, tw, ih, statement, stmt_pt,
            palette.accent if is_hi else black, bold=True, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.18,
        )


def add_milestone_timeline(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    steps: Sequence[Tuple[str, str, str, Optional[str]]],
    palette: Palette,
    staggered: bool = False,
    highlight_index: Optional[int] = None,
) -> None:
    """
    Editorial Horizontal Node Timeline / Evolution Track (ONLY for true chronological or linear step sequences!):
      - Draws ALL spine segments BEFORE nodes (zero z-order overlap)
      - Tight 0.01in inner circle margins + `word_wrap=False` so '01'-'05' never wrap vertically
      - Box-free open-paper typography with subtle stem hairlines (symmetric & non-AI)
      - `steps`: 3-5 tuples of `(node_label, step_title, concise_desc, optional_accent_hex)`
    """
    n = max(len(steps), 1)
    eff_hi = (n + highlight_index) if (highlight_index is not None and highlight_index < 0) else highlight_index
    col_w = width / n
    spine_y = top + (height * 0.48 if staggered else 0.72)
    node_r = 0.29

    # 1. Draw ALL spine segments first so they sit strictly behind circle nodes
    x_first = left + col_w * 0.50
    x_last = left + width - col_w * 0.50
    if n > 1:
        add_hairline(slide, x_first, spine_y, x_last, spine_y, palette.hairline, weight_pt=2.0)

    # 2. Draw circle nodes & box-free open-paper annotations on top
    for idx, (num_str, st_title, st_desc, acc_hex) in enumerate(steps):
        cx = left + (idx + 0.5) * col_w
        is_hi = (eff_hi is not None and idx == eff_hi) or (acc_hex == palette.accent)
        col = acc_hex or (palette.accent if is_hi else palette.primary)

        circ = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx - node_r), Inches(spine_y - node_r), Inches(2 * node_r), Inches(2 * node_r)
        )
        circ.fill.solid()
        circ.fill.fore_color.rgb = rgb(col)
        circ.line.fill.background()
        strip_shape_shadow(circ)
        tf = circ.text_frame
        tf.margin_left = Inches(0.01)
        tf.margin_right = Inches(0.01)
        tf.margin_top = Inches(0.01)
        tf.margin_bottom = Inches(0.01)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        populate_formatted_text(tf, num_str, 16, "#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
        tf.word_wrap = False

        pad_x = 0.14
        tw = max(1.2, col_w - 2 * pad_x)
        tx = left + idx * col_w + pad_x
        if staggered and idx % 2 == 0:
            stem_top = top + 0.10
            add_hairline(slide, cx, spine_y - node_r - 0.04, cx, spine_y - node_r - 0.24, col, weight_pt=1.2)
            add_textbox(slide, tx, stem_top, tw, 0.40, st_title, 18, col if is_hi else "#141414", bold=True, align=PP_ALIGN.CENTER)
            add_textbox(slide, tx, stem_top + 0.44, tw, max(0.60, spine_y - node_r - 0.30 - (stem_top + 0.44)), st_desc, 16, "#141414", align=PP_ALIGN.CENTER, line_spacing=1.22)
        else:
            add_hairline(slide, cx, spine_y + node_r + 0.04, cx, spine_y + node_r + 0.24, col, weight_pt=1.2)
            by = spine_y + node_r + 0.30
            bh = max(0.90, top + height - by)
            add_hairline(slide, tx + tw * 0.25, by, tx + tw * 0.75, by, col, weight_pt=1.8)
            add_textbox(slide, tx, by + 0.10, tw, 0.38, st_title, 18, col if is_hi else "#141414", bold=True, align=PP_ALIGN.CENTER)
            add_textbox(slide, tx, by + 0.52, tw, max(0.40, bh - 0.56), st_desc, 16, "#141414", align=PP_ALIGN.CENTER, line_spacing=1.22)


def add_metric_rows(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    rows: Sequence[Tuple[str, str, str, str, float, Optional[str]]],
    palette: Palette,
    highlight_index: Optional[int] = None,
) -> None:
    """
    Editorial Numbered Metric-Anchor Rows (clean, non-tacky version of '01 | text | 25% bar'):
      - Left: crisp numbered circle badge
      - Center: bold claim + concise evidence line on subtle borderless surface
      - Right: proportional horizontal accent bar + bold metric readout
      - `rows`: list of `(num_str, title, desc, metric_str, bar_frac_0_to_1, optional_hex)`
    """
    n = max(len(rows), 1)
    eff_hi = (n + highlight_index) if (highlight_index is not None and highlight_index < 0) else highlight_index
    gap = 0.16
    row_h = (height - gap * max(n - 1, 0)) / n
    badge_d = min(0.52, row_h * 0.62)
    metric_w = min(2.45, width * 0.24)
    body_l = left + badge_d + 0.22
    body_w = max(2.0, width - badge_d - 0.22 - metric_w - 0.22)
    metric_l = body_l + body_w + 0.22

    for idx, (num_str, title_str, desc_str, metric_str, frac, custom_hex) in enumerate(rows):
        ry = top + idx * (row_h + gap)
        is_hi = (eff_hi is not None and idx == eff_hi) or (custom_hex == palette.accent)
        col = custom_hex or (palette.accent if is_hi else palette.primary)

        # Left circular number badge (tight margins so '01'-'05' never wrap vertically)
        cy = ry + (row_h - badge_d) * 0.5
        circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left), Inches(cy), Inches(badge_d), Inches(badge_d))
        circ.fill.solid()
        circ.fill.fore_color.rgb = rgb(col)
        circ.line.fill.background()
        strip_shape_shadow(circ)
        ctf = circ.text_frame
        ctf.margin_left = Inches(0.01)
        ctf.margin_right = Inches(0.01)
        ctf.margin_top = Inches(0.01)
        ctf.margin_bottom = Inches(0.01)
        ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
        populate_formatted_text(ctf, num_str, 16, "#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
        ctf.word_wrap = False

        # Center editorial band
        add_tonal_plane(slide, body_l, ry, body_w, row_h, palette.surface_hi if is_hi else palette.surface_a)
        add_textbox(slide, body_l + 0.18, ry + 0.08, body_w - 0.32, 0.36, title_str, 18, col if is_hi else "#141414", bold=True)
        add_textbox(slide, body_l + 0.18, ry + 0.44, body_w - 0.32, max(0.34, row_h - 0.50), desc_str, 16, "#141414", line_spacing=1.18)

        # Right proportional metric readout + bar track
        add_tonal_plane(slide, metric_l, ry, metric_w, row_h, palette.surface_b)
        add_textbox(slide, metric_l + 0.12, ry + 0.08, metric_w - 0.24, 0.40, metric_str, 20, col, bold=True, align=PP_ALIGN.RIGHT)
        bar_y = ry + min(row_h - 0.24, 0.56)
        track_w = metric_w - 0.28
        add_tonal_plane(slide, metric_l + 0.14, bar_y, track_w, 0.12, palette.hairline)
        fill_w = max(0.08, track_w * min(max(frac, 0.05), 1.0))
        add_tonal_plane(slide, metric_l + 0.14, bar_y, fill_w, 0.12, col)


def add_gantt_chart(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    chart_title: str,
    columns: Sequence[str],
    tasks: Sequence[Tuple[str, float, float, str, Optional[str]]],
    palette: Palette,
    label_col_width: float = 2.45,
    card_style: str = "layered",
) -> None:
    """
    Editorial Phase / Gantt Track Chart inside a unified rounded textured card
    (ZERO borderless flat gray blocks, ZERO short thick top rules, strictly vertically centered bar labels!):
      - `columns`: period/phase headers (e.g., ['阶段 1', '阶段 2', '阶段 3', '阶段 4'])
      - `tasks`: list of `(task_name, start_0_to_N, end_0_to_N, bar_label, optional_hex)`
        where `start` and `end` are in `[0, len(columns)]`.
    """
    il, it, iw, ih = add_textured_card(slide, left, top, width, height, palette, variant=card_style, highlight=False)
    add_textbox(slide, il, it, iw, 0.36, chart_title, 18, "#141414", bold=True, anchor=MSO_ANCHOR.MIDDLE)

    n_cols = max(len(columns), 1)
    n_tasks = max(len(tasks), 1)
    hdr_y = it + 0.42
    hdr_h = 0.36
    grid_l = il + label_col_width
    grid_w = max(1.5, iw - label_col_width)
    col_w = grid_w / n_cols

    # Phase column headers + subtle vertical guide hairlines
    add_hairline(slide, il, hdr_y + hdr_h, il + iw, hdr_y + hdr_h, "#141414", weight_pt=0.85)
    for j, col_lbl in enumerate(columns):
        cx = grid_l + j * col_w
        add_textbox(slide, cx, hdr_y, col_w, hdr_h, col_lbl, 16, palette.primary, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if j > 0:
            add_hairline(slide, cx, hdr_y + hdr_h, cx, it + ih - 0.04, palette.hairline, weight_pt=0.6, dashed=True)

    body_t = hdr_y + hdr_h + 0.06
    body_h = max(0.8, (it + ih) - body_t - 0.04)
    row_h = body_h / n_tasks
    bar_h = min(0.38, row_h * 0.68)
    colors_cycle = [palette.primary, palette.positive, palette.accent]

    for i, (t_name, s_idx, e_idx, b_lbl, custom_hex) in enumerate(tasks):
        ry = body_t + i * row_h
        col = custom_hex or colors_cycle[i % len(colors_cycle)]
        add_textbox(slide, il, ry, label_col_width - 0.14, row_h, t_name, 16, "#141414", bold=True, anchor=MSO_ANCHOR.MIDDLE)
        s_cl = min(max(s_idx, 0.0), float(n_cols))
        e_cl = min(max(e_idx, s_cl + 0.15), float(n_cols))
        bx = grid_l + (s_cl / n_cols) * grid_w
        bw = max(0.36, ((e_cl - s_cl) / n_cols) * grid_w)
        by = ry + (row_h - bar_h) * 0.5
        bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(by), Inches(bw), Inches(bar_h))
        bar.fill.solid()
        bar.fill.fore_color.rgb = rgb(col)
        bar.line.fill.background()
        try:
            bar.adjustments[0] = 0.22
        except Exception:
            pass
        strip_shape_shadow(bar)
        if b_lbl:
            add_textbox(
                slide, bx + 0.02, by, bw - 0.04, bar_h, b_lbl, 16, "#FFFFFF",
                bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0
            )
        if i < n_tasks - 1:
            add_hairline(slide, il, ry + row_h, il + iw, ry + row_h, palette.hairline, weight_pt=0.65)


def add_kpi_header_strip(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    kpis: Sequence[Tuple[str, str, str, Optional[str]]],
    palette: Palette,
) -> None:
    """
    Restrained Editorial KPI Header Strip (top 1/3 dashboard band paired with charts/breakdown below):
      - `kpis`: 3-4 tuples of `(big_value, label, delta_or_subtext, optional_accent_hex)`
      - Uses flat tonal contrast & short top pigment rails (ZERO gradients or tacky 3D boxes).
    """
    cols = split_columns((left, top, width, height), ratios=[1.0] * max(len(kpis), 1), gap=0.24)
    for idx, ((kx, ky, kw, kh), (val_str, lbl_str, sub_str, custom_hex)) in enumerate(zip(cols, kpis)):
        is_hi = (idx == 0)
        col = custom_hex or (palette.accent if is_hi else palette.primary)
        bg = palette.surface_hi if is_hi else palette.surface_a
        add_tonal_plane(slide, kx, ky, kw, kh, bg, top_rule_hex=col, top_rule_pt=3.0, top_rule_width=min(1.4, kw * 0.45))
        add_textbox(slide, kx + 0.20, ky + 0.12, kw - 0.40, 0.32, lbl_str, 16, "#141414", bold=True)
        add_textbox(slide, kx + 0.20, ky + 0.44, kw - 0.40, 0.56, val_str, 28, col, bold=True)
        add_textbox(slide, kx + 0.20, ky + 1.04, kw - 0.40, max(0.32, kh - 1.12), sub_str, 16, "#141414")


def add_open_editorial_columns(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: Sequence[Tuple[str, str, str, str, Optional[str]]],
    palette: Palette,
    show_v_dividers: bool = False,
    card_style: str = "layered",
    highlight_index: Optional[int] = None,
) -> None:
    """
    Textured Multi-Column Editorial Cards (defaults to Style G 'layered' or Style K 'nested'):
      - Every column sits inside a refined soft-radius textured card (`add_textured_card`),
        never bare floating lines and never sharp 90-degree AI boxes.
      - `items`: 2-4 tuples of `(num_str, tag_str, title_str, body_str, optional_accent_hex)`
    """
    n = max(len(items), 1)
    eff_hi = (n + highlight_index) if (highlight_index is not None and highlight_index < 0) else highlight_index
    gap = 0.34
    cols = split_columns((left, top, width, height), ratios=[1.0] * n, gap=gap)

    for idx, ((cx, cy, cw, ch), (num_str, tag_str, title_str, body_str, custom_hex)) in enumerate(zip(cols, items)):
        is_hi = (eff_hi is not None and idx == eff_hi) or (custom_hex == palette.accent)
        col = custom_hex or (palette.accent if is_hi else palette.primary)
        il, it, iw, ih = add_textured_card(
            slide, cx, cy, cw, ch, palette,
            variant=card_style, highlight=is_hi, radius=0.10
        )
        add_textbox(slide, il, it - 0.04, 0.82, 0.50, num_str, 26, col, bold=True)
        add_textbox(slide, il + 0.78, it + 0.06, iw - 0.78, 0.34, tag_str, 16, "#141414", bold=True)
        add_textbox(slide, il, it + 0.52, iw, 0.40, title_str, 18, "#141414", bold=True)
        add_hairline(slide, il, it + 0.96, il + iw, it + 0.96, palette.hairline, weight_pt=0.70)
        add_textbox(slide, il, it + 1.06, iw, max(0.50, ih - 1.06), body_str, 16, "#141414", line_spacing=1.24)


def add_two_stage_cycle(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    stage1: Tuple[str, str, str, Sequence[Tuple[str, str, str]], Optional[str]],
    stage2: Tuple[str, str, str, Sequence[Tuple[str, str, str]], Optional[str]],
    palette: Palette,
    bridge_label: Optional[str] = None,
    feedback_label: Optional[str] = None,
    card_style: str = "layered",
) -> None:
    """
    Dedicated Two-Stage Coupled Mechanism Diagram (both stages share ONE unified `card_style`!):
      - Left Stage 1 & Right Stage 2 use the SAME `card_style` from `APPROVED_CARD_STYLES`
        (Stage 2 adds subtle tonal emphasis via `highlight=True`).
      - Center: explicit cross-stage solid arrow + concise bridge label
      - Bottom: optional Calder feedback arc closing the iterative loop
      - `stage1` / `stage2`: `(stage_tag, stage_title, role_subtitle, substeps, opt_accent_hex)`
        where `substeps` is a sequence of 2 `(step_badge, step_title, step_desc)` tuples.
    """
    arc_h = 0.74 if feedback_label else 0.0
    stage_h = max(2.2, height - arc_h)
    bridge_w = 1.48
    stage_w = (width - bridge_w) * 0.50
    s1_l = left
    s2_l = left + stage_w + bridge_w

    def _draw_stage(sx: float, st_data, is_right: bool) -> None:
        st_tag, st_title, st_role, substeps, custom_hex = st_data
        col = custom_hex or (palette.accent if is_right else palette.primary)
        add_textured_card(
            slide, sx, top, stage_w, stage_h, palette,
            variant=card_style, highlight=is_right, radius=0.08
        )

        # Stage header
        add_textbox(slide, sx + 0.24, top + 0.16, stage_w - 0.48, 0.32, st_tag, 16, col, bold=True)
        add_textbox(slide, sx + 0.24, top + 0.48, stage_w - 0.48, 0.40, st_title, 20, "#141414", bold=True)
        if st_role:
            add_textbox(slide, sx + 0.24, top + 0.88, stage_w - 0.48, 0.34, st_role, 16, "#141414")
        add_hairline(slide, sx + 0.24, top + 1.28, sx + stage_w - 0.24, top + 1.28, palette.hairline, weight_pt=0.75)

        # Internal vertical coupled sub-steps
        n_sub = max(len(substeps), 1)
        sub_top = top + 1.44
        sub_avail_h = max(1.0, stage_h - 1.62)
        arrow_gap = 0.34
        item_h = (sub_avail_h - arrow_gap * max(n_sub - 1, 0)) / n_sub
        badge_w = 0.62

        for idx, (b_txt, sub_t, sub_d) in enumerate(substeps):
            iy = sub_top + idx * (item_h + arrow_gap)
            # Crisp square/pill-free index marker
            mk = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(sx + 0.24), Inches(iy + 0.04), Inches(badge_w), Inches(0.36))
            mk.fill.solid()
            mk.fill.fore_color.rgb = rgb(col if idx == 0 else palette.ink)
            mk.line.fill.background()
            strip_shape_shadow(mk)
            mtf = mk.text_frame
            mtf.margin_left = mtf.margin_right = mtf.margin_top = mtf.margin_bottom = Inches(0.01)
            mtf.vertical_anchor = MSO_ANCHOR.MIDDLE
            populate_formatted_text(mtf, b_txt, 16, "#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            mtf.word_wrap = False

            tx = sx + 0.24 + badge_w + 0.16
            tw = stage_w - 0.48 - badge_w - 0.16
            add_textbox(slide, tx, iy, tw, 0.38, sub_t, 18, "#141414", bold=True)
            add_textbox(slide, tx, iy + 0.40, tw, max(0.40, item_h - 0.42), sub_d, 16, "#141414", line_spacing=1.20)

            if idx < n_sub - 1:
                ax = sx + 0.24 + badge_w * 0.50
                add_open_arrow(slide, ax, iy + 0.46, ax, iy + item_h + arrow_gap - 0.04, col, weight_pt=1.6, head_len=0.09)

    _draw_stage(s1_l, stage1, is_right=False)
    _draw_stage(s2_l, stage2, is_right=True)

    # Center cross-stage transition arrow
    mid_y = top + stage_h * 0.54
    add_open_arrow(slide, s1_l + stage_w + 0.14, mid_y, s2_l - 0.14, mid_y, palette.primary, weight_pt=2.4, head_len=0.13)
    if bridge_label:
        add_textbox(
            slide, s1_l + stage_w + 0.04, mid_y - 0.72, bridge_w - 0.08, 0.64,
            bridge_label, 16, palette.primary, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM, line_spacing=1.12
        )

    # Optional bottom Calder feedback arc
    if feedback_label:
        x_start = s2_l + stage_w * 0.50
        x_end = s1_l + stage_w * 0.50
        y_anc = top + stage_h + 0.08
        y_ctrl = top + stage_h + arc_h * 0.94
        add_calder_arc(slide, x_start, y_anc, (x_start + x_end) * 0.50, y_ctrl, x_end, y_anc, palette.accent, weight_pt=1.8, arrow_end=True)
        add_textbox(
            slide, left + width * 0.22, top + stage_h + 0.12, width * 0.56, 0.36,
            feedback_label, 16, palette.accent, bold=True, align=PP_ALIGN.CENTER
        )


def add_mini_flow(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    nodes: Sequence[Tuple],
    palette: Palette,
    highlight_last: bool = False,
    highlight_index: Optional[int] = None,
) -> None:
    """
    Compact Horizontal 3-4 Node Micro-Flow Chain (Tier-3 native vector logic graphic):
      - Ideal inside a card or content zone to replace plain multi-line text bullets.
      - Uses soft-rounded tinted node blocks + numbered circle badges + sleek open hairline arrows
        (ZERO chunky solid wedge triangles!) and pure black `#141414` text.
      - `nodes`: 2-5 tuples of `(title, subtext)` or `(title, subtext, optional_accent_hex)`.
      - Highlights ONLY when `highlight_index` / `highlight_last=True` / `palette.accent` is passed.
    """
    black = "#141414"
    n = max(len(nodes), 1)
    eff_hi = (n + highlight_index) if (highlight_index is not None and highlight_index < 0) else highlight_index
    conn_w = 0.42
    total_conn = max(n - 1, 0) * conn_w
    node_w = max(0.80, (width - total_conn) / n)
    badge_d = min(0.38, height * 0.28)

    for idx, raw_node in enumerate(nodes):
        title_s = str(raw_node[0])
        sub_s = str(raw_node[1]) if len(raw_node) >= 2 else ""
        custom_hex = raw_node[2] if len(raw_node) >= 3 else None
        is_hi = (
            (eff_hi is not None and idx == eff_hi)
            or (highlight_last and idx == n - 1)
            or (custom_hex == palette.accent)
        )
        col = custom_hex or (palette.accent if is_hi else palette.primary)
        acc_rgb_mf = hex_to_rgb_tuple(palette.accent)
        hi_wash = _rgb_tuple_to_hex(tuple(int(round(255 * 0.92 + acc_rgb_mf[k] * 0.08)) for k in range(3)))
        bg_hex = hi_wash if is_hi else "#FFFFFF"

        nx = left + idx * (node_w + conn_w)
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx), Inches(top), Inches(node_w), Inches(height)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = rgb(bg_hex)
        box.line.color.rgb = rgb(col if is_hi else palette.hairline)
        box.line.width = Pt(1.1 if is_hi else 0.75)
        try:
            box.adjustments[0] = 0.12
        except Exception:
            pass
        strip_shape_shadow(box)

        add_badge_circle(slide, nx + 0.12, top + 0.12, badge_d, f"{idx + 1:02d}", col, font_pt=14 if badge_d < 0.34 else 16)
        title_x = nx + 0.12 + badge_d + 0.08
        title_w = max(0.40, node_w - (0.24 + badge_d + 0.08))
        if sub_s:
            add_textbox(
                slide, title_x, top + 0.12, title_w, max(0.36, badge_d + 0.04),
                title_s, 18, palette.accent if is_hi else black, bold=True, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE
            )
            add_textbox(
                slide, nx + 0.14, top + 0.18 + badge_d + 0.04, node_w - 0.28, max(0.38, height - badge_d - 0.30),
                sub_s, 16, black, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.18
            )
        else:
            add_textbox(
                slide, title_x, top + 0.08, title_w, height - 0.16,
                title_s, 18, palette.accent if is_hi else black, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
            )

        if idx < n - 1:
            next_custom = nodes[idx + 1][2] if len(nodes[idx + 1]) >= 3 else None
            next_hi = (
                (eff_hi is not None and (idx + 1) == eff_hi)
                or (highlight_last and (idx + 1) == n - 1)
                or (next_custom == palette.accent)
            )
            arrow_col = palette.accent if next_hi else palette.primary
            cy_mid = top + height * 0.50
            add_open_arrow(slide, nx + node_w + 0.05, cy_mid, nx + node_w + conn_w - 0.05, cy_mid, arrow_col, weight_pt=1.4, head_len=0.10)


def add_paired_contrast(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    pairs: Sequence[Tuple[str, str, str]],
    palette: Palette,
    left_header: str = "既有参考方案",
    right_header: str = "本课题适配方案",
    card_style: str = "layered",
) -> None:
    """
    Left-Reference -> Right-Project-Adaptation Paired Contrast Chain (Tier-3 native vector logic graphic):
      - Compares baseline/reference mechanisms on the left against project-specific adaptations on
        the right across 2-4 aligned rows linked by sleek editorial open arrows (ZERO chunky wedges).
      - `pairs`: 2-4 tuples of `(dimension_tag, left_text, right_text)`.
      - Pure black `#141414` body text throughout; right column emphasizes adaptations cleanly.
    """
    black = "#141414"
    hdr_h = 0.42
    has_dims = any(str(d or "").strip() for d, _, _ in pairs)
    dim_w = 1.38 if has_dims else 0.0
    dim_gap = 0.18 if has_dims else 0.0
    chev_col_w = 0.54
    col_w = max(1.6, (width - dim_w - dim_gap - chev_col_w) * 0.50)
    left_x = left + dim_w + dim_gap
    right_x = left_x + col_w + chev_col_w

    # Column headers
    add_textbox(slide, left_x + 0.08, top, col_w - 0.16, hdr_h, left_header, 18, palette.primary, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    add_textbox(slide, right_x + 0.08, top, col_w - 0.16, hdr_h, right_header, 18, palette.accent, bold=True, anchor=MSO_ANCHOR.MIDDLE)

    body_t = top + hdr_h + 0.08
    body_h = max(0.8, height - hdr_h - 0.08)
    n = max(len(pairs), 1)
    row_gap = 0.16
    row_h = (body_h - row_gap * max(n - 1, 0)) / n

    for idx, (dim_tag, l_txt, r_txt) in enumerate(pairs):
        ry = body_t + idx * (row_h + row_gap)
        if has_dims and str(dim_tag or "").strip():
            add_textbox(
                slide, left, ry, dim_w, row_h, str(dim_tag).strip(), 18,
                palette.primary, bold=True, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
            )
        il, it, iw, ih = add_textured_card(slide, left_x, ry, col_w, row_h, palette, variant=card_style, highlight=False)
        rl, rt, rw, rh = add_textured_card(slide, right_x, ry, col_w, row_h, palette, variant=card_style, highlight=True)

        add_textbox(slide, il, it, iw, ih, l_txt, 16, black, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
        add_textbox(slide, rl, rt, rw, rh, r_txt, 16, black, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

        # Center sleek editorial open arrow bridge
        cy_mid = ry + row_h * 0.50
        add_open_arrow(slide, left_x + col_w + 0.10, cy_mid, right_x - 0.10, cy_mid, palette.accent, weight_pt=1.6, head_len=0.11)


def add_split_dark_panel(
    slide,
    palette: Palette,
    side: str = "left",
    ratio: float = 0.50,
    bg_hex: Optional[str] = None,
) -> Tuple[Tuple[float, float, float, float], Tuple[float, float, float, float]]:
    """
    50/50 Full-Bleed Deep-Contrast Split Panel (editorial pacing accent, 1-2 key turning-point slides/deck):
      - Fills one full-height half (`0..7.5"`) with a refined deep palette tone (`bg_hex` defaults to
        `palette.primary` — never harsh raw black) while keeping the opposite half clean archival paper.
      - Returns `(dark_content_box, light_content_box)` safe padded rectangles for placing white text
        on the dark side and pure-black text on the light side.
    """
    slide_w, slide_h = 13.333, 7.5
    r = min(max(ratio, 0.35), 0.65)
    dark_w = slide_w * r
    light_w = slide_w - dark_w
    fill_c = bg_hex or palette.primary

    if side == "right":
        panel_x = light_w
        panel = add_tonal_plane(slide, panel_x, 0.0, dark_w, slide_h, fill_c)
        panel.name = "split_dark_panel:right"
        dark_box = (round(panel_x + 0.62, 3), 0.72, round(dark_w - 1.24, 3), 6.06)
        light_box = (0.72, 0.72, round(light_w - 1.34, 3), 6.06)
    else:
        panel = add_tonal_plane(slide, 0.0, 0.0, dark_w, slide_h, fill_c)
        panel.name = "split_dark_panel:left"
        dark_box = (0.72, 0.72, round(dark_w - 1.34, 3), 6.06)
        light_box = (round(dark_w + 0.62, 3), 0.72, round(light_w - 1.34, 3), 6.06)

    return dark_box, light_box


def add_split_showcase_panel(
    slide,
    box: Tuple[float, float, float, float],
    palette: Palette,
    left_ratio: float = 0.40,
    gap: float = 0.38,
    panel_hex: Optional[str] = None,
    card_style: Optional[str] = None,
) -> Tuple[Tuple[float, float, float, float], Tuple[float, float, float, float]]:
    """
    40/60 Asymmetric Split (Open Left Claims + Framed Right Showcase Tray):
      - Left 40% stays open paper (ideal for clean thesis + `add_accent_bullets`, zero heavy box).
      - Right 60% mounts a soft matte tonal tray (`palette.surface_a`) cradling a crisp ivory `#FCFBF8`
        showcase card (or optional `card_style`) for figures, examples, or code snippets.
      - Returns `(left_box, right_inner_box)`.
    """
    left_box, right_box = split_columns(box, ratios=(left_ratio, 1.0 - left_ratio), gap=gap)
    rl, rt, rw, rh = right_box
    if card_style:
        r_inner = add_textured_card(slide, rl, rt, rw, rh, palette, variant=card_style, highlight=False)
    else:
        tray = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rl), Inches(rt), Inches(rw), Inches(rh))
        tray.fill.solid()
        tray.fill.fore_color.rgb = rgb(panel_hex or palette.surface_a)
        tray.line.fill.background()
        try:
            tray.adjustments[0] = 0.06
        except Exception:
            pass
        strip_shape_shadow(tray)

        pad = 0.18
        inner = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(rl + pad), Inches(rt + pad), Inches(rw - 2 * pad), Inches(rh - 2 * pad)
        )
        inner.fill.solid()
        inner.fill.fore_color.rgb = rgb("#FCFBF8")
        inner.line.color.rgb = rgb(palette.hairline)
        inner.line.width = Pt(0.75)
        try:
            inner.adjustments[0] = 0.05
        except Exception:
            pass
        strip_shape_shadow(inner)
        r_inner = (
            round(rl + pad + 0.20, 3),
            round(rt + pad + 0.18, 3),
            round(max(0.4, rw - 2 * pad - 0.40), 3),
            round(max(0.4, rh - 2 * pad - 0.36), 3),
        )
    return left_box, r_inner


def add_accent_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: Sequence[Union[str, Tuple[str, str], Sequence[Tuple[str, dict]]]],
    palette: Palette,
    font_pt: float = 18.0,
    dot_hex: Optional[str] = None,
    text_hex: str = "#141414",
    highlight_indices: Sequence[int] = (),
) -> None:
    """
    Editorial Accent-Dot Bullet List (3-5 concise statements, zero heavy boxes):
      - Replaces generic black `•` bullets with crisp 0.11" solid `palette.accent` circular dots
        paired with pure-black (`#141414`, or `#FFFFFF` on dark panels) >=18pt statements.
      - Each item can be a plain string, a `(bold_lead, rest_text)` tuple, or rich run list.
    """
    n = max(len(items), 1)
    row_gap = 0.18
    row_h = max(0.44, (height - row_gap * max(n - 1, 0)) / n)
    dot_d = 0.11
    d_col = dot_hex or palette.accent
    hi_set = set(highlight_indices)

    for idx, item in enumerate(items):
        ry = top + idx * (row_h + row_gap)
        is_hi = idx in hi_set
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(left + 0.02), Inches(ry + (row_h - dot_d) * 0.5), Inches(dot_d), Inches(dot_d)
        )
        dot.name = "accent_bullet_dot"
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(d_col)
        dot.line.fill.background()
        strip_shape_shadow(dot)

        tx = left + dot_d + 0.18
        tw = max(0.6, width - dot_d - 0.20)
        if isinstance(item, tuple) and len(item) == 2 and isinstance(item[0], str) and isinstance(item[1], str):
            lead_c = palette.accent if (is_hi and text_hex != "#FFFFFF") else text_hex
            runs = [
                (item[0], {"bold": True, "color": lead_c}),
                (item[1], {"bold": False, "color": text_hex}),
            ]
            add_textbox(slide, tx, ry, tw, row_h, runs, font_pt, text_hex, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.22)
        else:
            t_col = palette.accent if (is_hi and text_hex != "#FFFFFF") else text_hex
            add_textbox(slide, tx, ry, tw, row_h, item, font_pt, t_col, bold=is_hi, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.22)


def add_section_divider(
    slide,
    section_num: str,
    title: str,
    palette: Palette,
    subtitle: Optional[str] = None,
    outline_items: Optional[Sequence[Union[str, Tuple[str, str]]]] = None,
    active_index: int = 0,
    art_motif: Optional[str] = None,
    tone: str = "warm_gray",
) -> None:
    """
    Asymmetric Gallery-Style Section Divider Slide (for decks >= 12 slides):
      - `tone="warm_gray"` (default): matte archival warm/cool gray backdrop one step deeper than
        `palette.surface_a` (creates an unmistakable chapter breathing pause, like `#DEDBD1`).
      - `tone="deep_primary"`: full-bleed `palette.primary` dark divider with crisp white type.
      - `tone="paper"`: keeps standard `palette.paper` slide background.
      - Left golden zone: understated large section index + short accent rule + bold core title.
      - Right zone (optional `outline_items`): vertical hairline + full-deck miniature roadmap.
    """
    is_dark = (tone == "deep_primary")
    if tone == "warm_gray":
        sa_rgb = hex_to_rgb_tuple(palette.surface_a)
        bg_hex = _rgb_tuple_to_hex((
            int(round(sa_rgb[0] * 0.65 + 195 * 0.35)),
            int(round(sa_rgb[1] * 0.65 + 190 * 0.35)),
            int(round(sa_rgb[2] * 0.65 + 180 * 0.35)),
        ))
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = rgb(bg_hex)
    elif is_dark:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = rgb(palette.primary)

    has_outline = bool(outline_items)
    left_x = 0.88
    left_w = 6.75 if has_outline else 9.60

    num_col = "#FFFFFF" if is_dark else _rgb_tuple_to_hex(_blend_rgb(hex_to_rgb_tuple(palette.primary), (255, 255, 255), 0.55))
    rule_col = palette.accent if is_dark else palette.primary
    title_col = "#FFFFFF" if is_dark else "#141414"
    line_col = "#8FA3AA" if is_dark else palette.hairline

    add_textbox(slide, left_x, 1.68, 2.40, 0.96, section_num, 54, num_col, bold=True, is_title=True)
    add_hairline(slide, left_x, 2.78, left_x + 1.48, 2.78, rule_col, weight_pt=3.0)
    add_textbox(slide, left_x, 3.00, left_w, 1.32, title, 34, title_col, bold=True, line_spacing=1.18, is_title=True)
    if subtitle:
        add_textbox(slide, left_x, 4.42, left_w, 1.15, subtitle, 20, title_col, line_spacing=1.28)

    if has_outline and outline_items is not None:
        div_x = 8.02
        n_items = len(outline_items)
        row_h = min(0.76, 4.00 / max(n_items, 1))
        total_h = row_h * n_items
        start_y = max(1.70, 3.75 - total_h * 0.50)
        add_hairline(slide, div_x, start_y - 0.16, div_x, start_y + total_h + 0.16, line_col, weight_pt=0.75)

        for idx, raw_item in enumerate(outline_items):
            if isinstance(raw_item, (tuple, list)) and len(raw_item) >= 2:
                num_s, lbl_s = str(raw_item[0]), str(raw_item[1])
            else:
                num_s, lbl_s = f"{idx + 1:02d}", str(raw_item)
            ry = start_y + idx * row_h
            is_act = (idx == active_index)
            if is_act:
                dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(div_x - 0.06), Inches(ry + 0.16), Inches(0.12), Inches(0.12))
                dot.fill.solid()
                dot.fill.fore_color.rgb = rgb(palette.accent)
                dot.line.fill.background()
                strip_shape_shadow(dot)
            if is_dark:
                c_num = palette.accent if is_act else "#C7D2D6"
                c_lbl = "#FFFFFF" if is_act else "#C7D2D6"
            else:
                c_num = palette.primary if is_act else "#4A5256"
                c_lbl = "#141414" if is_act else "#4A5256"
            add_textbox(
                slide, div_x + 0.26, ry + 0.02, 0.56, row_h - 0.04, num_s,
                18 if is_act else 16, c_num,
                bold=is_act, anchor=MSO_ANCHOR.TOP,
            )
            add_textbox(
                slide, div_x + 0.86, ry + 0.02, 3.78, row_h - 0.04, lbl_s,
                18 if is_act else 16, c_lbl,
                bold=is_act, anchor=MSO_ANCHOR.TOP,
            )

    if art_motif:
        add_art_accent(slide, art_motif, palette, left=left_x, top=5.72, scale=0.82)


def add_standalone_qa_slide(
    slide,
    palette: Palette,
    title: str = "感谢聆听",
    qa_label: str = "Q & A",
    subtitle_lines: Optional[Sequence[str]] = None,
    hero_img_path: Optional[str] = None,
    blend_hero_onto_paper: bool = True,
    blurred_backdrop_path: Optional[str] = None,
    cache_dir: Optional[str] = None,
) -> None:
    """
    Standalone Gallery Closing & Q&A Final Slide (strictly separated from Summary/Outlook!).
    Echoes the asymmetric left-typography + right-hero-visual composition of the Cover slide.
    """
    if blurred_backdrop_path and os.path.exists(blurred_backdrop_path):
        c_path = os.path.join(cache_dir, "closing_backdrop.png") if cache_dir else None
        add_blurred_backdrop(
            slide, blurred_backdrop_path, palette, anchor="right",
            opacity=0.16, blur_radius=4.8, fade_start=0.50, fade_end=0.92, cache_path=c_path,
        )

    add_textbox(
        slide, 0.88, 1.85, 5.40, 1.05,
        title, size_pt=48.0, color_hex=palette.ink, bold=True,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM,
    )
    add_textbox(
        slide, 0.88, 2.98, 5.40, 0.75,
        qa_label, size_pt=32.0, color_hex=palette.accent, bold=True,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
    )
    add_hairline(slide, 0.88, 3.92, 5.20, 3.92, palette.primary, weight_pt=1.2)

    lines = list(subtitle_lines) if subtitle_lines else ["欢迎各位老师与同仁批评指正"]
    runs: List[Tuple[str, dict]] = []
    for idx, line in enumerate(lines):
        suffix = "\n" if idx < len(lines) - 1 else ""
        runs.append((line + suffix, {
            "color": palette.ink if idx == 0 else palette.primary,
            "size": 20.0,
            "bold": True,
        }))
    add_textbox(
        slide, 0.88, 4.18, 5.40, 1.35,
        runs, size_pt=20.0, color_hex=palette.ink, bold=True, line_spacing=1.55,
    )

    if hero_img_path and os.path.exists(hero_img_path):
        img_to_use = hero_img_path
        if blend_hero_onto_paper:
            b_dir = cache_dir or tempfile.gettempdir()
            os.makedirs(b_dir, exist_ok=True)
            img_to_use = os.path.join(b_dir, "closing_hero_blended.png")
            multiply_onto_paper(hero_img_path, palette.paper, img_to_use)
        place_picture_fit(slide, img_to_use, 6.50, 1.05, 6.05, 5.15, padding=0.05)


def add_closing_qa_slide(
    slide,
    header_title: str,
    contributions: Sequence[Tuple[str, str, str, str, Optional[str]]],
    outlook_items: Sequence[str],
    palette: Palette,
    card_style: str = "layered",
    outlook_title: str = "局限与未来演进",
    qa_title: str = "Q & A",
    qa_subtitle: str = "感谢聆听，欢迎各位批评指正",
    presenter_info: Optional[str] = None,
    highlight_phrase: Optional[str] = None,
    page_num: Optional[int] = None,
    dark_mode: bool = False,
) -> None:
    """
    Contribution-Anchor Closing & Q&A Slide (never a bare 'Thank You' screen!):
      - `dark_mode=False` (default): warm paper + unified `card_style` from `APPROVED_CARD_STYLES`.
      - `dark_mode=True` (optional dramatic closing for tech/proposal decks): deep palette-matched
        charcoal/primary background with crisp white typography and `palette.accent` highlights.
      - Top 60%: 2-3 uniform contribution cards `(num_str, tag_str, title_str, body_str, opt_accent_hex)`.
      - Bottom 40%: Left outlook/limitations card + Right Q&A anchor card.
      - `presenter_info` is optional and ONLY rendered when explicitly provided by the user.
    """
    box = content_box(has_takeaway=False)
    top_row, bot_row = split_rows(box, ratios=(0.58, 0.42), gap=0.28)

    if dark_mode:
        p_rgb = hex_to_rgb_tuple(palette.primary)
        bg_hex = _rgb_tuple_to_hex(_blend_rgb(p_rgb, (20, 22, 24), 0.58))
        card_bg = _rgb_tuple_to_hex(_blend_rgb(p_rgb, (34, 38, 42), 0.45))
        card_hi_bg = _rgb_tuple_to_hex(_blend_rgb(hex_to_rgb_tuple(palette.accent), (30, 24, 24), 0.35))
        rule_hex = _rgb_tuple_to_hex(_blend_rgb(p_rgb, (255, 255, 255), 0.28))

        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = rgb(bg_hex)

        # Dark-mode minimalist header
        add_textbox(slide, 0.72, 0.38, 11.2, 0.56, header_title, 26, "#FFFFFF", bold=True, is_title=True)
        if page_num is not None:
            p_str = f"{page_num:02d}" if isinstance(page_num, int) else str(page_num)
            add_textbox(slide, 11.85, 0.44, 0.76, 0.38, p_str, 16, "#FFFFFF", align=PP_ALIGN.RIGHT)
        add_hairline(slide, 0.72, 0.98, 12.61, 0.98, rule_hex, weight_pt=0.75)

        def _dark_card(cx: float, cy: float, cw: float, ch: float, is_hi: bool = False):
            sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(ch))
            sh.fill.solid()
            sh.fill.fore_color.rgb = rgb(card_hi_bg if is_hi else card_bg)
            sh.line.color.rgb = rgb(palette.accent if is_hi else rule_hex)
            sh.line.width = Pt(1.0 if is_hi else 0.75)
            try:
                sh.adjustments[0] = 0.08
            except Exception:
                pass
            strip_shape_shadow(sh)
            return (cx + 0.24, cy + 0.20, max(0.4, cw - 0.48), max(0.4, ch - 0.40))

        n_c = max(len(contributions), 1)
        top_cols = split_columns(top_row, ratios=[1.0] * n_c, gap=0.34)
        for idx, ((cx, cy, cw, ch), (num_s, tag_s, title_s, body_s, custom_hex)) in enumerate(zip(top_cols, contributions)):
            il, it, iw, ih = _dark_card(cx, cy, cw, ch, is_hi=False)
            num_c = custom_hex or "#FFFFFF"
            add_textbox(slide, il, it - 0.04, 0.80, 0.48, num_s, 26, num_c, bold=True)
            add_textbox(slide, il + 0.76, it + 0.06, iw - 0.76, 0.34, tag_s, 16, "#FFFFFF", bold=True)
            add_textbox(slide, il, it + 0.50, iw, 0.42, title_s, 18, "#FFFFFF", bold=True)
            add_hairline(slide, il, it + 0.96, il + iw, it + 0.96, rule_hex, weight_pt=0.70)
            add_textbox(slide, il, it + 1.06, iw, max(0.50, ih - 1.06), body_s, 16, "#FFFFFF", line_spacing=1.22)

        bot_left, bot_right = split_columns(bot_row, ratios=(0.62, 0.38), gap=0.34)
        ol, ot, ow, oh = _dark_card(*bot_left, is_hi=False)
        add_textbox(slide, ol, ot, ow, 0.38, outlook_title, 18, palette.accent, bold=True)
        add_hairline(slide, ol, ot + 0.42, ol + ow, ot + 0.42, rule_hex, weight_pt=0.70)
        outlook_body = "\n".join(str(x).strip() for x in outlook_items if str(x).strip())
        add_textbox(slide, ol, ot + 0.50, ow, max(0.60, oh - 0.50), outlook_body, 16, "#FFFFFF", line_spacing=1.28)

        ql, qt, qw, qh = _dark_card(*bot_right, is_hi=True)
        add_textbox(slide, ql, qt + 0.04, qw, 0.54, qa_title, 28, "#FFFFFF", bold=True, is_title=True)
        add_textbox(slide, ql, qt + 0.62, qw, 0.62, qa_subtitle, 18, "#FFFFFF", line_spacing=1.22)
        if presenter_info:
            add_textbox(slide, ql, qt + max(1.18, qh - 0.42), qw, 0.40, presenter_info, 16, "#FFFFFF")
        return

    add_header(slide, header_title, palette, highlight_phrase=highlight_phrase, page_num=page_num)

    # Top row: 2-3 core contributions (same card_style, neutral surface so Q&A card pops)
    n_c = max(len(contributions), 1)
    top_cols = split_columns(top_row, ratios=[1.0] * n_c, gap=0.34)
    for idx, ((cx, cy, cw, ch), (num_s, tag_s, title_s, body_s, custom_hex)) in enumerate(zip(top_cols, contributions)):
        col = custom_hex or palette.primary
        il, it, iw, ih = add_textured_card(
            slide, cx, cy, cw, ch, palette, variant=card_style, highlight=False, radius=0.10
        )
        add_textbox(slide, il, it - 0.04, 0.80, 0.48, num_s, 26, col, bold=True)
        add_textbox(slide, il + 0.76, it + 0.06, iw - 0.76, 0.34, tag_s, 16, "#141414", bold=True)
        add_textbox(slide, il, it + 0.50, iw, 0.42, title_s, 18, "#141414", bold=True)
        add_hairline(slide, il, it + 0.96, il + iw, it + 0.96, palette.hairline, weight_pt=0.70)
        add_textbox(slide, il, it + 1.06, iw, max(0.50, ih - 1.06), body_s, 16, "#141414", line_spacing=1.22)

    # Bottom row: Left outlook card + Right highlight=True Q&A card (same card_style!)
    bot_left, bot_right = split_columns(bot_row, ratios=(0.62, 0.38), gap=0.34)
    ol, ot, ow, oh = add_textured_card(
        slide, *bot_left, palette, variant=card_style, highlight=False, radius=0.10
    )
    add_textbox(slide, ol, ot, ow, 0.38, outlook_title, 18, palette.primary, bold=True)
    add_hairline(slide, ol, ot + 0.42, ol + ow, ot + 0.42, palette.hairline, weight_pt=0.70)
    outlook_body = "\n".join(str(x).strip() for x in outlook_items if str(x).strip())
    add_textbox(slide, ol, ot + 0.50, ow, max(0.60, oh - 0.50), outlook_body, 16, "#141414", line_spacing=1.28)

    ql, qt, qw, qh = add_textured_card(
        slide, *bot_right, palette, variant=card_style, highlight=True, radius=0.10
    )
    add_textbox(slide, ql, qt + 0.04, qw, 0.54, qa_title, 28, palette.accent, bold=True)
    add_textbox(slide, ql, qt + 0.62, qw, 0.62, qa_subtitle, 18, "#141414", line_spacing=1.22)
    if presenter_info:
        add_textbox(slide, ql, qt + max(1.18, qh - 0.42), qw, 0.40, presenter_info, 16, "#141414")


# ---------------------------------------------------------------------------
# 5d. Content-Driven Ghosted / Blurred Edge Backdrop (NO Generic Stock!)
# ---------------------------------------------------------------------------

def _blend_rgb(c1: Tuple[int, int, int], c2: Tuple[int, int, int], t: float) -> Tuple[int, int, int]:
    return (
        int(round(c1[0] + (c2[0] - c1[0]) * t)),
        int(round(c1[1] + (c2[1] - c1[1]) * t)),
        int(round(c1[2] + (c2[2] - c1[2]) * t)),
    )


def make_blurred_backdrop(
    img_path: str,
    palette: Palette,
    out_path: str,
    anchor: str = "right",
    opacity: float = 0.16,
    blur_radius: float = 4.5,
    fade_start: float = 0.54,
    fade_end: float = 0.92,
    tint_strength: float = 0.18,
    canvas_size: Tuple[int, int] = (1600, 900),
) -> str:
    """
    Convert a content-specific visual (`img_path`, REQUIRED — e.g. a real figure cropped from the
    deck's paper/project OR a bespoke subject image generated specifically for this PPT's topic)
    into a 16:9 reading-zone-safe ghosted/blurred edge backdrop blended seamlessly into `palette.paper`.
    NEVER pass random/generic stock images; if no content visual is available, keep clean paper.
      - `anchor`: 'right' (default, keeps left 60%+ pure paper), 'bottom_right', 'top_right',
        'left', or 'full_subtle'.
      - `opacity`: peak visibility at the bleed edge (0.10-0.18 for content slides, 0.18-0.24 for covers).
      - `blur_radius`: Gaussian defocus radius at 1600x900 (default 4.5 softens edges so text always wins).
    """
    if not img_path or not os.path.exists(img_path):
        raise FileNotFoundError(f"Content-specific backdrop source image not found: {img_path!r}")

    W, H = canvas_size
    paper_rgb = hex_to_rgb_tuple(palette.paper)
    paper_img = Image.new("RGB", (W, H), paper_rgb)

    raw = Image.open(img_path)
    if raw.mode in ("RGBA", "LA") or ("transparency" in raw.info):
        rgba = raw.convert("RGBA")
        src_rgb = Image.alpha_composite(Image.new("RGBA", rgba.size, paper_rgb + (255,)), rgba).convert("RGB")
    else:
        src_rgb = raw.convert("RGB")

    sw, sh = src_rgb.size
    if anchor == "full_subtle":
        scale = max(W / max(sw, 1), H / max(sh, 1))
        nw, nh = int(round(sw * scale)), int(round(sh * scale))
        resized = src_rgb.resize((nw, nh), Image.Resampling.LANCZOS)
        ox, oy = (W - nw) // 2, (H - nh) // 2
    elif anchor in ("right", "left"):
        target_w = int(W * 0.52)
        scale = max(target_w / max(sw, 1), (H * 1.06) / max(sh, 1))
        nw, nh = int(round(sw * scale)), int(round(sh * scale))
        resized = src_rgb.resize((nw, nh), Image.Resampling.LANCZOS)
        ox = (W - int(nw * 0.88)) if anchor == "right" else int(-nw * 0.12)
        oy = (H - nh) // 2
    elif anchor == "bottom_right":
        target_w, target_h = int(W * 0.50), int(H * 0.68)
        scale = max(target_w / max(sw, 1), target_h / max(sh, 1))
        nw, nh = int(round(sw * scale)), int(round(sh * scale))
        resized = src_rgb.resize((nw, nh), Image.Resampling.LANCZOS)
        ox, oy = W - int(nw * 0.88), H - int(nh * 0.88)
    else:  # 'top_right'
        target_w, target_h = int(W * 0.50), int(H * 0.68)
        scale = max(target_w / max(sw, 1), target_h / max(sh, 1))
        nw, nh = int(round(sw * scale)), int(round(sh * scale))
        resized = src_rgb.resize((nw, nh), Image.Resampling.LANCZOS)
        ox, oy = W - int(nw * 0.88), int(-nh * 0.12)

    art = paper_img.copy()
    art.paste(resized, (ox, oy))
    art = ImageEnhance.Color(art).enhance(0.78)
    if tint_strength > 0:
        tint_layer = Image.new("RGB", (W, H), _blend_rgb(hex_to_rgb_tuple(palette.surface_hi), paper_rgb, 0.45))
        art = Image.blend(art, tint_layer, min(max(tint_strength, 0.0), 0.5))

    if blur_radius > 0:
        art = art.filter(ImageFilter.GaussianBlur(radius=blur_radius))

    # Smooth cosine-eased directional/radial fade mask (0 in reading zone -> peak opacity at bleed edge)
    op = min(max(opacity, 0.03), 0.45)
    mask = Image.new("L", (W, H), 0)
    mpx = mask.load()
    fs = min(max(fade_start, 0.0), 0.95)
    fe = max(fs + 0.05, min(fade_end, 1.0))
    span = fe - fs

    def _smooth(u: float) -> float:
        u = min(max((u - fs) / span, 0.0), 1.0)
        return 0.5 - 0.5 * math.cos(math.pi * u)

    if anchor == "right":
        row_vals = [int(round(255.0 * op * _smooth(x / max(W - 1, 1)))) for x in range(W)]
        for y in range(H):
            for x in range(W):
                mpx[x, y] = row_vals[x]
    elif anchor == "left":
        row_vals = [int(round(255.0 * op * _smooth(1.0 - x / max(W - 1, 1)))) for x in range(W)]
        for y in range(H):
            for x in range(W):
                mpx[x, y] = row_vals[x]
    elif anchor == "bottom_right":
        for y in range(H):
            ny = y / max(H - 1, 1)
            for x in range(W):
                nx = x / max(W - 1, 1)
                u = 0.65 * nx + 0.35 * ny
                mpx[x, y] = int(round(255.0 * op * _smooth(u)))
    elif anchor == "top_right":
        for y in range(H):
            ny = 1.0 - y / max(H - 1, 1)
            for x in range(W):
                nx = x / max(W - 1, 1)
                u = 0.65 * nx + 0.35 * ny
                mpx[x, y] = int(round(255.0 * op * _smooth(u)))
    else:  # 'full_subtle'
        val = int(round(255.0 * op * 0.72))
        mask = Image.new("L", (W, H), val)

    final_img = Image.composite(art, paper_img, mask)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    final_img.save(out_path, quality=95)
    return out_path


def add_blurred_backdrop(
    slide,
    img_path: str,
    palette: Palette,
    anchor: str = "right",
    opacity: float = 0.16,
    blur_radius: float = 4.5,
    fade_start: float = 0.54,
    fade_end: float = 0.92,
    tint_strength: float = 0.18,
    cache_path: Optional[str] = None,
):
    """
    Add a content-specific ghosted/blurred edge backdrop to `slide` and send it strictly behind
    all text and shapes (z-index 0). `img_path` MUST be a visual tailored to this deck's actual
    content (cropped paper/project figure or bespoke imagegen visual). Pass `cache_path` to reuse
    the rendered PNG across multiple slides in the same deck.
    """
    tmp_created = False
    if cache_path:
        bg_png = cache_path
        if not os.path.exists(bg_png):
            make_blurred_backdrop(
                img_path, palette, bg_png, anchor=anchor, opacity=opacity,
                blur_radius=blur_radius, fade_start=fade_start, fade_end=fade_end,
                tint_strength=tint_strength,
            )
    else:
        fd, bg_png = tempfile.mkstemp(suffix=".png")
        os.close(fd)
        tmp_created = True
        make_blurred_backdrop(
            img_path, palette, bg_png, anchor=anchor, opacity=opacity,
            blur_radius=blur_radius, fade_start=fade_start, fade_end=fade_end,
            tint_strength=tint_strength,
        )

    try:
        pic = slide.shapes.add_picture(bg_png, Inches(0), Inches(0), width=Inches(13.333), height=Inches(7.5))
        strip_shape_shadow(pic)
        pic.name = f"blurred_backdrop:{os.path.basename(img_path)}"
        # Move strictly behind all content shapes (right after nvGrpSpPr & grpSpPr)
        spTree = slide.shapes._spTree
        spTree.remove(pic._element)
        spTree.insert(2, pic._element)
        return pic
    finally:
        if tmp_created and os.path.exists(bg_png):
            os.remove(bg_png)


# ---------------------------------------------------------------------------
# 6. Paper Figure Cropping, Multiply Paper-Blending & Preview CLI
# ---------------------------------------------------------------------------

def multiply_onto_paper(
    img_path: str,
    paper_hex: str,
    out_path: str,
    white_point: int = 242,
    auto_trim: bool = True,
    pad_px: int = 16,
) -> str:
    """
    Seamlessly fuse a generated illustration (RGBA transparent OR white-bg RGB)
    or a white-background scientific plot onto the slide's exact paper RGB, with optional margin trim.
    WARNING: Do NOT apply to dark microscopy, H&E histology, or photographs!
    """
    raw = Image.open(img_path)
    target_rgb = hex_to_rgb_tuple(paper_hex)

    # Case 1: Transparent RGBA PNG
    if raw.mode in ("RGBA", "LA") or ("transparency" in raw.info):
        rgba = raw.convert("RGBA")
        alpha_extrema = rgba.getchannel("A").getextrema()
        if alpha_extrema and alpha_extrema[0] < 250:
            bg = Image.new("RGBA", rgba.size, target_rgb + (255,))
            composited = Image.alpha_composite(bg, rgba).convert("RGB")
            im_for_blend = composited
        else:
            im_for_blend = rgba.convert("RGB")
    else:
        im_for_blend = raw.convert("RGB")

    # Case 2: Clean near-white neutral background halo and multiply onto target paper RGB
    w, h = im_for_blend.size
    px = im_for_blend.load()
    out = Image.new("RGB", (w, h), target_rgb)
    opx = out.load()
    minx, miny, maxx, maxy = w, h, 0, 0

    for y in range(h):
        for x in range(w):
            r, g, b = px[x, y]
            # Already exact paper color (from RGBA composite) -> keep directly
            if abs(r - target_rgb[0]) <= 2 and abs(g - target_rgb[1]) <= 2 and abs(b - target_rgb[2]) <= 2:
                opx[x, y] = target_rgb
                continue
            mn, mx = min(r, g, b), max(r, g, b)
            if mn >= white_point and (mx - mn) <= 12:
                r, g, b = 255, 255, 255
            elif mn >= (white_point - 14) and (mx - mn) <= 12:
                t = (mn - (white_point - 14)) / 14.0
                r = int(r + (255 - r) * t)
                g = int(g + (255 - g) * t)
                b = int(b + (255 - b) * t)
            nr = (r * target_rgb[0]) // 255
            ng = (g * target_rgb[1]) // 255
            nb = (b * target_rgb[2]) // 255
            opx[x, y] = (nr, ng, nb)
            if abs(nr - target_rgb[0]) > 4 or abs(ng - target_rgb[1]) > 4 or abs(nb - target_rgb[2]) > 4:
                if x < minx:
                    minx = x
                if y < miny:
                    miny = y
                if x > maxx:
                    maxx = x
                if y > maxy:
                    maxy = y

    if auto_trim and maxx > minx and maxy > miny:
        out = out.crop((
            max(0, minx - pad_px),
            max(0, miny - pad_px),
            min(w, maxx + pad_px),
            min(h, maxy + pad_px),
        ))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    out.save(out_path, quality=95)
    return out_path


def _render_pdf_page_macos_pdfkit(
    pdf_path: str,
    page_index: int,
    out_png: str,
    dpi: int = 320,
) -> str:
    """
    Fallback PDF page rasterizer on macOS using native JXA (`osascript -l JavaScript`) + Apple PDFKit.
    Renders page `page_index` (0-based) at `dpi` onto a crisp white background PNG with zero third-party deps.
    """
    scale = float(dpi) / 72.0
    jxa_script = r"""
ObjC.import('Foundation');
ObjC.import('AppKit');
ObjC.import('PDFKit');
ObjC.import('CoreGraphics');

function run(argv) {
    var pdfPath = argv[0];
    var pageIdx = parseInt(argv[1], 10);
    var outPath = argv[2];
    var scale = parseFloat(argv[3]);

    var url = $.NSURL.fileURLWithPath(pdfPath);
    var doc = $.PDFDocument.alloc.initWithURL(url);
    if (!doc) {
        throw new Error('Failed to open PDF: ' + pdfPath);
    }
    var count = doc.pageCount;
    if (pageIdx < 0 || pageIdx >= count) {
        throw new Error('Page index out of range: ' + pageIdx + ' (total ' + count + ')');
    }
    var page = doc.pageAtIndex(pageIdx);
    var bounds = page.boundsForBox($.kPDFDisplayBoxMediaBox);
    var pxW = Math.max(1, Math.round(bounds.size.width * scale));
    var pxH = Math.max(1, Math.round(bounds.size.height * scale));

    var rep = $.NSBitmapImageRep.alloc.initWithBitmapDataPlanesPixelsWidePixelsHighBitsPerSampleSamplesPerPixelHasAlphaIsPlanarColorSpaceNameBytesPerRowBitsPerPixel(
        null, pxW, pxH, 8, 4, true, false, $.NSCalibratedRGBColorSpace, 0, 0
    );
    var ctx = $.NSGraphicsContext.graphicsContextWithBitmapImageRep(rep);
    $.NSGraphicsContext.saveGraphicsState;
    $.NSGraphicsContext.setCurrentContext(ctx);
    var cg = ctx.CGContext;
    $.CGContextSetRGBFillColor(cg, 1.0, 1.0, 1.0, 1.0);
    $.CGContextFillRect(cg, $.CGRectMake(0, 0, pxW, pxH));
    $.CGContextScaleCTM(cg, scale, scale);
    $.CGContextTranslateCTM(cg, -bounds.origin.x, -bounds.origin.y);
    page.drawWithBoxToContext($.kPDFDisplayBoxMediaBox, cg);
    $.NSGraphicsContext.restoreGraphicsState;

    var pngData = rep.representationUsingTypeProperties($.NSBitmapImageFileTypePNG, $({}));
    pngData.writeToFileAtomically(outPath, true);
    return outPath;
}
"""
    subprocess.run(
        ["osascript", "-l", "JavaScript", "-e", jxa_script, os.path.abspath(pdf_path), str(page_index), os.path.abspath(out_png), f"{scale:.4f}"],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    return out_png


def crop_pdf_figure(
    pdf_path: str,
    page_index: int,
    crop_box_norm: Tuple[float, float, float, float],
    out_path: str,
    dpi: int = 320,
    blend_paper_hex: Optional[str] = None,
) -> str:
    """
    Crop a sub-panel from a PDF page at >=300 DPI.
    Uses PyMuPDF (`pymupdf` / `fitz`) when installed, and automatically falls back to macOS native
    JXA `PDFKit` rendering (at `dpi`) when `pymupdf` is unavailable.
    `crop_box_norm`: (x0_ratio, y0_ratio, x1_ratio, y1_ratio) in [0.0, 1.0].
    Pass `blend_paper_hex=palette.paper` for white-bg plots/structures; leave None for photos/heatmaps.
    """
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    x0_r, y0_r, x1_r, y1_r = crop_box_norm

    try:
        import pymupdf  # Imported lazily so basic PPT generation doesn't hard-require pymupdf
        doc = pymupdf.open(pdf_path)
        page = doc[page_index]
        r = page.rect
        clip = pymupdf.Rect(
            r.x0 + x0_r * r.width,
            r.y0 + y0_r * r.height,
            r.x0 + x1_r * r.width,
            r.y0 + y1_r * r.height,
        )
        pix = page.get_pixmap(dpi=dpi, clip=clip, alpha=False)
        if blend_paper_hex:
            with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
                tmp_name = tmp.name
            try:
                pix.save(tmp_name)
                multiply_onto_paper(tmp_name, blend_paper_hex, out_path)
            finally:
                if os.path.exists(tmp_name):
                    os.remove(tmp_name)
        else:
            pix.save(out_path)
        return out_path
    except ImportError:
        if sys.platform != "darwin" or not shutil.which("osascript"):
            raise RuntimeError(
                "crop_pdf_figure requires `pymupdf` (`pip install pymupdf`), or macOS `osascript` PDFKit fallback."
            )
        with tempfile.TemporaryDirectory() as tmpdir:
            full_png = os.path.join(tmpdir, "page_full.png")
            _render_pdf_page_macos_pdfkit(pdf_path, page_index, full_png, dpi=dpi)
            with Image.open(full_png) as im:
                W, H = im.size
                cx0 = max(0, min(W, int(round(x0_r * W))))
                cy0 = max(0, min(H, int(round(y0_r * H))))
                cx1 = max(cx0 + 1, min(W, int(round(x1_r * W))))
                cy1 = max(cy0 + 1, min(H, int(round(y1_r * H))))
                cropped = im.crop((cx0, cy0, cx1, cy1))
                if blend_paper_hex:
                    crop_tmp = os.path.join(tmpdir, "crop_tmp.png")
                    cropped.save(crop_tmp)
                    multiply_onto_paper(crop_tmp, blend_paper_hex, out_path)
                else:
                    cropped.save(out_path)
        return out_path


def _save_single_slide_copy(src_pptx: str, keep_index: int, dst_pptx: str) -> None:
    """Save a copy of `src_pptx` retaining ONLY slide `keep_index` (so macOS qlmanage renders every slide)."""
    prs = Presentation(src_pptx)
    sldIdLst = prs.slides._sldIdLst
    sldIds = list(sldIdLst)
    for idx, sldId in enumerate(sldIds):
        if idx != keep_index:
            rId = sldId.rId
            prs.part.drop_rel(rId)
            sldIdLst.remove(sldId)
    prs.save(dst_pptx)


_META_JARGON_PATTERNS = (
    "零起点",
    "局部片段示意",
    "示意图",
    "免责",
    "仅供参考",
    "微差色阶",
    "去框化",
    "三线表",
    "瓶颈引出",
    "承上启下",
    "本页总结",
    "综上所述",
    "本节小结",
)
_CLICHE_TAKEAWAY_LABELS = frozenset((
    "问题起点",
    "因果衔接",
    "路线特色",
    "核心要义",
    "阶段达成",
    "核心洞察",
    "关键结论",
    "核心启示",
    "本页结论",
))
_COVER_CARD_COLON_PREFIXES = (
    "汇报人",
    "答辩人",
    "报告人",
    "指导教师",
    "指导老师",
    "导师",
    "学院",
    "专业",
    "学号",
    "日期",
    "时间",
    "单位",
    "研究机构",
    "机构",
    "实验室",
    "课题组",
    "班级",
    "作者",
    "姓名",
    "邮箱",
    "Email",
    "联系方式",
    "开源代码",
    "代码",
    "GitHub",
    "项目主页",
    "地点",
)
_COLON_LABEL_REGEX = re.compile(r"^([^：:\n]{1,12})[：:]\s*(\S.+)$")
_QUESTION_OPENER_REGEX = re.compile(r"^(为什么|为何|如何|怎样|怎么|什么是)")
_RATIO_OR_TIME_REGEX = re.compile(r"(https?://|doi:|^\d{1,2}:\d{2}|\b\d+\s*:\s*\d+\b)", re.I)
_UNICODE_SUBSUP_CHARS = frozenset("₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑᵢₒᵣᵤᵥₓₙₜ⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ")
_CITATION_REGEX = re.compile(r"(et\s+al\.|doi:|10\.\d{4}|Fig\.|Table\s+\d|Nature|Science|Cell|\b(19|20)\d{2}\b)", re.I)


def _visual_line_width_in(line_str: str, font_pt: float) -> float:
    w_chars = 0.0
    for ch in line_str:
        if ord(ch) > 0x2E80:
            w_chars += 1.04
        elif ch.isupper():
            w_chars += 0.64
        else:
            w_chars += 0.52
    return w_chars * (font_pt / 72.0)


def lint_deck(
    pptx_path: str,
    allow_meta_terms: bool = False,
    allow_no_images: bool = False,
) -> List[str]:
    """
    Automated Visual & Typographic QA Scanner for `.pptx` decks.
    Detects:
      1. Leaked prompt/rule meta-terms ('零起点', '局部片段示意', etc.)
      2. Forbidden <16pt gray explanatory footnotes at slide bottom (non-citations)
      3. Sub-16pt body/chart labels
      4. Likely 1-2 character orphan line wraps inside narrow textboxes
      5. Zero embedded raster illustrations across the entire deck (skipped `imagegen`)
    """
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    prs = Presentation(pptx_path)
    issues: List[str] = []
    pic_count = 0

    def walk_shapes(shapes):
        for s in shapes:
            if s.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from walk_shapes(s.shapes)
            else:
                yield s

    for s_idx, slide in enumerate(prs.slides, 1):
        for sh in walk_shapes(slide.shapes):
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pic_count += 1
            if not sh.has_text_frame:
                continue

            tf = sh.text_frame
            top_in = (sh.top or 0) / 914400.0
            left_in = (sh.left or 0) / 914400.0
            avail_w = max(0.1, ((sh.width or 0) - (tf.margin_left or 0) - (tf.margin_right or 0)) / 914400.0)

            for p in tf.paragraphs:
                txt = p.text.strip()
                if not txt:
                    continue
                sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
                max_sz = max(sizes) if sizes else 18.0

                # 1. Check leaked meta-jargon / disclaimers
                if not allow_meta_terms:
                    for bad in _META_JARGON_PATTERNS:
                        if bad in txt:
                            issues.append(
                                f"❌ [Slide {s_idx}] Forbidden meta-term/disclaimer '{bad}' printed on slide: {txt!r}"
                            )

                # 1b. Check forbidden Unicode sub/superscript glyphs (causes WPS/PPT font fallback spacing/tofu)
                bad_uni = [ch for ch in txt if ch in _UNICODE_SUBSUP_CHARS]
                if bad_uni:
                    issues.append(
                        f"❌ [Slide {s_idx}] Forbidden Unicode sub/superscript glyph {''.join(sorted(set(bad_uni)))!r} "
                        f"in {txt!r} — Use `_{{sub}}` / `^{{sup}}` (OOXML baseline) instead!"
                    )

                # 1c. Check AI-style colon-label phrasing ('XXX：XXXX'), rhetorical question openers, and 4-char cliché labels
                is_citation_p = bool(_CITATION_REGEX.search(txt))
                if txt in _CLICHE_TAKEAWAY_LABELS:
                    issues.append(
                        f"⚠️ [Slide {s_idx}] Cliché 4-char takeaway label {txt!r} — "
                        f"use label-free `add_takeaway_contrast` instead!"
                    )
                if _QUESTION_OPENER_REGEX.match(txt):
                    issues.append(
                        f"⚠️ [Slide {s_idx}] Rhetorical question opener ({txt[:28]!r}) — "
                        f"rewrite as a concise declarative statement or noun phrase!"
                    )
                m_col = _COLON_LABEL_REGEX.match(txt)
                if m_col and not is_citation_p and not _RATIO_OR_TIME_REGEX.search(txt) and "=" not in txt:
                    prefix_k = m_col.group(1).strip()
                    is_cover_field = (
                        s_idx in (1, len(prs.slides))
                        and any(prefix_k.startswith(cp) for cp in _COVER_CARD_COLON_PREFIXES)
                    )
                    if not is_cover_field:
                        issues.append(
                            f"⚠️ [Slide {s_idx}] AI-style colon-label phrase ({txt[:28]!r}) — "
                            f"rewrite as natural statement without 'XXX：XXXX'!"
                        )

                # 1d. Check washed-out light-gray body text color (body text MUST be pure black #141414)
                is_page_num_p = (top_in < 1.0 and left_in > 10.5 and len(txt) <= 8)
                is_large_index_p = (max_sz >= 44.0 and len(txt) <= 4)
                if not (is_citation_p or is_page_num_p or is_large_index_p):
                    for r in p.runs:
                        if not (r.text or "").strip():
                            continue
                        try:
                            c_rgb = r.font.color.rgb if (r.font.color and r.font.color.type is not None) else None
                        except Exception:
                            c_rgb = None
                        if c_rgb is not None:
                            rr, gg, bb = c_rgb[0], c_rgb[1], c_rgb[2]
                            chroma = max(rr, gg, bb) - min(rr, gg, bb)
                            lum = 0.299 * rr + 0.587 * gg + 0.114 * bb
                            if chroma <= 30 and 85.0 <= lum <= 215.0:
                                issues.append(
                                    f"⚠️ [Slide {s_idx}] Washed-out gray body text (#{rr:02X}{gg:02X}{bb:02X}) in "
                                    f"{txt[:24]!r} — enforce pure black #141414 for body text (deep gray #4A5256 only for citations)!"
                                )
                                break
                is_page_num = (top_in < 1.0 and left_in > 10.5 and len(txt) <= 8)
                is_section_eyebrow = (top_in < 0.55 and left_in < 5.0 and len(txt) <= 24)
                is_cover_footer = (s_idx == 1 and top_in > 6.4 and len(txt) <= 36)
                is_citation = bool(_CITATION_REGEX.search(txt))

                if max_sz < 15.8 and not (is_page_num or is_section_eyebrow or is_cover_footer or is_citation):
                    if top_in > 6.3:
                        issues.append(
                            f"❌ [Slide {s_idx}] Forbidden small gray footnote ({max_sz:.1f}pt at y={top_in:.2f}in): "
                            f"{txt!r} — Delete meta-commentary; keep only real paper citations!"
                        )
                    else:
                        issues.append(
                            f"❌ [Slide {s_idx}] Text below 16pt floor ({max_sz:.1f}pt): {txt!r} — Increase to >=16-18pt!"
                        )

                # 2b. Check even-pt typography rule (skip <=14pt academic citations)
                for r in p.runs:
                    if (r.text or "").strip() and r.font.size is not None:
                        rpt = round(r.font.size.pt, 2)
                        if not (is_citation and rpt <= 14.0) and abs(rpt % 2.0) > 0.05:
                            issues.append(
                                f"⚠️ [Slide {s_idx}] Non-even font size ({rpt:g}pt) in {txt[:24]!r} — "
                                f"all typography must use even pt sizes (16pt, 18pt, 20pt, 26pt, etc.)!"
                            )
                            break

                # 3. Check raw '\n' inside a single XML <a:t> run (PowerPoint renders it as space!)
                for r in p.runs:
                    if "\n" in (r.text or ""):
                        issues.append(
                            f"❌ [Slide {s_idx}] Raw '\\n' inside a single run {r.text!r} (PowerPoint collapses it to "
                            f"a space and causes orphan wraps! Use `add_textbox` or separate paragraphs)."
                        )

                # 4. Check 1-2 character orphan wrap risk per actual paragraph
                flat_p_text = txt.replace("\n", " ")
                if len(flat_p_text) >= 4:
                    est_w = _visual_line_width_in(flat_p_text, max_sz)
                    if avail_w < est_w <= avail_w * 1.35:
                        overflow_in = est_w - avail_w
                        orphan_chars = overflow_in / max(max_sz / 72.0, 0.1)
                        if orphan_chars <= 2.5:
                            issues.append(
                                f"⚠️ [Slide {s_idx}] Orphan 1-2 char wrap risk (est {est_w:.2f}in > box {avail_w:.2f}in "
                                f"at {max_sz:.0f}pt): {flat_p_text!r} — Widen box, shorten phrase, or split paragraphs!"
                            )

            # 5. Check vertical text overflow risk (wrapped lines exceeding box height -> spills onto lines below!)
            box_h_in = max(0.05, ((sh.height or 0) - (tf.margin_top or 0) - (tf.margin_bottom or 0)) / 914400.0)
            est_total_h = 0.0
            first_nonempty = ""
            for p in tf.paragraphs:
                ptxt = p.text.strip()
                if not ptxt:
                    continue
                if not first_nonempty:
                    first_nonempty = ptxt[:26]
                psizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
                psz = max(psizes) if psizes else 18.0
                n_lines = max(1, math.ceil(_visual_line_width_in(ptxt, psz) / max(avail_w, 0.2)))
                ls = p.line_spacing if isinstance(p.line_spacing, (int, float)) and p.line_spacing > 0 else 1.22
                est_total_h += n_lines * (psz / 72.0) * ls
            if first_nonempty and est_total_h > box_h_in + 0.12:
                issues.append(
                    f"⚠️ [Slide {s_idx}] Vertical text overflow risk (est {est_total_h:.2f}in > box_h {box_h_in:.2f}in): "
                    f"{first_nonempty!r} — Increase box height or shorten text to prevent spilling onto lines below!"
                )

            # Track non-empty textboxes vs small foreground markers/connectors to catch overlap collisions
    for s_idx, slide in enumerate(prs.slides, 1):
        text_boxes_rects = []
        fg_markers_rects = []
        all_shapes = list(walk_shapes(slide.shapes))
        for z_i, sh in enumerate(all_shapes):
            if (getattr(sh, "name", "") or "").startswith("blurred_backdrop:"):
                continue
            l_in = (sh.left or 0) / 914400.0
            t_in = (sh.top or 0) / 914400.0
            w_in = (sh.width or 0) / 914400.0
            h_in = (sh.height or 0) / 914400.0
            if sh.has_text_frame and sh.text_frame.text.strip():
                # Estimate alignment-aware occupied text bounds so wide container boxes don't false-trigger
                txt_clean = sh.text_frame.text.strip()
                first_line = txt_clean.split("\n")[0]
                sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
                f_pt = max(sizes) if sizes else 18.0
                occ_w = min(w_in, _visual_line_width_in(first_line, f_pt) + 0.15)
                occ_h = min(h_in, max(0.32, len(txt_clean.split("\n")) * (f_pt / 72.0) * 1.45))
                first_align = sh.text_frame.paragraphs[0].alignment if sh.text_frame.paragraphs else None
                if first_align == PP_ALIGN.CENTER:
                    tx0 = l_in + max(0.0, (w_in - occ_w) * 0.5)
                elif first_align == PP_ALIGN.RIGHT:
                    tx0 = l_in + max(0.0, w_in - occ_w)
                else:
                    tx0 = l_in
                text_boxes_rects.append((z_i, tx0, t_in, tx0 + occ_w, t_in + occ_h, first_line[:24]))
            elif (0.04 < w_in < 1.2 and 0.04 < h_in < 1.2) or (not sh.has_text_frame and (w_in < 1.2 or h_in < 1.2)):
                # Small geometric marker (empty AutoShape diamond/circle) or vertical/diagonal connector
                sname_m = getattr(sh, "name", "") or ""
                if sname_m in ("hub_ring", "takeaway:contrast_bar", "accent_bullet_dot") or sname_m.startswith("arch_flow:"):
                    continue
                if not (h_in < 0.03 and w_in > 0.5):  # Ignore horizontal divider rules
                    fg_markers_rects.append((z_i, l_in, t_in, l_in + w_in, t_in + h_in))

        collision_reported = set()
        for tz, tx0, ty0, tx1, ty1, tlabel in text_boxes_rects:
            for mz, mx0, my0, mx1, my1 in fg_markers_rects:
                ix0, iy0 = max(tx0, mx0), max(ty0, my0)
                ix1, iy1 = min(tx1, mx1), min(ty1, my1)
                if ix1 > ix0 + 0.04 and iy1 > iy0 + 0.04 and tlabel not in collision_reported:
                    collision_reported.add(tlabel)
                    issues.append(
                        f"❌ [Slide {s_idx}] Shape/arrow overlaps text {tlabel!r}! Separate text column and "
                        f"diagram markers into non-overlapping regions."
                    )

        shadow_leaks = 0
        for sh in all_shapes:
            style = sh._element.find(qn("p:style"))
            if style is not None:
                eff_ref = style.find(qn("a:effectRef"))
                if eff_ref is not None and eff_ref.get("idx", "0") != "0":
                    shadow_leaks += 1
        if shadow_leaks > 0:
            issues.append(
                f"⚠️ [Slide {s_idx}] {shadow_leaks} shape(s) retain PowerPoint/Keynote default theme drop shadow "
                f"(a:effectRef idx!=0) — call `strip_all_shadows(prs)` or use `ppt_toolkit` primitives!"
            )

        # 6. Check empty checkbox matrix wasteland, AI middle-dot ('·'), & vertical edge-crowding inside cards
        bare_mark_cells = 0
        bullet_count = 0
        card_boxes: List[Tuple[float, float, float, float]] = []
        for sh in all_shapes:
            sname = getattr(sh, "name", "") or ""
            if sname.startswith("textured_card:"):
                card_boxes.append((
                    sh.left / 914400.0, sh.top / 914400.0,
                    sh.width / 914400.0, sh.height / 914400.0
                ))
        for sh in all_shapes:
            if not sh.has_text_frame:
                continue
            raw_t = sh.text_frame.text.strip()
            if not raw_t:
                continue
            if raw_t in ("✓", "✔", "—", "-", "×", "✕"):
                bare_mark_cells += 1
            bullet_count += raw_t.count("•")
            # AI middle-dot check (skip math dot-product expressions like 'T*1 · T*2' or citations)
            if "·" in raw_t and not _CITATION_REGEX.search(raw_t) and "Sim" not in raw_t and "=" not in raw_t:
                issues.append(
                    f"⚠️ [Slide {s_idx}] AI-style middle-dot phrase ('{raw_t[:28]}…') — "
                    f"replace 'XXX · XXX' with natural Chinese phrasing or clean line breaks!"
                )
            # Check if textbox sits too close to top/bottom edge of its enclosing textured card
            tx, ty = sh.left / 914400.0, sh.top / 914400.0
            tw, th = sh.width / 914400.0, sh.height / 914400.0
            if tw > 0.4 and th > 0.2 and card_boxes:
                # Find tightest enclosing card
                enclosing = [
                    cb for cb in card_boxes
                    if cb[0] - 0.05 <= tx and (tx + tw) <= (cb[0] + cb[2] + 0.05)
                    and cb[1] - 0.05 <= ty and (ty + th) <= (cb[1] + cb[3] + 0.05)
                ]
                if enclosing:
                    cb = min(enclosing, key=lambda b: b[2] * b[3])
                    top_margin = ty - cb[1]
                    bot_margin = (cb[1] + cb[3]) - (ty + th)
                    if bot_margin < 0.05 or top_margin < 0.04:
                        issues.append(
                            f"⚠️ [Slide {s_idx}] Text '{raw_t[:22]}' sits too close to card top/bottom edge "
                            f"(top_pad={top_margin:.2f}in, bot_pad={bot_margin:.2f}in) — vertically center inside card!"
                        )
        if bare_mark_cells >= 4:
            issues.append(
                f"❌ [Slide {s_idx}] Empty checkbox wasteland ({bare_mark_cells} bare ✓/—/× cells)! "
                f"Use `add_comparison_matrix` with substantive 4-8 char status phrases in every cell."
            )
        if bullet_count >= 9:
            issues.append(
                f"⚠️ [Slide {s_idx}] Bullet-box fatigue ({bullet_count} '•' bullets on one slide) — "
                f"replace bullet lists inside frames with visual flow/diagrams, concise labels, or data!"
            )

        # 7. Flag numeric comparison tables (data comparisons should use charts, not three-line tables!)
        _num_cell_re = re.compile(r"^[+\-−]?\d+(\.\d+)?(%|×|x)?(\s*±\s*\d+(\.\d+)?)?$")
        for sh in all_shapes:
            if not sh.has_table:
                continue
            tbl = sh.table
            if len(tbl.rows) >= 3 and len(tbl.columns) >= 3:
                num_cells = 0
                for r in list(tbl.rows)[1:]:
                    for c in list(r.cells)[1:]:
                        ct = c.text.strip()
                        if ct and _num_cell_re.match(ct):
                            num_cells += 1
                if num_cells >= 6:
                    issues.append(
                        f"⚠️ [Slide {s_idx}] Numeric comparison table detected ({num_cells} numeric cells) — "
                        f"Data comparisons MUST use charts (`add_grouped_bar_chart` / `add_horizontal_bar_chart` / "
                        f"`add_diverging_bar_chart` / `add_line_chart` / `add_scatter_chart`) instead of three-line tables!"
                    )

    # 8. Deck-wide contemporary art accent cadence, card-style unity, backdrop exclusivity & takeaway rhythm
    motif_slides: Dict[str, set] = {}
    takeaway_slides: Dict[int, set] = {}
    takeaway_kinds: set = set()
    for s_idx, slide in enumerate(prs.slides, 1):
        slide_shapes = list(walk_shapes(slide.shapes))
        slide_card_styles: set = set()
        has_blurred_backdrop = False
        has_art_accent = False
        has_slide_header = False
        has_real_visual = False
        slide_all_text = []
        for sh in slide_shapes:
            sname = getattr(sh, "name", "") or ""
            if sname.startswith("art_accent:"):
                has_art_accent = True
                m_key = sname.split(":", 1)[1]
                motif_slides.setdefault(m_key, set()).add(s_idx)
            elif sname.startswith("blurred_backdrop:"):
                has_blurred_backdrop = True
            elif sname.startswith("textured_card:"):
                slide_card_styles.add(sname.split(":", 1)[1])
            elif sname.startswith("takeaway:"):
                t_kind = sname.split(":", 1)[1]
                if t_kind != "contrast_bar":
                    takeaway_slides.setdefault(s_idx, set()).add(t_kind)
                    takeaway_kinds.add(t_kind)
            elif sname == "slide_header:title":
                has_slide_header = True

            # Track real visuals on this slide (non-backdrop pictures, charts, tables, vector diagrams)
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and not sname.startswith("blurred_backdrop:"):
                has_real_visual = True
            elif sh.shape_type == MSO_SHAPE_TYPE.CHART or getattr(sh, "has_table", False):
                has_real_visual = True
            elif sname.startswith(("chart_bar", "gantt_bar", "funnel_", "hub_ring", "arch_flow", "open_arrow:", "comp_matrix:")):
                has_real_visual = True
            elif sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                try:
                    if sh.auto_shape_type in (MSO_SHAPE.CHEVRON, MSO_SHAPE.RIGHT_ARROW, MSO_SHAPE.TRAPEZOID, MSO_SHAPE.CAN):
                        has_real_visual = True
                except Exception:
                    pass
            if sh.has_text_frame and sh.text_frame.text.strip():
                slide_all_text.append(sh.text_frame.text.strip())

        # 9. Single-slide card style unity check
        if len(slide_card_styles) > 1:
            issues.append(
                f"❌ [Slide {s_idx}] Mixed textured card styles on the same slide ({sorted(slide_card_styles)}) — "
                f"keep ONE unified `card_style` across all cards within the same Part/slide!"
            )

        # 10. Mutual exclusion between content-driven blurred backdrop and contemporary art accent
        if has_blurred_backdrop and has_art_accent:
            issues.append(
                f"❌ [Slide {s_idx}] Both `add_blurred_backdrop` and `add_art_accent` used on the same slide — "
                f"they are mutually exclusive; remove `add_art_accent` when a blurred backdrop is present!"
            )

        # 10b & 10c. Forbidden decorative vertical/horizontal accent bars (ZERO TOLERANCE, every slide!)
        for sh in slide_shapes:
            if sh.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
                continue
            txt_clean = sh.text_frame.text.strip() if sh.has_text_frame else ""
            if txt_clean:
                continue
            w_in = sh.width / 914400.0
            h_in = sh.height / 914400.0
            has_solid_fill = False
            try:
                has_solid_fill = (sh.fill.type == 1)  # MSO_FILL.SOLID
            except Exception:
                pass
            if not has_solid_fill:
                continue
            sname = getattr(sh, "name", "") or ""
            if sname.startswith(("art_accent:", "blurred_backdrop:", "chart_bar", "gantt_bar", "textured_card:", "arch_flow:", "open_arrow:")):
                continue
            # 10b: Vertical decorative strip (0.015"-0.14" wide, >=0.28" tall, H/W >= 3.0)
            if 0.015 <= w_in <= 0.14 and h_in >= 0.28 and (h_in / max(w_in, 1e-6)) >= 3.0:
                issues.append(
                    f"❌ [Slide {s_idx}] Forbidden decorative vertical accent bar ({sname!r}, "
                    f"w={w_in:.3f}in, h={h_in:.2f}in at x={sh.left/914400.0:.2f}in, y={sh.top/914400.0:.2f}in) — "
                    f"NEVER place solid vertical accent bars beside text, pillars, KPIs, or cards!"
                )
            # 10c: Short thick decorative horizontal bar (0.03"-0.14" tall, 0.25"-3.5" wide, W/H >= 3.0)
            elif 0.03 <= h_in <= 0.14 and 0.25 <= w_in <= 3.5 and (w_in / max(h_in, 1e-6)) >= 3.0:
                issues.append(
                    f"❌ [Slide {s_idx}] Forbidden short thick horizontal accent bar ({sname!r}, "
                    f"w={w_in:.2f}in, h={h_in:.3f}in at x={sh.left/914400.0:.2f}in, y={sh.top/914400.0:.2f}in) — "
                    f"remove decorative thick short rules (keep only full-width 0.75pt header hairline)!"
                )

        # 10d. Per-slide visual gate on content slides (flag pure-text + boxes slides with zero visuals)
        joined_t = " ".join(slide_all_text)
        is_closing_slide = (
            s_idx == len(prs.slides)
            and any(k in joined_t for k in ("致谢", "感谢", "Q&A", "Thank", "提问", "交流"))
        )
        if not allow_no_images and s_idx > 1 and not is_closing_slide and has_slide_header and not has_real_visual:
            issues.append(
                f"⚠️ [Slide {s_idx}] Content slide has NO image, chart, table, or diagram — "
                f"add a Tier-1 figure, Tier-2 data chart/3D funnel, or hand-drawn illustration!"
            )

        # 10e. Concise header length check (>12 CJK chars on slide header)
        for sh in slide_shapes:
            if (getattr(sh, "name", "") or "") == "slide_header:title" and sh.has_text_frame:
                htxt = sh.text_frame.text.strip()
                cjk_len = sum(1 for ch in htxt if "\u4e00" <= ch <= "\u9fff")
                if cjk_len > 12:
                    issues.append(
                        f"⚠️ [Slide {s_idx}] Header title too long ({cjk_len} Chinese chars: {htxt!r}) — "
                        f"keep header to 4-10 chars for navigation and move conclusions to bottom takeaway!"
                    )

    art_slide_count = len({s for sset in motif_slides.values() for s in sset})
    backdrop_slide_count = sum(
        1 for sl in prs.slides
        if any((getattr(sh, "name", "") or "").startswith("blurred_backdrop:") for sh in walk_shapes(sl.shapes))
    )
    if len(prs.slides) >= 5 and art_slide_count == 0 and backdrop_slide_count == 0 and pic_count == 0:
        issues.append(
            "⚠️ [Deck-wide] Zero content blurred backdrops, art accents, or illustrations across the entire deck! "
            "Apply a content-derived `add_blurred_backdrop()` across slides or restrained `add_art_accent()`."
        )
    for m_key, sset in motif_slides.items():
        if len(sset) > 1:
            issues.append(
                f"⚠️ [Deck-wide] Repeated art motif '{m_key}' on slides {sorted(sset)} — "
                f"rotate distinct motifs (max 1 slide per motif across the deck)!"
            )

    # 11. Takeaway cadence check (label-free contrast band preferred, 75%-90% cadence; plain double-rule retired)
    if "double_rule" in takeaway_kinds:
        issues.append(
            "⚠️ [Deck-wide] Plain `add_takeaway_double_rule` detected — "
            "use label-free `add_takeaway_contrast` or `add_takeaway_side_card` so key conclusions stand out clearly!"
        )

    if not allow_no_images and pic_count == 0 and len(prs.slides) >= 3:
        issues.append(
            "⚠️ [Deck-wide] 0 embedded images/illustrations detected! Call built-in `imagegen` / `image-generator` "
            "for at least 1 bespoke ink illustration, OR if `imagegen` fails (e.g. HTTP 403 / sandbox restriction), "
            "re-run preview with `--allow-no-images` after ensuring clean pure-vector composition."
        )

    # 12. Bulletproof font-split, soft-border & anti-wedge QA checks
    for s_idx, slide in enumerate(prs.slides, 1):
        tri_count = 0
        dark_border_count = 0
        mixed_run_count = 0
        for sh in slide.shapes:
            if sh.shape_type == 1:  # AUTO_SHAPE
                if any(w in str(sh.auto_shape_type) for w in ("TRIANGLE", "CHEVRON")):
                    tri_count += 1
                w_in, h_in = sh.width / 914400.0, sh.height / 914400.0
                if w_in >= 2.0 and h_in >= 1.0 and sh.line.fill.type == 1:
                    if str(sh.line.color.rgb) in ("000000", "141414", "2F4540", "1F2937"):
                        dark_border_count += 1
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        txt = r.text or ""
                        if any("\u4e00" <= c <= "\u9fff" for c in txt) and any(c.isascii() and c.isalnum() for c in txt):
                            mixed_run_count += 1
        if dark_border_count > 0:
            issues.append(
                f"⚠️ [Slide {s_idx}] {dark_border_count} card(s) use harsh dark/black border — "
                "use a soft accent-tinted hairline (e.g. #E2A893) or palette hairline instead!"
            )
        if tri_count >= 2:
            issues.append(
                f"⚠️ [Slide {s_idx}] {tri_count} solid triangle wedges detected — "
                "remove arrows between non-process/parallel cards, and use sleek open line arrows or timeline tracks for true flows!"
            )
        if mixed_run_count > 0:
            issues.append(
                f"⚠️ [Slide {s_idx}] {mixed_run_count} mixed CJK+ASCII run(s) not split into en-US/zh-CN — "
                "split runs so WPS/Mac PowerPoint enforces Times New Roman for all English & digits!"
            )

        # 13a. Strictly block "small title + explanatory sub-line" double-line nesting (ANY color, gray OR black!)
        is_closing_like = (
            s_idx == len(prs.slides)
            and any(k in " ".join(
                sh.text_frame.text.strip() for sh in walk_shapes(slide.shapes) if sh.has_text_frame
            ) for k in ("致谢", "感谢", "Q&A", "Q & A", "Thank"))
        )
        if s_idx > 1 and not is_closing_like:
            tb_metas = []
            for sh in walk_shapes(slide.shapes):
                if not sh.has_text_frame:
                    continue
                sname = getattr(sh, "name", "") or ""
                if sname.startswith(("slide_header:", "takeaway:", "badge_circle:")):
                    continue
                if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                    try:
                        if sh.auto_shape_type == MSO_SHAPE.OVAL:
                            continue
                    except Exception:
                        pass
                raw_lines = [p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip()]
                if not raw_lines:
                    continue
                sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size is not None]
                max_sz = max(sizes) if sizes else 18.0
                x1 = (sh.left or 0) / 914400.0
                y1 = (sh.top or 0) / 914400.0
                w1 = (sh.width or 0) / 914400.0
                h1 = (sh.height or 0) / 914400.0
                tb_metas.append((x1, y1, x1 + w1, y1 + h1, max_sz, raw_lines))

            for i_a, (ax1, ay1, ax2, ay2, asz, alines) in enumerate(tb_metas):
                if len(alines) != 1:
                    continue
                atxt = alines[0]
                if len(atxt) > 12 or ay1 < 1.05 or ay1 > 6.10:
                    continue
                for i_b, (bx1, by1, bx2, by2, bsz, blines) in enumerate(tb_metas):
                    if i_a == i_b or len(blines) != 1:
                        continue
                    btxt = blines[0]
                    if bool(_CITATION_REGEX.search(btxt)) or by1 > 6.20:
                        continue
                    vgap = by1 - ay2
                    if (
                        abs(ax1 - bx1) <= 0.15
                        and -0.08 <= vgap <= 0.22
                        and asz >= bsz + 2.0
                        and len(btxt) > len(atxt) + 2
                    ):
                        issues.append(
                            f"❌ [Slide {s_idx}] Forbidden 'small title + explanatory sub-line' double-line nesting "
                            f"({atxt!r} {asz:.0f}pt -> {btxt[:22]!r} {bsz:.0f}pt) — "
                            f"merge into ONE crisp standalone sentence (zero double-line nesting regardless of color)!"
                        )
                        break

        # 13b. Strictly enforce separation between Summary/Outlook and standalone Closing/Q&A slide
        slide_joined = " ".join(
            sh.text_frame.text.strip() for sh in walk_shapes(slide.shapes) if sh.has_text_frame
        )
        has_qa_kw = any(k in slide_joined for k in ("致谢", "感谢聆听", "Q&A", "Q & A", "Thank You"))
        has_summary_kw = any(k in slide_joined for k in ("总结", "展望", "演进", "局限", "核心贡献", "核心价值"))
        if has_qa_kw and has_summary_kw:
            issues.append(
                f"❌ [Slide {s_idx}] Summary/Outlook mixed with Closing/Q&A on the same slide — "
                "separate Summary/Outlook onto its own slide and make Closing/Q&A a standalone final slide!"
            )

    # 13c. Detect shrunken duplicate master images pasted as tiny corner filler thumbnails
    thumb_hashes: Dict[str, List[int]] = {}
    for s_idx, slide in enumerate(prs.slides, 1):
        if s_idx == 1 or s_idx == len(prs.slides):
            continue
        for sh in walk_shapes(slide.shapes):
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and not (getattr(sh, "name", "") or "").startswith("blurred_backdrop:"):
                w_in = (sh.width or 0) / 914400.0
                h_in = (sh.height or 0) / 914400.0
                if w_in < 2.60 and h_in < 2.20:
                    try:
                        sha = sh.image.sha1
                        thumb_hashes.setdefault(sha, []).append(s_idx)
                    except Exception:
                        pass
    for sha, s_list in thumb_hashes.items():
        if len(set(s_list)) >= 2:
            issues.append(
                f"⚠️ [Deck-wide] Same image shrunk into tiny corner thumbnails on slides {sorted(set(s_list))} — "
                "never paste shrunken master images as decorative filler; use content-specific charts or figures!"
            )

    return issues


def render_deck_preview(
    pptx_path: str,
    out_dir: str,
    size_px: int = 1600,
    allow_no_images: bool = False,
) -> List[str]:
    """
    Render ALL slides of a .pptx deck to 1600px PNGs + `contact_sheet.jpg` for visual QA inspection.
    Supports macOS (`qlmanage` with automatic per-slide splitting) and cross-platform (`soffice`).
    """
    out_dir = os.path.abspath(os.path.expanduser(out_dir))
    skill_abs = os.path.abspath(SKILL_ROOT)
    try:
        if os.path.commonpath([out_dir, skill_abs]) == skill_abs:
            out_dir = os.path.join(get_default_output_dir(), "_preview", os.path.basename(out_dir) or "preview")
            print(f"[ppt_toolkit] Blocked preview inside skill dir; redirected to {out_dir}")
    except ValueError:
        pass
    os.makedirs(out_dir, exist_ok=True)
    pptx_abs = os.path.abspath(pptx_path)
    n_slides = len(Presentation(pptx_abs).slides)
    slides_out: List[str] = []

    if shutil.which("qlmanage") and n_slides > 0:
        with tempfile.TemporaryDirectory() as tmpdir:
            single_files = []
            for idx in range(n_slides):
                sp_pptx = os.path.join(tmpdir, f"s_{idx + 1:02d}.pptx")
                _save_single_slide_copy(pptx_abs, idx, sp_pptx)
                single_files.append((idx + 1, sp_pptx))

            subprocess.run(
                ["qlmanage", "-t", "-s", str(size_px), "-o", tmpdir] + [p for _, p in single_files],
                check=False,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            for slide_no, sp_pptx in single_files:
                expected_png = sp_pptx + ".png"
                if os.path.exists(expected_png):
                    dst = os.path.join(out_dir, f"slide_{slide_no:02d}.png")
                    shutil.copy2(expected_png, dst)
                    slides_out.append(dst)

    if not slides_out and shutil.which("soffice"):
        with tempfile.TemporaryDirectory() as tmpdir:
            subprocess.run(
                ["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, pptx_abs],
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            pdfs = glob.glob(os.path.join(tmpdir, "*.pdf"))
            if pdfs:
                import pymupdf
                doc = pymupdf.open(pdfs[0])
                for idx, page in enumerate(doc, 1):
                    pix = page.get_pixmap(dpi=180)
                    dst = os.path.join(out_dir, f"slide_{idx:02d}.png")
                    pix.save(dst)
                    slides_out.append(dst)

    if slides_out:
        cols = 2 if len(slides_out) > 1 else 1
        rows = math.ceil(len(slides_out) / cols)
        thumb_w = 960
        imgs = [Image.open(p).convert("RGB") for p in slides_out]
        thumb_h = int(imgs[0].height * thumb_w / imgs[0].width)
        pad = 20
        sheet = Image.new(
            "RGB",
            (cols * thumb_w + (cols + 1) * pad, rows * thumb_h + (rows + 1) * pad),
            (224, 220, 212),
        )
        for i, im in enumerate(imgs):
            r_i, c_i = divmod(i, cols)
            sheet.paste(im.resize((thumb_w, thumb_h), Image.Resampling.LANCZOS), (pad + c_i * (thumb_w + pad), pad + r_i * (thumb_h + pad)))
        contact_path = os.path.join(out_dir, "contact_sheet.jpg")
        sheet.save(contact_path, quality=90)
        print(f"[ppt_toolkit] Contact sheet: {contact_path}")
        for sp in slides_out:
            print(f"[ppt_toolkit] Slide PNG:     {sp}")
    else:
        print("[ppt_toolkit] WARNING: Neither qlmanage nor soffice produced slide PNGs.")

    issues = lint_deck(pptx_abs, allow_no_images=allow_no_images)
    if issues:
        print("\n[ppt_toolkit] === AUTOMATED QA LINT REPORT (FIX BEFORE DELIVERING!) ===")
        for item in issues:
            print(" ", item)
        print("[ppt_toolkit] =========================================================\n")
    else:
        print("[ppt_toolkit] QA Lint: PASSED (0 typographic/overlap/meta-footnote issues detected).")

    return slides_out


def _cli() -> None:
    parser = argparse.ArgumentParser(description="tting-ppt-skill preview & QA helper")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p_prev = sub.add_parser("preview", help="Render PPTX to 1600px PNGs + contact_sheet.jpg and run QA lint")
    p_prev.add_argument("pptx", help="Path to .pptx file")
    p_prev.add_argument("out_dir", help="Output directory for rendered PNG previews")
    p_prev.add_argument("--allow-no-images", action="store_true", help="Suppress 0-image warning when imagegen is 403/unavailable")
    p_lint = sub.add_parser("lint", help="Run automated typographic & anti-footnote QA checks only")
    p_lint.add_argument("pptx", help="Path to .pptx file")
    p_lint.add_argument("--allow-no-images", action="store_true", help="Suppress 0-image warning when imagegen is 403/unavailable")
    p_lint.add_argument("--strict", action="store_true", help="Also exit non-zero on warnings (⚠️)")
    sub.add_parser("which-python", help="Print the resolved Python interpreter path containing python-pptx and Pillow")
    args = parser.parse_args()
    if args.cmd == "which-python":
        print(sys.executable)
        return
    if args.cmd == "preview":
        render_deck_preview(args.pptx, args.out_dir, allow_no_images=args.allow_no_images)
    elif args.cmd == "lint":
        found = lint_deck(args.pptx, allow_no_images=args.allow_no_images)
        n_err = sum(1 for it in found if it.startswith("❌"))
        n_warn = sum(1 for it in found if it.startswith("⚠️"))
        for it in found:
            print(it)
        if not found:
            print("QA Lint PASSED (0 errors, 0 warnings).")
        else:
            print(f"Summary: {n_err} error(s) (❌), {n_warn} warning(s) (⚠️).")
            if n_err > 0 or (args.strict and n_warn > 0):
                sys.exit(1)


if __name__ == "__main__":
    _cli()
