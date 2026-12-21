#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Release & Functionality Verification Suite for `tting-ppt-skill`.
Checks:
  1. All relative markdown links in SKILL.md, README.md, and references/*.md exist.
  2. Zero leaked local user paths (/Users/<name>/), tokens, or stray cache files.
  3. End-to-end PPTX construction + `lint_deck` (0 errors, 0 warnings) + `analyze_workspace`.
"""

from __future__ import annotations

import os
import pathlib
import re
import subprocess
import sys
import tempfile

sys.dont_write_bytecode = True

if __name__ == "__main__" and not os.environ.get("TTING_PPT_REEXEC"):
    try:
        import PIL  # noqa: F401
        import pptx  # noqa: F401
    except ImportError:
        _helper = pathlib.Path(__file__).resolve().parent.parent / "scripts" / "ppt_toolkit.py"
        _res = subprocess.run([sys.executable, "-B", str(_helper), "which-python"], capture_output=True, text=True)
        _cand = _res.stdout.strip()
        if _cand and os.path.isfile(_cand) and os.path.realpath(_cand) != os.path.realpath(sys.executable):
            os.environ["TTING_PPT_REEXEC"] = "1"
            os.environ["PYTHONDONTWRITEBYTECODE"] = "1"
            os.execv(_cand, [_cand, "-B", __file__, *sys.argv[1:]])

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from scripts import analyze_workspace as aw  # noqa: E402
from scripts import ppt_toolkit as tk  # noqa: E402

LINK_RE = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")
FORBIDDEN_PATTERNS = {
    "local_user_path": re.compile(r"(?i)(?:/Users/|/home/|[a-z]:[\\/]Users[\\/])[a-z0-9._-]+[/\\]"),
    "credential": re.compile(r"gh[pousr]_[A-Za-z0-9_]{25,}|sk-[A-Za-z0-9_-]{30,}|AKIA[A-Z0-9]{16}|BEGIN (?:RSA |OPENSSH |EC )?PRIVATE KEY"),
}


def check_markdown_links() -> None:
    md_files = [ROOT / "SKILL.md", ROOT / "README.md", *sorted((ROOT / "references").glob("*.md"))]
    for md in md_files:
        assert md.is_file(), f"Missing expected markdown file: {md}"
        text = md.read_text(encoding="utf-8")
        for match in LINK_RE.finditer(text):
            target = match.group(1).strip().split("#")[0]
            if not target or target.startswith(("http://", "https://", "mailto:")):
                continue
            resolved = (md.parent / target).resolve()
            assert resolved.exists(), f"Broken link in {md.relative_to(ROOT)}: {target} -> {resolved}"


def check_privacy_and_cleanliness() -> None:
    for p in sorted(ROOT.rglob("*")):
        rel_parts = p.relative_to(ROOT).parts
        if ".git" in rel_parts or "__pycache__" in rel_parts:
            continue
        assert p.name != ".DS_Store", f"Found stray .DS_Store: {p}"
        if p.is_dir():
            continue
        raw = p.read_bytes()
        if p.suffix.lower() in {".md", ".py", ".txt", ".gitignore"}:
            txt = raw.decode("utf-8")
            for label, pat in FORBIDDEN_PATTERNS.items():
                m = pat.search(txt)
                assert not m, f"Privacy check failed ({label}) in {p.relative_to(ROOT)}"


def check_toolkit_build_and_lint() -> None:
    with tempfile.TemporaryDirectory() as tmpdir:
        os.environ["TTING_PPT_OUTPUT_DIR"] = tmpdir
        tk.set_font_mode("songti")
        pal = tk.pick_palette_for_content("生物医药结构生物学与多肽发现")
        prs = tk.new_presentation()

        # Slide 1: Quantitative comparison slide
        s1 = tk.add_blank_slide(prs, pal)
        tk.add_header(s1, "核心实验效能对比", pal, page_num=1)
        box = tk.content_box(has_takeaway=True)
        left_b, right_b = tk.split_columns(box, ratios=(0.56, 0.44), gap=0.36)
        tk.add_grouped_bar_chart(
            s1,
            *left_b,
            chart_title="多轮筛选亲和力提升对比",
            categories=["Round 1", "Round 3", "Round 5"],
            series=[("传统基线", [1.2, 2.4, 3.1], pal.muted_ink), ("本方案", [1.8, 5.6, 9.4], pal.primary)],
            palette=pal,
            card_style="layered",
        )
        tk.add_card_with_text(
            s1,
            *right_b,
            title="双靶点协同增益",
            body=["五轮进化亲和力提升 3.0 倍", "脱靶结合率下降至 4.2%"],
            palette=pal,
            variant="layered",
            highlight=True,
        )
        tk.add_takeaway_contrast(
            s1,
            "五轮协同筛选实现高亲和力与低脱靶双重突破",
            pal,
            highlight_phrase="双重突破",
        )

        # Slide 2: Standalone Q&A closing slide
        s2 = tk.add_blank_slide(prs, pal)
        tk.add_standalone_qa_slide(
            s2,
            pal,
            title="感谢聆听",
            qa_label="Q & A",
            subtitle_lines=["恳请各位专家批评指正"],
        )

        out_pptx = tk.save_presentation(prs, "smoke_check.pptx", out_dir=tmpdir)
        assert os.path.isfile(out_pptx), "Failed to save smoke_check.pptx"

        issues = tk.lint_deck(out_pptx, allow_no_images=True)
        assert not issues, f"Smoke deck triggered QA lint issues: {issues}"

        rep = aw.scan_workspace(tmpdir)
        assert len(rep["documents"]) == 1, f"Unexpected workspace scan output: {rep}"


def main() -> None:
    check_markdown_links()
    check_privacy_and_cleanliness()
    check_toolkit_build_and_lint()
    print("ALL CHECKS PASSED: links, privacy, toolkit generation, QA lint, and workspace analyzer.")


if __name__ == "__main__":
    main()
