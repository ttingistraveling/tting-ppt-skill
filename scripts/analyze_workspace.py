#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tting-ppt-skill: Workspace Content & Visual Asset Analyzer
==========================================================
Scans a workspace directory before slide generation to inventory:
  1. Primary documents (.docx, .md, .txt, .pptx) and their heading/slide outlines
  2. PDF papers/reports with page counts and `Fig. / Figure / Scheme / 图` page index
     (uses `pymupdf` when available, automatically falls back to macOS native PDFKit via JXA)
  3. Local raster images (.png, .jpg, .webp, .tif) with pixel dimensions
  4. Data files (.csv, .tsv, .xlsx, .json) with column headers / row counts

Usage:
  PYTHONDONTWRITEBYTECODE=1 python3 scripts/analyze_workspace.py <workspace_dir>
  PYTHONDONTWRITEBYTECODE=1 python3 scripts/analyze_workspace.py <workspace_dir> --json
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Dict, List, Optional, Tuple

sys.dont_write_bytecode = True

if __name__ == "__main__" and not os.environ.get("TTING_PPT_REEXEC"):
    try:
        import PIL  # noqa: F401
        import pptx  # noqa: F401
    except ImportError:
        _cur_real = os.path.realpath(sys.executable)
        _cands = []
        if os.environ.get("TTING_PPT_PYTHON", "").strip():
            _cands.append(os.path.expanduser(os.environ["TTING_PPT_PYTHON"].strip()))
        if os.environ.get("VIRTUAL_ENV", "").strip():
            _cands.append(os.path.join(os.environ["VIRTUAL_ENV"].strip(), "bin", "python3"))
        _cands.extend([
            "/opt/homebrew/bin/python3",
            "/usr/local/bin/python3",
            os.path.expanduser("~/.pyenv/shims/python3"),
            os.path.expanduser("~/miniforge3/bin/python3"),
            os.path.expanduser("~/miniconda3/bin/python3"),
            os.path.expanduser("~/anaconda3/bin/python3"),
        ])
        for _cand in _cands:
            if os.path.isfile(_cand) and os.access(_cand, os.X_OK) and os.path.realpath(_cand) != _cur_real:
                if subprocess.run(
                    [_cand, "-c", "import PIL, pptx"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                ).returncode == 0:
                    os.environ["TTING_PPT_REEXEC"] = "1"
                    os.environ["PYTHONDONTWRITEBYTECODE"] = "1"
                    os.execv(_cand, [_cand, "-B", __file__, *sys.argv[1:]])


SKIP_DIRS = {
    ".git", ".svn", ".hg", "__pycache__", "node_modules", ".venv", "venv",
    ".idea", ".vscode", ".DS_Store",
}
DOC_EXTS = {".docx", ".md", ".txt", ".pptx"}
PDF_EXTS = {".pdf"}
IMG_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff"}
DATA_EXTS = {".csv", ".tsv", ".xlsx", ".json"}

_FIG_RE = re.compile(
    r"(?:(?:Fig\.?|Figure|Extended\s+Data\s+Fig\.?|Supplementary\s+Fig\.?|Scheme)\s*\d+[A-Za-z]?|图\s*\d+(?:[\.\-]\d+)?)",
    re.I,
)


def _rel(path: str, root: str) -> str:
    try:
        return os.path.relpath(path, root)
    except ValueError:
        return path


def _analyze_docx(path: str) -> Dict[str, Any]:
    headings: List[str] = []
    para_count = 0
    media_count = 0
    try:
        with zipfile.ZipFile(path, "r") as zf:
            media_count = sum(1 for n in zf.namelist() if n.startswith("word/media/") and not n.endswith("/"))
            if "word/document.xml" in zf.namelist():
                root = ET.fromstring(zf.read("word/document.xml"))
                ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                for p in root.findall(".//w:body/w:p", ns):
                    texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
                    txt = "".join(texts).strip()
                    if not txt:
                        continue
                    para_count += 1
                    pStyle = p.find("./w:pPr/w:pStyle", ns)
                    style_val = (pStyle.get(f"{{{ns['w']}}}val", "") if pStyle is not None else "")
                    is_heading = (
                        style_val.lower().startswith("heading")
                        or "标题" in style_val
                        or bool(re.match(r"^([一二三四五六七八九十]+、|\d+(\.\d+){0,2}\s+)\S", txt))
                    )
                    if is_heading and len(txt) <= 60:
                        headings.append(txt)
    except Exception as e:
        return {"error": str(e)}
    return {
        "paragraphs": para_count,
        "embedded_media": media_count,
        "outline": headings[:24],
    }


def _analyze_markdown(path: str) -> Dict[str, Any]:
    headings: List[str] = []
    lines = 0
    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            for raw in f:
                lines += 1
                s = raw.strip()
                if s.startswith("#"):
                    headings.append(s[:80])
    except Exception as e:
        return {"error": str(e)}
    return {"lines": lines, "outline": headings[:24]}


def _analyze_pptx(path: str) -> Dict[str, Any]:
    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except ImportError:
        return {"note": "python-pptx unavailable"}
    try:
        prs = Presentation(path)
        slides_info: List[str] = []
        pic_total = 0
        for idx, sl in enumerate(prs.slides, 1):
            title_txt = ""
            for sh in sl.shapes:
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    pic_total += 1
                if not title_txt and sh.has_text_frame:
                    t = sh.text_frame.text.strip().splitlines()
                    if t and t[0].strip():
                        title_txt = t[0].strip()[:48]
            slides_info.append(f"P{idx:02d}: {title_txt or '(无标题文本)'}")
        return {
            "slides": len(prs.slides),
            "embedded_images": pic_total,
            "outline": slides_info[:30],
        }
    except Exception as e:
        return {"error": str(e)}


def _extract_pdf_figures_macos(pdf_path: str, max_pages: int = 40) -> Dict[str, Any]:
    """Use macOS native PDFKit via JXA to get page count and figure mentions per page."""
    jxa = r"""
ObjC.import('Foundation');
ObjC.import('PDFKit');
function run(argv) {
    var path = argv[0];
    var maxP = parseInt(argv[1], 10);
    var url = $.NSURL.fileURLWithPath(path);
    var doc = $.PDFDocument.alloc.initWithURL(url);
    if (!doc) {
        return JSON.stringify({error: 'Cannot open PDF'});
    }
    var count = doc.pageCount;
    var pages = [];
    var limit = Math.min(count, maxP);
    for (var i = 0; i < limit; i++) {
        var page = doc.pageAtIndex(i);
        var txt = ObjC.unwrap(page.string) || '';
        pages.push({page_index: i, text: txt});
    }
    return JSON.stringify({page_count: count, pages: pages});
}
"""
    proc = subprocess.run(
        ["osascript", "-l", "JavaScript", "-e", jxa, os.path.abspath(pdf_path), str(max_pages)],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    data = json.loads(proc.stdout.strip() or "{}")
    if "error" in data:
        return {"error": data["error"]}
    figs: List[Dict[str, Any]] = []
    title_hint = ""
    for p in data.get("pages", []):
        p_idx = p["page_index"]
        txt = p.get("text", "")
        if p_idx == 0 and txt:
            first_lines = [ln.strip() for ln in txt.splitlines() if len(ln.strip()) >= 8]
            title_hint = " ".join(first_lines[:2])[:100]
        seen_on_page = set()
        for line in txt.splitlines():
            m = _FIG_RE.search(line)
            if m:
                key = m.group(0).strip()
                if key.lower() not in seen_on_page:
                    seen_on_page.add(key.lower())
                    figs.append({
                        "page_index": p_idx,
                        "page_num": p_idx + 1,
                        "label": key,
                        "snippet": line.strip()[:90],
                    })
    return {
        "page_count": data.get("page_count", 0),
        "title_hint": title_hint,
        "figures": figs[:20],
    }


def _analyze_pdf(path: str) -> Dict[str, Any]:
    try:
        import pymupdf
        doc = pymupdf.open(path)
        n_pages = len(doc)
        figs: List[Dict[str, Any]] = []
        title_hint = ""
        for p_idx in range(min(n_pages, 40)):
            txt = doc[p_idx].get_text("text") or ""
            if p_idx == 0 and txt:
                first_lines = [ln.strip() for ln in txt.splitlines() if len(ln.strip()) >= 8]
                title_hint = " ".join(first_lines[:2])[:100]
            seen_on_page = set()
            for line in txt.splitlines():
                m = _FIG_RE.search(line)
                if m:
                    key = m.group(0).strip()
                    if key.lower() not in seen_on_page:
                        seen_on_page.add(key.lower())
                        figs.append({
                            "page_index": p_idx,
                            "page_num": p_idx + 1,
                            "label": key,
                            "snippet": line.strip()[:90],
                        })
        return {"page_count": n_pages, "title_hint": title_hint, "figures": figs[:20]}
    except ImportError:
        if sys.platform == "darwin" and shutil.which("osascript"):
            try:
                return _extract_pdf_figures_macos(path)
            except Exception as e:
                return {"error": f"PDFKit fallback failed: {e}"}
        return {"note": "Install pymupdf to scan PDF figure pages on non-macOS"}
    except Exception as e:
        return {"error": str(e)}


def _analyze_image(path: str) -> Dict[str, Any]:
    size_kb = round(os.path.getsize(path) / 1024.0, 1)
    try:
        from PIL import Image
        with Image.open(path) as im:
            w, h = im.size
            quality = "high" if max(w, h) >= 1000 else "medium_or_low"
            return {"width": w, "height": h, "size_kb": size_kb, "quality": quality}
    except Exception:
        return {"size_kb": size_kb}


def _analyze_data(path: str) -> Dict[str, Any]:
    ext = os.path.splitext(path)[1].lower()
    size_kb = round(os.path.getsize(path) / 1024.0, 1)
    if ext in (".csv", ".tsv"):
        delim = "\t" if ext == ".tsv" else ","
        try:
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                reader = csv.reader(f, delimiter=delim)
                header = next(reader, [])
                rows = sum(1 for _ in reader)
            return {"rows": rows, "columns": header[:16], "size_kb": size_kb}
        except Exception as e:
            return {"error": str(e), "size_kb": size_kb}
    return {"size_kb": size_kb}


def scan_workspace(root_dir: str, max_depth: int = 3) -> Dict[str, Any]:
    root_abs = os.path.abspath(root_dir)
    result: Dict[str, Any] = {
        "workspace": root_abs,
        "documents": [],
        "pdfs": [],
        "images": [],
        "data_files": [],
    }

    for dirpath, dirnames, filenames in os.walk(root_abs):
        rel_dir = os.path.relpath(dirpath, root_abs)
        depth = 0 if rel_dir == "." else rel_dir.count(os.sep) + 1
        dirnames[:] = sorted(
            d for d in dirnames
            if d not in SKIP_DIRS and not d.startswith(".") and not d.lower().startswith("preview")
        )
        if depth > max_depth:
            dirnames[:] = []
            continue

        for fname in sorted(filenames):
            if fname.startswith(".") or fname.startswith("~$"):
                continue
            fpath = os.path.join(dirpath, fname)
            ext = os.path.splitext(fname)[1].lower()
            rpath = _rel(fpath, root_abs)

            if ext in DOC_EXTS:
                if ext == ".docx":
                    info = _analyze_docx(fpath)
                elif ext == ".pptx":
                    info = _analyze_pptx(fpath)
                else:
                    info = _analyze_markdown(fpath)
                result["documents"].append({"path": rpath, "type": ext.lstrip("."), **info})
            elif ext in PDF_EXTS:
                info = _analyze_pdf(fpath)
                result["pdfs"].append({"path": rpath, **info})
            elif ext in IMG_EXTS:
                info = _analyze_image(fpath)
                result["images"].append({"path": rpath, **info})
            elif ext in DATA_EXTS:
                info = _analyze_data(fpath)
                result["data_files"].append({"path": rpath, "type": ext.lstrip("."), **info})

    return result


def format_markdown_report(report: Dict[str, Any]) -> str:
    lines: List[str] = []
    lines.append(f"# 工作区素材盘点报告：`{os.path.basename(report['workspace'])}`")
    lines.append("")
    lines.append(
        f"- 文档：`{len(report['documents'])}` 份 ｜ "
        f"PDF 文献/报告：`{len(report['pdfs'])}` 份 ｜ "
        f"图片素材：`{len(report['images'])}` 张 ｜ "
        f"数据表：`{len(report['data_files'])}` 份"
    )
    lines.append("")

    if report["documents"]:
        lines.append("## 1. 核心文档与目录骨架")
        for d in report["documents"]:
            meta = []
            if "slides" in d:
                meta.append(f"{d['slides']} 页")
            if "paragraphs" in d:
                meta.append(f"{d['paragraphs']} 段")
            if d.get("embedded_media") or d.get("embedded_images"):
                mc = d.get("embedded_media") or d.get("embedded_images")
                meta.append(f"含 {mc} 张内嵌图")
            if "lines" in d:
                meta.append(f"{d['lines']} 行")
            meta_s = f"（{'，'.join(meta)}）" if meta else ""
            lines.append(f"- **`{d['path']}`** {meta_s}")
            for h in d.get("outline", [])[:10]:
                lines.append(f"  - {h}")
        lines.append("")

    if report["pdfs"]:
        lines.append("## 2. PDF 文献与 Tier-1 原图页码索引")
        for p in report["pdfs"]:
            pc = p.get("page_count", "?")
            hint = f" — *{p['title_hint']}*" if p.get("title_hint") else ""
            lines.append(f"- **`{p['path']}`**（共 {pc} 页）{hint}")
            if p.get("error"):
                lines.append(f"  - ⚠️ 扫描失败：{p['error']}")
            elif p.get("figures"):
                for fig in p["figures"][:8]:
                    lines.append(
                        f"  - `page_index={fig['page_index']}`（第 {fig['page_num']} 页）**{fig['label']}**：{fig['snippet']}"
                    )
            else:
                lines.append("  - 未检索到显式 `Fig./图` 标号（建议快速翻阅首页 Graphical Abstract 或核心图表页）")
        lines.append("")

    if report["images"]:
        lines.append("## 3. 本地图片资产（Tier-1 候选）")
        for im in report["images"]:
            dim = f"{im['width']}×{im['height']}px" if "width" in im else "未知尺寸"
            q = f" · {im['quality']}" if "quality" in im else ""
            lines.append(f"- **`{im['path']}`**（{dim}, {im.get('size_kb', '?')} KB{q}）")
        lines.append("")

    if report["data_files"]:
        lines.append("## 4. 结构化数据文件（Tier-2 矢量图表候选）")
        for df in report["data_files"]:
            cols = f"，列：{', '.join(df['columns'][:8])}" if df.get("columns") else ""
            rows = f"{df['rows']} 行" if "rows" in df else f"{df.get('size_kb', '?')} KB"
            lines.append(f"- **`{df['path']}`**（{rows}{cols}）")
        lines.append("")

    return "\n".join(lines)


def main() -> None:
    parser = argparse.ArgumentParser(description="Scan workspace for PPT content & visual assets")
    parser.add_argument("workspace_dir", help="Target directory containing source documents, PDFs, images, and data")
    parser.add_argument("--max-depth", type=int, default=3, help="Max directory recursion depth (default: 3)")
    parser.add_argument("--json", action="store_true", help="Output raw JSON instead of Markdown summary")
    args = parser.parse_args()

    rep = scan_workspace(args.workspace_dir, max_depth=args.max_depth)
    if args.json:
        print(json.dumps(rep, ensure_ascii=False, indent=2))
    else:
        print(format_markdown_report(rep))


if __name__ == "__main__":
    main()
