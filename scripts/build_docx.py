#!/usr/bin/env python3
"""
Edexcel IAL Mathematics DOCX Exporter (via Markdown + Pandoc)
=============================================================
Reads every data/*.json module file and generates two Microsoft Word (.docx)
editions with native editable Office Math (OMML) equations, clean tables,
and embedded high-resolution diagram images:

  1. exports/student/<moduleId>_student.docx   (Student Practice Edition)
  2. exports/solution/<moduleId>_solution.docx (Complete Solutions Edition)
"""

from __future__ import annotations

import html
import json
import re
import shutil
import subprocess
import sys
import tempfile
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
EXPORTS_STUDENT_DIR = BASE_DIR / "exports" / "student"
EXPORTS_SOLUTION_DIR = BASE_DIR / "exports" / "solution"


class SimpleHTMLTableParser(HTMLParser):
    """Converts a standard HTML <table> into rows of text cells for Markdown pipe tables."""

    def __init__(self) -> None:
        super().__init__()
        self.rows: list[list[str]] = []
        self._current_row: list[str] | None = None
        self._current_cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t == "tr":
            self._current_row = []
        elif t in ("th", "td"):
            self._current_cell = []

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("th", "td") and self._current_cell is not None and self._current_row is not None:
            cell_text = " ".join("".join(self._current_cell).split())
            self._current_row.append(cell_text)
            self._current_cell = None
        elif t == "tr" and self._current_row is not None:
            if any(cell != "" for cell in self._current_row):
                self.rows.append(self._current_row)
            self._current_row = None

    def handle_data(self, data: str) -> None:
        if self._current_cell is not None:
            self._current_cell.append(html.unescape(data))


def html_table_to_markdown(html_table: str) -> str:
    """Convert an HTML table string to a Pandoc Markdown pipe table."""
    parser = SimpleHTMLTableParser()
    parser.feed(html_table)
    if not parser.rows:
        return ""

    col_count = max(len(r) for r in parser.rows)
    padded_rows = [r + [""] * (col_count - len(r)) for r in parser.rows]

    def fmt_row(cells: list[str]) -> str:
        safe = [c.replace("|", "\\|") for c in cells]
        return "| " + " | ".join(safe) + " |"

    lines = [
        fmt_row(padded_rows[0]),
        "| " + " | ".join(["---"] * col_count) + " |",
    ]
    for row in padded_rows[1:]:
        lines.append(fmt_row(row))
    return "\n".join(lines)


def find_pandoc_executable() -> str | None:
    """Locate Pandoc on PATH or via pypandoc / pypandoc-binary."""
    system_pandoc = shutil.which("pandoc")
    if system_pandoc:
        return system_pandoc

    try:
        import pypandoc  # type: ignore

        return pypandoc.get_pandoc_path()
    except Exception:
        return None


def render_svg_to_image(svg_content: str, out_stem: Path) -> Path:
    """Render an inline SVG string to a high-DPI PNG (preferred for Word) or fallback to SVG."""
    svg_path = out_stem.with_suffix(".svg")
    png_path = out_stem.with_suffix(".png")
    svg_path.write_text(svg_content, encoding="utf-8")

    # Option 1: PyMuPDF — clean zero-external-DLL rendering on Windows
    try:
        import pymupdf  # type: ignore

        doc = pymupdf.open(stream=svg_content.encode("utf-8"), filetype="svg")
        page = doc[0]
        pix = page.get_pixmap(dpi=220, alpha=False)
        pix.save(str(png_path))
        doc.close()
        return png_path
    except Exception:
        pass

    # Option 2: CairoSVG
    try:
        import cairosvg  # type: ignore

        cairosvg.svg2png(bytestring=svg_content.encode("utf-8"), write_to=str(png_path), scale=2.0)
        return png_path
    except Exception:
        pass

    # Option 3: rsvg-convert CLI
    rsvg_bin = shutil.which("rsvg-convert")
    if rsvg_bin:
        res = subprocess.run(
            [rsvg_bin, "-z", "2", "-o", str(png_path), str(svg_path)],
            capture_output=True,
            text=True,
        )
        if res.returncode == 0 and png_path.exists():
            return png_path

    # Fallback: Native SVG (supported by Microsoft Word 2019 / 365)
    return svg_path


def normalize_latex_for_pandoc(text: str) -> str:
    """
    Ensure LaTeX math blocks format cleanly for Pandoc's texmath -> Word OMML parser:
      - Display math $$...$$ gets surrounding blank lines
      - Replace macros unsupported by older texmath parsers if any
      - Ensure inline math has no stray outer spaces
    """
    if not text:
        return ""

    # Pandoc texmath handles \mathrm{...} and \operatorname{...} nicely,
    # and replacing \Big[ / \Big] with \left[ / \right] ensures clean OMML brackets.
    text = text.replace(r"\Big[", r"\left[").replace(r"\Big]", r"\right]")

    # Ensure $$ ... $$ sits on its own paragraph for clean display OMML equations
    def format_display(match: re.Match[str]) -> str:
        inner = match.group(1).strip()
        return f"\n\n$$\n{inner}\n$$\n\n"

    text = re.sub(r"\$\$(.*?)\$\$", format_display, text, flags=re.DOTALL)
    # Collapse excessive blank lines
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def build_module_markdown(
    data: dict[str, Any],
    edition: str,
    asset_dir: Path,
) -> str:
    """Build complete Markdown source for either 'student' or 'solution' edition."""
    is_solution = edition == "solution"
    module_name_en = data["moduleNameEn"]
    module_name_zh = data["moduleNameZh"]
    edition_label = (
        "Complete Solutions Edition (With Full Mark Scheme) / 完整詳解版（含標準答案與評分標準）"
        if is_solution
        else "Student Practice Edition (Model Answers Hidden) / 學生練習版（不含標準答案）"
    )

    lines: list[str] = [
        "---",
        f'title: "Pearson Edexcel International Advanced Level — {module_name_en} ({module_name_zh})"',
        f'subtitle: "{edition_label}"',
        'author: "Built by Louis Chu — Your Professional Maths & Science Coach（您的專業數理教練）"',
        "---",
        "",
        f"> **Edition / 版本**：{edition_label}  ",
        "> **Coach / 教練**：Built by Louis Chu — Your Professional Maths & Science Coach（您的專業數理教練）",
        "",
    ]

    asset_counter = 0

    def append_diagram_and_table(obj: dict[str, Any], caption_prefix: str) -> None:
        nonlocal asset_counter
        svg = obj.get("svgDiagram", "")
        if svg:
            asset_counter += 1
            img_path = render_svg_to_image(svg, asset_dir / f"{data['moduleId']}_fig_{asset_counter}")
            # Use forward slashes for Pandoc path reliability on Windows
            lines.append("")
            lines.append(f"![{caption_prefix} Diagram]({img_path.as_posix()}){{ width=85% }}")
            lines.append("")

        html_tbl = obj.get("htmlTable", "")
        if html_tbl:
            md_tbl = html_table_to_markdown(html_tbl)
            if md_tbl:
                lines.append("")
                lines.append(md_tbl)
                lines.append("")

    def append_steps(steps: list[dict[str, Any]], label_prefix: str) -> None:
        for idx, step in enumerate(steps, start=1):
            mark_tag = step.get("markTag", "")
            lines.append(f"**Step {idx} / 步驟 {idx}** — **[{mark_tag}]**")
            lines.append("")
            if step.get("explanationEn"):
                lines.append(normalize_latex_for_pandoc(step["explanationEn"]))
                lines.append("")
            if step.get("explanationZh"):
                lines.append(f"*{normalize_latex_for_pandoc(step['explanationZh'])}*")
                lines.append("")
            if step.get("math"):
                lines.append(normalize_latex_for_pandoc(step["math"]))
                lines.append("")
            append_diagram_and_table(step, f"{label_prefix} Step {idx}")

    for ch in data.get("chapters", []):
        ch_num = ch["chapterNumber"]
        lines.append(f"# Chapter {ch_num}: {ch['titleEn']}（第 {ch_num} 章：{ch['titleZh']}）")
        lines.append("")
        if ch.get("summaryEn"):
            lines.append(normalize_latex_for_pandoc(ch["summaryEn"]))
            lines.append("")
        if ch.get("summaryZh"):
            lines.append(normalize_latex_for_pandoc(ch["summaryZh"]))
            lines.append("")

        # Section 1: Key Concepts
        lines.append("## Key Concepts and Essential Formulas / 核心概念與必背公式")
        lines.append("")
        for kc in ch.get("keyConcepts", []):
            if isinstance(kc, dict):
                lines.append(f"### {kc.get('titleEn', '')}（{kc.get('titleZh', '')}）")
                lines.append("")
                if kc.get("contentEn"):
                    lines.append(normalize_latex_for_pandoc(kc["contentEn"]))
                    lines.append("")
                if kc.get("contentZh"):
                    lines.append(normalize_latex_for_pandoc(kc["contentZh"]))
                    lines.append("")
            else:
                lines.append(normalize_latex_for_pandoc(str(kc)))
                lines.append("")

        # Section 2: Common Pitfalls
        lines.append("## Common Pitfalls and Examiner Warnings / 常見錯誤提醒")
        lines.append("")
        for cp in ch.get("commonPitfalls", []):
            if isinstance(cp, dict):
                lines.append(f"- **{cp.get('titleEn', '')}（{cp.get('titleZh', '')}）**：")
                if cp.get("detailEn"):
                    lines.append(f"  {normalize_latex_for_pandoc(cp['detailEn'])}")
                if cp.get("detailZh"):
                    lines.append(f"  {normalize_latex_for_pandoc(cp['detailZh'])}")
                lines.append("")
            else:
                lines.append(f"- {normalize_latex_for_pandoc(str(cp))}")
                lines.append("")

        # Section 3: Worked Examples (Included in both editions as study notes)
        lines.append("## Worked Examples / 完整示範例題")
        lines.append("")
        for we in ch.get("workedExamples", []):
            marks_str = f" — Total Marks: {we['marksTotal']}" if we.get("marksTotal") else ""
            lines.append(
                f"### Worked Example {we['number']}: {we['titleEn']}（示範例題 {we['number']}：{we['titleZh']}）{marks_str}"
            )
            lines.append("")
            lines.append(normalize_latex_for_pandoc(we["questionEn"]))
            lines.append("")
            append_diagram_and_table(we, f"Worked Example {we['number']}")
            lines.append("#### Complete Model Answer and Mark Scheme / 完整標準答案與評分標準")
            lines.append("")
            append_steps(we.get("steps", []), f"Worked Example {we['number']}")
            if we.get("pitfallEn") or we.get("pitfallZh"):
                lines.append(f"> **Common Pitfall Warning / 常見錯誤提醒**：{normalize_latex_for_pandoc(we.get('pitfallEn', ''))}")
                if we.get("pitfallZh"):
                    lines.append(f"> {normalize_latex_for_pandoc(we['pitfallZh'])}")
                lines.append("")

        # Section 4: Practice Questions
        lines.append("## Practice Questions / 分級練習題目")
        lines.append("")
        for pq in ch.get("practiceQuestions", []):
            lines.append(
                f"### Practice Question {pq['number']}: {pq['titleEn']}（練習題目 {pq['number']}：{pq['titleZh']}）"
            )
            lines.append("")
            lines.append(
                f"**Difficulty / 難度**：{pq['difficulty']} | **Total Marks / 總分**：{pq['marksTotal']}"
            )
            lines.append("")
            lines.append(normalize_latex_for_pandoc(pq["questionEn"]))
            lines.append("")
            append_diagram_and_table(pq, f"Practice Question {pq['number']}")

            if is_solution:
                if pq.get("hintEn") or pq.get("hintZh"):
                    lines.append(f"> **Solving Hint / 解題提示**：{normalize_latex_for_pandoc(pq.get('hintEn', ''))}")
                    if pq.get("hintZh"):
                        lines.append(f"> {normalize_latex_for_pandoc(pq['hintZh'])}")
                    lines.append("")
                lines.append("#### Complete Model Answer and Mark Scheme / 完整標準答案與評分標準")
                lines.append("")
                append_steps(pq.get("steps", []), f"Practice Question {pq['number']}")
                if pq.get("pitfallEn") or pq.get("pitfallZh"):
                    lines.append(
                        f"> **Common Pitfall Warning / 常見錯誤提醒**：{normalize_latex_for_pandoc(pq.get('pitfallEn', ''))}"
                    )
                    if pq.get("pitfallZh"):
                        lines.append(f"> {normalize_latex_for_pandoc(pq['pitfallZh'])}")
                    lines.append("")
            else:
                lines.append(
                    "> *Student Working Space / 學生作答區（請於下方空白處作答，或配合完整詳解版核對 Edexcel 評分標準）*"
                )
                lines.append("")
                lines.append("\\")
                lines.append("")
                lines.append("\\")
                lines.append("")

        lines.append("---")
        lines.append("")

    return "\n".join(lines)


REFERENCE_DOCX = Path(__file__).resolve().parent / "reference.docx"


def convert_markdown_to_docx(pandoc_bin: str, md_path: Path, docx_path: Path, resource_dir: Path) -> None:
    """Invoke Pandoc to convert Markdown + LaTeX into native OMML Word (.docx)."""
    docx_path.parent.mkdir(parents=True, exist_ok=True)
    cmd = [
        pandoc_bin,
        str(md_path),
        "--from=markdown+tex_math_dollars+pipe_tables+grid_tables",
        "--to=docx",
        f"--resource-path={resource_dir}",
        "--standalone",
    ]
    if REFERENCE_DOCX.exists():
        cmd.append(f"--reference-doc={REFERENCE_DOCX}")
    cmd.extend(["-o", str(docx_path)])
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if res.returncode != 0:
        raise RuntimeError(f"Pandoc failed ({res.returncode}):\n{res.stderr}")
    if res.stderr.strip():
        print(f"    [Pandoc note] {res.stderr.strip()}")


def main() -> int:
    pandoc_bin = find_pandoc_executable()
    if not pandoc_bin:
        print("[ERROR] Pandoc was not found on PATH or via pypandoc-binary.")
        print("Please install Pandoc using one of the following commands:")
        print("  Option A (recommended, no admin required): pip install pypandoc-binary pymupdf sympy")
        print("  Option B (system-wide via winget):         winget install --id JohnMacFarlane.Pandoc")
        return 1

    cli_targets = {a.lower().replace(".json", "") for a in sys.argv[1:]}
    json_files = sorted(DATA_DIR.glob("*.json"))
    if cli_targets:
        json_files = [p for p in json_files if p.stem.lower() in cli_targets]

    if not json_files:
        print(f"[ERROR] No matching JSON files found in {DATA_DIR}")
        return 1

    EXPORTS_STUDENT_DIR.mkdir(parents=True, exist_ok=True)
    EXPORTS_SOLUTION_DIR.mkdir(parents=True, exist_ok=True)
    student_ch_dir = EXPORTS_STUDENT_DIR / "chapters"
    solution_ch_dir = EXPORTS_SOLUTION_DIR / "chapters"
    student_ch_dir.mkdir(parents=True, exist_ok=True)
    solution_ch_dir.mkdir(parents=True, exist_ok=True)

    print("=" * 72)
    print(f"Building Word (.docx) Exports using Pandoc: {pandoc_bin}")
    print("=" * 72)

    with tempfile.TemporaryDirectory(prefix="ial_math_docx_") as tmp_str:
        tmp_dir = Path(tmp_str)
        asset_dir = tmp_dir / "assets"
        asset_dir.mkdir(parents=True, exist_ok=True)

        for json_path in json_files:
            data = json.loads(json_path.read_text(encoding="utf-8"))
            mod_id = data["moduleId"]
            print(f"\nModule: {data['moduleNameEn']} ({mod_id})")

            # 1. Full-module bound workbooks
            for edition, out_dir in [
                ("student", EXPORTS_STUDENT_DIR),
                ("solution", EXPORTS_SOLUTION_DIR),
            ]:
                md_text = build_module_markdown(data, edition, asset_dir)
                md_path = tmp_dir / f"{mod_id}_{edition}.md"
                md_path.write_text(md_text, encoding="utf-8")

                docx_path = out_dir / f"{mod_id}_{edition}.docx"
                convert_markdown_to_docx(pandoc_bin, md_path, docx_path, asset_dir)
                size_kb = docx_path.stat().st_size / 1024.0
                print(f"  [OK] Generated {docx_path.relative_to(BASE_DIR)} ({size_kb:.1f} KB)")

            # 2. Per-chapter individual worksheets & solutions
            for ch in data.get("chapters", []):
                ch_id = ch["chapterId"]
                single_ch_data = {
                    **data,
                    "chapters": [ch],
                }
                for edition, out_dir in [
                    ("student", student_ch_dir),
                    ("solution", solution_ch_dir),
                ]:
                    md_text = build_module_markdown(single_ch_data, edition, asset_dir)
                    md_path = tmp_dir / f"{ch_id}_{edition}.md"
                    md_path.write_text(md_text, encoding="utf-8")

                    docx_path = out_dir / f"{ch_id}_{edition}.docx"
                    convert_markdown_to_docx(pandoc_bin, md_path, docx_path, asset_dir)
                print(f"    [OK] Chapter worksheets: {ch_id}_student.docx & {ch_id}_solution.docx")

    print("\n" + "=" * 72)
    print("All Word (.docx) exports completed successfully!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
