#!/usr/bin/env python3
"""
Edexcel IAL Mathematics Content Verification Script
=================================================
Validates all data/*.json files for:
  1. JSON syntax and required schema fields
  2. LaTeX syntax pairing ($...$, $$...$$, \\begin{...}/\\end{...}, braces, \\left/\\right)
  3. Inline SVG XML well-formedness and HTML table tag balance
  4. Symbolic and algorithmic answer verification using SymPy and Python
"""

from __future__ import annotations

import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"

REQUIRED_TOP_KEYS = ["moduleId", "moduleNameEn", "moduleNameZh", "chapters"]
REQUIRED_CHAPTER_KEYS = [
    "chapterId",
    "chapterNumber",
    "titleEn",
    "titleZh",
    "keyConcepts",
    "commonPitfalls",
    "workedExamples",
    "practiceQuestions",
]


def check_latex_text(text: str, location: str) -> list[str]:
    """Validate LaTeX delimiter pairing, environments, braces, and \\left/\\right."""
    errors: list[str] = []
    if not text or not isinstance(text, str):
        return errors

    # 1. Strip escaped dollars (\$) before counting delimiters
    cleaned = re.sub(r"\\\$", "", text)

    # Check $$ pairing
    display_chunks = cleaned.split("$$")
    if len(display_chunks) % 2 == 0:
        errors.append(f"{location}: Unmatched '$$' display math delimiter.")
        return errors

    # Collect math segments and check inline $ pairing in non-display text
    math_segments: list[str] = []
    for idx, chunk in enumerate(display_chunks):
        if idx % 2 == 1:
            if not chunk.strip():
                errors.append(f"{location}: Empty '$$$$' display math block.")
            math_segments.append(chunk)
        else:
            inline_parts = chunk.split("$")
            if len(inline_parts) % 2 == 0:
                errors.append(f"{location}: Unmatched '$' inline math delimiter.")
            else:
                for j in range(1, len(inline_parts), 2):
                    seg = inline_parts[j]
                    if not seg.strip():
                        errors.append(f"{location}: Empty inline math '$$'.")
                    math_segments.append(seg)

    # 2. Validate \begin{...} / \end{...}, braces, and \left / \right inside math segments
    for seg_idx, seg in enumerate(math_segments, start=1):
        # Environments
        env_tokens = re.findall(r"\\(begin|end)\{([a-zA-Z0-9*]+)\}", seg)
        stack: list[str] = []
        for kind, env_name in env_tokens:
            if kind == "begin":
                stack.append(env_name)
            else:
                if not stack:
                    errors.append(
                        f"{location} (math #{seg_idx}): Unexpected \\end{{{env_name}}} without matching \\begin."
                    )
                elif stack[-1] != env_name:
                    errors.append(
                        f"{location} (math #{seg_idx}): Mismatched environment \\begin{{{stack[-1]}}} closed by \\end{{{env_name}}}."
                    )
                else:
                    stack.pop()
        if stack:
            errors.append(
                f"{location} (math #{seg_idx}): Unclosed LaTeX environment(s): {', '.join(stack)}."
            )

        # Braces (ignoring escaped \{ and \})
        brace_clean = re.sub(r"\\[{}]", "", seg)
        depth = 0
        for ch in brace_clean:
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth < 0:
                    errors.append(f"{location} (math #{seg_idx}): Extra closing brace '}}'.")
                    break
        if depth > 0:
            errors.append(f"{location} (math #{seg_idx}): {depth} unclosed opening brace(s) '{{'.")

        # \left and \right balance
        left_count = len(re.findall(r"\\left(?![a-zA-Z])", seg))
        right_count = len(re.findall(r"\\right(?![a-zA-Z])", seg))
        if left_count != right_count:
            errors.append(
                f"{location} (math #{seg_idx}): Mismatched \\left ({left_count}) vs \\right ({right_count})."
            )

    return errors


def check_svg_and_table(item: dict[str, Any], location: str) -> list[str]:
    """Validate optional svgDiagram XML and htmlTable structure."""
    errors: list[str] = []
    svg = item.get("svgDiagram", "")
    if svg:
        try:
            root = ET.fromstring(svg)
            if not root.tag.endswith("svg"):
                errors.append(f"{location}: svgDiagram root tag is '{root.tag}', expected 'svg'.")
        except ET.ParseError as exc:
            errors.append(f"{location}: Invalid SVG XML: {exc}")

    table = item.get("htmlTable", "")
    if table:
        if "<table" not in table.lower() or "</table>" not in table.lower():
            errors.append(f"{location}: htmlTable must contain matching <table> and </table> tags.")
        tr_open = len(re.findall(r"<tr\b", table, flags=re.IGNORECASE))
        tr_close = len(re.findall(r"</tr>", table, flags=re.IGNORECASE))
        if tr_open != tr_close or tr_open == 0:
            errors.append(f"{location}: htmlTable has mismatched <tr> ({tr_open}) and </tr> ({tr_close}).")
    return errors


def validate_chapter_dict(ch: dict[str, Any], ch_loc: str) -> tuple[list[str], list[tuple[str, str, str]]]:
    """Validate a single chapter dictionary and collect its SymPy checks."""
    errors: list[str] = []
    sympy_checks: list[tuple[str, str, str]] = []

    for key in REQUIRED_CHAPTER_KEYS:
        if key not in ch:
            errors.append(f"{ch_loc}: Missing required chapter key '{key}'.")

    for field in ["summaryEn", "summaryZh"]:
        errors.extend(check_latex_text(ch.get(field, ""), f"{ch_loc}.{field}"))

    for idx, kc in enumerate(ch.get("keyConcepts", []), start=1):
        if isinstance(kc, dict):
            for f in ["titleEn", "titleZh", "contentEn", "contentZh"]:
                errors.extend(check_latex_text(kc.get(f, ""), f"{ch_loc}.keyConcepts[{idx}].{f}"))
        elif isinstance(kc, str):
            errors.extend(check_latex_text(kc, f"{ch_loc}.keyConcepts[{idx}]"))

    for idx, cp in enumerate(ch.get("commonPitfalls", []), start=1):
        if isinstance(cp, dict):
            for f in ["titleEn", "titleZh", "detailEn", "detailZh"]:
                errors.extend(check_latex_text(cp.get(f, ""), f"{ch_loc}.commonPitfalls[{idx}].{f}"))
        elif isinstance(cp, str):
            errors.extend(check_latex_text(cp, f"{ch_loc}.commonPitfalls[{idx}]"))

    for list_name in ["workedExamples", "practiceQuestions"]:
        items = ch.get(list_name, [])
        for idx, item in enumerate(items, start=1):
            item_loc = f"{ch_loc}.{list_name}[{idx}]({item.get('id', 'unknown')})"
            for req in ["id", "number", "titleEn", "titleZh", "questionEn", "steps"]:
                if req not in item:
                    errors.append(f"{item_loc}: Missing required key '{req}'.")

            if list_name == "practiceQuestions":
                for req in ["difficulty", "marksTotal", "hintEn", "hintZh"]:
                    if req not in item:
                        errors.append(f"{item_loc}: Missing required practice question key '{req}'.")

            for f in ["titleEn", "titleZh", "questionEn", "hintEn", "hintZh", "pitfallEn", "pitfallZh"]:
                errors.extend(check_latex_text(item.get(f, ""), f"{item_loc}.{f}"))
            errors.extend(check_svg_and_table(item, item_loc))

            steps = item.get("steps", [])
            if not isinstance(steps, list) or len(steps) == 0:
                errors.append(f"{item_loc}: 'steps' must be a non-empty list.")
            for s_idx, step in enumerate(steps, start=1):
                s_loc = f"{item_loc}.steps[{s_idx}]"
                for f in ["math", "explanationEn", "explanationZh"]:
                    errors.extend(check_latex_text(step.get(f, ""), f"{s_loc}.{f}"))
                if not step.get("markTag"):
                    errors.append(f"{s_loc}: Missing 'markTag'.")
                errors.extend(check_svg_and_table(step, s_loc))

            check_obj = item.get("sympyCheck")
            if isinstance(check_obj, dict) and check_obj.get("code"):
                sympy_checks.append(
                    (item_loc, check_obj.get("description", "Symbolic check"), check_obj["code"])
                )

    return errors, sympy_checks


def validate_module_file(json_path: Path) -> tuple[list[str], list[tuple[str, str, str]]]:
    """Return (errors, sympy_checks[(location, description, code)])."""
    errors: list[str] = []
    sympy_checks: list[tuple[str, str, str]] = []

    try:
        data = json.loads(json_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        return [f"{json_path.name}: Invalid JSON syntax: {exc}"], []

    for key in REQUIRED_TOP_KEYS:
        if key not in data:
            errors.append(f"{json_path.name}: Missing required top-level key '{key}'.")

    chapters = data.get("chapters", [])
    if not isinstance(chapters, list) or len(chapters) == 0:
        errors.append(f"{json_path.name}: 'chapters' must be a non-empty list.")
        return errors, sympy_checks

    for ch_idx, ch in enumerate(chapters, start=1):
        ch_errs, ch_checks = validate_chapter_dict(ch, f"{json_path.name}::Chapter[{ch_idx}]")
        errors.extend(ch_errs)
        sympy_checks.extend(ch_checks)

    return errors, sympy_checks


def run_sympy_verifications(sympy_checks: list[tuple[str, str, str]], target_modules: set[str] | None = None) -> list[str]:
    """Run SymPy checks embedded in JSON files plus built-in Worked Example checks."""
    errors: list[str] = []
    try:
        import sympy  # type: ignore
    except ImportError:
        print("[WARNING] SymPy is not installed. Run: pip install sympy")
        return ["SymPy library is not installed; mathematical verification skipped."]

    x = sympy.Symbol("x", real=True)

    # Built-in Worked Example verification suite tagged by moduleId
    builtin_checks = [
        (
            "fp2",
            "FP2 Worked Example 1",
            "Verify x/(x+2) < 2/(x-1) => (-2, -1) U (1, 4)",
            "sol = sympy.solveset(x/(x+2) < 2/(x-1), x, domain=sympy.S.Reals); "
            "expected = sympy.Union(sympy.Interval.open(-2, -1), sympy.Interval.open(1, 4)); "
            "assert sol == expected",
        ),
        (
            "fp2",
            "FP2 Worked Example 2",
            "Verify |x^2 - 4x| > 3x - 6 => (-oo, 3) U (6, oo)",
            "sol = sympy.solveset(sympy.Abs(x**2 - 4*x) > 3*x - 6, x, domain=sympy.S.Reals); "
            "expected = sympy.Union(sympy.Interval.open(-sympy.oo, 3), sympy.Interval.open(6, sympy.oo)); "
            "assert sol == expected",
        ),
        (
            "fp3",
            "FP3 Worked Example 1",
            "Verify roots of 2*cosh^2(x) - 5*sinh(x) - 5 = 0",
            "expr = (2*sympy.cosh(x)**2 - 5*sympy.sinh(x) - 5).rewrite(sympy.exp); "
            "assert sympy.simplify(expr.subs(x, sympy.log(3 + sympy.sqrt(10)))) == 0; "
            "assert sympy.simplify(expr.subs(x, sympy.log((sympy.sqrt(5) - 1)/2))) == 0",
        ),
        (
            "fp3",
            "FP3 Worked Example 2",
            "Verify integral_{-2}^{2} sqrt(x^2 + 4x + 13) dx = 10 + (9/2)*ln(3)",
            "val = sympy.integrate(sympy.sqrt(x**2 + 4*x + 13), (x, -2, 2)); "
            "expected = 10 + sympy.Rational(9, 2)*sympy.log(3); "
            "assert sympy.simplify(val.rewrite(sympy.log) - expected) == 0",
        ),
        (
            "m2",
            "M2 Worked Example 1",
            "Verify greatest height 10 m, time 20/7 s, range 40*sqrt(3) m",
            "g = sympy.Rational(49, 5); u = 28; ux = u*sympy.sqrt(3)/2; uy = u*sympy.Rational(1, 2); "
            "H = uy**2/(2*g); T = 2*uy/g; R = ux*T; "
            "assert H == 10 and T == sympy.Rational(20, 7) and R == 40*sympy.sqrt(3)",
        ),
        (
            "m2",
            "M2 Worked Example 2",
            "Verify cliff projectile t = 4 s, impact speed 4.9*sqrt(41), tan(theta) = 5/4",
            "g = sympy.Rational(49, 5); ux = sympy.Rational(98, 5); uy = sympy.Rational(147, 10); "
            "roots = [r for r in sympy.solve(uy*x - sympy.Rational(1, 2)*g*x**2 + sympy.Rational(98, 5), x) if r > 0]; "
            "assert roots == [4]; vy = uy - g*4; assert vy == -sympy.Rational(49, 2); "
            "assert sympy.simplify(sympy.sqrt(ux**2 + vy**2) - sympy.Rational(49, 10)*sympy.sqrt(41)) == 0",
        ),
    ]

    filtered_builtins = [
        (loc, desc, code)
        for mod_id, loc, desc, code in builtin_checks
        if target_modules is None or mod_id in target_modules
    ]
    all_checks = filtered_builtins + sympy_checks
    print(f"\nRunning {len(all_checks)} SymPy / algorithmic verification checks...")
    for location, desc, code in all_checks:
        ns = {"sympy": sympy, "x": x}
        try:
            exec(code, ns, ns)
            print(f"  [PASS] {location}: {desc}")
        except Exception as exc:
            msg = f"SymPy check FAILED at {location} ({desc}): {exc}"
            print(f"  [FAIL] {msg}")
            errors.append(msg)

    return errors


def main() -> int:
    args = sys.argv[1:]
    if len(args) >= 2 and args[0] == "--chapter-file":
        ch_paths = [Path(p) for p in args[1:]]
        all_errors: list[str] = []
        all_checks: list[tuple[str, str, str]] = []
        for cp in ch_paths:
            print(f"Checking standalone chapter file {cp.name} ...")
            try:
                ch_data = json.loads(cp.read_text(encoding="utf-8"))
            except json.JSONDecodeError as exc:
                all_errors.append(f"{cp.name}: Invalid JSON: {exc}")
                continue
            errs, checks = validate_chapter_dict(ch_data, cp.name)
            all_errors.extend(errs)
            all_checks.extend(checks)
            if not errs:
                print(f"  [OK] {cp.name}: Schema, LaTeX, SVG, HTML tables passed ({len(ch_data.get('practiceQuestions', []))} PQs).")
            else:
                for e in errs:
                    print(f"  [ERROR] {e}")
        sympy_errs = run_sympy_verifications(all_checks, target_modules=set())
        all_errors.extend(sympy_errs)
        if all_errors:
            print(f"CHAPTER VERIFICATION FAILED with {len(all_errors)} issue(s).")
            return 1
        print(f"ALL CHAPTER CHECKS PASSED ({len(all_checks)} SymPy checks)!")
        return 0

    cli_args = [a.lower().replace(".json", "") for a in args]
    target_modules = set(cli_args) if cli_args else None

    json_files = sorted(DATA_DIR.glob("*.json"))
    if target_modules is not None:
        json_files = [p for p in json_files if p.stem.lower() in target_modules]

    if not json_files:
        print(f"No matching JSON files found in {DATA_DIR}")
        return 1

    print("=" * 72)
    print("Edexcel IAL Mathematics Content & LaTeX Verification")
    print("=" * 72)

    all_errors: list[str] = []
    all_sympy_checks: list[tuple[str, str, str]] = []

    for json_path in json_files:
        print(f"Checking {json_path.name} ...")
        errs, checks = validate_module_file(json_path)
        all_errors.extend(errs)
        all_sympy_checks.extend(checks)
        if not errs:
            print(f"  [OK] Schema, LaTeX delimiters, SVG, and HTML tables passed.")
        else:
            for e in errs:
                print(f"  [ERROR] {e}")

    sympy_errors = run_sympy_verifications(all_sympy_checks, target_modules)
    all_errors.extend(sympy_errors)

    print("\n" + "=" * 72)
    if all_errors:
        print(f"VERIFICATION FAILED with {len(all_errors)} issue(s).")
        return 1

    print(f"ALL CHECKS PASSED across {len(json_files)} module files!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
