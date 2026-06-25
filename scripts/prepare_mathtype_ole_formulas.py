from __future__ import annotations

import argparse
import base64
import importlib.util
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path


MATHML_NS = "http://www.w3.org/1998/Math/MathML"
ET.register_namespace("", MATHML_NS)
DEFAULT_MATHPAGE_DIR = Path(r"C:\Program Files (x86)\MathType\MathPage\64")


def _resolve_mcp_root(cli_value: str | None) -> Path:
    if cli_value:
        return Path(cli_value).expanduser().resolve()
    env_value = os.environ.get("WORD_MATHTYPE_MCP_ROOT")
    if env_value:
        return Path(env_value).expanduser().resolve()
    raise RuntimeError(
        "word-mathtype-mcp root is required. Pass --mathtype-mcp-root or set WORD_MATHTYPE_MCP_ROOT."
    )


def _ensure_runtime_paths(mcp_root: Path, mathpage_dir: Path | None = None) -> None:
    site_packages = mcp_root / ".venv" / "Lib" / "site-packages"
    for candidate in (mcp_root, site_packages):
        if candidate.exists() and str(candidate) not in sys.path:
            sys.path.insert(0, str(candidate))
    pydeps = Path.cwd() / "_pydeps_pywin32"
    for candidate in (
        pydeps / "win32",
        pydeps / "win32" / "lib",
        pydeps,
        pydeps / "pywin32_system32",
    ):
        if candidate.exists() and str(candidate) not in sys.path:
            sys.path.insert(0, str(candidate))
    if (pydeps / "pywin32_system32").exists():
        os.add_dll_directory(str(pydeps / "pywin32_system32"))
        os.environ["PATH"] = str(pydeps / "pywin32_system32") + os.pathsep + os.environ.get("PATH", "")
    mathpage_dir = mathpage_dir or DEFAULT_MATHPAGE_DIR
    if mathpage_dir.exists():
        os.environ["PATH"] = str(mathpage_dir) + os.pathsep + os.environ.get("PATH", "")


def _normalize_known_symbol_errors(mathml: str) -> str:
    return re.sub(
        r"(<mn>1</mn>\s*</mrow>\s*)<mo>\|</mo>(\s*<mrow>\s*<mfrac>)",
        r"\1<mo>-</mo>\2",
        mathml,
    )


def _remove_explicit_multiplication(mathml: str) -> tuple[str, int]:
    """Drop explicit multiplication signs after OMML->MathML conversion.

    This is intentionally scoped to the multiplication sign emitted as a MathML
    operator. If a future paper needs vector cross products or Cartesian-product
    notation, run the preparer with --keep-explicit-times.
    """

    cleaned, count = re.subn(r"\s*<mo>\s*(?:\u00d7|\u8133)\s*</mo>\s*", "", mathml)
    return cleaned, count


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _is_mi(element: ET.Element, value: str) -> bool:
    return _local_name(element.tag) == "mi" and (element.text or "") == value


def _is_p_base(element: ET.Element) -> bool:
    if _is_mi(element, "P"):
        return True
    return _local_name(element.tag) == "mrow" and len(element) == 1 and _is_mi(element[0], "P")


def _starts_argument_group(element: ET.Element) -> bool:
    return (
        _local_name(element.tag) == "mrow"
        and len(element) > 0
        and _local_name(element[0].tag) == "mo"
        and (element[0].text or "") == "("
    )


def _is_projection_subscript_with_argument(element: ET.Element) -> bool:
    if _local_name(element.tag) != "mrow" or len(element) < 2:
        return False
    return (_is_mi(element[0], "D") or _is_mi(element[0], "G")) and _starts_argument_group(element[1])


def _fix_projection_operator_subscripts(mathml: str) -> tuple[str, int]:
    """Fix OMML->MathML cases where P_D(arg) becomes P_{D(arg)}."""

    try:
        root = ET.fromstring(mathml)
    except ET.ParseError:
        return mathml, 0

    fixed = 0

    def walk(parent: ET.Element) -> None:
        nonlocal fixed
        index = 0
        while index < len(parent):
            child = parent[index]
            if (
                _local_name(child.tag) == "msub"
                and len(child) == 2
                and _is_p_base(child[0])
                and _is_projection_subscript_with_argument(child[1])
            ):
                subscript = child[1]
                moved_children = list(subscript)[1:]
                for moved_child in moved_children:
                    subscript.remove(moved_child)
                for offset, moved_child in enumerate(moved_children, start=1):
                    parent.insert(index + offset, moved_child)
                fixed += 1
                index += max(1, len(moved_children))
                continue
            walk(child)
            index += 1

    walk(root)
    if fixed == 0:
        return mathml, 0
    return ET.tostring(root, encoding="unicode"), fixed


def _load_mathtype_support(mcp_root: Path):
    mathtype_support = mcp_root / "paper_mcp_server" / "mathtype_support.py"
    spec = importlib.util.spec_from_file_location("mathtype_support_direct", mathtype_support)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Cannot load {mathtype_support}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", required=True)
    parser.add_argument("--count", type=int, default=6)
    parser.add_argument("--formulas-file", required=True)
    parser.add_argument("--manifest-file", required=True)
    parser.add_argument("--mathtype-mcp-root", help="Path to a local word-mathtype-mcp checkout.")
    parser.add_argument("--mathpage-dir", help="Optional MathType MathPage directory to prepend to PATH.")
    parser.add_argument(
        "--include-absolute-source-path",
        action="store_true",
        help="Include the absolute source DOCX path in the manifest. Off by default to avoid leaking local paths.",
    )
    parser.add_argument(
        "--keep-explicit-times",
        action="store_true",
        help="Keep MathML <mo>×</mo> tokens instead of using implicit multiplication.",
    )
    args = parser.parse_args()

    mcp_root = _resolve_mcp_root(args.mathtype_mcp_root)
    mathpage_dir = Path(args.mathpage_dir).expanduser().resolve() if args.mathpage_dir else None
    _ensure_runtime_paths(mcp_root, mathpage_dir)
    mathtype_support = _load_mathtype_support(mcp_root)
    inspect_word_equations = mathtype_support.inspect_word_equations
    omml_to_mathml = mathtype_support.omml_to_mathml

    inspected = inspect_word_equations(args.source)
    items = list(inspected.get("items", []))[: args.count]
    formulas_path = Path(args.formulas_file)
    manifest_path = Path(args.manifest_file)
    formulas_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.parent.mkdir(parents=True, exist_ok=True)

    rows: list[str] = []
    manifest_items: list[dict] = []
    removed_explicit_times_total = 0
    fixed_projection_subscripts_total = 0
    for item in items:
        index = int(item["wordEquationIndex"])
        mathml = _normalize_known_symbol_errors(omml_to_mathml(str(item["omml"])))
        mathml, fixed_projection_subscripts = _fix_projection_operator_subscripts(mathml)
        fixed_projection_subscripts_total += fixed_projection_subscripts
        removed_explicit_times = 0
        if not args.keep_explicit_times:
            mathml, removed_explicit_times = _remove_explicit_multiplication(mathml)
            removed_explicit_times_total += removed_explicit_times
        encoded = base64.b64encode(mathml.encode("utf-8")).decode("ascii")
        rows.append(f"{index}\tMathML\t{encoded}")
        manifest_items.append(
            {
                "wordEquationIndex": index,
                "paragraphIndex": int(item["paragraphIndex"]),
                "equationIndexInParagraph": int(item["equationIndexInParagraph"]),
                "removedExplicitTimes": removed_explicit_times,
                "fixedProjectionSubscripts": fixed_projection_subscripts,
                "mathmlPreview": re.sub(r"\s+", " ", mathml)[:500],
            }
        )

    formulas_path.write_text("\n".join(rows) + "\n", encoding="utf-8")
    manifest_path.write_text(
        json.dumps(
            {
                "source": str(Path(args.source).resolve()) if args.include_absolute_source_path else Path(args.source).name,
                "count": len(items),
                "removedExplicitTimes": removed_explicit_times_total,
                "fixedProjectionSubscripts": fixed_projection_subscripts_total,
                "items": manifest_items,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    print(json.dumps({"ok": True, "count": len(items), "formulasFile": str(formulas_path)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
