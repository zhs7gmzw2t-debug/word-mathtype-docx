from __future__ import annotations

import argparse
import base64
import html
import json
from dataclasses import dataclass
from pathlib import Path

import docx


MATH_NS = "http://www.w3.org/1998/Math/MathML"


def _tag(name: str, content: str) -> str:
    return f"<{name}>{content}</{name}>"


def mi(value: str) -> str:
    return _tag("mi", html.escape(value))


def mn(value: str | int) -> str:
    return _tag("mn", html.escape(str(value)))


def mo(value: str) -> str:
    return _tag("mo", html.escape(value))


def mrow(*parts: str) -> str:
    return _tag("mrow", "".join(parts))


def math(*parts: str) -> str:
    return f'<math xmlns="{MATH_NS}">{mrow(*parts)}</math>'


def msub(base: str, sub: str) -> str:
    return f"<msub>{base}{sub}</msub>"


def msup(base: str, sup: str) -> str:
    return f"<msup>{base}{sup}</msup>"


def sub(base: str, index: str | int) -> str:
    return msub(mi(base), mn(index))


def sub_letter(base: str, index: str) -> str:
    return msub(mi(base), mi(index))


def star(base: str) -> str:
    return msup(base, mo("*"))


def paren(*parts: str) -> str:
    return mrow(mo("("), *parts, mo(")"))


def power2(base: str) -> str:
    return msup(base, mn(2))


def linear_fraction(numerator: str, denominator: str) -> str:
    return mrow(numerator, mo("/"), denominator)


@dataclass(frozen=True)
class InlineFormula:
    target: str
    mathml: str
    note: str


def _targets() -> list[InlineFormula]:
    vd = sub_letter("V", "D")
    vg = sub_letter("V", "G")
    hd = sub_letter("H", "D")
    xg = sub_letter("X", "G")
    fd = sub_letter("F", "D")
    fg = sub_letter("F", "G")
    d0 = sub("D", 0)
    c1 = sub("c", 1)
    c2 = sub("c", 2)
    c_big1 = sub("C", 1)
    c_big2 = sub("C", 2)

    concave_d_num = mrow(mn(2), power2(paren(mn(4), mo("-"), mn(3), mi("t"))))
    concave_g_num = mrow(
        mn(2),
        power2(paren(mn(1), mo("-"), mi("t"))),
        power2(paren(mn(4), mo("-"), mi("t"))),
    )

    targets = [
        InlineFormula("γ>2(1-t)²(4-t)²/D₀", math(mi("γ"), mo(">"), linear_fraction(concave_g_num, d0)), "strict-concavity condition"),
        InlineFormula("δ>2(4-3t)²/D₀", math(mi("δ"), mo(">"), linear_fraction(concave_d_num, d0)), "strict-concavity condition"),
        InlineFormula("A(c1,c2)<0", math(mi("A"), paren(c1, mo(","), c2), mo("<"), mn(0)), "interior comparison condition"),
        InlineFormula("V_D>=V_G", math(vd, mo("≥"), vg), "mode-comparison inequality"),
        InlineFormula("V_G>=V_D", math(vg, mo("≥"), vd), "mode-comparison inequality"),
        InlineFormula("V_D=V_G", math(vd, mo("="), vg), "mode-comparison equality"),
        InlineFormula("c2<=c1", math(c2, mo("≤"), c1), "cost ordering"),
        InlineFormula("0<t<1", math(mn(0), mo("<"), mi("t"), mo("<"), mn(1)), "quality-difference domain"),
        InlineFormula("C1=c1-x", math(c_big1, mo("="), c1, mo("-"), mi("x")), "general-investment cost"),
        InlineFormula("C2=c2-x", math(c_big2, mo("="), c2, mo("-"), mi("x")), "general-investment cost"),
        InlineFormula("C1=c1", math(c_big1, mo("="), c1), "dedicated-investment cost"),
        InlineFormula("C2=c2-h", math(c_big2, mo("="), c2, mo("-"), mi("h")), "dedicated-investment cost"),
        InlineFormula("(C1,C2)", math(paren(c_big1, mo(","), c_big2)), "cost vector"),
        InlineFormula("F_D(h)", math(fd, paren(mi("h"))), "dedicated objective"),
        InlineFormula("F_G(x)", math(fg, paren(mi("x"))), "general objective"),
        InlineFormula("w1*", math(star(sub("w", 1))), "optimal wholesale price"),
        InlineFormula("w2*", math(star(sub("w", 2))), "optimal wholesale price"),
        InlineFormula("p1*", math(star(sub("p", 1))), "optimal retail price"),
        InlineFormula("p2*", math(star(sub("p", 2))), "optimal retail price"),
        InlineFormula("h*", math(star(mi("h"))), "optimal dedicated investment"),
        InlineFormula("x*", math(star(mi("x"))), "optimal general investment"),
        InlineFormula("H_D", math(hd), "dedicated feasible set"),
        InlineFormula("X_G", math(xg), "general feasible set"),
        InlineFormula("V_D", math(vd), "dedicated value"),
        InlineFormula("V_G", math(vg), "general value"),
        InlineFormula("M1", math(sub("M", 1)), "incumbent manufacturer"),
        InlineFormula("M2", math(sub("M", 2)), "entrant manufacturer"),
        InlineFormula("q1", math(sub("q", 1)), "quality"),
        InlineFormula("q2", math(sub("q", 2)), "quality"),
        InlineFormula("c1", math(c1), "supplier cost"),
        InlineFormula("c2", math(c2), "supplier cost"),
        InlineFormula("w1", math(sub("w", 1)), "wholesale price"),
        InlineFormula("w2", math(sub("w", 2)), "wholesale price"),
        InlineFormula("p1", math(sub("p", 1)), "retail price"),
        InlineFormula("p2", math(sub("p", 2)), "retail price"),
        InlineFormula("θ", math(mi("θ")), "consumer type"),
    ]
    return sorted(targets, key=lambda item: len(item.target), reverse=True)


def _count_occurrences(text: str, target: str) -> int:
    count = 0
    start = 0
    while True:
        found = text.find(target, start)
        if found < 0:
            return count
        count += 1
        start = found + len(target)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", required=True)
    parser.add_argument("--inline-file", required=True)
    parser.add_argument("--manifest-file", required=True)
    parser.add_argument("--include-missing", action="store_true")
    args = parser.parse_args()

    source = Path(args.source)
    doc = docx.Document(str(source))
    body_text = "\n".join(paragraph.text for paragraph in doc.paragraphs)

    rows: list[str] = []
    manifest_items: list[dict] = []
    for item in _targets():
        occurrences = _count_occurrences(body_text, item.target)
        if occurrences == 0 and not args.include_missing:
            continue
        encoded = base64.b64encode(item.mathml.encode("utf-8")).decode("ascii")
        rows.append(f"{item.target}\tMathML\t{encoded}")
        manifest_items.append(
            {
                "target": item.target,
                "occurrencesInSourceText": occurrences,
                "note": item.note,
                "mathmlPreview": item.mathml,
            }
        )

    inline_path = Path(args.inline_file)
    manifest_path = Path(args.manifest_file)
    inline_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    inline_path.write_text("\n".join(rows) + ("\n" if rows else ""), encoding="utf-8")
    manifest_path.write_text(
        json.dumps(
            {
                "source": str(source.resolve()),
                "targetCount": len(manifest_items),
                "sourceOccurrenceTotalBeforeOrderingOverlap": sum(item["occurrencesInSourceText"] for item in manifest_items),
                "items": manifest_items,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    print(json.dumps({"ok": True, "targetCount": len(manifest_items), "inlineFile": str(inline_path)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
