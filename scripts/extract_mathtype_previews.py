from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


def _natural_key(value: str) -> list[object]:
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", value)]


def _render_wmf(wmf_path: Path, png_path: Path, scale: int) -> tuple[int, int]:
    with Image.open(wmf_path) as image:
        rgb = image.convert("RGB")
        width, height = rgb.size
        rgb = rgb.resize((max(1, width * scale), max(1, height * scale)), Image.Resampling.LANCZOS)
        canvas = Image.new("RGB", rgb.size, "white")
        canvas.paste(rgb, (0, 0))
        canvas.save(png_path)
        return canvas.size


def _build_montage(png_paths: list[Path], output: Path, columns: int) -> None:
    font = ImageFont.load_default()
    thumbs: list[tuple[Path, Image.Image]] = []
    max_width = 0
    max_height = 0
    for path in png_paths:
        image = Image.open(path).convert("RGB")
        thumbs.append((path, image))
        max_width = max(max_width, image.width)
        max_height = max(max_height, image.height)

    label_height = 18
    padding = 14
    cell_width = max_width + padding * 2
    cell_height = max_height + label_height + padding * 2
    rows = (len(thumbs) + columns - 1) // columns
    montage = Image.new("RGB", (columns * cell_width, max(1, rows) * cell_height), "white")
    draw = ImageDraw.Draw(montage)

    for index, (path, image) in enumerate(thumbs):
        row = index // columns
        col = index % columns
        x0 = col * cell_width
        y0 = row * cell_height
        draw.rectangle([x0, y0, x0 + cell_width - 1, y0 + cell_height - 1], outline=(220, 220, 220))
        draw.text((x0 + padding, y0 + padding), path.stem, fill=(70, 70, 70), font=font)
        x = x0 + padding
        y = y0 + padding + label_height
        montage.paste(image, (x, y))
        image.close()

    montage.save(output)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--docx", required=True)
    parser.add_argument("--out-dir", required=True)
    parser.add_argument("--scale", type=int, default=3)
    parser.add_argument("--columns", type=int, default=3)
    args = parser.parse_args()

    docx_path = Path(args.docx)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    wmf_entries: list[str] = []
    with zipfile.ZipFile(docx_path) as archive:
        wmf_entries = sorted(
            [name for name in archive.namelist() if name.startswith("word/media/") and name.lower().endswith(".wmf")],
            key=_natural_key,
        )
        for index, name in enumerate(wmf_entries, start=1):
            target = out_dir / f"formula_{index:03d}.wmf"
            target.write_bytes(archive.read(name))

    png_paths: list[Path] = []
    sizes: list[dict] = []
    for wmf_path in sorted(out_dir.glob("formula_*.wmf"), key=lambda path: _natural_key(path.name)):
        png_path = wmf_path.with_suffix(".png")
        width, height = _render_wmf(wmf_path, png_path, args.scale)
        png_paths.append(png_path)
        sizes.append({"name": png_path.name, "width": width, "height": height})

    montage = out_dir / "montage.png"
    _build_montage(png_paths, montage, args.columns)
    manifest = {
        "docx": str(docx_path.resolve()),
        "outDir": str(out_dir.resolve()),
        "wmfCount": len(wmf_entries),
        "pngCount": len(png_paths),
        "montage": str(montage.resolve()),
        "scale": args.scale,
        "columns": args.columns,
        "sizes": sizes,
    }
    (out_dir / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"ok": True, "wmfCount": len(wmf_entries), "pngCount": len(png_paths), "montage": str(montage)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
