"""Generate the add-in icon PNGs (development-time helper; Pillow is not a runtime dependency)."""
from pathlib import Path

from PIL import Image, ImageDraw

OUT = Path(__file__).resolve().parent.parent / "src" / "officediff" / "addin" / "assets"
SIZES = (16, 32, 64, 80)


def make_icon(size: int) -> Image.Image:
    scale = 8
    S = size * scale
    c1, c2 = (9, 105, 218), (26, 127, 55)  # same gradient as the report logo
    grad = Image.new("RGB", (S, S))
    px = grad.load()
    denom = 2.0 * (S - 1)
    for y in range(S):
        for x in range(S):
            t = (x + y) / denom
            px[x, y] = (
                round(c1[0] + (c2[0] - c1[0]) * t),
                round(c1[1] + (c2[1] - c1[1]) * t),
                round(c1[2] + (c2[2] - c1[2]) * t),
            )
    mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, S - 1, S - 1], radius=round(S * 0.22), fill=255)
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    img.paste(grad, (0, 0), mask)
    d = ImageDraw.Draw(img)
    white = (255, 255, 255, 255)
    hs, hh, hw = 0.050 * S, 0.135 * S, 0.19 * S

    # top arrow: pointing right
    y1 = 0.385 * S
    d.rounded_rectangle([0.20 * S, y1 - hs, 0.68 * S, y1 + hs], radius=hs, fill=white)
    d.polygon([(0.62 * S, y1 - hh), (0.62 * S + hw, y1), (0.62 * S, y1 + hh)], fill=white)

    # bottom arrow: pointing left
    y2 = 0.615 * S
    d.rounded_rectangle([0.32 * S, y2 - hs, 0.80 * S, y2 + hs], radius=hs, fill=white)
    d.polygon([(0.38 * S, y2 - hh), (0.38 * S - hw, y2), (0.38 * S, y2 + hh)], fill=white)

    return img.resize((size, size), Image.LANCZOS)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    for size in SIZES:
        path = OUT / f"icon-{size}.png"
        make_icon(size).save(path, optimize=True)
        print(f"wrote {path} ({path.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
