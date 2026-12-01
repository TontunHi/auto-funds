"""Render the app icon (assets/app.ico + web_ui/favicon.png). Re-run after changing the design."""
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent.parent
TEAL = (15, 118, 110, 255)      # --accent in web_ui/app.css
TEAL_DARK = (13, 101, 94, 255)  # --accent-hover
WHITE = (255, 255, 255, 255)
SS = 8  # supersampling factor for smooth edges


def render(size: int) -> Image.Image:
    S = size * SS
    u = S / 100  # design on a 100x100 grid
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    # Background tile
    d.rounded_rectangle((2 * u, 2 * u, 98 * u, 98 * u), radius=22 * u, fill=TEAL)

    if size <= 24:
        # Tiny sizes: only a bold check so it stays readable in the taskbar/tab
        d.line([(24 * u, 52 * u), (42 * u, 70 * u), (77 * u, 32 * u)], fill=WHITE, width=int(13 * u), joint="curve")
        for x, y in ((24, 52), (42, 70), (77, 32)):
            r = 6.5 * u
            d.ellipse((x * u - r, y * u - r, x * u + r, y * u + r), fill=WHITE)
    else:
        # Clipboard sheet
        d.rounded_rectangle((24 * u, 20 * u, 76 * u, 84 * u), radius=8 * u, fill=WHITE)
        # Clip
        d.rounded_rectangle((38 * u, 13 * u, 62 * u, 27 * u), radius=5 * u, fill=TEAL_DARK)
        d.rounded_rectangle((42 * u, 17 * u, 58 * u, 23 * u), radius=3 * u, fill=WHITE)
        # Medical cross (top-left of sheet)
        cx, cy, a, b = 37 * u, 40 * u, 7 * u, 2.6 * u
        d.rectangle((cx - a, cy - b, cx + a, cy + b), fill=TEAL)
        d.rectangle((cx - b, cy - a, cx + b, cy + a), fill=TEAL)
        # Data lines
        for y in (37, 44):
            d.rounded_rectangle((50 * u, (y - 1.8) * u, 67 * u, (y + 1.8) * u), radius=1.8 * u, fill=(152, 196, 193, 255))
        # Check mark
        pts = [(35 * u, 64 * u), (45 * u, 73 * u), (66 * u, 53 * u)]
        w = 7 * u
        d.line(pts, fill=TEAL, width=int(w), joint="curve")
        for x, y in pts:
            d.ellipse((x - w / 2, y - w / 2, x + w / 2, y + w / 2), fill=TEAL)

    return img.resize((size, size), Image.LANCZOS)


def main() -> None:
    sizes = [256, 128, 64, 48, 32, 24, 16]
    frames = [render(s) for s in sizes]
    (ROOT / "assets").mkdir(exist_ok=True)
    frames[0].save(ROOT / "assets" / "app.ico", format="ICO", sizes=[(s, s) for s in sizes], append_images=frames[1:])
    render(512).save(ROOT / "assets" / "app.png")
    render(64).save(ROOT / "web_ui" / "favicon.png")
    print("wrote assets/app.ico, assets/app.png, web_ui/favicon.png")


if __name__ == "__main__":
    main()
