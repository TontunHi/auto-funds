"""Render the KTB AutoFunds program icon (assets/app.ico, assets/app.png, web_ui/favicon.png).

Re-run this script after editing the design:
    python tools/make_icon.py
"""

from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageFilter

ROOT = Path(__file__).resolve().parent.parent


def _lerp_color(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> tuple[int, int, int, int]:
    t = max(0.0, min(1.0, t))
    return (
        int(round(c1[0] + (c2[0] - c1[0]) * t)),
        int(round(c1[1] + (c2[1] - c1[1]) * t)),
        int(round(c1[2] + (c2[2] - c1[2]) * t)),
        255,
    )


def _diagonal_gradient(
    size: int,
    top_left: tuple[int, int, int],
    mid: tuple[int, int, int],
    bottom_right: tuple[int, int, int],
) -> Image.Image:
    """Create a smooth 3-stop diagonal linear gradient RGBA image."""
    # Draw onto a 256x256 ramp then upscale smoothly for fast, artifact-free gradients.
    ramp_n = 256
    ramp = Image.new("RGBA", (ramp_n, ramp_n))
    px = ramp.load()
    denom = 2 * (ramp_n - 1)
    for y in range(ramp_n):
        for x in range(ramp_n):
            t = (x + y) / denom
            if t < 0.5:
                px[x, y] = _lerp_color(top_left, mid, t * 2.0)
            else:
                px[x, y] = _lerp_color(mid, bottom_right, (t - 0.5) * 2.0)
    return ramp.resize((size, size), Image.BICUBIC)


def _rounded_mask(size: int, box: tuple[float, float, float, float], radius: float) -> Image.Image:
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle(box, radius=radius, fill=255)
    return mask


def _draw_thick_polyline(
    draw: ImageDraw.ImageDraw,
    pts: list[tuple[float, float]],
    width: float,
    fill: tuple[int, int, int, int],
) -> None:
    draw.line(pts, fill=fill, width=int(round(width)), joint="curve")
    r = width / 2.0
    for x, y in pts:
        draw.ellipse((x - r, y - r, x + r, y + r), fill=fill)


def _add_drop_shadow(
    canvas: Image.Image,
    shape_fn,
    blur: float,
    offset: tuple[float, float],
    color: tuple[int, int, int, int],
) -> None:
    shadow = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    shape_fn(sd, offset, color)
    shadow = shadow.filter(ImageFilter.GaussianBlur(radius=blur))
    canvas.alpha_composite(shadow)


def render(size: int) -> Image.Image:
    """Render the icon at the target pixel size using supersampling."""
    ss = 8 if size <= 64 else (4 if size <= 128 else 2)
    S = max(512, size * ss)
    u = S / 100.0

    canvas = Image.new("RGBA", (S, S), (0, 0, 0, 0))

    # 1. Base squircle tile with rich medical-teal gradient
    tile_box = (3.5 * u, 3.5 * u, 96.5 * u, 96.5 * u)
    tile_r = 22.0 * u
    tile_mask = _rounded_mask(S, tile_box, tile_r)
    bg_grad = _diagonal_gradient(S, (20, 184, 166), (15, 118, 110), (7, 74, 70))

    # Subtle radial glow in top-left corner inside the tile
    glow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    gd = ImageDraw.Draw(glow)
    gd.ellipse((-12 * u, -16 * u, 72 * u, 68 * u), fill=(94, 234, 212, 65))
    glow = glow.filter(ImageFilter.GaussianBlur(radius=14 * u))
    bg_grad.alpha_composite(glow)

    # Subtle top sheen highlight (clean modern glass feel, no double-bevel gap)
    sheen = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    sd = ImageDraw.Draw(sheen)
    sd.ellipse((-10 * u, -24 * u, 110 * u, 42 * u), fill=(255, 255, 255, 26))
    bg_grad.alpha_composite(sheen)

    # Crisp 1px-equivalent edge highlight right along the tile boundary
    rim = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    rd = ImageDraw.Draw(rim)
    rd.rounded_rectangle(
        tile_box,
        radius=tile_r,
        outline=(255, 255, 255, 52),
        width=max(2, int(round(1.0 * u))),
    )
    bg_grad.alpha_composite(rim)

    tile_layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    tile_layer.paste(bg_grad, (0, 0), tile_mask)
    canvas.alpha_composite(tile_layer)

    if size <= 24:
        # Simplified high-contrast layout for 16px / 24px taskbar & browser tabs
        d = ImageDraw.Draw(canvas)
        cx, cy = 43 * u, 45 * u
        arm, thick = 18 * u, 6.4 * u
        d.rounded_rectangle((cx - arm, cy - thick, cx + arm, cy + thick), radius=3 * u, fill=(255, 255, 255, 245))
        d.rounded_rectangle((cx - thick, cy - arm, cx + thick, cy + arm), radius=3 * u, fill=(255, 255, 255, 245))

        bx, by, br = 69 * u, 69 * u, 21 * u
        halo = 3.6 * u
        d.ellipse((bx - br - halo, by - br - halo, bx + br + halo, by + br + halo), fill=(255, 255, 255, 255))
        d.ellipse((bx - br, by - br, bx + br, by + br), fill=(22, 163, 74, 255))
        _draw_thick_polyline(
            d,
            [(58 * u, 69.5 * u), (66 * u, 77.5 * u), (80 * u, 61.5 * u)],
            width=7.0 * u,
            fill=(255, 255, 255, 255),
        )
        return canvas.resize((size, size), Image.LANCZOS)

    # 2. Floating Claim Sheet / Document Card
    card_box = (19.0 * u, 19.0 * u, 73.5 * u, 82.0 * u)
    card_r = 9.5 * u

    def draw_card_shape(draw_obj: ImageDraw.ImageDraw, off: tuple[float, float], fill_col: tuple[int, int, int, int]):
        ox, oy = off
        draw_obj.rounded_rectangle(
            (card_box[0] + ox, card_box[1] + oy, card_box[2] + ox, card_box[3] + oy),
            radius=card_r,
            fill=fill_col,
        )

    _add_drop_shadow(canvas, draw_card_shape, blur=4.2 * u, offset=(0.0, 3.2 * u), color=(3, 40, 38, 115))

    # Card surface (soft cool-white vertical gradient)
    card_grad = _diagonal_gradient(S, (255, 255, 255), (249, 252, 252), (238, 246, 246))
    card_mask = _rounded_mask(S, card_box, card_r)
    card_layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    card_layer.paste(card_grad, (0, 0), card_mask)
    canvas.alpha_composite(card_layer)

    d = ImageDraw.Draw(canvas)

    # Sleek top clipboard clasp / binder bar
    clip_outer = (35.25 * u, 13.0 * u, 57.25 * u, 23.8 * u)
    _add_drop_shadow(
        canvas,
        lambda sd, off, col: sd.rounded_rectangle(
            (clip_outer[0] + off[0], clip_outer[1] + off[1], clip_outer[2] + off[0], clip_outer[3] + off[1]),
            radius=4.5 * u,
            fill=col,
        ),
        blur=1.6 * u,
        offset=(0.0, 1.4 * u),
        color=(3, 40, 38, 70),
    )
    d = ImageDraw.Draw(canvas)
    d.rounded_rectangle(clip_outer, radius=4.5 * u, fill=(13, 94, 88, 255))
    d.rounded_rectangle((40.25 * u, 16.4 * u, 52.25 * u, 20.4 * u), radius=2.0 * u, fill=(230, 244, 242, 255))

    # 3. Card Contents: Medical Cross Badge + Structured Claim Rows
    if size <= 48:
        # Bolder cross & 2 clean bars for 32px / 48px Explorer icons
        cx, cy = 36.5 * u, 39.5 * u
        arm, thick = 8.2 * u, 3.1 * u
        d.rounded_rectangle((cx - arm, cy - thick, cx + arm, cy + thick), radius=1.3 * u, fill=(15, 118, 110, 255))
        d.rounded_rectangle((cx - thick, cy - arm, cx + thick, cy + arm), radius=1.3 * u, fill=(15, 118, 110, 255))

        d.rounded_rectangle((49.5 * u, 33.5 * u, 66.5 * u, 38.5 * u), radius=2.5 * u, fill=(15, 118, 110, 225))
        d.rounded_rectangle((49.5 * u, 42.5 * u, 63.0 * u, 46.8 * u), radius=2.1 * u, fill=(138, 196, 191, 255))
        d.rounded_rectangle((27.5 * u, 56.5 * u, 56.5 * u, 61.5 * u), radius=2.5 * u, fill=(148, 203, 198, 255))
        d.rounded_rectangle((27.5 * u, 66.5 * u, 51.0 * u, 71.5 * u), radius=2.5 * u, fill=(176, 216, 213, 255))
    else:
        badge_box = (25.5 * u, 29.5 * u, 42.0 * u, 46.0 * u)
        d.rounded_rectangle(badge_box, radius=4.5 * u, fill=(224, 244, 241, 255))
        cx, cy = 33.75 * u, 37.75 * u
        arm, thick = 4.9 * u, 1.85 * u
        d.rounded_rectangle((cx - arm, cy - thick, cx + arm, cy + thick), radius=0.9 * u, fill=(15, 118, 110, 255))
        d.rounded_rectangle((cx - thick, cy - arm, cx + thick, cy + arm), radius=0.9 * u, fill=(15, 118, 110, 255))

        d.rounded_rectangle((46.5 * u, 32.0 * u, 66.5 * u, 36.2 * u), radius=2.1 * u, fill=(15, 118, 110, 220))
        d.rounded_rectangle((46.5 * u, 39.5 * u, 61.5 * u, 43.0 * u), radius=1.75 * u, fill=(138, 196, 191, 255))
        d.rounded_rectangle((25.5 * u, 50.5 * u, 67.0 * u, 51.6 * u), radius=0.55 * u, fill=(226, 236, 236, 255))

        row_specs = [
            (56.0, 65.0, (15, 118, 110, 210), (148, 203, 198, 255)),
            (63.8, 60.0, (15, 118, 110, 175), (176, 216, 213, 255)),
            (71.6, 54.5, (22, 163, 74, 200), (195, 224, 221, 255)),
        ]
        for ry, end_x, dot_col, bar_col in row_specs:
            dot_r = 2.1 * u
            dx, dy = 27.8 * u, ry * u
            d.ellipse((dx - dot_r, dy - dot_r, dx + dot_r, dy + dot_r), fill=dot_col)
            d.rounded_rectangle((32.5 * u, (ry - 1.9) * u, end_x * u, (ry + 1.9) * u), radius=1.9 * u, fill=bar_col)

    # 4. Hero Verified Automation Seal (bottom-right)
    bx, by, br = 68.5 * u, 69.5 * u, 17.6 * u
    halo_r = br + 3.2 * u

    _add_drop_shadow(
        canvas,
        lambda sd, off, col: sd.ellipse(
            (bx - halo_r + off[0], by - halo_r + off[1], bx + halo_r + off[0], by + halo_r + off[1]),
            fill=col,
        ),
        blur=3.6 * u,
        offset=(0.0, 2.4 * u),
        color=(3, 40, 38, 125),
    )

    d = ImageDraw.Draw(canvas)
    # Crisp white halo ring
    d.ellipse((bx - halo_r, by - halo_r, bx + halo_r, by + halo_r), fill=(255, 255, 255, 255))

    # Emerald gradient inside the seal
    seal_grad = _diagonal_gradient(S, (52, 211, 153), (22, 163, 74), (21, 128, 61))
    seal_mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(seal_mask).ellipse((bx - br, by - br, bx + br, by + br), fill=255)
    seal_layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    seal_layer.paste(seal_grad, (0, 0), seal_mask)
    canvas.alpha_composite(seal_layer)

    d = ImageDraw.Draw(canvas)
    # Crisp bold checkmark inside the seal
    _draw_thick_polyline(
        d,
        [(59.8 * u, 70.0 * u), (66.0 * u, 76.2 * u), (77.4 * u, 63.0 * u)],
        width=5.1 * u,
        fill=(255, 255, 255, 255),
    )

    return canvas.resize((size, size), Image.LANCZOS)


def main() -> None:
    sizes = [256, 128, 64, 48, 32, 24, 16]
    frames = [render(s) for s in sizes]
    (ROOT / "assets").mkdir(exist_ok=True)
    frames[0].save(
        ROOT / "assets" / "app.ico",
        format="ICO",
        bitmap_format="bmp",
        sizes=[(s, s) for s in sizes],
        append_images=frames[1:],
    )
    render(512).save(ROOT / "assets" / "app.png")
    render(64).save(ROOT / "web_ui" / "favicon.png")
    print("wrote assets/app.ico, assets/app.png, web_ui/favicon.png")


if __name__ == "__main__":
    main()
