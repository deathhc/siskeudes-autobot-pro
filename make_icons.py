"""Generate crisp multi-resolution Windows .ico icons for Siskeudes AutoBot Pro & Admin Keygen."""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ASSETS_DIR = Path(__file__).parent / "assets"
ASSETS_DIR.mkdir(parents=True, exist_ok=True)


def _load_bold_font(size: int):
    for candidate in (
        r"C:\Windows\Fonts\segoeuib.ttf",
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\calibrib.ttf",
    ):
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def build_app_icon(out_path: Path) -> None:
    """Modern emerald-to-indigo rounded tile with crisp 'S' + golden automation bolt."""
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Soft gradient background inside rounded rectangle
    grad = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    gpx = grad.load()
    for y in range(size):
        t = y / (size - 1)
        r = int(15 * (1 - t) + 14 * t)
        g = int(118 * (1 - t) + 56 * t)
        b = int(110 * (1 - t) + 122 * t)
        for x in range(size):
            gpx[x, y] = (r, g, b, 255)

    mask = Image.new("L", (size, size), 0)
    mdraw = ImageDraw.Draw(mask)
    mdraw.rounded_rectangle((12, 12, size - 12, size - 12), radius=54, fill=255)
    img.paste(grad, (0, 0), mask)

    # Subtle inner border highlight
    draw.rounded_rectangle((16, 16, size - 16, size - 16), radius=50, outline=(255, 255, 255, 55), width=4)

    # Bold centered 'S'
    font = _load_bold_font(154)
    bbox = draw.textbbox((0, 0), "S", font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    tx = (size - tw) // 2 - bbox[0] - 8
    ty = (size - th) // 2 - bbox[1] - 4
    draw.text((tx + 4, ty + 6), "S", font=font, fill=(0, 0, 0, 70))
    draw.text((tx, ty), "S", font=font, fill=(255, 255, 255, 255))

    # Golden lightning bolt badge on bottom-right (represents fast automation)
    draw.ellipse((158, 152, 234, 228), fill=(245, 158, 11, 255), outline=(255, 255, 255, 230), width=5)
    bolt = [(201, 166), (180, 194), (195, 194), (188, 216), (213, 187), (198, 187)]
    draw.polygon(bolt, fill=(255, 255, 255, 255))

    img.save(out_path, format="ICO", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])


def build_keygen_icon(out_path: Path) -> None:
    """Royal dark-navy & gold rounded tile with a crisp key glyph (Admin Keygen)."""
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    draw.rounded_rectangle((12, 12, size - 12, size - 12), radius=54, fill=(15, 23, 42, 255), outline=(245, 158, 11, 255), width=8)

    # Golden key graphic
    gold = (250, 204, 21, 255)
    # Key head ring
    draw.ellipse((54, 72, 138, 156), outline=gold, width=18)
    # Key shaft
    draw.rounded_rectangle((128, 105, 210, 125), radius=8, fill=gold)
    # Key teeth
    draw.rounded_rectangle((168, 122, 184, 154), radius=4, fill=gold)
    draw.rounded_rectangle((192, 122, 208, 146), radius=4, fill=gold)

    # Small 'ADMIN' bar at bottom
    font = _load_bold_font(34)
    bbox = draw.textbbox((0, 0), "ADMIN", font=font)
    tw = bbox[2] - bbox[0]
    draw.text(((size - tw) // 2 - bbox[0], 182), "ADMIN", font=font, fill=(248, 250, 252, 235))

    img.save(out_path, format="ICO", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])


if __name__ == "__main__":
    build_app_icon(ASSETS_DIR / "app_icon.ico")
    build_keygen_icon(ASSETS_DIR / "keygen_icon.ico")
    print("Icons generated in:", ASSETS_DIR)
