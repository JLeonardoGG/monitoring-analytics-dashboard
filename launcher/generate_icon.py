from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parent
ICONSET = ROOT / "icon_work" / "AppIcon.iconset"
ICONSET.mkdir(parents=True, exist_ok=True)


def font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/System/Library/Fonts/Supplemental/Helvetica.ttc",
        "/System/Library/Fonts/SFNS.ttf",
    ]
    for path in candidates:
        try:
            return ImageFont.truetype(path, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def rounded_rectangle(draw: ImageDraw.ImageDraw, box, radius, fill):
    draw.rounded_rectangle(box, radius=radius, fill=fill)


def make_icon(size: int) -> Image.Image:
    scale = size / 1024
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    rounded_rectangle(draw, (0, 0, size, size), int(180 * scale), (17, 24, 39, 255))
    rounded_rectangle(draw, (int(108 * scale), int(130 * scale), int(916 * scale), int(894 * scale)), int(92 * scale), (32, 38, 56, 255))
    rounded_rectangle(draw, (int(156 * scale), int(188 * scale), int(868 * scale), int(328 * scale)), int(52 * scale), (49, 167, 184, 255))

    # KPI cards
    cards = [
        (156, 388, 356, 560, (255, 255, 255, 255), (49, 167, 184, 255)),
        (412, 388, 612, 560, (255, 255, 255, 255), (90, 182, 107, 255)),
        (668, 388, 868, 560, (255, 255, 255, 255), (232, 80, 114, 255)),
    ]
    for x1, y1, x2, y2, fill, accent in cards:
        rounded_rectangle(draw, tuple(int(v * scale) for v in (x1, y1, x2, y2)), int(34 * scale), fill)
        rounded_rectangle(draw, tuple(int(v * scale) for v in (x1, y1, x2, y1 + 26)), int(18 * scale), accent)

    # Main chart bars
    bar_color = (28, 110, 140, 255)
    for idx, width in enumerate([580, 500, 430, 355, 275]):
        y = int((635 + idx * 42) * scale)
        x = int(202 * scale)
        rounded_rectangle(draw, (x, y, x + int(width * scale), y + int(24 * scale)), int(10 * scale), bar_color)

    # Donut accent
    center = (int(750 * scale), int(724 * scale))
    radius = int(82 * scale)
    draw.ellipse((center[0] - radius, center[1] - radius, center[0] + radius, center[1] + radius), fill=(232, 80, 114, 255))
    inner = int(48 * scale)
    draw.ellipse((center[0] - inner, center[1] - inner, center[0] + inner, center[1] + inner), fill=(32, 38, 56, 255))

    title_font = font(int(128 * scale))
    text = "M"
    bbox = draw.textbbox((0, 0), text, font=title_font)
    draw.text(
        ((size - (bbox[2] - bbox[0])) / 2, int(205 * scale) - (bbox[3] - bbox[1]) / 2),
        text,
        font=title_font,
        fill=(255, 255, 255, 255),
    )
    return img


sizes = [
    ("icon_16x16.png", 16),
    ("icon_16x16@2x.png", 32),
    ("icon_32x32.png", 32),
    ("icon_32x32@2x.png", 64),
    ("icon_128x128.png", 128),
    ("icon_128x128@2x.png", 256),
    ("icon_256x256.png", 256),
    ("icon_256x256@2x.png", 512),
    ("icon_512x512.png", 512),
    ("icon_512x512@2x.png", 1024),
]

for name, size in sizes:
    make_icon(size).save(ICONSET / name)
