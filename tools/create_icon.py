from PIL import Image, ImageDraw, ImageFont
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "icon.png"
ICO = Path(__file__).resolve().parent.parent / "icon.ico"

# Create base image
size = 512
img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
d = ImageDraw.Draw(img)

# Background: radial gradient
for i in range(size // 2):
    color = (30, 120 + int(i * 0.2), 220 - int(i * 0.15), 255)
    d.ellipse([i, i, size - i - 1, size - i - 1], fill=color)

# Draw magnifying-glass-ish circle
circle_radius = int(size * 0.28)
cx = size // 2 - 20
cy = size // 2 - 20
d.ellipse([cx - circle_radius, cy - circle_radius, cx + circle_radius, cy + circle_radius], outline=(255, 255, 255, 255), width=18)

# Draw handle
handle_start = (cx + int(circle_radius * 0.6), cy + int(circle_radius * 0.6))
handle_end = (size - 80, size - 80)
d.line([handle_start, handle_end], fill=(255, 255, 255, 255), width=34)

# Draw letters DF in center
try:
    font = ImageFont.truetype("arial.ttf", size // 6)
except Exception:
    font = ImageFont.load_default()

text = "DF"
bbox = d.textbbox((0, 0), text, font=font)
w = bbox[2] - bbox[0]
h = bbox[3] - bbox[1]
d.text((cx - w // 2, cy - h // 2), text, font=font, fill=(255, 255, 255, 255))

OUT.parent.mkdir(parents=True, exist_ok=True)
img.save(OUT, format="PNG")

# Generate ICO with multiple sizes
sizes = [(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)]
icons = [img.resize(s, Image.LANCZOS) for s in sizes]
icons[0].save(ICO, format="ICO", sizes=sizes)

print(f"Icon generated: {OUT} and {ICO}")
