from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / 'assets'
ASSETS.mkdir(exist_ok=True)
SIZE = 512
img = Image.new('RGBA', (SIZE, SIZE), (0, 0, 0, 0))
draw = ImageDraw.Draw(img)
# Subtle vertical copper gradient inside a rounded square.
mask = Image.new('L', (SIZE, SIZE), 0)
ImageDraw.Draw(mask).rounded_rectangle((0, 0, SIZE - 1, SIZE - 1), radius=108, fill=255)
grad = Image.new('RGBA', (SIZE, SIZE))
top = (205, 128, 74)
bottom = (128, 62, 31)
for y in range(SIZE):
    t = y / (SIZE - 1)
    color = tuple(round(top[i] + (bottom[i] - top[i]) * t) for i in range(3)) + (255,)
    ImageDraw.Draw(grad).rectangle((0, y, SIZE, y + 1), fill=color)
img.paste(grad, (0, 0), mask)
draw = ImageDraw.Draw(img)
draw.rounded_rectangle((20, 20, SIZE - 21, SIZE - 21), radius=92, outline=(255, 246, 232, 150), width=6)
font_path = r'C:\Windows\Fonts\msyhbd.ttc'
font = ImageFont.truetype(font_path, 310, index=0)
text = '红'
bbox = draw.textbbox((0, 0), text, font=font)
w, h = bbox[2] - bbox[0], bbox[3] - bbox[1]
x = (SIZE - w) / 2 - bbox[0]
y = (SIZE - h) / 2 - bbox[1] - 4
draw.text((x + 4, y + 7), text, font=font, fill=(80, 39, 18, 95))
draw.text((x, y), text, font=font, fill=(255, 250, 241, 255))
icon_path = ASSETS / 'app.ico'
img.save(icon_path, format='ICO', sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
print('icon written', icon_path, icon_path.stat().st_size, 'bytes')