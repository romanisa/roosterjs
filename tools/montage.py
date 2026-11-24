# Side-by-side source|output montage per fixture, scaled down, for quick visual grading.
import sys, os
from PIL import Image, ImageDraw
shots = sys.argv[1]; out = sys.argv[2]; ids = sys.argv[3:]
os.makedirs(out, exist_ok=True)
for i in ids:
    a = Image.open(f'{shots}/{i}-src.png').convert('RGB'); b = Image.open(f'{shots}/{i}-out.png').convert('RGB')
    h = min(max(a.height, b.height), 1100)
    W = a.width + b.width + 10
    m = Image.new('RGB', (W, h + 20), 'white'); m.paste(a.crop((0, 0, a.width, min(a.height, h))), (0, 20)); m.paste(b.crop((0, 0, b.width, min(b.height, h))), (a.width + 10, 20))
    d = ImageDraw.Draw(m); d.text((4, 4), f'{i} SOURCE (Word HTML)', fill='red'); d.text((a.width + 14, 4), f'{i} AFTER PASTE (RoosterJS)', fill='red'); d.line([(a.width + 5, 0), (a.width + 5, h + 20)], fill='red', width=2)
    m.thumbnail((1500, 1500)); m.save(f'{out}/{i}.png')
print('ok')
