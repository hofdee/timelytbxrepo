# Generates the home-screen icons in web/icons/.  Run:  python3 pwa-src/make-icons.py
# One colour + short label per app so staff can tell them apart on a phone.
from PIL import Image, ImageDraw, ImageFont
import os
OUT = os.path.join(os.path.dirname(__file__), '..', 'web', 'icons')
APPS = {'form': ('#1a73e8', 'FORM'), 'dash': ('#1a3c5e', 'DASH'), 'finance': ('#1e8e3e', 'FIN'), 'hr': ('#8e44ad', 'HR')}
BOLD = '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
def make(size, colour, label, maskable=False, rounded=True):
    S = size * 4
    img = Image.new('RGBA', (S, S), colour)
    d = ImageDraw.Draw(img)
    safe = 0.62 if maskable else 0.78           # maskable icons keep content inside the central 80%
    big = ImageFont.truetype(BOLD, int(S * 0.30 * safe / 0.78))
    small = ImageFont.truetype(BOLD, int(S * 0.115 * safe / 0.78))
    def centred(text, font, cy):
        w = d.textlength(text, font=font)
        d.text(((S - w) / 2, cy), text, font=font, fill='white', anchor='ls')
    cy = S * 0.5
    centred('TTW', big, cy + S * 0.02)
    d.rounded_rectangle([S * 0.30, cy + S * 0.07, S * 0.70, cy + S * 0.085], radius=S * 0.01, fill=(255, 255, 255, 200))
    centred(label, small, cy + S * 0.22 * safe / 0.78)
    img = img.resize((size, size), Image.LANCZOS)
    if rounded and not maskable:                 # round the corners of the plain icons only
        m = Image.new('L', (size, size), 0)
        ImageDraw.Draw(m).rounded_rectangle([0, 0, size - 1, size - 1], radius=int(size * 0.22), fill=255)
        out = Image.new('RGBA', (size, size), (0, 0, 0, 0)); out.paste(img, (0, 0), m); img = out
    return img
os.makedirs(OUT, exist_ok=True)
for k, (c, l) in APPS.items():
    make(192, c, l).save(f'{OUT}/{k}-192.png')
    make(512, c, l).save(f'{OUT}/{k}-512.png')
    make(512, c, l, maskable=True).save(f'{OUT}/{k}-maskable-512.png')
    make(180, c, l, rounded=False).convert('RGB').save(f'{OUT}/{k}-apple-180.png')   # iOS rounds it itself
print('icons written to', os.path.abspath(OUT))
