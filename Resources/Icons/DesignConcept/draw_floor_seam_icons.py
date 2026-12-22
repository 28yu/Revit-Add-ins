# 床の一斉結合・床の境目消し（FloorSeam）のアイコンを描くスクリプト
# 使い方: python3 draw_floor_seam_icons.py <出力フォルダ>
# 96px は 288DPI（pHYs）で保存する（無いと WPF でリボンからはみ出す。Docs/DEVLOG.md 参照）
import sys, os
from PIL import Image, ImageDraw
OUT = sys.argv[1]; os.makedirs(OUT, exist_ok=True)
S = 24
def p(v): return round(v * S)
def new():
    im = Image.new('RGBA', (32 * S, 32 * S), (0, 0, 0, 0)); return im, ImageDraw.Draw(im)
def poly(d, pts, fill): d.polygon([(p(x), p(y)) for x, y in pts], fill=fill)
def line(d, pts, c, w): d.line([(p(x), p(y)) for x, y in pts], fill=c, width=p(w), joint='curve')
def save(im, n):
    im.resize((96, 96), Image.LANCZOS).save(f'{OUT}/{n}.png', dpi=(288, 288))
    im.resize((16, 16), Image.LANCZOS).save(f'{OUT}/{n}_16.png')
# 一斉結合: 2枚の床が左右から寄って1つになる
im, d = new()
d.rectangle([p(2), p(13), p(15.6), p(27)], fill='#67b1e6'); d.rectangle([p(16.4), p(13), p(30), p(27)], fill='#0066cc')
for a, b, t in ((3, 11, 14), (29, 21, 18)):
    line(d, [(a, 7), (b, 7)], '#2c3e50', 2)
    poly(d, [(t, 7), (b, 3.2), (b, 10.8)], '#2c3e50')
save(im, 'floor_join')
# 境目消し: 1枚に見える床の中央に、消えた境目の点線
im, d = new()
d.rectangle([p(3), p(6), p(29), p(26)], fill='#cfe5f7', outline='#005bb5', width=p(1.8))
for y in (8.6, 13, 17.4, 21.8): line(d, [(16, y), (16, y + 2)], '#d9534f', 1.6)
save(im, 'floor_seam')
