# -*- coding: utf-8 -*-
"""Duotone KPI stickers, transparent PNG, soft drop shadow (die-cut sticker feel)."""
import math, os
from PIL import Image, ImageDraw, ImageFilter, ImageFont

OUT = "icons"
os.makedirs(OUT, exist_ok=True)
S = 512                     # draw size (supersampled)
FINAL = 160                 # exported size (shown at ~64px in Power BI)
P, M, L, N, W = "#2563EB", "#60A5FA", "#BFDBFE", "#1E3A8A", "#FFFFFF"
R, RL = "#DC2626", "#FECACA"

def rot(pts, ang, cx, cy):
    a = math.radians(ang)
    return [(cx + (x - cx) * math.cos(a) - (y - cy) * math.sin(a), cy + (x - cx) * math.sin(a) + (y - cy) * math.cos(a)) for x, y in pts]

def bold(px): return ImageFont.truetype("segoeuib.ttf", px)

def ctext(d, cx, cy, t, px, fill):
    f = bold(px)
    b = d.textbbox((0, 0), t, font=f)
    d.text((cx - (b[0] + b[2]) / 2, cy - (b[1] + b[3]) / 2), t, font=f, fill=fill)

def cases(d):
    d.ellipse([300, 90, 410, 200], fill=L); d.pieslice([245, 215, 465, 435], 180, 360, fill=L); d.rectangle([245, 325, 465, 400], fill=L)
    d.ellipse([140, 110, 280, 250], fill=P); d.pieslice([70, 270, 350, 550], 180, 360, fill=P); d.rectangle([70, 410, 350, 440], fill=P)
    d.ellipse([330, 300, 450, 420], fill=N); d.rectangle([380, 325, 400, 395], fill=W); d.rectangle([355, 350, 425, 370], fill=W)

def calendar(d):
    d.rounded_rectangle([70, 110, 442, 440], 40, fill=L)
    d.rounded_rectangle([70, 110, 442, 200], 40, fill=P); d.rectangle([70, 160, 442, 200], fill=P)
    for x in (160, 352): d.rounded_rectangle([x - 16, 70, x + 16, 150], 16, fill=N)
    for r_ in range(3):
        for c in range(4):
            x, y = 120 + c * 78, 235 + r_ * 65
            d.rounded_rectangle([x, y, x + 40, y + 36], 8, fill=N if (r_, c) == (1, 2) else M)

def gauge(d):
    box = [66, 110, 446, 490]
    cols = [L, M, P, N]
    for i, c in enumerate(cols):
        d.pieslice(box, 180 + i * 45 + 2, 180 + (i + 1) * 45 - 2, fill=c)
    d.ellipse([146, 190, 366, 410], fill=W)
    tip = (256 + 170 * math.cos(math.radians(-50)), 300 + 170 * math.sin(math.radians(-50)))
    d.polygon(rot([(256, 285), (256, 315), (256 + 165, 300)], -50, 256, 300), fill=N)
    d.ellipse([226, 270, 286, 330], fill=N); d.ellipse([244, 288, 268, 312], fill=W)
    d.rounded_rectangle([150, 350, 362, 380], 15, fill=L)

def pie(d):
    d.ellipse([70, 90, 410, 430], fill=L)
    d.pieslice([70, 90, 410, 430], 90, 300, fill=P)
    d.pieslice([100, 60, 440, 400], -60, 20, fill=N)   # exploded slice
    d.ellipse([190, 210, 290, 310], fill=W)

def heart_ecg(d):
    d.ellipse([70, 110, 270, 310], fill=P); d.ellipse([242, 110, 442, 310], fill=P)
    d.polygon([(82, 250), (430, 250), (256, 450)], fill=P); d.rectangle([180, 180, 330, 260], fill=P)
    d.line([(40, 270), (170, 270), (205, 205), (250, 345), (295, 170), (330, 270), (470, 270)], fill=W, width=34, joint="curve")
    d.line([(40, 270), (170, 270), (205, 205), (250, 345), (295, 170), (330, 270), (470, 270)], fill=L, width=14, joint="curve")

def clock(d):
    d.ellipse([60, 70, 452, 462], fill=P); d.ellipse([100, 110, 412, 422], fill=L)
    for k in range(12):
        a = math.radians(k * 30)
        r1, r2 = (122, 140) if k % 3 else (108, 140)
        d.line([(256 + r1 * math.sin(a), 266 - r1 * math.cos(a)), (256 + r2 * math.sin(a), 266 - r2 * math.cos(a))], fill=N if k % 3 == 0 else M, width=14)
    d.line([(256, 266), (256 + 70 * math.sin(math.radians(-30)), 266 - 70 * math.cos(math.radians(-30)))], fill=N, width=26)   # hour ~11
    d.line([(256, 266), (256, 150)], fill=N, width=18)                                                                         # minute 12
    d.ellipse([236, 246, 276, 286], fill=N)
    d.ellipse([340, 20, 470, 150], fill=N); ctext(d, 405, 88, "AM", 52, W)

def coins(d):
    d.rounded_rectangle([30, 120, 330, 310], 30, fill=L)
    d.ellipse([135, 170, 225, 260], fill=M)
    for i, y in enumerate((400, 340, 280, 220)):
        d.ellipse([220, y + 22, 480, y + 112], fill=N)
        d.ellipse([220, y, 480, y + 90], fill=P if i < 3 else M)
    d.ellipse([262, 234, 438, 296], fill=P)
    ctext(d, 350, 262, "$", 64, W)

def receipt(d):
    pts = [(100, 60), (360, 60), (360, 440)]
    zig = [(360 - i * 43, 440 + (22 if i % 2 else 0)) for i in range(7)]
    d.polygon([(100, 60), (360, 60)] + zig + [(100, 440)], fill=L)
    for y, w_ in ((130, 200), (185, 150), (240, 200), (295, 120)):
        d.rounded_rectangle([140, y, 140 + w_, y + 24], 12, fill=M)
    d.ellipse([270, 270, 470, 470], fill=P); ctext(d, 370, 368, "$", 120, W)

def scalpel(d):
    cx, cy = 256, 256
    blade = [(120, 236), (300, 226), (330, 236), (300, 262), (120, 262)]
    blade = [(x - 60, y) for x, y in [(90, 240), (250, 214), (310, 230), (310, 262), (90, 262)]]
    handle = [(250, 232), (470, 232), (470, 262), (250, 262)]
    d.polygon(rot(blade, -40, cx, cy), fill=L)
    d.polygon(rot([(40, 262), (250, 262), (250, 250), (60, 250)], -40, cx, cy), fill=M)
    d.polygon(rot([(240, 222), (480, 222), (480, 272), (240, 272)], -40, cx, cy), fill=P)
    for x in (300, 350, 400, 440):
        d.polygon(rot([(x, 236), (x + 20, 236), (x + 20, 258), (x, 258)], -40, cx, cy), fill=N)
    d.ellipse([290, 330, 470, 510], fill=N); d.rectangle([365, 360, 395, 480], fill=W); d.rectangle([320, 405, 440, 435], fill=W)

def trophy(d):
    d.ellipse([60, 110, 200, 280], outline=M, width=30); d.ellipse([312, 110, 452, 280], outline=M, width=30)
    d.pieslice([120, -40, 392, 330], 0, 180, fill=P); d.rectangle([120, 80, 392, 145], fill=P)
    d.rounded_rectangle([110, 70, 402, 110], 18, fill=N)
    d.rectangle([232, 320, 280, 390], fill=M)
    d.rounded_rectangle([160, 380, 352, 420], 14, fill=N); d.rounded_rectangle([130, 415, 382, 465], 18, fill=P)
    star = [(256 + (60 if k % 2 == 0 else 26) * math.sin(math.radians(k * 36)), 205 - (60 if k % 2 == 0 else 26) * math.cos(math.radians(k * 36))) for k in range(10)]
    d.polygon(star, fill=W)

def warning(d):
    def tri(r):
        return [(256, 256 - r), (256 + r * 0.866 * 1.25, 256 + r * 0.6), (256 - r * 0.866 * 1.25, 256 + r * 0.6)]
    d.polygon([(256, 55), (478, 440), (34, 440)], fill=R)
    for cx, cy in ((256, 55), (478, 440), (34, 440)):
        pass
    d.polygon([(256, 140), (402, 402), (110, 402)], fill=RL)
    d.rounded_rectangle([234, 205, 278, 330], 22, fill=R); d.ellipse([232, 345, 280, 393], fill=R)

ICONS = {"cases": cases, "calendar": calendar, "gauge": gauge, "pie": pie, "severity": heart_ecg, "clock": clock,
         "revenue": coins, "receipt": receipt, "surgery": scalpel, "trophy": trophy, "warning": warning}

for name, fn in ICONS.items():
    art = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    fn(ImageDraw.Draw(art))
    a = art.split()[3]
    shadow = Image.new("RGBA", (S, S), (15, 23, 42, 0)); shadow.putalpha(a.point(lambda v: int(v * 0.22)))
    shadow = shadow.filter(ImageFilter.GaussianBlur(14))
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    img.alpha_composite(shadow, (0, 12)); img.alpha_composite(art)
    img.resize((FINAL, FINAL), Image.LANCZOS).save(os.path.join(OUT, f"kpi_{name}.png"))

sheet = Image.new("RGBA", (FINAL * 6 + 70, FINAL * 2 + 30), "#FFFFFF")
for i, name in enumerate(ICONS):
    sheet.alpha_composite(Image.open(os.path.join(OUT, f"kpi_{name}.png")), (10 + (i % 6) * (FINAL + 10), 10 + (i // 6) * (FINAL + 10)))
sheet.save("icons_sheet.png")
print("icons ok")
