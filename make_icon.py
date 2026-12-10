# -*- coding: utf-8 -*-
"""生成 ERP月度报表生成 应用图标 (ICO，含多尺寸)。"""
import os
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "ERP月度报表生成.ico")

SS = 4  # 超采样倍数
SIZE = 256
W = SIZE * SS  # 1024


def rounded_mask(draw_size, radius):
    """返回圆角矩形蒙版 (L)。"""
    m = Image.new("L", (draw_size, draw_size), 0)
    d = ImageDraw.Draw(m)
    d.rounded_rectangle([0, 0, draw_size - 1, draw_size - 1],
                        radius=radius, fill=255)
    return m


def gradient(size, c_top, c_bot):
    """垂直渐变 RGB 图像。"""
    h = size
    t = np.linspace(0.0, 1.0, h, dtype=np.float32)[:, None, None]
    top = np.array(c_top, dtype=np.float32)[None, None, :]
    bot = np.array(c_bot, dtype=np.float32)[None, None, :]
    g = top + (bot - top) * t
    g = np.repeat(g, size, axis=1)
    return Image.fromarray(g.astype(np.uint8), "RGB")


def load_font(size):
    path = r"C:\Windows\Fonts\msyhbd.ttc"
    try:
        return ImageFont.truetype(path, size, index=0)
    except Exception:
        return ImageFont.load_default()


def build_master():
    img = Image.new("RGBA", (W, W), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    # ---- 背景：蓝色渐变圆角方块 ----
    rad = int(W * 0.22)
    grad = gradient(W, (58, 123, 213), (25, 78, 150))
    mask = rounded_mask(W, rad)
    img.paste(grad, (0, 0), mask)

    # 顶部高光，让图标有立体感
    hl = Image.new("RGBA", (W, W), (0, 0, 0, 0))
    hd = ImageDraw.Draw(hl)
    hd.rectangle([0, 0, W, W // 2], fill=(255, 255, 255, 28))
    img = Image.alpha_composite(img, hl)
    img.putalpha(mask)

    # ---- 白色报表纸张（带阴影） ----
    pad = int(W * 0.22)
    sheet_w = int(W * 0.56)
    sheet_h = int(W * 0.72)
    x0 = (W - sheet_w) // 2
    y0 = (W - sheet_h) // 2 - int(W * 0.01)
    x1 = x0 + sheet_w
    y1 = y0 + sheet_h
    sr = int(W * 0.045)

    # 阴影
    shadow = Image.new("RGBA", (W, W), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    sd.rounded_rectangle([x0 + int(W * 0.018), y0 + int(W * 0.024),
                          x1 + int(W * 0.018), y1 + int(W * 0.024)],
                         radius=sr, fill=(0, 0, 0, 70))
    shadow = shadow.filter(ImageFilter.GaussianBlur(W * 0.02))
    img = Image.alpha_composite(img, shadow)

    # 纸张主体
    sheet = Image.new("RGBA", (W, W), (0, 0, 0, 0))
    sd2 = ImageDraw.Draw(sheet)
    sd2.rounded_rectangle([x0, y0, x1, y1], radius=sr, fill=(255, 255, 255, 255),
                          outline=(222, 228, 236, 255), width=int(W * 0.006))
    img = Image.alpha_composite(img, sheet)

    # ---- 页眉色条 + "ERP" ----
    band_h = int(sheet_h * 0.24)
    band = Image.new("RGBA", (W, W), (0, 0, 0, 0))
    bd = ImageDraw.Draw(band)
    bd.rounded_rectangle([x0, y0, x1, y0 + band_h], radius=sr,
                         fill=(49, 105, 189, 255))
    # 色条下缘拉平
    bd.rectangle([x0, y0 + band_h - sr, x1, y0 + band_h], fill=(49, 105, 189, 255))
    img = Image.alpha_composite(img, band)

    # ERP 文字
    f = load_font(int(W * 0.16))
    text = "ERP"
    tb = d.textbbox((0, 0), text, font=f)
    tw, th = tb[2] - tb[0], tb[3] - tb[1]
    tx = (W - tw) // 2 - tb[0]
    ty = y0 + (band_h - th) // 2 - tb[1]
    d = ImageDraw.Draw(img)
    d.text((tx, ty), text, font=f, fill=(255, 255, 255, 255))

    # ---- 正文：柱状图 + 趋势线 ----
    chart_x0 = x0 + int(sheet_w * 0.13)
    chart_x1 = x1 - int(sheet_w * 0.10)
    chart_w = chart_x1 - chart_x0
    base_y = y1 - int(sheet_h * 0.14)
    top_y = y0 + band_h + int(sheet_h * 0.14)
    chart_h = base_y - top_y

    # 网格参考线
    d = ImageDraw.Draw(img)
    for i in range(1, 4):
        gy = top_y + chart_h * i // 4
        d.line([chart_x0, gy, chart_x1, gy], fill=(233, 238, 245, 255),
               width=int(W * 0.004))

    n = 4
    gap = int(chart_w * 0.10)
    bw = (chart_w - gap * (n + 1)) // n
    colors = [(246, 152, 63), (45, 156, 219), (86, 204, 150), (49, 105, 189)]
    heights = [0.42, 0.62, 0.80, 0.56]
    xs = []
    for i in range(n):
        bx0 = chart_x0 + gap + i * (bw + gap)
        bx1 = bx0 + bw
        by1 = base_y
        by0 = base_y - int(chart_h * heights[i])
        d.rounded_rectangle([bx0, by0, bx1, by1], radius=int(bw * 0.18),
                            fill=colors[i] + (255,))
        xs.append((bx0 + bx1) // 2)

    # 基线
    d.line([chart_x0, base_y, chart_x1, base_y], fill=(120, 134, 152, 255),
           width=int(W * 0.008))

    # 趋势折线 + 数据点
    ys = [base_y - int(chart_h * h) for h in heights]
    pts = list(zip(xs, ys))
    d.line(pts, fill=(236, 76, 90, 255), width=int(W * 0.014), joint="curve")
    for (px, py) in pts:
        r = int(W * 0.018)
        d.ellipse([px - r, py - r, px + r, py + r], fill=(255, 255, 255, 255),
                  outline=(236, 76, 90, 255), width=int(W * 0.010))

    # ---- 底部小字 ----
    f2 = load_font(int(W * 0.052))
    sub = "月度报表"
    tb2 = d.textbbox((0, 0), sub, font=f2)
    tw2 = tb2[2] - tb2[0]
    d.text(((W - tw2) // 2 - tb2[0], y1 - int(sheet_h * 0.12)), sub,
           font=f2, fill=(120, 134, 152, 255))

    return img


def main():
    master = build_master().resize((SIZE, SIZE), Image.LANCZOS)
    sizes = [16, 24, 32, 48, 64, 128, 256]
    imgs = []
    for s in sizes:
        if s == SIZE:
            imgs.append(master)
        else:
            imgs.append(master.resize((s, s), Image.LANCZOS))
    master.save(OUT, format="ICO", sizes=[(s, s) for s in sizes],
                append_images=imgs[1:])
    # 同时导出一张 PNG 预览
    master.save(os.path.join(HERE, "ERP月度报表生成.png"))
    print("OK ->", OUT, "sizes:", sizes)


if __name__ == "__main__":
    main()
