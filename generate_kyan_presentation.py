from __future__ import annotations

import io
import math
from pathlib import Path
from typing import Iterable, Sequence

import qrcode
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt


OUT_DIR = Path("outputs")
OUT_FILE = OUT_DIR / "kyan_school_platform_presentation_ar.pptx"

# Refined premium palette: calm navy base, controlled cyan/teal accents,
# and a restrained warm gold highlight for executive-school appeal.
PRIMARY = "163D6B"
DEEP = "06172B"
DEEP_2 = "0D2A49"
ACCENT = "35BDF8"
ACCENT_2 = "B7F2FF"
WHITE = "F7FBFF"
MUTED = "C7D9EE"
GREEN = "2ED3B7"
ORANGE = "F2B84B"
RED = "E76868"
PURPLE = "7D8CFF"
GOLD = "E8C36A"
INK = "09223B"


def rgb(hex_color: str) -> RGBColor:
    hex_color = hex_color.strip("#")
    return RGBColor(int(hex_color[:2], 16), int(hex_color[2:4], 16), int(hex_color[4:], 16))


def pil_rgb(hex_color: str) -> tuple[int, int, int]:
    hex_color = hex_color.strip("#")
    return (int(hex_color[:2], 16), int(hex_color[2:4], 16), int(hex_color[4:], 16))


def font_path(bold: bool = False) -> str:
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return candidate
    return ""


def pil_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    path = font_path(bold)
    if path:
        return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def image_stream(img: Image.Image) -> io.BytesIO:
    stream = io.BytesIO()
    img.save(stream, format="PNG")
    stream.seek(0)
    return stream


def make_background(seed: int = 0, title_band: bool = False) -> io.BytesIO:
    width, height = 1920, 1080
    img = Image.new("RGB", (width, height), pil_rgb(DEEP))
    draw = ImageDraw.Draw(img, "RGBA")

    # Executive dark gradient with a subtle royal-blue lift.
    top = pil_rgb("041226")
    mid = pil_rgb(DEEP_2)
    bottom = pil_rgb(PRIMARY)
    for y in range(height):
        t = y / (height - 1)
        if t < 0.55:
            local = t / 0.55
            a, b = top, mid
        else:
            local = (t - 0.55) / 0.45
            a, b = mid, bottom
        r = int(a[0] * (1 - local) + b[0] * local)
        g = int(a[1] * (1 - local) + b[1] * local)
        bl = int(a[2] * (1 - local) + b[2] * local)
        draw.line([(0, y), (width, y)], fill=(r, g, bl, 255))

    glow = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    gdraw = ImageDraw.Draw(glow, "RGBA")
    centers = [
        (int(width * 0.13), int(height * 0.18), 440, ACCENT, 42),
        (int(width * 0.86), int(height * 0.18), 520, GREEN, 32),
        (int(width * 0.78), int(height * 0.86), 430, GOLD, 24),
        (int(width * 0.30), int(height * 0.88), 360, PRIMARY, 38),
    ]
    for i, (x, y, radius, color, alpha) in enumerate(centers):
        offset = int(math.sin(seed * 0.75 + i) * 55)
        gdraw.ellipse(
            (x - radius + offset, y - radius, x + radius + offset, y + radius),
            fill=(*pil_rgb(color), alpha),
        )
    glow = glow.filter(ImageFilter.GaussianBlur(92))
    img = Image.alpha_composite(img.convert("RGBA"), glow)
    draw = ImageDraw.Draw(img, "RGBA")

    # Clean premium tech grid: fewer lines, more whitespace, consistent color.
    for x in range(-260, width + 260, 220):
        draw.line([(x, height), (x + 720, 0)], fill=(*pil_rgb(ACCENT), 15), width=2)
    for y in range(120, height, 150):
        draw.line([(0, y), (width, y)], fill=(255, 255, 255, 8), width=1)
    for x in range(90, width, 190):
        for y in range(110, height, 170):
            if (x * 3 + y + seed * 41) % 520 < 120:
                draw.ellipse((x - 2, y - 2, x + 2, y + 2), fill=(*pil_rgb(ACCENT_2), 42))

    # Warm executive accent lines.
    draw.rounded_rectangle((88, 92, 102, 988), radius=7, fill=(*pil_rgb(GOLD), 185))
    draw.rounded_rectangle((116, 92, 121, 988), radius=3, fill=(*pil_rgb(ACCENT), 125))
    draw.rounded_rectangle((1668, 122, 1748, 202), radius=28, outline=(*pil_rgb(GOLD), 58), width=2)
    draw.rounded_rectangle((1730, 180, 1818, 268), radius=32, outline=(*pil_rgb(ACCENT), 52), width=2)

    if title_band:
        draw.rounded_rectangle((114, 112, 1806, 968), radius=54, fill=(255, 255, 255, 20), outline=(*pil_rgb(ACCENT_2), 80), width=2)
        draw.rounded_rectangle((154, 152, 1766, 928), radius=42, outline=(*pil_rgb(GOLD), 70), width=2)

    return image_stream(img.convert("RGBA"))

def make_schools_logo(scale: int = 2) -> bytes:
    w, h = 600 * scale, 520 * scale
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img, "RGBA")
    draw.rounded_rectangle((18 * scale, 18 * scale, (600 - 18) * scale, (520 - 18) * scale), radius=34 * scale, fill=(255, 255, 255, 238), outline=(*pil_rgb(ACCENT_2), 95), width=2 * scale)
    c = pil_rgb(PRIMARY)
    # Stylized K block.
    draw.rounded_rectangle((95 * scale, 35 * scale, 190 * scale, 335 * scale), radius=8 * scale, fill=(*c, 255))
    draw.polygon(
        [
            (205 * scale, 220 * scale),
            (375 * scale, 38 * scale),
            (450 * scale, 76 * scale),
            (265 * scale, 295 * scale),
        ],
        fill=(*c, 255),
    )
    draw.polygon(
        [
            (202 * scale, 238 * scale),
            (330 * scale, 335 * scale),
            (448 * scale, 335 * scale),
            (250 * scale, 175 * scale),
        ],
        fill=(*c, 255),
    )
    # Pencil.
    draw.line((274 * scale, 80 * scale, 166 * scale, 255 * scale), fill=(4, 16, 32, 130), width=4 * scale)
    draw.polygon(
        [
            (450 * scale, 72 * scale),
            (478 * scale, 96 * scale),
            (298 * scale, 285 * scale),
            (260 * scale, 262 * scale),
        ],
        fill=(*c, 255),
    )
    draw.polygon(
        [(260 * scale, 262 * scale), (230 * scale, 317 * scale), (298 * scale, 285 * scale)],
        fill=(5, 16, 30, 210),
    )
    draw.polygon(
        [(230 * scale, 317 * scale), (218 * scale, 347 * scale), (252 * scale, 326 * scale)],
        fill=(*c, 255),
    )
    draw.rounded_rectangle((432 * scale, 36 * scale, 500 * scale, 90 * scale), radius=24 * scale, fill=(*c, 255))

    draw.text((85 * scale, 345 * scale), "Kyan", font=pil_font(86 * scale, True), fill=(*c, 255))
    tracking = "s c h o o l s"
    draw.text((96 * scale, 455 * scale), tracking, font=pil_font(32 * scale, True), fill=(*c, 255))
    stream = image_stream(img)
    return stream.getvalue()


def make_parents_logo(scale: int = 2) -> bytes:
    w, h = 700 * scale, 760 * scale
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img, "RGBA")
    draw.rounded_rectangle((18 * scale, 18 * scale, (700 - 18) * scale, (760 - 18) * scale), radius=38 * scale, fill=(255, 255, 255, 238), outline=(*pil_rgb(ACCENT_2), 95), width=2 * scale)
    c = pil_rgb(PRIMARY)
    # Stylized K + pencil.
    draw.rounded_rectangle((86 * scale, 34 * scale, 210 * scale, 525 * scale), radius=10 * scale, fill=(*c, 255))
    draw.polygon(
        [(215 * scale, 384 * scale), (385 * scale, 525 * scale), (528 * scale, 525 * scale), (294 * scale, 310 * scale)],
        fill=(*c, 255),
    )
    draw.polygon(
        [(260 * scale, 332 * scale), (428 * scale, 80 * scale), (505 * scale, 121 * scale), (306 * scale, 394 * scale)],
        fill=(*c, 255),
    )
    draw.rounded_rectangle((490 * scale, 38 * scale, 575 * scale, 99 * scale), radius=29 * scale, fill=(*c, 255))
    draw.polygon(
        [(262 * scale, 332 * scale), (213 * scale, 451 * scale), (305 * scale, 394 * scale)],
        fill=(5, 16, 30, 210),
    )
    draw.polygon(
        [(213 * scale, 451 * scale), (198 * scale, 480 * scale), (232 * scale, 458 * scale)],
        fill=(*c, 255),
    )
    # Family mark.
    draw.arc((390 * scale, 320 * scale, 664 * scale, 560 * scale), 20, 166, fill=(*c, 255), width=36 * scale)
    draw.ellipse((522 * scale, 290 * scale, 650 * scale, 438 * scale), outline=(*c, 255), width=30 * scale)
    draw.ellipse((410 * scale, 318 * scale, 500 * scale, 408 * scale), fill=(*c, 255))
    draw.ellipse((446 * scale, 446 * scale, 536 * scale, 536 * scale), outline=(*c, 255), width=18 * scale)
    draw.rounded_rectangle((398 * scale, 510 * scale, 552 * scale, 630 * scale), radius=50 * scale, outline=(*c, 255), width=22 * scale)

    draw.text((82 * scale, 530 * scale), "Kyan", font=pil_font(92 * scale, True), fill=(*c, 255))
    draw.text((92 * scale, 660 * scale), "P a r e n t s", font=pil_font(42 * scale, True), fill=(*c, 255))
    stream = image_stream(img)
    return stream.getvalue()


SCHOOLS_LOGO = make_schools_logo()
PARENTS_LOGO = make_parents_logo()


def set_rtl(paragraph) -> None:
    paragraph.alignment = PP_ALIGN.RIGHT
    paragraph._p.get_or_add_pPr().set("rtl", "1")


def add_text_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: Sequence[str | tuple[str, int, bool, str]],
    size: int = 18,
    color: str = WHITE,
    bold: bool = False,
    font_name: str = "Arial",
    margin: float = 0.07,
    line_spacing: float | None = None,
    align=PP_ALIGN.RIGHT,
):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    for idx, item in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p._p.get_or_add_pPr().set("rtl", "1")
        if line_spacing:
            p.line_spacing = line_spacing
        if isinstance(item, tuple):
            text, s, b, c = item
        else:
            text, s, b, c = item, size, bold, color
        run = p.add_run()
        run.text = text
        run.font.name = font_name
        run.font.size = Pt(s)
        run.font.bold = b
        run.font.color.rgb = rgb(c)
    return shape


def add_glass_panel(slide, x, y, w, h, fill=WHITE, transparency=0.80, line=ACCENT, radius=True):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.fill.transparency = transparency
    shape.line.color.rgb = rgb(line)
    shape.line.transparency = 0.48
    shape.line.width = Pt(1.0)
    return shape


def add_label(slide, text, x, y, w, color=ACCENT, fill=DEEP_2):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.36))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.fill.transparency = 0.04
    shape.line.color.rgb = rgb(color)
    shape.line.transparency = 0.24
    shape.line.width = Pt(0.9)
    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    set_rtl(p)
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = rgb(WHITE)
    return shape


def add_footer(slide, prs: Presentation, number: int):
    add_glass_panel(slide, 0.30, 7.03, 12.72, 0.32, fill="071B31", transparency=0.08, line=GOLD)
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.52), Inches(7.05), Inches(1.75), Inches(0.035))
    accent.fill.solid()
    accent.fill.fore_color.rgb = rgb(GOLD)
    accent.line.transparency = 1
    slide.shapes.add_picture(io.BytesIO(SCHOOLS_LOGO), Inches(11.82), Inches(6.88), width=Inches(0.66))
    slide.shapes.add_picture(io.BytesIO(PARENTS_LOGO), Inches(11.05), Inches(6.85), width=Inches(0.63))
    add_text_box(
        slide,
        0.55,
        7.06,
        5.55,
        0.20,
        [("kyn.ly     |     t.me/kynly_bot", 8, False, MUTED)],
        align=PP_ALIGN.LEFT,
        margin=0.0,
    )
    add_text_box(slide, 6.02, 7.04, 1.25, 0.23, [(f"{number:02d}", 9, True, GOLD)], align=PP_ALIGN.CENTER, margin=0)


def add_section_title(slide, title: str, subtitle: str, number: int):
    add_label(slide, f"منصة كيان لإدارة المدارس  |  شريحة {number:02d}", 8.98, 0.25, 3.62, color=GOLD)
    add_glass_panel(slide, 6.18, 0.52, 6.46, 0.98, fill="071B31", transparency=0.42, line=ACCENT_2)
    marker = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(12.22), Inches(0.68), Inches(0.07), Inches(0.56))
    marker.fill.solid()
    marker.fill.fore_color.rgb = rgb(GOLD)
    marker.line.transparency = 1
    add_text_box(slide, 6.55, 0.61, 5.48, 0.42, [(title, 24, True, WHITE)], margin=0)
    add_text_box(slide, 6.55, 1.08, 5.44, 0.28, [(subtitle, 10, False, MUTED)], margin=0)


def add_metric_card(slide, x, y, w, h, value, label, accent=ACCENT):
    add_glass_panel(slide, x, y, w, h, fill="0B2039", transparency=0.18, line=accent)
    strip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + 0.10), Inches(y + 0.09), Inches(w - 0.20), Inches(0.055))
    strip.fill.solid()
    strip.fill.fore_color.rgb = rgb(accent)
    strip.fill.transparency = 0.08
    strip.line.transparency = 1
    add_text_box(slide, x + 0.1, y + 0.18, w - 0.2, 0.32, [(value, 19, True, accent)], align=PP_ALIGN.CENTER, margin=0)
    add_text_box(slide, x + 0.10, y + 0.54, w - 0.20, h - 0.57, [(label, 8, False, MUTED)], align=PP_ALIGN.CENTER, margin=0)


def add_bullet_panel(slide, x, y, w, h, title, bullets: Iterable[str], accent=ACCENT, icon=""):
    add_glass_panel(slide, x, y, w, h, fill="0B2039", transparency=0.16, line=accent)
    marker = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + w - 0.18), Inches(y + 0.18), Inches(0.05), Inches(0.42))
    marker.fill.solid()
    marker.fill.fore_color.rgb = rgb(accent)
    marker.line.transparency = 1
    add_text_box(slide, x + 0.18, y + 0.14, w - 0.44, 0.34, [(f"{icon} {title}".strip(), 14, True, WHITE)], margin=0)
    lines = [(f"• {b}", 8, False, MUTED) for b in bullets]
    add_text_box(slide, x + 0.18, y + 0.56, w - 0.36, h - 0.65, lines, margin=0, line_spacing=0.84)

def add_mini_dashboard(slide, x, y, w, h, title="لوحة تحكم كيان"):
    add_glass_panel(slide, x, y, w, h, transparency=0.76, line=ACCENT)
    add_text_box(slide, x + 0.25, y + 0.18, w - 0.5, 0.32, [(title, 15, True, WHITE)], margin=0)
    add_label(slide, "Live Dashboard", x + 0.35, y + 0.58, 1.35, color=GREEN, fill=DEEP_2)
    for i, (val, lab, col) in enumerate(
        [("96%", "انتظام الحضور", GREEN), ("1.8s", "زمن استخراج التقرير", ACCENT), ("24/7", "إشعارات فورية", PURPLE)]
    ):
        add_metric_card(slide, x + 0.35 + i * (w - 0.95) / 3, y + 1.05, (w - 1.1) / 3, 0.92, val, lab, col)
    # Chart area.
    chart_x, chart_y = x + 0.45, y + 2.25
    add_glass_panel(slide, chart_x, chart_y, w * 0.56, h - 2.65, fill=DEEP_2, transparency=0.25, line=MUTED)
    bars = [0.56, 0.72, 0.46, 0.88, 0.64, 0.95]
    for i, b in enumerate(bars):
        bx = chart_x + 0.28 + i * 0.38
        bh = (h - 3.35) * b
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(chart_y + h - 2.95 - bh), Inches(0.18), Inches(bh))
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(ACCENT if i % 2 else GREEN)
        shape.fill.transparency = 0.05
        shape.line.transparency = 1
    # Activity list.
    add_glass_panel(slide, x + w * 0.64, y + 2.25, w * 0.29, h - 2.65, fill=DEEP_2, transparency=0.28, line=ACCENT)
    activity = [
        ("تم اعتماد 38 نتيجة", GREEN),
        ("4 حافلات وصلت للمدرسة", ACCENT),
        ("12 إشعار ولي أمر", PURPLE),
        ("تقرير مالي جاهز", ORANGE),
    ]
    for i, (txt, col) in enumerate(activity):
        cy = y + 2.52 + i * 0.46
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + w * 0.89), Inches(cy + 0.04), Inches(0.12), Inches(0.12))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(col)
        dot.line.transparency = 1
        add_text_box(slide, x + w * 0.65, cy, w * 0.22, 0.18, [(txt, 7, False, WHITE)], margin=0)


def add_phone_mockup(slide, x, y, w, h, title, items, logo_bytes=PARENTS_LOGO):
    phone = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    phone.fill.solid()
    phone.fill.fore_color.rgb = rgb("06101E")
    phone.line.color.rgb = rgb(ACCENT)
    phone.line.transparency = 0.25
    phone.line.width = Pt(1.4)
    screen = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + 0.08), Inches(y + 0.16), Inches(w - 0.16), Inches(h - 0.32))
    screen.fill.solid()
    screen.fill.fore_color.rgb = rgb("0E2C4D")
    screen.line.transparency = 1
    slide.shapes.add_picture(io.BytesIO(logo_bytes), Inches(x + w - 0.62), Inches(y + 0.25), width=Inches(0.38))
    add_text_box(slide, x + 0.18, y + 0.35, w - 0.72, 0.28, [(title, 9, True, WHITE)], margin=0)
    for i, (txt, col) in enumerate(items[:5]):
        iy = y + 0.78 + i * 0.48
        add_glass_panel(slide, x + 0.18, iy, w - 0.36, 0.34, fill=WHITE, transparency=0.88, line=col)
        add_text_box(slide, x + 0.32, iy + 0.075, w - 0.62, 0.16, [(txt, 6, False, WHITE)], margin=0)
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + w - 0.42), Inches(iy + 0.105), Inches(0.09), Inches(0.09))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(col)
        dot.line.transparency = 1


def add_web_mockup(slide, x, y, w, h):
    add_glass_panel(slide, x, y, w, h, fill=DEEP_2, transparency=0.18, line=ACCENT)
    bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + 0.15), Inches(y + 0.15), Inches(w - 0.3), Inches(0.32))
    bar.fill.solid()
    bar.fill.fore_color.rgb = rgb("07192E")
    bar.line.transparency = 1
    for i, col in enumerate([RED, ORANGE, GREEN]):
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.32 + i * 0.18), Inches(y + 0.26), Inches(0.07), Inches(0.07))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(col)
        dot.line.transparency = 1
    add_text_box(slide, x + 0.66, y + 0.22, w - 1.0, 0.16, [("app.kyn.ly/dashboard", 6, False, MUTED)], align=PP_ALIGN.LEFT, margin=0)
    for i in range(3):
        add_metric_card(slide, x + 0.25 + i * ((w - 0.7) / 3), y + 0.68, (w - 0.95) / 3, 0.62, ["1,248", "94%", "38K"][i], ["طالب نشط", "تحصيل", "إشعار"][i], [ACCENT, GREEN, PURPLE][i])
    add_glass_panel(slide, x + 0.28, y + 1.55, w * 0.58, h - 1.85, fill=WHITE, transparency=0.88, line=MUTED)
    for i, height in enumerate([0.44, 0.82, 0.63, 1.06, 0.72, 0.96, 0.55]):
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + 0.5 + i * 0.31), Inches(y + h - 0.48 - height), Inches(0.16), Inches(height))
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(ACCENT if i % 2 else GREEN)
        shp.line.transparency = 1
    add_glass_panel(slide, x + w * 0.68, y + 1.55, w * 0.25, h - 1.85, fill=WHITE, transparency=0.9, line=ACCENT)
    for i, txt in enumerate(["حضور", "نتائج", "رسوم", "نقل"]):
        add_text_box(slide, x + w * 0.71, y + 1.78 + i * 0.38, w * 0.17, 0.18, [(txt, 6, False, WHITE)], margin=0)


def add_qr(slide, data: str, x: float, y: float, size: float, caption: str):
    qr = qrcode.QRCode(border=1, box_size=10)
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(fill_color=pil_rgb(PRIMARY), back_color=(255, 255, 255)).convert("RGBA")
    slide.shapes.add_picture(image_stream(img), Inches(x), Inches(y), width=Inches(size), height=Inches(size))
    add_text_box(slide, x - 0.12, y + size + 0.08, size + 0.24, 0.22, [(caption, 8, True, WHITE)], align=PP_ALIGN.CENTER, margin=0)


def slide_1(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(1, True), 0, 0, width=prs.slide_width, height=prs.slide_height)
    slide.shapes.add_picture(io.BytesIO(SCHOOLS_LOGO), Inches(10.0), Inches(0.42), width=Inches(1.22))
    slide.shapes.add_picture(io.BytesIO(PARENTS_LOGO), Inches(8.72), Inches(0.33), width=Inches(1.05))
    add_label(slide, "حل متكامل للتحول الرقمي المدرسي", 7.4, 1.62, 4.3)
    add_text_box(slide, 5.4, 2.03, 6.45, 1.08, [("🎓 منصة كيان — مستقبل الإدارة المدرسية الذكية", 31, True, WHITE)], margin=0)
    add_text_box(
        slide,
        5.3,
        3.08,
        6.25,
        0.85,
        [("منظومة فاخرة تجمع الإدارة الأكاديمية والمالية والنقل والتواصل مع أولياء الأمور في تجربة واحدة سريعة وآمنة، تمنح المدرسة سيطرة لحظية على بياناتها وقراراتها.", 15, False, MUTED)],
        margin=0,
        line_spacing=0.92,
    )
    add_mini_dashboard(slide, 0.65, 1.05, 4.35, 4.95, "مدرسة ذكية تعمل الآن")
    add_metric_card(slide, 5.42, 4.28, 1.48, 0.82, "360°", "رؤية شاملة لكل أقسام المدرسة", ACCENT)
    add_metric_card(slide, 7.1, 4.28, 1.48, 0.82, "فوري", "تقارير وقرارات بلا انتظار", GREEN)
    add_metric_card(slide, 8.78, 4.28, 1.48, 0.82, "آمن", "صلاحيات وبيانات منظمة", PURPLE)
    add_metric_card(slide, 10.46, 4.28, 1.48, 0.82, "سهل", "تجربة استخدام للإدارة والأهل", ORANGE)
    add_glass_panel(slide, 5.42, 5.38, 6.55, 0.72, fill=WHITE, transparency=0.86, line=ACCENT)
    add_text_box(slide, 5.64, 5.53, 2.7, 0.24, [("الموقع: https://kyn.ly", 11, True, WHITE)], margin=0)
    add_text_box(slide, 8.42, 5.53, 3.24, 0.24, [("البوت: https://t.me/kynly_bot", 11, True, ACCENT_2)], margin=0)
    add_footer(slide, prs, 1)


def slide_2(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(2), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "مشكلة الإدارة التقليدية في المدارس", "كل دقيقة ضائعة في الورق والمتابعة اليدوية تتحول إلى تكلفة إدارية وتجربة أضعف للطالب وولي الأمر.", 2)
    problems = [
        ("الأعمال الورقية", ["نماذج متكررة، ملفات موزعة، وموافقات تحتاج وقتاً طويلاً.", "صعوبة الرجوع للتاريخ الإداري عند الحاجة."], "📄", RED),
        ("ضياع البيانات", ["بيانات الطلبة والرسوم والغياب في مصادر مختلفة.", "قرارات تعتمد على معلومات غير محدثة."], "🗂", ORANGE),
        ("متابعة الطلبة", ["السلوك، الأداء، الحضور والواجبات تحتاج متابعة يومية مرهقة.", "ضعف الصورة الشاملة عن حالة كل طالب."], "🎓", PURPLE),
        ("تواصل أولياء الأمور", ["رسائل متفرقة ومكالمات متكررة وشكاوى بسبب تأخر المعلومة.", "فجوة ثقة بين المدرسة والأسرة."], "💬", ACCENT),
        ("التقارير المتأخرة", ["إعداد التقارير يستهلك ساعات من الإدارة والمعلمين.", "تأخر القرارات المالية والأكاديمية."], "📊", RED),
        ("النقل المدرسي", ["صعوبة معرفة موقع الحافلات ومواعيد الوصول.", "ضغط متواصل على الإدارة عند كل تأخير."], "🚌", ORANGE),
    ]
    for idx, (title, bullets, icon, col) in enumerate(problems):
        x = 0.55 + (idx % 3) * 2.55
        y = 1.78 + (idx // 3) * 1.55
        add_bullet_panel(slide, x, y, 2.28, 1.22, title, bullets, col, icon)
    add_glass_panel(slide, 8.45, 1.86, 4.05, 3.0, fill=DEEP_2, transparency=0.20, line=ACCENT)
    add_text_box(slide, 8.72, 2.05, 3.52, 0.34, [("النظام التقليدي يخلق سلسلة خسائر متراكمة", 15, True, WHITE)], margin=0)
    steps = [("ورق", RED), ("تأخير", ORANGE), ("أخطاء", PURPLE), ("ضغط", ACCENT), ("قرار متأخر", RED)]
    for i, (txt, col) in enumerate(steps):
        cx = 8.78 + i * 0.68
        cy = 2.72 + (0.34 if i % 2 else 0)
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(cy), Inches(0.56), Inches(0.56))
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(col)
        shp.fill.transparency = 0.05
        shp.line.color.rgb = rgb(WHITE)
        shp.line.transparency = 0.55
        add_text_box(slide, cx - 0.06, cy + 0.18, 0.68, 0.15, [(txt, 5, True, WHITE)], align=PP_ALIGN.CENTER, margin=0)
    add_text_box(
        slide,
        8.72,
        3.88,
        3.48,
        0.72,
        [("النتيجة: إدارة منشغلة بالعمليات اليومية بدلاً من قيادة المدرسة، ومعلمون تحت ضغط، وأولياء أمور لا يحصلون على تجربة رقمية تليق بتوقعاتهم.", 10, False, MUTED)],
        margin=0,
        line_spacing=0.88,
    )
    add_footer(slide, prs, 2)


def slide_3(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(3), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "كيف تحل منصة كيان جميع هذه المشاكل؟", "منصة واحدة تربط الإدارة، المعلمين، الطلبة، أولياء الأمور، المالية، والنقل في مسار رقمي موحد.", 3)
    add_mini_dashboard(slide, 0.55, 1.55, 6.2, 4.9, "لوحة القيادة المركزية للمدرسة")
    solution_cols = [
        ("إدارة مركزية", ["كل البيانات والعمليات من نقطة واحدة.", "صلاحيات واضحة وسجل إجراءات منظم."], GREEN),
        ("ربط جميع الأقسام", ["الأكاديمي والمالي والنقل والتواصل في منظومة واحدة.", "لا توجد جزر معلومات منفصلة."], ACCENT),
        ("سرعة ودقة وأمان", ["تقارير لحظية، تنبيهات ذكية، وتقليل الأخطاء اليدوية.", "حماية بيانات المدرسة وخصوصية المستخدمين."], PURPLE),
        ("تواصل مباشر", ["إشعارات ورسائل فورية لأولياء الأمور.", "تقليل المكالمات والمتابعة اليدوية."], ORANGE),
    ]
    for i, (title, bullets, col) in enumerate(solution_cols):
        add_bullet_panel(slide, 7.12 + (i % 2) * 2.65, 1.72 + (i // 2) * 1.55, 2.42, 1.26, title, bullets, col, "✓")
    add_glass_panel(slide, 7.16, 5.12, 5.08, 0.9, fill=WHITE, transparency=0.86, line=GREEN)
    add_text_box(
        slide,
        7.38,
        5.28,
        4.58,
        0.46,
        [("كيان لا يضيف شاشة جديدة إلى المدرسة؛ بل يعيد هندسة طريقة العمل لتصبح أسرع، أوضح، وأكثر قابلية للقياس.", 12, True, WHITE)],
        margin=0,
        line_spacing=0.92,
    )
    add_footer(slide, prs, 3)


def slide_4(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(4), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "إدارة الطلبة + أولياء الأمور", "تجربة متصلة تجعل الطالب محور العملية، وتمنح ولي الأمر نافذة موثوقة على كل ما يحدث.", 4)
    add_bullet_panel(
        slide,
        0.55,
        1.62,
        3.1,
        2.36,
        "👨‍🎓 إدارة الطلبة",
        [
            "ملف رقمي شامل لكل طالب يشمل البيانات الشخصية والأكاديمية.",
            "متابعة السلوك، الفصول، الشعب، والأداء الدراسي بشكل منظم.",
            "أرشفة مستندات وبيانات أكاديمية قابلة للرجوع السريع.",
            "ربط الطالب بالحضور، النتائج، الرسوم، والنقل المدرسي.",
            "تقليل إدخال البيانات المتكرر وتحسين جودة السجلات.",
        ],
        ACCENT,
    )
    add_bullet_panel(
        slide,
        0.55,
        4.13,
        3.1,
        2.05,
        "👨‍👩‍👧 أولياء الأمور",
        [
            "متابعة النتائج والحضور والغياب والواجبات فورياً.",
            "إشعارات ورسائل مباشرة تقلل الاتصالات العشوائية.",
            "متابعة النقل المدرسي والصحائف الإلكترونية بسهولة.",
            "تجربة رقمية ترفع ثقة ولي الأمر ورضاه عن المدرسة.",
        ],
        GREEN,
    )
    add_phone_mockup(
        slide,
        4.15,
        1.55,
        2.05,
        4.55,
        "تطبيق أولياء الأمور",
        [("وصل الطالب إلى المدرسة", GREEN), ("نتيجة اختبار الرياضيات 96%", ACCENT), ("واجب جديد لمادة العلوم", PURPLE), ("الحافلة على بعد 8 دقائق", ORANGE), ("رسالة من الإدارة", GREEN)],
    )
    add_phone_mockup(
        slide,
        6.45,
        1.86,
        2.05,
        4.25,
        "إشعارات ذكية",
        [("غياب اليوم: لا يوجد", GREEN), ("تم إصدار الصحيفة", ACCENT), ("تذكير بالقسط الشهري", ORANGE), ("ملاحظة سلوكية إيجابية", PURPLE), ("تحديث جدول الحصص", ACCENT)],
    )
    add_web_mockup(slide, 8.9, 1.55, 3.55, 4.55)
    add_footer(slide, prs, 4)


def slide_5(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(5), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "النظام الأكاديمي الكامل", "من الجدول المدرسي إلى الصحائف الإلكترونية، كل عملية أكاديمية تصبح قابلة للمتابعة والقياس.", 5)
    features = [
        ("الجدول المدرسي", "تنظيم الحصص، المعلمين، الفصول والتعارضات بوضوح.", ACCENT),
        ("الحضور والغياب", "تسجيل سريع، تقارير يومية، وإشعار ولي الأمر تلقائياً.", GREEN),
        ("الاختبارات والنتائج", "إدارة الدرجات، المراجعات، وإصدار النتائج بثقة.", PURPLE),
        ("الصحائف الإلكترونية", "إصدار صحائف دقيقة تقلل الأخطاء الورقية والتأخير.", ORANGE),
        ("الواجبات المدرسية", "تكليفات منظمة ومتابعة إنجاز لكل طالب.", ACCENT_2),
        ("الكتب المدرسية", "فهرسة الكتب والمواد وربطها بالصفوف والمراحل.", GREEN),
    ]
    for i, (t, d, col) in enumerate(features):
        add_bullet_panel(slide, 0.55 + (i % 2) * 3.1, 1.58 + (i // 2) * 1.27, 2.86, 1.02, t, [d], col, "●")
    # Schedule table mockup.
    add_glass_panel(slide, 6.92, 1.62, 5.55, 2.22, fill=DEEP_2, transparency=0.18, line=ACCENT)
    add_text_box(slide, 7.18, 1.82, 5.05, 0.28, [("نموذج جدول دراسي تفاعلي", 14, True, WHITE)], margin=0)
    headers = ["الخميس", "الأربعاء", "الثلاثاء", "الاثنين", "الأحد"]
    for i, h in enumerate(headers):
        add_label(slide, h, 7.2 + i * 0.94, 2.22, 0.78, color=ACCENT, fill=PRIMARY)
    rows = [("رياضيات", GREEN), ("علوم", ACCENT), ("لغة عربية", PURPLE)]
    for r, (name, col) in enumerate(rows):
        for c in range(5):
            add_glass_panel(slide, 7.2 + c * 0.94, 2.68 + r * 0.34, 0.78, 0.24, fill=WHITE, transparency=0.90, line=col)
            add_text_box(slide, 7.22 + c * 0.94, 2.725 + r * 0.34, 0.74, 0.11, [(name if (c + r) % 2 == 0 else "نشاط", 4, False, WHITE)], align=PP_ALIGN.CENTER, margin=0)
    # Native chart.
    chart_data = CategoryChartData()
    chart_data.categories = ["حضور", "اختبارات", "واجبات", "نتائج"]
    chart_data.add_series("الأداء", (94, 88, 79, 91))
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(7.15), Inches(4.22), Inches(2.45), Inches(1.65), chart_data).chart
    chart.has_legend = False
    chart.value_axis.has_major_gridlines = False
    chart.category_axis.tick_labels.font.size = Pt(7)
    chart.value_axis.tick_labels.font.size = Pt(7)
    add_bullet_panel(slide, 9.82, 4.1, 2.55, 1.82, "أثر أكاديمي مباشر", ["تقليل زمن إعداد النتائج.", "وضوح نقاط الضعف قبل نهاية الفصل.", "رفع انضباط الحضور والواجبات.", "قرار أكاديمي مبني على بيانات."], GREEN, "↗")
    add_footer(slide, prs, 5)


def slide_6(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(6), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "الإدارة المالية المتكاملة", "حوّل المالية المدرسية من ملفات متفرقة إلى رؤية دقيقة للتحصيل، المتأخرات، والسندات.", 6)
    add_mini_dashboard(slide, 0.55, 1.55, 5.55, 4.8, "Dashboard مالي احترافي")
    add_bullet_panel(slide, 6.48, 1.63, 2.75, 1.72, "الرسوم والأقساط", ["تعريف الرسوم حسب الصف أو المرحلة.", "متابعة الأقساط والمدفوع والمتبقي.", "إشعارات استحقاق منظمة للأهل."], GREEN, "﷼")
    add_bullet_panel(slide, 9.55, 1.63, 2.75, 1.72, "السندات وكشوف الحساب", ["سندات قبض منظمة وقابلة للأرشفة.", "كشف حساب لكل طالب أو ولي أمر.", "تتبع المتأخرات دون جهد يدوي."], ACCENT, "▣")
    add_bullet_panel(slide, 6.48, 3.62, 2.75, 1.78, "التقارير المالية", ["تقارير يومية وشهرية للإدارة.", "إحصائيات تحصيل حسب المرحلة.", "رؤية واضحة للتدفقات النقدية."], PURPLE, "📈")
    add_bullet_panel(slide, 9.55, 3.62, 2.75, 1.78, "أثر على القرار", ["تقليل الأخطاء المحاسبية.", "سرعة في اتخاذ قرارات الخصومات والتحصيل.", "رفع شفافية العلاقة مع ولي الأمر."], ORANGE, "✓")
    add_footer(slide, prs, 6)


def slide_7(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(7), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "النقل المدرسي الذكي 🚌", "أمان الطالب يبدأ من معرفة موقع الحافلة، انتظام المسارات، وإشعار ولي الأمر في اللحظة المناسبة.", 7)
    # Map mockup.
    add_glass_panel(slide, 0.58, 1.55, 7.05, 4.85, fill=DEEP_2, transparency=0.18, line=ACCENT)
    add_text_box(slide, 0.9, 1.78, 6.4, 0.28, [("واجهة تتبع مباشرة للحافلات والمسارات", 15, True, WHITE)], margin=0)
    for i in range(6):
        x = 0.9 + i * 1.1
        slide.shapes.add_connector(1, Inches(x), Inches(2.65 + math.sin(i) * 0.35), Inches(x + 0.9), Inches(2.95 + math.cos(i) * 0.35)).line.color.rgb = rgb(ACCENT if i % 2 else GREEN)
    routes = [(1.2, 4.4, "مدرسة كيان", GREEN), (2.8, 3.1, "حافلة 12", ACCENT), (4.8, 4.65, "حافلة 07", ORANGE), (6.2, 3.5, "منطقة أ", PURPLE)]
    for x, y, label, col in routes:
        pin = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(0.22), Inches(0.22))
        pin.fill.solid()
        pin.fill.fore_color.rgb = rgb(col)
        pin.line.color.rgb = rgb(WHITE)
        add_text_box(slide, x - 0.32, y + 0.26, 0.9, 0.16, [(label, 6, True, WHITE)], align=PP_ALIGN.CENTER, margin=0)
    for i, txt in enumerate(["GPS مباشر", "إشعار وصول", "مسار آمن", "بيانات السائق"]):
        add_metric_card(slide, 0.95 + i * 1.58, 5.55, 1.28, 0.55, ["Live", "Push", "Safe", "ID"][i], txt, [ACCENT, GREEN, PURPLE, ORANGE][i])
    add_bullet_panel(slide, 8.0, 1.62, 4.28, 4.58, "منظومة نقل تقلل القلق وترفع الأمان", ["تتبع الحافلات مباشرة ومعرفة الموقع الحالي دون اتصالات متكررة.", "إشعارات وصول ومغادرة تبقي ولي الأمر مطلعاً لحظة بلحظة.", "تنظيم المسارات والطلاب والسائقين لتقليل التأخير والتداخل.", "لوحة للإدارة تعرض الحافلات النشطة، التأخيرات، والرحلات المكتملة.", "تعزيز صورة المدرسة كجهة مسؤولة تستخدم التقنية لحماية الطلبة."], ACCENT, "🚌")
    add_footer(slide, prs, 7)


def slide_8(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(8), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "التقارير والإحصائيات الذكية 📊", "الإدارة الحديثة لا تنتظر نهاية الشهر؛ ترى مؤشرات المدرسة كل يوم وتتصرف قبل أن تتراكم المشكلة.", 8)
    add_glass_panel(slide, 0.6, 1.55, 11.85, 4.85, fill=DEEP_2, transparency=0.22, line=ACCENT)
    cards = [("تقارير الطلبة", "ملف شامل لكل طالب", ACCENT), ("تقارير الغياب", "أنماط وتأخر وتكرار", RED), ("الأداء الدراسي", "تحليل مواد وصفوف", GREEN), ("التحصيل المالي", "مدفوع ومتأخر", ORANGE)]
    for i, (t, d, col) in enumerate(cards):
        add_metric_card(slide, 0.92 + i * 2.9, 1.88, 2.45, 0.78, t, d, col)
    # Analytics UI.
    chart_data = CategoryChartData()
    chart_data.categories = ["الأول", "الثاني", "الثالث", "الرابع", "الخامس"]
    chart_data.add_series("الحضور", (89, 93, 91, 96, 94))
    chart_data.add_series("الأداء", (78, 82, 85, 88, 91))
    chart = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.95), Inches(3.02), Inches(4.35), Inches(2.25), chart_data).chart
    chart.has_legend = True
    chart.legend.font.size = Pt(8)
    chart.value_axis.has_major_gridlines = False
    chart.category_axis.tick_labels.font.size = Pt(7)
    chart.value_axis.tick_labels.font.size = Pt(7)
    for i, (val, lab, col) in enumerate([("94%", "حضور عام", GREEN), ("88%", "متوسط الأداء", ACCENT), ("72%", "تحصيل مالي", ORANGE)]):
        add_metric_card(slide, 5.68, 3.08 + i * 0.75, 1.65, 0.58, val, lab, col)
    add_bullet_panel(slide, 7.72, 3.02, 4.25, 2.25, "Dashboards تفاعلية للإدارة", ["مؤشرات لحظية للطلاب والغياب والنتائج.", "مقارنات بين الصفوف والمراحل والفترات.", "تقارير قابلة للاستخدام في الاجتماعات الرسمية.", "تحويل البيانات اليومية إلى قرارات إدارية واضحة."], PURPLE, "AI")
    add_footer(slide, prs, 8)


def slide_9(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(9), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "التطبيقات والمنصات", "كيان تعمل حيث تعمل المدرسة: لوحة إدارة على الويب، تطبيق ولي الأمر، وتجربة متجاوبة على الهاتف والكمبيوتر.", 9)
    add_web_mockup(slide, 0.62, 1.55, 5.25, 4.6)
    add_phone_mockup(slide, 6.35, 1.65, 1.78, 4.35, "تطبيق ولي الأمر", [("نتائج وحضور", GREEN), ("رسائل الإدارة", ACCENT), ("تتبع الحافلة", ORANGE), ("واجبات وصحائف", PURPLE), ("إشعارات فورية", GREEN)])
    add_phone_mockup(slide, 8.35, 1.95, 1.78, 4.05, "لوحة سريعة", [("طلبة اليوم", ACCENT), ("سندات جديدة", GREEN), ("تقرير فوري", PURPLE), ("متأخرات", ORANGE), ("تنبيه مهم", RED)], logo_bytes=SCHOOLS_LOGO)
    add_bullet_panel(slide, 10.45, 1.68, 1.95, 4.1, "قيمة تشغيلية", ["لا يحتاج المستخدم إلى تدريب معقد.", "أداء سريع يناسب الاستخدام اليومي.", "دعم الهاتف والكمبيوتر.", "واجهة حديثة ترفع قبول المستخدمين.", "تجربة موحدة للإدارة والأهل."], ACCENT, "UX")
    add_footer(slide, prs, 9)


def slide_10(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(10), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "لماذا منصة كيان هي الخيار الأفضل؟", "المقارنة الحقيقية ليست بين برنامج وآخر، بل بين مدرسة تعمل بردود فعل ومدرسة تقود ببيانات فورية.", 10)
    add_glass_panel(slide, 0.55, 1.55, 11.9, 4.88, fill=DEEP_2, transparency=0.18, line=ACCENT)
    cols = [("الإدارة التقليدية", RED), ("الأنظمة القديمة", ORANGE), ("منصة كيان", GREEN)]
    x_positions = [8.95, 5.55, 2.15]
    for (name, col), x in zip(cols, x_positions):
        add_label(slide, name, x, 1.82, 2.55, color=col, fill=PRIMARY)
    criteria = ["السرعة", "الأمان", "سهولة الاستخدام", "التواصل", "التقارير", "النقل المدرسي", "التكاليف", "جودة الإدارة"]
    ratings = [
        ["بطيئة", "محدودة", "مرهقة", "متقطع", "متأخرة", "يدوي", "تكلفة خفية", "متفاوتة"],
        ["متوسطة", "جزئية", "تقليدية", "رسائل محدودة", "ثابتة", "غير متكامل", "تحديثات مكلفة", "منفصلة"],
        ["فورية", "صلاحيات وسجلات", "واجهة حديثة", "إشعارات مباشرة", "Dashboards", "GPS وتنبيهات", "تقليل الهدر", "قيادة رقمية"],
    ]
    for r, criterion in enumerate(criteria):
        y = 2.35 + r * 0.43
        add_text_box(slide, 10.92, y, 1.0, 0.17, [(criterion, 7, True, WHITE)], margin=0)
        for c in range(3):
            x = x_positions[c]
            col = cols[c][1]
            add_glass_panel(slide, x, y - 0.05, 2.55, 0.28, fill=WHITE, transparency=0.90 if c < 2 else 0.82, line=col)
            add_text_box(slide, x + 0.08, y + 0.005, 2.38, 0.12, [(ratings[c][r], 5, False if c < 2 else True, WHITE)], align=PP_ALIGN.CENTER, margin=0)
    add_text_box(slide, 0.98, 5.92, 10.62, 0.28, [("الخلاصة: المدرسة التي تختار كيان لا تشتري نظاماً فقط؛ إنها تشتري سرعة قرار، ثقة ولي أمر، انضباطاً تشغيلياً، وصورة مؤسسية حديثة.", 12, True, ACCENT_2)], align=PP_ALIGN.CENTER, margin=0)
    add_footer(slide, prs, 10)


def slide_11(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(11), 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_section_title(slide, "رؤية مستقبلية", "التعليم الرقمي لم يعد رفاهية؛ المدرسة الذكية أصبحت معياراً يتوقعه ولي الأمر ويحتاجه صانع القرار.", 11)
    add_glass_panel(slide, 0.72, 1.6, 5.2, 4.65, fill=DEEP_2, transparency=0.18, line=ACCENT)
    add_text_box(slide, 1.05, 1.94, 4.55, 0.46, [("Smart School Concept", 19, True, ACCENT_2)], align=PP_ALIGN.CENTER, margin=0)
    center = (3.32, 3.78)
    hubs = [("AI", 2.05, 2.8, PURPLE), ("Data", 4.35, 2.8, ACCENT), ("Parents", 4.52, 4.72, GREEN), ("Finance", 2.02, 4.72, ORANGE), ("School", 3.28, 3.74, WHITE)]
    for label, x, y, col in hubs:
        slide.shapes.add_connector(1, Inches(center[0]), Inches(center[1]), Inches(x + 0.24), Inches(y + 0.24)).line.color.rgb = rgb(col if col != WHITE else ACCENT)
    for label, x, y, col in hubs:
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(0.62), Inches(0.62))
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(PRIMARY if col == WHITE else col)
        shp.fill.transparency = 0.06
        shp.line.color.rgb = rgb(WHITE)
        shp.line.transparency = 0.5
        add_text_box(slide, x - 0.04, y + 0.23, 0.7, 0.12, [(label, 5, True, WHITE)], align=PP_ALIGN.CENTER, margin=0)
    add_bullet_panel(slide, 6.35, 1.66, 2.85, 2.05, "مستقبل التعليم الرقمي", ["بيانات موحدة تقود التطوير.", "خدمات ذاتية تقلل الضغط اليومي.", "تجارب رقمية للأهل والمعلمين.", "مدرسة قادرة على القياس والتحسين."], ACCENT, "◎")
    add_bullet_panel(slide, 9.55, 1.66, 2.85, 2.05, "الذكاء الاصطناعي والتحول", ["تهيئة المدرسة للاستفادة من التحليلات الذكية.", "اكتشاف مؤشرات الغياب والأداء مبكراً.", "توقع احتياجات الإدارة قبل تراكم المشكلات.", "تحويل البيانات إلى توصيات عملية."], PURPLE, "AI")
    add_bullet_panel(slide, 6.35, 4.05, 6.05, 1.62, "كيف تساعد كيان المدارس على التطور؟", ["تبدأ من تنظيم العمليات الحالية، ثم تبني قاعدة بيانات قوية، ثم تفتح المجال للتوسع في التحليلات والخدمات الذكية. المدرسة التي تبدأ الآن ستكون أقرب للمنافسة، أسرع في القرار، وأكثر قدرة على كسب ثقة أولياء الأمور."], GREEN, "✓")
    add_footer(slide, prs, 11)


def slide_12(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(make_background(12, True), 0, 0, width=prs.slide_width, height=prs.slide_height)
    slide.shapes.add_picture(io.BytesIO(SCHOOLS_LOGO), Inches(10.25), Inches(0.62), width=Inches(1.15))
    slide.shapes.add_picture(io.BytesIO(PARENTS_LOGO), Inches(8.95), Inches(0.50), width=Inches(1.02))
    add_text_box(slide, 6.0, 1.48, 5.72, 0.48, [("شكراً لكم", 28, True, WHITE)], margin=0)
    add_text_box(slide, 4.88, 2.16, 6.85, 0.74, [("“مع منصة كيان… مدرستك أصبحت أذكى”", 30, True, ACCENT_2)], margin=0)
    add_text_box(
        slide,
        5.42,
        3.08,
        6.1,
        0.74,
        [("ابدأوا التحول الرقمي الآن، واجعلوا الإدارة المدرسية أكثر سرعة وتنظيماً وثقة أمام أولياء الأمور. كيان جاهزة لتكون البنية الرقمية التي تقود مدرستكم للمرحلة القادمة.", 14, False, MUTED)],
        margin=0,
        line_spacing=0.92,
    )
    add_mini_dashboard(slide, 0.7, 1.22, 3.88, 4.85, "الاشتراك يبدأ بخطوة")
    add_glass_panel(slide, 5.78, 4.18, 3.2, 1.35, fill=WHITE, transparency=0.86, line=GREEN)
    add_text_box(slide, 5.98, 4.38, 2.8, 0.28, [("دعوة مباشرة للاشتراك", 17, True, WHITE)], align=PP_ALIGN.CENTER, margin=0)
    add_text_box(slide, 5.98, 4.85, 2.8, 0.28, [("https://kyn.ly", 15, True, ACCENT_2)], align=PP_ALIGN.CENTER, margin=0)
    add_text_box(slide, 5.98, 5.20, 2.8, 0.2, [("https://t.me/kynly_bot", 10, True, MUTED)], align=PP_ALIGN.CENTER, margin=0)
    add_qr(slide, "https://kyn.ly", 9.42, 4.14, 0.95, "الموقع")
    add_qr(slide, "https://t.me/kynly_bot", 10.78, 4.14, 0.95, "البوت")
    add_footer(slide, prs, 12)


def build_presentation() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    for builder in [slide_1, slide_2, slide_3, slide_4, slide_5, slide_6, slide_7, slide_8, slide_9, slide_10, slide_11, slide_12]:
        builder(prs)
    for slide in prs.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    return prs


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    prs = build_presentation()
    prs.save(OUT_FILE)
    print(f"Generated {OUT_FILE}")


if __name__ == "__main__":
    main()
