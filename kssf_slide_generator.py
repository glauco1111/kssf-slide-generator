"""Generate KSSF slides — multiple talks in a single PPTX."""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from PIL import Image
import io
import os

# Diretório base onde estão as imagens e onde o PPTX será salvo.
# Pode ser sobrescrito pela variável de ambiente KSSF_BASE.
BASE = os.environ.get("KSSF_BASE", os.path.dirname(os.path.abspath(__file__)))

ORANGE = RGBColor(0xE8, 0x82, 0x1A)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
BLACK  = RGBColor(0x11, 0x11, 0x11)

SLIDES = [
    dict(
        img      = os.path.join(BASE, "paul_painting.jpg"),
        titulo   = "AS CARTAS DE PAULO",
        palestr  = "Ahyrton Lourenço",
        dia      = "QUARTA",
        data     = "29/4",
        horario  = "8pm",
        tipo     = "Presencial & Virtual",
    ),
    dict(
        img      = os.path.join(BASE, "mountain_bg.jpg"),
        titulo   = "TENDES BOM ÂNIMO",
        palestr  = "Yuri Castro",
        dia      = "DOMINGO",
        data     = "3/5",
        horario  = "8pm",
        tipo     = "Presencial & Virtual",
    ),
]


def _cover_crop(img, w_in, h_in, dpi=300):
    """Return PIL Image cropped and resized to fill w_in × h_in (cover mode)."""
    tw, th = int(w_in * dpi), int(h_in * dpi)
    img_ratio    = img.width / img.height
    target_ratio = w_in / h_in
    if img_ratio > target_ratio:
        new_w = int(img.height * target_ratio)
        left  = (img.width - new_w) // 2
        img   = img.crop((left, 0, left + new_w, img.height))
    else:
        new_h = int(img.width / target_ratio)
        top   = (img.height - new_h) // 2
        img   = img.crop((0, top, img.width, top + new_h))
    return img.resize((tw, th), Image.LANCZOS)


def crop_cover(img_path, w_in, h_in):
    """Crop image to fill target area, centered (cover mode). Returns BytesIO."""
    img = _cover_crop(Image.open(img_path).convert("RGB"), w_in, h_in)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=92)
    buf.seek(0)
    return buf


def make_color_extension(img_path, total_w_in, h_in, blend_w_in=2.5, blur_radius=60):
    """
    Full-width image: right half sharp, left half blurred color extension.
    Smooth gradient transition around the midpoint.
    Returns BytesIO of the composite JPEG.
    """
    from PIL import ImageFilter, ImageDraw

    img = _cover_crop(Image.open(img_path).convert("RGB"), total_w_in, h_in)
    blurred = img.filter(ImageFilter.GaussianBlur(radius=blur_radius))

    W, H = img.size
    split_px = W // 2
    blend_px = int(blend_w_in / total_w_in * W)

    # Gradient mask: 255=blurred (left), 0=sharp (right)
    mask = Image.new("L", (W, H), 0)
    draw = ImageDraw.Draw(mask)
    draw.rectangle([0, 0, split_px - blend_px, H], fill=255)
    for x in range(split_px - blend_px, split_px + blend_px):
        val = int(255 * max(0, (split_px + blend_px - x) / (2 * blend_px)))
        draw.line([(x, 0), (x, H - 1)], fill=val)

    result = Image.composite(blurred, img, mask)

    buf = io.BytesIO()
    result.save(buf, format="JPEG", quality=92)
    buf.seek(0)
    return buf


def make_overlay(w_in, h_in, alpha=140):
    """Create semi-transparent black PNG (alpha 0–255)."""
    tw, th = int(w_in * 200), int(h_in * 200)
    img = Image.new("RGBA", (tw, th), (0, 0, 0, alpha))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def solid_box(slide, x, y, w, h, color):
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def text_box(slide, lines, x, y, w, h, size, color,
             bold=False, italic=False, align=PP_ALIGN.CENTER, font="Arial",
             valign_middle=False):
    """Add a textbox; each item in `lines` becomes a paragraph."""
    from pptx.enum.text import MSO_ANCHOR
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    if valign_middle:
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, line in enumerate(lines):
        p = tf.paragraphs[i] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        run.font.size  = Pt(size)
        run.font.color.rgb = color
        run.font.bold  = bold
        run.font.italic = italic
        run.font.name  = font
    return tb


def build_slide(prs, dados, logo_path=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    # Top 58% (3.26") — right: image sharp; left: blurred color extension
    slide.shapes.add_picture(
        make_color_extension(dados["img"], 10.0, 3.26),
        Inches(0), Inches(0), Inches(10.0), Inches(3.26))

    # Dark overlay divisor
    slide.shapes.add_picture(
        make_overlay(10.0, 0.51, alpha=140),
        Inches(0), Inches(2.75), Inches(10), Inches(0.51))

    # Orange date box — top right
    solid_box(slide, 7.6, 0, 2.4, 1.2, ORANGE)
    text_box(slide, [dados["dia"], dados["data"], dados["horario"]],
             7.62, 0.06, 2.36, 1.1,
             size=18, color=WHITE, bold=True, font="Arial Black")

    # Orange tipo bar — aligned with dark overlay (y=2.75, h=0.51)
    solid_box(slide, 0, 2.75, 2.8, 0.51, ORANGE)
    text_box(slide, [dados["tipo"]],
             0, 2.75, 2.8, 0.51,
             size=16, color=WHITE, bold=True, valign_middle=True)

    # White bottom half
    solid_box(slide, 0, 3.26, 10, 2.365, WHITE)

    # Title — black bold
    text_box(slide, [dados["titulo"]],
             0.3, 3.65, 5.2, 1.0,
             size=26, color=BLACK, bold=True)

    # Speaker — orange bold italic
    text_box(slide, [dados["palestr"]],
             0.3, 4.52, 5.2, 0.72,
             size=22, color=ORANGE, bold=True, italic=True)

    # Logo KSSF — right side (placeholder if not found)
    if logo_path and os.path.exists(logo_path):
        slide.shapes.add_picture(
            logo_path, Inches(5.75), Inches(3.28), Inches(4.0), Inches(2.2))
    else:
        text_box(slide, ["[ Logo KSSF ]"],
                 5.75, 3.6, 4.0, 1.6,
                 size=18, color=RGBColor(0xBB, 0xBB, 0xBB))


def main():
    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(5.625)

    logo = os.path.join(BASE, "KSSF_24years_logo.jpeg")
    for dados in SLIDES:
        build_slide(prs, dados, logo_path=logo)

    out = os.path.join(BASE, "slides_kssf.pptx")
    prs.save(out)
    print(f"Gerado: {out}")


if __name__ == "__main__":
    main()
