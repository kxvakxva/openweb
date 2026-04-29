"""
PowerPoint Generator — Creates professional PPTX company profiles using python-pptx.
Generates 5 different styled presentations matching the HTML templates.
"""
import json
import os
import sys
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE


def load_data(json_path: str) -> dict:
    with open(json_path, "r", encoding="utf-8") as f:
        return json.load(f)


def add_shape_with_text(slide, left, top, width, height, text,
                        font_size=18, font_color=RGBColor(0, 0, 0),
                        bold=False, alignment=PP_ALIGN.LEFT,
                        fill_color=None, font_name="Calibri"):
    """Helper to add a shape with formatted text."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.line.fill.background()  # no border

    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()  # transparent

    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = None

    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = font_color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment

    return shape


def add_text_box(slide, left, top, width, height, text,
                 font_size=18, font_color=RGBColor(0, 0, 0),
                 bold=False, alignment=PP_ALIGN.LEFT, font_name="Calibri"):
    """Helper to add a text box."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = font_color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment

    return txBox


def add_multiline_textbox(slide, left, top, width, height, lines, font_name="Calibri"):
    """Add textbox with multiple styled lines. lines = [(text, size, color, bold), ...]"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, (text, size, color, bold) in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = text
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.bold = bold
        p.font.name = font_name
        p.space_after = Pt(4)

    return txBox


# ============================================================
# STYLE CONFIGURATIONS
# ============================================================

STYLES = {
    "corporate": {
        "name": "Corporate / Formal",
        "bg_primary": RGBColor(0x1E, 0x3A, 0x5F),
        "bg_dark": RGBColor(0x0F, 0x24, 0x40),
        "accent": RGBColor(0xC8, 0xA9, 0x51),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x1A, 0x1A, 0x1A),
        "text_gray": RGBColor(0x66, 0x66, 0x66),
        "bg_light": RGBColor(0xF8, 0xF8, 0xF8),
        "font": "Calibri",
    },
    "construction": {
        "name": "Construction / Industrial",
        "bg_primary": RGBColor(0xF5, 0x9E, 0x0B),
        "bg_dark": RGBColor(0x1A, 0x1A, 0x1A),
        "accent": RGBColor(0xF5, 0x9E, 0x0B),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x1A, 0x1A, 0x1A),
        "text_gray": RGBColor(0x66, 0x66, 0x66),
        "bg_light": RGBColor(0xF3, 0xF4, 0xF6),
        "font": "Arial Black",
    },
    "startup": {
        "name": "Startup / Tech",
        "bg_primary": RGBColor(0x63, 0x66, 0xF1),
        "bg_dark": RGBColor(0x0F, 0x17, 0x2A),
        "accent": RGBColor(0x06, 0xB6, 0xD4),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x0F, 0x17, 0x2A),
        "text_gray": RGBColor(0x94, 0xA3, 0xB8),
        "bg_light": RGBColor(0x1E, 0x29, 0x3B),
        "font": "Calibri",
    },
    "creative": {
        "name": "Creative Agency",
        "bg_primary": RGBColor(0xE1, 0x1D, 0x48),
        "bg_dark": RGBColor(0x18, 0x18, 0x1B),
        "accent": RGBColor(0x7C, 0x3A, 0xED),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x18, 0x18, 0x1B),
        "text_gray": RGBColor(0x71, 0x71, 0x7A),
        "bg_light": RGBColor(0xF4, 0xF4, 0xF5),
        "font": "Calibri",
    },
    "minimalist": {
        "name": "Minimalist",
        "bg_primary": RGBColor(0x11, 0x11, 0x11),
        "bg_dark": RGBColor(0x11, 0x11, 0x11),
        "accent": RGBColor(0x11, 0x11, 0x11),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x11, 0x11, 0x11),
        "text_gray": RGBColor(0x88, 0x88, 0x88),
        "bg_light": RGBColor(0xF5, 0xF5, 0xF5),
        "font": "Calibri Light",
    },
    "healthcare": {
        "name": "Healthcare / Medical",
        "bg_primary": RGBColor(0x0D, 0x94, 0x88),
        "bg_dark": RGBColor(0x0F, 0x76, 0x6E),
        "accent": RGBColor(0x14, 0xB8, 0xA6),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x1A, 0x1A, 0x1A),
        "text_gray": RGBColor(0x6B, 0x7B, 0x8D),
        "bg_light": RGBColor(0xF0, 0xFD, 0xFA),
        "font": "Calibri",
    },
    "restaurant": {
        "name": "Restaurant / F&B",
        "bg_primary": RGBColor(0x7F, 0x1D, 0x1D),
        "bg_dark": RGBColor(0x45, 0x0A, 0x0A),
        "accent": RGBColor(0xD4, 0xA5, 0x74),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x1A, 0x1A, 0x1A),
        "text_gray": RGBColor(0x78, 0x71, 0x6C),
        "bg_light": RGBColor(0xFE, 0xF3, 0xC7),
        "font": "Calibri",
    },
    "education": {
        "name": "Education / School",
        "bg_primary": RGBColor(0x1E, 0x40, 0xAF),
        "bg_dark": RGBColor(0x1E, 0x3A, 0x8A),
        "accent": RGBColor(0xF5, 0x9E, 0x0B),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x1A, 0x1A, 0x1A),
        "text_gray": RGBColor(0x64, 0x74, 0x8B),
        "bg_light": RGBColor(0xEF, 0xF6, 0xFF),
        "font": "Calibri",
    },
    "realestate": {
        "name": "Real Estate / Property",
        "bg_primary": RGBColor(0x0F, 0x17, 0x2A),
        "bg_dark": RGBColor(0x0A, 0x0F, 0x1E),
        "accent": RGBColor(0xD9, 0x77, 0x06),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x1A, 0x1A, 0x1A),
        "text_gray": RGBColor(0x64, 0x74, 0x8B),
        "bg_light": RGBColor(0xF8, 0xFA, 0xFC),
        "font": "Calibri",
    },
    "technology": {
        "name": "Technology / SaaS",
        "bg_primary": RGBColor(0x7C, 0x3A, 0xED),
        "bg_dark": RGBColor(0x0A, 0x0A, 0x0A),
        "accent": RGBColor(0x3B, 0x82, 0xF6),
        "text_white": RGBColor(0xFF, 0xFF, 0xFF),
        "text_dark": RGBColor(0x1A, 0x1A, 0x1A),
        "text_gray": RGBColor(0x94, 0xA3, 0xB8),
        "bg_light": RGBColor(0x11, 0x18, 0x27),
        "font": "Calibri",
    },
}


def create_slide_bg(slide, color):
    """Set slide background color."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def build_title_slide(prs, data, style):
    """Slide 1: Title / Hero"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    create_slide_bg(slide, style["bg_dark"])

    # Accent line
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                    Inches(0.8), Inches(2.0), Inches(0.8), Pt(4))
    shape.fill.solid()
    shape.fill.fore_color.rgb = style["accent"]
    shape.line.fill.background()

    # Company name
    add_text_box(slide, Inches(0.8), Inches(2.3), Inches(8.4), Inches(1.2),
                 data["company_name"],
                 font_size=44, font_color=style["text_white"], bold=True,
                 font_name=style["font"])

    # Tagline
    add_text_box(slide, Inches(0.8), Inches(3.5), Inches(7), Inches(1.0),
                 data["company_tagline"],
                 font_size=16, font_color=style["text_gray"],
                 font_name=style["font"])

    # Year badge
    add_shape_with_text(slide, Inches(0.8), Inches(4.8), Inches(2.2), Inches(0.5),
                        f"Est. {data['company_established_year']}",
                        font_size=11, font_color=style["accent"], bold=True,
                        fill_color=None, font_name=style["font"])


def build_about_slide(prs, data, style):
    """Slide 2: About Us"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    create_slide_bg(slide, style["text_white"])

    # Section label
    add_text_box(slide, Inches(0.8), Inches(0.5), Inches(3), Inches(0.4),
                 "ABOUT US", font_size=11, font_color=style["accent"], bold=True,
                 font_name=style["font"])

    # Heading
    add_text_box(slide, Inches(0.8), Inches(0.9), Inches(8.4), Inches(0.8),
                 data["about_heading"],
                 font_size=28, font_color=style["text_dark"], bold=True,
                 font_name=style["font"])

    # Description
    add_text_box(slide, Inches(0.8), Inches(1.8), Inches(5.0), Inches(2.0),
                 data["about_description"],
                 font_size=12, font_color=style["text_gray"],
                 font_name=style["font"])

    add_text_box(slide, Inches(0.8), Inches(3.6), Inches(5.0), Inches(1.5),
                 data["about_description_2"],
                 font_size=12, font_color=style["text_gray"],
                 font_name=style["font"])

    # Stats boxes on the right
    stats = [
        (data["stat_years"] + "+", "Years Experience"),
        (data["stat_projects"] + "+", "Projects Completed"),
        (data["stat_clients"] + "+", "Happy Clients"),
        (data["stat_employees"] + "+", "Team Members"),
    ]
    for i, (num, label) in enumerate(stats):
        y = Inches(1.8) + Inches(i * 1.1)
        # Number
        add_shape_with_text(slide, Inches(6.5), y, Inches(3.0), Inches(0.5),
                            num, font_size=28, font_color=style["bg_primary"],
                            bold=True, fill_color=None, font_name=style["font"])
        # Label
        add_text_box(slide, Inches(6.5), y + Inches(0.5), Inches(3.0), Inches(0.3),
                     label, font_size=10, font_color=style["text_gray"],
                     font_name=style["font"])


def build_vision_mission_slide(prs, data, style):
    """Slide 3: Vision & Mission"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    create_slide_bg(slide, style["bg_dark"])

    # Vision
    add_text_box(slide, Inches(0.8), Inches(0.8), Inches(3), Inches(0.4),
                 "OUR VISION", font_size=11, font_color=style["accent"], bold=True,
                 font_name=style["font"])

    add_text_box(slide, Inches(0.8), Inches(1.3), Inches(8.4), Inches(1.5),
                 data["company_vision"],
                 font_size=16, font_color=style["text_white"],
                 font_name=style["font"])

    # Divider
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                    Inches(0.8), Inches(3.2), Inches(8.4), Pt(1))
    shape.fill.solid()
    shape.fill.fore_color.rgb = style["accent"]
    shape.line.fill.background()

    # Mission
    add_text_box(slide, Inches(0.8), Inches(3.6), Inches(3), Inches(0.4),
                 "OUR MISSION", font_size=11, font_color=style["accent"], bold=True,
                 font_name=style["font"])

    add_text_box(slide, Inches(0.8), Inches(4.1), Inches(8.4), Inches(1.5),
                 data["company_mission"],
                 font_size=16, font_color=style["text_white"],
                 font_name=style["font"])


def build_services_slide(prs, data, style):
    """Slide 4: Services (2x3 grid)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    create_slide_bg(slide, style["text_white"])

    add_text_box(slide, Inches(0.8), Inches(0.4), Inches(3), Inches(0.3),
                 "OUR SERVICES", font_size=11, font_color=style["accent"], bold=True,
                 font_name=style["font"])

    services = []
    for i in range(1, 7):
        title = data.get(f"service_{i}_title", "")
        desc = data.get(f"service_{i}_description", "")
        if title:
            services.append((title, desc))

    cols = 3
    card_w = Inches(2.7)
    card_h = Inches(2.2)
    gap_x = Inches(0.15)
    gap_y = Inches(0.2)
    start_x = Inches(0.8)
    start_y = Inches(1.0)

    for idx, (title, desc) in enumerate(services):
        col = idx % cols
        row = idx // cols
        x = start_x + col * (card_w + gap_x)
        y = start_y + row * (card_h + gap_y)

        # Card background
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, card_w, card_h)
        card.fill.solid()
        card.fill.fore_color.rgb = style["bg_light"]
        card.line.fill.background()

        # Accent top bar
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, card_w, Pt(3))
        bar.fill.solid()
        bar.fill.fore_color.rgb = style["accent"]
        bar.line.fill.background()

        # Title
        add_text_box(slide, x + Inches(0.2), y + Inches(0.2), card_w - Inches(0.4), Inches(0.4),
                     title, font_size=11, font_color=style["text_dark"], bold=True,
                     font_name=style["font"])

        # Description (truncated)
        short_desc = desc[:120] + "..." if len(desc) > 120 else desc
        add_text_box(slide, x + Inches(0.2), y + Inches(0.65), card_w - Inches(0.4), Inches(1.4),
                     short_desc, font_size=9, font_color=style["text_gray"],
                     font_name=style["font"])


def build_projects_slide(prs, data, style):
    """Slide 5: Featured Projects"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    create_slide_bg(slide, style["text_white"])

    add_text_box(slide, Inches(0.8), Inches(0.4), Inches(3), Inches(0.3),
                 "FEATURED PROJECTS", font_size=11, font_color=style["accent"], bold=True,
                 font_name=style["font"])

    projects = []
    for i in range(1, 5):
        title = data.get(f"project_{i}_title", "")
        cat = data.get(f"project_{i}_category", "")
        desc = data.get(f"project_{i}_description", "")
        if title:
            projects.append((title, cat, desc))

    card_w = Inches(4.2)
    card_h = Inches(2.2)
    positions = [
        (Inches(0.8), Inches(1.0)),
        (Inches(5.2), Inches(1.0)),
        (Inches(0.8), Inches(3.4)),
        (Inches(5.2), Inches(3.4)),
    ]

    for idx, (title, cat, desc) in enumerate(projects[:4]):
        if idx >= len(positions):
            break
        x, y = positions[idx]

        # Card bg
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, card_w, card_h)
        card.fill.solid()
        card.fill.fore_color.rgb = style["bg_light"]
        card.line.fill.background()

        # Left accent bar
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Pt(4), card_h)
        bar.fill.solid()
        bar.fill.fore_color.rgb = style["accent"]
        bar.line.fill.background()

        # Category
        add_text_box(slide, x + Inches(0.3), y + Inches(0.2), card_w - Inches(0.5), Inches(0.3),
                     cat.upper(), font_size=9, font_color=style["accent"], bold=True,
                     font_name=style["font"])

        # Title
        add_text_box(slide, x + Inches(0.3), y + Inches(0.5), card_w - Inches(0.5), Inches(0.5),
                     title, font_size=14, font_color=style["text_dark"], bold=True,
                     font_name=style["font"])

        # Description
        short_desc = desc[:130] + "..." if len(desc) > 130 else desc
        add_text_box(slide, x + Inches(0.3), y + Inches(1.1), card_w - Inches(0.5), Inches(1.0),
                     short_desc, font_size=10, font_color=style["text_gray"],
                     font_name=style["font"])


def build_clients_slide(prs, data, style):
    """Slide 6: Clients & Testimonial"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    create_slide_bg(slide, style["bg_light"])

    add_text_box(slide, Inches(0.8), Inches(0.4), Inches(3), Inches(0.3),
                 "OUR CLIENTS", font_size=11, font_color=style["accent"], bold=True,
                 font_name=style["font"])

    # Client logos row
    clients = [data.get(f"client_{i}_name", "") for i in range(1, 7)]
    box_w = Inches(1.4)
    start_x = Inches(0.8)
    gap = Inches(0.12)

    for i, name in enumerate(clients):
        if not name:
            continue
        x = start_x + i * (box_w + gap)
        add_shape_with_text(slide, x, Inches(1.0), box_w, Inches(0.7),
                            name, font_size=10, font_color=style["text_gray"],
                            bold=True, alignment=PP_ALIGN.CENTER,
                            fill_color=style["text_white"], font_name=style["font"])

    # Testimonial
    add_shape_with_text(slide, Inches(1.5), Inches(2.5), Inches(7.0), Inches(2.5),
                        f'"{data["testimonial_text"]}"',
                        font_size=14, font_color=style["text_dark"],
                        alignment=PP_ALIGN.CENTER, fill_color=style["text_white"],
                        font_name=style["font"])

    add_text_box(slide, Inches(1.5), Inches(5.0), Inches(7.0), Inches(0.3),
                 data["testimonial_author"], font_size=12,
                 font_color=style["accent"], bold=True,
                 alignment=PP_ALIGN.CENTER, font_name=style["font"])

    add_text_box(slide, Inches(1.5), Inches(5.3), Inches(7.0), Inches(0.3),
                 data["testimonial_position"], font_size=10,
                 font_color=style["text_gray"],
                 alignment=PP_ALIGN.CENTER, font_name=style["font"])


def build_contact_slide(prs, data, style):
    """Slide 7: Contact"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    create_slide_bg(slide, style["bg_dark"])

    add_text_box(slide, Inches(0.8), Inches(0.8), Inches(3), Inches(0.3),
                 "CONTACT US", font_size=11, font_color=style["accent"], bold=True,
                 font_name=style["font"])

    add_text_box(slide, Inches(0.8), Inches(1.3), Inches(8.4), Inches(0.6),
                 "Let's Work Together",
                 font_size=32, font_color=style["text_white"], bold=True,
                 font_name=style["font"])

    contact_items = [
        ("Address", data["contact_address"]),
        ("Phone", data["contact_phone"]),
        ("Email", data["contact_email"]),
    ]

    for i, (label, value) in enumerate(contact_items):
        y = Inches(2.5) + Inches(i * 0.9)
        add_text_box(slide, Inches(0.8), y, Inches(2), Inches(0.3),
                     label.upper(), font_size=10, font_color=style["accent"], bold=True,
                     font_name=style["font"])
        add_text_box(slide, Inches(0.8), y + Inches(0.3), Inches(8), Inches(0.4),
                     value, font_size=13, font_color=style["text_white"],
                     font_name=style["font"])

    # Footer
    add_text_box(slide, Inches(0.8), Inches(6.5), Inches(8.4), Inches(0.3),
                 f"© {data['current_year']} {data['company_name']}. All rights reserved.",
                 font_size=9, font_color=style["text_gray"],
                 alignment=PP_ALIGN.CENTER, font_name=style["font"])


def generate_pptx(data: dict, style_key: str, output_path: str):
    """Generate a complete PPTX presentation."""
    style = STYLES[style_key]

    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    build_title_slide(prs, data, style)
    build_about_slide(prs, data, style)
    build_vision_mission_slide(prs, data, style)
    build_services_slide(prs, data, style)
    build_projects_slide(prs, data, style)
    build_clients_slide(prs, data, style)
    build_contact_slide(prs, data, style)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    prs.save(output_path)
    print(f"  [PPTX] Generated: {output_path}")
    return output_path


def generate_all_pptx(data_path: str, output_dir: str):
    """Generate PPTX for all styles."""
    data = load_data(data_path)

    style_map = {
        "corporate": "template-1-corporate",
        "construction": "template-2-construction",
        "startup": "template-3-startup",
        "creative": "template-4-creative",
        "minimalist": "template-5-minimalist",
        "healthcare": "template-6-healthcare",
        "restaurant": "template-7-restaurant",
        "education": "template-8-education",
        "realestate": "template-9-realestate",
        "technology": "template-10-technology",
    }

    generated = []
    for style_key, file_prefix in style_map.items():
        out_path = os.path.join(output_dir, f"{file_prefix}.pptx")
        try:
            generate_pptx(data, style_key, out_path)
            generated.append(out_path)
        except Exception as e:
            print(f"  [PPTX] ERROR generating {style_key}: {e}")

    return generated


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    data_path = os.path.join(base_dir, "generator", "sample_data.json")
    output_dir = os.path.join(base_dir, "output")

    print("\n=== Generating PPTX Files ===\n")
    generate_all_pptx(data_path, output_dir)
    print("\nDone!")
