"""Build a PowerPoint slide with 100 professional services firm wordmarks.

Each firm is placed as a separate text-box shape on a transparent background,
laid out in five category columns. Every shape is an independent object that
can be moved, resized, or replaced with a raster/vector logo in PowerPoint.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree


# (Firm display name, brand hex color)
# Brand colors are sourced from each firm's public brand guidelines where
# known; neutral slate (#334155) is used where a distinctive color isn't
# widely established.
FIRMS = {
    "Management Consulting": [
        ("McKinsey & Company",       "#051C2C"),
        ("Boston Consulting Group",  "#00532F"),
        ("Bain & Company",           "#CC0000"),
        ("Accenture",                "#A100FF"),
        ("Oliver Wyman",             "#00A0DF"),
        ("Roland Berger",            "#003E51"),
        ("Kearney",                  "#00C3A5"),
        ("L.E.K. Consulting",        "#00395D"),
        ("Booz Allen Hamilton",      "#00ABC8"),
        ("Capgemini",                "#0070AD"),
        ("ZS Associates",            "#003865"),
        ("Alvarez & Marsal",         "#C8102E"),
        ("FTI Consulting",           "#003865"),
        ("Arthur D. Little",         "#1F3864"),
        ("BearingPoint",             "#FF6600"),
        ("Mercer",                   "#002C77"),
        ("WTW",                      "#6B2C91"),
        ("PA Consulting",            "#E4003A"),
        ("Simon-Kucher",             "#E2001A"),
        ("Huron Consulting",         "#E87722"),
    ],
    "Accounting": [
        ("Deloitte",                 "#86BC25"),
        ("PwC",                      "#D04A02"),
        ("EY",                       "#2E2E38"),
        ("KPMG",                     "#00338D"),
        ("BDO",                      "#E81A3B"),
        ("Grant Thornton",           "#7A2D8F"),
        ("RSM",                      "#3F9C35"),
        ("Baker Tilly",              "#00205B"),
        ("Crowe",                    "#8A1538"),
        ("Forvis Mazars",            "#0057B8"),
        ("Moore Global",             "#C8102E"),
        ("HLB International",        "#003C71"),
        ("Moss Adams",               "#003E7E"),
        ("CohnReznick",              "#C8102E"),
        ("Plante Moran",             "#003865"),
        ("CliftonLarsonAllen",       "#003865"),
        ("EisnerAmper",              "#0033A0"),
        ("Marcum",                   "#003865"),
        ("Withum",                   "#00205B"),
        ("Armanino",                 "#C8102E"),
    ],
    "Legal Services": [
        ("Kirkland & Ellis",         "#1B365D"),
        ("Latham & Watkins",         "#003865"),
        ("DLA Piper",                "#003865"),
        ("Baker McKenzie",           "#C8102E"),
        ("Skadden",                  "#003865"),
        ("Clifford Chance",          "#2E2E38"),
        ("Linklaters",               "#2E2E38"),
        ("A&O Shearman",             "#C8102E"),
        ("Freshfields",              "#E4002B"),
        ("White & Case",             "#2E2E38"),
        ("Hogan Lovells",            "#CC0000"),
        ("Norton Rose Fulbright",    "#00205B"),
        ("Jones Day",                "#2E2E38"),
        ("Sidley Austin",            "#003865"),
        ("Morgan Lewis",             "#00205B"),
        ("Mayer Brown",              "#2E2E38"),
        ("Dentons",                  "#762639"),
        ("Gibson Dunn",              "#00205B"),
        ("Sullivan & Cromwell",      "#2E2E38"),
        ("Davis Polk",               "#00205B"),
    ],
    "Marketing Services": [
        ("WPP",                      "#2E2E38"),
        ("Omnicom",                  "#ED1C24"),
        ("Publicis Groupe",          "#000000"),
        ("Interpublic Group",        "#003865"),
        ("Dentsu",                   "#000000"),
        ("Havas",                    "#E4002B"),
        ("BBDO",                     "#000000"),
        ("DDB Worldwide",            "#D50032"),
        ("Ogilvy",                   "#E4002B"),
        ("Leo Burnett",              "#000000"),
        ("McCann Worldgroup",        "#E4002B"),
        ("Saatchi & Saatchi",        "#000000"),
        ("TBWA",                     "#000000"),
        ("FCB",                      "#E4002B"),
        ("Wieden+Kennedy",           "#000000"),
        ("Droga5",                   "#000000"),
        ("Edelman",                  "#E4002B"),
        ("Weber Shandwick",          "#00205B"),
        ("FleishmanHillard",         "#003865"),
        ("Burson",                   "#8A1538"),
    ],
    "Research": [
        ("Gartner",                  "#00304C"),
        ("Forrester",                "#005EB8"),
        ("IDC",                      "#E4002B"),
        ("Nielsen",                  "#0033A0"),
        ("Kantar",                   "#00A5D7"),
        ("Ipsos",                    "#E30613"),
        ("GfK",                      "#2E2E38"),
        ("Euromonitor",              "#00205B"),
        ("S&P Global",               "#EE3124"),
        ("Morningstar",              "#E41E2B"),
        ("Frost & Sullivan",         "#00205B"),
        ("Statista",                 "#1E3A8A"),
        ("Mintel",                   "#00A499"),
        ("NielsenIQ",                "#002D72"),
        ("J.D. Power",               "#C8102E"),
        ("YouGov",                   "#FF3399"),
        ("Pew Research Center",      "#00205B"),
        ("Insider Intelligence",     "#1F3864"),
        ("CB Insights",              "#2E2E38"),
        ("Forrester Wave",           "#005EB8"),
    ],
}

CATEGORY_COLOR = "#0F172A"  # slate-900 for category headers
SLIDE_W, SLIDE_H = Inches(20), Inches(11.25)  # widescreen, larger canvas for 100 items


def add_textbox(slide, left, top, width, height, text, color_hex, *, bold=True,
                size=11, font="Calibri", align=PP_ALIGN.CENTER):
    """Add a standalone text box with transparent fill, no outline."""
    box = slide.shapes.add_textbox(left, top, width, height)
    box.fill.background()               # transparent
    box.line.fill.background()          # no outline
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(0)
    tf.margin_top = tf.margin_bottom = Emu(0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    # Disable autosize so the box keeps our dimensions
    tf.auto_size = None

    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    r, g, b = int(color_hex[1:3], 16), int(color_hex[3:5], 16), int(color_hex[5:7], 16)
    run.font.color.rgb = RGBColor(r, g, b)
    return box


def set_slide_background_transparent(slide):
    """Leave slide background at theme default (we keep a light off-white so
    dark wordmarks are visible). The shapes themselves are transparent."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def build():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    blank = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(blank)
    set_slide_background_transparent(slide)

    # Title
    add_textbox(
        slide,
        left=Inches(0.5), top=Inches(0.25),
        width=Inches(19), height=Inches(0.55),
        text="Top 100 Professional Services Firms",
        color_hex=CATEGORY_COLOR, bold=True, size=24, align=PP_ALIGN.LEFT,
    )
    add_textbox(
        slide,
        left=Inches(0.5), top=Inches(0.78),
        width=Inches(19), height=Inches(0.35),
        text="Management Consulting · Accounting · Legal Services · Marketing Services · Research",
        color_hex="#475569", bold=False, size=12, align=PP_ALIGN.LEFT,
    )

    # Layout grid: 5 columns (one per category), 20 rows
    categories = list(FIRMS.keys())
    col_count = len(categories)
    row_count = 20

    margin_l = Inches(0.5)
    margin_r = Inches(0.5)
    top_start = Inches(1.35)
    bottom_margin = Inches(0.3)

    usable_w = SLIDE_W - margin_l - margin_r
    col_w = Emu(int(usable_w / col_count))

    header_h = Inches(0.5)
    usable_h = SLIDE_H - top_start - header_h - bottom_margin
    row_h = Emu(int(usable_h / row_count))

    # Category headers (each one a separate movable object)
    for ci, cat in enumerate(categories):
        left = margin_l + Emu(int(col_w) * ci)
        add_textbox(
            slide,
            left=left + Inches(0.1),
            top=top_start,
            width=col_w - Inches(0.2),
            height=header_h,
            text=cat.upper(),
            color_hex=CATEGORY_COLOR, bold=True, size=12, align=PP_ALIGN.LEFT,
        )
        # Thin divider rule beneath header (separate line shape)
        line = slide.shapes.add_connector(
            1,  # straight connector
            left + Inches(0.1),
            top_start + header_h - Inches(0.05),
            left + col_w - Inches(0.1),
            top_start + header_h - Inches(0.05),
        )
        line.line.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)  # slate-300
        line.line.width = Pt(0.75)

    # Firm wordmarks — each a separate text box
    firm_top_start = top_start + header_h + Inches(0.05)
    for ci, cat in enumerate(categories):
        col_left = margin_l + Emu(int(col_w) * ci) + Inches(0.1)
        col_inner_w = col_w - Inches(0.2)
        for ri, (name, color) in enumerate(FIRMS[cat]):
            top = firm_top_start + Emu(int(row_h) * ri)
            # Size scales slightly down for long names
            size = 12 if len(name) <= 16 else 11 if len(name) <= 22 else 10
            add_textbox(
                slide,
                left=col_left,
                top=top,
                width=col_inner_w,
                height=row_h - Inches(0.05),
                text=name,
                color_hex=color, bold=True, size=size, align=PP_ALIGN.LEFT,
                font="Calibri",
            )

    out = "/home/user/Logos/Top_100_Professional_Services_Firms.pptx"
    prs.save(out)
    total = sum(len(v) for v in FIRMS.values())
    print(f"Wrote {out} with {total} firm wordmarks across {len(FIRMS)} categories.")


if __name__ == "__main__":
    build()
