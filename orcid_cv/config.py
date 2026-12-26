from typing import Dict, Any

# Backends able to turn a style config into a PDF
BACKENDS = ("reportlab", "typst")


def make_document_config(style: str, backend: str = "reportlab") -> Dict[str, Any]:
    """
    Returns a style configuration dictionary for the specified style name and
    rendering backend ('reportlab' or 'typst').
    Raises ValueError if the style or backend is invalid.
    """
    backend = backend.lower()
    if backend not in BACKENDS:
        raise ValueError(f"Invalid backend: {backend}. Choose one of {BACKENDS}.")

    if backend == "typst":
        return _make_typst_config(style)
    return _make_reportlab_config(style)


def _make_reportlab_config(style: str) -> Dict[str, Any]:
    """Builds the config for the reportlab backend (holds ParagraphStyle objects)."""
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.enums import TA_LEFT, TA_RIGHT
    from reportlab.lib.styles import ParagraphStyle

    config: Dict[str, Any] = {}
    if style.lower() == "greenspon-default":
        config = {
            "style": style.lower(),
            "backend": "reportlab",
            "pagesize": letter,
            "margin": 40,
            "item_spacing": 5,
            # Gap between a section heading and its rule: the rule is drawn at the
            # bottom of the empty row below the heading, whose other padding is
            # zeroed, so this is the only thing holding the rule down.
            "heading_rule_width": 2,
            "heading_rule_padding": 2,
            "page_footer": False,
            "initalize_authors": True,
            "embolden_author": True,
            "initalize_primary_author": True,
            "person_title_style": ParagraphStyle(
                "PersonTitle", alignment=TA_LEFT, fontSize=22, fontName="Helvetica-Bold"
            ),
            "person_summary_style": ParagraphStyle(
                "PersonSummary", alignment=TA_RIGHT, fontSize=9, fontName="Helvetica"
            ),
            "section_style": ParagraphStyle(
                "SectionTitle",
                alignment=TA_LEFT,
                fontSize=18,
                fontName="Helvetica-Bold",
            ),
            "item_title_style": ParagraphStyle(
                "ItemTitle", alignment=TA_LEFT, fontSize=11, fontName="Helvetica-Bold"
            ),
            "item_date_style": ParagraphStyle(
                "ItemDate", alignment=TA_RIGHT, fontSize=9, fontName="Helvetica-Bold"
            ),
            "item_misc_style": ParagraphStyle(
                "ItemMisc", alignment=TA_RIGHT, fontSize=9, fontName="Helvetica"
            ),
            "item_body_style": ParagraphStyle(
                "ItemBody",
                alignment=TA_LEFT,
                fontSize=9,
                fontName="Helvetica",
                underlineWidth=1,
                underlineOffset="-0.1*F",
            ),
        }
        from orcid_cv.styles import GreensponDefaultRenderer

        config["renderer"] = GreensponDefaultRenderer(config)
    elif style.lower() == "greenspon-condensed":
        # Same look as greenspon-default, packed tighter: smaller margins, fonts,
        # leading and gaps. Built on the default config so the two stay in sync.
        config = _make_reportlab_config("greenspon-default")
        config.update(
            {
                "style": style.lower(),
                "margin": 28,
                "item_spacing": 2,
                "heading_rule_width": 1.5,
                "heading_rule_padding": 1,
                # Space between an item's title row and its body row (reportlab's
                # default cell padding gives 6pt).
                "item_line_gap": 1,
                # Plain-text cells (funding lines, review counts) use the body font
                # instead of reportlab's Helvetica 10pt table default.
                "plain_cell_style": "item_body_style",
                "footer_font_size": 8,
            }
        )
        # ParagraphStyle leading defaults to 12pt whatever the font size, so set
        # it explicitly or smaller fonts save no vertical space.
        for key, font_size, leading in (
            ("person_title_style", 18, 12),
            ("person_summary_style", 8, 9.5),
            ("section_style", 13, 11),
            ("item_title_style", 9.5, 11),
            ("item_date_style", 8, 9.5),
            ("item_misc_style", 8, 9.5),
            ("item_body_style", 8, 9.5),
        ):
            parent = config[key]
            config[key] = ParagraphStyle(
                parent.name + "Condensed",
                parent=parent,
                fontSize=font_size,
                leading=leading,
            )
        # The renderer holds this same dict, so it sees the overrides.
    elif style.lower() == "academic-serif":
        # A traditional academic layout: centered header, uppercase navy section
        # headings with a rule running out to the margin, dates in a narrow left
        # column and publications set as reference-list citations.
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_CENTER

        navy = "#1F3A5F"
        config = {
            "style": style.lower(),
            "backend": "reportlab",
            "pagesize": letter,
            "margin": 36,
            "item_spacing": 1.5,
            "item_line_gap": 1,
            "date_gutter": 58,
            "section_gap": 7,
            "heading_body_gap": 3,
            "person_gap": 3,
            "heading_rule_width": 0.6,
            "heading_rule_color": navy,
            "plain_cell_style": "item_body_style",
            "page_footer": False,
            "footer_font_name": "Times-Roman",
            "footer_font_size": 8.5,
            "initalize_authors": True,
            "embolden_author": True,
            "initalize_primary_author": True,
            "person_title_style": ParagraphStyle(
                "AcademicName",
                alignment=TA_CENTER,
                fontSize=20,
                leading=22,
                fontName="Times-Bold",
            ),
            "person_summary_style": ParagraphStyle(
                "AcademicContact",
                alignment=TA_CENTER,
                fontSize=9,
                leading=11,
                fontName="Times-Roman",
            ),
            "section_style": ParagraphStyle(
                "AcademicSection",
                alignment=TA_LEFT,
                fontSize=10.5,
                leading=12,
                fontName="Times-Bold",
                textColor=colors.HexColor(navy),
            ),
            # Unused by this layout's tables but kept so shared code finds them
            "item_title_style": ParagraphStyle(
                "AcademicTitle", alignment=TA_LEFT, fontSize=9, fontName="Times-Bold"
            ),
            "item_misc_style": ParagraphStyle(
                "AcademicMisc", alignment=TA_LEFT, fontSize=9, fontName="Times-Roman"
            ),
            "item_date_style": ParagraphStyle(
                "AcademicDate",
                alignment=TA_LEFT,
                fontSize=8.5,
                leading=10.5,
                fontName="Times-Roman",
                textColor=colors.HexColor("#555555"),
            ),
            "item_body_style": ParagraphStyle(
                "AcademicBody",
                alignment=TA_LEFT,
                fontSize=9,
                leading=10.5,
                fontName="Times-Roman",
                underlineWidth=0.5,
                underlineOffset="-0.1*F",
            ),
        }
        from orcid_cv.styles import AcademicRenderer

        config["renderer"] = AcademicRenderer(config)
    else:
        raise ValueError(f"Invalid style: {style}")

    return config


def _make_typst_config(style: str) -> Dict[str, Any]:
    """
    Builds the config for the typst backend. Unlike the reportlab config this is
    pure data: font sizes in points, font family preferences and spacing, which
    the typst renderers interpolate into markup.
    """
    config: Dict[str, Any] = {}
    if style.lower() == "greenspon-default":
        config = {
            "style": style.lower(),
            "backend": "typst",
            "paper": "us-letter",
            "margin": 40,
            "bottom_margin": 40,
            # Every gap in the document is explicit: par spacing is switched off so
            # these values are the only thing driving the vertical rhythm.
            "par_spacing": 0,
            "line_leading": 5.5,
            "item_spacing": 15,
            "review_row_spacing": 6,
            "section_spacing": 14,
            "cell_padding": 6,
            "page_footer": False,
            "footer_date": "",
            "initalize_authors": True,
            "embolden_author": True,
            "initalize_primary_author": True,
            # Helvetica is not installed on most machines; typst walks this list
            # and takes the first family it can find.
            "font_family": ("Helvetica", "Arial", "Liberation Sans", "Nimbus Sans"),
            "body_font_size": 9,
            "person_title_font_size": 22,
            "person_summary_font_size": 9,
            "person_summary_offset": 12,
            "section_font_size": 18,
            "item_title_font_size": 11,
            "item_date_font_size": 9,
            "item_misc_font_size": 9,
            "item_body_font_size": 9,
            "item_line_gap": 9,
            "heading_rule_gap": 14,
            "heading_rule_width": 2,
            "heading_body_gap": 3,
            "icon_size": 15,
            "icon_gap": 4,
            "icon_spacing": 5,
            "footer_font_size": 9,
            "footer_rule_width": 0.5,
            "footer_rule_gap": 10,
            "footer_gap": 2,
            "footer_descent": 20,
            "typst_assets": {},
        }
        from orcid_cv.typst_styles import GreensponDefaultTypstRenderer

        config["renderer"] = GreensponDefaultTypstRenderer(config)
    elif style.lower() == "greenspon-condensed":
        # Same look as greenspon-default, packed tighter. Built on the default
        # config (the renderer holds this same dict, so it sees the overrides).
        config = _make_typst_config("greenspon-default")
        config.update(
            {
                "style": style.lower(),
                "margin": 28,
                "bottom_margin": 28,
                "line_leading": 3.5,
                "item_spacing": 8,
                "review_row_spacing": 4,
                "section_spacing": 8,
                "cell_padding": 4,
                "body_font_size": 8,
                "person_title_font_size": 18,
                "person_summary_font_size": 8,
                "person_summary_offset": 9,
                "section_font_size": 13,
                "item_title_font_size": 9.5,
                "item_date_font_size": 8,
                "item_misc_font_size": 8,
                "item_body_font_size": 8,
                "item_line_gap": 3.5,
                "heading_rule_gap": 10,
                "heading_rule_width": 1.5,
                "heading_body_gap": 2,
                "icon_size": 12,
                "icon_gap": 3,
                "icon_spacing": 4,
                "footer_font_size": 8,
            }
        )
    elif style.lower() == "academic-serif":
        # Typst counterpart of the reportlab academic-serif style.
        navy = "#1F3A5F"
        config = _make_typst_config("greenspon-condensed")
        config.update(
            {
                "style": style.lower(),
                "margin": 36,
                "bottom_margin": 36,
                # Libertinus Serif ships with typst, so it is always available.
                "font_family": ("Times New Roman", "Libertinus Serif", "New Computer Modern"),
                "line_leading": 3.25,
                "cell_padding": 0,
                "item_spacing": 5,
                "review_row_spacing": 3.5,
                "section_spacing": 11,
                "body_font_size": 9,
                "person_title_font_size": 20,
                "person_summary_font_size": 9,
                "person_gap": 7,
                "section_font_size": 10.5,
                "section_color": navy,
                "item_date_font_size": 8.5,
                "item_body_font_size": 9,
                "date_gutter": 58,
                "date_color": "#555555",
                "heading_rule_width": 0.6,
                "heading_rule_color": navy,
                "heading_body_gap": 5,
                "footer_font_size": 8.5,
            }
        )
        from orcid_cv.typst_styles import AcademicTypstRenderer

        config["renderer"] = AcademicTypstRenderer(config)
    else:
        raise ValueError(f"Invalid style: {style}")

    return config
