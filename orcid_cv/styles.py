import os
import logging
from typing import Dict, Any, List, Tuple
from reportlab.platypus import Paragraph, Table, Spacer, Image
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter

logger = logging.getLogger("orcid_cv")


class BaseStyleRenderer:
    """Abstract base class for CV style renderers."""
    def __init__(self, config: Dict[str, Any]):
        self.config = config

    def get_column_widths(self, section_type: str) -> List[float]:
        raise NotImplementedError()

    def _plain_cell_style(self) -> List[Tuple[Any, ...]]:
        """
        Optional "plain_cell_style": the name of a ParagraphStyle in the config
        whose font, size and leading are applied to plain-string table cells
        (funding lines, review counts and the empty row above heading rules).
        Without it reportlab's table default, Helvetica 10pt, is used.
        """
        name = self.config.get("plain_cell_style")
        if not name:
            return []
        ps = self.config[name]
        return [
            ("FONTNAME", (0, 0), (-1, -1), ps.fontName),
            ("FONTSIZE", (0, 0), (-1, -1), ps.fontSize),
            ("LEADING", (0, 0), (-1, -1), ps.leading),
        ]

    def _heading_rule_color(self) -> Any:
        """Optional "heading_rule_color" (hex string); gray when not set."""
        color = self.config.get("heading_rule_color")
        return colors.HexColor(color) if color else colors.gray

    def _heading_table_style(self) -> List[Tuple[Any, ...]]:
        """
        Shared styles for the two rows that carry a section heading and its rule.
        The rule is drawn at the bottom of the empty row below the heading, so
        trimming that row's bottom padding lifts the rule closer to the text.
        """
        return [
            ("SPAN", (0, 0), (-1, 0)),
            (
                "LINEBELOW",
                (0, 1),
                (-1, 1),
                self.config["heading_rule_width"],
                self._heading_rule_color(),
            ),
            ("TOPPADDING", (0, 1), (-1, 1), 0),
            ("BOTTOMPADDING", (0, 1), (-1, 1), self.config["heading_rule_padding"]),
        ]

    def _item_line_gap_style(self, head_row: int) -> List[Tuple[Any, ...]]:
        """
        Optional gap between an item's title row and the body row below it, set
        by the config's "item_line_gap" (total points, split across the two
        rows' paddings). Without the key, reportlab's default padding is kept.
        """
        gap = self.config.get("item_line_gap")
        if gap is None:
            return []
        return [
            ("BOTTOMPADDING", (0, head_row), (-1, head_row), gap / 2),
            ("TOPPADDING", (0, head_row + 1), (-1, head_row + 1), gap / 2),
        ]

    def make_affiliation_table(
        self, affiliation: Dict[str, Any], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        raise NotImplementedError()

    def make_work_body(self, work: Dict[str, Any]) -> Paragraph:
        """
        Builds the body paragraph of a publication (journal, link, then the
        author list) that `make_work_table` places under the title.
        """
        from orcid_cv.content import join_authors

        author_cat = join_authors(work["authors"], bold=lambda name: f"<b>{name}</b>")

        # Process DOI/link
        link = work["link"]
        if link is None:
            work_str = work["journal"]
        else:
            anchor = (
                f'<link href="{link["url"]}">{link["prefix"]}'
                f'<u>{link["label"]} </u></link>'
            )
            work_str = f'{work["journal"]}, {anchor}'

        if work["subtitle"]:
            work_str = f'{work_str}, {work["subtitle"]}'

        return Paragraph(
            f"{work_str}<br/>{author_cat}", style=self.config["item_body_style"]
        )

    def make_work_table(
        self, work_title: str, work_body: Paragraph, work_date: str, section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        raise NotImplementedError()

    def make_funding_table(
        self, fund: Dict[str, Any], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        raise NotImplementedError()

    def make_review_table(
        self, r: Tuple[str, int, str, int], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        raise NotImplementedError()

    def add_person_section(self, elements: List[Any], orcid_dict: Dict[str, Any]) -> None:
        raise NotImplementedError()


class GreensponDefaultRenderer(BaseStyleRenderer):
    """Renderer implementation for the 'greenspon-default' CV style."""
    
    def get_column_widths(self, section_type: str) -> List[float]:
        ratio = 1.0
        table_width = int(self.config["pagesize"][0] - (self.config["margin"] * 2))
        
        if section_type == "work":
            ratio = 7.0
        elif section_type == "affiliation":
            ratio = 6.0
        elif section_type == "person":
            ratio = 3.5
        elif section_type == "review":
            ratio = 2.0
        else:
            raise ValueError(f"Unknown section type: {section_type}")

        right_col_width = round(table_width / ratio)
        return [table_width - right_col_width, right_col_width]

    def make_affiliation_table(
        self, affiliation: Dict[str, Any], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        # Service entries do not always carry a department, so only join the
        # parts that are actually present.
        body = ", ".join(
            p
            for p in (
                affiliation.get("organization", ""),
                affiliation.get("department", ""),
            )
            if p
        )
        affiliation_head = [
            Paragraph(affiliation["role"], style=self.config["item_title_style"]),
            Paragraph(affiliation["date_range"], style=self.config["item_date_style"]),
        ]
        affiliation_body = [
            Paragraph(body, style=self.config["item_body_style"]),
            "",
        ]
        if section_heading == "":
            table_data = [affiliation_head, affiliation_body]
            table_style = [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("NOSPLIT", (0, 0), (-1, -1)),
            ] + self._item_line_gap_style(0)
        else:
            table_data = [
                [Paragraph(section_heading, style=self.config["section_style"]), ""],
                ["", ""],
                affiliation_head,
                affiliation_body,
            ]
            table_style = self._heading_table_style() + [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("NOSPLIT", (0, 0), (-1, -1)),
            ] + self._item_line_gap_style(2)
        return table_data, table_style + self._plain_cell_style()

    def make_work_table(
        self, work_title: str, work_body: Paragraph, work_date: str, section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        if section_heading == "":
            table_data = [
                [
                    Paragraph(work_title, style=self.config["item_title_style"]),
                    Paragraph(str(work_date), style=self.config["item_date_style"]),
                ],
                [work_body, ""],
            ]
            table_style = [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("NOSPLIT", (0, 0), (-1, -1)),
            ] + self._item_line_gap_style(0)
        else:
            table_data = [
                [Paragraph(section_heading, style=self.config["section_style"]), ""],
                ["", ""],
                [
                    Paragraph(work_title, style=self.config["item_title_style"]),
                    Paragraph(str(work_date), style=self.config["item_date_style"]),
                ],
                [work_body, ""],
            ]
            table_style = self._heading_table_style() + [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("NOSPLIT", (0, 0), (-1, -1)),
            ] + self._item_line_gap_style(2)
        return table_data, table_style + self._plain_cell_style()

    def make_funding_table(
        self, fund: Dict[str, Any], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        fund_head = [
            Paragraph(fund["title"], style=self.config["item_title_style"]),
            Paragraph(fund["start_year"], style=self.config["item_date_style"]),
        ]
        fund_body = [
            f"{fund['org']}, {fund['id']}",
            Paragraph(fund["role"], style=self.config["item_misc_style"]),
        ]
        if section_heading == "":
            table_data = [fund_head, fund_body]
            table_style = [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("NOSPLIT", (0, 0), (-1, -1)),
            ] + self._item_line_gap_style(0)
        else:
            table_data = [
                [Paragraph(section_heading, style=self.config["section_style"]), ""],
                ["", ""],
                fund_head,
                fund_body,
            ]
            table_style = self._heading_table_style() + [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("NOSPLIT", (0, 0), (-1, -1)),
            ] + self._item_line_gap_style(2)
        return table_data, table_style + self._plain_cell_style()

    def make_review_table(
        self, r: Tuple[str, int, str, int], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        rev_body1 = f"{r[0]}, {r[1]} reviews" if r[1] > 1 else f"{r[0]}, 1 review"
        
        if r[3] == 0:
            rev_body2 = ""
        else:
            rev_body2 = f"{r[2]}, {r[3]} reviews" if r[3] > 1 else f"{r[2]}, 1 review"

        if section_heading == "":
            table_data = [[rev_body1, rev_body2]]
            table_style = [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("NOSPLIT", (0, 0), (-1, -1)),
                ("HALIGN", (0, 0), (-1, -1), "LEFT"),
            ]
        else:
            table_data = [
                [Paragraph(section_heading, style=self.config["section_style"]), ""],
                ["", ""],
                [rev_body1, rev_body2],
            ]
            table_style = self._heading_table_style() + [
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("NOSPLIT", (0, 0), (-1, -1)),
                ("HALIGN", (0, 0), (-1, -1), "LEFT"),
            ]
        return table_data, table_style + self._plain_cell_style()

    def add_person_section(self, elements: List[Any], orcid_dict: Dict[str, Any]) -> None:
        from orcid_cv.utils import dict_to_list
        from orcid_cv.builder import process_external_links
        
        column_widths = self.get_column_widths("person")
        info = dict_to_list(orcid_dict["employment"])
        
        try:
            info = sorted(info, key=lambda v: int(v.get("start_date", 0)), reverse=True)
        except (ValueError, TypeError):
            pass
            
        fullname = orcid_dict["personal"]["fullname"]
        
        if info:
            current_role = info[0].get("role", "")
            current_org = info[0].get("organization", "")
            person_summary = f"<br/>{current_role}<br/>{current_org}<br/>{orcid_dict['personal']['email']}"
        else:
            person_summary = f"<br/>{orcid_dict['personal']['email']}"
            
        table_data = [
            [
                Paragraph(fullname, style=self.config["person_title_style"]),
                Paragraph(person_summary, style=self.config["person_summary_style"]),
            ]
        ]
        table_style = [
            ("NOSPLIT", (0, 0), (-1, -1)),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ]
        
        t = Table(table_data, colWidths=column_widths)
        t.setStyle(table_style)
        elements.append(t)
        elements.append(Spacer(0, -15))

        # Add links
        link_list = process_external_links(orcid_dict["personal"]["links"])
        if link_list:
            t = Table([link_list], colWidths=[20] * len(link_list), hAlign="LEFT")
            t.setStyle(table_style)
            elements.append(t)
            
        elements.append(Spacer(0, self.config["item_spacing"]))


def _xml(text: Any) -> str:
    """Escapes plain text for use inside reportlab paragraph markup."""
    from xml.sax.saxutils import escape as xml_escape

    return xml_escape("" if text is None else str(text))


def _sentence(text: str) -> str:
    """Ends text with a full stop unless it already ends in punctuation."""
    text = text.rstrip()
    return text if not text or text[-1] in ".?!" else text + "."


class AcademicRenderer(BaseStyleRenderer):
    """
    Renderer for the 'academic-serif' style: a centered header, section
    headings with a rule running out to the margin, dates in a narrow left
    column, and publications set as reference-list citations.
    """

    def _text_width(self) -> float:
        return self.config["pagesize"][0] - 2 * self.config["margin"]

    def get_column_widths(self, section_type: str) -> List[float]:
        width = self._text_width()
        gutter = self.config["date_gutter"]
        if section_type in ("affiliation", "work"):
            return [gutter, width - gutter]
        if section_type == "review":
            half = (width - gutter) / 2
            return [gutter, half, half]
        if section_type == "person":
            return [width]
        raise ValueError(f"Unknown section type: {section_type}")

    def _heading_flowable(self, heading: str) -> Table:
        """Uppercase heading text followed by a rule out to the right margin."""
        from reportlab.pdfbase.pdfmetrics import stringWidth
        from reportlab.platypus.flowables import HRFlowable

        ps = self.config["section_style"]
        label = heading.upper()
        label_width = stringWidth(label, ps.fontName, ps.fontSize) + 6
        rule = HRFlowable(
            width="100%",
            thickness=self.config["heading_rule_width"],
            color=self._heading_rule_color(),
            spaceBefore=0,
            spaceAfter=0,
        )
        t = Table(
            [[Paragraph(_xml(label), ps), rule]],
            colWidths=[label_width, self._text_width() - label_width],
        )
        t.setStyle(
            [
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]
        )
        return t

    def _entry_table(
        self, rows: List[List[Any]], section_heading: str
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        """
        Wraps entry rows (date column first) in the shared table style, with
        the section heading as a spanned first row when one is given.
        """
        pad = self.config["item_line_gap"] / 2
        style: List[Tuple[Any, ...]] = [
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("NOSPLIT", (0, 0), (-1, -1)),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (-1, 0), (-1, -1), 0),
            ("TOPPADDING", (0, 0), (-1, -1), pad),
            ("BOTTOMPADDING", (0, 0), (-1, -1), pad),
        ]
        if section_heading:
            ncols = len(rows[0])
            rows = [[self._heading_flowable(section_heading)] + [""] * (ncols - 1)] + rows
            style += [
                ("SPAN", (0, 0), (-1, 0)),
                ("TOPPADDING", (0, 0), (-1, 0), self.config["section_gap"]),
                ("BOTTOMPADDING", (0, 0), (-1, 0), self.config["heading_body_gap"]),
            ]
        return rows, style + self._plain_cell_style()

    def _date(self, text: Any) -> Paragraph:
        return Paragraph(_xml(text), style=self.config["item_date_style"])

    def _body(self, markup: str) -> Paragraph:
        return Paragraph(markup, style=self.config["item_body_style"])

    def make_affiliation_table(
        self, affiliation: Dict[str, Any], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        place = ", ".join(
            _xml(p)
            for p in (affiliation.get("organization", ""), affiliation.get("department", ""))
            if p
        )
        markup = f"<b>{_xml(affiliation['role'])}</b>"
        if place:
            markup += f", {place}"
        rows = [[self._date(affiliation["date_range"]), self._body(markup)]]
        return self._entry_table(rows, section_heading)

    def make_work_body(self, work: Dict[str, Any]) -> Paragraph:
        """Sets a publication as a citation: authors. Title. Journal. Link."""
        from orcid_cv.content import join_authors

        authors = join_authors(
            work["authors"], bold=lambda name: f"<b>{_xml(name)}</b>", plain=_xml
        )
        parts = []
        if authors:
            parts.append(_sentence(authors))
        # A leading "*" marks a selected work; make_work_table shows it by the date
        parts.append(_sentence(_xml(work["title"].lstrip("*"))))
        venue = _xml(work["journal"])
        if work["subtitle"]:
            venue = f"{venue}, {_xml(work['subtitle'])}" if venue else _xml(work["subtitle"])
        if venue:
            parts.append(f"<i>{_sentence(venue)}</i>")
        link = work["link"]
        if link:
            parts.append(
                f'<link href="{_xml(link["url"])}">{_xml(link["prefix"])}'
                f'<u>{_xml(link["label"])}</u></link>'
            )
        return self._body(" ".join(parts))

    def make_work_table(
        self, work_title: str, work_body: Paragraph, work_date: str, section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        # The title is already part of the citation built by make_work_body. A
        # selected work ("*" before its title) gets its marker by the date, away
        # from the equal-contribution asterisks in the author list.
        date = self._date(work_date)
        if work_title.startswith("*"):
            date = Paragraph(
                f"{_xml(work_date)} <b>*</b>", style=self.config["item_date_style"]
            )
        rows = [[date, work_body]]
        return self._entry_table(rows, section_heading)

    def make_funding_table(
        self, fund: Dict[str, Any], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        source = ", ".join(_xml(p) for p in (fund.get("org", ""), fund.get("id", "")) if p)
        markup = _sentence(f"<b>{_xml(fund['title'])}</b>")
        if source:
            markup += f" {_sentence(source)}"
        if fund.get("role"):
            markup += f" <i>Role: {_xml(fund['role'])}</i>"
        rows = [[self._date(fund["start_year"]), self._body(markup)]]
        return self._entry_table(rows, section_heading)

    def make_review_table(
        self, r: Tuple[str, int, str, int], section_heading: str = ""
    ) -> Tuple[List[List[Any]], List[Tuple[Any, ...]]]:
        from orcid_cv.content import format_review

        rows = [
            [
                "",
                self._body(_xml(format_review(r[0], r[1]))),
                self._body(_xml(format_review(r[2], r[3]))),
            ]
        ]
        return self._entry_table(rows, section_heading)

    def add_person_section(self, elements: List[Any], orcid_dict: Dict[str, Any]) -> None:
        from orcid_cv.builder import process_external_links
        from orcid_cv.content import prepare_person

        person = prepare_person(orcid_dict)
        elements.append(Paragraph(_xml(person["fullname"]), self.config["person_title_style"]))
        details = [person.get(k, "") for k in ("role", "organization", "email")]
        contact = " \u00b7 ".join(_xml(d) for d in details if d)
        if contact:
            elements.append(Spacer(0, self.config["person_gap"]))
            elements.append(Paragraph(contact, self.config["person_summary_style"]))

        link_list = process_external_links(person["links"])
        if link_list:
            elements.append(Spacer(0, self.config["person_gap"]))
            t = Table([link_list], colWidths=[20] * len(link_list), hAlign="CENTER")
            t.setStyle(
                [
                    ("LEFTPADDING", (0, 0), (-1, -1), 2),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 2),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]
            )
            elements.append(t)
