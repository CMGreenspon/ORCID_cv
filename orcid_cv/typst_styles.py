"""
Typst style renderers.

These mirror the reportlab renderers in `orcid_cv.styles`, but instead of
returning table data and table styles they return snippets of Typst markup.
"""

import logging
from typing import Any, Dict, List, Optional, Tuple

from orcid_cv.content import Author, format_review, join_authors

logger = logging.getLogger("orcid_cv")


def escape(text: Any) -> str:
    """
    Wraps arbitrary text as a Typst string literal expression so that no
    character in the ORCID record can be mistaken for Typst markup.
    """
    s = "" if text is None else str(text)
    s = s.replace("\\", "\\\\").replace('"', '\\"')
    s = s.replace("\n", "\\n").replace("\r", "").replace("\t", "\\t")
    return f'#("{s}")'


def raw_str(text: Any) -> str:
    """Escapes text for use as a bare Typst string literal (e.g. a function argument)."""
    s = "" if text is None else str(text)
    s = s.replace("\\", "\\\\").replace('"', '\\"')
    s = s.replace("\n", "\\n").replace("\r", "").replace("\t", "\\t")
    return f'"{s}"'


class BaseTypstStyleRenderer:
    """Abstract base class for Typst CV style renderers."""

    def __init__(self, config: Dict[str, Any]):
        self.config = config

    def preamble(self, title: str = "", author: str = "") -> str:
        raise NotImplementedError()

    def section_heading(self, heading: str) -> str:
        raise NotImplementedError()

    def make_person_block(self, person: Dict[str, Any], icons: Dict[str, str]) -> str:
        raise NotImplementedError()

    def make_affiliation_block(self, affiliation: Dict[str, Any]) -> str:
        raise NotImplementedError()

    def make_work_block(self, work: Dict[str, Any]) -> str:
        raise NotImplementedError()

    def make_funding_block(self, fund: Dict[str, Any]) -> str:
        raise NotImplementedError()

    def make_review_block(
        self, row: Tuple[Tuple[str, int], Optional[Tuple[str, int]]]
    ) -> str:
        raise NotImplementedError()


class GreensponDefaultTypstRenderer(BaseTypstStyleRenderer):
    """Typst counterpart of `styles.GreensponDefaultRenderer`."""

    def _font(self) -> str:
        fonts = self.config["font_family"]
        return "(" + ", ".join(raw_str(f) for f in fonts) + ")"

    def _column_ratio(self, section_type: str) -> float:
        """Right-hand column width as a fraction of the text width."""
        if section_type == "work":
            return 7.0
        if section_type == "affiliation":
            return 6.0
        if section_type == "person":
            return 3.5
        if section_type == "review":
            return 2.0
        raise ValueError(f"Unknown section type: {section_type}")

    def _columns(self, section_type: str) -> str:
        right = round(100.0 / self._column_ratio(section_type), 4)
        return f"({100 - right}%, {right}%)"

    def pad(self, body: str) -> str:
        """Insets content by the cell padding so that only the rules run full width."""
        padding = self.config["cell_padding"]
        if not padding:
            return body
        return f"#pad(x: {padding}pt)[{body}]"

    def preamble(self, title: str = "", author: str = "") -> str:
        cfg = self.config
        footer = "none"
        if cfg.get("page_footer"):
            footer = (
                "context {\n"
                "    let total = counter(page).final().first()\n"
                "    block(width: 100%)[\n"
                f"      #line(length: 100%, stroke: {cfg['footer_rule_width']}pt + black)\n"
                f"      #v({cfg['footer_gap']}pt, weak: true)\n"
                "      #grid(columns: (50%, 50%), align: (left, right),\n"
                f"        text(size: {cfg['footer_font_size']}pt)[{escape(cfg['footer_date'])}],\n"
                f"        text(size: {cfg['footer_font_size']}pt)[Page #counter(page).display() of #total],\n"
                "      )\n"
                "    ]\n"
                "  }"
            )

        return "\n".join(
            [
                f"#set document(title: {raw_str(title)}, author: {raw_str(author)})",
                "#set page(",
                f"  paper: {raw_str(cfg['paper'])},",
                f"  margin: (x: {cfg['margin']}pt, top: {cfg['margin']}pt, "
                f"bottom: {cfg['bottom_margin']}pt),",
                f"  footer: {footer},",
                f"  footer-descent: {cfg['footer_descent']}pt,",
                ")",
                f"#set text(font: {self._font()}, size: {cfg['body_font_size']}pt, "
                "hyphenate: false)",
                # Absolute leading (like reportlab's) and no automatic block spacing,
                # so every gap in the CV comes from an explicit #v() below.
                f"#set par(leading: {cfg['line_leading']}pt, "
                f"spacing: {cfg['par_spacing']}pt, justify: false)",
                "",
                "// Layout helpers shared by every entry in this style",
                "#let cv-entry(left-body, right-body, columns) = grid(",
                "  columns: columns, align: (left + top, right + top),",
                "  left-body, right-body,",
                ")",
                "",
            ]
        )

    def section_heading(self, heading: str) -> str:
        cfg = self.config
        # Optional keys: "section_color" and "heading_rule_color" (hex strings)
        # and "section_uppercase"; without them headings are black, rules gray.
        text = escape(heading)
        if cfg.get("section_uppercase"):
            text = f"#upper[{text}]"
        fill = ""
        if cfg.get("section_color"):
            fill = f", fill: rgb({raw_str(cfg['section_color'])})"
        rule_color = "gray"
        if cfg.get("heading_rule_color"):
            rule_color = f"rgb({raw_str(cfg['heading_rule_color'])})"
        return "\n".join(
            [
                self.pad(
                    f"#text(size: {cfg['section_font_size']}pt, weight: \"bold\"{fill})"
                    f"[{text}]"
                ),
                f"#v({cfg['heading_rule_gap']}pt)",
                f"#line(length: 100%, stroke: {cfg['heading_rule_width']}pt + {rule_color})",
                f"#v({cfg['heading_body_gap']}pt)",
            ]
        )

    def _title_date_grid(self, title_markup: str, date: str, section_type: str) -> str:
        cfg = self.config
        left = (
            f"text(size: {cfg['item_title_font_size']}pt, weight: \"bold\")"
            f"[{title_markup}]"
        )
        right = (
            f"text(size: {cfg['item_date_font_size']}pt, weight: \"bold\")"
            f"[{escape(date)}]"
        )
        return f"#cv-entry({left}, {right}, {self._columns(section_type)})"

    def make_person_block(self, person: Dict[str, Any], icons: Dict[str, str]) -> str:
        cfg = self.config

        summary_lines = [
            person.get("role", ""),
            person.get("organization", ""),
            person.get("email", ""),
        ]
        summary = "#linebreak()".join(escape(line) for line in summary_lines if line)

        icon_markup = [
            f"box(link({raw_str(url)})"
            f"[#image({raw_str(name)}, width: {cfg['icon_size']}pt, "
            f"height: {cfg['icon_size']}pt)])"
            for name, url in icons.items()
        ]

        left_parts = [
            f"#text(size: {cfg['person_title_font_size']}pt, weight: \"bold\")"
            f"[{escape(person.get('fullname', ''))}]"
        ]
        if icon_markup:
            left_parts.append(f"#v({cfg['icon_gap']}pt)")
            left_parts.append(
                f"#stack(dir: ltr, spacing: {cfg['icon_spacing']}pt, "
                + ", ".join(icon_markup)
                + ")"
            )

        left = "[" + "".join(left_parts) + "]"
        right = (
            f"text(size: {cfg['person_summary_font_size']}pt)"
            f"[#v({cfg['person_summary_offset']}pt){summary}]"
        )
        return self.pad(f"#cv-entry({left}, {right}, {self._columns('person')})")

    def make_affiliation_block(self, affiliation: Dict[str, Any]) -> str:
        cfg = self.config
        organization = affiliation.get("organization", "")
        department = affiliation.get("department", "")
        body = ", ".join([p for p in (organization, department) if p])

        return "\n".join(
            [
                self._title_date_grid(
                    escape(affiliation.get("role", "")),
                    affiliation.get("date_range", ""),
                    "affiliation",
                ),
                f"#v({cfg['item_line_gap']}pt)",
                f"#text(size: {cfg['item_body_font_size']}pt)[{escape(body)}]",
            ]
        )

    def _work_body(self, work: Dict[str, Any]) -> str:
        """Renders the journal / link / author line(s) of a publication."""
        parts = [escape(work.get("journal", ""))]

        link = work.get("link")
        if link:
            label = f"{link['prefix']}#underline[{escape(link['label'])} ]"
            parts.append(f"#link({raw_str(link['url'])})[{label}]")

        if work.get("subtitle"):
            parts.append(escape(work["subtitle"]))

        first_line = ", ".join(p for p in parts if p)

        authors: List[Author] = work.get("authors", [])
        author_str = join_authors(
            authors,
            bold=lambda name: f"#strong[{escape(name)}]",
            plain=escape,
        )
        if author_str:
            return f"{first_line}#linebreak(){author_str}"
        return first_line

    def make_work_block(self, work: Dict[str, Any]) -> str:
        cfg = self.config
        return "\n".join(
            [
                self._title_date_grid(
                    escape(work.get("title", "")), work.get("date", ""), "work"
                ),
                f"#v({cfg['item_line_gap']}pt)",
                f"#text(size: {cfg['item_body_font_size']}pt)[{self._work_body(work)}]",
            ]
        )

    def make_funding_block(self, fund: Dict[str, Any]) -> str:
        cfg = self.config
        body = f"{fund.get('org', '')}, {fund.get('id', '')}"
        left = f"text(size: {cfg['item_body_font_size']}pt)[{escape(body)}]"
        right = f"text(size: {cfg['item_misc_font_size']}pt)[{escape(fund.get('role', ''))}]"

        return "\n".join(
            [
                self._title_date_grid(
                    escape(fund.get("title", "")),
                    fund.get("start_year", ""),
                    "affiliation",
                ),
                f"#v({cfg['item_line_gap']}pt)",
                f"#cv-entry({left}, {right}, {self._columns('affiliation')})",
            ]
        )

    def make_review_block(
        self, row: Tuple[Tuple[str, int], Optional[Tuple[str, int]]]
    ) -> str:
        cfg = self.config
        first, second = row
        left_text = format_review(*first)
        right_text = format_review(*second) if second else ""

        size = cfg["item_body_font_size"]
        left = f"text(size: {size}pt)[{escape(left_text)}]"
        right = f"text(size: {size}pt)[{escape(right_text)}]"
        return (
            f"#grid(columns: {self._columns('review')}, "
            f"align: (left + top, left + top), {left}, {right})"
        )


def _sentence(markup: str, text: str) -> str:
    """Appends a full stop to markup unless its plain text ends in punctuation."""
    text = (text or "").rstrip()
    return markup if not text or text[-1] in ".?!" else markup + "."


class AcademicTypstRenderer(GreensponDefaultTypstRenderer):
    """Typst counterpart of `styles.AcademicRenderer` (the 'academic-serif' style)."""

    def _color(self, key: str) -> str:
        return f"rgb({raw_str(self.config[key])})"

    def section_heading(self, heading: str) -> str:
        cfg = self.config
        label = (
            f"text(size: {cfg['section_font_size']}pt, weight: \"bold\", "
            f"fill: {self._color('section_color')})[#upper[{escape(heading)}]]"
        )
        rule = (
            f"line(length: 100%, stroke: {cfg['heading_rule_width']}pt "
            f"+ {self._color('heading_rule_color')})"
        )
        return "\n".join(
            [
                f"#grid(columns: (auto, 1fr), column-gutter: 6pt, "
                f"align: (left + horizon, left + horizon), {label}, {rule})",
                f"#v({cfg['heading_body_gap']}pt)",
            ]
        )

    def _dated(self, date: Any, body: str, starred: bool = False) -> str:
        """An entry with its date in the narrow left column."""
        cfg = self.config
        marker = " #strong[\\*]" if starred else ""
        date_markup = (
            f"text(size: {cfg['item_date_font_size']}pt, "
            f"fill: {self._color('date_color')})[{escape(date)}{marker}]"
        )
        return (
            f"#grid(columns: ({cfg['date_gutter']}pt, 1fr), "
            f"align: (left + top, left + top), {date_markup}, "
            f"text(size: {cfg['item_body_font_size']}pt)[{body}])"
        )

    def make_person_block(self, person: Dict[str, Any], icons: Dict[str, str]) -> str:
        cfg = self.config
        details = [person.get(k, "") for k in ("role", "organization", "email")]
        contact = " · ".join(str(d) for d in details if d)
        parts = [
            f"text(size: {cfg['person_title_font_size']}pt, weight: \"bold\")"
            f"[{escape(person.get('fullname', ''))}]"
        ]
        if contact:
            parts.append(f"text(size: {cfg['person_summary_font_size']}pt)[{escape(contact)}]")
        if icons:
            icon_markup = [
                f"box(link({raw_str(url)})"
                f"[#image({raw_str(name)}, width: {cfg['icon_size']}pt, "
                f"height: {cfg['icon_size']}pt)])"
                for name, url in icons.items()
            ]
            parts.append(
                f"stack(dir: ltr, spacing: {cfg['icon_spacing']}pt, "
                + ", ".join(icon_markup)
                + ")"
            )
        return (
            f"#align(center, stack(dir: ttb, spacing: {cfg['person_gap']}pt, "
            + ", ".join(parts)
            + "))\n"
            + f"#v({cfg['item_spacing']}pt)"
        )

    def make_affiliation_block(self, affiliation: Dict[str, Any]) -> str:
        place = ", ".join(
            p for p in (affiliation.get("organization", ""), affiliation.get("department", "")) if p
        )
        body = f"#strong[{escape(affiliation.get('role', ''))}]"
        if place:
            body += f"{escape(', ' + place)}"
        return self._dated(affiliation.get("date_range", ""), body)

    def make_work_block(self, work: Dict[str, Any]) -> str:
        """Sets a publication as a citation: authors. Title. Journal. Link."""
        authors: List[Author] = work.get("authors", [])
        author_markup = join_authors(
            authors, bold=lambda name: f"#strong[{escape(name)}]", plain=escape
        )
        author_text = join_authors(authors)
        parts = []
        if author_markup:
            parts.append(_sentence(author_markup, author_text))
        # A leading "*" marks a selected work; it is shown by the date instead,
        # away from the equal-contribution asterisks in the author list.
        raw_title = work.get("title", "")
        starred = raw_title.startswith("*")
        title = raw_title.lstrip("*")
        parts.append(_sentence(escape(title), title))
        venue = ", ".join(p for p in (work.get("journal", ""), work.get("subtitle", "")) if p)
        if venue:
            parts.append(f"#emph[{_sentence(escape(venue), venue)}]")
        link = work.get("link")
        if link:
            parts.append(
                f"#link({raw_str(link['url'])})[{escape(link['prefix'])}"
                f"#underline[{escape(link['label'])}]]"
            )
        return self._dated(work.get("date", ""), " ".join(parts), starred=starred)

    def make_funding_block(self, fund: Dict[str, Any]) -> str:
        title = fund.get("title", "")
        body = _sentence(f"#strong[{escape(title)}]", title)
        source = ", ".join(p for p in (fund.get("org", ""), fund.get("id", "")) if p)
        if source:
            body += " " + _sentence(escape(source), source)
        if fund.get("role"):
            body += f" #emph[{escape('Role: ' + fund['role'])}]"
        return self._dated(fund.get("start_year", ""), body)

    def make_review_block(
        self, row: Tuple[Tuple[str, int], Optional[Tuple[str, int]]]
    ) -> str:
        cfg = self.config
        first, second = row
        size = cfg["item_body_font_size"]
        left = f"text(size: {size}pt)[{escape(format_review(*first))}]"
        right = f"text(size: {size}pt)[{escape(format_review(*second) if second else '')}]"
        return (
            f"#grid(columns: ({cfg['date_gutter']}pt, 1fr, 1fr), "
            f"align: left + top, [], {left}, {right})"
        )
