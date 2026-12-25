"""The styles of a Word document, and the page setup of its sections."""

from __future__ import annotations

from typing import NamedTuple

from lxml import etree

from officeduo import places
from officeduo.errors import OfficeError
from officeduo.formats.docx.words import WordFile
from officeduo.formats.xml import make, qn

_TWIPS = 1440  # in an inch
# The order that the standard wants for the children of the elements that are changed here.
_ORDER = {
    "w:style": "name aliases basedOn next link autoRedefine hidden uiPriority semiHidden "
    "unhideWhenUsed qFormat locked personal personalCompose personalReply rsid pPr rPr tblPr trPr "
    "tcPr tblStylePr",
    "w:pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr "
    "suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct "
    "topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind "
    "contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment "
    "textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
    "w:rPr": "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss "
    "imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs "
    "highlight u effect",
    "w:sectPr": "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc",
}
_FOLLOWS = {parent: [qn(f"w:{name}") for name in names.split()] for parent, names in _ORDER.items()}
_ALIGNED = {"left": "left", "center": "center", "right": "right", "justify": "both"}
_SIDES = ("top", "bottom", "left", "right")


class _Setting(NamedTuple):
    """Where a setting of a style is: a group, an element in it, and an attribute."""

    group: str
    tag: str
    attribute: str
    scale: float = 0
    """How many units of the file one unit here has; 0 for text."""


_LOOK = {
    "font": _Setting("w:rPr", "w:rFonts", "w:ascii"),
    "size": _Setting("w:rPr", "w:sz", "w:val", 2),
    "color": _Setting("w:rPr", "w:color", "w:val"),
    "align": _Setting("w:pPr", "w:jc", "w:val"),
    "space_before": _Setting("w:pPr", "w:spacing", "w:before", 20),
    "space_after": _Setting("w:pPr", "w:spacing", "w:after", 20),
    "line_spacing": _Setting("w:pPr", "w:spacing", "w:line", 240),
    "first_line": _Setting("w:pPr", "w:ind", "w:firstLine", _TWIPS),
    "left": _Setting("w:pPr", "w:ind", "w:left", _TWIPS),
}
_BESIDE = {  # what Word keeps the same for other scripts
    "font": (("w:rFonts", "w:hAnsi"), ("w:rFonts", "w:cs")),
    "size": (("w:szCs", "w:val"),),
    "line_spacing": (),
}


class Style:
    """A style. A setting that the style itself does not have is None; its base style decides."""

    def __init__(self, element: etree._Element) -> None:
        """`element` is the `w:style`."""
        self.element = element
        self.id = element.get(qn("w:styleId"), "")
        self.kind = element.get(qn("w:type"), "")
        name, base = element.find(qn("w:name")), element.find(qn("w:basedOn"))
        self.name = self.id if name is None else name.get(qn("w:val"), "")
        self.based_on = "" if base is None else base.get(qn("w:val"), "")

    def get(self, setting: str) -> str | float | bool | None:
        """A setting of the style.

        bold, italic; font; size, space_before and space_after in points; color ("#RRGGBB"); align
        (left, center, right, justify); line_spacing (1, 1.5, 2); first_line and left in inches.
        """
        if setting in ("bold", "italic"):
            found = self.element.find(f"{qn('w:rPr')}/{qn('w:' + setting[0])}")
            return (
                None if found is None else found.get(qn("w:val"), "1") not in ("0", "false", "off")
            )
        at = _setting(setting)
        found = self.element.find(f"{qn(at.group)}/{qn(at.tag)}")
        text = None if found is None else found.get(qn(at.attribute))
        if text is None:
            return None
        if at.scale:
            return float(text) / at.scale
        if setting == "color":
            return f"#{text.upper()}" if len(text) == 6 else None
        return {value: name for name, value in _ALIGNED.items()}.get(text, text)

    def set(self, **settings: str | float | bool) -> None:
        """Change settings, by the names that `get` has: set(bold=True, color="#1F6FB2")."""
        for name, value in settings.items():
            if name in ("bold", "italic"):
                look = child(self.element, "w:rPr")
                child(look, f"w:{name[0]}").set(qn("w:val"), "1" if value else "0")
                continue
            at = _setting(name)
            group = child(self.element, at.group)
            text = _stored(name, at, value)
            for tag, attribute in ((at.tag, at.attribute), *_BESIDE.get(name, ())):
                child(group, tag).set(qn(attribute), text)
            if name == "line_spacing":
                child(group, at.tag).set(qn("w:lineRule"), "auto")


def _setting(name: str) -> _Setting:
    if name not in _LOOK:
        known = ", ".join(("bold", "italic", *_LOOK))
        raise OfficeError(f"a style has no setting {name!r}; the settings are {known}")
    return _LOOK[name]


def _stored(name: str, at: _Setting, value: str | float | bool) -> str:
    """A setting as the file writes it."""
    if at.scale:
        return str(round(float(value) * at.scale))
    if name == "color":
        return "{:02X}{:02X}{:02X}".format(*places.colour(str(value)))
    if name == "align":
        if value not in _ALIGNED:
            raise OfficeError(f"align is one of {', '.join(_ALIGNED)}, not {value!r}")
        return _ALIGNED[str(value)]
    return str(value)


def child(parent: etree._Element, name: str) -> etree._Element:
    """A child element, made in its right place when it is missing."""
    found = parent.find(qn(name))
    if found is not None:
        return found
    made, order = make(name), _FOLLOWS[f"w:{etree.QName(parent).localname}"]
    later = set(order[order.index(qn(name)) + 1 :])
    after = next((kid for kid in parent if kid.tag in later), None)
    if after is None:
        parent.append(made)
    else:
        after.addprevious(made)
    return made


class Section:
    """A run of pages with one page setup. Sizes are in inches."""

    def __init__(self, element: etree._Element) -> None:
        """`element` is the `w:sectPr`."""
        self.element = element

    @property
    def size(self) -> tuple[float, float]:
        """Width and height of the page. They can be set."""
        page = child(self.element, "w:pgSz")
        return int(page.get(qn("w:w"), "12240")) / _TWIPS, int(
            page.get(qn("w:h"), "15840")
        ) / _TWIPS

    @size.setter
    def size(self, size: tuple[float, float]) -> None:
        width, height = size
        if width <= 0 or height <= 0:
            raise OfficeError(f"a page cannot be {width} by {height} inches")
        page = child(self.element, "w:pgSz")
        page.set(qn("w:w"), str(round(width * _TWIPS)))
        page.set(qn("w:h"), str(round(height * _TWIPS)))
        page.set(qn("w:orient"), "landscape" if width > height else "portrait")

    @property
    def landscape(self) -> bool:
        """Whether the page is wider than it is high. Setting it turns the page."""
        width, height = self.size
        return width > height

    @landscape.setter
    def landscape(self, on: bool) -> None:
        width, height = self.size
        if on != (width > height):
            self.size = height, width

    @property
    def margins(self) -> dict[str, float]:
        """The margins: top, bottom, left, right. Setting some leaves the others."""
        found = self.element.find(qn("w:pgMar"))
        given = {} if found is None else found.attrib
        return {side: int(given.get(qn(f"w:{side}"), "1440")) / _TWIPS for side in _SIDES}

    @margins.setter
    def margins(self, margins: dict[str, float]) -> None:
        for side, inches in margins.items():
            if side not in _SIDES or inches < 0:
                raise OfficeError(
                    f"a margin is {', '.join(_SIDES)}, 0 or more, not {side}: {inches}"
                )
        for side, inches in (self.margins | margins).items():
            child(self.element, "w:pgMar").set(qn(f"w:{side}"), str(round(inches * _TWIPS)))


class DocxStyles(WordFile):
    """Styles and sections."""

    @property
    def styles(self) -> dict[str, Style]:
        """The styles by the names that Word shows in English: styles["heading 1"]."""
        found = [
            e for part in self.links().related("styles") for e in self.xml(part).iter(qn("w:style"))
        ]
        return {style.name: style for style in map(Style, found)}

    @property
    def sections(self) -> list[Section]:
        """The sections in order."""
        return [Section(element) for element in self.body.iter(qn("w:sectPr"))]
