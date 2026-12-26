"""
Restores automatic paragraph numbers, which Word computes when it displays a
document and does not store in the text.

Labels follow what Word displays, which in places differs from a literal reading
of ECMA-376. A number that cannot be determined reliably is omitted: a missing
number is visible to the reader, while a wrong one is not.
"""

import re
from dataclasses import dataclass, field
from typing import Iterable, Iterator, NamedTuple, Optional

from bs4 import BeautifulSoup, Tag
from lxml import etree

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

_LEVEL_COUNT = 9
_MAX_VALUE = 32767  # Word's own limit, which also bounds the length of a label
_MAX_LABEL_LENGTH = 255
_MAX_STYLE_DEPTH = 100
_MAX_LETTER_VALUE = 26 * 30  # Word starts again at "A" after thirty letters

_HEADING_NAME = re.compile(r"heading [1-9]", re.IGNORECASE)
_HEADING_TAG = re.compile(r"h[1-6]")


# Number formats


def _roman(value: int) -> Optional[str]:
    if value < 1:
        return None
    result = "M" * (value // 1000)
    value %= 1000
    for amount, numeral in (
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ):
        count, value = divmod(value, amount)
        result += numeral * count
    return result


def _letter(value: int) -> Optional[str]:
    if not 1 <= value <= _MAX_LETTER_VALUE:
        return None
    repeat, index = divmod(value - 1, 26)
    return chr(ord("A") + index) * (repeat + 1)


def _east_asian(
    value: int,
    digits: str,
    units: str,
    *,
    zero: str = "",
    omit_one: str = "",
) -> str:
    """
    Spell out a value below 100,000 using units for 10, 100, 1,000 and 10,000.

    Args:
        zero: Written once in place of skipped units.
        omit_one: Units that are not preceded by the digit one.
    """
    result = ""
    skipped = False
    for exponent in range(4, -1, -1):
        digit = value // 10**exponent % 10
        if digit == 0:
            skipped = bool(result)
            continue
        if skipped:
            result += zero
            skipped = False
        unit = units[exponent - 1] if exponent else ""
        if digit != 1 or not unit or unit not in omit_one:
            result += digits[digit]
        result += unit
    return result or digits[0]


def _chinese_counting(value: int) -> str:
    if value < 100:
        return _east_asian(
            value, "○一二三四五六七八九", "十百千万", omit_one="十" if value < 20 else ""
        )
    return "".join("○一二三四五六七八九"[int(digit)] for digit in str(value))


def _format_number(value: int, number_format: str) -> Optional[str]:
    """Format a value as Word does, or return None if that is not known."""
    if not 0 <= value <= _MAX_VALUE:
        return None
    if number_format == "decimal":
        return str(value)
    if number_format == "decimalZero":
        return f"{value:02}"
    if number_format == "none":
        return ""
    if number_format == "upperRoman":
        return _roman(value)
    if number_format == "lowerRoman":
        roman = _roman(value)
        return roman and roman.lower()
    if number_format == "upperLetter":
        return _letter(value)
    if number_format == "lowerLetter":
        letter = _letter(value)
        return letter and letter.lower()
    if number_format == "chineseCounting":
        return _chinese_counting(value)
    if number_format == "chineseCountingThousand":
        return _east_asian(
            value,
            "〇一二三四五六七八九",
            "十百千万",
            zero="〇",
            omit_one="十" if value < 20 else "",
        )
    if number_format == "chineseLegalSimplified":
        return _east_asian(value, "零壹贰叁肆伍陆柒捌玖", "拾佰仟萬", zero="零")
    if number_format == "japaneseCounting":
        return _east_asian(value, "〇一二三四五六七八九", "十百千万", omit_one="十百千")
    if number_format == "ideographTraditional":
        return "甲乙丙丁戊己庚辛壬癸"[value - 1] if 1 <= value <= 10 else str(value)
    return None


# Definitions


def _parse_xml(content: bytes) -> etree._Element:
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    root = etree.fromstring(content, parser=parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError("Unexpected document type declaration")
    return root


def _value(parent: Optional[etree._Element], name: str) -> Optional[str]:
    """Return the w:val of a child element, or None if either is missing."""
    child = None if parent is None else parent.find(_W + name)
    return None if child is None else child.get(_W + "val")


def _integer(text: Optional[str]) -> Optional[int]:
    if text is None or not re.fullmatch(r"\s*[+-]?[0-9]{1,10}\s*", text):
        return None
    return int(text)


def _start_value(parent: etree._Element, name: str) -> Optional[int]:
    value = _integer(_value(parent, name))
    return value if value is not None and 0 <= value <= _MAX_VALUE else None


def _is_on(parent: Optional[etree._Element], name: str) -> bool:
    if parent is None or parent.find(_W + name) is None:
        return False
    return _value(parent, name) not in ("0", "false", "off")


class _Level:
    """One w:lvl element."""

    def __init__(self, element: etree._Element, index: int):
        # Word starts at zero, not one, when w:start is missing.
        self.start: Optional[int] = 0
        if element.find(_W + "start") is not None:
            self.start = _start_value(element, "start")
        # The start before any level above has advanced
        self.first_start = self.start

        self.number_format = _value(element, "numFmt") or "decimal"
        if element.find(_MC + "AlternateContent") is not None:
            # Word 2010 custom formats are stored with an inexact fallback.
            self.number_format = "custom"

        self.text = _value(element, "lvlText") or ""
        self.style = _value(element, "pStyle")
        self.is_legal = _is_on(element, "isLgl")
        self.separator = "" if _value(element, "suff") == "nothing" else " "

        # Advancing any level before this one restarts it. Word shows no number if
        # w:lvlRestart does not name a level above the preceding one, although
        # the preceding level is the default.
        self.restart_before = index
        self.has_valid_restart = True
        if index > 0 and element.find(_W + "lvlRestart") is not None:
            restart = _integer(_value(element, "lvlRestart"))
            if restart is None or index <= restart < _LEVEL_COUNT - 1:
                self.has_valid_restart = False
                self.start = self.first_start = None
            else:
                self.restart_before = restart if 0 <= restart < index else 0

        # Split "%1.%2" into ["", "1", ".", "2", ""].
        self.parts = re.split(r"%([1-9])", self.text)
        literals = "".join(self.parts[::2])
        self.is_valid = (
            self.start is not None
            and len(self.text) <= _MAX_LABEL_LENGTH
            # A percent sign that is not a placeholder is literal only at the end.
            and "%" not in literals[:-1]
            and all(int(part) <= index + 1 for part in self.parts[1::2])
        )
        # Private use characters only have a meaning in a particular symbol font.
        self.is_readable = not re.search("[\ue000-\uf8ff]", literals)

    def replace(self, original: Optional["_Level"], index: int) -> None:
        """
        Take the place of a level of the abstract definition. Word applies the new
        w:start only once a level above has advanced, and the new w:lvlRestart never.
        """
        self.first_start = 0 if original is None else original.first_start
        self.restart_before = index if original is None else original.restart_before


def _parse_levels(parent: etree._Element) -> dict[int, _Level]:
    levels = {}
    for element in parent.findall(_W + "lvl"):
        index = _integer(element.get(_W + "ilvl"))
        if index is not None and 0 <= index < _LEVEL_COUNT:
            levels[index] = _Level(element, index)
    return levels


@dataclass
class _Instance:
    """A w:num element combined with the abstract definition it refers to."""

    abstract_id: str
    levels: dict[int, _Level]
    # The values of w:startOverride, or None if invalid
    overrides: dict[int, Optional[int]]


class _StyleNumbering(NamedTuple):
    num_id: Optional[str]
    level: Optional[str]


class _Style:
    def __init__(self, element: etree._Element):
        self.id = element.get(_W + "styleId")
        self.type = element.get(_W + "type", "paragraph")
        self.name = _value(element, "name") or ""
        self.base = _value(element, "basedOn")
        self.is_default = element.get(_W + "default") in ("1", "true", "on")
        self.numbering = _read_numbering(element.find(_W + "pPr"))


def _read_numbering(properties: Optional[etree._Element]) -> _StyleNumbering:
    element = None if properties is None else properties.find(_W + "numPr")
    return _StyleNumbering(_value(element, "numId"), _value(element, "ilvl"))


def _is_built_in(style: _Style) -> bool:
    """Check for the styles that Word numbers without a link from the level."""
    return style.is_default or _HEADING_NAME.fullmatch(style.name) is not None


class _Styles:
    def __init__(self, root: Optional[etree._Element]):
        self._styles: dict[str, _Style] = {}
        self._default: Optional[_Style] = None
        for element in () if root is None else root.findall(_W + "style"):
            style = _Style(element)
            if style.id is None:
                continue
            self._styles[style.id] = style
            if style.is_default and style.type == "paragraph":
                self._default = style

    def paragraph(self, style_id: Optional[str]) -> Optional[_Style]:
        style = self._styles.get(style_id or "")
        if style is None or style.type != "paragraph":
            return self._default
        return style

    def numbering(self, style_id: str) -> Optional[_Style]:
        style = self._styles.get(style_id)
        return style if style is not None and style.type == "numbering" else None

    def get(self, style_id: Optional[str]) -> Optional[_Style]:
        return self._styles.get(style_id or "")

    def numbered(self) -> Iterator[_Style]:
        """Yield the paragraph styles that refer to a numbering instance."""
        for style in self._styles.values():
            if style.type == "paragraph" and style.numbering.num_id is not None:
                yield style

    def ancestry(self, style: Optional[_Style]) -> Iterator[_Style]:
        """
        Yield a style followed by the styles it is based on. The limit on their
        number also ends definitions that refer to each other in a circle.
        """
        for _ in range(_MAX_STYLE_DEPTH):
            if style is None:
                return
            yield style
            style = self.get(style.base)


class _Definitions:
    def __init__(self, root: etree._Element, styles: _Styles):
        self._styles = styles
        self._abstracts = {
            element.get(_W + "abstractNumId"): element
            for element in root.findall(_W + "abstractNum")
        }
        self._nums = {
            element.get(_W + "numId"): element for element in root.findall(_W + "num")
        }
        self._abstract_levels: dict[str, dict[int, _Level]] = {}
        self._instances: dict[str, Optional[_Instance]] = {}

    def instance(self, num_id: str) -> Optional[_Instance]:
        if num_id not in self._instances:
            self._instances[num_id] = self._read_instance(num_id)
        return self._instances[num_id]

    def _read_instance(
        self, num_id: str, *, is_linked: bool = False
    ) -> Optional[_Instance]:
        element = self._nums.get(num_id)
        abstract_id = _value(element, "abstractNumId")
        if element is None or abstract_id is None:
            return None
        base = self._read_abstract(abstract_id, is_linked=is_linked)
        if base is None:
            return None

        starts: dict[int, Optional[int]] = {}
        levels: dict[int, Optional[_Level]] = {}
        for override in element.findall(_W + "lvlOverride"):
            index = _integer(override.get(_W + "ilvl"))
            if index is None or not 0 <= index < _LEVEL_COUNT:
                continue
            levels[index] = level = _parse_levels(override).get(index)
            if level is not None and not level.has_valid_restart:
                # Word then ignores everything that the instance overrides.
                return _Instance(abstract_id, base, {})
            if override.find(_W + "startOverride") is not None:
                starts[index] = _start_value(override, "startOverride")

        if not any(levels.values()):
            return _Instance(abstract_id, base, starts)

        # Once a level is replaced, Word treats overrides without a w:lvl as if
        # they had an empty one. A w:startOverride then makes every new level
        # start again, at its own w:start.
        merged = dict(base)
        for index, level in levels.items():
            if level is None:
                level = _Level(etree.Element(_W + "lvl"), index)
            elif starts:
                starts[index] = level.start
            level.replace(base.get(index), index)
            merged[index] = level
        return _Instance(abstract_id, merged, starts)

    def _read_abstract(
        self, abstract_id: str, *, is_linked: bool
    ) -> Optional[dict[int, _Level]]:
        element = self._abstracts.get(abstract_id)
        if element is None:
            return None
        link = _value(element, "numStyleLink")
        if link is not None:
            # A numbering style leads to the actual definition, not to another style.
            style = self._styles.numbering(link)
            if style is None or style.numbering.num_id is None or is_linked:
                return None
            linked = self._read_instance(style.numbering.num_id, is_linked=True)
            return None if linked is None else linked.levels
        if abstract_id not in self._abstract_levels:
            self._abstract_levels[abstract_id] = _parse_levels(element)
        return self._abstract_levels[abstract_id]


# Counting


@dataclass
class _Counter:
    """
    The current numbers of one abstract definition, shared by all its instances.

    A level is absent from ``values`` until it is used. ``starts`` holds the values
    that levels begin with, set by the instance that last restarted them. Numbers
    that are not known are None.
    """

    values: dict[int, Optional[int]] = field(default_factory=dict)
    starts: dict[int, Optional[int]] = field(default_factory=dict)
    # Instances that have restarted a level, which they do only once
    restarted: set[str] = field(default_factory=set)
    # Levels that kept their number while a level above them advanced
    kept: set[int] = field(default_factory=set)
    # The last call of ParagraphNumbering.invalidate that was taken into account
    revision: int = 0

    def advance(self, num_id: str, instance: _Instance, index: int) -> None:
        overrides = instance.overrides
        if index in overrides and num_id not in self.restarted:
            self.values[index] = overrides[index]
            self.restarted.add(num_id)
        elif index in self.values:
            value = self.values[index]
            self.values[index] = None if value is None else value + 1
        else:
            self.values[index] = self._start(instance, index)

        self.kept.discard(index)

        # Word also starts the levels that were skipped on the way to this one.
        for skipped in range(index):
            if skipped in self.kept:
                # What Word shows for such a level until it is used is unclear.
                self.values[skipped] = None
            level = instance.levels.get(skipped)
            if skipped in self.values or level is None:
                continue
            start = self._start(instance, skipped)
            # Word is not consistent about these special cases.
            is_special = (
                start != level.start
                or skipped in overrides
                or level.restart_before != skipped
            )
            self.values[skipped] = None if is_special else start

        for deeper in range(index + 1, _LEVEL_COUNT):
            level = instance.levels.get(deeper)
            if level is None:
                self.values.pop(deeper, None)
                self.starts.pop(deeper, None)
                self.kept.discard(deeper)
            elif index < level.restart_before:
                self.values.pop(deeper, None)
                self.starts[deeper] = overrides.get(deeper, level.start)
                self.kept.discard(deeper)
            elif deeper in self.values:
                self.kept.add(deeper)
            elif level.restart_before > 0:
                # It is not clear which of several instances Word uses here.
                start = self._start(instance, deeper)
                is_same = start == overrides.get(deeper, level.start)
                self.starts[deeper] = start if is_same else None

    def invalidate(self, index: int) -> None:
        """Forget the numbers that may depend on a level that cannot be counted."""
        for deeper in range(index, _LEVEL_COUNT):
            self.values[deeper] = None

    def _start(self, instance: _Instance, index: int) -> Optional[int]:
        if index in self.starts:
            return self.starts[index]
        level = instance.levels[index]
        # A level that never restarts is not affected by later restarts either.
        if index in instance.overrides and level.restart_before > 0:
            return instance.overrides[index]
        return level.first_start


class ParagraphNumbering:
    """
    Computes paragraph labels from the numbering and style definitions of a document.

    Labels depend on all preceding paragraphs, so every paragraph has to be passed
    to ``next_label`` once, in document order. An object serves one conversion.
    """

    def __init__(self, numbering: bytes, styles: Optional[bytes] = None):
        self.styles = _Styles(None if styles is None else _parse_xml(styles))
        self._definitions = _Definitions(_parse_xml(numbering), self.styles)
        self._owners = self._find_owners()
        self._counters: dict[str, _Counter] = {}
        self._revision = 0
        self._invalidated = [0] * _LEVEL_COUNT  # The last revision for each level

    def next_label(self, properties: Optional[etree._Element]) -> Optional[str]:
        """
        Count a paragraph and return its label, including the separator between
        label and text. Return None if it has no label or the label is not known.
        """
        reference = self._resolve(properties)
        if reference is None:
            return None
        num_id, index, is_reliable = reference
        instance = self._definitions.instance(num_id)
        if instance is None or index not in instance.levels:
            return None

        counter = self._counter(instance.abstract_id)
        if not is_reliable or not instance.levels[index].is_valid:
            counter.invalidate(index)
            return None
        counter.advance(num_id, instance, index)
        return self._format(instance, index, counter.values)

    def invalidate(self, index: int) -> None:
        """Omit labels at this level and below until the level above advances."""
        self._revision += 1
        self._invalidated[index] = self._revision

    def _counter(self, abstract_id: str) -> _Counter:
        counter = self._counters.setdefault(abstract_id, _Counter())
        for index, revision in enumerate(self._invalidated):
            if revision > counter.revision:
                counter.invalidate(index)
                break
        counter.revision = self._revision
        return counter

    def _resolve(
        self, properties: Optional[etree._Element]
    ) -> Optional[tuple[str, int, bool]]:
        """
        Return the instance and level that apply to a paragraph, if any, and
        whether it is known that Word applies them.
        """
        num_id, level = _read_numbering(properties)
        num_style = None
        style_id = _value(properties, "pStyle")
        ancestry = list(self.styles.ancestry(self.styles.paragraph(style_id)))
        # The instance and the level are inherited independently of each other.
        if level is None:
            level = self._inherited_level(ancestry)
        if num_id is None:
            num_style = next((s for s in ancestry if s.numbering.num_id), None)
            if num_style is None:
                return None
            num_id = num_style.numbering.num_id

        index = _integer(level)
        if num_id is None or _integer(num_id) in (None, 0):
            return None
        if index is None or not 0 <= index < _LEVEL_COUNT:
            return None
        is_effective = num_style is None or self._is_effective(num_style)
        return None if is_effective is False else (num_id, index, bool(is_effective))

    @staticmethod
    def _inherited_level(ancestry: Iterable[_Style]) -> str:
        return next((s.numbering.level for s in ancestry if s.numbering.level), "0")

    def _style_level(self, style: _Style) -> Optional[tuple[str, int]]:
        """Return the abstract definition and level that a style is numbered by."""
        instance = self._definitions.instance(style.numbering.num_id or "")
        index = _integer(self._inherited_level(self.styles.ancestry(style)))
        if instance is None or index not in instance.levels:
            return None
        return instance.abstract_id, index

    def _find_owners(self) -> dict[tuple[str, int], list[_Style]]:
        owners: dict[tuple[str, int], list[_Style]] = {}
        for style in self.styles.numbered():
            key = self._style_level(style)
            if key is not None:
                owners.setdefault(key, []).append(style)
        return owners

    def _is_effective(self, style: _Style) -> Optional[bool]:
        """
        Check whether Word applies the numbering that a style defines. Return None
        if that is not known.

        A level numbers a single style: the one it is linked to by w:pStyle, or
        else the first one that refers to it. Without a link, that only works for
        the default and the built-in heading styles.
        """
        key = self._style_level(style)
        instance = self._definitions.instance(style.numbering.num_id or "")
        if key is None or instance is None:
            return False
        # Repeating the numbering of a base style is the same as inheriting it.
        for base in self.styles.ancestry(self.styles.get(style.base)):
            if base.numbering.num_id is None:
                continue
            if (
                base.numbering.num_id != style.numbering.num_id
                or self._style_level(base) != key
            ):
                break
            style = base
        owners = self._owners[key]
        link = instance.levels[key[1]].style
        if link == style.id:
            return True
        linked = self.styles.get(link)
        if linked is not None and linked in owners:
            return False
        if linked is not None and linked.numbering.num_id is not None:
            return None
        if not _is_built_in(style):
            return False
        if not _is_built_in(owners[0]):
            return None
        return owners[0] is style

    @staticmethod
    def _format(
        instance: _Instance, index: int, values: dict[int, Optional[int]]
    ) -> Optional[str]:
        level = instance.levels[index]
        if not level.is_readable or level.number_format == "bullet":
            return None
        label = level.parts[0]
        for placeholder, literal in zip(level.parts[1::2], level.parts[2::2]):
            referenced = int(placeholder) - 1
            source = instance.levels.get(referenced)
            value = values.get(referenced)
            if source is None or value is None or not source.is_valid:
                return None
            number_format = source.number_format
            if level.is_legal and number_format not in ("decimalZero", "none"):
                number_format = "decimal"
            number = _format_number(value, number_format)
            if number is None:
                return None
            label += number + literal
            if len(label) > _MAX_LABEL_LENGTH:
                return None
        label = label.strip()
        return label + level.separator if label else None


# Document


def _iter_paragraphs(element: etree._Element) -> Iterator[etree._Element]:
    """Yield the paragraphs of the main text, including tables, in document order."""
    # Text boxes are numbered apart from the text around them. Of alternative
    # content, only the fallback is converted.
    skipped = (_W + "txbxContent", _MC + "Choice")
    stack = [element]
    while stack:
        current = stack.pop()
        if current.tag == _W + "p":
            yield current
        elif current.tag not in skipped:
            stack.extend(reversed(current))


def _find_list_field(paragraph: etree._Element) -> Optional[int]:
    """Return the highest level that LISTNUM fields in a paragraph may advance."""
    instructions = "".join(
        element.text or ""
        if element.tag == _W + "instrText"
        else element.get(_W + "instr", "")
        for element in paragraph.iter(_W + "instrText", _W + "fldSimple")
    )
    fields = instructions.upper().count("LISTNUM")
    if fields == 0:
        return None
    levels = [int(level) for level in re.findall(r"\\[lL]\s*([1-9])", instructions)]
    return min(levels) - 1 if len(levels) == fields else 0


def _has_content(paragraph: etree._Element, *, visible_only: bool = False) -> bool:
    """
    Check whether a paragraph has content other than deleted text and spaces.
    Hidden text counts as content, unless only visible content is asked for.
    """
    stack = list(paragraph)
    while stack:
        element = stack.pop()
        if not isinstance(element.tag, str):
            continue
        name = element.tag.rpartition("}")[2]
        if name in ("pPr", "rPr", "del", "moveFrom"):
            continue
        if visible_only and _is_on(element.find(_W + "rPr"), "vanish"):
            continue
        if name in ("t", "sym", "drawing", "pict", "object", "oMath"):
            if name != "t" or (element.text or "").strip():
                return True
        stack.extend(element)
    return False


def add_numbers(
    document: bytes, numbering: bytes, styles: Optional[bytes], marker: str
) -> bytes:
    """
    Write automatic paragraph numbers into the text, each between two markers.

    Which paragraphs become headings depends on the style map, so that is left to
    Mammoth. Pass its output to ``keep_heading_numbers``.

    Args:
        document (bytes): The content of word/document.xml.
        numbering (bytes): The content of word/numbering.xml.
        styles (bytes, optional): The content of word/styles.xml.
        marker (str): Text that does not occur in the document.

    Returns:
        bytes: The updated document, or the original bytes if nothing is numbered.
    """
    labels = ParagraphNumbering(numbering, styles)
    root = _parse_xml(document)
    changed = False
    merged: list[etree._Element] = []
    is_continued = False

    for paragraph in _iter_paragraphs(root):
        properties = paragraph.find(_W + "pPr")
        mark = None if properties is None else properties.find(_W + "rPr")
        if mark is not None and mark.find(_W + "del") is not None:
            # Without its mark, a paragraph is joined to the one after it.
            merged.append(paragraph)
            continue
        paragraphs = [*merged, paragraph]
        merged.clear()
        if mark is not None and mark.find(_W + "moveFrom") is not None:
            continue
        has_hidden_mark = _is_on(mark, "vanish")
        if has_hidden_mark and not _has_content(paragraph, visible_only=True):
            continue

        label = labels.next_label(properties)
        field_level = _find_list_field(paragraph)
        if field_level is not None:
            labels.invalidate(field_level)

        # Word displays a paragraph with a hidden mark and the next one in one line,
        # which has the label of the first. The second is counted all the same.
        is_continuation, is_continued = is_continued, has_hidden_mark
        if label is None or is_continuation or not any(map(_has_content, paragraphs)):
            continue

        run = etree.Element(_W + "r")
        text = etree.SubElement(run, _W + "t")
        text.set(_XML_SPACE, "preserve")
        text.text = marker + label + marker
        first = paragraphs[0]
        first.insert(0 if first.find(_W + "pPr") is None else 1, run)
        changed = True

    if not changed:
        return document
    return etree.tostring(root.getroottree(), encoding="utf-8", xml_declaration=True)


def keep_heading_numbers(html: str, marker: str) -> str:
    """
    Remove the markers written by ``add_numbers``, and the numbers between them
    unless they are part of a heading. A heading in an ordered list keeps only the
    number of the list item.
    """
    if marker not in html:
        return html
    soup = BeautifulSoup(html, "html.parser")
    pattern = re.compile(f"{re.escape(marker)}(.*?){re.escape(marker)}", re.DOTALL)
    for text in soup.find_all(string=pattern):
        heading = text.find_parent(_HEADING_TAG)
        is_numbered = (
            heading is not None
            and text.find_parent("ol") is None
            and (pattern.sub("", heading.get_text()).strip() or heading.find("img"))
        )
        parent = text.parent
        remaining = pattern.sub(r"\1" if is_numbered else "", text)
        if remaining:
            text.replace_with(remaining)
            continue
        text.extract()
        # Mammoth leaves out empty elements, except for table cells.
        while (
            isinstance(parent, Tag)
            and parent.parent is not None
            and not parent.contents
            and parent.name not in ("td", "th")
        ):
            empty, parent = parent, parent.parent
            empty.extract()
    return str(soup)
