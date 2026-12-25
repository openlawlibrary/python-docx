# encoding: utf-8

"""
Custom element classes related to the numbering part
"""
import copy
import re
import math
from roman import RomanError, toRoman

from . import OxmlElement, parse_xml
from ..enum.style import WD_STYLE_TYPE
from .shared import CT_DecimalNumber
from .simpletypes import ST_DecimalNumber
from .xmlchemy import (
    BaseOxmlElement, OneAndOnlyOne, RequiredAttribute, ZeroOrMore, ZeroOrOne
)
from .ns import nsdecls, nsmap, qn

_w_p_tag = qn('w:p')
_w_txbxContent_tag = qn('w:txbxContent')


def _story_of(p):
    """
    Return the element whose paragraphs Word numbers as one sequence with
    *p*: the text box that holds it, or else the root of its tree.
    """
    story = p
    for ancestor in p.iterancestors():
        story = ancestor
        if ancestor.tag == _w_txbxContent_tag:
            break
    return story


def _start_value(lvl_el):
    """The ``w:start`` value of *lvl_el*, or 0 (the default) if it has none."""
    try:
        return int(lvl_el.start.get('{%s}val' % nsmap['w']))
    except AttributeError:
        return 0


def _num_format(lvl_el):
    """
    The ``w:numFmt`` value of *lvl_el*. Word shows a decimal number for a
    level with no ``w:numFmt``. Word writes a custom format, like 001, in a
    ``mc:AlternateContent``.
    """
    if lvl_el.numFmt is None:
        return 'custom' if lvl_el.find('{*}AlternateContent') is not None else 'decimal'
    return lvl_el.numFmt.get('{%s}val' % nsmap['w'])


def _restart_level(lvl_el, ilvl):
    """
    An item at a level lower than the returned level restarts *lvl_el*. By
    default that is any level above it; ``w:lvlRestart`` 0 means never.
    """
    restart = lvl_el.find(qn('w:lvlRestart')) if lvl_el is not None else None
    if restart is None:
        return ilvl
    return int(restart.get('{%s}val' % nsmap['w']))


def _is_on(el):
    """
    True if the on/off element *el* is there and its ``w:val`` does not
    turn it off.
    """
    return el is not None and el.get(qn('w:val')) not in ('0', 'false', 'off')


def _style_numPrs(style_id, styles_cache):
    """
    Yield the ``w:numPr`` of the style having *style_id* and of the styles
    it is based on, nearest first.
    """
    seen = set()
    while style_id is not None and style_id not in seen:
        seen.add(style_id)
        style = styles_cache.get(style_id)
        if style is None:
            return
        if style.pPr is not None and style.pPr.numPr is not None:
            yield style.pPr.numPr
        style_id = style.basedOn_val


def _style_id_of(p, styles_cache):
    """
    Return the id of the style that *p* names, or else of the default style,
    also if the document does not have the style that *p* names.
    """
    pPr = p.pPr
    style_id = pPr.style if pPr is not None else None
    if styles_cache and (style_id is None or style_id not in styles_cache):
        styles = next(iter(styles_cache.values())).getparent()
        default = styles.default_for(WD_STYLE_TYPE.PARAGRAPH)
        style_id = default.styleId if default is not None else None
    return style_id


def _undefined_lvl(ilvl):
    """
    Return the ``w:lvl`` that Word uses, and writes when it saves the
    document, for an item of a list that the document does not define.
    """
    return parse_xml(
        '<w:lvl %s w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        '<w:lvlText w:val="%%%d."/><w:pPr><w:tabs><w:tab w:val="num" '
        'w:pos="%d"/></w:tabs><w:ind w:left="%d" w:hanging="720"/></w:pPr>'
        '</w:lvl>' % (
            nsdecls('w'), ilvl, ilvl + 1, (ilvl + 1) * 720, (ilvl + 1) * 720))


def _ilvl_and_numId(numPrs):
    """
    Return ``(ilvl, numId)`` from the first of *numPrs* that sets each, or
    None if none sets a numId other than 0.
    """
    ilvl = numId = None
    for numPr in numPrs:
        if numId is None and numPr.numId is not None:
            numId = numPr.numId.val
        if ilvl is None and numPr.ilvl is not None:
            ilvl = numPr.ilvl.val
    if not numId:
        return None
    return (ilvl or 0), numId


#: The largest number that Word takes for the start of a list. The letter
#: formats repeat the letter, so a larger one could need all the memory.
_MAX_NUMBER = 32767


def format_number(value, number_format):
    """
    Return *value* as Word shows it in *number_format*. Raise
    ``NotImplementedError`` for a format that is not known here.
    """
    formatter = CT_Numbering.fmt_map.get(number_format)
    if formatter is None:
        raise NotImplementedError(
            'the number format "%s" is not supported' % number_format)
    if value > _MAX_NUMBER:
        return str(value)
    try:
        return str(formatter(value))
    except RomanError:
        # roman numerals have no 0 or negative values
        return str(value)


class CT_Num(BaseOxmlElement):
    """
    ``<w:num>`` element, which represents a concrete list definition
    instance, having a required child <w:abstractNumId> that references an
    abstract numbering definition that defines most of the formatting details.
    """
    abstractNumId = OneAndOnlyOne('w:abstractNumId')
    lvlOverride = ZeroOrMore('w:lvlOverride')
    numId = RequiredAttribute('w:numId', ST_DecimalNumber)

    def add_lvlOverride(self, ilvl):
        """
        Return a newly added CT_NumLvl (<w:lvlOverride>) element having its
        ``ilvl`` attribute set to *ilvl*.
        """
        return self._add_lvlOverride(ilvl=ilvl)

    @classmethod
    def new(cls, num_id, abstractNum_id):
        """
        Return a new ``<w:num>`` element having numId of *num_id* and having
        a ``<w:abstractNumId>`` child with val attribute set to
        *abstractNum_id*.
        """
        num = OxmlElement('w:num')
        num.numId = num_id
        abstractNumId = CT_DecimalNumber.new(
            'w:abstractNumId', abstractNum_id
        )
        num.append(abstractNumId)
        return num


class CT_NumLvl(BaseOxmlElement):
    """
    ``<w:lvlOverride>`` element, which identifies a level in a list
    definition to override with settings it contains.
    """
    startOverride = ZeroOrOne('w:startOverride', successors=('w:lvl',))
    ilvl = RequiredAttribute('w:ilvl', ST_DecimalNumber)

    def add_startOverride(self, val):
        """
        Return a newly added CT_DecimalNumber element having tagname
        ``w:startOverride`` and ``val`` attribute set to *val*.
        """
        return self._add_startOverride(val=val)


class CT_NumPr(BaseOxmlElement):
    """
    A ``<w:numPr>`` element, a container for numbering properties applied to
    a paragraph.
    """
    ilvl = ZeroOrOne('w:ilvl', successors=(
        'w:numId', 'w:numberingChange', 'w:ins'
    ))
    numId = ZeroOrOne('w:numId', successors=('w:numberingChange', 'w:ins'))

    # @ilvl.setter
    # def _set_ilvl(self, val):
    #     """
    #     Get or add a <w:ilvl> child and set its ``w:val`` attribute to *val*.
    #     """
    #     ilvl = self.get_or_add_ilvl()
    #     ilvl.val = val

    # @numId.setter
    # def numId(self, val):
    #     """
    #     Get or add a <w:numId> child and set its ``w:val`` attribute to
    #     *val*.
    #     """
    #     numId = self.get_or_add_numId()
    #     numId.val = val


class CT_Numbering(BaseOxmlElement):
    """
    ``<w:numbering>`` element, the root element of a numbering part, i.e.
    numbering.xml
    """
    abstractNum = ZeroOrMore('w:abstractNum', successors=('w:num', 'w:numIdMacAtCleanup'))
    num = ZeroOrMore('w:num', successors=('w:numIdMacAtCleanup',))

    fmt_map = {
        'lowerLetter': lambda num: (chr(96 + (num % 26 if num % 26 != 0 else 26))
                                    * math.ceil(num / 26)),
        'decimal': lambda num: num,
        'decimalZero': lambda num: '%02d' % num,
        'upperLetter': lambda num: (chr(64 + (num % 26 if num % 26 != 0 else 26))
                                    * math.ceil(num / 26)),
        'lowerRoman': lambda num: toRoman(num).lower(),
        'upperRoman': lambda num: toRoman(num),
        'none': lambda num: '',
        # *, dagger, double dagger, section, **, ...
        'chicago': lambda num: '*†‡§'[(num - 1) % 4] * ((num - 1) // 4 + 1),
    }

    # xpath_options = {
    #     True: {'single': 'count(w:lvl)=1 and ', 'level': 0},
    #     False: {'single': '', 'level': level},
    # }

    def add_num(self, abstractNum_id):
        """
        Return a newly added CT_Num (<w:num>) element referencing the
        abstract numbering definition identified by *abstractNum_id*.
        """
        next_num_id = self._next_numId
        num = CT_Num.new(next_num_id, abstractNum_id)
        return self._insert_num(num)

    @property
    def _num_caches(self):
        """
        Per-instance lookup caches: ``abstractNum`` maps numId to the
        |CT_AbstractNum| that its ``<w:num>`` names (or None) and the style
        id that its ``w:numStyleLink`` names (or None), ``styleLink`` maps a
        style id to the |CT_AbstractNum| whose ``w:styleLink`` names it (it
        is None until it is made), ``start_override`` maps (numId, ilvl) to
        the startOverride value (None if there is none), ``override_lvl``
        maps (numId, ilvl) to the |CT_Lvl| in the ``w:lvlOverride`` (None if
        there is none), ``lvl`` maps (|CT_AbstractNum|, ilvl) to its
        |CT_Lvl|, ``pStyle`` maps a |CT_AbstractNum| to the level of each
        style that its ``w:pStyle`` elements name, ``num`` maps the ``w:numId`` of each ``<w:num>`` to that
        element (see ``_num_of``), and ``labels`` maps a story element to
        the list items of its paragraphs (see ``_count_list_items``).

        All but ``labels`` hold only what is in this element, and any change
        in it invalidates them all. The styles are read on each call (see
        ``_abstractNum_of_numbering_style``). The list items also depend on
        the styles, whose changes are noticed on each call, and on the
        paragraphs: a change to those must forget the list items (see
        ``forget_list_items``).

        Holding paragraph elements as keys keeps their lxml proxies alive,
        which keeps identity-based lookups stable. The caches themselves
        live on this element's proxy, so they survive only while the element
        is referenced from Python (e.g. via NumberingPart) and are silently
        rebuilt otherwise.
        """
        caches = self._num_caches_dict
        if caches is None:
            caches = self._num_caches_dict = {
                'abstractNum': {}, 'styleLink': None, 'start_override': {},
                'override_lvl': {}, 'labels': {}, 'lvl': {}, 'num': {},
                'pStyle': {},
            }
        return caches

    #: The count of the changes of the styles when the list items were
    #: counted (see |CT_Styles|).
    _style_changes = None

    #: The lookup caches, or None (see _num_caches).
    _num_caches_dict = None

    def _invalidate_caches(self):
        self._num_caches_dict = None

    def forget_list_items(self):
        """
        Forget the count of the list items. Call this after a paragraph is
        added to, removed from or moved in the document, or gets a different
        style or list, or after a tracked change of its mark: the count is for
        all the paragraphs of a story together. A change of a style is noticed
        without it.

        |Paragraph| and |_Cell| call it for the changes that their methods
        make. Code that changes the XML of the paragraphs directly must
        call it: the count is the one cache that is not invalidated by such
        a change, and ``get_num_for_p`` counts again by itself only for a
        paragraph that it does not know. The removal of a table that holds
        list items is an example. A change in this element invalidates the
        count with its other caches.
        """
        self._num_caches['labels'].clear()

    def use_styles(self, styles_cache):
        """
        Remember *styles_cache*, a dict of the ``w:style`` elements by style
        id. A ``w:numStyleLink`` names a numbering style, and that style is
        in the styles, not in the numbering part.
        """
        if styles_cache:
            self._styles_cache = styles_cache

    #: The styles that use_styles got, or None.
    _styles_cache = None

    def get_abstractNum(self, numId, _linked_from=()):
        """
        Returns |CT_AbstractNum| instance with corresponding
        paragraph ``pPr.numPr.numId`` if any

        A definition with a ``w:numStyleLink`` has no levels of its own.
        They are in the definition of its numbering style. If the link has
        no target, the definition is the one that holds the link.
        """
        abstractNum, link = self._named_abstractNum(numId)
        if link is None:
            return abstractNum
        target = self._abstractNum_of_numbering_style(link, _linked_from + (numId,))
        return abstractNum if target is None else target

    def _named_abstractNum(self, numId):
        """
        Return the |CT_AbstractNum| that the ``<w:num>`` having *numId*
        names, or None, and the style id that its ``w:numStyleLink`` names,
        or None.
        """
        cache = self._num_caches['abstractNum']
        try:
            return cache[numId]
        except KeyError:
            pass

        abstractNum = None
        num_el = self._find_num(numId)
        if num_el is not None:
            abstractNum_id = num_el.abstractNumId.val
            for el in self.abstractNum_lst:
                if el.abstractNumId == abstractNum_id:
                    abstractNum = el
                    break

        link = abstractNum.find(qn('w:numStyleLink')) if abstractNum is not None else None
        named = cache[numId] = (abstractNum, None if link is None else link.get(qn('w:val')))
        return named

    def _abstractNum_of_numbering_style(self, style_id, linked_from):
        """
        Return the |CT_AbstractNum| of the numbering style having
        *style_id*: the one whose ``w:styleLink`` names the style, or else
        the one of the ``w:num`` that the style names in ``styles.xml``
        (DCMR 21-522: no ``w:styleLink`` names the styles "RegsList2" and
        "RegsList3"). It is None if there is none. The styles are those
        that ``use_styles`` got. They are read again on each call, as a
        change in them does not invalidate the caches of this element; each
        style caches its own numId. *linked_from* has the numIds that led
        here, to stop a loop.
        """
        caches = self._num_caches
        styleLinks = caches['styleLink']
        if styleLinks is None:
            styleLinks = caches['styleLink'] = {}
            for el in self.abstractNum_lst:
                styleLink = el.find(qn('w:styleLink'))
                if styleLink is not None:
                    styleLinks.setdefault(styleLink.get(qn('w:val')), el)
        abstractNum = styleLinks.get(style_id)
        if abstractNum is not None:
            return abstractNum
        style = self._styles_cache.get(style_id) if self._styles_cache else None
        numId = None if style is None else style.numId
        if not numId or numId in linked_from:
            return None
        return self.get_abstractNum(numId, linked_from)

    def get_lvl_from_props(self, p, styles_cache=None):
        """
        Gets the formatting based on current paragraph indentation level defined in paragraph styles.
        If ``styles_cache`` is not None then level from style formating is fetched otherwise
        level from direct paragraph formating is used.

        The ``w:numPr`` of the paragraph can give only the numId or only the
        ilvl. The styles of the paragraph then give the other one, as they
        do for the label: Word shows the label and the indent of the same
        level. The styles are those that ``use_styles`` got.

        An item at a level that a ``singleLevel`` list does not have gets
        the indent of level 0, as it gets its label (see ``_level_in_list``).
        """
        self.use_styles(styles_cache)
        numPr = p.pPr.numPr if p.pPr is not None else None
        if styles_cache:
            # numId 0 turns off the numbering of the style, and with it
            # the indent of its level.
            if numPr is not None and numPr.numId is not None and numPr.numId.val == 0:
                return None
            props = _ilvl_and_numId(
                _style_numPrs(_style_id_of(p, styles_cache), styles_cache))
        elif numPr is None:
            return None
        else:
            props = self._get_ilvl_and_numId(p, self._styles_cache)
        if props is None:
            return None
        ilvl, numId = props
        return self._lvl_of(numId, self._level_in_list(numId, ilvl))

    def get_lvl_from_style(self, style_id, styles_cache):
        """
        Return the ``w:lvl`` of the list that the style having *style_id*
        puts a paragraph in, or None if it puts it in no list. The numId and
        the ilvl each come from the style, or else from the nearest of the
        styles it is based on. The level is the one that Word uses (see
        ``_level_in_list``).
        """
        self.use_styles(styles_cache)
        props = _ilvl_and_numId(_style_numPrs(style_id, styles_cache or {}))
        if props is None:
            return None
        ilvl, numId = props
        return self._lvl_of(numId, self._level_in_list(numId, ilvl))

    def get_num_for_p(self, p, styles_cache, append_suffix=True):
        """
        Returns list item for the given paragraph.
        The ``append_suffix`` flag is used to indicate the appending of
        numbered level suffix after the number
        (usually blank spaces between the number and the text of numbered paragraph).
        """
        self.use_styles(styles_cache)
        if self._get_ilvl_and_numId(p, styles_cache) is None:
            return None
        story = _story_of(p)
        labels_cache = self._num_caches['labels']
        style = next(iter(styles_cache.values()), None) if styles_cache else None
        style_changes = style.getparent().changes if style is not None else None
        if self._style_changes != style_changes:
            self._style_changes = style_changes
            labels_cache.clear()
        items = labels_cache.get(story)
        if items is None or p not in items:
            items = labels_cache[story] = self._count_list_items(story, styles_cache)
        item = items.get(p)
        if item is None:
            return None
        if isinstance(item, str):
            raise NotImplementedError(item)
        numId, ilvl, counters = item
        lvl_el = self._lvl_of(numId, ilvl)

        numFmt = _num_format(lvl_el)
        if numFmt == 'bullet':
            return None
        # Word shows no label for a level with no w:lvlText. The item
        # counts: the label of an item below it shows its number.
        if lvl_el.lvlText is None:
            return None
        # w:val is optional: a w:lvlText without it is an empty level text.
        lvlText = lvl_el.lvlText.get('{%s}val' % nsmap['w']) or ''

        # Nor for a level that shows a level below it: "%1.%2.%3" at level 1.
        if any(int(n) > ilvl + 1 for n in re.findall(r'%([1-9])', lvlText)):
            return None

        isLgl = _is_on(lvl_el.find(qn('w:isLgl')))

        # Word shows each %N in the numFmt of its own level, or in decimal
        # if the current level has w:isLgl. A level with numFmt="none"
        # shows as nothing: "%12030.%2" shows "2030.1". A decimalZero level
        # stays decimalZero with w:isLgl, as in Aspose: "Section 1.01". A
        # level with no w:numFmt is decimal here too: below it, a
        # lowerLetter level with the text "%1.%2." shows "2.a.".
        def replace_token(m):
            target_ilvl = int(m.group(1)) - 1
            target_lvl_el = self._lvl_of(numId, target_ilvl)
            target_numFmt = numFmt
            if target_lvl_el is not None:
                target_numFmt = _num_format(target_lvl_el)
            if target_numFmt == 'none':
                return ''
            if isLgl and target_numFmt != 'decimalZero':
                target_numFmt = 'decimal'
            value = counters.get(target_ilvl)
            if value is None:
                value = _start_value(target_lvl_el)
            if target_numFmt == 'bullet':
                target_numFmt = numFmt
            return format_number(value, target_numFmt)

        suffix = lvl_el.suffix if append_suffix is True else ''
        return re.sub(r'%(\d)', replace_token, lvlText) + suffix

    def _count_list_items(self, story, styles_cache):
        """
        Count the list items of *story* in document order, as Word does.
        Returns a dict that maps each paragraph of *story* to
        ``(numId, ilvl, counters)``, to None if it is not a list item, or to
        a message if its number is not known.
        ``counters`` maps each started level of its list to the value that
        the label of the paragraph shows for it.

        Word keeps one counter per level for each abstract numbering
        definition; every ``w:num`` that uses the definition shares them.
        An item starts the levels above it that have not started, and
        restarts the levels below it (see ``w:lvlRestart``). A level starts
        at the ``w:startOverride`` of the item's ``w:num``, if it has one,
        or else at ``w:start``.

        A ``w:num`` restarts a counter one time only: at its first item at
        a level that has a ``w:startOverride``. That uses up its overrides
        at all the levels (DCMR 11-X305: after 305.1 restarts level 3, the
        first item of the same ``w:num`` at level 4 continues with "(d)").

        The label of an item shows a level above it that has no item of its
        own at the ``w:start`` of the definition, not at the value of its
        counter. With a ``w:startOverride`` of 5 on level 0 and of 3 on
        level 1, Word shows "1.3." for a first item at level 1, and "6."
        for the level 0 item after it. Aspose shows "5.3." and "6.".

        Tracked changes are read as accepted: a deleted item has no label and
        does not count.

        The counters belong to the definition that a ``w:num`` names, also
        when the levels come from a ``w:numStyleLink``, as in Aspose.

        A ``w:num`` can have a level that its definition does not have: its
        definition is not there, or the level is only in a ``w:lvlOverride``.
        Such a level starts at the ``w:start`` of that ``w:lvl``.

        A list can tie a style to a level with ``w:pStyle``. If the style
        puts its items at another level, Word shows no number for them. It is
        not known how they count, so there is no number for the items of the
        list from there on.
        """
        items = {}
        counters_of = {}
        with_item_of = {}
        list_ids = {}
        restarted = set()
        unknown = {}
        for p in story.iter(_w_p_tag):
            if _story_of(p) is not story:
                continue
            items[p] = None
            props = self._get_ilvl_and_numId(p, styles_cache)
            if props is None or p.is_deleted:
                continue
            ilvl, numId = props
            ilvl = self._level_in_list(numId, ilvl)
            if self._lvl_of(numId, ilvl) is None:
                continue
            abstractNum_el = self.get_abstractNum(numId)

            if numId not in list_ids:
                num_el = self._find_num(numId)
                list_ids[numId] = (
                    num_el.abstractNumId.val if num_el is not None
                    else ('undefined', numId))
            if list_ids[numId] not in unknown and self._is_tied_elsewhere(
                    p, numId, ilvl, styles_cache):
                unknown[list_ids[numId]] = (
                    'the style of a list item is at another level than the '
                    'one that its list ties it to')
            if list_ids[numId] in unknown:
                items[p] = unknown[list_ids[numId]]
                continue
            counters = counters_of.setdefault(list_ids[numId], {})
            # the levels that have an item since their last restart
            with_item = with_item_of.setdefault(list_ids[numId], set())

            def definition_start_of(level):
                lvl_el = abstractNum_el.get_lvl(level) if abstractNum_el is not None else None
                if lvl_el is None:
                    lvl_el = self._lvl_of(numId, level)
                return _start_value(lvl_el)

            def start_of(level):
                startOverride = self._start_override(numId, level)
                if startOverride is None:
                    return definition_start_of(level)
                # With a w:lvl in the w:lvlOverride, Aspose restarts at its
                # w:start; LibreOffice at the startOverride.
                override_lvl_el = self._override_lvl(numId, level)
                if override_lvl_el is not None and override_lvl_el.start is not None:
                    return _start_value(override_lvl_el)
                return startOverride

            if (self._start_override(numId, ilvl) is not None
                    and numId not in restarted):
                restarted.add(numId)
                counters[ilvl] = start_of(ilvl)
            elif ilvl in counters:
                counters[ilvl] += 1
            else:
                counters[ilvl] = start_of(ilvl)
            with_item.add(ilvl)
            for upper in range(ilvl):
                if upper not in counters:
                    counters[upper] = start_of(upper)
            for lower in [i for i in counters if i > ilvl]:
                if ilvl < _restart_level(self._lvl_of(numId, lower), lower):
                    del counters[lower]
                    with_item.discard(lower)
            shown = dict(counters)
            for upper in range(ilvl):
                if upper not in with_item:
                    shown[upper] = definition_start_of(upper)
            items[p] = (numId, ilvl, shown)
        return items

    def _get_ilvl_and_numId(self, p, styles_cache):
        """
        Return ``(ilvl, numId)`` of the list *p* is in, or None if it is
        not in a list. Each comes from the paragraph, or else from the
        nearest of its styles that sets it.
        """
        pPr = p.pPr
        numPrs = [pPr.numPr] if pPr is not None and pPr.numPr is not None else []
        numPrs.extend(_style_numPrs(
            _style_id_of(p, styles_cache), styles_cache or {}))
        return _ilvl_and_numId(numPrs)

    def _is_tied_elsewhere(self, p, numId, ilvl, styles_cache):
        """
        Whether *p* is in its list only by its style, and the list has that
        style in the ``w:pStyle`` of a level other than *ilvl*.
        """
        if p.pPr is not None and p.pPr.numPr is not None:
            return False
        abstractNum_el = self.get_abstractNum(numId)
        cache = self._num_caches['pStyle']
        if abstractNum_el not in cache:
            cache[abstractNum_el] = {
                pStyle.get(qn('w:val')): lvl_el.ilvl
                for lvl_el in (abstractNum_el.lvl_lst
                               if abstractNum_el is not None else [])
                for pStyle in lvl_el.findall(qn('w:pStyle'))}
        return cache[abstractNum_el].get(
            _style_id_of(p, styles_cache), ilvl) != ilvl

    def _level_in_list(self, numId, ilvl):
        """
        Return the level that Word uses for an item of the ``<w:num>``
        having *numId* at *ilvl*. That is level 0 if the list is a
        ``singleLevel`` list and does not have *ilvl*: in DCMR 24-3306,
        the items at level 1 of such a list show "(1)" to "(5)". Word also
        gives such an item the indent of level 0. In a list of a different
        type, Word shows no label for an item at a level that the list does
        not have, and gives it no indent of the list.
        """
        if ilvl and self._lvl_of(numId, ilvl) is None:
            abstractNum_el = self.get_abstractNum(numId)
            kind = (abstractNum_el.find(qn('w:multiLevelType'))
                    if abstractNum_el is not None else None)
            if kind is not None and kind.get(qn('w:val')) == 'singleLevel':
                return 0
        return ilvl

    def _lvl_of(self, numId, ilvl):
        """
        Return the ``w:lvl`` that the ``<w:num>`` having *numId* uses at
        *ilvl*: the one in its ``w:lvlOverride``, or else the one of its
        definition. Return None if the list does not have the level. A list
        that is not defined has them all (see ``_undefined_lvl``).
        """
        lvl_el = self._override_lvl(numId, ilvl)
        if lvl_el is not None:
            return lvl_el
        abstractNum_el = self.get_abstractNum(numId)
        if abstractNum_el is None and self._find_num(numId) is not None:
            return None
        cache = self._num_caches['lvl']
        key = (abstractNum_el, ilvl)
        if key not in cache:
            cache[key] = (
                abstractNum_el.get_lvl(ilvl) if abstractNum_el is not None
                else _undefined_lvl(ilvl))
        return cache[key]

    def _override_lvl(self, numId, ilvl):
        """
        Return the ``w:lvl`` in the ``w:lvlOverride`` of the ``<w:num>``
        having *numId* for level *ilvl*, or None if there is none.
        """
        cache = self._num_caches['override_lvl']
        key = (numId, ilvl)
        if key not in cache:
            cache[key] = None
            for lvlOverride in self._lvlOverrides_of(numId):
                if lvlOverride.ilvl == ilvl:
                    cache[key] = lvlOverride.find(qn('w:lvl'))
                    break
        return cache[key]

    def _start_override(self, numId, ilvl):
        """
        Return the ``w:startOverride`` value of the ``<w:num>`` having
        *numId* for level *ilvl*, or None if there is none.
        """
        cache = self._num_caches['start_override']
        key = (numId, ilvl)
        if key not in cache:
            cache[key] = None
            for lvlOverride in self._lvlOverrides_of(numId):
                if lvlOverride.ilvl == ilvl and lvlOverride.startOverride is not None:
                    cache[key] = int(lvlOverride.startOverride.get('{%s}val' % nsmap['w']))
                    break
        return cache[key]

    def _lvlOverrides_of(self, numId):
        num_el = self._find_num(numId)
        return num_el.lvlOverride_lst if num_el is not None else []

    def _find_num(self, numId):
        """
        Return the ``<w:num>`` having *numId*, or None if there is none.
        """
        try:
            return self._num_of(numId)
        except KeyError:
            return None

    def _num_of(self, numId):
        """
        Return the ``<w:num>`` child element having *numId*, as
        ``num_having_numId`` does, from a dict of all the ``<w:num>``
        elements. The XPath of ``num_having_numId`` reads each ``<w:num>``,
        and the count of the list items needs a ``<w:num>`` some times for
        each list.
        """
        nums = self._num_caches['num']
        if not nums:
            for num_el in self.num_lst:
                nums.setdefault(num_el.get(qn('w:numId')), num_el)
        key = '%d' % numId
        if key not in nums:
            # a <w:num> that was added after the dict was made
            nums[key] = self.num_having_numId(numId)
        return nums[key]

    def num_having_numId(self, numId):
        """
        Return the ``<w:num>`` child element having ``numId`` attribute
        matching *numId*.
        """
        xpath = './w:num[@w:numId=$numId]'
        try:
            return self.xpath(xpath, numId=str(numId))[0]
        except IndexError:
            raise KeyError('no <w:num> element with numId %d' % numId)

    @property
    def _next_numId(self):
        """
        The first ``numId`` unused by a ``<w:num>`` element, starting at
        1 and filling any gaps in numbering between existing ``<w:num>``
        elements.
        """
        numId_strs = self.xpath('./w:num/@w:numId')
        num_ids = [int(numId_str) for numId_str in numId_strs]
        for num in range(1, len(num_ids)+2):
            if num not in num_ids:
                break
        return num

    def set_li_lvl(self, para_el, styles, prev_p, ilvl):
        """
        Make *para_el* an item at level *ilvl* of the list that *prev_p* is
        in. Without such a list, start a new one like the list that *para_el*
        is in, or change nothing if it is in none. *styles* is a dict of the
        ``w:style`` elements by style id: a style can give each list.
        """
        prev = self._get_ilvl_and_numId(prev_p, styles) if prev_p is not None else None
        if prev is not None:
            prev_ilvl, numId = prev
            ilvl = prev_ilvl if ilvl is None else ilvl
        else:
            own = self._get_ilvl_and_numId(para_el, styles)
            if own is None:
                return
            ilvl = ilvl or 0
            numId = self._add_restarted_num(own[1], ilvl).numId
        numPr = para_el.get_or_add_pPr().get_or_add_numPr()
        numPr.get_or_add_numId().val = numId
        numPr.get_or_add_ilvl().val = ilvl
        self.forget_list_items()

    def _add_restarted_num(self, numId, ilvl):
        """
        Return a new ``<w:num>`` with the levels of the one having *numId*,
        that starts again at 1 at *ilvl*.
        """
        num_el = self._find_num(numId)
        if num_el is None:
            raise NotImplementedError(
                'a list that the document does not define cannot start again')
        new_num = self.add_num(num_el.abstractNumId.val)
        for lvlOverride in num_el.lvlOverride_lst:
            if lvlOverride.find(qn('w:lvl')) is not None:
                new_num.append(copy.deepcopy(lvlOverride))
        for lvlOverride in new_num.lvlOverride_lst:
            if lvlOverride.ilvl == ilvl:
                lvlOverride.get_or_add_startOverride().val = 1
                # Word starts at the w:start of a w:lvl beside it
                start = lvlOverride.find('%s/%s' % (qn('w:lvl'), qn('w:start')))
                if start is not None:
                    start.set(qn('w:val'), '1')
                break
        else:
            new_num.add_lvlOverride(ilvl=ilvl).add_startOverride(1)
        return new_num


class CT_AbstractNum(BaseOxmlElement):
    """
    ``<w:abstractNum>`` element, contains definitions for numbering part.
    """
    abstractNumId = RequiredAttribute('w:abstractNumId', ST_DecimalNumber)
    lvl = ZeroOrMore('w:lvl')

    def get_lvl(self, ilvl):
        """
        Returns |CT_Lvl| instance with corresponding ``ilvl`` if any
        """
        for el in self.lvl_lst:
            if el.ilvl == ilvl:
                return el


class CT_Lvl(BaseOxmlElement):
    """
    ``<w:lvl>`` element located within ``<w:abstractNum>`` describing
    list item formatting
    """
    ilvl = RequiredAttribute('w:ilvl', ST_DecimalNumber)
    _tag_seq = (
        'w:start', 'w:numFmt', 'w:lvlRestart', 'w:pStyle', 'w:isLgl', 'w:suff',
        'w:lvlText', 'w:lvlPicBulletId', 'w:legacy', 'w:lvlJc', 'w:pPr', 'w:rPr'
    )
    start = ZeroOrOne('w:start', successors=_tag_seq[1:])
    numFmt = ZeroOrOne('w:numFmt', successors=_tag_seq[2:])
    suff = ZeroOrOne('w:suff', successors=_tag_seq[6:])
    lvlText = ZeroOrOne('w:lvlText', successors=_tag_seq[7:])
    pPr = ZeroOrOne('w:pPr', successors=_tag_seq[11:])
    del _tag_seq

    @property
    def suffix(self):
        """
        The character after the number: a tab, unless ``w:suff`` says so.
        """
        suff = self.suff.get(qn('w:val')) if self.suff is not None else 'tab'
        return {'space': ' ', 'nothing': ''}.get(suff, '\t')
