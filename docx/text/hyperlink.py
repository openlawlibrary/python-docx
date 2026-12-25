from ..oxml.ns import qn
from ..oxml.shared import iter_runs
from ..shared import Parented, find_containing_document


class Hyperlink(Parented):

    def __init__(self, h, parent):
        super(Hyperlink, self).__init__(parent)
        self._h = h
        self._parent = parent

    @property
    def text(self):
        """
        String formed by concatenating the text of each run in the hyperlink.
        """
        return ''.join(r.text for r in iter_runs(self._h))

    @property
    def link(self):
        """
        String that can be either an URL or an |Bookmark| name. A URL can
        have a place in its page, as in ``https://example.com/a#part2``. It is a
        relationship of the part that holds the hyperlink, e.g. the footnotes
        part for a hyperlink in a footnote. Earlier versions wrote the
        relationship of each hyperlink to the main document part, so the URL
        of a hyperlink whose part does not have the relationship comes from
        there.
        """
        rId, anchor = self._h.relationship_id, self._h.anchor
        if not rId:
            return anchor
        rels = self.part.rels
        if rId not in rels:
            rels = find_containing_document(self).part.rels
        url = rels[rId].target_ref
        return '%s#%s' % (url, anchor) if anchor else url
