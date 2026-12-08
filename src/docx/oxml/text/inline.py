"""Traversal of inline (run-level) content in a paragraph or similar run container.

A `w:p` element does not hold all of its runs as direct children. Per the ISO/IEC 29500
schema (`EG_PContent` and `EG_ContentRunContent`), runs can be nested, to any depth, in
hyperlinks, simple fields, content controls, smart tags, custom-XML elements,
bidirectional-text elements, and tracked-change (revision) elements.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Iterator, cast

from docx.oxml.ns import qn

if TYPE_CHECKING:
    from docx.oxml.text.run import CT_R
    from docx.oxml.xmlchemy import BaseOxmlElement

_R = qn("w:r")

# -- elements whose runs are part of the text as it currently reads, i.e. the text you
# -- get with all tracked changes accepted. `w:sdt` itself holds only properties and a
# -- `w:sdtContent` child; the runs are in the `w:sdtContent`.
_ACCEPTED_VIEW_CONTAINERS = frozenset(
    qn(tag)
    for tag in (
        "w:bdo",
        "w:customXml",
        "w:dir",
        "w:fldSimple",
        "w:hyperlink",
        "w:ins",
        "w:moveTo",
        "w:sdt",
        "w:sdtContent",
        "w:smartTag",
    )
)


def iter_accepted_runs(parent: BaseOxmlElement) -> Iterator[CT_R]:
    """Generate each `w:r` in `parent` that is part of the text as it currently reads.

    Runs nested in hyperlinks, simple fields, content controls, smart tags, custom-XML,
    `w:dir`/`w:bdo` and tracked insertions (`w:ins`, `w:moveTo`) are included, in
    document order. Runs inside a tracked deletion (`w:del`, `w:moveFrom`) are skipped,
    as is anything not on that list, such as math, so a run inside a text box in a
    `w:drawing` is not reached because the walk never descends into a run.
    """
    for child in parent.iterchildren():
        tag = child.tag
        if tag == _R:
            yield cast("CT_R", child)
        elif tag in _ACCEPTED_VIEW_CONTAINERS:
            yield from iter_accepted_runs(child)
