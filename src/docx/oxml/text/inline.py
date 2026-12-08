"""Traversal of inline (run-level) content in a paragraph or similar run container.

A `w:p` element does not hold all of its runs as direct children. Per the ISO/IEC 29500
schema (`EG_PContent`, `EG_ContentRunContent` and `EG_RunLevelElts`), runs can be
nested, to any depth, in hyperlinks, simple fields, content controls, smart tags,
custom-XML elements, bidirectional-text elements, and tracked-change (revision)
elements.

`iter_runs()` is meant to be the single place that decides which of those runs belong
to a given view of the text, so that every consumer sees the same runs in the same
order. Current consumers: `CT_P.text` and `CT_Hyperlink.text`. Not yet migrated:
`Paragraph.runs`, `Hyperlink.runs` and `Paragraph.iter_inner_content()` still list only
direct-child runs (changing them is a compatibility decision), and table-cell emptiness
checks and rendered page-break handling also still look only at direct children.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Iterator, Literal, cast

from docx.oxml.ns import qn

if TYPE_CHECKING:
    # -- `w:ins`, `w:sdt` and the other containers have no custom element class, so they
    # -- parse as plain lxml elements rather than `BaseOxmlElement` --
    from lxml.etree import _Element as etree_Element  # pyright: ignore[reportPrivateUsage]

    from docx.oxml.text.run import CT_R

RunView = Literal["accepted", "original"]
"""Which reading of tracked changes to traverse.

- `"accepted"`: the text as it currently reads, i.e. with every tracked change
  accepted. Runs in insertions (`w:ins`, `w:moveTo`) are included and runs in deletions
  (`w:del`, `w:moveFrom`) are not.
- `"original"`: the text as it read before the tracked changes, i.e. with every tracked
  change rejected. Runs in deletions are included and runs in insertions are not.
"""

_R = qn("w:r")

# -- containers whose runs belong to every view. `w:sdt` itself holds only properties
# -- and a `w:sdtContent` child; the runs are in the `w:sdtContent`. --
_TRANSPARENT = frozenset(
    qn(tag)
    for tag in (
        "w:bdo",
        "w:customXml",
        "w:dir",
        "w:fldSimple",
        "w:hyperlink",
        "w:sdt",
        "w:sdtContent",
        "w:smartTag",
    )
)
_INSERTION = frozenset((qn("w:ins"), qn("w:moveTo")))
_DELETION = frozenset((qn("w:del"), qn("w:moveFrom")))

# -- for each view, the containers whose runs belong to it --
_CONTAINERS: dict[str, frozenset[str]] = {
    "accepted": _TRANSPARENT | _INSERTION,
    "original": _TRANSPARENT | _DELETION,
}


def iter_runs(parent: etree_Element, view: RunView = "accepted") -> Iterator[CT_R]:
    """Generate each `w:r` in `parent` that belongs to `view`, in document order.

    `parent` is any run container, typically a `w:p` or `w:hyperlink`. Runs nested in
    hyperlinks, simple fields, content controls, smart tags, custom-XML and `w:dir` or
    `w:bdo` elements belong to both views. Runs in a tracked insertion belong only to the
    `"accepted"` view and runs in a tracked deletion only to the `"original"` view, so a
    run in a deletion nested in an insertion (or the reverse) belongs to neither.

    The walk never descends into a run, so a paragraph in a text box inside a
    `w:drawing` is not reached, and it skips any element not listed above, such as math
    (`m:oMath`) and `mc:AlternateContent`.

    Note that in the `"original"` view a deleted run holds its text in `w:delText`
    rather than `w:t`; reading that text is the caller's concern.
    """
    containers = _CONTAINERS.get(view)
    if containers is None:
        raise ValueError(f"view must be 'accepted' or 'original', got {view!r}")
    return _iter_runs(parent, containers)


def _iter_runs(parent: etree_Element, containers: frozenset[str]) -> Iterator[CT_R]:
    for child in parent.iterchildren():
        tag = child.tag
        if tag == _R:
            yield cast("CT_R", child)
        elif tag in containers:
            yield from _iter_runs(child, containers)
