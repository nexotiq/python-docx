"""Test suite for the docx.oxml.text.inline module."""

from __future__ import annotations

import pytest

from docx.oxml.ns import qn
from docx.oxml.text.inline import RunView, iter_runs

from ...unitutil.cxml import element

_INS = "w:ins{w:id=1,w:author=x}"
_DEL = "w:del{w:id=2,w:author=x}"


class Describe_iter_runs:
    """Unit-test suite for `docx.oxml.text.inline.iter_runs()`."""

    @pytest.mark.parametrize(
        ("cxml", "accepted", "original"),
        [
            # -- plain runs are in both views --
            ('w:p/(w:r/w:t"a",w:r/w:t"b")', "a b", "a b"),
            # -- an insertion is only in the accepted view, a deletion only in the original --
            (f'w:p/(w:r/w:t"a",{_INS}/w:r/w:t"b",{_DEL}/w:r/w:t"c")', "a b", "a c"),
            # -- moved text is in the accepted view at its destination, in the original at
            # -- its source --
            (
                'w:p/(w:moveFrom{w:id=1,w:author=x}/w:r/w:t"src",'
                'w:moveTo{w:id=2,w:author=x}/w:r/w:t"dst")',
                "dst",
                "src",
            ),
            # -- "delete on insert": text inserted then deleted is in neither view --
            (f'w:p/(w:r/w:t"a",{_INS}/{_DEL}/w:r/w:t"x")', "a", "a"),
            # -- the same holds whichever way round the wrappers nest --
            (f'w:p/(w:r/w:t"a",{_DEL}/{_INS}/w:r/w:t"x")', "a", "a"),
            # -- transparent containers are descended in both views, to any depth --
            (
                f'w:p/w:sdt/(w:sdtPr,w:sdtContent/w:hyperlink/({_INS}/w:r/w:t"i",'
                f'{_DEL}/w:r/w:t"d",w:smartTag{{w:uri=u,w:element=e}}/w:r/w:t"s"))',
                "i s",
                "d s",
            ),
            ('w:p/w:fldSimple{w:instr=PAGE}/w:r/w:t"7"', "7", "7"),
            ('w:p/w:customXml{w:element=e}/w:r/w:t"c"', "c", "c"),
            ('w:p/(w:dir{w:val=rtl}/w:r/w:t"d",w:bdo{w:val=ltr}/w:r/w:t"b")', "d b", "d b"),
            # -- the walk never descends into a run, its properties or unknown elements --
            ('w:p/(w:pPr,w:r/(w:rPr,w:t"a"),w:proofErr,w:bookmarkStart)', "a", "a"),
            ("w:p", "", ""),
        ],
    )
    def it_generates_the_runs_in_each_view(self, cxml: str, accepted: str, original: str):
        p = element(cxml)

        # -- deleted runs here use `w:t` rather than `w:delText` so `CT_R.text` reads them;
        # -- this tests which runs are visited, not how deleted text is read --
        def texts(view: RunView) -> str:
            return " ".join(r.text for r in iter_runs(p, view))

        assert texts("accepted") == accepted
        assert texts("original") == original

    def it_returns_deleted_runs_as_is_leaving_delText_to_the_caller(self):
        p = element(f'w:p/(w:r/w:t"keep",{_DEL}/w:r/w:delText"gone")')

        runs = list(iter_runs(p, "original"))

        # -- the deleted run is visited, but `CT_R.text` does not read `w:delText`, so a
        # -- consumer that wants the original text must read `w:delText` itself --
        assert [r.text for r in runs] == ["keep", ""]
        assert [c.tag for c in runs[1].iterchildren()] == [qn("w:delText")]
        assert runs[1][0].text == "gone"

    def it_defaults_to_the_accepted_view(self):
        p = element(f'w:p/({_INS}/w:r/w:t"new",{_DEL}/w:r/w:t"old")')

        runs = list(iter_runs(p))

        assert [r.text for r in runs] == ["new"]

    def it_works_on_any_run_container_not_only_a_paragraph(self):
        hyperlink = element(f'w:hyperlink/(w:r/w:t"a",{_INS}/w:r/w:t"b")')

        runs = list(iter_runs(hyperlink))

        assert [r.text for r in runs] == ["a", "b"]

    def it_rejects_an_unknown_view(self):
        with pytest.raises(ValueError, match="view must be"):
            list(iter_runs(element("w:p"), "final"))  # pyright: ignore[reportArgumentType]
