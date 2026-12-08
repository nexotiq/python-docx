# Upstream style guide (as practised)

Upstream has no CONTRIBUTING file and no written style guide (web search found none,
2026-12-08). These notes come from pyproject.toml, the Makefile, tox.ini and the most
recent feature added the upstream way: comments, in v1.2.0. Follow them so the fork
stays easy to merge with upstream and could be offered back to it.

## Tooling and gates

- **ruff**: line length 100. Rules: C4, COM, E, F, I (isort, `docx` first-party), a few
  PLR/UP rules, PT and SIM. `ruff format` is used, and master is clean on both
  `check` and `format --check`.
- **pyright strict** over `src/docx` and `tests`, with stubs in `./typings`.
  `reportUnnecessaryTypeIgnoreComment` is on, so a `# pyright: ignore[...]` that isn't
  needed is itself an error. Keep every ignore narrow and justified.
- **pytest** treats every warning as an error. Only Python 3.9+ syntax, with
  `from __future__ import annotations` at the top of every module.
  - Local roadblock: the current pyparsing raises deprecation warnings, so for now run
    with `-W ignore::DeprecationWarning`. Don't change upstream's config for it.
- **behave** acceptance tests: `features/*.feature` plus `features/steps/*.py`. Master
  baseline: 650 scenarios pass.
- Every change must keep `pytest`, `behave --tags=-wip`, `ruff check`,
  `ruff format --check` and pyright all clean.

## Architecture: two layers, keep them apart

1. **oxml layer** (`src/docx/oxml/...`): custom lxml element classes named `CT_<SchemaType>`
   (e.g. `CT_Hyperlink`), registered in `oxml/__init__.py` with `register_element_cls("w:x",
   CT_X)`.
   - Children and attributes are declared with xmlchemy descriptors: `ZeroOrOne`,
     `ZeroOrMore`, `OneAndOnlyOne`, `OptionalAttribute`, `RequiredAttribute`, typed with
     the simple types in `oxml/simpletypes.py`.
   - When a sequence matters, list the `successors=`.
   - Add type declarations for the methods the metaclass generates (`r_lst: List[CT_R]`,
     `get_or_add_x: Callable[[], CT_X]`).
   - XML lookups use `self.xpath("./w:r | ./w:hyperlink")`. Attribute and element names
     keep their XML camelCase (`lastRenderedPageBreaks`, `trackRevisions_val`).
   - New elements are built with `OxmlElement` or `parse_xml(f'<w:x {nsdecls("w")} .../>')`.
2. **Proxy / API layer** (`src/docx/<feature>.py`, `src/docx/text/...`): plain classes
   wrapping an element. Each subclasses `Parented` or `StoryChild` (or `ElementProxy`),
   takes `(element, parent)`, and stores `self._element` plus a named alias
   (`self._hyperlink`).
   - Public names are snake_case and read like English (`contains_page_break`,
     `fragment`, `comment_id`).
   - The proxy layer never builds XML by hand. It calls oxml methods.

## Docstrings and comments

- Every module, class and public member has a docstring. The first line is one summary
  sentence. Further paragraphs explain the behaviour in Word terms, including edge cases
  and "why".
- References to code use backticks (`w:hyperlink`, `.address`). User docs use Sphinx
  substitutions like `|Run|`.
- Inline comments use the style `# -- like this --`.

## Tests

- **Unit tests** go in `tests/` and mirror the src path (`tests/text/test_hyperlink.py`).
  - Test classes are `Describe<Class>` with a one-line docstring. Test names start with
    `it_`, `its_`, `they_`, `and_` or `but_` and read as sentences
    (`it_knows_the_hyperlink_address`, `but_it_returns_None_when_...`).
  - Each test has three blocks separated by blank lines: arrange, act, assert.
  - Inputs come from `@pytest.mark.parametrize(("a", "b"), [...])` tables using **cxml**
    strings, e.g. `'w:p/(w:r/w:t"a",w:ins{w:id=1,w:author=x}/w:r/w:t"b")'`, parsed with
    `tests/unitutil/cxml.element()`. Expected XML is written in cxml too.
  - Collaborators are mocked with `tests/unitutil/mock` (`instance_mock`, `class_mock`,
    `FixtureRequest`), using fixtures ending in `_` (`package_`, `comments_part_`).
- **Acceptance tests** have one feature file per API surface (`doc-comments.feature`,
  `hlk-props.feature`), with a "Feature / In order to / As a developer / I need"
  header. They use Scenario Outlines with Examples tables. Steps are grouped under
  `# given / # when / # then` banners.
  - Test documents come from `features/steps/test_files/*.docx` via `helpers.test_docx()`.
- **Order of work** (as in upstream's comments history): first an `xfail:` acceptance
  test, then one commit per small API member, each with its unit tests and with the
  acceptance test moved off wip. User docs come last.

## Design docs

`docs/dev/analysis/features/<feature>.rst` gets a page per feature before any code. It
holds:
- a prose explanation;
- **Word Behavior**: observed behaviour;
- **MS API**: the VBA object model, for naming;
- **Candidate Protocol**: example REPL sessions with the intended API;
- **XML Semantics** and **Schema excerpts**.

User docs go in `docs/user/<feature>.rst`, and the API reference in `docs/api/*.rst`
(autodoc).

## Commit messages

`<area>: <imperative summary>`, lowercase, no period. Areas seen recently: `rfctr`,
`acpt`, `docs`, `fix`, `xfail`, `build`, `release`, or the feature itself (`comments`,
`hdr`, `tbl`, `para`, `hlink`). Example: `comments: add Comment.author`. Keep commits
small, one API member per commit.

## Clean-room adjustments for this fork

- **Test documents.** Upstream's `test_files/*.docx` are Word-saved; ours can't be,
  because no Word-produced file may be committed. Build fixtures in code (cxml, or
  python-docx plus XML written by hand from the ECMA-376 schema), or have a script
  generate them. Check Word's behaviour against them in the VM, and record what it does
  as a written spec.
- **"Word Behavior" sections** come only from the behaviour specs written by the
  separate Word-operating session. Cite the spec, not Word output.
- **"MS API" sections** may cite public Microsoft documentation for naming, but must not
  copy interface text.
- **Commit trailers.** Each commit carries this session's attribution trailer. Before
  committing: my own PII review, then `bash tools/piicheck.sh`.
