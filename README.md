# csasdown Word-won't-open reprex

Minimal reproducer for Microsoft Word refusing to open
`.docx` files rendered by
[`csasdown`](https://github.com/pbs-assess/csasdown) (the
DFO/CSAS Rmarkdown/bookdown template used for Research
Documents, Science Responses, Tech Reports, etc.).

## The problem

After rendering a csasdown Research Document, opening the
resulting `_book/resdoc.docx` in Microsoft Word (macOS,
tested with Word 16.95) produces:

> Word experienced an error trying to open the file.
> Try these suggestions.
> * Check the file permissions for the document or drive.
> * Make sure there is sufficient free memory and disk
>   space.
> * Open the file with the Text Recovery converter.

Same file:
- **Pages (macOS)** opens it fine.
- **`xmllint --noout`** passes — the XML is well-formed.
- **`unzip -t`** passes — the ZIP container is intact.
- No `documentProtection` / `writeProtection` flags in
  `word/settings.xml`.

So the file is XML-valid and ZIP-valid, but Word's
stricter OOXML parser rejects it. Windows behaviour is not
yet confirmed — that's one goal of the CI.

## Root cause (working hypothesis)

`csasdown:::add_resdoc_word_frontmatter2()` is the
post-render step that stitches together three docx files:

1. `resdoc-frontmatter-english2.docx` (titlepage +
   frontmatter template, bundled with csasdown)
2. bookdown's body output (`_book/resdoc.docx`)
3. abstract / section breaks / TOC inserted via `officer`

The merge uses `officer::body_import_docx()`, which does
not deduplicate namespace declarations on the root
`<w:document>` element. Each merge appends **aliased
prefixes** that point at URIs already declared:

```
xmlns:mml="http://www.w3.org/1998/Math/MathML"
xmlns:mml1="http://www.w3.org/1998/Math/MathML"
xmlns:mml2="http://www.w3.org/1998/Math/MathML"
...
xmlns:mml60="http://www.w3.org/1998/Math/MathML"

xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
xmlns:w141="http://schemas.microsoft.com/office/word/2010/wordml"
xmlns:w142="http://schemas.microsoft.com/office/word/2010/wordml"
...
```

None of the aliased prefixes (`mml1`..`mmlN`, `w141`..
`w14N`, `cx1`..`cxN`) are referenced anywhere in the body.
They are purely vestigial.

A baseline `csasdown::draft(type = 'resdoc')` skeleton
with **zero custom content** already produces 30+ aliased
declarations. A full-length Research Document produces
100+.

## Reproducing locally

```sh
cd baseline
Rscript -e 'csasdown::render()'
python3 ../scripts/count_namespaces.py _book/resdoc.docx
```

Expected: the script prints a count > 0 and exits
non-zero. Example output from the skeleton:

```
baseline/_book/resdoc.docx: 63 total xmlns decls on root,
  31 aliased
  w14 has 31 aliases: w141..w1431
```

Open `_book/resdoc.docx` in Microsoft Word to confirm it
refuses. (Pages will open it.)

## Reproducing in CI

`.github/workflows/reprex.yml` runs the full flow on
`ubuntu-latest`, `macos-latest`, and `windows-latest`:

1. Install R (release) + pandoc
2. Install csasdown from `pbs-assess/csasdown` main
3. `csasdown::render()` the baseline skeleton
4. Count aliased namespaces (pre-fix) — expected
   non-zero on all three OSes, confirms the bug is in R
   code, not OS-specific
5. Apply `scripts/fix_namespaces.py` workaround
6. Count aliased namespaces (post-fix) — expected zero
7. On Windows: validate the original docx with
   Microsoft's **Open XML SDK** (`OpenXmlValidator`),
   the closest public proxy for Word's OOXML parser
8. Upload the rendered docx as an artifact per OS

Artifacts let reviewers (and csasdown maintainers) grab
the file and try to open it in Word themselves.

## Workaround

`scripts/fix_namespaces.py` strips every
`xmlns:<prefix><digits>="<uri>"` on the root
`<w:document>` where an `xmlns:<base>="<uri>"` (same URI,
no digits) already exists. Body content is untouched —
the aliased prefixes are never used in elements or
attributes, so removing them is safe.

After running the fix, Word opens the file. This is a
band-aid; the proper fix is upstream in csasdown /
`officer`.

## Current status / what's been tried

- [x] Confirmed XML-valid, ZIP-valid, no doc protection
- [x] Confirmed GIFs in titlepage template are not the
      issue (kept intact after fix; Word still opens)
- [x] Confirmed `com.apple.quarantine` xattr is a separate
      macOS issue (triggers Word Protected View once the
      file *does* open; unrelated to the won't-open bug)
- [x] Minimal reprex reproduces with bare
      `csasdown::draft(type='resdoc')` skeleton
- [x] Workaround (`fix_namespaces.py`) confirmed to
      restore openability on macOS Word
- [ ] CI matrix confirms bug reproduces on
      ubuntu/macos/windows
- [ ] Open XML SDK validator confirms Word-family
      rejection
- [ ] Upstream issue filed against `pbs-assess/csasdown`

## Next steps when picking this back up

1. Push this repo (`gh repo create csasdown-word-reprex
   --public --source=. --push`), trigger the workflow,
   review artifacts.
2. If Open XML SDK flags duplicate-namespace errors,
   attach that output to the upstream issue.
3. Open issue at
   https://github.com/pbs-assess/csasdown/issues titled
   "Rendered .docx fails to open in Microsoft Word due
   to duplicate namespace declarations from
   `add_resdoc_word_frontmatter2`". Link this reprex
   repo. Suggest fix: dedupe namespaces on
   `<w:document>` root after the officer merges in
   `add_resdoc_word_frontmatter2`, or upstream in
   `officer::body_import_docx`.
4. (Optional) send a PR against csasdown embedding a
   Python or R version of the dedupe step as the final
   line of `add_resdoc_word_frontmatter2`.

## Related files in the parent project

The workaround is live in the sablefish OM ResDoc at
`../2025_CSA_OperatingModel/sablefishOM_ResDoc/`:

- `fix_docx_mathml.py` — same logic as
  `scripts/fix_namespaces.py` plus a `xattr -c` call to
  clear macOS quarantine.
- `Makefile` — `make docx` runs the render then the fix
  automatically.

## Environment

- macOS 15 (Darwin 25.3), R 4.4, pandoc (via
  homebrew), csasdown 0.0.0.90016, Word for Mac 16.95.
