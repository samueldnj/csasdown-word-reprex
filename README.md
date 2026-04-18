# csasdown Word-won't-open reprex

Minimal reproducer for Microsoft Word refusing to open
`.docx` files rendered by
[`csasdown`](https://github.com/pbs-assess/csasdown). The
rendered file opens in Pages (macOS) and passes
`xmllint` validation, but Word shows:

> Word experienced an error trying to open the file.

## The bug

`csasdown:::add_resdoc_word_frontmatter2()` merges three
docx files (titlepage template + frontmatter template +
bookdown body) using `officer::body_import_docx()`. The
merge does not deduplicate namespace declarations on the
root `<w:document>` element, so each merge appends
aliased prefixes (`xmlns:w141="..."`, `xmlns:w142="..."`,
... up to `w14N`, and similar for `mml`, `cx`). The
aliased prefixes point at the same URIs already declared
with the canonical prefix, and none are referenced in the
body.

The resulting docx is XML-valid but Word's stricter OOXML
parser rejects it.

## Reproducing

```sh
cd baseline
Rscript -e 'csasdown::render()'
python3 ../scripts/count_namespaces.py _book/resdoc.docx
```

Expected output: ~60+ aliased namespace declarations on
the root element, even though the skeleton has no custom
content.

## Workaround

The post-render script `scripts/fix_namespaces.py`
strips aliased prefixes whose base prefix already
declares the same URI. After running it, Word opens the
file.

## CI

`.github/workflows/reprex.yml` renders on
ubuntu-latest / macos-latest / windows-latest and
uploads the rendered docx as an artifact. On Windows,
the Open XML SDK validator is run as a proxy for Word's
strict parser.
