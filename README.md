# renderPN

A small browser-only tool that converts a unique PN Word documents
(`.docx`) into clean, semantic HTML you can paste straight into a webpage.

Nothing is uploaded anywhere. The file is read and converted entirely in
your browser; refreshing the page discards everything.

## Using it

1. Drop in a `.docx` file, or click **Choose file**.
2. By default you get **By section** view: one card per notice
   section found in the document, each with its own HTML and its own
   **Copy HTML** button, so you can paste each notice somewhere different.
3. Switch to **Full document** to see (and copy) the whole file's HTML as
   one block instead.
5. **Start over** (or refresh the page) to convert another document.

There's no editing step. If a rule below misfires on a particular document,
fix the copied HTML in whatever tool you're pasting it into — the converter
intentionally never guesses or deletes content, so nothing is silently
dropped, but nothing is corrected after the fact either.

## Conversion rules

- A paragraph where every run of text is bold and colored the section-header
  blue marks the **start of a new notice section** — this is what
  splits the document into the separate cards shown in "By section" view.
  A hyperlink that happens to be bold and a *different* blue inside an
  ordinary paragraph doesn't trigger a false split, because the whole
  paragraph has to match, not just some text inside it.
- Bold formatting (`<strong>`) only ever appears in two places in the
  output: the section header itself, and the closing "Name / Job title /
  Dated …" signature block (see below). Bold anywhere else in the source
  document — a lead-in like "PLEASE NOTE:-", a bold-styled link, or
  anything else — is intentionally dropped, since only those two are
  actually meant to stand out; italic and underline aren't affected by
  this, only bold. This is the one rule in this list that discards
  formatting rather than preserving it, so if a document turns out to use
  bold for some other meaningful purpose, it'll be flattened along with
  everything else.
- The closing "Name / Job title / Dated …" block is one Word paragraph in
  these documents (name and job title joined by a line break, job title
  and the date joined by a tab), but is split into three separate
  `<p><strong>…</strong></p>` tags — one per field — since a single bolded
  paragraph reads as one continuous statement rather than three distinct
  facts. This only fires when the whole paragraph is bold and its last
  segment literally starts with "Dated", so it can't misfire on other
  paragraphs that use tabs or line breaks for unrelated layout reasons
  (e.g. a numbered clause listing several route names on their own lines,
  which stays one list item).
- Typed list markers ("1.", "2.", "•", etc., followed by a tab — the
  pattern these documents actually use instead of Word's built-in list
  numbering) are converted into real `<ol>`/`<ul>`/`<li>` markup. Indent
  level is read from the paragraph's indent, so nested bullets under a
  numbered clause come out as a nested `<ul>` inside that `<li>`. Each
  section's own list numbering restarts at 1, since it's a separate `<ol>`.
- Any fully-uppercase word (2+ letters) is converted to sentence case:
  capitalized if it starts a sentence, lowercased otherwise. This is
  applied mechanically, word by word, with no exception list.
- Links become real `<a href="…">` tags, two ways: a genuine Word
  hyperlink is resolved to its actual target via the document's
  relationship data, and separately, any plain text that merely *looks*
  like a URL (`https://…`, `www…`) gets linked too — the latter matters
  because Word documents often have a URL typed or pasted as styled plain
  text rather than a real inserted hyperlink, which has no link
  destination to resolve at all. Either way, the link's visible text is
  left exactly as-is rather than run through sentence-casing, so it can't
  drift out of sync with where it actually points.
- No HTML comments are ever produced.
- The conversion never deletes text — see known quirks below for the two
  places the rules above can still produce a result worth double-checking.

### Known quirks from the literal ALL-CAPS rule

The ALL-CAPS → sentence-case rule has one exception: a fully-uppercase
fragment glued directly to a "/" (e.g. a suffix like `REF` in a reference
code such as `2026/1234/REF`) is left uppercase, since that's a reference
code, not a shouted word. Any other fully-uppercase acronym elsewhere in
the text still gets lowercased along with everything else, since there's
no general way to tell an intentional acronym from emphasis. Fix those by
hand wherever you paste the copied HTML.

The section-splitting rule also assumes the document actually starts with
a section header. If it doesn't, whatever comes before the first one is
still kept — it just becomes its own unlabeled leading section rather than
being dropped.

## How it's built

- No backend, no build step, no dependencies installed locally — everything
  is loaded from a CDN at a pinned version:
  - [JSZip](https://stuk.github.io/jszip/) unzips the uploaded `.docx` and
    reads `word/document.xml`.
  - The document's own XML is parsed and converted by hand
    (`js/docxParser.js`) rather than via a library like mammoth.js, because
    these documents don't use Word's built-in list numbering, and mammoth's
    style-map DSL has no way to key formatting off font color for the
    section-boundary signal above anyway. It returns both the list of
    per-section HTML strings and the full combined HTML.
  - `js/cleanHtml.js` formats that (otherwise compact) generated HTML for
    display/copying, indenting block tags without disturbing inline text.
  - `js/app.js` wires up the upload flow and renders one card per section
    (from a `<template>` in `index.html`), plus the section/full-document
    view toggle.
