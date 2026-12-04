# DOCX tracked changes — read path

Status: approved for implementation (read path only)
Date: 2024-01-15
Driver: an LLM needs to see what changed, who changed it, and when, inside a legal DOCX, without losing the surrounding prose.

## 1. Problem

`batdoc` prints a DOCX as if every tracked change were already accepted.

`word/document.xml` stores revisions as `w:ins` and `w:del` (and moves as `w:moveTo` and `w:moveFrom`). Each element carries `w:author` and `w:date`. Inserted text is a normal `w:t`, and so is `w:moveFrom` text (MoveFromRun uses `w:t`); only `w:del` stores its text as `w:delText`. The paragraph walker ignores the revision wrappers. The run parser reads `w:t` and never reads `w:delText`. Insertions survive as ordinary text. Deletions disappear. The author and the time are dropped.

Comments already print at the end of the document, grouped by author. This spec does not change that.

Writing redlines back into a DOCX is out of scope. No `--redline`, no `--author`, no edit list.

## 2. Goal

A read-only switch, `ExtractOptions.revisions` and the CLI flag `--revisions`, that keeps the document in order and wraps each tracked span in HTML `<ins>` and `<del>`.

Default stays the accepted text. Existing callers, tests, and the WASM exports keep today's output.

## 3. Markup

CommonMark leaves raw HTML in place. `<ins>` and `<del>` are the HTML elements for this, and both already have a `datetime` attribute. The author is not a URL, so it goes in `data-author`, not `cite`.

A replacement is the deletion and the insertion next to each other. Do not invent a third syntax and do not merge them into one tag.

```html
<del datetime="2024-01-15T09:00:00Z" data-author="Ada">colour</del><ins datetime="2024-01-15T09:00:00Z" data-author="Ada">color</ins>
```

Rules:

- `w:ins` and `w:moveTo` render as `<ins>`. `w:del` and `w:moveFrom` render as `<del>`.
- `datetime` is the `w:date` value, unchanged. Omit the attribute when `w:date` is missing or empty.
- `data-author` is the `w:author` value. Omit the attribute when `w:author` is missing or empty.
- Still emit the tag when both attributes are missing.
- Do not emit `w:id`.
- Escape text content with `&amp;`, `&lt;`, and `&gt;`. Escape attribute values with those plus `&quot;`. Attribute values also escape newline, carriage return, and tab as the numeric character references `&#10;`, `&#13;`, and `&#9;`, so they cannot break out of the quoted attribute.
- An empty revision (no characters) emits nothing; a whitespace-only revision still gets its tag.
- The same tags are used in markdown and in plain text. One dialect.
- Bold, italic, and hyperlinks stay markdown, inside the tag: `<ins datetime="..." data-author="...">**bold**</ins>`, `<ins ...>[label](https://example.com)</ins>`.
- A revision boundary splits markdown grouping. A bold inserted word must not merge with a neighboring bold run into one `**` pair that swallows the tag. A hyperlink groups only across runs that share the same URL and the same revision.
- Unchanged text is unchanged. No braces, no pipes, no arrow.
- Paragraph-mark changes (`w:pPrChange`), run-property changes (`w:rPrChange`), and other formatting-only revisions are ignored.
- Comments, footnotes, and endnotes keep their current trailers. A revision inside one of those parts is rendered with the same tags when that part is already parsed.

## 4. Where the context lives

`w:ins` and `w:del` wrap runs, and they can also wrap one or more paragraphs. The author is on the wrapper, not on the run.

The block walker (`parse_block_children`) and the paragraph walker both have to see the open wrapper. A stack of `{ kind, author, date }` pushed on the start tag and popped on the end tag is the context for every run parsed inside it. The innermost open wrapper wins.

`w:del` stores its text as `w:delText`; `w:ins`, `w:moveTo`, and `w:moveFrom` use `w:t`. With `revisions` on, a deletion context reads both `w:t` and `w:delText` — Word writes only one for a given text, so there is no second copy. With `revisions` off, behavior stays today's: read every `w:t`, ignore `w:delText`.

With `revisions` off, behavior is exactly today's: read `w:t`, ignore `w:delText`, ignore authors. Do not pay for the tags.

A paragraph whose only content is a deletion is empty today and is omitted. With `revisions` on, the `<del>` makes it non-empty and it is printed. That applies to body paragraphs and to table cells.

## 5. API and CLI

`ExtractOptions` gains `pub revisions: bool`, default `false`. List it in the manual `Debug` impl. Struct literals that name every field need the new field. Literals that already end in `..Default::default()` do not.

The CLI flag is `--revisions`. It takes no value. Document it in the usage string next to the other DOCX options, in one or two sentences: show Word tracked changes as `<ins>` and `<del>` with author and time. Mention it in `README.md` where DOCX output is described. Do not add a WASM argument. WASM keeps `revisions: false` through `Default`.

`--plain` and `--markdown` both honor the flag. The default mode does too, once the flag is set.

## 6. Tests

Add fixture tests beside the existing DOCX tests. Build the smallest `word/document.xml` that proves each case. Do not depend on a real legal document.

Cover at least:

- `revisions: false` keeps inserted `w:t` and drops `w:delText`.
- `revisions: true` emits `<del>` and `<ins>` with `data-author` and `datetime` taken from the wrapper.
- Adjacent delete-then-insert by the same author at the same time stays two tags, in document order, with the unchanged words around them.
- Missing author, missing date, and an author containing `"` and `&`.
- Text containing `<` and `&`.
- A bold run inside `w:ins` renders the markdown emphasis inside the tag.
- A revision inside a table cell.
- A `w:del` that wraps a whole paragraph.
- `w:moveFrom` / `w:moveTo` use `<del>` / `<ins>`.
- A document with no revisions is byte-identical to today's output when the flag is on.
- A comment trailer is still present and still not wrapped as a revision.

A CLI test is required only if the repo already has a pattern for asserting flag wiring. Otherwise a unit test that the flag sets `ExtractOptions.revisions` is enough, and the usage string contains `--revisions`.

## 7. Out of scope

- Producing or modifying a DOCX.
- Accepting or rejecting revisions.
- `w:pPrChange`, `w:rPrChange`, and other property-only changes.
- Numbering or formatting of the comment trailer.
- Headers and footers that this crate does not already extract.
- A new dependency.

## 8. Verification

`cargo fmt -p batdoc-core -- --check` and `cargo test -p batdoc-core --lib`.

If `cargo` fails with `unknown proxy name: 'T3-Code'`, the process name was rewritten. Run it as `bash -c 'exec -a cargo /sbin/cargo test -p batdoc-core --lib'` (and the same prefix for `fmt`).

Do not open a pull request. Commit the implementation on this branch.
