//! OOXML `.docx` (Office Open XML) format parser.
//!
//! Unzips the `.docx` archive and streams `word/document.xml` with `quick-xml`.
//! Paragraphs and table rows are rendered as they close and then dropped.
//! Comments, footnotes, and endnotes are still parsed into [`Block`] trees
//! for the trailers.

use quick_xml::events::Event;
use quick_xml::reader::Reader;
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
#[cfg(test)]
use std::io::Read;
use std::io::{BufRead, Cursor};
use zip::ZipArchive;

use crate::markup;
use crate::xml_util::{self, get_attr, Rels};
use crate::ExtractOptions;
use crate::ExtractSink;

/// Extracted document structure for rich output.
#[derive(Debug)]
enum Block {
    Paragraph {
        style: ParaStyle,
        runs: Vec<Run>,
    },
    Table {
        rows: Vec<Row>,
    }, // rows -> cells -> blocks
    /// An embedded image: the ZIP path of the image data, plus optional
    /// markdown reference (`--images`) and optional OCR text (`--ocr`).
    Image {
        /// ZIP path of the embedded image (e.g. `word/media/image1.png`).
        path: String,
        /// Inline markdown reference (`![][imageN]`) when `--images` is set.
        markdown: Option<String>,
        /// OCR'd text of the image when `--ocr` is set.
        ocr_text: Option<String>,
    },
}

#[derive(Debug, Clone, Default)]
struct ParaStyle {
    heading_level: u8, // 0 = normal, 1-9 = heading
    list_level: Option<u8>,
}

/// A footnote or endnote reference marker inside a paragraph.
///
/// The `usize` is the display index (1-based) to render in the output;
/// how that index is derived from the document's footnote/endnote parts
/// is handled by the parser (see the extraction-fidelity plan).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum NoteMarker {
    Footnote(usize), // display_index
    Endnote(usize),  // display_index
}

/// The kind of a tracked-change wrapper: `w:ins`/`w:moveTo` insert,
/// `w:del`/`w:moveFrom` delete.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RevisionKind {
    Ins,
    Del,
}

/// An open tracked-change wrapper (`w:ins`, `w:del`, `w:moveTo`,
/// `w:moveFrom`).
///
/// Runs parsed inside the wrapper carry a clone of it. When
/// `ExtractOptions::revisions` is set, rendering wraps each same-revision run
/// group in an `<ins>`/`<del>` tag carrying the wrapper's author and date.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Revision {
    kind: RevisionKind,
    author: Option<String>,
    date: Option<String>,
}

/// Revision-tracking state threaded through the block and paragraph walkers.
///
/// `enabled` mirrors `ExtractOptions::revisions`. When false the stack is
/// never touched and runs carry no revision, so the default output is
/// unchanged. When true, `stack` holds the open wrappers (innermost last):
/// a wrapper can surround whole paragraphs, so `parse_block_children` pushes
/// the block-level ones and they stay on the stack while their paragraphs
/// are parsed; `parse_paragraph`, the hyperlink walker, and the table-cell
/// walkers push the wrappers that open inside their own subtree. The
/// innermost open wrapper is the context for every run parsed inside it.
struct Revisions {
    enabled: bool,
    stack: Vec<Revision>,
}

impl Revisions {
    const fn new(enabled: bool) -> Self {
        Self {
            enabled,
            stack: Vec::new(),
        }
    }

    /// Push the wrapper a start tag opens (no-op when disabled or when the
    /// element is not a tracked-change wrapper).
    fn push_start(&mut self, e: &quick_xml::events::BytesStart) {
        if self.enabled {
            if let Some(rev) = revision_from_start(e) {
                self.stack.push(rev);
            }
        }
    }

    /// Pop the wrapper an end tag closes (no-op when disabled or when the
    /// element is not a tracked-change wrapper).
    fn pop_end(&mut self, name: &[u8]) {
        if !self.enabled {
            return;
        }
        if let Some(kind) = revision_kind(name) {
            if matches!(self.stack.last(), Some(rev) if rev.kind == kind) {
                self.stack.pop();
            }
        }
    }

    /// The innermost open wrapper, if any.
    fn current(&self) -> Option<&Revision> {
        self.stack.last()
    }
}

/// Map a tracked-change wrapper's local name to its kind.
const fn revision_kind(name: &[u8]) -> Option<RevisionKind> {
    match name {
        b"ins" | b"moveTo" => Some(RevisionKind::Ins),
        b"del" | b"moveFrom" => Some(RevisionKind::Del),
        _ => None,
    }
}

/// Build the [`Revision`] a tracked-change start tag opens, or `None` for
/// any other element.
///
/// Attribute values are XML-unescaped here (quick-xml hands them over raw),
/// because rendering re-escapes them for HTML exactly once.
fn revision_from_start(e: &quick_xml::events::BytesStart) -> Option<Revision> {
    let kind = revision_kind(e.local_name().as_ref())?;
    Some(Revision {
        kind,
        author: get_attr_unescaped(e, b"w:author").or_else(|| get_attr_unescaped(e, b"author")),
        date: get_attr_unescaped(e, b"w:date").or_else(|| get_attr_unescaped(e, b"date")),
    })
}

/// Get an attribute value with XML entities resolved.
///
/// [`get_attr`] returns the raw attribute text (`&amp;` stays `&amp;`).
/// Values that are re-emitted into HTML need the decoded text so they can be
/// escaped exactly once. On a malformed entity the raw value is returned.
fn get_attr_unescaped(e: &quick_xml::events::BytesStart, attr_name: &[u8]) -> Option<String> {
    for attr in e.attributes().flatten() {
        if attr.key.as_ref() == attr_name {
            return attr
                .unescape_value()
                .map(std::borrow::Cow::into_owned)
                .ok()
                .or_else(|| get_attr(e, attr_name));
        }
    }
    None
}

#[derive(Debug, Clone)]
struct Run {
    text: String,
    bold: bool,
    italic: bool,
    /// If this run is inside a hyperlink, the resolved URL.
    link_url: Option<String>,
    /// None = ordinary text; Some = marker run with empty `text`.
    marker: Option<NoteMarker>,
    /// The tracked-change wrapper this run sits inside, when revisions are
    /// being rendered. `None` for unchanged text.
    revision: Option<Revision>,
}

impl Run {
    /// Create an ordinary text run.
    fn text(s: impl Into<String>) -> Self {
        Self {
            text: s.into(),
            bold: false,
            italic: false,
            link_url: None,
            marker: None,
            revision: None,
        }
    }

    /// Create a footnote reference marker run (no visible text of its own).
    const fn footnote_ref(display_index: usize) -> Self {
        Self {
            text: String::new(),
            bold: false,
            italic: false,
            link_url: None,
            marker: Some(NoteMarker::Footnote(display_index)),
            revision: None,
        }
    }

    /// Create an endnote reference marker run (no visible text of its own).
    const fn endnote_ref(display_index: usize) -> Self {
        Self {
            text: String::new(),
            bold: false,
            italic: false,
            link_url: None,
            marker: Some(NoteMarker::Endnote(display_index)),
            revision: None,
        }
    }
}

/// A single table cell containing blocks.
type Cell = Vec<Block>;
/// A table row: a sequence of cells.
type Row = Vec<Cell>;

/// Tracks `display_index` assignment for footnote/endnote references.
///
/// One instance per note type (footnotes, endnotes), numbering from 1.
/// The first body reference to a defined `w:id` claims the next index;
/// later references to the same id reuse it.
struct NoteIndex {
    /// w:id → assigned `display_index` (first body reference wins).
    assigned: HashMap<String, usize>,
    /// Whether a definition exists for a w:id (seeded from the note parts by
    /// `parse_docx`; tests seed via `add_defined`).
    defined: HashSet<String>,
    /// Next `display_index` to assign.
    next: usize,
}

impl NoteIndex {
    fn new() -> Self {
        Self {
            assigned: HashMap::new(),
            defined: HashSet::new(),
            next: 1,
        }
    }

    /// Record that a definition exists for a note id, so body references to
    /// it emit a marker. Seeded by `parse_docx` from the note parts; tests
    /// seed it directly to exercise marker assignment.
    fn add_defined(&mut self, id: impl Into<String>) {
        self.defined.insert(id.into());
    }

    /// Returns `Some(display_index)` if defined; assigns next on first sight.
    fn marker_for(&mut self, id: &str) -> Option<usize> {
        if !self.defined.contains(id) {
            return None;
        }
        if let Some(&n) = self.assigned.get(id) {
            return Some(n);
        }
        let n = self.next;
        self.next += 1;
        self.assigned.insert(id.to_string(), n);
        Some(n)
    }
}

impl Default for NoteIndex {
    fn default() -> Self {
        Self::new()
    }
}

/// A document comment from `word/comments.xml`.
///
/// `author` and `blocks` are rendered into a `## Comments` /
/// `--- Comments ---` trailer, grouped into runs of consecutive comments
/// sharing an author. Empty-author comments map to `Anonymous` at parse
/// time. The `id` is parse-side bookkeeping (duplicate ids keep the first
/// occurrence) and is not rendered.
struct Comment {
    /// Dedup key; kept for tests and parse order, not shown in the trailers.
    #[allow(dead_code)]
    id: String,
    author: String,
    blocks: Vec<Block>, // comments can be multi-paragraph
}

/// A footnote or endnote definition from the note parts.
///
/// `display_index` is 0 until the body walk assigns the first reference to
/// this note's `w:id`; notes never referenced in the body keep 0 and are
/// omitted from the trailers, which render only referenced notes in
/// ascending `display_index` order.
struct Note {
    id: String,
    display_index: usize,
    blocks: Vec<Block>,
}

/// Whether any block holds non-whitespace text.
///
/// Used to drop empty extras (e.g. a comment whose body is only separator
/// paragraphs). Marker runs count as empty (they carry no text of their own).
fn blocks_have_text(blocks: &[Block]) -> bool {
    blocks.iter().any(|block| match block {
        Block::Paragraph { runs, .. } => runs.iter().any(|r| !r.text.trim().is_empty()),
        Block::Table { rows } => rows.iter().flatten().any(|cell| blocks_have_text(cell)),
        Block::Image { .. } => false,
    })
}

/// Copy the display indexes the body walk assigned (`index.assigned`) onto
/// the parsed definitions; notes never referenced in the body keep 0.
fn assign_display_indexes(notes: Vec<Note>, index: &NoteIndex) -> Vec<Note> {
    notes
        .into_iter()
        .map(|mut note| {
            note.display_index = index.assigned.get(&note.id).copied().unwrap_or(0);
            note
        })
        .collect()
}

/// Extract plain text from a .docx file.
pub(crate) fn extract_plain(data: &[u8], opts: ExtractOptions) -> crate::error::Result<String> {
    let mut out = String::new();
    extract_plain_to(data, opts, &mut out)?;
    Ok(out)
}

/// Stream plain text from a .docx file into `sink`.
pub(crate) fn extract_plain_to(
    data: &[u8],
    opts: ExtractOptions,
    sink: &mut impl ExtractSink,
) -> crate::error::Result<()> {
    extract_to(
        data,
        ExtractOptions {
            images: false,
            ..opts
        },
        Mode::Plain,
        sink,
    )
}

/// Extract markdown-formatted text from a .docx file.
///
/// When `opts.images` is set, embedded images are extracted and included as
/// reference-style base64 images: `![][imageN]` inline with definitions
/// appended at the end of the document. When `opts.ocr` is set, embedded images
/// are OCR'd and their text is rendered as a blockquote after the image.
pub(crate) fn extract_markdown(data: &[u8], opts: ExtractOptions) -> crate::error::Result<String> {
    let mut out = String::new();
    extract_markdown_to(data, opts, &mut out)?;
    Ok(out)
}

/// Stream markdown from a .docx file into `sink`.
pub(crate) fn extract_markdown_to(
    data: &[u8],
    opts: ExtractOptions,
    sink: &mut impl ExtractSink,
) -> crate::error::Result<()> {
    extract_to(data, opts, Mode::Markdown, sink)
}

#[derive(Clone, Copy)]
enum Mode {
    Plain,
    Markdown,
}

fn xml_error(err: quick_xml::Error) -> crate::error::BatdocError {
    match err {
        quick_xml::Error::Io(io) => {
            crate::error::BatdocError::Io(std::io::Error::new(io.kind(), io.to_string()))
        }
        other => crate::error::BatdocError::Document(other.to_string()),
    }
}

fn extract_to(
    data: &[u8],
    opts: ExtractOptions,
    mode: Mode,
    sink: &mut impl ExtractSink,
) -> crate::error::Result<()> {
    if opts.ocr {
        return extract_to_buffered(data, opts, mode, sink);
    }
    extract_to_streaming(data, opts, mode, sink)
}

fn extract_to_buffered(
    data: &[u8],
    opts: ExtractOptions,
    mode: Mode,
    sink: &mut impl ExtractSink,
) -> crate::error::Result<()> {
    let (blocks, image_defs, comments, footnotes, endnotes) = parse_docx(data, opts)?;
    let out = match mode {
        Mode::Plain => {
            let mut out = render_plain(&blocks);
            append_extras_plain(&mut out, &comments, &footnotes, &endnotes);
            out
        }
        Mode::Markdown => {
            let mut out = render_markdown(&blocks);
            append_extras_markdown(&mut out, &comments, &footnotes, &endnotes);
            if !image_defs.is_empty() {
                for def in &image_defs {
                    out.push_str(def);
                    out.push('\n');
                }
            }
            out
        }
    };
    sink.write_str(&out)
}

struct StreamOut<'a, S: ExtractSink> {
    sink: &'a mut S,
    trailing_newlines: u8,
    wrote: bool,
    plain_first: bool,
    image_counter: usize,
    image_queue: Vec<(String, String)>,
}

impl<'a, S: ExtractSink> StreamOut<'a, S> {
    const fn new(sink: &'a mut S) -> Self {
        Self {
            sink,
            trailing_newlines: 0,
            wrote: false,
            plain_first: true,
            image_counter: 0,
            image_queue: Vec::new(),
        }
    }

    #[allow(clippy::cast_possible_truncation)]
    fn write_str(&mut self, s: &str) -> crate::error::Result<()> {
        if s.is_empty() {
            return Ok(());
        }
        self.sink.write_str(s)?;
        self.wrote = true;
        let bytes = s.as_bytes();
        let mut n = 0u8;
        for &b in bytes.iter().rev() {
            if b == b'\n' {
                n = n.saturating_add(1);
            } else {
                break;
            }
        }
        // `bytes.len() < 256` makes the cast safe; n is already u8 and
        // bounded by the trailing-newline count of the input string.
        if n == bytes.len() as u8 && bytes.len() < 256 {
            self.trailing_newlines = self.trailing_newlines.saturating_add(n);
        } else {
            self.trailing_newlines = n;
        }
        Ok(())
    }

    fn ensure_trailer_blank_line(&mut self) -> crate::error::Result<()> {
        if !self.wrote || self.trailing_newlines >= 2 {
            return Ok(());
        }
        if self.trailing_newlines == 1 {
            self.write_str("\n")
        } else {
            self.write_str("\n\n")
        }
    }
}

fn extract_to_streaming(
    data: &[u8],
    opts: ExtractOptions,
    mode: Mode,
    sink: &mut impl ExtractSink,
) -> crate::error::Result<()> {
    let markdown = matches!(mode, Mode::Markdown);
    let cursor = Cursor::new(data);
    let mut archive = ZipArchive::new(cursor)?;

    let rels = xml_util::load_rels(&mut archive, "word/_rels/document.xml.rels");
    let image_rels = if opts.images {
        xml_util::load_image_rels(&mut archive, "word/_rels/document.xml.rels")
    } else {
        xml_util::Rels::new()
    };

    let comments = parse_comments_part(&mut archive, opts.revisions)?;
    let footnotes = parse_notes_part(
        &mut archive,
        "word/footnotes.xml",
        b"footnote",
        opts.revisions,
    )?;
    let endnotes = parse_notes_part(
        &mut archive,
        "word/endnotes.xml",
        b"endnote",
        opts.revisions,
    )?;

    let mut footnotes_idx = NoteIndex::new();
    let mut endnotes_idx = NoteIndex::new();
    for note in &footnotes {
        if blocks_have_text(&note.blocks) {
            footnotes_idx.add_defined(&note.id);
        }
    }
    for note in &endnotes {
        if blocks_have_text(&note.blocks) {
            endnotes_idx.add_defined(&note.id);
        }
    }

    let mut images = ZipArchive::new(Cursor::new(data))?;
    let mut out = StreamOut::new(sink);
    {
        let mut reader = xml_util::open_xml(&mut archive, "word/document.xml")?;
        let mut buf = Vec::new();
        emit_body(
            &mut reader,
            &mut buf,
            &rels,
            &image_rels,
            &mut footnotes_idx,
            &mut endnotes_idx,
            markdown,
            opts.clone(),
            &mut images,
            &mut out,
        )?;
    }

    let footnotes = assign_display_indexes(footnotes, &footnotes_idx);
    let endnotes = assign_display_indexes(endnotes, &endnotes_idx);

    let mut extras = String::new();
    match mode {
        Mode::Plain => append_extras_plain(&mut extras, &comments, &footnotes, &endnotes),
        Mode::Markdown => append_extras_markdown(&mut extras, &comments, &footnotes, &endnotes),
    }
    if !extras.is_empty() {
        out.ensure_trailer_blank_line()?;
        out.write_str(&extras)?;
    }

    if opts.images {
        let queue = std::mem::take(&mut out.image_queue);
        write_image_defs(&mut images, &queue, &mut out)?;
    }

    Ok(())
}

fn write_image_defs<S: ExtractSink>(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    queue: &[(String, String)],
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    for (id, path) in queue {
        if let Some(data) = xml_util::read_image_from_zip(archive, path, "") {
            if let Some(img_ref) = crate::markup::image_to_base64_ref(&data, id) {
                out.write_str(&img_ref.definition)?;
                out.write_str("\n")?;
            }
        }
    }
    Ok(())
}

fn parse_notes_part(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    path: &str,
    note_tag: &[u8],
    revisions: bool,
) -> crate::error::Result<Vec<Note>> {
    match xml_util::open_xml(archive, path) {
        Ok(mut reader) => {
            let mut buf = Vec::new();
            parse_notes_reader(&mut reader, &mut buf, note_tag, revisions)
        }
        Err(crate::error::BatdocError::Zip(zip::result::ZipError::FileNotFound)) => Ok(Vec::new()),
        Err(e) => Err(e),
    }
}

fn parse_comments_part(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    revisions: bool,
) -> crate::error::Result<Vec<Comment>> {
    match xml_util::open_xml(archive, "word/comments.xml") {
        Ok(mut reader) => {
            let mut buf = Vec::new();
            parse_comments_reader(&mut reader, &mut buf, revisions)
        }
        Err(crate::error::BatdocError::Zip(zip::result::ZipError::FileNotFound)) => Ok(Vec::new()),
        Err(e) => Err(e),
    }
}

#[allow(clippy::too_many_arguments)]
fn emit_body<R: BufRead, S: ExtractSink>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    image_rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    markdown: bool,
    opts: ExtractOptions,
    images: &mut ZipArchive<Cursor<&[u8]>>,
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    let mut tracked = Revisions::new(opts.revisions);
    loop {
        let kind = match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"body" => 1u8,
            Ok(Event::Eof) | Err(_) => 2,
            _ => 0,
        };
        buf.clear();
        match kind {
            1 => {
                emit_block_children(
                    reader,
                    buf,
                    b"body",
                    rels,
                    image_rels,
                    footnotes,
                    endnotes,
                    markdown,
                    opts.clone(),
                    &mut tracked,
                    images,
                    out,
                )?;
            }
            2 => break,
            _ => {}
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn emit_block_children<R: BufRead, S: ExtractSink>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    stop: &[u8],
    rels: &Rels,
    image_rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    markdown: bool,
    opts: ExtractOptions,
    tracked: &mut Revisions,
    images: &mut ZipArchive<Cursor<&[u8]>>,
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    loop {
        let mut start_p = false;
        let mut start_tbl = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                match e.local_name().as_ref() {
                    b"p" => start_p = true,
                    b"tbl" => start_tbl = true,
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == stop {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_p {
            let blocks =
                parse_paragraph(reader, buf, rels, image_rels, footnotes, endnotes, tracked);
            emit_parsed_blocks(blocks, markdown, opts.clone(), images, out)?;
        } else if start_tbl {
            emit_table(
                reader, buf, rels, footnotes, endnotes, markdown, tracked, out,
            )?;
        }
    }
    Ok(())
}

fn emit_parsed_blocks<S: ExtractSink>(
    blocks: Vec<Block>,
    markdown: bool,
    opts: ExtractOptions,
    images: &mut ZipArchive<Cursor<&[u8]>>,
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    for block in blocks {
        match block {
            Block::Paragraph { style, runs } => {
                emit_paragraph(&style, &runs, markdown, out)?;
            }
            Block::Image { path, .. } => {
                emit_image(&path, opts.clone(), images, out)?;
            }
            Block::Table { .. } => {}
        }
    }
    Ok(())
}

fn emit_paragraph<S: ExtractSink>(
    style: &ParaStyle,
    runs: &[Run],
    markdown: bool,
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    if markdown {
        let text = render_runs_markdown(runs);
        let text = text.trim_end();
        if text.is_empty() {
            return Ok(());
        }
        if style.heading_level > 0 && style.heading_level <= 6 {
            for _ in 0..style.heading_level {
                out.write_str("#")?;
            }
            out.write_str(" ")?;
            out.write_str(text)?;
            out.write_str("\n\n")?;
        } else if let Some(level) = style.list_level {
            let indent = "  ".repeat(usize::from(level));
            out.write_str(&indent)?;
            out.write_str("- ")?;
            out.write_str(text)?;
            out.write_str("\n")?;
        } else {
            out.write_str(text)?;
            out.write_str("\n\n")?;
        }
    } else {
        let text = render_runs_plain(runs);
        let text = text.trim_end();
        if text.is_empty() {
            return Ok(());
        }
        if !out.plain_first {
            out.write_str("\n")?;
        }
        out.write_str(text)?;
        out.write_str("\n")?;
        out.plain_first = false;
    }
    Ok(())
}

fn emit_image<S: ExtractSink>(
    path: &str,
    opts: ExtractOptions,
    images: &mut ZipArchive<Cursor<&[u8]>>,
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    let Some(data) = xml_util::read_image_from_zip(images, path, "") else {
        return Ok(());
    };
    if opts.images {
        out.image_counter += 1;
        let id = format!("image{}", out.image_counter);
        if crate::markup::image_to_base64_ref(&data, &id).is_some() {
            out.write_str("![][")?;
            out.write_str(&id)?;
            out.write_str("]\n\n")?;
            out.image_queue.push((id, path.to_string()));
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn emit_table<R: BufRead, S: ExtractSink>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    markdown: bool,
    tracked: &mut Revisions,
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    if markdown {
        return emit_table_markdown(reader, buf, rels, footnotes, endnotes, tracked, out);
    }

    loop {
        let mut start_tr = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                if e.local_name().as_ref() == b"tr" {
                    start_tr = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"tbl" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_tr {
            let cells =
                parse_table_row_text(reader, buf, rels, footnotes, endnotes, false, tracked);
            emit_table_row(&cells, out)?;
        }
    }
    Ok(())
}

/// Markdown branch of [`emit_table`]: buffer just this table's rows (a table
/// is a bounded unit), compute the maximum width, then emit all rows padded
/// to that width — the same shape the buffered `render_block_markdown`
/// produces for ragged tables (later rows wider than the header).
#[allow(clippy::too_many_arguments)]
fn emit_table_markdown<R: BufRead, S: ExtractSink>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    tracked: &mut Revisions,
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    let mut rows: Vec<Vec<String>> = Vec::new();
    loop {
        let mut start_tr = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                if e.local_name().as_ref() == b"tr" {
                    start_tr = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"tbl" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_tr {
            rows.push(parse_table_row_text(
                reader, buf, rels, footnotes, endnotes, true, tracked,
            ));
        }
    }
    if rows.is_empty() {
        return Ok(());
    }
    let ncols = rows.iter().map(Vec::len).max().unwrap_or(0);
    if ncols == 0 {
        return Ok(());
    }

    let mut md_rows: Vec<Vec<String>> = Vec::new();
    for row in rows {
        let mut md_row: Vec<String> = row
            .into_iter()
            .map(|cell| cell.replace('|', "\\|"))
            .collect();
        while md_row.len() < ncols {
            md_row.push(String::new());
        }
        md_rows.push(md_row);
    }

    if let Some(header) = md_rows.first() {
        out.write_str("| ")?;
        out.write_str(&header.join(" | "))?;
        out.write_str(" |\n")?;

        out.write_str("|")?;
        for _ in 0..ncols {
            out.write_str(" --- |")?;
        }
        out.write_str("\n")?;

        for row in md_rows.iter().skip(1) {
            out.write_str("| ")?;
            out.write_str(&row.join(" | "))?;
            out.write_str(" |\n")?;
        }
        out.write_str("\n")?;
    }
    Ok(())
}

fn emit_table_row<S: ExtractSink>(
    cells: &[String],
    out: &mut StreamOut<'_, S>,
) -> crate::error::Result<()> {
    let line = cells.join("\t");
    let line = line.trim_end();
    if !line.is_empty() {
        if !out.plain_first {
            out.write_str("\n")?;
        }
        out.write_str(line)?;
        out.write_str("\n")?;
        out.plain_first = false;
    }
    Ok(())
}

fn parse_table_row_text<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    markdown: bool,
    tracked: &mut Revisions,
) -> Vec<String> {
    let mut cells = Vec::new();
    loop {
        let mut start_tc = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                if e.local_name().as_ref() == b"tc" {
                    start_tc = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"tr" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_tc {
            cells.push(parse_table_cell_text(
                reader, buf, rels, footnotes, endnotes, markdown, tracked,
            ));
        }
    }
    cells
}

fn parse_table_cell_text<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    markdown: bool,
    tracked: &mut Revisions,
) -> String {
    let empty_image_rels = xml_util::Rels::new();
    let mut parts = Vec::new();
    loop {
        let mut start_p = false;
        let mut start_tbl = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                match e.local_name().as_ref() {
                    b"p" => start_p = true,
                    b"tbl" => start_tbl = true,
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"tc" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_p {
            let blocks = parse_paragraph(
                reader,
                buf,
                rels,
                &empty_image_rels,
                footnotes,
                endnotes,
                tracked,
            );
            for block in blocks {
                if let Block::Paragraph { runs, .. } = block {
                    let t = if markdown {
                        render_runs_markdown(&runs)
                    } else {
                        render_runs_plain(&runs)
                    };
                    let t = t.trim().to_string();
                    if !t.is_empty() {
                        parts.push(t);
                    }
                }
            }
        } else if start_tbl {
            skip_element(reader, buf);
        }
    }
    parts.join(" ")
}

/// What [`parse_docx`] produces: body blocks, image reference definitions,
/// and the extras from the optional comment/footnote/endnote parts.
type DocxOutput = (Vec<Block>, Vec<String>, Vec<Comment>, Vec<Note>, Vec<Note>);

/// Read an optional ZIP part's full text.
///
/// `Ok(None)` is returned only when the part is genuinely absent from the
/// archive — a missing comment/footnote/endnote part is not an error and is
/// simply omitted. A part that is present but cannot be read from the ZIP
/// (corrupt deflate data, truncated entry, archive I/O failure) fails the
/// extract with a [`crate::error::BatdocError`]; it is NOT treated as
/// missing.
#[cfg(test)]
fn read_optional_part(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    name: &str,
) -> crate::error::Result<Option<String>> {
    let mut xml = String::new();
    match archive.by_name(name) {
        Ok(mut entry) => {
            entry.read_to_string(&mut xml)?; // propagate read/decompression errors
            Ok(Some(xml))
        }
        Err(zip::result::ZipError::FileNotFound) => Ok(None), // genuinely missing → omit
        Err(e) => Err(e.into()),                              // other zip errors fail the extract
    }
}

/// Parse the docx XML into structured blocks, image reference definitions,
/// and the document extras (comments, footnotes, endnotes).
///
/// When `opts.images` is set, image relationships are loaded and `<w:drawing>`
/// elements are extracted as `Block::Image` entries with inline references.
/// The returned [`DocxOutput`] tuple is `(blocks, image_defs, comments,
/// footnotes, endnotes)`: `image_defs` holds the reference definitions to
/// append at the end of the document; `comments`/`footnotes`/`endnotes`
/// hold the extras parsed from the optional parts (empty when a part is
/// missing).
fn parse_docx(data: &[u8], opts: ExtractOptions) -> crate::error::Result<DocxOutput> {
    let cursor = Cursor::new(data);
    let mut archive = ZipArchive::new(cursor)?;

    // Load hyperlink relationships (rId → URL)
    let rels = xml_util::load_rels(&mut archive, "word/_rels/document.xml.rels");

    // Optionally load image relationships (needed for images and/or OCR)
    let image_rels = if opts.images || opts.ocr {
        xml_util::load_image_rels(&mut archive, "word/_rels/document.xml.rels")
    } else {
        xml_util::Rels::new()
    };

    // Optional extras parts: missing parts parse to empty vectors, keeping
    // docs without comments/footnotes/endnotes identical to before.
    let comments = parse_comments_part(&mut archive, opts.revisions)?;
    let footnotes = parse_notes_part(
        &mut archive,
        "word/footnotes.xml",
        b"footnote",
        opts.revisions,
    )?;
    let endnotes = parse_notes_part(
        &mut archive,
        "word/endnotes.xml",
        b"endnote",
        opts.revisions,
    )?;

    let mut blocks = Vec::new();

    // Seed the note indexes with the parsed definitions so body references
    // emit markers exactly for defined ids (dangling refs stay silent).
    // Notes whose blocks render empty are NOT seeded: their definitions
    // would show nothing in the trailer, so a body reference would leave a
    // dangling `[^n]` marker and an empty `## Footnotes` section. Skipped
    // ids leave the display-index counter untouched (it starts at 1 and
    // only advances for markers actually emitted), so later ids still
    // number from 1.
    let mut footnotes_idx = NoteIndex::new();
    let mut endnotes_idx = NoteIndex::new();
    for note in &footnotes {
        if blocks_have_text(&note.blocks) {
            footnotes_idx.add_defined(&note.id);
        }
    }
    for note in &endnotes {
        if blocks_have_text(&note.blocks) {
            endnotes_idx.add_defined(&note.id);
        }
    }
    {
        let mut reader = xml_util::open_xml(&mut archive, "word/document.xml")?;
        let mut buf = Vec::new();
        parse_body(
            &mut reader,
            &mut buf,
            &mut blocks,
            &rels,
            &image_rels,
            &mut footnotes_idx,
            &mut endnotes_idx,
            opts.revisions,
        );
    }

    // Record the display indexes the body walk assigned to each definition;
    // notes never referenced keep 0.
    let footnotes = assign_display_indexes(footnotes, &footnotes_idx);
    let endnotes = assign_display_indexes(endnotes, &endnotes_idx);

    // Read image data from the archive when either feature is active
    let image_defs = if opts.images || opts.ocr {
        let cursor = Cursor::new(data);
        let mut archive = ZipArchive::new(cursor)?;
        resolve_images(&mut blocks, &mut archive, opts)?
    } else {
        Vec::new()
    };

    Ok((blocks, image_defs, comments, footnotes, endnotes))
}

/// Walk the XML and collect blocks from the document body.
///
/// The block children of `<w:body>` are collected via the shared
/// [`parse_block_children`] walker; anything outside the body is ignored.
/// `revisions` enables tracked-change tracking (see [`Revisions`]).
#[allow(clippy::too_many_arguments)]
fn parse_body<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    blocks: &mut Vec<Block>,
    rels: &Rels,
    image_rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    revisions: bool,
) {
    let mut tracked = Revisions::new(revisions);
    loop {
        let kind = match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"body" => 1u8,
            Ok(Event::Eof) | Err(_) => 2,
            _ => 0,
        };
        buf.clear();
        match kind {
            1 => {
                blocks.extend(parse_block_children(
                    reader,
                    buf,
                    b"body",
                    rels,
                    image_rels,
                    footnotes,
                    endnotes,
                    &mut tracked,
                ));
            }
            2 => break,
            _ => {}
        }
    }
}

/// Parse the block-level children (`w:p`, `w:tbl`) of the element opened at
/// the reader's current position, stopping at the matching end tag (`stop`)
/// or at EOF.
///
/// Shared by the document-body walker ([`parse_body`]) and the extra-part
/// parsers (comments, footnotes, endnotes), so definitions reuse the body's
/// paragraph/table machinery. Extra parts pass empty `Rels` and empty note
/// indexes: hyperlinks are not resolved inside definitions and nested note
/// references produce no markers there.
///
/// Tracked-change wrappers that surround whole paragraphs are pushed onto
/// `tracked` here, so they stay on the stack while their paragraphs are parsed;
/// wrappers that close inside a paragraph are handled by
/// [`parse_paragraph`].
#[allow(clippy::too_many_arguments)]
fn parse_block_children<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    stop: &[u8],
    rels: &Rels,
    image_rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    tracked: &mut Revisions,
) -> Vec<Block> {
    let mut blocks = Vec::new();
    loop {
        let mut start_p = false;
        let mut start_tbl = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                match e.local_name().as_ref() {
                    b"p" => start_p = true,
                    b"tbl" => start_tbl = true,
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == stop {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_p {
            let mut para_blocks =
                parse_paragraph(reader, buf, rels, image_rels, footnotes, endnotes, tracked);
            blocks.append(&mut para_blocks);
        } else if start_tbl {
            blocks.push(parse_table(reader, buf, rels, footnotes, endnotes, tracked));
        }
    }
    blocks
}

/// Consume the ENTIRE subtree of the element whose `Start` was just read,
/// without interpreting its contents.
///
/// Tracks nesting depth like [`parse_run_props`] does (start 1 for the
/// opened element, +1 per nested start, −1 per end, exit at 0): the skip
/// ends only when the opened element itself closes, so nested elements
/// reusing the same local name are swallowed as part of the subtree instead
/// of ending the skip early.
fn skip_element<R: BufRead>(reader: &mut Reader<R>, buf: &mut Vec<u8>) {
    let mut depth = 1u32;
    loop {
        match reader.read_event_into(buf) {
            Ok(Event::Start(_)) => depth += 1,
            Ok(Event::End(_)) => {
                depth -= 1;
                if depth == 0 {
                    buf.clear();
                    break;
                }
            }
            Ok(Event::Eof) | Err(_) => {
                buf.clear();
                break;
            }
            _ => {}
        }
        buf.clear();
    }
}

/// Shared parse for the footnote/endnote parts, which share a shape
/// (`<w:footnotes>`/`<w:endnotes>` root with `w:footnote`/`w:endnote` note
/// elements).
///
/// Rules:
/// - Separator (`w:id` `-1`) and continuation (`w:id` `0`) notes are skipped.
/// - Duplicate ids keep the first occurrence.
/// - Bodies parse with the shared block walker; ref glyphs
///   (`w:footnoteRef`/`w:endnoteRef`) are skipped by `parse_run` so they
///   never leak text, and nested note references produce no markers (the
///   indexes passed here are empty by design).
#[cfg(test)]
fn parse_notes_xml(xml: &str, note_tag: &[u8]) -> Vec<Note> {
    let mut reader = Reader::from_str(xml);
    let mut buf = Vec::new();
    parse_notes_reader(&mut reader, &mut buf, note_tag, false).unwrap_or_default()
}

fn parse_notes_reader<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    note_tag: &[u8],
    revisions: bool,
) -> crate::error::Result<Vec<Note>> {
    let mut notes = Vec::new();
    let mut seen = HashSet::new();
    // Empty rels and empty note indexes: no hyperlink resolution and no
    // nested note markers inside definitions.
    let empty_rels = Rels::new();
    let mut footnotes = NoteIndex::new();
    let mut endnotes = NoteIndex::new();
    let mut tracked = Revisions::new(revisions);

    loop {
        let mut id_opt = None;
        let mut skip = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == note_tag => {
                match get_attr(e, b"w:id").or_else(|| get_attr(e, b"id")) {
                    None => skip = true,
                    Some(id) if id == "-1" || id == "0" || !seen.insert(id.clone()) => {
                        skip = true;
                    }
                    Some(id) => id_opt = Some(id),
                }
            }
            Ok(Event::Eof) => {
                buf.clear();
                break;
            }
            Err(e) => return Err(xml_error(e)),
            _ => {}
        }
        buf.clear();
        if skip {
            skip_element(reader, buf);
            continue;
        }
        if let Some(id) = id_opt {
            let blocks = parse_block_children(
                reader,
                buf,
                note_tag,
                &empty_rels,
                &empty_rels,
                &mut footnotes,
                &mut endnotes,
                &mut tracked,
            );
            notes.push(Note {
                id,
                display_index: 0,
                blocks,
            });
        }
    }
    Ok(notes)
}

/// Parse `word/footnotes.xml` into note definitions in document order.
#[cfg(test)]
fn parse_footnotes_xml(xml: &str) -> Vec<Note> {
    parse_notes_xml(xml, b"footnote")
}

/// Parse `word/endnotes.xml` into note definitions (same shape and rules as
/// [`parse_footnotes_xml`]).
#[cfg(test)]
fn parse_endnotes_xml(xml: &str) -> Vec<Note> {
    parse_notes_xml(xml, b"endnote")
}

/// Parse `word/comments.xml` into comments in document order.
///
/// Comments keep their `w:author` (missing/empty → "Anonymous"); comments
/// whose body has no non-whitespace text are dropped; duplicate ids keep the
/// first occurrence. The `w:annotationRef` glyph inside comment bodies is
/// skipped by `parse_run`.
#[cfg(test)]
fn parse_comments_xml(xml: &str) -> Vec<Comment> {
    let mut reader = Reader::from_str(xml);
    let mut buf = Vec::new();
    parse_comments_reader(&mut reader, &mut buf, false).unwrap_or_default()
}

fn parse_comments_reader<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    revisions: bool,
) -> crate::error::Result<Vec<Comment>> {
    let mut comments = Vec::new();
    let mut seen = HashSet::new();
    let empty_rels = Rels::new();
    let mut footnotes = NoteIndex::new();
    let mut endnotes = NoteIndex::new();
    let mut tracked = Revisions::new(revisions);

    loop {
        let mut id_opt = None;
        let mut author = String::new();
        let mut skip = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"comment" => {
                match get_attr(e, b"w:id").or_else(|| get_attr(e, b"id")) {
                    None => skip = true,
                    Some(id) if !seen.insert(id.clone()) => skip = true,
                    Some(id) => {
                        author = get_attr(e, b"w:author")
                            .or_else(|| get_attr(e, b"author"))
                            .unwrap_or_default();
                        if author.trim().is_empty() {
                            author = "Anonymous".to_string();
                        }
                        id_opt = Some(id);
                    }
                }
            }
            Ok(Event::Eof) => {
                buf.clear();
                break;
            }
            Err(e) => return Err(xml_error(e)),
            _ => {}
        }
        buf.clear();
        if skip {
            skip_element(reader, buf);
            continue;
        }
        if let Some(id) = id_opt {
            let blocks = parse_block_children(
                reader,
                buf,
                b"comment",
                &empty_rels,
                &empty_rels,
                &mut footnotes,
                &mut endnotes,
                &mut tracked,
            );
            if blocks_have_text(&blocks) {
                comments.push(Comment { id, author, blocks });
            }
        }
    }
    Ok(comments)
}

/// Parse a `<w:p>` element into blocks.
///
/// Normally returns a single `Block::Paragraph`, but when image extraction
/// is active, any `<w:drawing>` elements (which live inside `<w:r>` runs)
/// produce additional `Block::Image` entries. The paragraph is always first,
/// followed by any images found.
///
/// Tracked-change wrappers (`w:ins`/`w:del`/`w:moveTo`/`w:moveFrom`) that
/// open and close inside the paragraph are pushed onto `tracked`, and every run
/// records the innermost open wrapper. Inside a deletion context both `w:t`
/// and `w:delText` are read (`w:del` uses `w:delText`, `w:moveFrom` uses
/// `w:t`); outside a deletion only `w:t` is.
fn parse_paragraph<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    image_rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    tracked: &mut Revisions,
) -> Vec<Block> {
    let mut style = ParaStyle::default();
    let mut runs: Vec<Run> = Vec::new();
    let mut image_blocks: Vec<Block> = Vec::new();

    loop {
        let mut start_ppr = false;
        let mut start_r = false;
        let mut start_hyperlink = false;
        let mut hyperlink_url: Option<String> = None;
        let mut empty_tab = false;
        let mut empty_br = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                match e.local_name().as_ref() {
                    b"pPr" => start_ppr = true,
                    b"r" => start_r = true,
                    b"hyperlink" => {
                        start_hyperlink = true;
                        hyperlink_url =
                            get_attr(e, b"r:id").and_then(|rid| rels.get(&rid).cloned());
                    }
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"p" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Empty(ref e)) => match e.local_name().as_ref() {
                b"tab" => empty_tab = true,
                b"br" => empty_br = true,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_ppr {
            parse_para_props(reader, buf, &mut style);
        } else if start_r {
            let (run_runs, img_opt) = parse_run(
                reader,
                buf,
                image_rels,
                footnotes,
                endnotes,
                tracked.current(),
            );
            runs.extend(run_runs);
            if let Some(blk) = img_opt {
                image_blocks.push(blk);
            }
        } else if start_hyperlink {
            parse_hyperlink_runs(
                reader,
                buf,
                &mut runs,
                hyperlink_url.as_deref(),
                image_rels,
                &mut image_blocks,
                footnotes,
                endnotes,
                tracked,
            );
        } else if empty_tab {
            runs.push(Run {
                text: "\t".into(),
                bold: false,
                italic: false,
                link_url: None,
                marker: None,
                revision: tracked.current().cloned(),
            });
        } else if empty_br {
            runs.push(Run {
                text: "\n".into(),
                bold: false,
                italic: false,
                link_url: None,
                marker: None,
                revision: tracked.current().cloned(),
            });
        }
    }

    let mut result = vec![Block::Paragraph { style, runs }];
    result.append(&mut image_blocks);
    result
}

/// Parse `<w:pPr>` to extract heading level and list info.
fn parse_para_props<R: BufRead>(reader: &mut Reader<R>, buf: &mut Vec<u8>, style: &mut ParaStyle) {
    let mut depth = 1u32;
    loop {
        match reader.read_event_into(buf) {
            Ok(Event::Start(_)) => {
                depth += 1;
            }
            Ok(Event::Empty(ref e)) => {
                let name = e.local_name();
                match name.as_ref() {
                    b"pStyle" => {
                        if let Some(val) = get_val_attr(e) {
                            if let Some(level) = parse_heading_level(&val) {
                                style.heading_level = level;
                            }
                        }
                    }
                    b"ilvl" => {
                        if let Some(val) = get_val_attr(e) {
                            if let Ok(n) = val.parse::<u8>() {
                                style.list_level = Some(n);
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(_)) => {
                depth -= 1;
                if depth == 0 {
                    buf.clear();
                    break;
                }
            }
            Ok(Event::Eof) | Err(_) => {
                buf.clear();
                break;
            }
            _ => {}
        }
        buf.clear();
    }
}

/// Parse a heading style value like "Heading1" -> Some(1), "Title" -> Some(1).
fn parse_heading_level(val: &str) -> Option<u8> {
    // Standard: "Heading1" through "Heading9"
    if let Some(rest) = val.strip_prefix("Heading") {
        return rest.parse().ok();
    }
    // Also match lowercase variants like "heading 1", "heading1"
    let lower = val.to_lowercase();
    if let Some(rest) = lower.strip_prefix("heading") {
        let rest = rest.trim();
        return rest.parse().ok();
    }
    if lower == "title" {
        return Some(1);
    }
    if lower == "subtitle" {
        return Some(2);
    }
    None
}

/// Emit a marker `Run` for a `w:footnoteReference`/`w:endnoteReference` id.
///
/// The display index is assigned by the matching [`NoteIndex`] on first
/// sight; references to ids with no definition are dropped (no marker). The
/// marker carries the surrounding tracked-change wrapper, if any.
fn push_note_marker(
    runs: &mut Vec<Run>,
    name: &[u8],
    id: &str,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    revision: Option<&Revision>,
) {
    let marker = if name == b"footnoteReference" {
        footnotes.marker_for(id).map(NoteMarker::Footnote)
    } else {
        endnotes.marker_for(id).map(NoteMarker::Endnote)
    };
    if let Some(marker) = marker {
        let mut run = match marker {
            NoteMarker::Footnote(n) => Run::footnote_ref(n),
            NoteMarker::Endnote(n) => Run::endnote_ref(n),
        };
        run.revision = revision.cloned();
        runs.push(run);
    }
}

/// Parse a `<w:r>` element into text/marker `Run`s and/or an image `Block`.
///
/// A run may contain text, a drawing (image), a footnote/endnote reference
/// (`w:footnoteReference`/`w:endnoteReference`), or several of these. Note
/// references become marker runs carrying their display index. Text runs are
/// emitted in document order, split around marker runs so that text before a
/// reference stays before its marker. Ref glyphs (`w:footnoteRef`,
/// `w:endnoteRef`, `w:annotationRef` — the no-id markers in note/comment
/// bodies) are skipped entirely. When `image_rels` is non-empty and a
/// `<w:drawing>` is found inside the run, the image reference is extracted
/// and returned as a `Block::Image`.
///
/// `revision` is the innermost open tracked-change wrapper, if any. Inside a
/// deletion context both `w:t` and `w:delText` are read: `w:del` carries
/// `w:delText`, but `w:moveFrom` carries ordinary `w:t` runs (`ECMA-376`
/// `MoveFromRun`). `w:delText` outside a deletion is ignored.
#[allow(clippy::too_many_lines)]
fn parse_run<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    image_rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    revision: Option<&Revision>,
) -> (Vec<Run>, Option<Block>) {
    let mut bold = false;
    let mut italic = false;
    let mut text = String::new();
    let mut image_block: Option<Block> = None;
    let mut runs: Vec<Run> = Vec::new();
    let in_del = matches!(revision.map(|rev| rev.kind), Some(RevisionKind::Del));

    // Emit any accumulated text as a run before a marker run, so runs keep
    // their document order even when a run mixes text and references.
    let flush_text = |runs: &mut Vec<Run>, text: &mut String, bold: bool, italic: bool| {
        if !text.is_empty() {
            let mut run = Run::text(std::mem::take(text));
            run.bold = bold;
            run.italic = italic;
            run.revision = revision.cloned();
            runs.push(run);
        }
    };

    loop {
        let mut start_rpr = false;
        let mut start_t = false;
        let mut start_drawing = false;
        let mut start_note: Option<(Vec<u8>, Option<String>)> = None;
        let mut start_glyph = false;
        let mut empty_tab = false;
        let mut empty_br = false;
        let mut empty_note: Option<(Vec<u8>, Option<String>)> = None;
        let mut empty_b = false;
        let mut empty_i = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                let name = e.local_name();
                match name.as_ref() {
                    b"rPr" => start_rpr = true,
                    b"t" => start_t = true,
                    b"delText" if in_del => start_t = true,
                    b"drawing" if !image_rels.is_empty() => start_drawing = true,
                    b"footnoteReference" | b"endnoteReference" => {
                        start_note = Some((
                            name.as_ref().to_vec(),
                            get_attr(e, b"w:id").or_else(|| get_attr(e, b"id")),
                        ));
                    }
                    b"footnoteRef" | b"endnoteRef" | b"annotationRef" => start_glyph = true,
                    _ => {}
                }
            }
            Ok(Event::Empty(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"tab" {
                    empty_tab = true;
                } else if name.as_ref() == b"br" {
                    empty_br = true;
                } else if name.as_ref() == b"footnoteReference"
                    || name.as_ref() == b"endnoteReference"
                {
                    empty_note = Some((
                        name.as_ref().to_vec(),
                        get_attr(e, b"w:id").or_else(|| get_attr(e, b"id")),
                    ));
                } else if name.as_ref() == b"b" || name.as_ref() == b"bCs" {
                    empty_b = true;
                } else if name.as_ref() == b"i" || name.as_ref() == b"iCs" {
                    empty_i = true;
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"r" => done = true,
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_rpr {
            parse_run_props(reader, buf, &mut bold, &mut italic);
        } else if start_t {
            if let Ok(Event::Text(t)) = reader.read_event_into(buf) {
                if let Ok(s) = t.unescape() {
                    text.push_str(&s);
                }
            }
            buf.clear();
        } else if start_drawing {
            if let Some(blk) = parse_drawing(reader, buf, image_rels) {
                image_block = Some(blk);
            }
        } else if let Some((name, id)) = start_note {
            if let Some(id) = id {
                flush_text(&mut runs, &mut text, bold, italic);
                push_note_marker(&mut runs, &name, &id, footnotes, endnotes, revision);
            }
            loop {
                let ended = match reader.read_event_into(buf) {
                    Ok(Event::End(ref e)) if e.local_name().as_ref() == name.as_slice() => true,
                    Ok(Event::Eof) | Err(_) => true,
                    _ => false,
                };
                buf.clear();
                if ended {
                    break;
                }
            }
        } else if start_glyph {
            skip_element(reader, buf);
        } else if empty_tab {
            text.push('\t');
        } else if empty_br {
            text.push('\n');
        } else if let Some((name, id)) = empty_note {
            if let Some(id) = id {
                flush_text(&mut runs, &mut text, bold, italic);
                push_note_marker(&mut runs, &name, &id, footnotes, endnotes, revision);
            }
        } else if empty_b {
            bold = true;
        } else if empty_i {
            italic = true;
        }
    }

    flush_text(&mut runs, &mut text, bold, italic);

    (runs, image_block)
}

/// Parse <w:rPr> to extract bold/italic.
fn parse_run_props<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    bold: &mut bool,
    italic: &mut bool,
) {
    let mut depth = 1u32;
    loop {
        match reader.read_event_into(buf) {
            Ok(Event::Start(_)) => {
                depth += 1;
            }
            Ok(Event::Empty(ref e)) => {
                let name = e.local_name();
                match name.as_ref() {
                    b"b" | b"bCs" => {
                        let val = get_val_attr(e);
                        *bold = !matches!(val.as_deref(), Some("false" | "0"));
                    }
                    b"i" | b"iCs" => {
                        let val = get_val_attr(e);
                        *italic = !matches!(val.as_deref(), Some("false" | "0"));
                    }
                    _ => {}
                }
            }
            Ok(Event::End(_)) => {
                depth -= 1;
                if depth == 0 {
                    buf.clear();
                    break;
                }
            }
            Ok(Event::Eof) | Err(_) => {
                buf.clear();
                break;
            }
            _ => {}
        }
        buf.clear();
    }
}

/// Parse runs inside a `<w:hyperlink>` element, tagging each run with the URL.
///
/// Tracked-change wrappers inside the hyperlink are pushed onto `tracked` so
/// each run records its wrapper; the caller has already pushed any wrapper
/// that surrounds the hyperlink itself.
#[allow(clippy::too_many_arguments)]
fn parse_hyperlink_runs<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    runs: &mut Vec<Run>,
    url: Option<&str>,
    image_rels: &Rels,
    image_blocks: &mut Vec<Block>,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    tracked: &mut Revisions,
) {
    loop {
        let mut start_r = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                if e.local_name().as_ref() == b"r" {
                    start_r = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"hyperlink" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_r {
            let (run_runs, img_opt) = parse_run(
                reader,
                buf,
                image_rels,
                footnotes,
                endnotes,
                tracked.current(),
            );
            for mut run in run_runs {
                run.link_url = url.map(String::from);
                runs.push(run);
            }
            if let Some(blk) = img_opt {
                image_blocks.push(blk);
            }
        }
    }
}

/// Parse a `<w:drawing>` element to find an embedded image reference.
///
/// Walks into `<wp:inline>` or `<wp:anchor>` → `<a:graphic>` →
/// `<a:graphicData>` → `<pic:blipFill>` → `<a:blip r:embed="rIdN"/>`.
/// Returns a `Block::Image` with the image's ZIP path (to be resolved later)
/// stored in the `path` field.
fn parse_drawing<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    image_rels: &Rels,
) -> Option<Block> {
    let mut embed_rid: Option<String> = None;
    let mut depth = 1u32;

    loop {
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                depth += 1;
                if e.local_name().as_ref() == b"blip" {
                    if let Some(rid) = get_attr(e, b"r:embed") {
                        embed_rid = Some(rid);
                    }
                }
            }
            Ok(Event::Empty(ref e)) if e.local_name().as_ref() == b"blip" => {
                if let Some(rid) = get_attr(e, b"r:embed") {
                    embed_rid = Some(rid);
                }
            }
            Ok(Event::End(ref e)) => {
                if e.local_name().as_ref() == b"drawing" {
                    buf.clear();
                    break;
                }
                depth -= 1;
                if depth == 0 {
                    buf.clear();
                    break;
                }
            }
            Ok(Event::Eof) | Err(_) => {
                buf.clear();
                break;
            }
            _ => {}
        }
        buf.clear();
    }

    let rid = embed_rid?;
    let target = image_rels.get(&rid)?;

    // Store the resolved ZIP path; resolve_images() will read the data and
    // fill in the markdown reference and/or OCR text as configured. Joins
    // `word/` + target and normalizes `..`/`.` segments, mirroring the
    // previous manual join (read_image_from_zip re-normalizes anyway).
    let zip_path = xml_util::resolve_zip_target(target, "word");

    Some(Block::Image {
        path: zip_path,
        markdown: None,
        ocr_text: None,
    })
}

/// Resolve `Block::Image` entries by reading image data from the ZIP archive.
///
/// With `images`, produces reference-style base64 definitions. With `ocr`,
/// runs OCR on the image bytes. Blocks that end up with neither a markdown
/// reference nor OCR text (EMF/WMF, unreadable) are removed.
fn resolve_images(
    blocks: &mut Vec<Block>,
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    opts: ExtractOptions,
) -> crate::error::Result<Vec<String>> {
    let mut definitions = Vec::new();
    let mut counter = 0usize;

    for block in blocks.iter_mut() {
        if let Block::Image {
            path,
            markdown,
            ocr_text,
        } = block
        {
            if let Some(data) = xml_util::read_image_from_zip(archive, path, "") {
                if opts.images {
                    counter += 1;
                    let id = format!("image{counter}");
                    if let Some(img_ref) = crate::markup::image_to_base64_ref(&data, &id) {
                        *markdown = Some(img_ref.inline);
                        definitions.push(img_ref.definition);
                    }
                }
                if opts.ocr {
                    *ocr_text = crate::ocr_image_bytes(&data)?;
                }
            }
        }
    }
    // Remove image blocks with nothing to render (unsupported or unreadable)
    blocks.retain(|b| {
        !matches!(
            b,
            Block::Image {
                markdown: None,
                ocr_text: None,
                ..
            }
        )
    });

    Ok(definitions)
}

/// Parse a `<w:tbl>` element into a `Block::Table`.
fn parse_table<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    tracked: &mut Revisions,
) -> Block {
    let mut rows: Vec<Row> = Vec::new();

    loop {
        let mut start_tr = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                if e.local_name().as_ref() == b"tr" {
                    start_tr = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"tbl" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_tr {
            rows.push(parse_table_row(
                reader, buf, rels, footnotes, endnotes, tracked,
            ));
        }
    }

    Block::Table { rows }
}

/// Parse a `<w:tr>` element into a row of cells.
fn parse_table_row<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    tracked: &mut Revisions,
) -> Row {
    let mut cells: Row = Vec::new();

    loop {
        let mut start_tc = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                if e.local_name().as_ref() == b"tc" {
                    start_tc = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"tr" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_tc {
            cells.push(parse_table_cell(
                reader, buf, rels, footnotes, endnotes, tracked,
            ));
        }
    }

    cells
}

/// Parse a `<w:tc>` element into a list of blocks.
///
/// Images inside table cells are not extracted (impractical in markdown
/// tables), so an empty `image_rels` is used for paragraph parsing.
fn parse_table_cell<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    rels: &Rels,
    footnotes: &mut NoteIndex,
    endnotes: &mut NoteIndex,
    tracked: &mut Revisions,
) -> Cell {
    let empty_image_rels = xml_util::Rels::new();
    let mut blocks = Vec::new();

    loop {
        let mut start_p = false;
        let mut start_tbl = false;
        let mut done = false;
        match reader.read_event_into(buf) {
            Ok(Event::Start(ref e)) => {
                tracked.push_start(e);
                match e.local_name().as_ref() {
                    b"p" => start_p = true,
                    b"tbl" => start_tbl = true,
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.local_name();
                if name.as_ref() == b"tc" {
                    done = true;
                } else {
                    tracked.pop_end(name.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => done = true,
            _ => {}
        }
        buf.clear();
        if done {
            break;
        }
        if start_p {
            let mut para_blocks = parse_paragraph(
                reader,
                buf,
                rels,
                &empty_image_rels,
                footnotes,
                endnotes,
                tracked,
            );
            blocks.append(&mut para_blocks);
        } else if start_tbl {
            blocks.push(parse_table(reader, buf, rels, footnotes, endnotes, tracked));
        }
    }

    blocks
}

/// Get the `w:val` (or `val`) attribute value from an XML element.
fn get_val_attr(e: &quick_xml::events::BytesStart) -> Option<String> {
    get_attr(e, b"w:val").or_else(|| get_attr(e, b"val"))
}

/// Plain-text rendering of a single run: the run's text, or the marker
/// label (`[n]` footnote / `[eN]` endnote) for marker runs.
fn run_plain_text(r: &Run) -> std::borrow::Cow<'_, str> {
    match r.marker {
        Some(NoteMarker::Footnote(n)) => std::borrow::Cow::Owned(format!("[{n}]")),
        Some(NoteMarker::Endnote(n)) => std::borrow::Cow::Owned(format!("[e{n}]")),
        None => std::borrow::Cow::Borrowed(&r.text),
    }
}

/// Render runs as plain text, wrapping each same-revision run group in an
/// `<ins>`/`<del>` tag. The same tags are used in markdown and plain text.
fn render_runs_plain(runs: &[Run]) -> String {
    let mut out = String::new();
    let mut i = 0;
    while i < runs.len() {
        let revision = runs[i].revision.clone();
        let start = i;
        while i < runs.len() && runs[i].revision == revision {
            i += 1;
        }
        let inner: String = runs[start..i].iter().map(run_plain_text).collect();
        match &revision {
            Some(rev) if !inner.is_empty() => {
                push_revision_open(&mut out, rev);
                out.push_str(&markup::escape_html_text(&inner));
                push_revision_close(&mut out, rev);
            }
            _ => out.push_str(&inner),
        }
    }
    out
}

/// Append the open tag of a tracked-change wrapper: `<ins …>` or `<del …>`.
///
/// `datetime` carries the wrapper's `w:date` and `data-author` its
/// `w:author`; each attribute is omitted when absent or empty. Attribute
/// values are escaped for HTML.
fn push_revision_open(out: &mut String, rev: &Revision) {
    out.push_str(match rev.kind {
        RevisionKind::Ins => "<ins",
        RevisionKind::Del => "<del",
    });
    if let Some(date) = rev.date.as_deref().filter(|date| !date.is_empty()) {
        out.push_str(" datetime=\"");
        out.push_str(&escape_revision_attr(date));
        out.push('"');
    }
    if let Some(author) = &rev.author {
        if !author.is_empty() {
            out.push_str(" data-author=\"");
            out.push_str(&escape_revision_attr(author));
            out.push('"');
        }
    }
    out.push('>');
}

/// Append the close tag of a tracked-change wrapper.
fn push_revision_close(out: &mut String, rev: &Revision) {
    out.push_str(match rev.kind {
        RevisionKind::Ins => "</ins>",
        RevisionKind::Del => "</del>",
    });
}

/// Escape an HTML attribute value: `&`, `<`, `>`, and `"`, plus the control
/// characters that would otherwise break out of the quoted attribute:
/// newline, carriage return, and tab as numeric character references.
fn escape_revision_attr(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            '\t' => out.push_str("&#9;"),
            _ => out.push(c),
        }
    }
    out
}

/// Extract text content from a cell's blocks, joining paragraphs with spaces.
fn cell_to_text(cell: &[Block], use_markdown: bool) -> String {
    cell.iter()
        .filter_map(|b| match b {
            Block::Paragraph { runs, .. } => {
                let t = if use_markdown {
                    render_runs_markdown(runs)
                } else {
                    render_runs_plain(runs)
                };
                let t = t.trim().to_string();
                if t.is_empty() {
                    None
                } else {
                    Some(t)
                }
            }
            Block::Table { .. } | Block::Image { .. } => None,
        })
        .collect::<Vec<_>>()
        .join(" ")
}

// ── Plain text rendering ──────────────────────────────────────────

fn render_plain(blocks: &[Block]) -> String {
    let mut out = String::new();
    let mut first = true;

    for block in blocks {
        render_block_plain(block, &mut out, &mut first);
    }

    out
}

fn render_block_plain(block: &Block, out: &mut String, first: &mut bool) {
    match block {
        Block::Paragraph { runs, .. } => {
            let text = render_runs_plain(runs);
            let text = text.trim_end();
            if !text.is_empty() {
                if !*first {
                    out.push('\n');
                }
                out.push_str(text);
                out.push('\n');
                *first = false;
            }
        }
        Block::Table { rows } => {
            for row in rows {
                let cells: Vec<String> = row.iter().map(|cell| cell_to_text(cell, false)).collect();

                let line = cells.join("\t");
                let line = line.trim_end();
                if !line.is_empty() {
                    if !*first {
                        out.push('\n');
                    }
                    out.push_str(line);
                    out.push('\n');
                    *first = false;
                }
            }
        }
        Block::Image {
            ocr_text: Some(text),
            ..
        } => {
            crate::markup::push_ocr_plain(out, text, first);
        }
        Block::Image { .. } => {
            // Images without OCR text are not rendered in plain text mode
        }
    }
}

// ── Markdown rendering ────────────────────────────────────────────

fn render_markdown(blocks: &[Block]) -> String {
    let mut out = String::new();

    for block in blocks {
        render_block_markdown(block, &mut out);
    }

    out
}

fn render_block_markdown(block: &Block, out: &mut String) {
    match block {
        Block::Paragraph { style, runs } => {
            let text = render_runs_markdown(runs);
            let text = text.trim_end();
            if text.is_empty() {
                return;
            }

            if style.heading_level > 0 && style.heading_level <= 6 {
                for _ in 0..style.heading_level {
                    out.push('#');
                }
                out.push(' ');
                out.push_str(text);
                out.push_str("\n\n");
            } else if let Some(level) = style.list_level {
                let indent = "  ".repeat(usize::from(level));
                out.push_str(&indent);
                out.push_str("- ");
                out.push_str(text);
                out.push('\n');
            } else {
                out.push_str(text);
                out.push_str("\n\n");
            }
        }
        Block::Image {
            markdown, ocr_text, ..
        } => {
            if let Some(md) = markdown {
                out.push_str(md);
                out.push_str("\n\n");
            }
            if let Some(text) = ocr_text {
                crate::markup::push_ocr_blockquote(out, text);
            }
        }
        Block::Table { rows } => {
            if rows.is_empty() {
                return;
            }

            let ncols = rows.iter().map(Vec::len).max().unwrap_or(0);
            if ncols == 0 {
                return;
            }

            let mut md_rows: Vec<Vec<String>> = Vec::new();
            for row in rows {
                let mut md_row = Vec::new();
                for cell in row {
                    let cell_text = cell_to_text(cell, true);
                    md_row.push(cell_text.replace('|', "\\|"));
                }
                while md_row.len() < ncols {
                    md_row.push(String::new());
                }
                md_rows.push(md_row);
            }

            if let Some(header) = md_rows.first() {
                out.push_str("| ");
                out.push_str(&header.join(" | "));
                out.push_str(" |\n");

                out.push('|');
                for _ in 0..ncols {
                    out.push_str(" --- |");
                }
                out.push('\n');

                for row in md_rows.iter().skip(1) {
                    out.push_str("| ");
                    out.push_str(&row.join(" | "));
                    out.push_str(" |\n");
                }
                out.push('\n');
            }
        }
    }
}

/// Render runs with markdown inline formatting (bold/italic/hyperlinks)
/// and footnote/endnote markers, wrapping each same-revision run group in
/// an `<ins>`/`<del>` tag.
///
/// Runs are grouped by their tracked-change wrapper first, so a revision
/// boundary always splits markdown formatting and hyperlink grouping: a
/// bold inserted word cannot merge with a neighbouring bold run into one
/// `**` pair that swallows the tag, and a link groups only across runs that
/// share the same URL and the same revision. Within one group,
/// [`render_run_group_markdown`] applies the usual rules.
fn render_runs_markdown(runs: &[Run]) -> String {
    let mut out = String::new();
    let mut i = 0;
    while i < runs.len() {
        let revision = runs[i].revision.clone();
        let start = i;
        while i < runs.len() && runs[i].revision == revision {
            i += 1;
        }
        let inner = render_run_group_markdown(&runs[start..i]);
        match &revision {
            Some(rev) if !inner.is_empty() => {
                push_revision_open(&mut out, rev);
                out.push_str(&inner);
                push_revision_close(&mut out, rev);
            }
            _ => out.push_str(&inner),
        }
    }
    out
}

/// Render one same-revision run group: marker runs are emitted directly as
/// `[^n]` / `[^eN]` labels so they are never wrapped in formatting markers
/// or absorbed by hyperlink grouping. Consecutive ordinary runs are
/// delegated to the shared markup renderer, which groups adjacent runs
/// sharing the same `link_url` so the markdown link wraps the entire
/// visible text: `[text](url)` instead of producing separate
/// `[part1](url)[part2](url)` fragments. Markers therefore act as
/// boundaries between hyperlink groups, but never alter the rendering
/// of ordinary runs.
fn render_run_group_markdown(runs: &[Run]) -> String {
    let mut out = String::new();
    let mut i = 0;

    while i < runs.len() {
        match runs[i].marker {
            Some(NoteMarker::Footnote(n)) => {
                write!(out, "[^{n}]").expect("writing to a String cannot fail");
                i += 1;
            }
            Some(NoteMarker::Endnote(n)) => {
                write!(out, "[^e{n}]").expect("writing to a String cannot fail");
                i += 1;
            }
            None => {
                let start = i;
                while i < runs.len() && runs[i].marker.is_none() {
                    i += 1;
                }
                out.push_str(&markup::render_runs_markdown(&runs[start..i]));
            }
        }
    }

    out
}

/// Implement [`InlineRun`] for docx `Run` so the shared markup renderer
/// can inspect formatting without knowing the concrete type.
///
/// Marker runs expose empty text: their `[^n]` / `[^eN]` labels are
/// emitted by the docx-local `render_runs_markdown` (which only hands
/// contiguous ordinary-run slices to the markup renderer), so an empty
/// `text()` here keeps markers inert if one ever reaches the shared
/// renderer (e.g. inside a hyperlink slice).
impl markup::InlineRun for Run {
    fn text(&self) -> &str {
        match self.marker {
            Some(_) => "",
            None => &self.text,
        }
    }
    fn bold(&self) -> bool {
        self.bold
    }
    fn italic(&self) -> bool {
        self.italic
    }
    fn link_url(&self) -> Option<&str> {
        self.link_url.as_deref()
    }
    fn html_escape_text(&self) -> bool {
        self.revision.is_some()
    }
}

// ── Extras trailers (comments / footnotes / endnotes) ───────────

/// Append the extras trailers to a rendered markdown body in the fixed order
/// Comments, Footnotes, Endnotes. Empty sections are omitted entirely; a
/// single blank line separates the body from the first trailer.
fn append_extras_markdown(
    out: &mut String,
    comments: &[Comment],
    footnotes: &[Note],
    endnotes: &[Note],
) {
    append_comments_markdown(out, comments);
    append_footnotes_markdown(out, footnotes);
    append_endnotes_markdown(out, endnotes);
}

/// Append a `## Comments` section: consecutive same-author comments share one
/// `### Author` heading; a non-consecutive repeat of an author gets the
/// heading again, preserving comment order.
fn append_comments_markdown(out: &mut String, comments: &[Comment]) {
    if comments.is_empty() {
        return;
    }
    markup::ensure_trailer_blank_line(out);
    out.push_str("## Comments\n\n");
    let mut i = 0;
    while i < comments.len() {
        let author = comments[i].author.as_str();
        out.push_str("### ");
        out.push_str(author);
        out.push_str("\n\n");
        let mut j = i;
        while j < comments.len() && comments[j].author == author {
            for block in &comments[j].blocks {
                render_block_markdown(block, out);
            }
            // Blank line between comments; also gives the next heading its
            // separation when the last block is a list item ending in '\n'.
            markup::ensure_trailer_blank_line(out);
            j += 1;
        }
        i = j;
    }
}

/// The referenced notes of one kind, in ascending display-index order.
fn referenced_notes(notes: &[Note]) -> Vec<&Note> {
    let mut referenced: Vec<&Note> = notes.iter().filter(|n| n.display_index > 0).collect();
    referenced.sort_by_key(|n| n.display_index);
    referenced
}

/// Append a `## Footnotes` section with one definition per referenced note.
fn append_footnotes_markdown(out: &mut String, footnotes: &[Note]) {
    let notes = referenced_notes(footnotes);
    if notes.is_empty() {
        return;
    }
    markup::ensure_trailer_blank_line(out);
    out.push_str("## Footnotes\n\n");
    for note in notes {
        render_note_definition_markdown(out, "", note);
    }
}

/// Append a `## Endnotes` section with one definition per referenced note.
fn append_endnotes_markdown(out: &mut String, endnotes: &[Note]) {
    let notes = referenced_notes(endnotes);
    if notes.is_empty() {
        return;
    }
    markup::ensure_trailer_blank_line(out);
    out.push_str("## Endnotes\n\n");
    for note in notes {
        render_note_definition_markdown(out, "e", note);
    }
}

/// Render one note's markdown definition: `[^{prefix}{n}]: text` for a
/// note whose sole rendered block is a single paragraph (`prefix` is `""`
/// for footnotes and `"e"` for endnotes), or a definition-list form whose
/// continuation lines are indented 4 spaces (`CommonMark`) for every other
/// shape — multi-block bodies, or a single table/image (a `[^n]: | row |`
/// line would let the table's following lines escape the definition).
/// Blocks whose markdown renders empty are skipped; a note with nothing to
/// show emits nothing.
fn render_note_definition_markdown(out: &mut String, prefix: &str, note: &Note) {
    let mut body = String::new();
    let mut rendered = 0usize;
    let mut single_is_paragraph = false;
    for block in &note.blocks {
        let mut piece = String::new();
        render_block_markdown(block, &mut piece);
        if !piece.trim_end().is_empty() {
            rendered += 1;
            single_is_paragraph = matches!(block, Block::Paragraph { .. });
            body.push_str(&piece);
        }
    }
    if rendered == 0 {
        return;
    }
    out.push_str("[^");
    out.push_str(prefix);
    let _ = write!(out, "{}", note.display_index);
    out.push(']');
    if rendered == 1 && single_is_paragraph {
        // Single paragraph: inline label on the definition line.
        out.push_str(": ");
        out.push_str(body.trim_end());
        out.push_str("\n\n");
        return;
    }
    // Multi-block: indent every line of the body 4 spaces, leaving blank
    // lines between blocks empty.
    out.push_str(":\n");
    for line in body.trim_end().lines() {
        if !line.is_empty() {
            out.push_str("    ");
            out.push_str(line);
        }
        out.push('\n');
    }
    out.push('\n');
}

/// Append the extras trailers to a rendered plain-text body.
fn append_extras_plain(
    out: &mut String,
    comments: &[Comment],
    footnotes: &[Note],
    endnotes: &[Note],
) {
    append_comments_plain(out, comments);
    append_footnotes_plain(out, footnotes);
    append_endnotes_plain(out, endnotes);
}

/// Append a `--- Comments ---` section: per group of consecutive same-author
/// comments, a `[Author]` line followed by the comment paragraph lines, with
/// a blank line between groups.
fn append_comments_plain(out: &mut String, comments: &[Comment]) {
    if comments.is_empty() {
        return;
    }
    markup::ensure_trailer_blank_line(out);
    out.push_str("--- Comments ---\n");
    let mut i = 0;
    while i < comments.len() {
        let author = comments[i].author.as_str();
        let _ = writeln!(out, "[{author}]");
        // Shared `first` flag joins adjacent paragraphs/comments the way the
        // plain body renderer does (single newline between lines).
        let mut first = true;
        let mut j = i;
        while j < comments.len() && comments[j].author == author {
            for block in &comments[j].blocks {
                render_block_plain(block, out, &mut first);
            }
            j += 1;
        }
        out.push('\n'); // blank line between groups
        i = j;
    }
}

/// Append a `--- Footnotes ---` section with one entry per referenced note.
fn append_footnotes_plain(out: &mut String, footnotes: &[Note]) {
    let notes = referenced_notes(footnotes);
    if notes.is_empty() {
        return;
    }
    markup::ensure_trailer_blank_line(out);
    out.push_str("--- Footnotes ---\n");
    for note in notes {
        render_note_plain(out, "", note);
    }
}

/// Append a `--- Endnotes ---` section with one entry per referenced note.
fn append_endnotes_plain(out: &mut String, endnotes: &[Note]) {
    let notes = referenced_notes(endnotes);
    if notes.is_empty() {
        return;
    }
    markup::ensure_trailer_blank_line(out);
    out.push_str("--- Endnotes ---\n");
    for note in notes {
        render_note_plain(out, "e", note);
    }
}

/// Render one note's plain-text entry: the first line carries the
/// `[{prefix}{n}]` bracket, continuation paragraphs follow on their own
/// lines without a repeated bracket. A note whose blocks all render empty
/// emits nothing. A blank line separates consecutive entries.
fn render_note_plain(out: &mut String, prefix: &str, note: &Note) {
    let mut body = String::new();
    let mut first = true;
    for block in &note.blocks {
        render_block_plain(block, &mut body, &mut first);
    }
    let body = body.trim_end();
    if body.is_empty() {
        return;
    }
    let mut lines = body.lines();
    if let Some(head) = lines.next() {
        out.push('[');
        out.push_str(prefix);
        let _ = write!(out, "{}", note.display_index);
        out.push_str("] ");
        out.push_str(head);
        out.push('\n');
    }
    for line in lines {
        out.push_str(line);
        out.push('\n');
    }
    out.push('\n');
}

#[cfg(test)]
mod tests {
    use super::*;

    // ── parse_heading_level ──────────────────────────────────────

    #[test]
    fn heading_standard() {
        assert_eq!(parse_heading_level("Heading1"), Some(1));
        assert_eq!(parse_heading_level("Heading3"), Some(3));
        assert_eq!(parse_heading_level("Heading9"), Some(9));
    }

    #[test]
    fn heading_lowercase() {
        assert_eq!(parse_heading_level("heading2"), Some(2));
        assert_eq!(parse_heading_level("heading 4"), Some(4));
    }

    #[test]
    fn heading_title_subtitle() {
        assert_eq!(parse_heading_level("Title"), Some(1));
        assert_eq!(parse_heading_level("title"), Some(1));
        assert_eq!(parse_heading_level("Subtitle"), Some(2));
        assert_eq!(parse_heading_level("subtitle"), Some(2));
    }

    #[test]
    fn heading_not_heading() {
        assert_eq!(parse_heading_level("Normal"), None);
        assert_eq!(parse_heading_level("ListParagraph"), None);
        assert_eq!(parse_heading_level("BodyText"), None);
    }

    #[test]
    fn heading_invalid_number() {
        assert_eq!(parse_heading_level("HeadingX"), None);
        assert_eq!(parse_heading_level("Heading"), None);
    }

    // ── render_runs_markdown ─────────────────────────────────────

    /// Helper to create a plain Run without a hyperlink.
    fn run(text: &str, bold: bool, italic: bool) -> Run {
        Run {
            bold,
            italic,
            ..Run::text(text)
        }
    }

    #[test]
    fn runs_plain_text() {
        let runs = vec![run("Hello", false, false)];
        assert_eq!(render_runs_markdown(&runs), "Hello");
    }

    #[test]
    fn runs_bold() {
        let runs = vec![run("Bold", true, false)];
        assert_eq!(render_runs_markdown(&runs), "**Bold**");
    }

    #[test]
    fn runs_italic() {
        let runs = vec![run("Italic", false, true)];
        assert_eq!(render_runs_markdown(&runs), "*Italic*");
    }

    #[test]
    fn runs_bold_italic() {
        let runs = vec![run("Both", true, true)];
        assert_eq!(render_runs_markdown(&runs), "***Both***");
    }

    #[test]
    fn runs_mixed() {
        let runs = vec![
            run("Normal ", false, false),
            run("bold", true, false),
            run(" end", false, false),
        ];
        assert_eq!(render_runs_markdown(&runs), "Normal **bold** end");
    }

    #[test]
    fn runs_whitespace_only_not_formatted() {
        let runs = vec![run("   ", true, true)];
        // Whitespace-only runs should not be wrapped in formatting markers
        assert_eq!(render_runs_markdown(&runs), "   ");
    }

    #[test]
    fn runs_empty() {
        let runs: Vec<Run> = vec![];
        assert_eq!(render_runs_markdown(&runs), "");
    }

    // ── hyperlink rendering ──────────────────────────────────────

    #[test]
    fn runs_hyperlink_basic() {
        let runs = vec![Run {
            link_url: Some("https://example.com".into()),
            ..Run::text("click here")
        }];
        assert_eq!(
            render_runs_markdown(&runs),
            "[click here](https://example.com)"
        );
    }

    #[test]
    fn runs_hyperlink_bold() {
        let runs = vec![Run {
            bold: true,
            link_url: Some("https://example.com".into()),
            ..Run::text("bold link")
        }];
        assert_eq!(
            render_runs_markdown(&runs),
            "[**bold link**](https://example.com)"
        );
    }

    #[test]
    fn runs_hyperlink_multiple_runs_grouped() {
        // Two runs with the same URL should be grouped into one markdown link
        let runs = vec![
            Run {
                link_url: Some("https://example.com".into()),
                ..Run::text("part ")
            },
            Run {
                bold: true,
                link_url: Some("https://example.com".into()),
                ..Run::text("one")
            },
        ];
        assert_eq!(
            render_runs_markdown(&runs),
            "[part **one**](https://example.com)"
        );
    }

    #[test]
    fn runs_hyperlink_mixed_with_plain() {
        let runs = vec![
            run("See ", false, false),
            Run {
                link_url: Some("https://example.com".into()),
                ..Run::text("this link")
            },
            run(" for details", false, false),
        ];
        assert_eq!(
            render_runs_markdown(&runs),
            "See [this link](https://example.com) for details"
        );
    }

    // ── marker runs (footnote / endnote) ─────────────────────────

    #[test]
    fn render_markdown_footnote_marker_in_paragraph() {
        let blocks = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![
                Run::text("Hello"),
                Run::footnote_ref(1),
                Run::text(" world"),
            ],
        }];
        assert_eq!(render_markdown(&blocks).trim_end(), "Hello[^1] world");
    }

    #[test]
    fn render_plain_endnote_marker() {
        let blocks = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![Run::text("See"), Run::endnote_ref(2)],
        }];
        assert_eq!(render_plain(&blocks).trim_end(), "See[e2]");
    }

    #[test]
    fn render_markdown_marker_between_plain_runs() {
        // A marker between plain (unlinked) runs is emitted inline.
        let blocks = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![Run::text("a"), Run::footnote_ref(3), Run::text("b")],
        }];
        assert_eq!(render_markdown(&blocks).trim_end(), "a[^3]b");
    }

    #[test]
    fn render_markdown_marker_splits_hyperlink_group() {
        // Markers act as boundaries between hyperlink groups: sibling runs
        // sharing a URL stay grouped, but a marker between them forces each
        // side into its own link instead of one `[xy](url)`.
        let make_link = |text: &str| Run {
            link_url: Some("https://e".into()),
            ..Run::text(text)
        };
        let blocks = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![make_link("x"), Run::footnote_ref(3), make_link("y")],
        }];
        assert_eq!(
            render_markdown(&blocks).trim_end(),
            "[x](https://e)[^3][y](https://e)"
        );
    }

    #[test]
    fn render_markdown_marker_only_paragraph() {
        // A paragraph consisting solely of a marker run still emits its label.
        let blocks = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![Run::footnote_ref(5)],
        }];
        assert_eq!(render_markdown(&blocks).trim_end(), "[^5]");
    }

    #[test]
    fn render_markdown_mixed_footnote_endnote_markers() {
        // Footnote and endnote markers interleaved with text keep their own
        // distinct labels: `[^n]` vs `[^eN]`.
        let blocks = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![
                Run::text("a"),
                Run::footnote_ref(2),
                Run::endnote_ref(3),
                Run::text("b"),
            ],
        }];
        assert_eq!(render_markdown(&blocks).trim_end(), "a[^2][^e3]b");
    }

    #[test]
    fn render_markdown_hyperlink_grouping_preserved_with_marker() {
        // Sibling guard: adjacent runs sharing a URL still group into one
        // link after the marker-aware render_runs_markdown refactor.
        let blocks = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![
                Run {
                    link_url: Some("https://e".into()),
                    ..Run::text("x")
                },
                Run {
                    link_url: Some("https://e".into()),
                    ..Run::text("y")
                },
            ],
        }];
        assert_eq!(render_markdown(&blocks).trim_end(), "[xy](https://e)");
    }

    #[test]
    fn render_plain_marker_inside_table_cell() {
        // Marker labels flow through the cell_to_text plain path.
        let blocks = vec![Block::Table {
            rows: vec![vec![vec![Block::Paragraph {
                style: ParaStyle::default(),
                runs: vec![Run::footnote_ref(1)],
            }]]],
        }];
        assert!(render_plain(&blocks).contains("[1]"));
    }

    #[test]
    fn render_plain_tab_br_runs_unchanged() {
        // Guard: tab/br runs (parse sites now construct them with
        // marker: None) still render verbatim.
        let tab = Run {
            text: "\t".into(),
            bold: false,
            italic: false,
            link_url: None,
            marker: None,
            revision: None,
        };
        let br = Run {
            text: "\n".into(),
            bold: false,
            italic: false,
            link_url: None,
            marker: None,
            revision: None,
        };
        assert_eq!(run_plain_text(&tab), "\t");
        assert_eq!(run_plain_text(&br), "\n");
        let blocks = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![Run::text("a"), tab, br, Run::text("b")],
        }];
        assert_eq!(render_plain(&blocks), "a\t\nb\n");
    }

    // ── NoteIndex (footnote/endnote display index assignment) ────

    #[test]
    fn note_index_first_ref_assigns_and_reuses() {
        let mut idx = NoteIndex::new();
        idx.add_defined("1");
        assert_eq!(idx.marker_for("1"), Some(1));
        assert_eq!(idx.marker_for("1"), Some(1)); // reused, not re-assigned
        assert_eq!(idx.marker_for("2"), None); // undefined → no index
        assert_eq!(idx.marker_for("1"), Some(1)); // still assigned
        idx.add_defined("2");
        assert_eq!(idx.marker_for("2"), Some(2)); // next counter after 1
    }

    // ── parse_run footnote/endnote reference markers ─────────────

    /// Wrap an XML fragment in `<w:r>…</w:r>` and feed it to `parse_run`.
    fn parse_run_xml(
        xml: &str,
        footnotes: &mut NoteIndex,
        endnotes: &mut NoteIndex,
    ) -> (Vec<Run>, Option<Block>) {
        let full = format!("<w:r>{xml}</w:r>");
        let mut reader = Reader::from_str(&full);
        let mut buf = Vec::new();
        assert!(matches!(
            reader.read_event_into(&mut buf),
            Ok(Event::Start(_))
        ));
        buf.clear();
        parse_run(
            &mut reader,
            &mut buf,
            &Rels::new(),
            footnotes,
            endnotes,
            None,
        )
    }

    #[test]
    fn parse_run_footnote_reference_emits_marker_run() {
        let mut footnotes = NoteIndex::new();
        footnotes.add_defined("1");
        let mut endnotes = NoteIndex::new();

        // Defined id → marker run (display index 1) plus the text run.
        let (runs, img) = parse_run_xml(
            "<w:footnoteReference w:id=\"1\"/><w:t>text</w:t>",
            &mut footnotes,
            &mut endnotes,
        );
        assert!(img.is_none());
        assert_eq!(runs.len(), 2);
        assert!(
            runs.iter()
                .any(|r| r.marker == Some(NoteMarker::Footnote(1))),
            "missing footnote marker run: {runs:?}"
        );
        assert!(
            runs.iter().any(|r| r.text == "text" && r.marker.is_none()),
            "missing text run: {runs:?}"
        );

        // Dangling id (no definition) → no marker run, only the text run.
        let (runs, _) = parse_run_xml(
            "<w:footnoteReference w:id=\"99\"/><w:t>text</w:t>",
            &mut footnotes,
            &mut endnotes,
        );
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text, "text");
    }

    #[test]
    fn parse_run_endnote_reference_emits_marker_run() {
        let mut footnotes = NoteIndex::new();
        let mut endnotes = NoteIndex::new();
        endnotes.add_defined("7");

        // Endnote ids keep a separate counter from footnotes.
        let (runs, _) = parse_run_xml(
            "<w:endnoteReference w:id=\"7\"/><w:t>tail</w:t>",
            &mut footnotes,
            &mut endnotes,
        );
        assert_eq!(runs.len(), 2);
        assert!(runs
            .iter()
            .any(|r| r.marker == Some(NoteMarker::Endnote(1))));
        assert!(runs.iter().any(|r| r.text == "tail" && r.marker.is_none()));
    }

    #[test]
    fn parse_run_footnote_ref_after_text_keeps_order() {
        let mut footnotes = NoteIndex::new();
        footnotes.add_defined("1");
        let mut endnotes = NoteIndex::new();

        // A reference inside the same <w:r> after text must render after it:
        // <w:r><w:t>x</w:t><w:footnoteReference w:id="1"/></w:r> → [x, [^1]].
        let (runs, img) = parse_run_xml(
            "<w:t>x</w:t><w:footnoteReference w:id=\"1\"/>",
            &mut footnotes,
            &mut endnotes,
        );
        assert!(img.is_none());
        assert_eq!(runs.len(), 2);
        assert!(
            runs[0].marker.is_none() && runs[0].text == "x",
            "first run should be text \"x\": {runs:?}"
        );
        assert!(
            runs[1].marker == Some(NoteMarker::Footnote(1)),
            "second run should be the footnote marker: {runs:?}"
        );

        // Interleaved <w:t>a</w:t><ref/><w:t>b</w:t> → [a-text, marker, b-text].
        let (runs, _) = parse_run_xml(
            "<w:t>a</w:t><w:footnoteReference w:id=\"1\"/><w:t>b</w:t>",
            &mut footnotes,
            &mut endnotes,
        );
        assert_eq!(runs.len(), 3);
        assert!(
            runs[0].marker.is_none() && runs[0].text == "a",
            "first run should be text \"a\": {runs:?}"
        );
        assert_eq!(runs[1].marker, Some(NoteMarker::Footnote(1)));
        assert!(
            runs[2].marker.is_none() && runs[2].text == "b",
            "last run should be text \"b\": {runs:?}"
        );
    }

    #[test]
    fn parse_paragraph_footnote_ref_in_opening() {
        let mut footnotes = NoteIndex::new();
        footnotes.add_defined("1");
        let mut endnotes = NoteIndex::new();

        let xml = "<w:p><w:r><w:footnoteReference w:id=\"1\"/></w:r><w:r><w:t>X</w:t></w:r></w:p>";
        let full = format!("<w:body>{xml}</w:body>");
        let mut reader = Reader::from_str(&full);
        let mut buf = Vec::new();
        assert!(matches!(
            reader.read_event_into(&mut buf),
            Ok(Event::Start(_))
        ));
        buf.clear();
        let mut tracked = Revisions::new(false);
        let blocks = parse_paragraph(
            &mut reader,
            &mut buf,
            &Rels::new(),
            &Rels::new(),
            &mut footnotes,
            &mut endnotes,
            &mut tracked,
        );

        assert_eq!(blocks.len(), 1);
        match &blocks[0] {
            Block::Paragraph { runs, .. } => {
                assert!(runs
                    .iter()
                    .any(|r| r.marker == Some(NoteMarker::Footnote(1))));
                assert!(runs.iter().any(|r| r.text == "X"));
            }
            _ => panic!("expected a paragraph block"),
        }
        // End-to-end: parse → render yields the marker label right before X.
        assert_eq!(render_markdown(&blocks).trim_end(), "[^1]X");
    }

    #[test]
    fn parse_paragraph_footnote_ref_inside_hyperlink() {
        let mut footnotes = NoteIndex::new();
        footnotes.add_defined("1");
        let mut endnotes = NoteIndex::new();

        let xml = "<w:p><w:hyperlink r:id=\"rId9\"><w:r><w:t>see</w:t></w:r>\
                   <w:r><w:footnoteReference w:id=\"1\"/></w:r></w:hyperlink></w:p>";
        let full = format!("<w:body>{xml}</w:body>");
        let mut reader = Reader::from_str(&full);
        let mut buf = Vec::new();
        assert!(matches!(
            reader.read_event_into(&mut buf),
            Ok(Event::Start(_))
        ));
        buf.clear();
        let mut rels = Rels::new();
        rels.insert("rId9".into(), "https://example.com".into());
        let mut tracked = Revisions::new(false);
        let blocks = parse_paragraph(
            &mut reader,
            &mut buf,
            &rels,
            &Rels::new(),
            &mut footnotes,
            &mut endnotes,
            &mut tracked,
        );

        match &blocks[0] {
            Block::Paragraph { runs, .. } => {
                assert!(runs
                    .iter()
                    .any(|r| r.marker == Some(NoteMarker::Footnote(1))));
                assert!(runs.iter().any(
                    |r| r.text == "see" && r.link_url.as_deref() == Some("https://example.com")
                ));
            }
            _ => panic!("expected a paragraph block"),
        }
        // The marker splits the hyperlink group and renders its own label.
        assert_eq!(
            render_markdown(&blocks).trim_end(),
            "[see](https://example.com)[^1]"
        );
    }

    #[test]
    fn parse_table_cell_footnote_ref() {
        let mut footnotes = NoteIndex::new();
        footnotes.add_defined("1");
        let mut endnotes = NoteIndex::new();

        let xml = "<w:tbl><w:tr><w:tc><w:p><w:r><w:footnoteReference w:id=\"1\"/>\
                   <w:t>note</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        let full = format!("<w:body>{xml}</w:body>");
        let mut reader = Reader::from_str(&full);
        let mut buf = Vec::new();
        assert!(matches!(
            reader.read_event_into(&mut buf),
            Ok(Event::Start(_))
        ));
        buf.clear();
        let mut tracked = Revisions::new(false);
        let table = parse_table(
            &mut reader,
            &mut buf,
            &Rels::new(),
            &mut footnotes,
            &mut endnotes,
            &mut tracked,
        );

        assert!(matches!(&table, Block::Table { rows } if rows.len() == 1));
        let md = render_markdown(std::slice::from_ref(&table));
        assert!(md.contains("[^1]"), "table markdown missing marker: {md}");
    }

    // ── cell_to_text ─────────────────────────────────────────────

    #[test]
    fn cell_to_text_plain() {
        let cell = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![run("Hello", false, false)],
        }];
        assert_eq!(cell_to_text(&cell, false), "Hello");
    }

    #[test]
    fn cell_to_text_markdown_bold() {
        let cell = vec![Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![run("Bold", true, false)],
        }];
        assert_eq!(cell_to_text(&cell, true), "**Bold**");
    }

    #[test]
    fn cell_to_text_multiple_paragraphs() {
        let cell = vec![
            Block::Paragraph {
                style: ParaStyle::default(),
                runs: vec![run("First", false, false)],
            },
            Block::Paragraph {
                style: ParaStyle::default(),
                runs: vec![run("Second", false, false)],
            },
        ];
        assert_eq!(cell_to_text(&cell, false), "First Second");
    }

    #[test]
    fn cell_to_text_empty_paragraphs_skipped() {
        let cell = vec![
            Block::Paragraph {
                style: ParaStyle::default(),
                runs: vec![],
            },
            Block::Paragraph {
                style: ParaStyle::default(),
                runs: vec![run("Content", false, false)],
            },
        ];
        assert_eq!(cell_to_text(&cell, false), "Content");
    }

    // ── render_block_markdown (unit-level) ────────────────────────

    #[test]
    fn render_heading_paragraph() {
        let block = Block::Paragraph {
            style: ParaStyle {
                heading_level: 2,
                list_level: None,
            },
            runs: vec![run("My Heading", false, false)],
        };
        let mut out = String::new();
        render_block_markdown(&block, &mut out);
        assert_eq!(out, "## My Heading\n\n");
    }

    #[test]
    fn render_list_item() {
        let block = Block::Paragraph {
            style: ParaStyle {
                heading_level: 0,
                list_level: Some(0),
            },
            runs: vec![run("Item one", false, false)],
        };
        let mut out = String::new();
        render_block_markdown(&block, &mut out);
        assert_eq!(out, "- Item one\n");
    }

    #[test]
    fn render_nested_list_item() {
        let block = Block::Paragraph {
            style: ParaStyle {
                heading_level: 0,
                list_level: Some(2),
            },
            runs: vec![run("Nested", false, false)],
        };
        let mut out = String::new();
        render_block_markdown(&block, &mut out);
        assert_eq!(out, "    - Nested\n");
    }

    #[test]
    fn render_table_markdown() {
        let table = Block::Table {
            rows: vec![
                vec![
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("Name", false, false)],
                    }],
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("Age", false, false)],
                    }],
                ],
                vec![
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("Alice", false, false)],
                    }],
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("30", false, false)],
                    }],
                ],
            ],
        };
        let mut out = String::new();
        render_block_markdown(&table, &mut out);
        assert!(out.contains("| Name | Age |"));
        assert!(out.contains("| --- | --- |"));
        assert!(out.contains("| Alice | 30 |"));
    }

    #[test]
    fn render_empty_paragraph_skipped() {
        let block = Block::Paragraph {
            style: ParaStyle::default(),
            runs: vec![],
        };
        let mut out = String::new();
        render_block_markdown(&block, &mut out);
        assert_eq!(out, "");
    }

    #[test]
    fn render_pipe_escaped_in_table() {
        let table = Block::Table {
            rows: vec![vec![vec![Block::Paragraph {
                style: ParaStyle::default(),
                runs: vec![run("A|B", false, false)],
            }]]],
        };
        let mut out = String::new();
        render_block_markdown(&table, &mut out);
        assert!(out.contains("A\\|B"));
    }

    #[test]
    fn render_block_markdown_image_with_ocr_quote() {
        let mut out = String::new();
        let block = Block::Image {
            path: "word/media/image1.png".into(),
            markdown: Some("![][image1]".into()),
            ocr_text: Some("BATDOC\nOCR 123".into()),
        };
        render_block_markdown(&block, &mut out);
        assert_eq!(out, "![][image1]\n\n> BATDOC\n> OCR 123\n\n");
    }

    #[test]
    fn render_block_markdown_image_ocr_only_no_tag() {
        let mut out = String::new();
        let block = Block::Image {
            path: "word/media/image1.png".into(),
            markdown: None,
            ocr_text: Some("just the text".into()),
        };
        render_block_markdown(&block, &mut out);
        assert_eq!(out, "> just the text\n\n");
    }

    #[test]
    fn render_block_plain_image_with_ocr() {
        let mut out = String::new();
        let mut first = true;
        let block = Block::Image {
            path: "word/media/image1.png".into(),
            markdown: None,
            ocr_text: Some("line one\nline two".into()),
        };
        render_block_plain(&block, &mut out, &mut first);
        assert_eq!(out, "line one\n\nline two\n");
    }

    // ── Extra parts: comments / footnotes / endnotes ────────────

    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;
    use zip::ZipWriter;

    fn zip_entry(z: &mut ZipWriter<Cursor<Vec<u8>>>, name: &str, body: &str) {
        z.start_file(name, SimpleFileOptions::default()).unwrap();
        z.write_all(body.as_bytes()).unwrap();
    }

    /// Dummy package content-types part; no relationships are declared, so
    /// only ZIP presence matters to `parse_docx`.
    const CONTENT_TYPES: &str = r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>"#;

    /// Build a minimal docx ZIP from the given parts plus a dummy
    /// `[Content_Types].xml`. `word/document.xml` must be present; the
    /// optional extra parts (footnotes/endnotes/comments) may be omitted.
    fn minimal_docx(parts: &[(&str, &str)]) -> Vec<u8> {
        let buf = Cursor::new(Vec::new());
        let mut z = ZipWriter::new(buf);
        zip_entry(&mut z, "[Content_Types].xml", CONTENT_TYPES);
        for (name, body) in parts {
            zip_entry(&mut z, name, body);
        }
        z.finish().unwrap().into_inner()
    }

    /// Image relationship mapping `rId5` → `word/media/image1.png`, plus the
    /// 8-byte PNG signature (base64 `iVBORw0KGgo=`), which `detect_image_mime`
    /// recognizes as `image/png`.
    const IMAGE_RELS_XML: &str = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>"#;
    const PNG_SIGNATURE: [u8; 8] = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

    /// Build a docx whose body embeds `media/image1.png` (via `rId5`), plus
    /// any extra parts. The drawing reference is written as
    /// `<w:drawing><a:blip r:embed="rId5"/></w:drawing>` inside a run.
    fn image_docx(body_children: &str, extras: &[(&str, &str)]) -> Vec<u8> {
        let buf = Cursor::new(Vec::new());
        let mut z = ZipWriter::new(buf);
        zip_entry(&mut z, "[Content_Types].xml", CONTENT_TYPES);
        zip_entry(&mut z, "word/document.xml", &document_xml(body_children));
        zip_entry(&mut z, "word/_rels/document.xml.rels", IMAGE_RELS_XML);
        z.start_file("word/media/image1.png", SimpleFileOptions::default())
            .unwrap();
        z.write_all(&PNG_SIGNATURE).unwrap();
        for (name, body) in extras {
            zip_entry(&mut z, name, body);
        }
        z.finish().unwrap().into_inner()
    }

    /// Wrap `body_children` in a minimal `word/document.xml`.
    fn document_xml(body_children: &str) -> String {
        format!(
            r#"<?xml version="1.0"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<w:body>{body_children}</w:body>
</w:document>"#
        )
    }

    const FOOTNOTES_XML: &str = r#"<?xml version="1.0"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="-1"><w:p><w:r><w:t>separator</w:t></w:r></w:p></w:footnote>
  <w:footnote w:id="0"><w:p><w:r><w:t>continuation</w:t></w:r></w:p></w:footnote>
  <w:footnote w:id="1"><w:p><w:r><w:footnoteRef/><w:t>Source A</w:t></w:r></w:p></w:footnote>
  <w:footnote w:id="2"><w:p/></w:footnote>
  <w:footnote w:id="1"><w:p><w:r><w:t>duplicate</w:t></w:r></w:p></w:footnote>
</w:footnotes>"#;

    const ENDNOTES_XML: &str = r#"<?xml version="1.0"?>
<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:endnote w:id="-1"><w:p><w:r><w:t>separator</w:t></w:r></w:p></w:endnote>
  <w:endnote w:id="1"><w:p><w:r><w:endnoteRef/><w:t>Endnote B</w:t></w:r></w:p></w:endnote>
</w:endnotes>"#;

    const COMMENTS_XML: &str = r#"<?xml version="1.0"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Alice">
    <w:p><w:r><w:t>First para</w:t></w:r></w:p>
    <w:p><w:r><w:t>Second para</w:t></w:r></w:p>
  </w:comment>
  <w:comment w:id="1" w:author="Alice"><w:p><w:r><w:t>Last word</w:t></w:r></w:p></w:comment>
  <w:comment w:id="2"><w:p><w:r><w:t>No author</w:t></w:r></w:p></w:comment>
  <w:comment w:id="3" w:author="Bob"><w:p><w:r><w:t>   </w:t></w:r></w:p></w:comment>
</w:comments>"#;

    #[test]
    fn parse_footnotes_xml_skips_separators_and_takes_blocks() {
        let notes = parse_footnotes_xml(FOOTNOTES_XML);
        let ids: Vec<&str> = notes.iter().map(|n| n.id.as_str()).collect();
        assert_eq!(ids, ["1", "2"]);

        // First occurrence of id 1 wins; its body is parsed; the glyph
        // contributes nothing; separators/continuations/duplicates leak none.
        assert_eq!(render_plain(&notes[0].blocks).trim_end(), "Source A");
        // id 2 is an empty paragraph: kept as a definition (the trailer in a
        // later task decides what to display), not filtered here.
        assert_eq!(render_plain(&notes[1].blocks).trim_end(), "");
    }

    #[test]
    fn parse_endnotes_xml_skips_separators_and_takes_blocks() {
        let notes = parse_endnotes_xml(ENDNOTES_XML);
        let ids: Vec<&str> = notes.iter().map(|n| n.id.as_str()).collect();
        assert_eq!(ids, ["1"]);
        assert_eq!(render_plain(&notes[0].blocks).trim_end(), "Endnote B");
    }

    #[test]
    fn parse_comments_xml_groups_and_defaults_author() {
        let comments = parse_comments_xml(COMMENTS_XML);
        let ids: Vec<&str> = comments.iter().map(|c| c.id.as_str()).collect();
        // Whitespace-only comment (id 3) is dropped; order preserved.
        assert_eq!(ids, ["0", "1", "2"]);
        assert_eq!(comments[0].author, "Alice");
        assert_eq!(comments[0].blocks.len(), 2); // multi-paragraph body
        assert_eq!(comments[1].author, "Alice");
        assert_eq!(comments[2].author, "Anonymous"); // missing author
        assert_eq!(render_plain(&comments[2].blocks).trim_end(), "No author");
    }

    #[test]
    fn parse_comments_xml_skips_annotation_glyph() {
        let xml = r#"<?xml version="1.0"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="A"><w:p><w:r><w:annotationRef/><w:t>clean text</w:t></w:r></w:p></w:comment>
</w:comments>"#;
        let comments = parse_comments_xml(xml);
        assert_eq!(comments.len(), 1);
        assert_eq!(render_plain(&comments[0].blocks).trim_end(), "clean text");
    }

    #[test]
    fn parse_footnotes_xml_skips_ref_glyph() {
        let xml = r#"<?xml version="1.0"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:footnoteRef/><w:t>Note text</w:t></w:r></w:p></w:footnote>
</w:footnotes>"#;
        let notes = parse_footnotes_xml(xml);
        assert_eq!(notes.len(), 1);
        // Only "Note text": the glyph emits nothing (no stray text/marker).
        assert_eq!(render_plain(&notes[0].blocks).trim_end(), "Note text");
    }

    #[test]
    fn parse_docx_seeds_footnote_definitions_and_assigns_index() {
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t> tail</w:t></w:r></w:p>"#,
                ),
            ),
            ("word/footnotes.xml", FOOTNOTES_XML),
        ]);
        let (blocks, _, _, footnotes, endnotes) =
            parse_docx(&data, crate::ExtractOptions::default()).unwrap();

        // Markers now appear in production output for defined ids.
        let md = render_markdown(&blocks);
        assert!(md.contains("[^1]"), "missing marker: {md}");
        // Trailer-included (Task 7): the extract-level output appends the
        // referenced note to a `## Footnotes` section with its text as a
        // definition; unreferenced notes stay out.
        let full = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();
        assert!(
            full.contains("## Footnotes"),
            "missing footnotes trailer: {full}"
        );
        assert!(
            full.contains("[^1]: Source A"),
            "missing footnote definition: {full}"
        );

        // Definitions kept in part order; the referenced note got the display
        // index assigned by the body walk, the unreferenced one stays 0.
        assert_eq!(footnotes.len(), 2);
        assert_eq!(footnotes[0].id, "1");
        assert_eq!(footnotes[0].display_index, 1);
        assert_eq!(footnotes[1].id, "2");
        assert_eq!(footnotes[1].display_index, 0);
        assert!(endnotes.is_empty());
    }

    #[test]
    fn parse_docx_seeds_endnote_definitions() {
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>See</w:t><w:endnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/endnotes.xml", ENDNOTES_XML),
        ]);
        let (blocks, _, _, footnotes, endnotes) =
            parse_docx(&data, crate::ExtractOptions::default()).unwrap();

        let md = render_markdown(&blocks);
        assert!(md.contains("[^e1]"), "missing endnote marker: {md}");
        assert!(footnotes.is_empty());
        assert_eq!(endnotes.len(), 1);
        assert_eq!(endnotes[0].id, "1");
        assert_eq!(endnotes[0].display_index, 1);
    }

    #[test]
    fn parse_docx_comments_populated() {
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(r"<w:p><w:r><w:t>Body only</w:t></w:r></w:p>"),
            ),
            ("word/comments.xml", COMMENTS_XML),
        ]);
        let (blocks, _, comments, footnotes, endnotes) =
            parse_docx(&data, crate::ExtractOptions::default()).unwrap();

        // Body unaffected; comments carry author + multi-paragraph blocks
        // (rendering into a trailer is Task 7).
        assert_eq!(render_markdown(&blocks).trim_end(), "Body only");
        assert_eq!(comments.len(), 3);
        assert_eq!(comments[0].author, "Alice");
        assert_eq!(comments[0].blocks.len(), 2);
        assert!(footnotes.is_empty());
        assert!(endnotes.is_empty());
    }

    #[test]
    fn extract_no_footnote_part_no_markers() {
        let data = minimal_docx(&[(
            "word/document.xml",
            &document_xml(r#"<w:p><w:r><w:t>Hi</w:t><w:footnoteReference w:id="1"/></w:r></w:p>"#),
        )]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();
        assert_eq!(md, "Hi\n\n");
        let plain = extract_plain(&data, crate::ExtractOptions::default()).unwrap();
        assert_eq!(plain, "Hi\n");
    }

    // ── extract_* trailers: comments / footnotes / endnotes ──────

    #[test]
    fn extract_markdown_footnotes_and_endnotes_trailers() {
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>Body</w:t><w:footnoteReference w:id="1"/><w:t> and </w:t><w:endnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/footnotes.xml", FOOTNOTES_XML),
            ("word/endnotes.xml", ENDNOTES_XML),
        ]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();

        // Body carries the inline markers for the referenced notes.
        assert!(md.contains("[^1]"), "footnote marker missing: {md}");
        assert!(md.contains("[^e1]"), "endnote marker missing: {md}");
        // Trailers follow the body in the fixed order footnotes → endnotes;
        // no comments part → no comments section.
        let body_at = md.find("Body").expect("body text");
        let footnotes_at = md.find("## Footnotes").expect("footnotes section");
        let endnotes_at = md.find("## Endnotes").expect("endnotes section");
        assert!(body_at < footnotes_at, "body must precede trailers: {md}");
        assert!(
            footnotes_at < endnotes_at,
            "footnotes must precede endnotes: {md}"
        );
        // Definitions carry the note text.
        assert!(md.contains("[^1]: Source A"), "footnote definition: {md}");
        assert!(md.contains("[^e1]: Endnote B"), "endnote definition: {md}");
        assert!(!md.contains("## Comments"), "no comments expected: {md}");
    }

    #[test]
    fn extract_markdown_comments_grouped_by_author() {
        let comments_xml = r#"<?xml version="1.0"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Alice"><w:p><w:r><w:t>First thought</w:t></w:r></w:p><w:p><w:r><w:t>Second thought</w:t></w:r></w:p></w:comment>
  <w:comment w:id="1" w:author="Alice"><w:p><w:r><w:t>Third thought</w:t></w:r></w:p></w:comment>
  <w:comment w:id="2" w:author="Bob"><w:p><w:r><w:t>Bob's note</w:t></w:r></w:p></w:comment>
  <w:comment w:id="3" w:author="Alice"><w:p><w:r><w:t>Return thought</w:t></w:r></w:p></w:comment>
</w:comments>"#;
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml("<w:p><w:r><w:t>Body</w:t></w:r></w:p>"),
            ),
            ("word/comments.xml", comments_xml),
        ]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();

        // Consecutive Alice comments share one heading; the later Alice
        // comment is NOT consecutive, so the heading repeats. Order of the
        // headings matches the comment order.
        assert_eq!(
            md.matches("### Alice").count(),
            2,
            "expected two Alice groups: {md}"
        );
        assert_eq!(
            md.matches("### Bob").count(),
            1,
            "expected one Bob group: {md}"
        );
        let first_alice = md.find("### Alice").expect("first Alice heading");
        let bob = md.find("### Bob").expect("Bob heading");
        let second_alice = md.rfind("### Alice").expect("second Alice heading");
        assert!(
            first_alice < bob && bob < second_alice,
            "heading order: {md}"
        );
        for text in [
            "First thought",
            "Second thought",
            "Third thought",
            "Bob's note",
            "Return thought",
        ] {
            assert!(md.contains(text), "missing comment text {text:?}: {md}");
        }
    }

    #[test]
    fn extract_markdown_multi_block_footnote_indented() {
        let footnotes_xml = r#"<?xml version="1.0"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:footnoteRef/><w:t>First paragraph.</w:t></w:r></w:p><w:p><w:r><w:t>Second paragraph.</w:t></w:r></w:p></w:footnote>
</w:footnotes>"#;
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>Cited</w:t><w:footnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/footnotes.xml", footnotes_xml),
        ]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();

        // Definition-list form: `[^1]:` on the label line, then every line
        // of the body indented 4 spaces (CommonMark continuation).
        assert!(
            md.contains("[^1]:\n    First paragraph."),
            "indented definition: {md}"
        );
        assert!(
            md.contains("    Second paragraph."),
            "indented continuation: {md}"
        );
        // The inline single-line form is for single-paragraph notes only.
        assert!(
            !md.contains("[^1]: First paragraph."),
            "inline form used for multi-block note: {md}"
        );
    }

    #[test]
    fn extract_markdown_table_only_footnote_indented() {
        // A table-only footnote must use the indented (multi-block)
        // definition form: the inline single-line form would let the
        // table's second line escape the `[^1]:` definition, which is
        // invalid CommonMark.
        let footnotes_xml = r#"<?xml version="1.0"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Table cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:footnote>
</w:footnotes>"#;
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>Cited</w:t><w:footnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/footnotes.xml", footnotes_xml),
        ]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();

        // Label line, then every body line indented 4 spaces: the table
        // header starts with 4 spaces + `| `.
        assert!(
            md.contains("[^1]:\n    | Table cell |"),
            "indented table definition: {md}"
        );
        assert!(
            md.contains("\n    | --- |"),
            "indented table separator: {md}"
        );
        // The inline form would emit `[^1]: | …` on the label line — banned.
        assert!(
            !md.contains("[^1]: |"),
            "inline form used for table-only note: {md}"
        );
    }

    #[test]
    fn extract_markdown_ragged_table_matches_block_renderer() {
        // A ragged table (a later row has more cells than the header) must
        // match the buffered block renderer byte-for-byte: `ncols` is the max
        // row width and every row (including the header) is padded with empty
        // cells instead of the streaming path truncating to the first row.
        let body_tbl = r#"
<w:tbl>
  <w:tr>
    <w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc>
    <w:tc><w:p><w:r><w:t>Age</w:t></w:r></w:p></w:tc>
  </w:tr>
  <w:tr>
    <w:tc><w:p><w:r><w:t>Alice</w:t></w:r></w:p></w:tc>
    <w:tc><w:p><w:r><w:t>30</w:t></w:r></w:p></w:tc>
    <w:tc><w:p><w:r><w:t>Extra</w:t></w:r></w:p></w:tc>
  </w:tr>
</w:tbl>"#;

        let data = minimal_docx(&[("word/document.xml", &document_xml(body_tbl))]);

        let table = Block::Table {
            rows: vec![
                vec![
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("Name", false, false)],
                    }],
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("Age", false, false)],
                    }],
                ],
                vec![
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("Alice", false, false)],
                    }],
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("30", false, false)],
                    }],
                    vec![Block::Paragraph {
                        style: ParaStyle::default(),
                        runs: vec![run("Extra", false, false)],
                    }],
                ],
            ],
        };
        let mut reference = String::new();
        render_block_markdown(&table, &mut reference);

        let streamed = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();
        assert_eq!(streamed, reference);
    }

    #[test]
    fn extract_markdown_empty_defined_note_no_marker_no_section() {
        // A defined note whose blocks render empty must not be seeded: the
        // body emits no marker and the trailer omits the whole section (no
        // dangling `[^1]`, no empty `## Footnotes`).
        let footnotes_xml = r#"<?xml version="1.0"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p/><w:p/></w:footnote>
  <w:footnote w:id="2"><w:p/></w:footnote>
</w:footnotes>"#;
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>Ref</w:t><w:footnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/footnotes.xml", footnotes_xml),
        ]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();

        assert!(md.contains("Ref"), "body text missing: {md}");
        assert!(!md.contains("[^1]"), "empty note got a marker: {md}");
        // Trailer: both notes are empty, so the section is omitted entirely
        // (the unreferenced empty note id 2 is trivially excluded too).
        assert!(
            !md.contains("## Footnotes"),
            "empty notes got a section: {md}"
        );
    }

    #[test]
    fn extract_plain_footnotes_multi_paragraph_continuation() {
        let footnotes_xml = r#"<?xml version="1.0"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:footnoteRef/><w:t>First paragraph.</w:t></w:r></w:p><w:p><w:r><w:t>Second paragraph.</w:t></w:r></w:p></w:footnote>
</w:footnotes>"#;
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>Cited</w:t><w:footnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/footnotes.xml", footnotes_xml),
        ]);
        let plain = extract_plain(&data, crate::ExtractOptions::default()).unwrap();

        assert!(
            plain.contains("\n\n--- Footnotes ---\n"),
            "blank line before trailer: {plain}"
        );
        // First line carries the [1] bracket; the second paragraph continues
        // on its own line WITHOUT a repeated bracket. The plain renderer
        // separates consecutive paragraph blocks with a blank line (its
        // regular between-paragraph convention), so both are expected here.
        assert!(
            plain.contains("[1] First paragraph.\n\nSecond paragraph."),
            "continuation without bracket: {plain}"
        );
        assert!(
            !plain.contains("[1] Second paragraph."),
            "repeated bracket on continuation: {plain}"
        );
    }

    #[test]
    fn extract_markdown_unreferenced_footnote_omitted() {
        let footnotes_xml = r#"<?xml version="1.0"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:footnoteRef/><w:t>Referenced note</w:t></w:r></w:p></w:footnote>
  <w:footnote w:id="2"><w:p><w:r><w:t>Hidden note</w:t></w:r></w:p></w:footnote>
</w:footnotes>"#;
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>Only one</w:t><w:footnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/footnotes.xml", footnotes_xml),
        ]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();

        assert!(
            md.contains("[^1]: Referenced note"),
            "referenced note missing: {md}"
        );
        assert!(
            !md.contains("Hidden note"),
            "unreferenced note leaked: {md}"
        );
        assert!(!md.contains("[^2]"), "unreferenced note got a label: {md}");
    }

    #[test]
    fn extract_markdown_empty_extras_identical_to_body_only() {
        // No extras parts at all → output is exactly the body (regression:
        // trailer wiring must not alter body-only documents).
        let plain_doc = minimal_docx(&[(
            "word/document.xml",
            &document_xml("<w:p><w:r><w:t>Body only</w:t></w:r></w:p>"),
        )]);
        assert_eq!(
            extract_markdown(&plain_doc, crate::ExtractOptions::default()).unwrap(),
            "Body only\n\n"
        );
        assert_eq!(
            extract_plain(&plain_doc, crate::ExtractOptions::default()).unwrap(),
            "Body only\n"
        );

        // With images enabled and still no extras parts: body, inline image
        // reference, then the trailing definition — nothing else.
        let image_doc = image_docx(
            r#"<w:p><w:r><w:t>Pic</w:t></w:r><w:r><w:drawing><a:blip r:embed="rId5"/></w:drawing></w:r></w:p>"#,
            &[],
        );
        assert_eq!(
            extract_markdown(
                &image_doc,
                crate::ExtractOptions {
                    images: true,
                    ..crate::ExtractOptions::default()
                }
            )
            .unwrap(),
            "Pic\n\n![][image1]\n\n[image1]: <data:image/png;base64,iVBORw0KGgo=>\n"
        );
    }

    #[test]
    fn extract_markdown_images_extras_before_defs() {
        let footnotes_xml = r#"<?xml version="1.0"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:footnoteRef/><w:t>Source A</w:t></w:r></w:p></w:footnote>
</w:footnotes>"#;
        let data = image_docx(
            r#"<w:p><w:r><w:t>Pic</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:drawing><a:blip r:embed="rId5"/></w:drawing></w:r></w:p>"#,
            &[("word/footnotes.xml", footnotes_xml)],
        );
        let md = extract_markdown(
            &data,
            crate::ExtractOptions {
                images: true,
                ..crate::ExtractOptions::default()
            },
        )
        .unwrap();

        // The inline image reference renders in the body…
        assert!(md.contains("![][image1]"), "inline image ref: {md}");
        // …but the definition block is appended AFTER the extras trailers.
        let footnotes_at = md.find("## Footnotes").expect("footnotes section");
        let defs_at = md
            .find("[image1]: <data:image/png;base64,")
            .expect("image definition");
        assert!(
            footnotes_at < defs_at,
            "extras must precede image defs: {md}"
        );
        assert!(md.contains("[^1]: Source A"), "footnote definition: {md}");
    }

    #[test]
    fn extract_plain_comments_trailer() {
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml("<w:p><w:r><w:t>Body only</w:t></w:r></w:p>"),
            ),
            ("word/comments.xml", COMMENTS_XML),
        ]);
        let plain = extract_plain(&data, crate::ExtractOptions::default()).unwrap();

        // Section heading after the body, one blank line apart; no other
        // trailer sections (empty sections are omitted).
        let body_at = plain.find("Body only").expect("body text");
        let comments_at = plain.find("--- Comments ---").expect("comments section");
        assert!(body_at < comments_at, "body must precede trailer: {plain}");
        assert!(
            plain.contains("\n\n--- Comments ---\n"),
            "blank line before trailer: {plain}"
        );
        assert!(
            !plain.contains("--- Footnotes ---"),
            "no footnotes: {plain}"
        );
        // Consecutive Alice comments share one [Alice] group; the missing
        // author maps to [Anonymous] at parse; Bob's whitespace-only comment
        // is dropped entirely.
        assert_eq!(
            plain.matches("[Alice]").count(),
            1,
            "Alice must be grouped: {plain}"
        );
        assert!(plain.contains("[Anonymous]"), "anonymous group: {plain}");
        for text in ["First para", "Second para", "Last word", "No author"] {
            assert!(
                plain.contains(text),
                "missing comment text {text:?}: {plain}"
            );
        }
        assert!(
            !plain.contains("[Bob]"),
            "empty comment must be dropped: {plain}"
        );
    }

    #[test]
    fn extract_markdown_empty_comments_section_omitted() {
        // A comments part whose every comment body is whitespace-only parses
        // to zero comments: both renderers must omit the section entirely
        // and stay byte-identical to the body-only document.
        let comments_xml = r#"<?xml version="1.0"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Nobody"><w:p><w:r><w:t>   </w:t></w:r></w:p></w:comment>
</w:comments>"#;
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml("<w:p><w:r><w:t>Body</w:t></w:r></w:p>"),
            ),
            ("word/comments.xml", comments_xml),
        ]);
        assert_eq!(
            extract_markdown(&data, crate::ExtractOptions::default()).unwrap(),
            "Body\n\n",
            "empty comments section must be omitted: {}",
            extract_markdown(&data, crate::ExtractOptions::default()).unwrap()
        );
        assert_eq!(
            extract_plain(&data, crate::ExtractOptions::default()).unwrap(),
            "Body\n",
            "empty comments section must be omitted: {}",
            extract_plain(&data, crate::ExtractOptions::default()).unwrap()
        );
    }

    #[test]
    fn extract_plain_endnotes_trailer() {
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>See</w:t><w:endnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/endnotes.xml", ENDNOTES_XML),
        ]);
        let plain = extract_plain(&data, crate::ExtractOptions::default()).unwrap();

        let body_at = plain.find("See").expect("body text");
        let endnotes_at = plain.find("--- Endnotes ---").expect("endnotes section");
        assert!(body_at < endnotes_at, "body must precede trailer: {plain}");
        assert!(
            plain.contains("[e1] Endnote B"),
            "endnote definition: {plain}"
        );
    }

    #[test]
    fn extract_markdown_trailer_spacing_single_blank_line() {
        // Body ending in a paragraph already ends with a blank line; the
        // trailer must not add more than one blank line between them.
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(
                    r#"<w:p><w:r><w:t>Body</w:t><w:footnoteReference w:id="1"/></w:r></w:p>"#,
                ),
            ),
            ("word/footnotes.xml", FOOTNOTES_XML),
        ]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();

        assert!(
            md.contains("\n\n## Footnotes"),
            "exactly one blank line before trailer: {md}"
        );
        assert!(!md.contains("\n\n\n"), "more than one blank line: {md}");
    }

    // ── read_optional_part: missing vs present-but-unreadable ─────────

    #[test]
    fn read_optional_part_returns_some_when_part_present() {
        let data = minimal_docx(&[("word/footnotes.xml", "<w:footnotes/>")]);
        let mut archive = ZipArchive::new(Cursor::new(data.as_slice())).unwrap();
        let got = read_optional_part(&mut archive, "word/footnotes.xml").unwrap();
        assert_eq!(got.as_deref(), Some("<w:footnotes/>"));
    }

    #[test]
    fn read_optional_part_returns_none_when_part_missing() {
        let data = minimal_docx(&[]);
        let mut archive = ZipArchive::new(Cursor::new(data.as_slice())).unwrap();
        let got = read_optional_part(&mut archive, "word/footnotes.xml").unwrap();
        assert!(
            got.is_none(),
            "a genuinely missing part must be omitted, never an error"
        );
    }

    #[test]
    fn read_optional_part_fails_when_present_part_is_corrupt() {
        // A single-entry zip whose deflated data is corrupted mid-stream
        // (local header and central directory stay intact): the part exists,
        // so extraction must fail instead of silently treating it as missing.
        let xml = r#"<w:footnotes><w:footnote w:id="1"><w:p><w:r><w:t>x</w:t></w:r></w:p></w:footnote></w:footnotes>"#;
        let mut data = {
            let mut z = ZipWriter::new(Cursor::new(Vec::new()));
            z.start_file("word/footnotes.xml", SimpleFileOptions::default())
                .unwrap();
            z.write_all(xml.as_bytes()).unwrap();
            z.finish().unwrap().into_inner()
        };

        // The end-of-central-directory record occupies the trailing 22 bytes;
        // its central-directory offset lives at +16..+20.
        let eocd = data.len() - 22;
        assert_eq!(&data[eocd..eocd + 4], b"PK\x05\x06");
        let cd_offset = u32::from_le_bytes(data[eocd + 16..eocd + 20].try_into().unwrap()) as usize; // u32 → usize: lossless on 32+ bit
        assert_eq!(&data[cd_offset..cd_offset + 4], b"PK\x01\x02");

        // File data starts right after the 30-byte local header plus its
        // name and extra fields; compressed size comes from the central
        // directory entry (+20..+24) and the entry name length from +28..+30.
        let lh_name_len = usize::from(u16::from_le_bytes(data[26..28].try_into().unwrap()));
        let lh_extra_len = usize::from(u16::from_le_bytes(data[28..30].try_into().unwrap()));
        let name_len = usize::from(u16::from_le_bytes(
            data[cd_offset + 28..cd_offset + 30].try_into().unwrap(),
        ));
        assert_eq!(name_len, lh_name_len);
        let csize =
            u32::from_le_bytes(data[cd_offset + 20..cd_offset + 24].try_into().unwrap()) as usize; // u32 → usize: lossless on 32+ bit
        let mid = 30 + lh_name_len + lh_extra_len + csize / 2;
        data[mid] ^= 0xFF;

        let mut archive = ZipArchive::new(Cursor::new(data.as_slice())).unwrap();
        let got = read_optional_part(&mut archive, "word/footnotes.xml");
        assert!(
            got.is_err(),
            "a present-but-unreadable part must fail the extract"
        );
    }

    #[test]
    fn extract_markdown_to_equals_extract_markdown_on_locked_strings() {
        let opts = crate::ExtractOptions::default();
        let data = minimal_docx(&[(
            "word/document.xml",
            &document_xml("<w:p><w:r><w:t>Body only</w:t></w:r></w:p>"),
        )]);
        let a = extract_markdown(&data, opts.clone()).unwrap();
        assert_eq!(a, "Body only\n\n");
        let mut b = String::new();
        extract_markdown_to(&data, opts.clone(), &mut b).unwrap();
        assert_eq!(a, b);

        let plain_a = extract_plain(&data, opts.clone()).unwrap();
        assert_eq!(plain_a, "Body only\n");
        let mut plain_b = String::new();
        extract_plain_to(&data, opts, &mut plain_b).unwrap();
        assert_eq!(plain_a, plain_b);
    }

    #[test]
    fn extract_markdown_to_equals_extract_markdown_on_image_locked_string() {
        let data = image_docx(
            r#"<w:p><w:r><w:t>Pic</w:t></w:r><w:r><w:drawing><a:blip r:embed="rId5"/></w:drawing></w:r></w:p>"#,
            &[],
        );
        let opts = crate::ExtractOptions {
            images: true,
            ..crate::ExtractOptions::default()
        };
        let a = extract_markdown(&data, opts.clone()).unwrap();
        assert_eq!(
            a,
            "Pic\n\n![][image1]\n\n[image1]: <data:image/png;base64,iVBORw0KGgo=>\n"
        );
        let mut b = String::new();
        extract_markdown_to(&data, opts, &mut b).unwrap();
        assert_eq!(a, b);
    }

    #[test]
    fn extract_to_equals_extract_on_hi_locked_strings() {
        let data = minimal_docx(&[(
            "word/document.xml",
            &document_xml(r#"<w:p><w:r><w:t>Hi</w:t><w:footnoteReference w:id="1"/></w:r></w:p>"#),
        )]);
        let opts = crate::ExtractOptions::default();
        let a = extract_markdown(&data, opts.clone()).unwrap();
        assert_eq!(a, "Hi\n\n");
        let mut b = String::new();
        extract_markdown_to(&data, opts.clone(), &mut b).unwrap();
        assert_eq!(a, b);
        let plain_a = extract_plain(&data, opts.clone()).unwrap();
        assert_eq!(plain_a, "Hi\n");
        let mut plain_b = String::new();
        extract_plain_to(&data, opts, &mut plain_b).unwrap();
        assert_eq!(plain_a, plain_b);
    }

    // ── tracked changes (--revisions / ExtractOptions.revisions) ─────

    fn revision_opts() -> crate::ExtractOptions {
        crate::ExtractOptions {
            revisions: true,
            ..crate::ExtractOptions::default()
        }
    }

    #[test]
    fn extract_revisions_off_keeps_ins_text_and_drops_deltext() {
        let body = concat!(
            r#"<w:p><w:r><w:t>Keep </w:t></w:r>"#,
            r#"<w:ins w:id="1" w:author="A" w:date="D"><w:r><w:t>added</w:t></w:r></w:ins>"#,
            r#"<w:del w:id="2" w:author="A" w:date="D"><w:r><w:delText>removed</w:delText></w:r></w:del>"#,
            r#"<w:r><w:t> tail</w:t></w:r></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        let md = extract_markdown(&data, crate::ExtractOptions::default()).unwrap();
        assert_eq!(md, "Keep added tail\n\n");
        assert!(
            !md.contains("<ins") && !md.contains("<del"),
            "tags leaked without the flag: {md}"
        );
        assert_eq!(
            extract_plain(&data, crate::ExtractOptions::default()).unwrap(),
            "Keep added tail\n"
        );
    }

    #[test]
    fn extract_revisions_wraps_adjacent_del_and_ins_in_order() {
        // A replacement stays two tags — deletion first, insertion second —
        // with the unchanged words around them untouched.
        let body = concat!(
            r#"<w:p><w:r><w:t>Before </w:t></w:r>"#,
            r#"<w:del w:id="1" w:author="Ada" w:date="2024-01-15T09:00:00Z"><w:r><w:delText>colour</w:delText></w:r></w:del>"#,
            r#"<w:ins w:id="2" w:author="Ada" w:date="2024-01-15T09:00:00Z"><w:r><w:t>color</w:t></w:r></w:ins>"#,
            r#"<w:r><w:t> after</w:t></w:r></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        let tags = concat!(
            r#"<del datetime="2024-01-15T09:00:00Z" data-author="Ada">colour</del>"#,
            r#"<ins datetime="2024-01-15T09:00:00Z" data-author="Ada">color</ins>"#,
        );
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            format!("Before {tags} after\n\n")
        );
        assert_eq!(
            extract_plain(&data, revision_opts()).unwrap(),
            format!("Before {tags} after\n")
        );
    }

    #[test]
    fn extract_revisions_missing_author_date_and_escaped_author() {
        let body = concat!(
            r#"<w:p>"#,
            r#"<w:ins w:id="1"><w:r><w:t>no attrs</w:t></w:r></w:ins>"#,
            r#"<w:del w:id="2" w:author="Alice"><w:r><w:delText>author only</w:delText></w:r></w:del>"#,
            r#"<w:ins w:id="3" w:date="2024-01-15T09:00:00Z"><w:r><w:t>date only</w:t></w:r></w:ins>"#,
            r#"<w:del w:id="4" w:author="Ada &amp; &quot;Danger&quot;" w:date="2024-01-15T09:00:00Z"><w:r><w:delText>quoted</w:delText></w:r></w:del>"#,
            r#"</w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        let expected = concat!(
            "<ins>no attrs</ins>",
            r#"<del data-author="Alice">author only</del>"#,
            r#"<ins datetime="2024-01-15T09:00:00Z">date only</ins>"#,
            r#"<del datetime="2024-01-15T09:00:00Z" data-author="Ada &amp; &quot;Danger&quot;">quoted</del>"#,
        );
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            format!("{expected}\n\n")
        );
    }

    #[test]
    fn extract_revisions_escapes_text_content() {
        let body = r#"<w:p><w:ins w:id="1" w:author="A" w:date="D"><w:r><w:t>a &lt; b &amp; c &gt; d</w:t></w:r></w:ins></w:p>"#;
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        let tag = r#"<ins datetime="D" data-author="A">a &lt; b &amp; c &gt; d</ins>"#;
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            format!("{tag}\n\n")
        );
        assert_eq!(
            extract_plain(&data, revision_opts()).unwrap(),
            format!("{tag}\n")
        );
    }

    #[test]
    fn extract_revisions_bold_inside_ins_stays_inside_tag() {
        // The revision boundary must split markdown grouping: the plain bold
        // run and the inserted bold run may not share one `**` pair.
        let body = concat!(
            r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>plain</w:t></w:r>"#,
            r#"<w:ins w:id="1" w:author="A" w:date="D"><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r></w:ins>"#,
            r#"</w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            "**plain**<ins datetime=\"D\" data-author=\"A\">**bold**</ins>\n\n"
        );
    }

    #[test]
    fn extract_revisions_hyperlink_groups_only_within_one_revision() {
        let body = concat!(
            r#"<w:p><w:hyperlink r:id="rId9">"#,
            r#"<w:r><w:t>a</w:t></w:r>"#,
            r#"<w:ins w:id="1" w:author="A" w:date="D"><w:r><w:t>b</w:t></w:r><w:r><w:t>b2</w:t></w:r></w:ins>"#,
            r#"<w:r><w:t>c</w:t></w:r>"#,
            r#"</w:hyperlink></w:p>"#,
        );
        let rels_xml = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
</Relationships>"#;
        let data = minimal_docx(&[
            ("word/document.xml", &document_xml(body)),
            ("word/_rels/document.xml.rels", rels_xml),
        ]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            "[a](https://example.com)<ins datetime=\"D\" data-author=\"A\">[bb2](https://example.com)</ins>[c](https://example.com)\n\n"
        );
    }

    #[test]
    fn extract_revisions_in_table_cell() {
        let body = concat!(
            "<w:tbl><w:tr>",
            r#"<w:tc><w:p><w:r><w:t>a</w:t></w:r><w:ins w:id="1" w:author="A" w:date="D"><w:r><w:t>added</w:t></w:r></w:ins></w:p></w:tc>"#,
            r#"<w:tc><w:p><w:del w:id="2" w:author="A" w:date="D"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p></w:tc>"#,
            "</w:tr></w:tbl>",
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        let md = extract_markdown(&data, revision_opts()).unwrap();
        assert!(
            md.contains(
                "| a<ins datetime=\"D\" data-author=\"A\">added</ins> | \
                 <del datetime=\"D\" data-author=\"A\">gone</del> |"
            ),
            "table markdown: {md}"
        );
        // The deletion-only cell is not dropped: the `<del>` tag is content.
        let plain = extract_plain(&data, revision_opts()).unwrap();
        assert!(
            plain.contains(
                "a<ins datetime=\"D\" data-author=\"A\">added</ins>\t\
                 <del datetime=\"D\" data-author=\"A\">gone</del>"
            ),
            "table plain: {plain}"
        );
    }

    #[test]
    fn extract_revisions_del_wrapping_whole_paragraph() {
        let body = concat!(
            r#"<w:p><w:r><w:t>keep</w:t></w:r></w:p>"#,
            r#"<w:del w:id="1" w:author="A" w:date="D"><w:p><w:r><w:delText>whole paragraph gone</w:delText></w:r></w:p></w:del>"#,
            r#"<w:p><w:r><w:t>tail</w:t></w:r></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            "keep\n\n<del datetime=\"D\" data-author=\"A\">whole paragraph gone</del>\n\ntail\n\n"
        );
        // Accepted (default): the deleted paragraph renders empty and is
        // omitted entirely.
        assert_eq!(
            extract_markdown(&data, crate::ExtractOptions::default()).unwrap(),
            "keep\n\ntail\n\n"
        );
    }

    #[test]
    fn extract_revisions_move_from_and_move_to() {
        // Word writes `w:t` inside `w:moveFrom` (MoveFromRun, ECMA-376
        // §17.13.5.22), not `w:delText`.
        let body = concat!(
            r#"<w:p>"#,
            r#"<w:moveFrom w:id="1" w:author="A" w:date="D"><w:r><w:t>moved away</w:t></w:r></w:moveFrom>"#,
            r#"<w:moveTo w:id="2" w:author="A" w:date="D"><w:r><w:t>moved here</w:t></w:r></w:moveTo>"#,
            r#"</w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            "<del datetime=\"D\" data-author=\"A\">moved away</del><ins datetime=\"D\" data-author=\"A\">moved here</ins>\n\n"
        );
        // Default: both texts are `w:t`, so both survive concatenated.
        assert_eq!(
            extract_markdown(&data, crate::ExtractOptions::default()).unwrap(),
            "moved awaymoved here\n\n"
        );
    }

    #[test]
    fn extract_revisions_wt_inside_del_is_read() {
        // Word writes `w:delText` inside `w:del`, but a non-conformant
        // `w:t` there must not vanish when revisions are on.
        let body = concat!(
            r#"<w:p><w:r><w:t>before </w:t></w:r>"#,
            r#"<w:del w:id="1" w:author="A" w:date="D"><w:r><w:t>gone</w:t></w:r></w:del>"#,
            r#"<w:r><w:t> after</w:t></w:r></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            "before <del datetime=\"D\" data-author=\"A\">gone</del> after\n\n"
        );
        // Accept-all (pre-existing behavior): every `w:t` is read, so the
        // deletion's text survives without a tag.
        assert_eq!(
            extract_markdown(&data, crate::ExtractOptions::default()).unwrap(),
            "before gone after\n\n"
        );
    }

    #[test]
    fn extract_revisions_whitespace_only_del_keeps_its_tag() {
        // An empty revision means no characters. A preserved space is a
        // character, so the tag stays and the space stays inside it.
        let body = concat!(
            r#"<w:p><w:r><w:t>foo</w:t></w:r>"#,
            r#"<w:del w:id="1" w:author="A" w:date="D"><w:r><w:delText xml:space="preserve"> </w:delText></w:r></w:del>"#,
            r#"<w:r><w:t>bar</w:t></w:r></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            "foo<del datetime=\"D\" data-author=\"A\"> </del>bar\n\n"
        );
        assert_eq!(
            extract_plain(&data, revision_opts()).unwrap(),
            "foo<del datetime=\"D\" data-author=\"A\"> </del>bar\n"
        );
        assert_eq!(
            extract_markdown(&data, crate::ExtractOptions::default()).unwrap(),
            "foobar\n\n"
        );
    }

    #[test]
    fn extract_revisions_deleted_br_stays_inside_del() {
        // A deleted `w:br` is a newline character inside the deletion; it
        // must render inside `<del>`, not as a bare break between words.
        let body = concat!(
            r#"<w:p><w:r><w:t>above</w:t></w:r>"#,
            r#"<w:del w:id="1" w:author="A" w:date="D"><w:r><w:br/></w:r></w:del>"#,
            r#"<w:r><w:t>below</w:t></w:r></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            "above<del datetime=\"D\" data-author=\"A\">\n</del>below\n\n"
        );
        assert_eq!(
            extract_plain(&data, revision_opts()).unwrap(),
            "above<del datetime=\"D\" data-author=\"A\">\n</del>below\n"
        );
    }

    #[test]
    fn extract_revisions_empty_date_omits_datetime() {
        let body = r#"<w:p><w:ins w:id="1" w:author="A" w:date=""><w:r><w:t>added</w:t></w:r></w:ins></w:p>"#;
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            "<ins data-author=\"A\">added</ins>\n\n"
        );
    }

    #[test]
    fn extract_revisions_author_newlines_stay_inside_the_attribute() {
        // A newline in `w:author` must not break out of the quoted
        // attribute, where the next line would become live markdown (and
        // bypass `safe_link_url`).
        let body = concat!(
            r#"<w:p><w:ins w:id="1" w:author="x&#10;&#10;[click](javascript:alert(1))" w:date="D">"#,
            r#"<w:r><w:t>added</w:t></w:r></w:ins></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        let md = extract_markdown(&data, revision_opts()).unwrap();
        assert_eq!(
            md,
            "<ins datetime=\"D\" data-author=\"x&#10;&#10;[click](javascript:alert(1))\">added</ins>\n\n"
        );
        assert!(
            !md.contains("\n\n[click]"),
            "author broke out of the attribute: {md:?}"
        );
    }

    #[test]
    fn extract_revisions_empty_wrappers_emit_nothing() {
        let body = concat!(
            r#"<w:p><w:r><w:t>a</w:t></w:r>"#,
            r#"<w:ins w:id="1" w:author="A" w:date="D"/>"#,
            r#"<w:del w:id="2" w:author="A" w:date="D"><w:r><w:delText></w:delText></w:r></w:del>"#,
            r#"<w:ins w:id="3" w:author="A" w:date="D"><w:r><w:t></w:t></w:r></w:ins>"#,
            r#"<w:r><w:t>b</w:t></w:r></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(extract_markdown(&data, revision_opts()).unwrap(), "ab\n\n");
        assert_eq!(extract_plain(&data, revision_opts()).unwrap(), "ab\n");
    }

    #[test]
    fn extract_revisions_flag_no_revisions_is_byte_identical() {
        let body = concat!(
            r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r><w:r><w:t> and plain</w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>Second</w:t></w:r></w:p>"#,
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        assert_eq!(
            extract_markdown(&data, revision_opts()).unwrap(),
            extract_markdown(&data, crate::ExtractOptions::default()).unwrap()
        );
        assert_eq!(
            extract_plain(&data, revision_opts()).unwrap(),
            extract_plain(&data, crate::ExtractOptions::default()).unwrap()
        );
    }

    #[test]
    fn extract_revisions_comment_trailer_present_and_not_wrapped() {
        let body = r#"<w:p><w:ins w:id="1" w:author="A" w:date="D"><w:r><w:t>inserted</w:t></w:r></w:ins></w:p>"#;
        let data = minimal_docx(&[
            ("word/document.xml", &document_xml(body)),
            ("word/comments.xml", COMMENTS_XML),
        ]);
        let md = extract_markdown(&data, revision_opts()).unwrap();
        assert!(
            md.contains("<ins datetime=\"D\" data-author=\"A\">inserted</ins>"),
            "body revision missing: {md}"
        );
        let trailer = md.split("## Comments").nth(1).expect("comments trailer");
        assert!(trailer.contains("### Alice"), "trailer missing: {md}");
        assert!(trailer.contains("First para"), "comment text missing: {md}");
        assert!(
            !trailer.contains("<ins") && !trailer.contains("<del"),
            "comment trailer wrapped as a revision: {md}"
        );
    }

    #[test]
    fn extract_revisions_inside_comment_body_are_tagged() {
        // Section 3: a revision inside a comments/footnotes/endnotes part is
        // rendered with the same tags when the part is parsed.
        let comments_xml = r#"<?xml version="1.0"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Alice"><w:p><w:ins w:id="1" w:author="Bob" w:date="D"><w:r><w:t>inserted note</w:t></w:r></w:ins></w:p></w:comment>
</w:comments>"#;
        let data = minimal_docx(&[
            (
                "word/document.xml",
                &document_xml(r"<w:p><w:r><w:t>Body</w:t></w:r></w:p>"),
            ),
            ("word/comments.xml", comments_xml),
        ]);
        let md = extract_markdown(&data, revision_opts()).unwrap();
        assert!(
            md.contains("<ins datetime=\"D\" data-author=\"Bob\">inserted note</ins>"),
            "comment revision not tagged: {md}"
        );
    }

    #[test]
    fn extract_revisions_buffered_ocr_path_matches_streaming() {
        // `opts.ocr` routes DOCX through the buffered block walker; the two
        // paths must render tracked changes identically. No images are
        // present, so no OCR model is touched.
        let body = concat!(
            r#"<w:p><w:r><w:t>keep </w:t></w:r>"#,
            r#"<w:del w:id="1" w:author="A" w:date="D"><w:r><w:delText>old</w:delText></w:r></w:del>"#,
            r#"<w:ins w:id="2" w:author="A" w:date="D"><w:r><w:t>new</w:t></w:r></w:ins>"#,
            r#"</w:p>"#,
            "<w:tbl><w:tr>",
            r#"<w:tc><w:p><w:del w:id="3" w:author="A" w:date="D"><w:r><w:delText>cell gone</w:delText></w:r></w:del></w:p></w:tc>"#,
            "</w:tr></w:tbl>",
        );
        let data = minimal_docx(&[("word/document.xml", &document_xml(body))]);
        let streamed = extract_markdown(&data, revision_opts()).unwrap();
        let buffered = extract_markdown(
            &data,
            crate::ExtractOptions {
                ocr: true,
                ..revision_opts()
            },
        )
        .unwrap();
        assert_eq!(streamed, buffered);
        assert!(
            buffered.contains("<del datetime=\"D\" data-author=\"A\">old</del>"),
            "buffered revision missing: {buffered}"
        );
    }
}
