//! Shared markdown inline formatting, hyperlink grouping, and image helpers.
//!
//! Both `docx.rs` and `pptx.rs` need to render text runs with bold/italic
//! formatting and group consecutive runs sharing the same hyperlink URL.
//! This module provides a single implementation via the [`InlineRun`] trait.
//!
//! The [`image_to_base64_md`] function encodes raw image bytes into a
//! self-contained markdown `![](data:...)` image tag for `--images` support.

use base64::{engine::general_purpose::STANDARD as BASE64, Engine as _};

/// Trait for a text run that can be rendered as markdown inline formatting.
///
/// Implemented by `docx::Run` and `pptx::TextRun` to allow shared rendering
/// logic without coupling the two modules.
pub(crate) trait InlineRun {
    /// The run's text content.
    fn text(&self) -> &str;
    /// Whether the run is bold.
    fn bold(&self) -> bool;
    /// Whether the run is italic.
    fn italic(&self) -> bool;
    /// The resolved hyperlink URL, if any.
    fn link_url(&self) -> Option<&str>;
    /// Whether [`text`](Self::text) must additionally be escaped for HTML
    /// (`&`, `<`, `>`) when rendered.
    ///
    /// DOCX runs inside a tracked-change wrapper override this so their text
    /// stays safe inside the emitted `<ins>`/`<del>` element. Defaults to no
    /// extra escaping.
    fn html_escape_text(&self) -> bool {
        false
    }
}

/// Escape `&`, `<`, and `>` for HTML text content.
pub(crate) fn escape_html_text(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            _ => out.push(c),
        }
    }
    out
}

/// Escape markdown inline specials in extracted text: `\` `` ` `` `*` `_`
/// `[` `]`. Applied to run text and link text so document content cannot
/// break out of the markdown we generate.
pub(crate) fn escape_md_inline(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '\\' | '`' | '*' | '_' | '[' | ']' => {
                out.push('\\');
                out.push(c);
            }
            _ => out.push(c),
        }
    }
    out
}

/// Make a URL safe to embed in `[text](url)`, or `None` to render the link
/// text without link syntax. Schemes are allowlisted to http/https/mailto/
/// ftp (scheme-less relative/fragment URLs pass), and `(`, `)`, and space
/// are percent-encoded so they cannot terminate the destination early.
pub(crate) fn safe_link_url(url: &str) -> Option<String> {
    let trimmed = url.trim();
    let lower = trimmed.to_ascii_lowercase();
    if let Some(i) = lower.find(':') {
        if !matches!(&lower[..i], "http" | "https" | "mailto" | "ftp") {
            return None;
        }
    }
    let mut out = String::with_capacity(trimmed.len());
    for c in trimmed.chars() {
        match c {
            '(' => out.push_str("%28"),
            ')' => out.push_str("%29"),
            ' ' => out.push_str("%20"),
            _ => out.push(c),
        }
    }
    Some(out)
}

/// Render a slice of runs as markdown with inline formatting and grouped
/// hyperlinks.
///
/// Adjacent runs sharing the same `link_url` are grouped so the markdown
/// link wraps the entire visible text: `[text](url)` instead of producing
/// separate `[part1](url)[part2](url)` fragments.
pub(crate) fn render_runs_markdown<R: InlineRun>(runs: &[R]) -> String {
    let mut out = String::new();
    let mut i = 0;

    while i < runs.len() {
        let run = &runs[i];

        // Group consecutive runs that share the same hyperlink URL
        if let Some(url) = run.link_url() {
            let mut link_text = String::new();
            while i < runs.len() && runs[i].link_url() == Some(url) {
                let r = &runs[i];
                if r.text().trim().is_empty() {
                    link_text.push_str(r.text());
                } else {
                    format_run_inline(r, &mut link_text);
                }
                i += 1;
            }
            let link_text = link_text.trim();
            if !link_text.is_empty() {
                match safe_link_url(url) {
                    Some(url) => {
                        out.push('[');
                        out.push_str(link_text);
                        out.push_str("](");
                        out.push_str(&url);
                        out.push(')');
                    }
                    // Unsafe scheme: emit the text without link syntax.
                    None => out.push_str(link_text),
                }
            }
            continue;
        }

        if run.text().trim().is_empty() {
            out.push_str(run.text());
            i += 1;
            continue;
        }

        format_run_inline(run, &mut out);
        i += 1;
    }

    out
}

/// Apply bold/italic formatting to a single run and append to `out`.
///
/// Whitespace-only runs are never wrapped in formatting markers.
pub(crate) fn format_run_inline<R: InlineRun>(run: &R, out: &mut String) {
    if run.text().trim().is_empty() {
        out.push_str(run.text());
        return;
    }

    let mut text = escape_md_inline(run.text());
    if run.html_escape_text() {
        text = escape_html_text(&text);
    }
    match (run.bold(), run.italic()) {
        (true, true) => {
            out.push_str("***");
            out.push_str(&text);
            out.push_str("***");
        }
        (true, false) => {
            out.push_str("**");
            out.push_str(&text);
            out.push_str("**");
        }
        (false, true) => {
            out.push('*');
            out.push_str(&text);
            out.push('*');
        }
        (false, false) => {
            out.push_str(&text);
        }
    }
}

// ── Image helpers ──────────────────────────────────────────────────

/// Detect the MIME type of an image from its magic bytes.
///
/// Returns `None` for unsupported formats (EMF, WMF, TIFF, etc.)
/// since they can't be rendered in markdown viewers / browsers.
pub(crate) fn detect_image_mime(data: &[u8]) -> Option<&'static str> {
    if data.len() < 4 {
        return None;
    }
    // JPEG: FF D8 FF
    if data[..3] == [0xFF, 0xD8, 0xFF] {
        return Some("image/jpeg");
    }
    // PNG: 89 50 4E 47
    if data[..4] == [0x89, 0x50, 0x4E, 0x47] {
        return Some("image/png");
    }
    // GIF: GIF87a or GIF89a
    if data.len() >= 6 && &data[..3] == b"GIF" {
        return Some("image/gif");
    }
    // WebP: RIFF....WEBP
    if data.len() >= 12 && &data[..4] == b"RIFF" && &data[8..12] == b"WEBP" {
        return Some("image/webp");
    }
    // BMP: BM
    if data[..2] == [0x42, 0x4D] {
        return Some("image/bmp");
    }
    // SVG: starts with '<' (heuristic — check for <?xml or <svg)
    if data[0] == b'<' {
        let prefix = std::str::from_utf8(&data[..data.len().min(256)]).unwrap_or("");
        if prefix.contains("<svg") {
            return Some("image/svg+xml");
        }
    }
    // EMF, WMF, TIFF, etc. — not supported in browsers/markdown
    None
}

/// A reference-style markdown image: an inline tag and a definition.
///
/// The inline tag (`![][image1]`) goes in the text flow; the definition
/// (`[image1]: <data:image/png;base64,...>`) goes at the end of the document.
/// This avoids extremely long lines that break some markdown renderers.
pub(crate) struct ImageRef {
    /// The inline reference to place in the text flow, e.g. `![][image1]`.
    pub(crate) inline: String,
    /// The definition to append at the document end, e.g. `[image1]: <data:...>`.
    pub(crate) definition: String,
}

/// Encode image data as a reference-style markdown image.
///
/// Returns `None` if the image format is unsupported (e.g., EMF/WMF).
/// The `id` is used for the reference label (e.g., `"image1"`).
pub(crate) fn image_to_base64_ref(data: &[u8], id: &str) -> Option<ImageRef> {
    let mime = detect_image_mime(data)?;
    let encoded = BASE64.encode(data);
    Some(ImageRef {
        inline: format!("![][{id}]"),
        definition: format!("[{id}]: <data:{mime};base64,{encoded}>"),
    })
}

/// Append OCR'd image text as a markdown blockquote: one `> ` line per
/// non-blank line of `text` (trailing whitespace trimmed), then a blank
/// line. Shared by the DOCX and PPTX renderers.
pub(crate) fn push_ocr_blockquote(out: &mut String, text: &str) {
    for line in text.lines() {
        if line.trim().is_empty() {
            continue;
        }
        out.push_str("> ");
        out.push_str(line.trim_end());
        out.push('\n');
    }
    out.push('\n');
}

/// Append OCR'd image text as plain-text paragraphs: each non-blank line
/// becomes a paragraph, blank-line separated. `first` tracks whether
/// anything has been written to `out` yet, so no leading blank line is
/// emitted for the very first paragraph. Shared by the DOCX and PPTX
/// renderers.
pub(crate) fn push_ocr_plain(out: &mut String, text: &str, first: &mut bool) {
    for para in text.split('\n') {
        let para = para.trim();
        if para.is_empty() {
            continue;
        }
        if !*first {
            out.push('\n');
        }
        out.push_str(para);
        out.push('\n');
        *first = false;
    }
}

/// Ensure a blank line separates the body from a trailer section: adds the
/// missing newline(s) unless the output already ends with two newlines.
/// No-op on empty output or when a blank line is already present. Shared by
/// the DOCX (comments/footnotes/endnotes) and PPTX (notes) renderers.
pub(crate) fn ensure_trailer_blank_line(out: &mut String) {
    if !out.is_empty() && !out.ends_with("\n\n") {
        if out.ends_with('\n') {
            out.push('\n');
        } else {
            out.push_str("\n\n");
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Test implementation of `InlineRun`.
    struct TestRun {
        text: String,
        bold: bool,
        italic: bool,
        link_url: Option<String>,
    }

    impl InlineRun for TestRun {
        fn text(&self) -> &str {
            &self.text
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
    }

    fn run(text: &str, bold: bool, italic: bool) -> TestRun {
        TestRun {
            text: text.into(),
            bold,
            italic,
            link_url: None,
        }
    }

    fn link_run(text: &str, bold: bool, italic: bool, url: &str) -> TestRun {
        TestRun {
            text: text.into(),
            bold,
            italic,
            link_url: Some(url.into()),
        }
    }

    // ── format_run_inline ────────────────────────────────────────

    #[test]
    fn format_plain() {
        let mut out = String::new();
        format_run_inline(&run("Hello", false, false), &mut out);
        assert_eq!(out, "Hello");
    }

    #[test]
    fn format_bold() {
        let mut out = String::new();
        format_run_inline(&run("Bold", true, false), &mut out);
        assert_eq!(out, "**Bold**");
    }

    #[test]
    fn format_italic() {
        let mut out = String::new();
        format_run_inline(&run("Italic", false, true), &mut out);
        assert_eq!(out, "*Italic*");
    }

    #[test]
    fn format_bold_italic() {
        let mut out = String::new();
        format_run_inline(&run("Both", true, true), &mut out);
        assert_eq!(out, "***Both***");
    }

    #[test]
    fn format_whitespace_not_formatted() {
        let mut out = String::new();
        format_run_inline(&run("   ", true, true), &mut out);
        assert_eq!(out, "   ");
    }

    // ── render_runs_markdown ─────────────────────────────────────

    #[test]
    fn runs_plain_text() {
        let runs = vec![run("Hello", false, false)];
        assert_eq!(render_runs_markdown(&runs), "Hello");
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
    fn runs_hyperlink_basic() {
        let runs = vec![link_run("click here", false, false, "https://example.com")];
        assert_eq!(
            render_runs_markdown(&runs),
            "[click here](https://example.com)"
        );
    }

    #[test]
    fn runs_hyperlink_bold() {
        let runs = vec![link_run("bold link", true, false, "https://example.com")];
        assert_eq!(
            render_runs_markdown(&runs),
            "[**bold link**](https://example.com)"
        );
    }

    #[test]
    fn runs_hyperlink_grouped() {
        let runs = vec![
            link_run("part ", false, false, "https://example.com"),
            link_run("one", true, false, "https://example.com"),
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
            link_run("this link", false, false, "https://example.com"),
            run(" for details", false, false),
        ];
        assert_eq!(
            render_runs_markdown(&runs),
            "See [this link](https://example.com) for details"
        );
    }

    #[test]
    fn runs_empty() {
        let runs: Vec<TestRun> = vec![];
        assert_eq!(render_runs_markdown(&runs), "");
    }

    // ── image helpers ─────────────────────────────────────────────

    #[test]
    fn detect_jpeg() {
        assert_eq!(
            detect_image_mime(&[0xFF, 0xD8, 0xFF, 0xE0]),
            Some("image/jpeg")
        );
    }

    #[test]
    fn detect_png() {
        assert_eq!(
            detect_image_mime(&[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]),
            Some("image/png")
        );
    }

    #[test]
    fn detect_gif() {
        assert_eq!(detect_image_mime(b"GIF89a"), Some("image/gif"));
    }

    #[test]
    fn detect_webp() {
        assert_eq!(
            detect_image_mime(b"RIFF\x00\x00\x00\x00WEBP"),
            Some("image/webp")
        );
    }

    #[test]
    fn detect_bmp() {
        assert_eq!(
            detect_image_mime(&[0x42, 0x4D, 0x00, 0x00]),
            Some("image/bmp")
        );
    }

    #[test]
    fn detect_unsupported() {
        // EMF magic bytes — should be None
        assert_eq!(detect_image_mime(&[0x01, 0x00, 0x00, 0x00]), None);
    }

    #[test]
    fn detect_too_short() {
        assert_eq!(detect_image_mime(&[0xFF, 0xD8]), None);
    }

    #[test]
    fn image_to_base64_ref_jpeg() {
        let data = &[0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x10];
        let img = image_to_base64_ref(data, "image1").unwrap();
        assert_eq!(img.inline, "![][image1]");
        assert!(img
            .definition
            .starts_with("[image1]: <data:image/jpeg;base64,"));
        assert!(img.definition.ends_with('>'));
    }

    #[test]
    fn image_to_base64_ref_unsupported() {
        let data = &[0x01, 0x00, 0x00, 0x00]; // not a recognized format
        assert!(image_to_base64_ref(data, "image1").is_none());
    }

    #[test]
    fn ocr_blockquote_skips_blank_lines() {
        let mut out = String::new();
        push_ocr_blockquote(&mut out, "one\n\n  \ntwo  \n");
        assert_eq!(out, "> one\n> two\n\n");
    }

    #[test]
    fn ocr_plain_paragraphs_respect_first_flag() {
        let mut out = String::new();
        let mut first = true;
        push_ocr_plain(&mut out, "a\n\nb", &mut first);
        assert_eq!(out, "a\n\nb\n");
        push_ocr_plain(&mut out, "c", &mut first);
        assert_eq!(out, "a\n\nb\n\nc\n");
    }

    // ── escaping / URL safety ─────────────────────────────────

    #[test]
    fn escape_md_inline_escapes_specials() {
        assert_eq!(
            escape_md_inline("a*b_c[d]e\\f`g"),
            "a\\*b\\_c\\[d\\]e\\\\f\\`g"
        );
        assert_eq!(escape_md_inline("plain text"), "plain text");
    }

    #[test]
    fn format_escapes_text_but_not_markers() {
        let mut out = String::new();
        format_run_inline(&run("5 * 3", true, false), &mut out);
        assert_eq!(out, "**5 \\* 3**");
    }

    #[test]
    fn link_text_is_escaped() {
        let runs = vec![link_run("a [b]", false, false, "https://example.com")];
        assert_eq!(
            render_runs_markdown(&runs),
            "[a \\[b\\]](https://example.com)"
        );
    }

    #[test]
    fn unsafe_scheme_renders_as_plain_text() {
        let runs = vec![link_run("click", false, false, "javascript:alert(1)")];
        assert_eq!(render_runs_markdown(&runs), "click");
    }

    #[test]
    fn url_parens_and_spaces_are_encoded() {
        let runs = vec![link_run("t", false, false, "https://x.org/a (b)")];
        assert_eq!(
            render_runs_markdown(&runs),
            "[t](https://x.org/a%20%28b%29)"
        );
    }

    #[test]
    fn scheme_less_urls_are_kept() {
        let runs = vec![link_run("rel", false, false, "/docs/page#frag")];
        assert_eq!(render_runs_markdown(&runs), "[rel](/docs/page#frag)");
    }
}
