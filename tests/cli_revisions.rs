//! CLI integration tests for `--revisions` flag wiring.
//!
//! The tracked-change fixture is built here as a tiny `word/document.xml`
//! so the binary is exercised end to end: flag → `ExtractOptions` → output.

use std::process::{Command, Stdio};

/// A minimal docx with one paragraph: "keep " then a deletion and an
/// insertion by the same author at the same time.
fn revision_docx() -> Vec<u8> {
    use std::io::Write;
    let mut buf = std::io::Cursor::new(Vec::new());
    let mut z = zip::ZipWriter::new(&mut buf);
    z.start_file(
        "word/document.xml",
        zip::write::SimpleFileOptions::default(),
    )
    .unwrap();
    z.write_all(
        br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>keep </w:t></w:r><w:del w:id="1" w:author="A" w:date="D"><w:r><w:delText>gone</w:delText></w:r></w:del><w:ins w:id="2" w:author="A" w:date="D"><w:r><w:t>new</w:t></w:r></w:ins></w:p></w:body></w:document>"#,
    )
    .unwrap();
    z.finish().unwrap();
    buf.into_inner()
}

fn fixture_path(tag: &str) -> std::path::PathBuf {
    let path = std::env::temp_dir().join(format!("batdoc-cli-{tag}-{}.docx", std::process::id()));
    std::fs::write(&path, revision_docx()).unwrap();
    path
}

#[test]
fn revisions_flag_wraps_tracked_changes() {
    let path = fixture_path("revisions");
    let out = Command::new(env!("CARGO_BIN_EXE_batdoc"))
        .args(["--plain", "--revisions"])
        .arg(&path)
        .stdin(Stdio::null())
        .output()
        .unwrap();
    let _ = std::fs::remove_file(&path);
    assert!(
        out.status.success(),
        "stderr: {}",
        String::from_utf8_lossy(&out.stderr)
    );
    let stdout = String::from_utf8_lossy(&out.stdout);
    assert!(
        stdout.contains("<del datetime=\"D\" data-author=\"A\">gone</del>"),
        "deletion tag missing: {stdout}"
    );
    assert!(
        stdout.contains("<ins datetime=\"D\" data-author=\"A\">new</ins>"),
        "insertion tag missing: {stdout}"
    );
}

#[test]
fn revisions_flag_absent_shows_accepted_text() {
    let path = fixture_path("accepted");
    let out = Command::new(env!("CARGO_BIN_EXE_batdoc"))
        .args(["--plain"])
        .arg(&path)
        .stdin(Stdio::null())
        .output()
        .unwrap();
    let _ = std::fs::remove_file(&path);
    assert!(
        out.status.success(),
        "stderr: {}",
        String::from_utf8_lossy(&out.stderr)
    );
    let stdout = String::from_utf8_lossy(&out.stdout);
    assert!(stdout.contains("keep new"), "accepted text: {stdout}");
    assert!(
        !stdout.contains("<ins") && !stdout.contains("<del"),
        "tags leaked without the flag: {stdout}"
    );
}

#[test]
fn help_mentions_revisions_flag() {
    let out = Command::new(env!("CARGO_BIN_EXE_batdoc"))
        .arg("--help")
        .stdin(Stdio::null())
        .output()
        .unwrap();
    assert!(out.status.success());
    let stdout = String::from_utf8_lossy(&out.stdout);
    assert!(
        stdout.contains("--revisions"),
        "usage missing flag: {stdout}"
    );
}
