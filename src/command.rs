//! What the command `office-oracle` is asked, and what it answers.
//!
//! It takes one question, `opened`, and one package, and prints one line on
//! stdout and exits to match:
//!
//! | Verdict | Line | Exit |
//! |---|---|---|
//! | Clean | `clean` | 0 |
//! | Repair | `repair` or `repair: <the words>` | 1 |
//! | Unavailable | `unavailable: <why>` | 2 |
//!
//! A command it cannot act on prints a sentence on stderr, nothing on stdout,
//! and exits [`MISUSED`].

use std::ffi::OsString;
use std::path::Path;

use office_oracle::{Application, Verdict};

/// The exit code of a command that cannot be acted on. It is not 2, because
/// many argument parsers exit 2 on bad usage, and a caller would read that as
/// `unavailable` and skip.
pub const MISUSED: u8 = 64;

/// The line a verdict is printed as, and the exit code that goes with it.
#[derive(Debug, PartialEq, Eq)]
pub struct Said {
    pub line: String,
    pub exit: u8,
}

/// Answer the command given as `args`, without the program's own name, by
/// having `ask` ask about the package. An `Err` is a command that cannot be
/// acted on, and says why; nothing is asked then.
pub fn answered(args: &[OsString], ask: impl FnOnce(&Path) -> Verdict) -> Result<Said, String> {
    const USAGE: &str = "office-oracle opened <package>";
    let (question, packages) = args
        .split_first()
        .ok_or_else(|| format!("office-oracle was asked nothing; ask it: {USAGE}"))?;
    if question != "opened" {
        return Err(format!(
            "office-oracle does not know the question '{}'; ask it: {USAGE}",
            question.to_string_lossy()
        ));
    }
    let [package] = packages else {
        return Err(format!(
            "office-oracle opened takes one package and was given {}; ask it: {USAGE}",
            packages.len()
        ));
    };
    let package = Path::new(package);
    Application::of(package)?;
    if !package.is_file() {
        return Err(format!("there is no package at {}", package.display()));
    }
    Ok(said(ask(package)))
}

/// `verdict` as its line and exit code. What the application showed may run
/// over several lines, and is put on the one a caller reads.
fn said(verdict: Verdict) -> Said {
    let (line, exit) = match verdict {
        Verdict::Clean => ("clean".to_owned(), 0),
        Verdict::Repair(None) => ("repair".to_owned(), 1),
        Verdict::Repair(Some(words)) => (format!("repair: {words}"), 1),
        Verdict::Unavailable(why) => (format!("unavailable: {why}"), 2),
    };
    Said {
        line: line.split_whitespace().collect::<Vec<_>>().join(" "),
        exit,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// This crate's Word control: a package that is there to be asked about.
    const THERE: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/control/control.docx");

    fn said(verdict: Verdict) -> Result<Said, String> {
        answered(&["opened".into(), THERE.into()], |package| {
            assert_eq!(package, Path::new(THERE));
            verdict
        })
    }

    fn line(line: &str, exit: u8) -> Result<Said, String> {
        Ok(Said {
            line: line.to_owned(),
            exit,
        })
    }

    #[test]
    fn a_clean_open_is_clean_and_exits_0() {
        assert_eq!(said(Verdict::Clean), line("clean", 0));
    }

    /// The words may run over several lines, as Word's do, and are printed on
    /// one, because a caller reads one.
    #[test]
    fn a_repair_is_printed_with_its_words_on_one_line_and_exits_1() {
        assert_eq!(said(Verdict::Repair(None)), line("repair", 1));
        assert_eq!(
            said(Verdict::Repair(Some(
                "Word experienced an error trying to open the file.\nTry these suggestions."
                    .to_owned()
            ))),
            line(
                "repair: Word experienced an error trying to open the file. Try these suggestions.",
                1
            )
        );
    }

    #[test]
    fn no_answer_is_printed_with_why_on_one_line_and_exits_2() {
        assert_eq!(
            said(Verdict::Unavailable("Word is\r\nnot installed".to_owned())),
            line("unavailable: Word is not installed", 2)
        );
    }
}
