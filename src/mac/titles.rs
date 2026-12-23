//! What Excel and Word call a package, in a window's title and when asked,
//! held to the name it has on disk. Every rule about a package's name is
//! here.

use std::path::Path;

use super::look::Window;

/// What parts a package's name in a title from what the application says of
/// it: `  -  Repaired`, `  -  Read-Only`.
const PARTED: &str = "  -  ";

/// `name` as Excel and Word may each show it, for one to be held to another:
/// Excel shows round brackets for square ones and Word keeps them, and the
/// case of a name on a Mac says nothing.
fn plain(name: &str) -> String {
    name.replace('[', "(").replace(']', ")").to_lowercase()
}

/// What the application says of the package `name` in a window titled
/// `title`, in lower case and empty where it says nothing. `None` is a window
/// that is not the package's.
///
/// The title is the name, and then nothing or what follows [`PARTED`]. The
/// extension may be there or not. Excel for Mac was seen on 2026-12-23 to
/// title one package `control`, a read-only one `locked.xlsx  -  Read-Only`,
/// one it had repaired `needs-repair.xlsm  -  Repaired`, and the two windows
/// of another `two  -  1` and `two  -  2`. Word leaves the extension out
/// (#25).
///
/// Excel will not show a square bracket in a title, because a bracket is how
/// a reference names a workbook: `X [v1].xlsm` is titled `X (v1)`. Templates
/// are often versioned this way, which is how this was found: Excel opened
/// the package, drew its window, and the watcher looked straight past it for
/// ninety seconds.
pub(super) fn said_of(title: &str, name: &str) -> Option<String> {
    let (title, name) = (plain(title), plain(name));
    let stem = name.rsplit_once('.').map_or(&*name, |(stem, _)| stem);
    [&*name, stem]
        .into_iter()
        .filter(|called| !called.is_empty())
        .find_map(|called| match title.strip_prefix(called)? {
            "" => Some(String::new()),
            after => after.strip_prefix(PARTED).map(str::to_owned),
        })
}

/// The name of the package at `path`, as the file is called.
pub(super) fn file_name(path: &Path) -> String {
    path.file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .unwrap_or_default()
}

/// Whether an open package the application calls `open` is one of those it
/// was `handed`.
pub(super) fn is_ours(open: &str, handed: &[&Path]) -> bool {
    handed
        .iter()
        .any(|path| plain(open) == plain(&file_name(path)))
}

/// What is open that the oracle did not hand over, by name: a package the
/// application says is `open`, or a window in `look` titled for none of those
/// it was `handed`. Someone opened it while a question was being asked, and it
/// is theirs. A dialog is nobody's, and is answered rather than kept.
pub(super) fn theirs(look: &[Window], open: &[String], handed: &[&Path]) -> Option<String> {
    let window = |window: &&Window| {
        window.subrole == "AXStandardWindow"
            && !handed
                .iter()
                .any(|path| said_of(&window.name, &file_name(path)).is_some())
    };
    open.iter()
        .find(|name| !is_ours(name, handed))
        .or_else(|| look.iter().find(window).map(|window| &window.name))
        .map(|name| match name.as_str() {
            "" => "a window with no title".to_owned(),
            name => format!("'{name}'"),
        })
}

#[cfg(test)]
mod tests {
    use super::super::look::written::{dialog, document};
    use super::*;

    /// The titles Excel for Mac was seen to give on 2026-12-23, and what each
    /// says of the package: its name with the extension or without, and
    /// nothing or a remark after it.
    #[test]
    fn a_title_is_the_packages_name_and_what_is_said_of_it() {
        for (title, name, said) in [
            ("control", "control.xlsx", ""),
            ("locked.xlsx  -  Read-Only", "locked.xlsx", "read-only"),
            (
                "needs-repair.xlsm  -  Repaired",
                "needs-repair.xlsm",
                "repaired",
            ),
            ("two  -  2", "two.xlsx", "2"),
            ("Report (v12)", "Report [v12].xlsm", ""),
            ("bare", "bare", ""),
        ] {
            assert_eq!(said_of(title, name).as_deref(), Some(said), "{title}");
        }
    }

    /// A name that only begins, ends or holds another is another package's,
    /// and no title is that of a package with no name.
    #[test]
    fn a_title_that_only_holds_the_name_is_another_packages() {
        for (title, name) in [
            ("a more", "a.xlsx"),
            ("data", "a.xlsx"),
            ("a.xlsm  -  Repaired", "a.xlsx"),
            ("Book1", ""),
            ("", "a.xlsx"),
        ] {
            assert_eq!(said_of(title, name), None, "{title} is not {name}");
        }
    }

    /// What the oracle was handed is told from what somebody opened since, by
    /// the names Excel and Word were seen to give them: Excel calls
    /// `Probe [v1].xlsx` `Probe (v1).xlsx`. A dialog is nobody's.
    #[test]
    fn what_somebody_else_opened_is_told_from_what_was_handed_over() {
        let handed = [Path::new("/a/Probe [v1].xlsx"), Path::new("/b/raises.xlsm")];
        let open = |names: &[&str]| {
            names
                .iter()
                .map(|&name| name.to_owned())
                .collect::<Vec<_>>()
        };
        let ours = [
            document("Probe (v1)"),
            document("raises.xlsm  -  Repaired"),
            dialog("", &["Microsoft Excel"], &["OK"]),
        ];

        assert_eq!(
            theirs(&ours, &open(&["Probe (v1).xlsx", "raises.xlsm"]), &handed),
            None
        );
        assert_eq!(
            theirs(&ours, &open(&["Probe (v1).xlsx", "by.xlsx"]), &handed),
            Some("'by.xlsx'".to_owned())
        );
        assert_eq!(
            theirs(&[document("raises more")], &[], &handed),
            Some("'raises more'".to_owned()),
            "a name that only begins the same is another's"
        );
        assert_eq!(
            theirs(&[document("")], &[], &handed),
            Some("a window with no title".to_owned())
        );
        assert_eq!(theirs(&[], &[], &[]), None);
    }
}
