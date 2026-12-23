//! The dialogs Excel and Word are known to put up on a Mac: how each is
//! known, and the answer to it that changes nothing.
//!
//! Every dialog has one entry in [`KNOWN`] and is described nowhere else. A
//! rule for a stage of a question says what a dialog means there, and names
//! its button only where the stage needs another than the safe one. While
//! each rule held dialogs of its own, the prompt about links was taught to
//! one of them, and the others left it standing over the workbook: `ran`
//! answered no package that had links, and Excel would not quit from under it.

use super::look::{Dialog, Press, Window};
use crate::WILL_NOT_LOAD_SAYS;

/// Which dialog it is.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Kind {
    /// Excel offers to repair the workbook: *We found a problem with some
    /// content in 'NAME'. Do you want us to try to recover as much as we
    /// can?*
    RepairOffer,
    /// The sandbox's own file-open panel: Excel was never granted the file.
    FileOpen,
    /// Word offers to recover the package: *Word found unreadable content in
    /// NAME. Do you want to recover the contents of this document? If you
    /// trust the source of this document, click Yes.*
    Unreadable,
    /// Word could not open the package at all, and says so before some
    /// suggestions and the package's name. Word will not quit while it is up:
    /// told to, it answered *User cancelled. (-128)* on Word for Mac 16.118
    /// on 2026-12-22.
    WouldNotOpen,
    /// Excel asks whether to run the workbook's macros. The dialog has no
    /// title, and its button says more exactly what it is than its words do.
    Macros,
    /// Visual Basic cannot load a module: *An error occurred while loading
    /// 'Module1'. Do you want to continue loading the project?*
    WillNotLoad,
    /// The workbook refers to another: *This workbook contains links to one
    /// or more external sources that could be unsafe.* The other button is
    /// *Update*, which fetches.
    Links,
}

/// A dialog the oracle knows.
#[derive(Debug)]
pub(super) struct Known {
    pub(super) kind: Kind,
    /// What it is known by.
    by: Dialog,
    /// The button that recovers, runs and fetches nothing.
    pub(super) safely: &'static str,
    /// Whether it comes up over a workbook Excel opened clean, and so says
    /// nothing of the verdict and has only to be got out of the way. While
    /// one is up Excel answers no Apple Event about a range: error -1700,
    /// *Can't make ... into type Unicode text*, on Excel for Mac 16.118 on
    /// 2026-12-19, with links (niko86/xlsplice#142) and with macros
    /// (niko86/xlsplice#140).
    pub(super) over_a_clean_open: bool,
}

const KNOWN: [Known; 7] = [
    Known {
        kind: Kind::RepairOffer,
        by: Dialog::Saying("We found a problem with some content"),
        safely: "No",
        over_a_clean_open: false,
    },
    Known {
        kind: Kind::FileOpen,
        by: Dialog::Named("Open"),
        safely: "Cancel",
        over_a_clean_open: false,
    },
    Known {
        kind: Kind::Unreadable,
        by: Dialog::Saying("Word found unreadable content in"),
        safely: "No",
        over_a_clean_open: false,
    },
    Known {
        kind: Kind::WouldNotOpen,
        by: Dialog::Saying("Word experienced an error trying to open the file"),
        safely: "OK",
        over_a_clean_open: false,
    },
    Known {
        kind: Kind::Macros,
        by: Dialog::Having("Enable Macros"),
        safely: "Disable Macros",
        over_a_clean_open: true,
    },
    Known {
        kind: Kind::WillNotLoad,
        by: Dialog::Saying(WILL_NOT_LOAD_SAYS),
        safely: "No",
        over_a_clean_open: false,
    },
    Known {
        kind: Kind::Links,
        by: Dialog::Having("Don't Update"),
        safely: "Don't Update",
        over_a_clean_open: true,
    },
];

impl Known {
    /// The known dialog that `window` is, if it is one.
    pub(super) fn of(window: &Window) -> Option<&'static Known> {
        KNOWN.iter().find(|known| known.by.is(window))
    }

    /// Answer it safely.
    pub(super) fn safe_answer(&self) -> Press {
        self.answered(self.safely)
    }

    /// Answer it with `button`, for a stage that needs another than the safe
    /// one.
    pub(super) fn answered(&self, button: &'static str) -> Press {
        Press {
            button,
            dialog: self.by,
        }
    }
}
