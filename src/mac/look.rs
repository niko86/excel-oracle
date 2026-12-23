//! What a look at the screen finds, and what a press is told. Nothing here
//! says what any of it means.

use crate::Application;

/// One of the application's windows, as a look found it.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub(super) struct Window {
    /// Its title, empty where it has none.
    pub(super) name: String,
    /// What kind of window the accessibility interface says it is:
    /// `AXDialog` for a dialog, `AXStandardWindow` for a document.
    pub(super) subrole: String,
    /// The value of each static text directly inside it, in order.
    pub(super) texts: Vec<String>,
    /// The name of each button directly inside it, in order.
    pub(super) buttons: Vec<String>,
}

impl Window {
    pub(super) fn is_dialog(&self) -> bool {
        self.subrole == "AXDialog"
    }

    /// Everything the window says, run together.
    pub(super) fn said(&self) -> String {
        self.texts.concat()
    }

    /// The words the application put in this dialog, for a verdict to carry:
    /// everything it says but the heading its every dialog has, or `None`
    /// where it says nothing else.
    pub(super) fn words(&self) -> Option<String> {
        let words: Vec<_> = self
            .texts
            .iter()
            .map(String::as_str)
            .filter(|text| !text.is_empty())
            .filter(|text| {
                ![Application::Excel, Application::Word]
                    .map(Application::process)
                    .contains(text)
            })
            .collect();
        (!words.is_empty()).then(|| words.join(" "))
    }

    pub(super) fn has(&self, button: &str) -> bool {
        self.buttons.iter().any(|name| name == button)
    }
}

/// One reading of the screen: every window the application is showing, front
/// first. None at all is an application showing nothing, or not running.
pub(super) type Look = Vec<Window>;

/// A button to press, and the dialog it is on.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Press {
    pub(super) button: &'static str,
    pub(super) dialog: Dialog,
}

/// How a dialog is known, both to a rule given a look and to the press that
/// follows. The screen may have changed since the look the rule went by, so
/// the dialog is found afresh by what it is known by, and never by where it
/// stood among the windows.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Dialog {
    /// The one whose words hold this.
    Saying(&'static str),
    /// The one with this title.
    Named(&'static str),
    /// The one with this button.
    Having(&'static str),
}

impl Dialog {
    /// Whether `window` is that dialog.
    pub(super) fn is(self, window: &Window) -> bool {
        window.is_dialog()
            && match self {
                Dialog::Saying(phrase) => holds(&window.said(), phrase),
                Dialog::Named(title) => window.name.eq_ignore_ascii_case(title),
                Dialog::Having(button) => window.has(button),
            }
    }
}

/// Whether `text` holds `phrase`, whatever the case of either, and never an
/// empty phrase. This is how AppleScript's `contains` reads, which is what
/// decided these questions until the rules moved here.
pub(super) fn holds(text: &str, phrase: &str) -> bool {
    !phrase.is_empty() && text.to_lowercase().contains(&phrase.to_lowercase())
}

/// A look in words, for a trace and for the reason a wait ran out: each
/// window's title and subrole, and whatever words and buttons it has.
pub(super) fn described(look: &[Window]) -> String {
    if look.is_empty() {
        return "no window at all".to_owned();
    }
    look.iter()
        .map(|window| {
            let mut said = format!("[{}] {}", window.name, window.subrole);
            for text in window.texts.iter().filter(|text| !text.is_empty()) {
                said.push_str(&format!(" {text:?}"));
            }
            let buttons: Vec<_> = window
                .buttons
                .iter()
                .filter(|button| !button.is_empty())
                .map(String::as_str)
                .collect();
            if !buttons.is_empty() {
                said.push_str(&format!(" {{{}}}", buttons.join(", ")));
            }
            said
        })
        .collect::<Vec<_>>()
        .join("; ")
}

/// Windows written down, for the tests of every file here.
#[cfg(test)]
pub(super) mod written {
    use super::Window;

    pub(in crate::mac) fn dialog(name: &str, texts: &[&str], buttons: &[&str]) -> Window {
        Window {
            name: name.to_owned(),
            subrole: "AXDialog".to_owned(),
            texts: texts.iter().map(|&t| t.to_owned()).collect(),
            buttons: buttons.iter().map(|&b| b.to_owned()).collect(),
        }
    }

    pub(in crate::mac) fn document(name: &str) -> Window {
        Window {
            name: name.to_owned(),
            subrole: "AXStandardWindow".to_owned(),
            ..Window::default()
        }
    }
}
