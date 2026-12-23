//! An Office application on this Mac, as the oracle uses it: looked at,
//! pressed, handed a package, told something, killed. Everything that reaches
//! out of this process to one is here, behind [`Office`], so that the order a
//! question does these things in can be held to without an Office.

use std::path::Path;
use std::process::Command;
use std::time::{Duration, Instant};

use super::look::{Dialog, Look, Press, Window};
use crate::Application;

impl Application {
    /// Its process name, which is what [`running`] and the kill match on, and
    /// the name LaunchServices, System Events and Apple Events know it by.
    pub(super) fn process(self) -> &'static str {
        match self {
            Application::Excel => "Microsoft Excel",
            Application::Word => "Microsoft Word",
        }
    }

    /// What its scripting dictionary calls an open package.
    pub(super) fn calls_a_package(self) -> &'static str {
        match self {
            Application::Excel => "workbook",
            Application::Word => "document",
        }
    }
}

/// An application a question can be put to: the one [`Installed`] on this
/// Mac, or in a test, one that was written down.
pub(super) trait Office {
    /// Which one it is.
    fn application(&self) -> Application;

    /// Every window it is showing: none where it is not running.
    fn look(&mut self) -> Result<Look, String>;

    /// Press the button, and say whether its dialog was there to press.
    fn press(&mut self, press: &Press) -> Result<bool, String>;

    /// Whether it is running, asked without launching it.
    fn running(&mut self) -> bool;

    /// Hand it the package, launching it if it is not up.
    fn launch(&mut self, package: &Path) -> Result<(), String>;

    /// Have it do what `body` says in its own scripting language, and give
    /// back what came of it. One that is not running is not told.
    fn tell(&mut self, body: &str) -> Result<String, String>;

    /// End it without asking.
    fn kill(&mut self);

    /// How long it has been since some fixed moment.
    fn clock(&self) -> Duration;

    /// Leave it alone for this long.
    fn pause(&mut self, wait: Duration);
}

/// The application as it is installed on this Mac.
pub(super) struct Installed {
    application: Application,
    since: Instant,
}

impl Installed {
    pub(super) fn of(application: Application) -> Self {
        Installed {
            application,
            since: Instant::now(),
        }
    }
}

impl Office for Installed {
    fn application(&self) -> Application {
        self.application
    }

    fn look(&mut self) -> Result<Look, String> {
        run(&looking(self.application)).map(|said| seen(&said))
    }

    fn press(&mut self, press: &Press) -> Result<bool, String> {
        run(&pressing(self.application, press)).map(|said| said.trim() == "pressed")
    }

    fn running(&mut self) -> bool {
        running(self.application)
    }

    fn launch(&mut self, package: &Path) -> Result<(), String> {
        launched(self.application, package)
    }

    fn tell(&mut self, body: &str) -> Result<String, String> {
        told(self.application, body)
    }

    fn kill(&mut self) {
        let _ = Command::new("/usr/bin/pkill")
            .args(["-9", "-x", self.application.process()])
            .status();
    }

    fn clock(&self) -> Duration {
        self.since.elapsed()
    }

    fn pause(&mut self, wait: Duration) {
        std::thread::sleep(wait);
    }
}

/// The one script that reads the screen. It decides nothing: every window of
/// the application's, with its title, its subrole, its static texts and its buttons.
///
/// A window ends with the record separator and its fields are parted by the
/// unit separator, two control characters no title or dialog holds, so a
/// dialog that says something over several lines, or in brackets, is still
/// read whole. A text is marked `T` and a button `B`. What has no name or
/// value, a title bar's buttons for one, is read as empty.
///
/// The texts of a window are asked for in one question and its buttons in
/// another, because every question is an Apple Event and a look that asked
/// about each in turn took half a second of a real Excel; this one takes
/// three tenths.
fn looking(application: Application) -> String {
    let process = application.process();
    format!(
        r#"
on run
	set US to character id 31
	set RS to character id 30
	set seen to ""
	tell application "System Events"
		if not (exists process "{process}") then return ""
		tell process "{process}"
			repeat with w in windows
				set winName to name of w
				if winName is missing value then set winName to ""
				set seen to seen & winName & US & ((value of attribute "AXSubrole" of w) as text)
				repeat with t in (get value of static texts of w)
					set said to contents of t
					if said is missing value then set said to ""
					set seen to seen & US & "T" & (said as text)
				end repeat
				repeat with b in (get name of buttons of w)
					set said to contents of b
					if said is missing value then set said to ""
					set seen to seen & US & "B" & (said as text)
				end repeat
				set seen to seen & RS
			end repeat
		end tell
	end tell
	return seen
end run
"#
    )
}

/// What [`looking`]'s script printed, read back into a look.
fn seen(said: &str) -> Look {
    said.strip_suffix('\n')
        .unwrap_or(said)
        .split('\u{1e}')
        .filter(|window| !window.is_empty())
        .map(|window| {
            let mut fields = window.split('\u{1f}');
            let mut read = Window {
                name: fields.next().unwrap_or_default().to_owned(),
                subrole: fields.next().unwrap_or_default().to_owned(),
                ..Window::default()
            };
            for field in fields {
                if let Some(text) = field.strip_prefix('T') {
                    read.texts.push(text.to_owned());
                } else if let Some(button) = field.strip_prefix('B') {
                    read.buttons.push(button.to_owned());
                }
            }
            read
        })
        .collect()
}

/// The script that presses a button: on the first dialog that has it and is
/// the one the rule meant, found afresh. It says `pressed`, or `not there`
/// when no such dialog is showing any more.
fn pressing(application: Application, press: &Press) -> String {
    let process = application.process();
    let button = press.button;
    let (reading, is_the_one) = match press.dialog {
        Dialog::Saying(phrase) => (
            "set said to \"\"\n\
             repeat with t in static texts of w\n\
             try\n\
             set said to said & ((value of t) as text)\n\
             end try\n\
             end repeat",
            format!("said contains \"{phrase}\""),
        ),
        Dialog::Named(name) => ("", format!("(name of w) is \"{name}\"")),
        Dialog::Having(button) => ("", format!("exists button \"{button}\" of w")),
    };
    format!(
        r#"
on run
	tell application "System Events"
		if not (exists process "{process}") then return "not there"
		tell process "{process}"
			repeat with w in windows
				if ((value of attribute "AXSubrole" of w) as text) is "AXDialog" then
					if exists button "{button}" of w then
						{reading}
						if {is_the_one} then
							click button "{button}" of w
							return "pressed"
						end if
					end if
				end if
			end repeat
		end tell
	end tell
	return "not there"
end run
"#
    )
}

/// Whether System Events will say what is on the screen, and why not when it
/// will not.
///
/// The verdict is read off the screen, so the backend needs Accessibility
/// permission for whatever runs the tests. Without it System Events does not
/// refuse the question so much as answer nothing to it: no windows, for any
/// application, with no error — so Excel opens the package, draws its window,
/// and the watcher sits there for ninety seconds seeing nothing and calls it a
/// timeout. Every package then looks broken, and nothing says the permission
/// is what is missing.
///
/// Asked in the form that errors rather than the form that quietly answers
/// none, it says so, and the run says so in one second instead of ninety.
/// Only that refusal is read as one: any other trouble with System Events is
/// left to the watcher, which has a better view of it.
///
/// Asked, too, in the shape the watcher uses: one named process, its windows.
/// The first version of this asked about the windows of *every* visible
/// process, and on 2026-09-14 that shape was refused on a machine where every
/// shape the suite actually uses was allowed — one process in the enumeration
/// refusing is enough to fail the whole question. A probe that is stricter
/// than what it stands in for does not report a blocked suite, it blocks one.
pub(super) fn reads_the_screen() -> Option<String> {
    let asked = run(r#"tell application "System Events"
	if not (exists process "Finder") then return "no Finder to ask about"
	return (count of windows of process "Finder") as text
end tell"#);
    let Err(why) = asked else { return None };
    (why.contains("assistive access") || why.contains("-25211")).then(|| {
        format!(
            "whatever runs the tests has no Accessibility permission, and the verdict \
             is read off the screen. Grant it in System Settings, Privacy & \
             Security, Accessibility: {why}"
        )
    })
}

/// Whether the application is running, asked of the process table rather than
/// of the application, because asking it would launch it.
///
/// By the process's name, `Microsoft Excel`, and never by its command line.
/// Matched by command line, any process that mentions Excel's path in its
/// arguments (a shell running a `grep` for it, say) reads as Excel, and then
/// [`told`] asks a question that launches the wedged Excel this file is built
/// to avoid. That happened twice on 2026-12-11.
fn running(application: Application) -> bool {
    Command::new("/usr/bin/pgrep")
        .args(["-x", application.process()])
        .output()
        .map(|out| out.status.success())
        .unwrap_or(false)
}

/// Hand the package to the application through LaunchServices, which grants
/// its sandbox the file and launches it if it is not already up.
fn launched(application: Application, package: &Path) -> Result<(), String> {
    let out = Command::new("/usr/bin/open")
        // Behind whatever is in front, so a run of any length can be left
        // alone. The window is still drawn and still read: what `-g` withholds
        // is activation, not the screen. Nothing here may type, then — see the
        // watcher — because a keystroke goes to the front application, which
        // during a backgrounded run is somebody's work.
        .arg("-g")
        .arg("-a")
        .arg(application.process())
        .arg(package)
        .output()
        .map_err(|err| format!("could not run /usr/bin/open: {err}"))?;
    if out.status.success() {
        return Ok(());
    }
    Err(format!(
        "/usr/bin/open refused the package: {}",
        String::from_utf8_lossy(&out.stderr).trim()
    ))
}

/// Ask the application something, with a timeout, so that a modal dialog
/// nobody noticed stalls one call rather than the suite.
///
/// One that is not running is not asked. Addressing an application that is
/// not up launches it, and an Excel an Apple Event launched is the wedged one
/// this file opens by describing: the guard is what keeps the oracle from
/// creating the state it has to recover from.
fn told(application: Application, body: &str) -> Result<String, String> {
    if !running(application) {
        return Err(format!("{} is not running", application.name()));
    }
    let process = application.process();
    run(&format!(
        "with timeout of 30 seconds\ntell application \"{process}\"\n{body}\nend tell\nend timeout\n"
    ))
}

/// Run an AppleScript and give back what it printed.
fn run(script: &str) -> Result<String, String> {
    let out = Command::new("/usr/bin/osascript")
        .arg("-")
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .spawn()
        .and_then(|mut child| {
            use std::io::Write;
            child
                .stdin
                .take()
                .expect("a piped stdin is there to be taken")
                .write_all(script.as_bytes())?;
            child.wait_with_output()
        })
        .map_err(|err| format!("could not run osascript: {err}"))?;
    if out.status.success() {
        return Ok(String::from_utf8_lossy(&out.stdout).into_owned());
    }
    Err(String::from_utf8_lossy(&out.stderr).trim().to_owned())
}

#[cfg(test)]
mod tests {
    use super::super::look::written::{dialog, document};
    use super::*;

    /// What the look script prints is every window, its title, its subrole,
    /// and its texts and buttons in the order they were found; a text may
    /// hold a line break or a bracket and is kept whole.
    #[test]
    fn what_the_look_script_prints_is_read_window_by_window() {
        let said = "\u{1f}AXDialog\u{1f}Tfirst\nsecond [x]\u{1f}BDisable Macros\u{1f}BEnable Macros\u{1e}\
                    returns-old\u{1f}AXStandardWindow\u{1f}B\u{1e}\n";
        assert_eq!(
            seen(said),
            vec![
                dialog(
                    "",
                    &["first\nsecond [x]"],
                    &["Disable Macros", "Enable Macros"]
                ),
                Window {
                    buttons: vec![String::new()],
                    ..document("returns-old")
                },
            ]
        );
        assert_eq!(seen("\n"), Look::new(), "no Excel, or one showing nothing");
    }

    /// The press finds its dialog afresh, by the words, the title or the button the rule
    /// went by, and says when it is not there.
    #[test]
    fn a_press_names_its_dialog_by_what_the_rule_went_by() {
        let by_words = pressing(
            Application::Excel,
            &Press {
                button: "No",
                dialog: Dialog::Saying("We found a problem with some content"),
            },
        );
        assert!(by_words.contains("click button \"No\" of w"));
        assert!(by_words.contains("said contains \"We found a problem with some content\""));
        let by_title = pressing(
            Application::Excel,
            &Press {
                button: "Cancel",
                dialog: Dialog::Named("Open"),
            },
        );
        assert!(by_title.contains("(name of w) is \"Open\""));
        let by_button = pressing(
            Application::Excel,
            &Press {
                button: "Disable Macros",
                dialog: Dialog::Having("Enable Macros"),
            },
        );
        assert!(by_button.contains("if exists button \"Enable Macros\" of w then"));
        assert!(by_button.contains("click button \"Disable Macros\" of w"));
        assert!(by_button.contains("return \"not there\""));
    }

    /// Whether Excel is running is a question about a process called
    /// `Microsoft Excel`, not about any command line that mentions it. A
    /// command line that did mention it once made the oracle think Excel was
    /// up, ask it something, and so launch the wedged, windowless Excel
    /// ADR-0001 describes. A decoy that names Excel in its arguments must not
    /// count. Skipped while a real Excel is up, which would answer yes for
    /// the right reason.
    #[cfg(target_os = "macos")]
    #[test]
    fn a_command_line_that_mentions_excel_is_not_excel() {
        let real = std::process::Command::new("/usr/bin/pgrep")
            .args(["-x", "Microsoft Excel"])
            .output()
            .is_ok_and(|out| out.status.success());
        if real {
            eprintln!("skipping: a real Excel is running");
            return;
        }
        let mut decoy = std::process::Command::new("/bin/sh")
            .args([
                "-c",
                "sleep 30; true",
                "/Applications/Microsoft Excel.app/Contents/MacOS/Microsoft Excel",
            ])
            .spawn()
            .expect("a decoy process");
        std::thread::sleep(std::time::Duration::from_millis(200));
        let seen = running(Application::Excel);
        let _ = decoy.kill();
        let _ = decoy.wait();
        assert!(
            !seen,
            "a process that only names Excel in its arguments is not Excel"
        );
    }
}
