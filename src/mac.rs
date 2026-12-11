//! The Mac backend: Excel handed the package through LaunchServices, and the
//! verdict read off the screen through System Events.
//!
//! ## Why Excel is driven the way it is
//!
//! Excel is sandboxed, so it may only read a file it has been handed access
//! to. Told to `open` a path over an Apple Event it puts up the sandbox's own
//! file-open panel and waits for a human, which arrives here as a timeout with
//! nothing said. Handed the file through LaunchServices, the way a double
//! click does it, it is granted the file and opens it. So the package is
//! always opened with `/usr/bin/open -a`, and Apple Events are only ever used
//! to ask questions afterwards.
//!
//! Excel is also never launched by an Apple Event, and never opened into at no
//! windows. An Excel that an Apple Event started comes up with no window, and
//! an Excel showing no window wedges when a document is opened into it: it
//! goes on answering questions cheerfully and silently does nothing it is
//! told, and only a kill gets it back. So every run starts from an Excel that
//! is not running, the package itself is the launch — which also avoids the
//! empty `Book1` a document-less launch creates — and Excel is quit afterwards
//! rather than left sitting at no windows.
//!
//! The repair prompt is a modal dialog rather than anything Excel's scripting
//! interface reports, so System Events reads it and answers it. The verdict is
//! also legible after the fact in the document window's title, which Excel
//! suffixes with `Repaired`, and both are believed.
//!
//! ADR-0001 records how each of these was found.

use std::path::Path;
use std::process::Command;

use crate::{
    Protection, Ran, Verdict, Where, answered_clean, protections, ran_from, read, tracing,
};

/// How long to wait for Excel to open the package. Generous, because a cold
/// Excel took some twenty seconds to draw its first window on the Mac this
/// was proved on, and a laden one takes longer.
const WAIT: u32 = 90;

/// Excel's process name, which is what [`running`] and the kill match on.
const EXCEL: &str = "Microsoft Excel";

/// How long to leave between an Excel going and the next one being asked for.
const SETTLE: std::time::Duration = std::time::Duration::from_millis(2000);

pub(crate) fn opened_by(at: &Where, package: &Path) -> Verdict {
    match open_then(at, package, || Ok(())) {
        Ok(()) => Verdict::Clean,
        Err(verdict) => verdict,
    }
}

/// Have Excel open `package`, and while it holds the workbook open clean,
/// `ask` it something. Excel is put away afterwards whatever happened.
///
/// Anything short of a clean open is the verdict it was: a repair, or no
/// answer and why. A question Excel would not answer once the workbook was
/// open is no answer either, and says so.
fn open_then<T>(
    at: &Where,
    package: &Path,
    ask: impl FnOnce() -> Result<T, String>,
) -> Result<T, Verdict> {
    let excel = Path::new(at.as_str());
    if !excel.exists() {
        return Err(Verdict::Unavailable(format!(
            "Excel is not installed: no {}",
            excel.display()
        )));
    }
    if let Some(refusal) = reads_the_screen() {
        return Err(Verdict::Unavailable(refusal));
    }
    if let Some(refusal) = readied() {
        return Err(Verdict::Unavailable(refusal));
    }
    launched(package).map_err(Verdict::Unavailable)?;
    let outcome = answered_clean(watched(package), ask);
    tidied();
    outcome
}

/// [`protection`](crate::protection), on the Mac: the workbook opened as
/// [`opened`](crate::opened) opens it, and the ranges asked about over an
/// Apple Event while it is open. Asking is all an Apple Event is used for
/// here, as everywhere in this file.
pub(crate) fn protection_by(
    at: &Where,
    package: &Path,
    cells: &[&str],
) -> Result<Vec<Protection>, Verdict> {
    let asking: String = cells
        .iter()
        .map(|cell| {
            format!(
                "set r to range \"{cell}\" of worksheet 1 of active workbook\n\
                 set said to said & \"{cell} \" & ((locked of r) as text) & \" \" & \
                 ((formula hidden of r) as text) & linefeed\n"
            )
        })
        .collect();
    open_then(at, package, || {
        let said = tell(&format!("set said to \"\"\n{asking}return said"))?;
        protections(&said, cells)
    })
}

/// [`ran`](crate::ran), on the Mac: the workbook opened as
/// [`opened`](crate::opened) opens it, its macros enabled, and `function` run
/// by a formula in a cell of a sheet added for the purpose.
///
/// Excel asks whether to enable macros the moment a package that has them
/// opens: an untitled dialog, *Disable Macros* or *Enable Macros*, over the
/// document window. The watcher reads the document window behind it as a
/// clean open, so the dialog is still up when this begins, and *Enable
/// Macros* is pressed through the accessibility interface, the way the
/// repair prompt is answered. No dialog at all is not a failure: an Excel set
/// to enable macros without asking shows none, and an Excel set never to run
/// them shows none either, and then the formula says `#NAME?`.
///
/// The function runs in a formula rather than through `run VB macro`. That
/// command does return a function's value, but an error raised inside the
/// function stops it behind VBA's own error window, and pressing *End* there
/// crashed Excel on the Mac it was tried on (niko86/vbasplice#34). A formula
/// that fails just shows an error value in its cell. The sheet is added so
/// that nothing of the package's own is written over, and the workbook is
/// closed without saving, as always.
///
/// Excel's `value` of a cell holding an error is `missing value`, and of a
/// cell holding text is that text, so which of the two came back is read from
/// `value` and never from what the cell shows: a function returning the text
/// `#VALUE!` is a value.
pub(crate) fn ran_by(at: &Where, package: &Path, function: &str) -> Result<Ran, Verdict> {
    open_then(at, package, || {
        let enabled = run(ENABLE)?;
        // The project loads once the dialog goes, and a formula asked for in
        // that moment can find no function yet. Waiting is also when a
        // project that will not load says so.
        let loaded = run(LOADED)?;
        if let Some(why) = loaded.trim().strip_prefix("failed ") {
            if tracing() {
                eprintln!(
                    "oracle: macros {}; the project did not load: {why}",
                    enabled.trim()
                );
            }
            return Ok(Ran::Failed(load_failure(why)));
        }
        let said = tell(&format!(
            "set s to make new worksheet at end of active workbook\n\
             set r to range \"A1\" of s\n\
             set formula of r to \"={function}()\"\n\
             calculate\n\
             set v to value of r\n\
             if v is missing value then return \"failed \" & (string value of r)\n\
             return \"returned \" & (v as text)"
        ))?;
        if tracing() {
            eprintln!(
                "oracle: macros {}; {function} said {said:?}",
                enabled.trim()
            );
        }
        ran_from(said.trim_end_matches(['\r', '\n']))
    })
}

/// What Visual Basic said about a project it could not load, without the
/// question it asked: "An error occurred while loading 'Module1'." and not
/// "Do you want to continue loading the project?", which was answered `No`.
fn load_failure(said: &str) -> String {
    match said.split_once(" Do you want") {
        Some((before, after)) => {
            let repaired = after.split_once("; ").map_or("", |(_, rest)| rest);
            match repaired {
                "" => before.to_owned(),
                _ => format!("{before} {repaired}"),
            }
        }
        None => said.to_owned(),
    }
}

/// Wait for the project to load, and say so, or say why it did not.
///
/// A module Visual Basic cannot load stops the load behind a dialog of its
/// own once macros are enabled: *An error occurred while loading 'Module1'.
/// Do you want to continue loading the project?* While it is up Excel answers
/// no Apple Event, so it is read and answered `No` here, before anything is
/// asked of the workbook. Excel then offers to repair the workbook, and that
/// is answered `No` too, as the watcher answers it, and said. Seen on Excel
/// for Mac 16.115.3 with a module stored as one raw chunk
/// (niko86/vbasplice#36); a finding about the package, so it is
/// [`Ran::Failed`] with Visual Basic's words, decided on 2026-12-11.
///
/// No such dialog within a few seconds is a project that loaded, and the
/// wait is what gives it time to.
const LOADED: &str = r#"
on run
	repeat 16 times
		delay 0.25
		tell application "System Events"
			if exists process "Microsoft Excel" then
				tell process "Microsoft Excel"
					repeat with w in windows
						if ((value of attribute "AXSubrole" of w) as text) is "AXDialog" then
							set said to ""
							repeat with t in static texts of w
								set v to (value of t) as text
								if v is not "" and v is not "Microsoft Visual Basic" then set said to said & v
							end repeat
							if said contains "error occurred while loading" then
								click button "No" of w
								repeat 20 times
									delay 0.25
									repeat with r in windows
										if ((value of attribute "AXSubrole" of r) as text) is "AXDialog" then
											set offered to ""
											repeat with t in static texts of r
												set offered to offered & ((value of t) as text)
											end repeat
											if offered contains "We found a problem with some content" then
												click button "No" of r
												return "failed " & said & "; Excel then offered to repair the workbook."
											end if
										end if
									end repeat
								end repeat
								return "failed " & said
							end if
						end if
					end repeat
				end tell
			end if
		end tell
	end repeat
	return "loaded"
end run
"#;

/// Press *Enable Macros*, if Excel asks, within a few seconds of the
/// document window appearing.
const ENABLE: &str = r#"
on run
	repeat 20 times
		tell application "System Events"
			if exists process "Microsoft Excel" then
				tell process "Microsoft Excel"
					repeat with w in windows
						if ((value of attribute "AXSubrole" of w) as text) is "AXDialog" then
							if exists button "Enable Macros" of w then
								click button "Enable Macros" of w
								return "enabled"
							end if
						end if
					end repeat
				end tell
			end if
		end tell
		delay 0.25
	end repeat
	return "not asked about"
end run
"#;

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
fn reads_the_screen() -> Option<String> {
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

/// Get Excel into the state the oracle needs, or say why it cannot be had.
///
/// The state it needs is Excel not running, so that the package itself is
/// what launches it. That is the one route into Excel that works: told to
/// open a document while it is showing no window, Excel wedges — it stops
/// answering and no window ever appears — and only a kill gets it back.
///
/// So a running Excel is looked at rather than used. One with a workbook open,
/// or with any window at all, belongs to whoever is at the machine and the
/// oracle refuses rather than closing their work or taking their screen. One
/// showing nothing is nobody's, and is asked to quit, or killed if it is
/// already wedged and past asking.
fn readied() -> Option<String> {
    if !running() {
        return None;
    }
    let showing = windows().unwrap_or(1);
    match workbooks() {
        Ok(open) if open > 0 => Some(format!(
            "Excel already has {open} workbook(s) open, and the oracle will not close them"
        )),
        Ok(_) if showing > 0 => Some(format!(
            "Excel is open in front of someone, showing {showing} window(s), and the oracle \
             will not take the screen from them"
        )),
        Ok(_) => closed_down(None),
        Err(why) if showing == 0 => closed_down(Some(why)),
        Err(why) => Some(format!(
            "Excel is running and will not answer, and is showing {showing} window(s) that \
             someone may be in the middle of: {why}"
        )),
    }
}

/// Take an Excel that is showing nothing away, so that the launch which
/// follows starts a fresh one. `wedged` carries why it stopped answering,
/// when it had stopped: one past asking is killed rather than asked.
///
/// Nothing is lost either way. An Excel with unsaved work has a window
/// holding it, and this only ever runs against one with no window at all.
fn closed_down(wedged: Option<String>) -> Option<String> {
    if wedged.is_none() {
        let _ = tell("quit saving no");
        if gone() {
            return None;
        }
    }
    let _ = Command::new("/usr/bin/pkill")
        .args(["-9", "-x", EXCEL])
        .status();
    if gone() {
        return None;
    }
    Some(match wedged {
        Some(why) => format!("Excel is wedged and would not be killed: {why}"),
        None => "Excel would neither quit nor be killed".to_owned(),
    })
}

/// Wait for Excel to leave the process table, and say whether it did.
///
/// A moment is left after it goes. Leaving the process table is not the same
/// as LaunchServices having finished with it, and an open asked for in that
/// gap is one Excel never acts on.
fn gone() -> bool {
    for _ in 0..60 {
        if !running() {
            std::thread::sleep(SETTLE);
            return true;
        }
        std::thread::sleep(std::time::Duration::from_millis(250));
    }
    false
}

/// How many workbooks Excel has open.
fn workbooks() -> Result<u32, String> {
    let said = tell("set n to (count of workbooks)\nreturn n as text")?;
    said.trim()
        .parse()
        .map_err(|_| format!("Excel gave no number of workbooks: {}", said.trim()))
}

/// How many windows Excel is showing, read through System Events because a
/// wedged Excel will not answer for itself. `None` when System Events cannot
/// say either, which is not the same as none.
fn windows() -> Option<u32> {
    let said = run(r#"tell application "System Events"
	if not (exists process "Microsoft Excel") then return "0"
	return (count of windows of process "Microsoft Excel") as text
end tell"#)
    .ok()?;
    said.trim().parse().ok()
}

/// Whether Excel is running, asked of the process table rather than of Excel,
/// because asking Excel would launch it.
///
/// By the process's name, `Microsoft Excel`, and never by its command line.
/// Matched by command line, any process that mentions Excel's path in its
/// arguments (a shell running a `grep` for it, say) reads as Excel, and then
/// [`tell`] asks a question that launches the wedged Excel this file is built
/// to avoid. That happened twice on 2026-12-11.
fn running() -> bool {
    Command::new("/usr/bin/pgrep")
        .args(["-x", EXCEL])
        .output()
        .map(|out| out.status.success())
        .unwrap_or(false)
}

/// Hand the package to Excel through LaunchServices, which grants Excel's
/// sandbox the file and launches Excel if it is not already up.
fn launched(package: &Path) -> Result<(), String> {
    let out = Command::new("/usr/bin/open")
        // Behind whatever is in front, so a run of any length can be left
        // alone. The window is still drawn and still read: what `-g` withholds
        // is activation, not the screen. Nothing here may type, then — see the
        // watcher — because a keystroke goes to the front application, which
        // during a backgrounded run is somebody's work.
        .arg("-g")
        .arg("-a")
        .arg("Microsoft Excel")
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

/// Watch Excel until it says something: a repair prompt, a window, or nothing
/// at all for long enough that there is no answer to be had.
fn watched(package: &Path) -> Verdict {
    let name = package
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .unwrap_or_default();
    let outcome = run(&watcher(&name));
    if tracing() {
        eprintln!("oracle: watcher for {name} said {outcome:?}");
    }
    match outcome {
        Err(why) => Verdict::Unavailable(why),
        Ok(said) => read(said.trim()),
    }
}

/// Put Excel away, whatever happened. A dialog is answered before the
/// workbooks are closed, because a modal one stops Excel acting on anything it
/// is told, and Excel is then quit rather than left sitting at no windows,
/// which is the state the next run must not open into.
fn tidied() {
    if !running() {
        return;
    }
    let _ = run(DISMISS);
    let _ = tell("close every workbook saving no");
    closed_down(None);
}

/// The script that watches Excel open the package.
///
/// It polls twice a second rather than waiting on the open, because the answer
/// may arrive as a modal dialog, which is not something the open would return.
/// Three things end the wait: the repair prompt, which is answered `No` so
/// that Excel recovers nothing and leaves nothing behind; the sandbox's own
/// file-open panel, which means Excel was never granted the file and there is
/// no verdict to be had; and the document window, whose title Excel suffixes
/// with `Repaired` when it opened a recovered copy.
fn watcher(name: &str) -> String {
    let stem = name.rsplit_once('.').map_or(name, |(stem, _)| stem);
    // Excel will not show a square bracket in a window title, because a
    // bracket is how a reference names a workbook: `X [v1].xlsm` is titled
    // `X (v1)`. So the name watched for is the one Excel will show rather than
    // the one on disk. Templates are often versioned this way, which is how
    // this was found: Excel opened the package, drew its window, and the
    // watcher looked straight past it for ninety seconds.
    let stem = stem.replace('[', "(").replace(']', ")");
    format!(
        r#"
on run
	set stem to "{stem}"
	set seen to ""
	repeat with i from 1 to {ticks}
		delay 0.5
		tell application "System Events"
			if exists process "Microsoft Excel" then
				tell process "Microsoft Excel"
					repeat with w in windows
						set winName to name of w
						set sub to (value of attribute "AXSubrole" of w) as text
						set seen to "[" & winName & "] " & sub
						if sub is "AXDialog" then
							set said to ""
							repeat with t in static texts of w
								set said to said & ((value of t) as text)
							end repeat
							if said contains "We found a problem with some content" then
								click button "No" of w
								return "repair Excel offered to recover the workbook"
							end if
							if winName is "Open" then
								try
									click button "Cancel" of w
								end try
								return "unavailable Excel was not granted the file and asked for it"
							end if
						else
							if winName contains "Repaired" then
								return "repair Excel opened a repaired copy: " & winName
							end if
							if winName contains stem then
								return "clean " & winName
							end if
						end if
					end repeat
				end tell
			end if
		end tell
	end repeat
	if seen is "" then
		set seen to "no window at all"
	end if
	return "unavailable Excel neither opened {name} nor said why within {seconds} seconds; last seen: " & seen
end run
"#,
        ticks = WAIT * 2,
        seconds = WAIT,
    )
}

/// Answer whatever dialog Excel is showing, so that the next thing told to it
/// is acted on rather than queued behind a modal window.
const DISMISS: &str = r#"
on run
	tell application "System Events"
		if not (exists process "Microsoft Excel") then return "none"
		tell process "Microsoft Excel"
			repeat with w in windows
				if ((value of attribute "AXSubrole" of w) as text) is "AXDialog" then
					try
						click button "No" of w
					on error
						try
							click button "Cancel" of w
						on error
							try
								click button "Disable Macros" of w
							end try
						end try
					end try
				end if
			end repeat
		end tell
	end tell
	return "done"
end run
"#;

/// Ask Excel something, with a timeout, so that a modal dialog nobody noticed
/// stalls one call rather than the suite.
///
/// An Excel that is not running is not asked. Addressing an application that
/// is not up launches it, and an Excel an Apple Event launched is the wedged
/// one this file opens by describing: the guard is what keeps the oracle from
/// creating the state it has to recover from.
fn tell(body: &str) -> Result<String, String> {
    if !running() {
        return Err("Excel is not running".to_owned());
    }
    run(&format!(
        "with timeout of 30 seconds\ntell application \"Microsoft Excel\"\n{body}\nend tell\nend timeout\n"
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
    use super::load_failure;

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
        let seen = super::running();
        let _ = decoy.kill();
        let _ = decoy.wait();
        assert!(
            !seen,
            "a process that only names Excel in its arguments is not Excel"
        );
    }

    /// Visual Basic's words are kept and its question is dropped, since it
    /// was answered; the repair Excel offered after is said when it was.
    #[test]
    fn a_load_failure_keeps_what_visual_basic_said_and_not_what_it_asked() {
        assert_eq!(
            load_failure(
                "An error occurred while loading 'Module1'. Do you want to continue loading the \
                 project?; Excel then offered to repair the workbook."
            ),
            "An error occurred while loading 'Module1'. Excel then offered to repair the workbook."
        );
        assert_eq!(
            load_failure(
                "An error occurred while loading 'Module1'. Do you want to continue loading the project?"
            ),
            "An error occurred while loading 'Module1'."
        );
        assert_eq!(load_failure("something else"), "something else");
    }
}
