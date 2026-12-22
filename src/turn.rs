//! Whose turn it is to ask an application, across every run on this Mac.
//!
//! A Mac has one Excel and one Word, and each question starts and quits the
//! one it asks. Between two questions the application is not running, so a
//! second run cannot see the first by looking: two that overlapped on
//! 2026-12-22 each quit Excel from under the other, and each had three cases
//! fail that pass alone. So a question takes its turn first, and gives it up
//! once the application has been put away.
//!
//! A turn is a lock on a file, one for each application, which the operating
//! system lets go of when the process holding it ends, however it ends. A run
//! asks many questions one after another and would take the next turn before
//! anything waiting woke up, so whoever waits holds a second lock, the
//! queue's, and a turn is only taken from the front of the queue. Two runs
//! then alternate. ADR-0005 says why a turn is one question and not one run.

use std::fs::{File, OpenOptions};
use std::io::{Read, Seek, Write};
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant};

use crate::Application;

/// How long a question waits for its turn. Another's question takes up to
/// ninety seconds to give up on a package and some more to put the
/// application away, and two may be ahead in the queue.
pub(crate) const PATIENCE: Duration = Duration::from_secs(300);

/// How often a wait looks again.
const AGAIN: Duration = Duration::from_millis(100);

/// A turn to ask an application, given up when this is dropped.
#[derive(Debug)]
pub(crate) struct Turn {
    _held: File,
}

impl Turn {
    /// Take a turn to ask `application`, waiting up to `patience` for it. An
    /// `Err` says who had it, or why no turn could be taken.
    pub(crate) fn taken(
        directory: &Path,
        application: Application,
        patience: Duration,
    ) -> Result<Self, String> {
        let until = Instant::now() + patience;
        let name = application.name();
        let cannot = |why: std::io::Error| {
            format!(
                "no turn to ask {name} could be taken in {}: {why}",
                directory.display()
            )
        };
        std::fs::create_dir_all(directory).map_err(cannot)?;
        let queue = opened(&directory.join(format!("{name}.queue"))).map_err(cannot)?;
        let mut turn = opened(&directory.join(format!("{name}.turn"))).map_err(cannot)?;

        let mut told = false;
        for file in [&queue, &turn] {
            while !locked(file).map_err(cannot)? {
                let holder = holder(&directory.join(format!("{name}.turn")));
                if Instant::now() >= until {
                    return Err(format!(
                        "{holder} was still asking {name} after {} seconds, and only one can at \
                         a time",
                        patience.as_secs()
                    ));
                }
                if !told {
                    eprintln!("oracle: waiting for {holder} to finish asking {name}");
                    told = true;
                }
                std::thread::sleep(AGAIN);
            }
        }
        turn.set_len(0)
            .and_then(|()| turn.rewind())
            .and_then(|()| write!(turn, "{}", std::process::id()))
            .map_err(cannot)?;
        Ok(Turn { _held: turn })
    }
}

/// Where turns are kept: a directory of the user's own, because each user of
/// a Mac has an Excel of their own, and one that does not move with `TMPDIR`,
/// because two runs that disagreed about it would not see each other.
pub(crate) fn kept() -> Result<PathBuf, String> {
    std::env::var_os("HOME")
        .map(|home| Path::new(&home).join("Library/Caches/office-oracle"))
        .ok_or_else(|| "HOME is not set, so there is nowhere to take a turn".to_owned())
}

fn opened(path: &Path) -> std::io::Result<File> {
    OpenOptions::new()
        .read(true)
        .write(true)
        .create(true)
        .truncate(false)
        .open(path)
}

/// Who has the turn, as they wrote it down on taking it.
fn holder(turn: &Path) -> String {
    let mut wrote = String::new();
    let _ = File::open(turn).and_then(|mut file| file.read_to_string(&mut wrote));
    match wrote.trim().parse::<u32>() {
        Ok(process) => format!("process {process}"),
        Err(_) => "another process".to_owned(),
    }
}

/// Lock `file` if nobody else has, and say whether it is locked now. The
/// standard library's own `File::try_lock` is newer than this crate's floor.
#[cfg(unix)]
fn locked(file: &File) -> std::io::Result<bool> {
    use std::os::fd::AsRawFd;

    const LOCK_EX: i32 = 2;
    const LOCK_NB: i32 = 4;
    unsafe extern "C" {
        fn flock(file: i32, operation: i32) -> i32;
    }
    // SAFETY: `flock` takes two integers and touches no memory of ours, and
    // the descriptor is open for as long as `file` is borrowed.
    if unsafe { flock(file.as_raw_fd(), LOCK_EX | LOCK_NB) } == 0 {
        return Ok(true);
    }
    match std::io::Error::last_os_error() {
        why if why.kind() == std::io::ErrorKind::WouldBlock => Ok(false),
        why => Err(why),
    }
}

/// Only the Mac's backend takes turns: each question on Windows starts an
/// Excel of its own.
#[cfg(not(unix))]
fn locked(_file: &File) -> std::io::Result<bool> {
    Ok(true)
}

#[cfg(all(test, unix))]
mod tests {
    use super::*;
    use std::sync::mpsc;

    const AT_ONCE: Duration = Duration::ZERO;
    const SOON: Duration = Duration::from_secs(20);

    /// A directory of the test's own to take turns in.
    struct Kept(PathBuf);

    impl Kept {
        fn named(name: &str) -> Self {
            Kept(std::env::temp_dir().join(format!("office-oracle-{name}-{}", std::process::id())))
        }
    }

    impl Drop for Kept {
        fn drop(&mut self) {
            let _ = std::fs::remove_dir_all(&self.0);
        }
    }

    /// While one question is being asked, another of the same application is
    /// told who is asking it, and it can be asked once that one is done.
    /// Word's turn is not Excel's.
    #[test]
    fn a_turn_is_one_at_a_time_for_each_application() {
        let kept = Kept::named("one-at-a-time");
        let first = Turn::taken(&kept.0, Application::Excel, AT_ONCE).expect("nobody else is");

        let refused = Turn::taken(&kept.0, Application::Excel, AT_ONCE).expect_err("it is taken");
        assert_eq!(
            refused,
            format!(
                "process {} was still asking Excel after 0 seconds, and only one can at a time",
                std::process::id()
            )
        );
        Turn::taken(&kept.0, Application::Word, AT_ONCE).expect("Word is another's to ask");

        drop(first);
        Turn::taken(&kept.0, Application::Excel, AT_ONCE).expect("the first is done");
    }

    /// Every run of one user keeps its turns in one place, wherever it was
    /// started and whatever its `TMPDIR`.
    #[test]
    fn turns_are_kept_in_one_place_for_every_run() {
        let kept = kept().expect("a home");
        assert!(kept.is_absolute(), "{}", kept.display());
        assert!(
            kept.ends_with("Library/Caches/office-oracle"),
            "{}",
            kept.display()
        );
    }

    /// A run that gives up its turn and wants another goes behind whoever was
    /// waiting, or a run of many questions would keep every other waiting
    /// until its last.
    #[test]
    fn whoever_waited_goes_before_the_one_who_had_the_turn() {
        let kept = Kept::named("queue");
        let first = Turn::taken(&kept.0, Application::Excel, AT_ONCE).expect("nobody else is");
        let (order, seen) = mpsc::channel();
        std::thread::scope(|scope| {
            let waiting = order.clone();
            let directory = &kept.0;
            scope.spawn(move || {
                let _turn = Turn::taken(directory, Application::Excel, SOON).expect("its turn");
                waiting.send("the one waiting").expect("told");
            });
            // The other is waiting once it holds the queue.
            let queue = kept.0.join("Excel.queue");
            let since = Instant::now();
            loop {
                let front = opened(&queue).expect("the queue");
                if !locked(&front).expect("asked") {
                    break;
                }
                drop(front);
                assert!(since.elapsed() < SOON, "the other never waited");
                std::thread::sleep(Duration::from_millis(5));
            }
            drop(first);
            let _turn = Turn::taken(directory, Application::Excel, SOON).expect("its turn");
            order.send("the one who had it").expect("told");
        });
        assert_eq!(
            seen.try_iter().collect::<Vec<_>>(),
            ["the one waiting", "the one who had it"]
        );
    }
}
