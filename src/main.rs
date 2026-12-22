//! `office-oracle opened <package>`: the oracle for a test suite in any
//! language. [`command`] says what it prints and how it exits, and ADR-0004
//! why it reads no variable of its caller's.

use std::process::ExitCode;

mod command;

fn main() -> ExitCode {
    let args: Vec<_> = std::env::args_os().skip(1).collect();
    match command::answered(&args, office_oracle::opened) {
        Ok(said) => {
            println!("{}", said.line);
            ExitCode::from(said.exit)
        }
        Err(why) => {
            eprintln!("{why}");
            ExitCode::from(command::MISUSED)
        }
    }
}
