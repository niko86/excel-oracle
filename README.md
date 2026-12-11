# excel-oracle

A real Excel, asked whether it opens a package clean, demands a repair, or
cannot be asked at all. It is test support for tools that write Excel
packages, and is not published to crates.io.

A tool can hold what it wrote against bytes its own tests spell out. Only
Excel can say whether Excel will open the result without complaint, so the
tools ask it through this crate. On a Mac it hands Excel the package through
LaunchServices and reads the verdict off the screen. On Windows it drives
Excel through COM. `docs/adr/0001-the-oracle-hands-excel-the-file-and-reads-the-screen.md`
says why the Mac backend works the way it does, and `src/windows.rs` covers the Windows backend.

## Using it

Take it as a git dev-dependency pinned by `rev`, because the oracle's
behaviour is part of what a verdict means:

```toml
[dev-dependencies]
excel-oracle = { git = "https://github.com/niko86/excel-oracle", rev = "…" }
```

Each case asks the oracle and skips when there is no answer:

```rust
#[test]
#[ignore = "drives Excel"]
fn what_we_wrote_opens_clean() {
    let package = write_something();
    if let Some(said) = excel_oracle::asked(&package) {
        assert_eq!(said, excel_oracle::Verdict::Clean);
    }
}
```

Every case that drives Excel is `#[ignore]`d. Driving a GUI application needs
a logged-in session, and on a Mac it has Excel to itself while it runs. So the
cases run only when someone asks for them, one at a time:

```
EXCEL_ORACLE=require cargo test -- --ignored --test-threads=1
```

## The two variables

- **`EXCEL_ORACLE=require`.** On a machine with no Excel, or on a platform with no
  backend, a case skips and prints why. Setting this turns the skip into a
  failure, for the machine where the oracle is meant to run. There, an oracle
  that cannot answer means the harness is broken, not that the machine is the
  wrong one. Export it: a variable set on a line of its own never reaches the
  test process, so `require` would be off and the skips would look like verdicts.
- **`EXCEL_ORACLE_TRACE`.** Set to anything, it prints what Excel was seen to
  do. Start here when a case times out.

The Mac backend reads the screen, so the terminal that starts the tests needs
Accessibility permission (System Settings, Privacy & Security,
Accessibility). Without it every case skips and names the permission.

## Its own tests

`cargo test` runs everything that needs no Excel: the reading of what a backend
printed, and the skip and require policy. CI runs only that, as one Linux job.
`cargo test -- --ignored` also asks Excel whether the control package opens
clean. The Windows backend opens that package first, to prove that Excel and
the session are working.

## Licence

MIT.
