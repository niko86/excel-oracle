# The command reports, and its caller decides what a skip is

The library holds a policy for its Rust callers: no answer is a skip, unless
`OFFICE_ORACLE=require` makes it a failure (`decided` in `src/lib.rs`). The
command `office-oracle opened <package>` is for a test suite in any other
language (#25), and it does not hold that policy. It prints `clean`, `repair`
or `unavailable` with what there is to say, exits 0, 1 or 2 to match, and
reads no `OFFICE_ORACLE`.

A skip is something a test runner does, and only the suite can do it: a
command can exit, and cannot mark a Vitest case as skipped. So the suite has
to tell `unavailable` from a failure whatever the command does, and once it
can, the policy is a line of its own code, under a variable it names itself.

The other way considered was a command that reads `OFFICE_ORACLE` and exits
as `decided` would: failing under `require`, and otherwise passing with a
note. The suite would then see a pass where nothing was asked, which is the
skip that looks like a verdict, and one variable set for a Rust suite would
change what another suite on the machine does.

## Consequences

- A caller that reads only whether the exit code is 0 takes `unavailable` for
  a failure. That is the safe mistake of the two.
- A command that cannot be acted on (an extension it does not know, no
  package or more than one, a question it does not know, a path with no
  package at it) is not a verdict. It prints a sentence on stderr, nothing on
  stdout, and exits 64. It does not exit 2, because many argument parsers do
  on bad usage, and a caller would read that as `unavailable` and skip.
- The lines and exit codes are an interface other repositories hold to, so a
  change to one is a breaking change.
- `OFFICE_ORACLE_TRACE` is still read, because it changes what is printed on
  stderr and never the answer.
