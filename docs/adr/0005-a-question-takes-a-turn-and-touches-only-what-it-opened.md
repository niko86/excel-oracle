# A question takes a turn at the application, and touches only what it opened

A Mac has one Excel and one Word, and the oracle starts and quits the one it
asks. It looked, before each question, for an application in use, and took one
that was not running for free. On 2026-12-22 two suites overlapped. Between
two questions neither had Excel running, so each saw it as free, quit it from
under the other, and had three cases fail that pass alone. The same look said
nothing of a workbook somebody opened once a question had begun, and the
oracle ended each question by closing every workbook without saving.

We decided two things. A question waits for its turn at the application,
which is a lock held from before the look until the application is put away
(`src/turn.rs`). And the oracle asks, writes into and closes only the packages
it handed over, by name, and leaves an application running that has anything
else open.

The other way considered for the first was a turn that lasts a whole run. It
needs something that begins and ends a run, which a library called from tests
does not have, and it would keep a question of a few seconds waiting for a
suite of twenty minutes. With a turn for each question two runs alternate, and
each takes about as long as both would one after the other.

## Consequences

- A question waits up to five minutes for its turn, says on stderr whom it is
  waiting for, and then answers `Unavailable` naming that process.
- The locks are in `~/Library/Caches/office-oracle`. The place and the order
  they are taken in are shared by every revision a tool may be pinned to, so
  changing either lets two runs overlap again. A tool pinned to a revision
  from before this takes no turn, and still can.
- After somebody opens something of their own, the next question answers
  `Unavailable` until they close it, as for any application in use.
- A package somebody opens that has the same name as the one being asked
  about is taken for the oracle's.
- Excel shows round brackets for square ones in a workbook's name as well as
  in its title, and does not know the workbook by its name on disk, so the
  oracle asks what is open and uses the name it is given.
- An application whose windows cannot be read, three looks running, is left
  running: it may be holding somebody's work, and the oracle cannot say it is
  not. Until 2026-12-23 a failed look was taken for one that found nothing,
  and the application could be killed on it.
- The order of a question is held to on every push, by tests that run it
  against an application written down (`Office`, in `src/mac/office.rs`). What
  such an application does is what a real one was seen to do, so the cases
  that ask the real ones are still what proves it.
- Windows takes no turns, because COM starts an Excel for each question.
