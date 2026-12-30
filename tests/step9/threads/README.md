# Forms used by several threads

    ubec FormThreads.vbp FormThreads.exe

Run it on a test machine with at least three processors. It takes about ten seconds, needs no hand, and writes `FormThreads.txt`: a line per part, then
`good 119, wrong 0`. A wrong check says what it got. Build it with `-debug` too, and run it several times: what goes wrong between threads does not do so each time.

| Part | What it checks |
|---|---|
| 1 | a form of Main used by another thread: controls, lists, menus, fonts, control arrays, drawing, late binding, errors, `Screen`; on which thread events and own procedures run |
| 2 | six threads that make, use and close ten forms each |
| 3 | the first form is a worker's while Main computes: it lives. The next first form is Main's again. When Main has no form left, a worker's comes to Main's thread while Main is in `DoEvents`, and lives on a third one while Main waits or computes |
| 4 | locks and a Mutex held by who uses a form, modal forms of threads, a wait with a limit, drawing during a wait, no timer in it, six threads at one TextBox |
| 5 | a form that a thread opens after Main has ended |

- `FormThreads repeat`: everything that could wait in a circle, 200 times; it must end by itself with `rounds done, wrong 0`.
- `FormThreads hold` with `Cover` (`Cover.vbp`) beside it: Main waits six seconds, a window of another program goes over the form, and a thread minimizes, restores and widens
  it. Look at it: the red and blue diagonals and the text `paint` stay whole, in the wider form too.
