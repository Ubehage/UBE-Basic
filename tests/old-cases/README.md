# Test cases of the previous attempt (untrusted)

These 3,871 cases come from the previous attempt (GitHub `UBE-Basic`, 0.0.302, 2026-12-25), copied
unchanged. That attempt's error handling was built wrongly, so an expected result here may be wrong.

A case is never run from here. When a feature is built, its cases are checked against `vb6-lang/` (and
against VB6 where it can be measured), corrected where needed, and moved to `tests/cases/`.

Each case is a folder with `case.txt` (a `# description` line, then `key = value` lines such as
`compiler-exit`, `program-exit`, `program-output`, `message`) and the program (`Program.bas`, or
`Program.UBE` with its modules).
