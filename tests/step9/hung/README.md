# AppActivate beside a program that takes no messages

After a click on Start, `Hung.ube` starts itself a second time with `busy`. That one takes the focus and then sleeps for 15 seconds. The first
one calls `AppActivate` with its own title. It must get the focus at once and show "good: 0.x s" (also in `hung.txt`).
Before 2026-12-29 it waited with the sleeping program on Windows, because its input was joined to that program's.
