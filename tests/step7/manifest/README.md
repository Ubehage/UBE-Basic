# The program's manifest

    bash tests/step7/manifest/check.sh <compiler> <output folder>

compiles `Shows.bas` with each setting, looks at the manifest in the EXE and checks the messages (compiles only). Then run the `Shows*.exe` of the output folder and
`Over.exe` in a virtual machine with Windows 11: each says what Windows gave it. `expected.txt` has the answers. To be looked at:

- `ShowsAdmin.exe`: Windows asks for an administrator before it starts.
- `ShowsV2.exe`: "long paths: 1" when the registry has `LongPathsEnabled` 1 (the answers here are from a Windows with 0).
- `ShowsGdi.exe`: Windows does not tell a program about `gdiScaling`; its effect shows on a screen that is scaled.
