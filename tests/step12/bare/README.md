# Tests of programs without an operating system (`-bare`)

| File | What it is |
|---|---|
| `Checks.bas` | 27 checks of the language: numbers, control flow, arrays, Types, constants; and, in a bare program, memory at an address, `Asm`, `AddressOf` |
| `Raw.ube` | a raw file for address `&H100000` that shows the checks in the text screen's memory and reads a key from the keyboard's ports |
| `start16.s` | the boot sector that loads `Raw.bin` on an old PC (BIOS), switches to 64-bit mode and calls it |
| `Efi.ube` | a UEFI program that shows the same checks with the firmware's own functions |
| `Normal.ube` | the same checks in an ordinary program |
| `errors/` | what a bare program may not have, with the messages expected: `bash tests/step12/bare/errors/check.sh <compiler> <output folder>` |

## The raw file

```
ubec tests/step12/bare/Raw.ube Raw.bin
clang --target=x86_64-pc-none-elf -c -Wa,--defsym,SECTORS=<size of Raw.bin / 512, rounded up> tests/step12/bare/start16.s -o start16.o
ld.lld --image-base=0 -Ttext=0x7c00 -e _start --oformat=binary start16.o -o start16.bin
```

`start16.bin` is 512 bytes. It and `Raw.bin` one after the other, with zeros up to 1 MB, are a disk (`VBoxManage convertfromraw`). Booted by a
BIOS it must show "Failed: 0"; after a key it shows the key's scan code and, on the last line, what `Main` returned: 000003E8 (1000).

`Raw.bin` holds only code and data: its first byte is the first of `Main` (disassemble it with
`llvm-objdump` after `.incbin`), and an empty `Main` gives a file of one byte.

## The UEFI program

`ubec tests/step12/bare/Efi.ube`, and `Efi.efi` as `EFI/BOOT/BOOTX64.EFI` on a disk with a FAT file system (on Linux: `mkfs.vfat`, `mmd`, `mcopy`).
Booted by UEFI it must show "Failed: 0" and wait for a key; then the firmware goes on. `llvm-readobj` shows no imports, resources or relocations.

## Errors and End

| Made with | Raw | UEFI |
|---|---|---|
| `-d FAIL=1` | an index error: the processor stops with 9 in `rax` | a division by zero: "Exit with the status C00000000000000B" (11) |
| `-d FAIL=2` | `End`: the processor stops with 0 in `rax` | `End`: "Exit with the status 0000000000000000" |

The registers of a VM: `VBoxManage debugvm <name> getregisters rax rip`.
