# The boot sector that starts Raw.bin (README.md): the PC starts here in 16-bit mode, at 0x7C00, with the drive in dl.
# It loads the SECTORS sectors after its own, switches the processor to 64-bit mode, puts them at 0x100000 and calls them.
.intel_syntax noprefix
.code16
.globl _start
_start:
    cli
    xor ax, ax
    mov ds, ax
    mov es, ax
    mov ss, ax
    mov sp, 0x7c00
    cld
    mov byte ptr [drive], dl
    sti
    mov ax, 3                       # text screen, 80 x 25
    int 0x10
    mov si, offset packet           # read the program to 0x10000
    mov ah, 0x42
    int 0x13
    jc failed
    cli
    in al, 0x92                     # memory above 1 MB
    or al, 2
    and al, 0xfe
    out 0x92, al

    mov edi, 0x1000                 # page tables: the first GB at its own addresses, in pages of 2 MB
    mov cr3, edi
    xor eax, eax
    mov ecx, 3072
    rep stosd
    mov dword ptr [0x1000], 0x2003
    mov dword ptr [0x2000], 0x3003
    mov edi, 0x3000
    mov eax, 0x83
    mov cx, 512
1:  mov dword ptr [edi], eax
    add eax, 0x200000
    add edi, 8
    loop 1b

    mov eax, cr4                    # PAE; and SSE, which Single and Double use
    or eax, 0x620
    mov cr4, eax
    mov ecx, 0xc0000080             # EFER: long mode
    rdmsr
    or eax, 0x100
    wrmsr
    lgdt [table]
    mov eax, cr0                    # paging, protection, MP; EM off
    and eax, 0xfffffffb
    or eax, 0x80000003
    mov cr0, eax
    .byte 0x66, 0xea                # jump to 8:long
    .long long
    .word 8

failed:
    mov ax, 0x0e45                  # "E"
    int 0x10
2:  hlt
    jmp 2b

.code64
long:
    mov ax, 16
    mov ds, ax
    mov es, ax
    mov ss, ax
    mov esp, 0x200000               # the stack: from 2 MB down
    mov esi, 0x10000
    mov edi, 0x100000
    mov ecx, SECTORS * 64
    rep movsq
    movzx edi, byte ptr [drive]     # Main's first argument
    mov esi, SECTORS                # and its second
    mov eax, 0x100000
    call rax

    mov edi, 0xb8000 + 160 * 24     # what Main returned, in hexadecimal on the last line
    mov ecx, 8
3:  rol eax, 4
    mov edx, eax
    and edx, 15
    mov dl, byte ptr [rdx + digits]
    mov dh, 0x2f
    mov word ptr [rdi], dx
    add edi, 2
    loop 3b
4:  hlt
    jmp 4b

digits: .ascii "0123456789ABCDEF"
drive:  .byte 0
    .balign 4
packet: .byte 16, 0
    .word SECTORS, 0, 0x1000        # how many, and where: 0x1000:0
    .quad 1                         # from sector 1
    .balign 8
gdt:    .quad 0
    .quad 0x00209a0000000000        # 8: code, 64-bit
    .quad 0x0000920000000000        # 16: data
table:  .word 23
    .long gdt
    .org 510
    .word 0xaa55
