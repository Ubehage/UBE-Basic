# The work folder (these files, a folder out, and the program Fuzz.exe), and the folder that the virtual machine sees as U:\lists
T=${T:-temp/lx/lists}; T=$(cd "$T" && pwd); SH=${SH:?the shared folder}; export T SH; cd "$T"
