# On Linux, beside the program Shown: starts it with arguments; its Shown.txt must be expected-linux.txt
rm -f Shown.txt
./Shown; ./Shown ""; ./Shown " "; ./Shown a; ./Shown   a   b  ; ./Shown "a b" "" c; ./Shown $'a\tb'; ./Shown 'a"b' 'c\' 'd \'; ./Shown "  a  "; ./Shown æø
cat Shown.txt
