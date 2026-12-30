# What names mean inside a form (vb6-lang/measure/m134-form-names has the same cases compiled by VB6). Makes a project of each case and
# compares what UBE says with expected.txt. Usage from the repository's root: bash tests/step9/forms/names/run.sh [compiler] [folder with a cases.txt]
U=${1:-builds/ubec.com}; D=${2:-tests/step9/forms/names}; T=temp/names; mkdir -p $T; rm -f $T/*.out
one() {  # number, name, code: a project of its own, so that several can be compiled at once
  P=$T/$1; mkdir -p $P
  { printf 'VERSION 5.00\nBegin VB.Form Form1\n   Caption = "t"\n   ClientHeight = 3000\n   ClientWidth = 4000\n   LinkTopic = "Form1"\n   ScaleHeight = 3000\n   ScaleWidth = 4000\n   Begin VB.CommandButton Command1\n      Caption = "c"\n      Height = 400\n      Left = 100\n      TabIndex = 0\n      Top = 100\n      Width = 900\n   End\nEnd\nAttribute VB_Name = "Form1"\nAttribute VB_PredeclaredId = True\nOption Explicit\n'
    printf "$3\n"; } | sed 's/$/\r/' > $P/Form1.frm
  printf 'Attribute VB_Name = "M"\nOption Explicit\nSub Main()\nEnd Sub\n' | sed 's/$/\r/' > $P/M.bas
  printf 'Type=Exe\nForm=Form1.frm\nModule=M; M.bas\nStartup="Sub Main"\nExeName32="n.exe"\nName="P"\n' | sed 's/$/\r/' > $P/n.vbp
  echo "$2: $($U $P/n.vbp $P/n.exe < /dev/null 2>&1 | tr -d '\r' | sed "s/^.*Form1.frm/Form1.frm/; s/ in [0-9.]* s\$//; s#$P/#$T/#")" > $T/$1.out
}
i=100
while IFS='|' read -r n code; do
  [ -z "$n" ] && continue
  i=$((i+1)); one $i "$(echo $n)" "$code" < /dev/null &
  [ $(((i-100) % 5)) = 0 ] && wait
done < $D/cases.txt
wait; cat $T/???.out > $T/out.txt
if [ -f $D/expected.txt ]; then cmp $D/expected.txt $T/out.txt && echo "names: all $(grep -c '|' $D/cases.txt) as expected"; else cat $T/out.txt; fi
