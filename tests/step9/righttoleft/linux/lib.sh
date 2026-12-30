#!/bin/bash
# lib.sh [folder]: builds the programs here for Windows with a copy of std-lib that has the text and list modules of std-lib/lin-lib too.
# From the repository's root; run the programs in a virtual machine.
O=${1:-temp/rtl}; H=tests/step9/righttoleft/linux; L=std-lib/lin-lib; W=$O/std-lib/win-lib; mkdir -p "$O"; rm -rf "$O/std-lib"; cp -r std-lib "$O/"
M="FontText EditBox ListBoxes ComboBoxes Glyphs Buttons"; C="EditText EditRows EditState ListItems ListState ComboState ButtonData"
for f in $M; do cp $L/$f.bas "$W/"; done; for f in $C; do cp $L/$f.cls "$W/"; done
cp tests/step9/linux/edit/{Play,ProbeW}.bas tests/step9/linux/lists/{ListBench,ListFuzz,ListPerf,Bench}.bas $H/InputMethods.bas "$W/"
for f in $M Bench ProbeW Play ListBench ListFuzz ListPerf InputMethods; do printf 'Module=%s; %s.bas\r\n' $f $f; done >> "$W/WinLib.ube"
for f in $C; do printf 'Class=%s; %s.cls\r\n' $f $f; done >> "$W/WinLib.ube"
perl -e 'binmode STDOUT; local $/; my($w,$d)=@ARGV; open F,"<:raw",$w; my $t=<F>; open F,"<:raw",$d; my $x=<F>; substr($t,index($t,"Public Declare"),0)=$x; open F,">:raw",$w; print F $t' "$W/Win32.bas" $H/Declares.txt
perl -e 'local $/; open F,"<:raw",$ARGV[0]; my $t=<F>; $t=~s/SysClip\.ClipSetText Text/Exit Sub/; open F,">:raw",$ARGV[0]; print F $t' "$W/EditBox.bas"
for f in $H/{Order,Bidi,Tabs,Wo,RE}.bas tests/step9/linux/lists/Fuzz.bas; do n=$(basename $f .bas); builds/ubec.com $f "$O/$n.exe" -library "$O/std-lib"; done
cp $H/rtl_*.txt "$O/"; mkdir -p "$O/temp/lx/lists/out"
