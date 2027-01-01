#!/bin/sh
# nogtk.sh program args: on Linux, in a mount namespace of its own, where GTK 4 is not there; nothing outside it changes
L=/usr/lib/x86_64-linux-gnu; H=$HOME; F=$H/nogtkfarm
if [ "$1" != in ]; then
  rm -rf $F; mkdir -p $F/orig $F/farm
  unshare -rm sh "$0" in "$@"; r=$?
  rm -rf $F; exit $r
fi
shift
mount --bind $L $F/orig || exit 90
for f in $F/orig/*; do n=${f##*/}; case $n in libgtk-4*) ;; *) echo "$n";; esac; done > $F/names
(cd $F/farm; xargs -d '\n' -I{} ln -s $F/orig/{} {} < $F/names)
mount --bind $F/farm $L || exit 91
ls $L/libgtk-4* 2>&1
"$@"
