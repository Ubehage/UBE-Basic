Tests of the text part. Run them from temp/lx/text (ubec.com and the scripts are there; Linux programs run in the VM under /tmp/text).
Layout.bas   bash run.sh first many offMask onMask     GdiText against Windows' own DrawText, TabbedTextOut and extents, random texts (Windows only)
Samples.bas  bash cmp.sh n (0 to 3)                    the same texts on both systems: out/cN.png (Windows above), and the numbers that differ
Numbers.bas  bash num.sh                               metrics, widths and kerning in many sizes: how many differ from Windows, for each font
Names.bas    bash lin.sh Names "timeout 20 ./Names"    list of fonts, stock fonts, names
Threads.bas  bash lin.sh Threads "./Threads alone > want.txt; timeout 60 ./Threads 10 want.txt"     six threads against a single one
