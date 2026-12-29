# makes logs of W2 comparable: what differs only because the hidden desktop is not in front
tr -d '\r' < $1 | sed -E 's/^(w[079]) CHANGING [^ ]+ /\1 CHANGING 0 /; /ACTIVATEAPP/d; s/NCACTIVATE 1/NCACTIVATE 0/; s/(CHANGING 0 0,0,0,0) 3$/\1 13/; s/ 180B$/ 181B/; s/ 1803$/ 1813/; / PAINT 0,0,0,0/d; s/CHANGED 100,100,400,300 1843/CHANGED 100,100,400,300 1847/'
