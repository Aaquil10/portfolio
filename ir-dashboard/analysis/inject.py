import sys,json
src,data,out=sys.argv[1:4]
h=open(src).read(); d=json.dumps(json.load(open(data)),separators=(',',':'))
assert '/*DATA*/null' in h
open(out,'w').write(h.replace('/*DATA*/null',d))
