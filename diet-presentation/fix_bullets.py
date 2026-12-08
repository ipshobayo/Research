import re, sys, zipfile, shutil
src = sys.argv[1]; tmp = src + ".tmp"
PPR = re.compile(r'<a:pPr\b[^>]*/>|<a:pPr\b[^>]*>.*?</a:pPr>', re.S)
def fix_p(m):
    seen = [False]
    def keep(mm):
        if seen[0]: return ''
        seen[0] = True; return mm.group(0)
    return PPR.sub(keep, m.group(0))
with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if re.match(r'ppt/slides/slide\d+\.xml$', item.filename):
            data = re.sub(r'<a:p>.*?</a:p>', fix_p, data.decode('utf-8'), flags=re.S).encode('utf-8')
        zout.writestr(item, data)
shutil.move(tmp, src)
