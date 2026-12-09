import re, sys, zipfile, shutil
src = sys.argv[1]; tmp = src + ".tmp"
PPR = re.compile(r'<a:pPr\b[^>]*/>|<a:pPr\b[^>]*>.*?</a:pPr>', re.S)
def fix_p(m):
    seen = [False]
    def keep(mm):
        if seen[0]: return ''
        seen[0] = True; return mm.group(0)
    return PPR.sub(keep, m.group(0))
def fix_chart(x):
    # Drop axis references that point at no axis (pptxgenjs adds a third, undefined one).
    defined = set(re.findall(r'<c:(?:catAx|valAx|dateAx|serAx)>\s*<c:axId val="(\d+)"', x))
    def ax(m):
        return m.group(0) if m.group(1) in defined else ''
    return re.sub(r'<c:axId val="(\d+)"/>(?!\s*<c:scaling)', ax, x)
with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if re.match(r'ppt/slides/slide\d+\.xml$', item.filename):
            data = re.sub(r'<a:p>.*?</a:p>', fix_p, data.decode('utf-8'), flags=re.S).encode('utf-8')
        elif re.match(r'ppt/notesSlides/notesSlide\d+\.xml$', item.filename):
            # Line breaks inside one notes run don't show reliably: make each line its own paragraph.
            brk = '</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>'
            data = re.sub(r'<a:t>([^<]*)</a:t>', lambda m: '<a:t>' + m.group(1).replace('\r\n', '\n').replace('\r', '\n').replace('\n', brk) + '</a:t>',
                          data.decode('utf-8')).encode('utf-8')
        elif re.match(r'ppt/charts/chart\d+\.xml$', item.filename):
            data = fix_chart(data.decode('utf-8')).encode('utf-8')
        zout.writestr(item, data)
shutil.move(tmp, src)
