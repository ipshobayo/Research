import re, sys
from pptx import Presentation
D='/home/user/Research/diet-presentation/'
old=open(D+'script.md').read()
head=old[:old.index('## Slide 1:')]
tail=old[old.index('---\n\n### If someone asks'):]
head=head.replace('slides 3 to 5','slides 4 to 6').replace('on slide 10','on slide 11')
prs=Presentation(D+'Living_Low_Carb.pptx')
titles={1:"Can a Yoruba girl quit carbs?",13:"References",14:"Thank you"}
out=[]; t=0.0; total=0
for i,sl in enumerate(prs.slides,1):
    title=titles.get(i) or next((sh.text_frame.text for sh in sl.placeholders if sh.placeholder_format.type in (1,3)),'')
    n=sl.notes_slide.notes_text_frame.text if sl.has_notes_slide else ''
    if not n.strip():
        out.append(f"## Slide {i}: {title}\n\n(Don't read this slide. Leave it up while you move to the last slide.)\n"); continue
    tp,sc=n.split('SCRIPT',1); sc=sc.strip()
    pts=[l.strip('• ').strip() for l in tp.replace('TALKING POINTS','').splitlines() if l.strip()]
    w=len(sc.split()); total+=w; d=w/140*60
    f=lambda x:f"{int(x//60)}:{int(x%60):02d}"
    out.append(f"## Slide {i}: {title} ({f(t)}–{f(t+d)})\n\n**Talking points**\n"+"\n".join('- '+p for p in pts)+f"\n\n**Script**\n\n{sc}\n"); t+=d
open(D+'script.md','w').write(head+"\n".join(out)+"\n"+tail)
print(total, round(total/140,2), round(total/120,2))
