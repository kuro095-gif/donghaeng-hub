# HWPX 원고 폴더를 분석해 사진 수, 한글 메모(본문 위치+의견), 빨간 글씨 표시를 JSON으로 뽑습니다.
# 사용: python3 -I analyze_hwpx.py <hwpx 폴더> <출력.json>
# 결과의 memos/colored 를 관리 시트 "검토의견" 탭(원고번호|종류|순번|본문 위치|검토 의견|작성자)에 붙여 넣으면 허브에 반영됩니다.
import sys, zipfile, re, json, os
from xml.etree import ElementTree as ET
NS={'hp':'http://www.hancom.co.kr/hwpml/2011/paragraph','hh':'http://www.hancom.co.kr/hwpml/2011/head'}
HP='{%s}'%NS['hp']; HH='{%s}'%NS['hh']
def txt(el):
    return ''.join(t.text or '' for t in el.iter(HP+'t'))
def analyze(path):
    z=zipfile.ZipFile(path); names=z.namelist()
    bins=[n for n in names if n.startswith('BinData/')]
    imgs=[n for n in bins if re.search(r'\.(jpe?g|png|bmp|gif|tif+|wmf|emf)$',n,re.I)]
    imgsize=sum(z.getinfo(n).file_size for n in imgs)
    head=ET.fromstring(z.read('Contents/header.xml'))
    red=set()
    for cp in head.iter(HH+'charPr'):
        c=(cp.get('textColor') or '').upper()
        if c in ('#FF0000','#C00000','#0000FF','#E00000','#FF3300'): red.add((cp.get('id'),c))
    redids={i for i,_ in red}
    memos=[]; pics=0; colored=[]; chars=0; paras=[]
    for sec in sorted(n for n in names if re.match(r'Contents/section\d+\.xml',n)):
        root=ET.fromstring(z.read(sec))
        pics+=len(list(root.iter(HP+'pic')))
        # memos
        for fb in root.iter(HP+'fieldBegin'):
            if fb.get('type')!='MEMO': continue
            sl=fb.find(HP+'subList'); body='\n'.join(txt(p) for p in sl.findall(HP+'p')) if sl is not None else ''
            author=''
            for sp in fb.iter(HP+'stringParam'):
                if sp.get('name')=='Author': author=sp.text or ''
            memos.append({'id':fb.get('id'),'author':author,'memo':body})
        for run in root.iter(HP+'run'):
            if run.get('charPrIDRef') in redids:
                t=''.join(x.text or '' for x in run.findall(HP+'t')).strip()
                if t: colored.append(t)
    # anchor text: crude from text between fieldBegin and fieldEnd
    raw=z.read(sorted(n for n in names if re.match(r'Contents/section\d+\.xml',n))[0]).decode('utf8')
    for m in memos:
        i=raw.find('id="%s"'%m['id']); j=raw.find('beginIDRef="%s"'%m['id'])
        seg=raw[raw.find('</hp:fieldBegin>',i):j] if i>0 and j>0 else ''
        m['anchor']=re.sub(r'<[^>]+>','',seg)[:80]
    prv=z.read('Preview/PrvText.txt').decode('utf-16le','ignore') if 'Preview/PrvText.txt' in names else ''
    full=[]
    for sec in sorted(n for n in names if re.match(r'Contents/section\d+\.xml',n)):
        root=ET.fromstring(z.read(sec))
        # body paragraphs excluding memo sublists: strip memo fieldBegin subtrees
        for fb in list(root.iter(HP+'fieldBegin')):
            for sl in fb.findall(HP+'subList'): fb.remove(sl)
        full.append(txt(root))
    body=''.join(full)
    return dict(images=len(imgs), pics=pics, imgMB=round(imgsize/1e6,1), memos=memos, colored=colored, chars=len(re.sub(r'\s','',body)), preview=prv[:300])
out={}
d=sys.argv[1]
for f in sorted(os.listdir(d)):
    p=os.path.join(d,f)
    if f.endswith('.hwpx'):
        try: out[f]=analyze(p)
        except Exception as e: out[f]={'error':str(e)}
    else: out[f]={'other':True,'size':os.path.getsize(p)}
json.dump(out,open(sys.argv[2],'w'),ensure_ascii=False,indent=1)
for f,r in out.items():
    if 'images' in r: print(f"{f[:45]:45} img={r['images']:2} pic={r['pics']:2} {r['imgMB']:5}MB memo={len(r['memos']):2} red={len(r['colored']):2} chars={r['chars']}")
    else: print(f, r)
