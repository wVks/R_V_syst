#!/usr/bin/env python3
"""Validate published defence files without installing presentation libraries."""
import hashlib
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from capacity import calculate

ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'docs'/'defense'
NS={'a':'http://schemas.openxmlformats.org/drawingml/2006/main',
    'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
content=json.loads((OUT/'content.json').read_text())
timing=json.loads((OUT/'timing.json').read_text())
model=calculate()
assert len(content['slides'])==timing['main_slides']==10
assert timing['backup_slides']==4
seconds=sum(s['seconds'] for s in content['slides'])
assert seconds==timing['seconds']==535 and seconds<600
assert timing['reserve_seconds']==600-seconds==65
words=sum(len(re.findall(r'[\w]+(?:[−-][\w]+)*',s['speech'])) for s in content['slides'])
assert words==timing['words']==949
checkpoints=[];total=0
for i,s in enumerate(content['slides'],1):
    assert s['seconds']>0 and s['speech'].strip()
    total+=s['seconds']
    if i in [3,6,8,10]:checkpoints.append(total)
assert checkpoints==timing['checkpoints_seconds']

with zipfile.ZipFile(OUT/'presentation.pptx') as z:
    assert z.testzip() is None
    slides=[n for n in z.namelist() if re.fullmatch(r'ppt/slides/slide\d+.xml',n)]
    assert len(slides)==14
    texts=[]
    for i in range(1,15):
        root=ET.fromstring(z.read(f'ppt/slides/slide{i}.xml'))
        assert root.get('show','1')==('1' if i<=10 else '0'), f'Slide {i}: hidden state'
        txt=' '.join(x.text or '' for x in root.findall('.//a:t',NS));texts.append(txt)
        assert txt.strip()
        if i<=10:
            notes=ET.fromstring(z.read(f'ppt/notesSlides/notesSlide{i}.xml'))
            nt=' '.join(x.text or '' for x in notes.findall('.//a:t',NS))
            assert content['slides'][i-1]['speech'] in nt, f'Slide {i}: stale speaker notes'
            assert content['slides'][i-1]['title'] in txt
    deck=' '.join(texts)
    for value in ['1,2 млн','300 тыс.','120 тыс.',str(round(model['totals']['peak_rps'])),
                  str(round(model['rows'][6]['peak_rps'])),
                  f"{model['storage']['postgres_raw_tb']:.3f}".replace('.',','),
                  '31,32','357,24','2,29','304','1180','99,9%','400 ms','80 ms','UNKNOWN','UNIQUE']:
        assert value in deck,f'Missing key value: {value}'
    assert 'Теория курса/' not in deck

speech=(OUT/'speech.md').read_text()
for s in content['slides']:assert s['speech'] in speech
questions=(OUT/'questions.md').read_text()
qheads=re.findall(r'^### (\d+)\. (.+)$',questions,re.M)
assert [int(n) for n,_ in qheads]==list(range(1,36))
with zipfile.ZipFile(OUT/'defense-guide.docx') as z:
    assert z.testzip() is None
    root=ET.fromstring(z.read('word/document.xml'))
    guide=' '.join(t.text or '' for t in root.findall('.//w:t',NS))
    for _,title in qheads:assert title in guide,f'Missing guide question: {title}'
    for s in content['slides']:assert s['speech'] in guide

manifest=json.loads((OUT/'pdf-manifest.json').read_text())
for filename,expected_pages in [('presentation.pdf',10),('appendix.pdf',4),('defense-guide.pdf',None)]:
    p=OUT/filename;data=p.read_bytes();item=manifest[filename]
    assert data.startswith(b'%PDF-') and b'%%EOF' in data[-1024:]
    assert hashlib.sha256(data).hexdigest()==item['sha256'], f'Stale/corrupted PDF: {filename}'
    assert len(data)==item['bytes'] and item['text_characters']>0
    assert item['pages']>0 and (expected_pages is None or item['pages']==expected_pages)
for filename,expected in manifest['sources'].items():
    assert hashlib.sha256((OUT/filename).read_bytes()).hexdigest()==expected, f'Re-export after changing {filename}'

for filename in ['README.md','speech.md','questions.md','rehearsal.md']:
    md=(OUT/filename).read_text()
    for target in re.findall(r'\]\(([^)]+)\)',md):
        if '://' in target or target.startswith('#'):continue
        assert (OUT/target.split('#')[0]).is_file(),f'Missing link: {filename} -> {target}'
assert (OUT/'preview.png').read_bytes().startswith(b'\x89PNG\r\n\x1a\n')
print(f'OK: 10 main +4 hidden slides; {words} words; 8:55 +1:05 reserve; '
      '35 answers; speaker notes; DOCX; PDF/source checksums; local links')
