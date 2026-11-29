#!/usr/bin/env python3
"""Split locally exported PDFs, render previews and record verified PDF metadata."""
import argparse
import hashlib
import json
import re
import shutil
from pathlib import Path
import pymupdf as fitz
from PIL import Image, ImageDraw, ImageFont

ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'docs'/'defense'


def digest(p):return hashlib.sha256(p.read_bytes()).hexdigest()


def main():
    ap=argparse.ArgumentParser()
    ap.add_argument('--export-dir',type=Path,required=True)
    ap.add_argument('--preview-dir',type=Path,default=Path('/tmp/rv_defense_preview'))
    args=ap.parse_args();args.preview_dir.mkdir(parents=True,exist_ok=True)
    src=fitz.open(args.export_dir/'presentation-full.pdf')
    assert len(src)==14, f'Expected 14 visible slides in export, got {len(src)}'
    for filename,start,end in [('presentation.pdf',0,9),('appendix.pdf',10,13)]:
        out=fitz.open();out.insert_pdf(src,from_page=start,to_page=end)
        out.save(OUT/filename,garbage=4,deflate=True)
        out.close()
    shutil.copyfile(args.export_dir/'defense-guide.pdf',OUT/'defense-guide.pdf')
    thumbs=[]
    for i,page in enumerate(src):
        pix=page.get_pixmap(matrix=fitz.Matrix(1.5,1.5),alpha=False)
        p=args.preview_dir/f'slide-{i+1:02d}.png';pix.save(p)
        im=Image.open(p).convert('RGB');im.thumbnail((640,360));thumbs.append(im)
    for name,images,cols in [('preview.png',thumbs[:10],2),('appendix-preview.png',thumbs[10:],2)]:
        rows=(len(images)+cols-1)//cols
        contact=Image.new('RGB',(cols*660,rows*398),(224,231,228))
        draw=ImageDraw.Draw(contact)
        for j,im in enumerate(images):
            x=(j%cols)*660+10;y=(j//cols)*398+28
            contact.paste(im,(x,y));draw.text((x,y-20),str(j+1 if name=='preview.png' else j+11),fill=(20,38,56))
        path=OUT/name if name=='preview.png' else args.preview_dir/name
        contact.save(path)
    manifest={}
    for name in ['presentation.pdf','appendix.pdf','defense-guide.pdf']:
        p=OUT/name;doc=fitz.open(p)
        texts=[page.get_text() for page in doc]
        assert all(t.strip() for t in texts), f'Empty PDF page: {name}'
        outside=[]
        for i,page in enumerate(doc):
            for b in page.get_text('dict')['blocks']:
                for ln in b.get('lines',[]):
                    for span in ln['spans']:
                        x0,y0,x1,y1=span['bbox']
                        if x0 < -1 or y0 < -1 or x1>page.rect.width+1 or y1>page.rect.height+1:
                            outside.append((i+1,span['text']))
        assert not outside,(name,outside)
        manifest[name]={'pages':len(doc),'sha256':digest(p),'bytes':p.stat().st_size,
                        'text_characters':sum(len(t) for t in texts)}
        print(name,manifest[name]['pages'],'pages',manifest[name]['text_characters'],'text characters')
        if name=='defense-guide.pdf':
            for i in [0,1,2,len(doc)-1]:
                doc[i].get_pixmap(matrix=fitz.Matrix(1.2,1.2),alpha=False).save(args.preview_dir/f'guide-{i+1:02d}.png')
        doc.close()
    # Record source identity to catch stale exports after a later deck/text change.
    manifest['sources']={name:digest(OUT/name) for name in ['presentation.pptx','defense-guide.docx','content.json','questions.md','rehearsal.md','speech.md']}
    (OUT/'pdf-manifest.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2)+'\n')
    print('PDF text is present and stays inside page bounds; preview and source checksums written.')


if __name__=='__main__':main()
