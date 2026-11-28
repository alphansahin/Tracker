"""Build the illustrated Markdown/PDF manual from one editable content file."""
import io, json, re
from pathlib import Path
from xml.sax.saxutils import escape
from PIL import Image as PILImage
from pypdf import PdfReader
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfgen.canvas import Canvas
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image, Table, TableStyle, PageBreak

ROOT=Path(__file__).resolve().parents[1]
DOCS=ROOT/'docs'; IMAGES=DOCS/'images'; FIGURES=IMAGES/'figures'
FIGURES.mkdir(exist_ok=True)
DATA=json.loads((DOCS/'manual-content.json').read_text(encoding='utf-8'))
SECTIONS=DATA['sections']; PAGE_W,PAGE_H=A4; WIDTH=PAGE_W-72; HEIGHT=PAGE_H-96
NAVY=colors.HexColor('#203a58'); TEAL=colors.HexColor('#117f86'); ORANGE=colors.HexColor('#d47d30'); GRAY=colors.HexColor('#52616c')
styles=getSampleStyleSheet()
styles.add(ParagraphStyle(name='TitleX',fontName='Helvetica-Bold',fontSize=24,leading=29,textColor=NAVY,spaceAfter=14))
styles.add(ParagraphStyle(name='BodyX',fontName='Helvetica',fontSize=10,leading=14,spaceAfter=8,textColor=colors.HexColor('#263746')))
styles.add(ParagraphStyle(name='StepX',parent=styles['BodyX'],leftIndent=15,firstLineIndent=-15,spaceAfter=5))
styles.add(ParagraphStyle(name='CaptionX',fontName='Helvetica-Oblique',fontSize=8.5,leading=11,textColor=GRAY,spaceAfter=12))
styles.add(ParagraphStyle(name='NoteX',fontName='Helvetica',fontSize=9,leading=12,textColor=NAVY))
styles.add(ParagraphStyle(name='TableX',fontName='Helvetica',fontSize=9,leading=12,textColor=NAVY))
styles.add(ParagraphStyle(name='TocX',fontName='Helvetica',fontSize=9.7,leading=13,textColor=NAVY))

def text(s):
    for a,b in {'\u2011':'-','\u2013':'-','\u2014':'-','\u2019':"'",'\u2018':"'",'\u201c':'"','\u201d':'"','\u2026':'...'}.items(): s=s.replace(a,b)
    return escape(s)

def para(s,style='BodyX'): return Paragraph(text(s),styles[style])

def figure(section,index):
    original=IMAGES/section['image']
    if not original.exists(): raise FileNotFoundError(original)
    # Show complete windows at a common pixel-to-page scale. Keyboard reference
    # pages retain their control-strip crops, at that same scale (never enlarged).
    crop=section.get('crop') if index in (34,35) else None
    with PILImage.open(original) as image:
        if crop: image=image.crop(tuple(crop))
        target=FIGURES/f'{index:02d}.png';image.save(target)
        w,h=image.size
    return target,w,h

class ManualDoc(SimpleDocTemplate):
    def afterFlowable(self,flowable):
        if hasattr(flowable,'section_key'):
            self.canv.bookmarkPage(flowable.section_key)
            self.canv.addOutlineEntry(flowable.section_title,flowable.section_key,0,False)

def furniture(canvas,doc):
    canvas.saveState()
    if doc.page>1:
        canvas.setFont('Helvetica-Bold',8);canvas.setFillColor(TEAL);canvas.drawString(36,PAGE_H-27,'TRACKER V3  /  ILLUSTRATED USER MANUAL')
        canvas.setStrokeColor(ORANGE);canvas.setLineWidth(1.1);canvas.line(36,PAGE_H-35,PAGE_W-36,PAGE_H-35)
    canvas.setFont('Helvetica',8);canvas.setFillColor(GRAY)
    canvas.drawString(36,23,'Alphan Sahin  |  28 November 2026')
    canvas.drawRightString(PAGE_W-36,23,str(doc.page))
    canvas.restoreState()

def note(s):
    t=Table([[para(s,'NoteX')]],colWidths=[WIDTH]);t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1),colors.HexColor('#edf5f5')),('BOX',(0,0),(-1,-1),0.4,colors.HexColor('#c8dedf')),
        ('LEFTPADDING',(0,0),(-1,-1),10),('RIGHTPADDING',(0,0),(-1,-1),10),('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8)]));return t

def measure(items):
    total=0
    for f in items:
        _,h=f.wrap(WIDTH,HEIGHT)
        total+=h+f.getSpaceBefore()+f.getSpaceAfter()
    return total

story=[]
story += [Spacer(1,25),Paragraph('Tracker V3',ParagraphStyle('Cover',fontName='Helvetica-Bold',fontSize=44,leading=50,textColor=NAVY)),Spacer(1,8),Paragraph('Illustrated user manual',ParagraphStyle('Sub',fontName='Helvetica',fontSize=22,leading=28,textColor=TEAL)),Spacer(1,24)]
story.append(Image(str(IMAGES/'tracker-icon.png'),width=240,height=240))
story += [Spacer(1,23),para('Find the right document. Keep its context. Connect your projects.'),Spacer(1,10),para('Windows 10/11 x64 | Portable JSON library | 36 practical chapters'),para('Created by Alphan Sahin\nDevelopment assistance: OpenAI Codex'),Spacer(1,18),note('Publication snapshot: 28 November 2026. Source-available under PolyForm Noncommercial 1.0.0. Examples are fictional; screenshots render real Tracker controls with illustrative portable paths.'),PageBreak()]

story.append(Paragraph('Contents',styles['TitleX']))
story.append(para('Choose a task below or use the PDF bookmarks. Windows keep their screen proportions and relative sizes at one consistent figure scale. Keyboard reference pages use control-strip crops at the same scale. Full-resolution originals are included in docs/images.'))
toc=[]
for i in range(18):
    row=[]
    for j in (i,i+18):
        sec=SECTIONS[j];row.append(Paragraph(f'<link href="#chapter-{j+1:02d}" color="#203a58">{j+1:02d}  {text(sec["title"])} <font color="#117f86"> / {j+3}</font></link>',styles['TocX']))
    toc.append(row)
toc_table=Table(toc,colWidths=[WIDTH/2,WIDTH/2]);toc_table.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'TOP'),('TOPPADDING',(0,0),(-1,-1),7),('BOTTOMPADDING',(0,0),(-1,-1),7),('LEFTPADDING',(0,0),(-1,-1),0),('RIGHTPADDING',(0,0),(-1,-1),15)]));story.append(toc_table);story.append(PageBreak())

markdown=['# Tracker V3 - illustrated user manual','','28 November 2026. Created by Alphan Sahin; development assistance: OpenAI Codex.','','[Download the PDF](Tracker-V3-User-Manual.pdf). Screenshots use synthetic examples and normalized display paths. Window figures retain their native aspect ratios and relative screen sizes at one consistent scale. The project is source-available for permitted noncommercial use under [PolyForm Noncommercial 1.0.0](../LICENSE).','']
chapters=[]
figure_scale=WIDTH/1320
for i,s in enumerate(SECTIONS,1):
    target,iw,ih=figure(s,i)
    heading=Paragraph(f'{i:02d}  {text(s["title"])}',styles['TitleX']);heading.section_key=f'chapter-{i:02d}';heading.section_title=f'{i:02d} {s["title"]}'
    im=Image(str(target),width=iw*figure_scale,height=ih*figure_scale);im.hAlign='CENTER'
    items=[heading,im,Spacer(1,6),para(f'Figure {i:02d}. '+s['title']+'. Real Tracker V3 controls; demonstration data.','CaptionX')]
    items += [para(p) for p in s['paragraphs']]
    for n,step in enumerate(s.get('steps',[]),1): items.append(para(f'{n}. {step}','StepX'))
    if s.get('table'):
        cells=[[para(cell,'TableX') for cell in row] for row in s['table']]
        t=Table(cells,colWidths=[WIDTH*0.47,WIDTH*0.53],repeatRows=1)
        t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#dcebec')),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#f4f7f9')]),('VALIGN',(0,0),(-1,-1),'TOP'),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('LINEBELOW',(0,0),(-1,0),0.5,TEAL)]));items += [Spacer(1,6),t]
    if s.get('note'): items += [Spacer(1,7),note(s['note'])]
    text_height=measure(items)-im.drawHeight
    allowed_scale=(HEIGHT-18-text_height)/ih
    if allowed_scale<=0: raise RuntimeError(f'Chapter {i} text needs another page.')
    figure_scale=min(figure_scale,allowed_scale)
    chapters.append((items,im,iw,ih))
    markdown_width=round(iw*760/1320)
    markdown += [f'## {i:02d}. {s["title"]}','',f'<img src="images/figures/{i:02d}.png" width="{markdown_width}" alt="{escape(s["title"], {chr(34): "&quot;"})}">','',f'[Full screenshot](images/{s["image"]})','']+sum(([p,''] for p in s['paragraphs']),[])
    markdown += [f'{n}. {step}' for n,step in enumerate(s.get('steps',[]),1)]
    if s.get('table'):
        markdown += ['','| '+' | '.join(s['table'][0])+' |','|---|---|']+['| '+' | '.join(row)+' |' for row in s['table'][1:]]
    if s.get('note'): markdown += ['','> '+s['note']]
    markdown += ['']

figure_sizes=[]
for i,(items,im,pixel_width,pixel_height) in enumerate(chapters,1):
    im.drawWidth=pixel_width*figure_scale;im.drawHeight=pixel_height*figure_scale
    figure_sizes.append(dict(figure=i,pixels=[pixel_width,pixel_height],points=[round(im.drawWidth,4),round(im.drawHeight,4)]))
    story.extend(items)
    if i<len(chapters): story.append(PageBreak())

pdf=DOCS/'Tracker-V3-User-Manual.pdf'
doc=ManualDoc(str(pdf),pagesize=A4,leftMargin=36,rightMargin=36,topMargin=51,bottomMargin=45,title='Tracker V3 - Illustrated User Manual',author='Alphan Sahin',subject='Portable libraries, Active Folders, indexed filters, additions, Undo, recordings, settings and recovery',pageCompression=1)
doc.build(story,onFirstPage=furniture,onLaterPages=furniture)
(DOCS/'Tracker-V3-User-Manual.md').write_text('\n'.join(markdown),encoding='utf-8')
reader=PdfReader(str(pdf));expected=len(SECTIONS)+2
if len(reader.pages)!=expected: raise RuntimeError(f'Expected {expected} pages; got {len(reader.pages)}. Inspect layout overflow.')
for i,s in enumerate(SECTIONS):
    page_text=reader.pages[i+2].extract_text()
    if s['title'] not in page_text: raise RuntimeError(f'Missing/misplaced chapter {i+1}: '+s['title'])
    if '\ufffd' in page_text or '\u25a0' in page_text: raise RuntimeError(f'Unrendered character on page {i+3}')
report=dict(pages=len(reader.pages),chapters=len(SECTIONS),figures=len(SECTIONS),bookmark_count=len(reader.outline),source='docs/manual-content.json',pdf_bytes=pdf.stat().st_size,figure_policy='screen-proportional: one common scale, no per-figure enlargement or distortion',points_per_pixel=figure_scale,figure_dimensions=figure_sizes)
(DOCS/'manual-build-report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({k:v for k,v in report.items() if k!='figure_dimensions'},indent=2))
