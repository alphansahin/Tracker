"""Generate only synthetic, redistributable examples. Requires reportlab."""
import argparse, json, uuid
from pathlib import Path
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

parser = argparse.ArgumentParser(description='Create a new fictional Tracker example library.')
parser.add_argument('--output', type=Path, default=Path(__file__).resolve().parents[1])
LIBRARY = parser.parse_args().output.resolve()
SOURCES = LIBRARY / 'import-sources'

def pdf(path, title, author='Demo Research Group'):
    path.parent.mkdir(parents=True, exist_ok=True)
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setTitle(title); c.setAuthor(author)
    for page in range(1, 6):
        c.setFont('Helvetica-Bold', 20); c.drawString(44, 778, title[:48])
        c.setFont('Helvetica', 11); c.drawString(44, 750, author)
        for i, line in enumerate([
            'Tracker V3 demonstration material - fictional and safe to redistribute.',
            f'Page {page} of 5. Research year: 2026. Venue: Demo Research Notes.',
            'Wireless network design connects measurement, theory and project decisions.',
            'Keywords: wireless, network, radio, MIMO, evaluation, reproducibility.',
            'Abstract: store relevant details alongside the original publication.',
            'This example contains selectable text for PDF autofill demonstrations.',
        ]): c.drawString(44, 710-i*24, line)
        c.showPage()
    c.save()

def record(category, title, details, review='1', score='', attachment='pdf'):
    folder = LIBRARY / category / '20261128'; folder.mkdir(parents=True, exist_ok=True)
    name = title.replace(' ', '_') + '.' + attachment
    if attachment == 'pdf': pdf(folder/name, title)
    else: (folder/name).write_text(details, encoding='utf-8')
    r = dict(Id=uuid.uuid5(uuid.NAMESPACE_URL, 'tracker-demo/'+category+'/'+title).hex,
             Source='Internet' if category != 'chronicles' else 'Demo User', Date='20261128',
             Title=title, Author='Demo Research Group' if attachment=='pdf' else 'Demo User',
             Venue='Demo Research Notes', Year='2026', Details=details, Extension=attachment,
             Score=score, Review=review, Category=category, Attachment=name,
             OriginalFilename=name, PendingAttachmentSource='', AddedVia='Single',
             Deleted=False, PermanentlyDeleted=False)
    (folder/(name+'.tracker.json')).write_text(json.dumps(dict(Version=1,Records=[r]),indent=2),encoding='utf-8')

def node(title, keywords=(), children=()):
    return dict(Id=uuid.uuid5(uuid.NAMESPACE_URL,'tracker-folder/'+title).hex,Title=title,
                Expanded=True,KeywordsExpanded=True,Keywords=list(keywords),Children=list(children))

def main():
    if LIBRARY.exists() and any(LIBRARY.iterdir()):
        raise SystemExit('A Tracker library already exists here. Choose a new --output folder; nothing was overwritten.')
    SOURCES.mkdir(parents=True,exist_ok=True)
    for title, terms, review, score in [
        ('Reliable Wireless Networks','wireless network radio reliability evaluation','4','92'),
        ('Practical MIMO Receivers','MIMO wireless receiver experiments','3','85'),
        ('Network Measurement Methods','network measurement statistics reproducibility','2','75'),
        ('A Guide to Project Notes','projects notes organisation workflow','1',''),
        ('Radio Hardware Evaluation','radio hardware evaluation testbed wireless','1',''),
        ('Knowledge Graph Fundamentals','knowledge graph metadata connected documents','2','80'),
        ('Adaptive Signal Processing','signal processing adaptive filters communications','4','90'),
        ('Reproducible Research Workflows','reproducibility methods software experiments','3','84')]:
        record('documents',title,terms,review,score)
    record('chronicles','Experiment journal','Objective: compare two receiver designs.\nResult: save measured assumptions with results.',attachment='txt')
    record('chronicles','Weekly project review','Review open questions; choose next measurements.',attachment='txt')
    record('cabinets','Receiver configuration','Sample rate: 44100\nProject: wireless testbed\nArchive this configuration.',attachment='txt')
    record('cabinets','Laboratory checklist','Network measurements, equipment settings and calibration checklist.',attachment='txt')
    tree = dict(Version=1,Roots=[node('Projects',['wireless; MIMO'],children=[node('Wireless systems',['wireless, network; MIMO'],[node('Receiver experiments',['MIMO','receiver'])]),node('Knowledge organisation',['knowledge; metadata'])]),node('Methods',['measurement; reproducibility']),node('Reading list',['radio; signal'])])
    (LIBRARY/'active-folders.tracker-map.json').write_text(json.dumps(tree,indent=2),encoding='utf-8')
    pdf(SOURCES/'wireless-demo.pdf','Wireless Design Field Notes')
    pdf(SOURCES/'networks-demo.pdf','Network Evaluation Handbook')
    (SOURCES/'equipment-checklist.txt').write_text('Fictional equipment checklist\nWireless lab setup\nNo personal information.',encoding='utf-8')
    print('Created 12 synthetic library records and 3 import sources.')

if __name__ == '__main__': main()
