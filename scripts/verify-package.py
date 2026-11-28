"""Read-only audit of release ZIPs, hashes, public paths and local documentation links."""
import hashlib, json, re, zipfile
from pathlib import Path
from urllib.parse import unquote, urlsplit
from pypdf import PdfReader
from pypdf.generic import ContentStream

ROOT=Path(__file__).resolve().parents[1]
ASSETS=ROOT/'release-assets'
def sha(path):
    digest=hashlib.sha256()
    with path.open('rb') as f:
        for block in iter(lambda:f.read(1024*1024),b''): digest.update(block)
    return digest.hexdigest().upper()

for line in (ASSETS/'SHA256SUMS.txt').read_text().splitlines():
    expected,name=line.split('  ',1)
    assert sha(ASSETS/name)==expected, f'Checksum mismatch: {name}'

with zipfile.ZipFile(ASSETS/'Tracker-V3-source.zip') as z:
    names=z.namelist()
    assert not any(re.search(r'(^|/)(bin|obj|publish|dist|release-assets|artifacts|\.work|\.git)/',n) for n in names)
    assert not any(n.lower().endswith('.exe') or 'tracker-index.sqlite' in n or 'tracker-settings.json' in n for n in names)
    assert all(n in names for n in ('LICENSE','NOTICE','README.md','.gitignore','docs/Tracker-V3-User-Manual.pdf','src/Tracker/Tracker.csproj'))
    download=z.read('downloads/Tracker-V3-win-x64.zip')
    assert hashlib.sha256(download).hexdigest().upper()==sha(ASSETS/'Tracker-V3-win-x64.zip')
    for line in z.read('SOURCE-MANIFEST.sha256').decode('utf-8-sig').splitlines():
        expected,name=line.split('  ',1)
        assert hashlib.sha256(z.read(name)).hexdigest().upper()==expected, f'Source manifest mismatch: {name}'
    for n in names:
        if n.endswith(('.cs','.md','.json','.txt','.ps1','.py','.yml')) or n in ('LICENSE','NOTICE'):
            value=z.read(n).decode('utf-8-sig')
            assert not re.search(r'C:[/\\]+(?:Users[/\\]+alpha|Dropbox)',value,re.I), f'Workstation path found: {n}'
    source_count=len(names)

with zipfile.ZipFile(ASSETS/'Tracker-V3-win-x64.zip') as z:
    assert {'Tracker.exe','LICENSE.txt','NOTICE.txt','Tracker-V3-User-Manual.pdf','licenses/PdfPig-LICENSE.txt'}.issubset(z.namelist())
    with z.open('Tracker.exe') as f: actual=hashlib.file_digest(f,'sha256').hexdigest().upper()
    assert actual==sha(ASSETS/'win-x64'/'Tracker.exe')
    assert not any('tracker-settings.json' in n or 'tracker-index.sqlite' in n or n.startswith('library/') for n in z.namelist())

broken=[]
for file in ROOT.rglob('*.md'):
    relative=file.relative_to(ROOT)
    if set(relative.parts)&{'bin','obj','publish','dist','release-assets','artifacts','.work'}: continue
    for target in re.findall(r'!?\[[^\]]*\]\(([^)]+)\)',file.read_text(encoding='utf-8-sig')):
        target=target.split('#',1)[0]
        if not target or '://' in target or target.startswith('mailto:'): continue
        if not (file.parent/unquote(urlsplit(target).path)).exists(): broken.append((str(relative),target))
assert not broken, broken

reader=PdfReader(ROOT/'docs'/'Tracker-V3-User-Manual.pdf')
assert len(reader.pages)==38 and len(reader.outline)==36 and len(reader.pages[1]['/Annots'])==36
figure_report=json.loads((ROOT/'docs'/'manual-build-report.json').read_text())
scale=figure_report['points_per_pixel']
for entry,page in zip(figure_report['figure_dimensions'],reader.pages[2:]):
    matrix=None;images=[]
    for operands,operator in ContentStream(page.get_contents(),reader).operations:
        if operator==b'cm': matrix=[float(v) for v in operands]
        if operator==b'Do': images.append(matrix)
    assert len(images)==1, 'Expected one screenshot per chapter'
    width,height=entry['pixels'];matrix=images[0]
    assert abs(matrix[0]/width-scale)<1e-6 and abs(matrix[3]/height-scale)<1e-6, 'Screenshot scaling differs from common screen scale'
assert 'PolyForm Noncommercial License 1.0.0' in (ROOT/'LICENSE').read_text()
report=dict(source_archive_files=source_count,sha256_verified=True,portable_matches=True,no_private_paths=True,local_markdown_links_valid=True,pdf_pages=38,pdf_bookmarks=36,all_36_figures_screen_proportional=True)
(ROOT/'artifacts').mkdir(exist_ok=True)
(ROOT/'artifacts'/'package-audit.json').write_text(json.dumps(report,indent=2))
print(json.dumps(report,indent=2))
