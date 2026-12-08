from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as E
p=Path(__file__).resolve().parents[1]/'论文梳理与六部分核心观点.xlsx'
import subprocess,sys
subprocess.run([sys.executable,'/home/pc108/.codex/plugins/cache/openai-primary-runtime/spreadsheets/26.1201.11735/skills/spreadsheets/container_tools/set_default_font.py',str(p),'--font','Noto Sans CJK SC','--middle','--print-output','六部分核心观点','--print-repeat-headers','论文梳理!7:7','--print-repeat-labels','论文梳理!B:B'],check=True)
M='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';P='http://schemas.openxmlformats.org/package/2006/relationships'
E.register_namespace('',M);E.register_namespace('r',R)
with ZipFile(p) as z: parts={name:z.read(name) for name in z.namelist()}
root=E.fromstring(parts['xl/worksheets/sheet1.xml'])
links=root.find('{'+M+'}hyperlinks')
if links is None:
    links=E.Element('{'+M+'}hyperlinks')
    tags=['printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst']
    target=next((child for child in root if child.tag.split('}')[-1] in tags),None)
    if target is None:root.append(links)
    else:root.insert(list(root).index(target),links)
for old in list(links):
    if old.get('ref')=='C12':links.remove(old)
E.SubElement(links,'{'+M+'}hyperlink',{'ref':'C12','{'+R+'}id':'rIdPaperSource'})
parts['xl/worksheets/sheet1.xml']=E.tostring(root,encoding='utf-8',xml_declaration=True)
relpath='xl/worksheets/_rels/sheet1.xml.rels'
rels=E.fromstring(parts[relpath]) if relpath in parts else E.Element('{'+P+'}Relationships')
for old in list(rels):
    if old.get('Id')=='rIdPaperSource':rels.remove(old)
E.SubElement(rels,'{'+P+'}Relationship',{'Id':'rIdPaperSource','Type':R+'/hyperlink','Target':'https://arxiv.org/pdf/1105.1186v1','TargetMode':'External'})
parts[relpath]=E.tostring(rels,encoding='utf-8',xml_declaration=True)
with ZipFile(p,'w',ZIP_DEFLATED) as z:
    for name,buf in parts.items():z.writestr(name,buf)
print('Native source hyperlink added')
