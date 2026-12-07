from pathlib import Path
import sys,json,re
from docx import Document
from pypdf import PdfReader
root=Path(__file__).resolve().parents[1]
pdf=PdfReader(sys.argv[1])
def norm(t):return re.sub(r'\s+','',t).lower()
texts=[norm(p.extract_text()) for p in pdf.pages]
doc=Document(sys.argv[2] if len(sys.argv)>2 else root/'docs/Сберегатель — пояснительная записка.docx')
items=[]
for p in doc.paragraphs:
 if p.style.name not in ['Title','Heading 1','Heading 2'] or p.text.strip().upper()=='СОДЕРЖАНИЕ':continue
 title=p.text
 candidates=[i+1 for i,t in enumerate(texts) if i>=2 and norm(title) in t]
 if not candidates:raise Exception('Heading not found: '+title)
 items.append([title,candidates[0]])
(root/'docs/Содержание.json').write_text(json.dumps(items,ensure_ascii=False,indent=2),encoding='utf-8')
print('Pages:',len(pdf.pages),'TOC entries:',len(items))
