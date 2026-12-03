from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree

root=Path(__file__).resolve().parents[1]
qa=root/'docs/qa/presentation'
P='http://schemas.openxmlformats.org/presentationml/2006/main'
with ZipFile(qa/'candidate.pptx') as source, ZipFile(qa/'transitions.pptx','w',ZIP_DEFLATED) as out:
    for item in source.infolist():
        data=source.read(item.filename)
        if item.filename.startswith('ppt/slides/slide') and item.filename.endswith('.xml'):
            xml=etree.fromstring(data)
            tr=etree.Element('{'+P+'}transition',spd='med',advClick='1')
            etree.SubElement(tr,'{'+P+'}fade')
            # OOXML order: cSld, clrMapOvr, transition, timing, extLst.
            index=next((i for i,x in enumerate(xml) if etree.QName(x).localname in ('timing','extLst')),len(xml))
            xml.insert(index,tr)
            data=etree.tostring(xml,xml_declaration=True,encoding='UTF-8',standalone=True)
        out.writestr(item,data)
print('Added fade transitions to all 10 slides')
