from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree

src='output/cyber_resilience_zero_trust_bo_sung.pptx'
dst='output/Zero_Trust_20_slide_ONLYOFFICE.pptx'
with ZipFile(src) as zin, ZipFile(dst,'w',ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data=zin.read(item.filename)
        if item.filename=='ppt/presentation.xml':
            old=etree.fromstring(data)
            root=etree.Element(old.tag, nsmap={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'})
            root.attrib.update(old.attrib)
            for child in old: root.append(child)
            etree.cleanup_namespaces(root, top_nsmap={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'})
            data=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        zout.writestr(item,data)
print(dst)
