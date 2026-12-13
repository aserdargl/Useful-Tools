"""Package the existing content-control fixture without its demo HTML, image or author."""
from pathlib import Path
import re, sys, uuid, zipfile, xml.etree.ElementTree as ET
stage=Path(sys.argv[1])
app_id='8d6b780b-d648-460e-acc2-cdd0d3bb60fa'
manifest=Path('manifest.xml').read_text('utf-8')
manifest=manifest.replace('a4f9d8c2-7e31-4b5a-9c12-8f6e5d4c3b2a',app_id).replace('localhost:3000','localhost:37423').replace('support.html','index.html')
manifest=manifest.replace('İnteraktif Web Görüntüleyici','SlideWeb').replace('Interactive Web Viewer','SlideWeb')
ET.fromstring(manifest)
(stage/'manifest.xml').write_text(manifest,'utf8')
# Existing lecture slides retain their original registry reference.
legacy = manifest.replace(app_id, 'a4f9d8c2-7e31-4b5a-9c12-8f6e5d4c3b2a')
legacy = legacy.replace('DefaultValue="SlideWeb"', 'DefaultValue="SlideWeb (Eski slaytlar)"')
(stage/'legacy-manifest.xml').write_text(legacy,'utf8')
with zipfile.ZipFile('Hazir-Web-Slayti.pptx') as src:
    for mode in ('maps','photo','web','html','video','heritage'):
        with zipfile.ZipFile(stage/(mode+'.pptx'),'w',zipfile.ZIP_DEFLATED) as out:
            for part in src.namelist():
                data=src.read(part)
                if part=='ppt/webextensions/webextension1.xml':
                    doc=ET.fromstring(data)
                    doc.set('id','{'+str(uuid.uuid4())+'}')
                    doc.find('{*}reference').set('id',app_id)
                    settings=doc.find('{*}properties')
                    tag=settings[0].tag
                    settings.clear()
                    ET.SubElement(settings,tag,{'name':'panoburg_tool','value':'"'+mode+'"'})
                    data=ET.tostring(doc,encoding='utf-8',xml_declaration=True)
                elif part=='ppt/media/image1.png':
                    data=Path('assets/icon-80.png').read_bytes()
                elif part=='docProps/core.xml':
                    data=re.sub(b'<cp:lastModifiedBy>.*?</cp:lastModifiedBy>',b'',data)
                if part.endswith(('.rels','.xml')): ET.fromstring(data)
                out.writestr(part,data)
