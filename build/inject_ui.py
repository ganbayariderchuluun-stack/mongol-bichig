# Office файлд (.dotm/.xlam) туузны customUI14.xml болон дүрс оруулна.
# py -I build/inject_ui.py <файл> <customUI.xml> <icon.png>
import os, sys, zipfile

src, ui_xml, png = sys.argv[1:4]
tmp = src + '.tmp'
REL_UI = 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility'
with zipfile.ZipFile(src) as zi, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
    for item in zi.infolist():
        if item.filename.startswith('customUI/'):
            continue
        data = zi.read(item.filename)
        if item.filename == '_rels/.rels':
            s = data.decode('utf-8')
            if REL_UI not in s:
                s = s.replace('</Relationships>', '<Relationship Id="mbCustomUI" Type="%s" Target="customUI/customUI14.xml"/></Relationships>' % REL_UI)
            data = s.encode('utf-8')
        elif item.filename == '[Content_Types].xml':
            s = data.decode('utf-8')
            if 'Extension="png"' not in s:
                s = s.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default ', 1)
            data = s.encode('utf-8')
        zo.writestr(item, data)
    zo.writestr('customUI/customUI14.xml', open(ui_xml, 'rb').read())
    zo.writestr('customUI/images/mbicon.png', open(png, 'rb').read())
    zo.writestr('customUI/_rels/customUI14.xml.rels',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="mbicon" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/mbicon.png"/>'
                '</Relationships>')
os.replace(tmp, src)
print('customUI ->', os.path.basename(src))
