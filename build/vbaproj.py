# Office-гүйгээр (AccessVBOM тохиргоогүйгээр) Word .dotm, Excel .xlam макро нэмэлт бүтээнэ.
# vbaProject.bin-ийг [MS-OVBA] (VBA project) ба [MS-CFB] (compound file) тодорхойлолтоор шууд бичнэ.
# Office файлыг нээхэд эх кодыг дахин хөрвүүлнэ (_VBA_PROJECT version 0xFFFF).
#
#   py -I build/vbaproj.py            -> dist/office/MongolBichig.dotm, MongolBichig.xlam
import io, os, random, struct, sys, uuid, zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VBA_DIR = os.path.join(ROOT, 'dist', 'vba')
OUT = os.path.join(ROOT, 'dist', 'office')
CP = 'cp1252'

# ------------------------------------------------------------------ MS-OVBA 2.4.1 compression
def _copy_token_help(d):
    bit = 4
    while (1 << bit) < d:
        bit += 1
    return bit, 0xFFFF >> bit, (0xFFFF >> bit) + 3

def compress(data: bytes) -> bytes:
    out = bytearray(b'\x01')
    for cs in range(0, len(data), 4096):
        chunk = data[cs:cs + 4096]
        body = bytearray()
        pos = 0
        while pos < len(chunk):
            flag_at = len(body)
            body.append(0)
            flags = 0
            for i in range(8):
                if pos >= len(chunk):
                    break
                bit, lmask, maxlen = _copy_token_help(pos)
                best_len = best_off = 0
                if pos > 0:
                    lo = 0
                    end = min(len(chunk), pos + maxlen)
                    for cand in range(pos - 1, lo - 1, -1):
                        n = 0
                        while pos + n < end and chunk[cand + n] == chunk[pos + n]:
                            n += 1
                        if n > best_len:
                            best_len, best_off = n, pos - cand
                            if n == maxlen:
                                break
                if best_len >= 3:
                    tok = ((best_off - 1) << (16 - bit)) | (best_len - 3)
                    body += struct.pack('<H', tok)
                    flags |= 1 << i
                    pos += best_len
                else:
                    body.append(chunk[pos])
                    pos += 1
            body[flag_at] = flags
        if len(body) + 2 <= 4098:
            out += struct.pack('<H', (len(body) + 2 - 3) | (0b011 << 12) | 0x8000) + body
        else:  # raw chunk (always 4096 bytes)
            out += struct.pack('<H', (4098 - 3) | (0b011 << 12)) + chunk.ljust(4096, b'\x00')
    return bytes(out)

def decompress(buf: bytes) -> bytes:
    assert buf[0] == 1
    out = bytearray()
    p = 1
    while p < len(buf):
        hdr = struct.unpack_from('<H', buf, p)[0]
        size = (hdr & 0x0FFF) + 3
        end = p + size
        p += 2
        start = len(out)
        if not hdr & 0x8000:
            out += buf[p:p + 4096]
            p = end
            continue
        while p < end:
            flags = buf[p]; p += 1
            for i in range(8):
                if p >= end:
                    break
                if flags >> i & 1:
                    tok = struct.unpack_from('<H', buf, p)[0]; p += 2
                    bit, lmask, _ = _copy_token_help(len(out) - start)
                    length = (tok & lmask) + 3
                    off = (tok >> (16 - bit)) + 1
                    for _ in range(length):
                        out.append(out[-off])
                else:
                    out.append(buf[p]); p += 1
    return bytes(out)

# ------------------------------------------------------------------ MS-OVBA 2.4.3 data encryption (CMG/DPB/GC)
def encrypt(data: bytes, project_id: str) -> str:
    seed = random.randrange(256)
    version = 2
    proj_key = sum(project_id.encode('ascii')) & 0xFF
    out = bytearray([seed, seed ^ version, seed ^ proj_key])
    unenc1, enc1, enc2 = proj_key, seed ^ proj_key, seed ^ version
    def push(b):
        nonlocal unenc1, enc1, enc2
        e = b ^ ((enc2 + unenc1) & 0xFF)
        out.append(e)
        enc2, enc1, unenc1 = enc1, e, b
    for _ in range((seed & 6) // 2):
        push(7)
    for b in struct.pack('<I', len(data)) + data:
        push(b)
    return out.hex().upper()

# ------------------------------------------------------------------ dir stream (MS-OVBA 2.3.4.2)
def rec(i, payload: bytes) -> bytes:
    return struct.pack('<HI', i, len(payload)) + payload

def rec_dual(i, s, ri, su=None) -> bytes:
    a = s.encode(CP)
    u = (su if su is not None else s).encode('utf-16-le')
    return struct.pack('<HI', i, len(a)) + a + struct.pack('<HI', ri, len(u)) + u

REFS = {
    'common': [
        ('VBA', r'*\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\PROGRA~1\COMMON~1\MICROS~1\VBA\VBA7.1\VBE7.DLL#Visual Basic For Applications'),
    ],
    'Word': [('Word', r'*\G{00020905-0000-0000-C000-000000000046}#8.7#0#C:\Program Files\Microsoft Office\root\Office16\MSWORD.OLB#Microsoft Word 16.0 Object Library')],
    'Excel': [('Excel', r'*\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE#Microsoft Excel 16.0 Object Library')],
    'tail': [
        ('stdole', r'*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation'),
        ('Office', r'*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.8#0#C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library'),
    ],
}

def dir_stream(project_name, host, modules):
    b = bytearray()
    b += rec(0x0001, struct.pack('<I', 3))            # SYSKIND: 64-bit Windows
    b += rec(0x0002, struct.pack('<I', 0x0409))       # LCID
    b += rec(0x0014, struct.pack('<I', 0x0409))       # LCIDINVOKE
    b += rec(0x0003, struct.pack('<H', 1252))         # CODEPAGE
    b += rec(0x0004, project_name.encode(CP))         # NAME
    b += rec_dual(0x0005, '', 0x0040)                 # DOCSTRING
    b += struct.pack('<HIHI', 0x0006, 0, 0x003D, 0)   # HELPFILEPATH (хоосон HelpFile1, HelpFile2)
    b += rec(0x0007, struct.pack('<I', 0))            # HELPCONTEXT
    b += rec(0x0008, struct.pack('<I', 0))            # LIBFLAGS
    b += struct.pack('<HIIH', 0x0009, 4, 1, 0)        # VERSION (Reserved=4, Major, Minor)
    b += rec_dual(0x000C, '', 0x003C)                 # CONSTANTS
    for name, libid in REFS['common'] + REFS[host] + REFS['tail']:
        b += rec_dual(0x0016, name, 0x003E)           # REFERENCENAME
        lib = libid.encode(CP)
        b += struct.pack('<HI', 0x000D, 4 + len(lib) + 6) + struct.pack('<I', len(lib)) + lib + struct.pack('<IH', 0, 0)
    b += rec(0x000F, struct.pack('<H', len(modules)))  # PROJECTMODULES
    b += rec(0x0013, struct.pack('<H', 0xFFFF))        # PROJECTCOOKIE
    for m in modules:
        b += rec(0x0019, m['name'].encode(CP))
        b += rec(0x0047, m['name'].encode('utf-16-le'))
        b += rec_dual(0x001A, m['name'], 0x0032)
        b += rec_dual(0x001C, '', 0x0048)
        b += rec(0x0031, struct.pack('<I', 0))         # MODULEOFFSET: source at 0
        b += rec(0x001E, struct.pack('<I', 0))
        b += rec(0x002C, struct.pack('<H', 0xFFFF))
        b += struct.pack('<HI', 0x0022 if m['doc'] else 0x0021, 0)
        b += struct.pack('<HI', 0x002B, 0)             # module terminator
    b += struct.pack('<HI', 0x0010, 0)                 # dir terminator
    return bytes(b)

# ------------------------------------------------------------------ MS-CFB writer (v3, 512-byte sectors)
FREESECT, ENDOFCHAIN, FATSECT, NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF

class Node:
    def __init__(self, name, kind, data=b'', children=None):
        self.name, self.kind, self.data, self.children = name, kind, data, children or []
        self.left = self.right = self.child = NOSTREAM
        self.start, self.size = ENDOFCHAIN, 0

def _key(n):
    return (len(n.name), n.name.upper())

def write_cfb(root_children) -> bytes:
    root = Node('Root Entry', 5, children=root_children)
    nodes = []
    def collect(n):
        n.id = len(nodes); nodes.append(n)
        for c in n.children:
            collect(c)
    collect(root)
    def tree(items):  # balanced BST of siblings, returns root id
        if not items:
            return NOSTREAM
        mid = len(items) // 2
        n = items[mid]
        n.left, n.right = tree(items[:mid]), tree(items[mid + 1:])
        return n.id
    for n in nodes:
        if n.children:
            n.child = tree(sorted(n.children, key=_key))

    sectors = []      # list of 512-byte blocks
    fat = []
    def alloc(data):
        if not data:
            return ENDOFCHAIN
        first = len(sectors)
        cnt = (len(data) + 511) // 512
        for i in range(cnt):
            sectors.append(data[i * 512:(i + 1) * 512].ljust(512, b'\x00'))
            fat.append(first + i + 1 if i < cnt - 1 else ENDOFCHAIN)
        return first

    mini = bytearray(); minifat = []
    for n in nodes:
        if n.kind != 2:
            continue
        n.size = len(n.data)
        if n.size >= 4096:
            n.start = alloc(n.data)
        else:
            first = len(mini) // 64
            cnt = (n.size + 63) // 64
            mini += n.data.ljust(cnt * 64, b'\x00')
            for i in range(cnt):
                minifat.append(first + i + 1 if i < cnt - 1 else ENDOFCHAIN)
            n.start = first if cnt else ENDOFCHAIN
    root.start = alloc(bytes(mini)); root.size = len(mini)
    mf = b''.join(struct.pack('<I', x) for x in minifat)
    mf = mf.ljust(((len(mf) + 511) // 512) * 512, b'\xff')
    minifat_start = alloc(mf) if minifat else ENDOFCHAIN
    n_minifat = len(mf) // 512 if minifat else 0

    def dirent(n):
        name = n.name.encode('utf-16-le') + b'\x00\x00'
        return (name.ljust(64, b'\x00') + struct.pack('<HBB', len(name), n.kind, 1)
                + struct.pack('<III', n.left, n.right, n.child) + b'\x00' * 16 + struct.pack('<I', 0)
                + b'\x00' * 16 + struct.pack('<IQ', n.start if n.kind != 1 else 0, n.size))
    empty = b'\x00' * 64 + struct.pack('<HBB', 0, 0, 0) + struct.pack('<III', NOSTREAM, NOSTREAM, NOSTREAM) + b'\x00' * 36 + struct.pack('<IQ', 0, 0)
    d = b''.join(dirent(n) for n in nodes)
    while len(d) % 512:
        d += empty
    dir_start = alloc(d)

    # FAT sectors (count includes themselves)
    nfat = 1
    while (len(sectors) + nfat) > nfat * 128:
        nfat += 1
    assert nfat <= 109
    fat_start = len(sectors)
    fat += [FATSECT] * nfat
    fat += [FREESECT] * (nfat * 128 - len(fat))
    fatbytes = b''.join(struct.pack('<I', x) for x in fat)
    for i in range(nfat):
        sectors.append(fatbytes[i * 512:(i + 1) * 512])

    difat = [fat_start + i for i in range(nfat)] + [FREESECT] * (109 - nfat)
    hdr = (bytes.fromhex('D0CF11E0A1B11AE1') + b'\x00' * 16 + struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6)
           + b'\x00' * 6 + struct.pack('<IIIIIIIII', 0, nfat, dir_start, 0, 4096, minifat_start, n_minifat, ENDOFCHAIN, 0)
           + b''.join(struct.pack('<I', x) for x in difat))
    assert len(hdr) == 512
    return hdr + b''.join(sectors)

# ------------------------------------------------------------------ VBA project
DOC_ATTR = {
    'ThisDocument': '0{00020906-0000-0000-C000-000000000046}',  # Word.Document ("1Normal.ThisDocument" -> "Can't find project")
    'ThisWorkbook': '0{00020819-0000-0000-C000-000000000046}',
    'Sheet1': '0{00020820-0000-0000-C000-000000000046}',
}

def doc_module(name, template):
    return ('Attribute VB_Name = "%s"\r\nAttribute VB_Base = "%s"\r\nAttribute VB_GlobalNameSpace = False\r\n'
            'Attribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n'
            'Attribute VB_TemplateDerived = %s\r\nAttribute VB_Customizable = True\r\n') % (name, DOC_ATTR[name], 'True' if template else 'False')

def vba_project(host, bas_files, project_name='MongolBichig'):
    docs = ['ThisDocument'] if host == 'Word' else ['ThisWorkbook', 'Sheet1']
    modules = [{'name': n, 'doc': True, 'src': doc_module(n, host == 'Word')} for n in docs]
    for f in bas_files:
        src = open(f, 'r', encoding='ascii', newline='').read().replace('\r\n', '\n').replace('\n', '\r\n')
        name = src.split('"')[1]
        assert src.startswith('Attribute VB_Name = "%s"' % name)
        modules.append({'name': name, 'doc': False, 'src': src})
    pid = '{%s}' % str(uuid.uuid4()).upper()
    lines = ['ID="%s"' % pid]
    lines += ['Document=%s/&H00000000' % m['name'] for m in modules if m['doc']]
    lines += ['Module=%s' % m['name'] for m in modules if not m['doc']]
    lines += ['Name="%s"' % project_name, 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              'CMG="%s"' % encrypt(struct.pack('<I', 0), pid),
              'DPB="%s"' % encrypt(b'\x00', pid),
              'GC="%s"' % encrypt(b'\xff', pid),
              '', '[Host Extender Info]', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000',
              '', '[Workspace]'] + ['%s=0, 0, 0, 0, C' % m['name'] for m in modules]
    project = ('\r\n'.join(lines) + '\r\n').encode(CP)
    wm = b''.join(m['name'].encode(CP) + b'\x00' + m['name'].encode('utf-16-le') + b'\x00\x00' for m in modules) + b'\x00\x00'
    dirc = compress(dir_stream(project_name, host, modules))
    vba_children = [Node('_VBA_PROJECT', 2, bytes([0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00])), Node('dir', 2, dirc)]
    for m in modules:
        raw = m['src'].encode(CP)
        c = compress(raw)
        assert decompress(c) == raw, m['name']
        vba_children.append(Node(m['name'], 2, c))
    return write_cfb([Node('VBA', 1, children=vba_children), Node('PROJECT', 2, project), Node('PROJECTwm', 2, wm)])

# ------------------------------------------------------------------ OOXML packages
CT_HEAD = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
           '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
           '<Default Extension="xml" ContentType="application/xml"/>'
           '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
           '<Default Extension="png" ContentType="image/png"/>')
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
R_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'
R_UI = 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility'
R_VBA = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'
R_IMG = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
R_CORE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'

def rels(items):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="%s">' % REL_NS
            + ''.join('<Relationship Id="%s" Type="%s" Target="%s"/>' % i for i in items) + '</Relationships>')

def core_xml(title):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>%s</dc:title><dc:creator>%s</dc:creator></cp:coreProperties>') % (title, title)

def package(path, main_dir, main_part, main_ct, main_xml, extra_parts, extra_ct, main_rels, vba_bin, ui_xml, icon, title):
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT_HEAD
                   + '<Override PartName="/%s/%s" ContentType="%s"/>' % (main_dir, main_part, main_ct)
                   + extra_ct
                   + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
                   + '</Types>')
        z.writestr('_rels/.rels', rels([('rId1', R_DOC, '%s/%s' % (main_dir, main_part)), ('rId2', R_UI, 'customUI/customUI14.xml'), ('rId3', R_CORE, 'docProps/core.xml')]))
        z.writestr('docProps/core.xml', core_xml(title))
        z.writestr('%s/%s' % (main_dir, main_part), main_xml)
        z.writestr('%s/_rels/%s.rels' % (main_dir, main_part), rels(main_rels + [('rIdVba', R_VBA, 'vbaProject.bin')]))
        z.writestr('%s/vbaProject.bin' % main_dir, vba_bin)
        for name, data in extra_parts:
            z.writestr(name, data)
        z.writestr('customUI/customUI14.xml', ui_xml)
        z.writestr('customUI/images/mbicon.png', icon)
        z.writestr('customUI/images/mbvert.png', open(os.path.join(ROOT, 'assets', 'icon-vertical.png'), 'rb').read())
        z.writestr('customUI/_rels/customUI14.xml.rels', rels([('mbicon', R_IMG, 'images/mbicon.png'), ('mbvert', R_IMG, 'images/mbvert.png')]))

def build_word(dst, title, icon):
    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="%s"><w:body><w:p/><w:sectPr/></w:body></w:document>' % W
    vb = vba_project('Word', [os.path.join(VBA_DIR, 'MongolBichigCore.bas'), os.path.join(VBA_DIR, 'MongolBichigWord.bas')])
    package(dst, 'word', 'document.xml', 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml', doc,
            [], '', [], vb, open(os.path.join(VBA_DIR, 'customUI-word.xml'), 'rb').read(), icon, title)

def build_excel(dst, title, icon):
    S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="%s" xmlns:r="%s"><workbookPr codeName="ThisWorkbook"/>'
          '<bookViews><workbookView/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>') % (S, R)
    sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="%s"><sheetPr codeName="Sheet1"/><sheetData/></worksheet>' % S
    styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="%s"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
              '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
              '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
              '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
              '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
              '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>') % S
    vb = vba_project('Excel', [os.path.join(VBA_DIR, 'MongolBichigCore.bas'), os.path.join(VBA_DIR, 'MongolBichigExcel.bas')])
    package(dst, 'xl', 'workbook.xml', 'application/vnd.ms-excel.addin.macroEnabled.main+xml', wb,
            [('xl/worksheets/sheet1.xml', sheet), ('xl/styles.xml', styles)],
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
            [('rId1', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet', 'worksheets/sheet1.xml'),
             ('rId2', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', 'styles.xml')],
            vb, open(os.path.join(VBA_DIR, 'customUI-excel.xml'), 'rb').read(), icon, title)

if __name__ == '__main__':
    os.makedirs(OUT, exist_ok=True)
    icon = open(os.path.join(ROOT, 'assets', 'icon-64.png'), 'rb').read()
    sample = (b'Attribute VB_Name = "T"\r\n' + b'Public Sub Hello()\r\n    MsgBox "hello hello hello"\r\nEnd Sub\r\n') * 300
    assert decompress(compress(sample)) == sample
    build_word(os.path.join(OUT, 'MongolBichig.dotm'), 'Mongol Bichig', icon)
    build_excel(os.path.join(OUT, 'MongolBichig.xlam'), 'Mongol Bichig', icon)
    for f in sorted(os.listdir(OUT)):
        print(f, os.path.getsize(os.path.join(OUT, f)))
