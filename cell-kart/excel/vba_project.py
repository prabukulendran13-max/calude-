"""Write a source-only VBA project (vbaProject.bin) for an .xlsm file.

Implements just enough of [MS-CFB] (compound file) and [MS-OVBA] (VBA project
storage) for Excel to open the project and compile it from source:

* _VBA_PROJECT carries version 0xFFFF and no performance cache, so the host
  recompiles every module from its source on load.
* Module streams hold only compressed source (MODULEOFFSET = 0).
* The PROJECT stream's CMG/DPB/GC values use the spec's data encryption with
  "not protected", "no password" and "visible".
"""
import os
import struct
import uuid

ENDOFCHAIN = 0xFFFFFFFE
FREESECT = 0xFFFFFFFF
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF


# --------------------------------------------------------------------------
# MS-OVBA 2.4.1 compression
# --------------------------------------------------------------------------
def _copy_token_help(diff):
    bit_count = 4
    while (1 << bit_count) < diff:
        bit_count += 1
    length_mask = 0xFFFF >> bit_count
    return bit_count, length_mask, length_mask + 3


def _compress_chunk(data, start, end):
    out = bytearray()
    cur = start
    table = {}
    while cur < end:
        flag_pos = len(out)
        out.append(0)
        flags = 0
        for bit in range(8):
            if cur >= end:
                break
            diff = cur - start
            best_len, best_off = 0, 0
            if diff > 0:
                bit_count, _, max_len = _copy_token_help(diff)
                max_off = 1 << bit_count
                key = bytes(data[cur:cur + 3])
                if len(key) == 3:
                    for cand in reversed(table.get(key, [])[-48:]):
                        off = cur - cand
                        if off > max_off or off > diff:
                            continue
                        n = 0
                        limit = min(max_len, end - cur)
                        while n < limit and data[cand + n] == data[cur + n]:
                            n += 1
                        if n > best_len:
                            best_len, best_off = n, off
                            if n == limit:
                                break
            if best_len >= 3:
                bit_count, _, _ = _copy_token_help(diff)
                token = ((best_off - 1) << (16 - bit_count)) | (best_len - 3)
                out += struct.pack('<H', token)
                flags |= 1 << bit
                step = best_len
            else:
                out.append(data[cur])
                step = 1
            for p in range(cur, cur + step):
                k = bytes(data[p:p + 3])
                if len(k) == 3:
                    table.setdefault(k, []).append(p)
            cur += step
        out[flag_pos] = flags
    return bytes(out)


def ovba_compress(data):
    data = bytes(data)
    out = bytearray(b'\x01')
    pos = 0
    while pos < len(data):
        end = min(pos + 4096, len(data))
        body = _compress_chunk(data, pos, end)
        if len(body) > 4096:
            raise ValueError('chunk did not compress; raw chunks are not supported here')
        header = (len(body) + 2 - 3) | (0b011 << 12) | 0x8000
        out += struct.pack('<H', header) + body
        pos = end
    return bytes(out)


# --------------------------------------------------------------------------
# MS-OVBA 2.4.3 data encryption (for CMG / DPB / GC)
# --------------------------------------------------------------------------
def ovba_encrypt(data, project_id, seed=0x2D):
    proj_key = sum(project_id.encode('latin1')) & 0xFF
    version = 2
    out = bytearray([seed, seed ^ version, seed ^ proj_key])
    unenc1, enc1, enc2 = proj_key, seed ^ proj_key, seed ^ version
    ignored = (seed & 6) // 2
    stream = bytes(ignored) + struct.pack('<I', len(data)) + bytes(data)
    for b in stream:
        e = b ^ ((enc2 + unenc1) & 0xFF)
        out.append(e)
        enc2, enc1, unenc1 = enc1, e, b
    return out.hex().upper()


def ovba_decrypt(hexstr):
    d = bytes.fromhex(hexstr)
    seed, venc, penc = d[0], d[1], d[2]
    version, proj_key = seed ^ venc, seed ^ penc
    unenc1, enc1, enc2 = proj_key, penc, venc
    plain = bytearray()
    for e in d[3:]:
        b = e ^ ((enc2 + unenc1) & 0xFF)
        plain.append(b)
        enc2, enc1, unenc1 = enc1, e, b
    ignored = (seed & 6) // 2
    n = struct.unpack_from('<I', plain, ignored)[0]
    return version, proj_key, bytes(plain[ignored + 4:ignored + 4 + n])


# --------------------------------------------------------------------------
# dir stream records
# --------------------------------------------------------------------------
def _rec(rid, data=b''):
    return struct.pack('<HI', rid, len(data)) + data


def _u16(s):
    return s.encode('utf-16-le')


def _ref(name, libid):
    lib = libid.encode('latin1')
    reg = struct.pack('<I', len(lib)) + lib + struct.pack('<IH', 0, 0)
    return _rec(0x16, name.encode('latin1')) + _rec(0x3E, _u16(name)) + _rec(0x0D, reg)


def build_dir(modules, codepage=1252):
    d = bytearray()
    d += _rec(0x01, struct.pack('<I', 1))          # SYSKIND: Win32
    d += _rec(0x02, struct.pack('<I', 0x409))      # LCID
    d += _rec(0x14, struct.pack('<I', 0x409))      # LCIDINVOKE
    d += _rec(0x03, struct.pack('<H', codepage))   # CODEPAGE
    d += _rec(0x04, b'VBAProject')                 # NAME
    d += _rec(0x05, b'') + _rec(0x40, b'')         # DOCSTRING (+unicode)
    d += _rec(0x06, b'') + _rec(0x3D, b'')         # HELPFILEPATH (+second)
    d += _rec(0x07, struct.pack('<I', 0))          # HELPCONTEXT
    d += _rec(0x08, struct.pack('<I', 0))          # LIBFLAGS
    d += struct.pack('<HIIH', 0x09, 4, 0x52671F51, 0x0020)  # VERSION
    d += _rec(0x0C, b'') + _rec(0x3C, b'')         # CONSTANTS (+unicode)
    d += _ref('stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#'
              'C:\\Windows\\System32\\stdole2.tlb#OLE Automation')
    d += _rec(0x0F, struct.pack('<H', len(modules)))
    d += _rec(0x13, struct.pack('<H', 0xFFFF))     # PROJECTCOOKIE
    for m in modules:
        n = m['name']
        d += _rec(0x19, n.encode('latin1')) + _rec(0x47, _u16(n))
        d += _rec(0x1A, n.encode('latin1')) + _rec(0x32, _u16(n))
        d += _rec(0x1C, b'') + _rec(0x48, b'')
        d += _rec(0x31, struct.pack('<I', 0))      # MODULEOFFSET: source starts at 0
        d += _rec(0x1E, struct.pack('<I', 0))      # HELPCONTEXT
        d += _rec(0x2C, struct.pack('<H', 0xFFFF)) # MODULECOOKIE
        d += _rec(0x22 if m['document'] else 0x21)
        d += struct.pack('<HI', 0x2B, 0)           # module terminator
    d += struct.pack('<HI', 0x10, 0)               # dir terminator
    return bytes(d)


# --------------------------------------------------------------------------
# MS-CFB writer (version 3, 512-byte sectors)
# --------------------------------------------------------------------------
def _cfb_key(name):
    return (len(name), name.upper())


class _Entry:
    def __init__(self, name, kind, data=b''):
        self.name, self.kind, self.data = name, kind, data
        self.children = []
        self.left = self.right = self.child = NOSTREAM
        self.start, self.size, self.sid = ENDOFCHAIN, 0, 0


def _build_tree(entries):
    if not entries:
        return NOSTREAM
    entries = sorted(entries, key=lambda e: _cfb_key(e.name))
    mid = len(entries) // 2
    root = entries[mid]
    root.left = _build_tree(entries[:mid])
    root.right = _build_tree(entries[mid + 1:])
    return root.sid


def write_cfb(tree):
    """tree: dict name -> bytes (stream) or dict (storage)."""
    root = _Entry('Root Entry', 5)
    flat = [root]

    def add(parent, node):
        for name, val in node.items():
            e = _Entry(name, 1 if isinstance(val, dict) else 2, b'' if isinstance(val, dict) else val)
            e.sid = len(flat)
            flat.append(e)
            parent.children.append(e)
            if isinstance(val, dict):
                add(e, val)
    add(root, tree)
    for e in flat:
        e.child = _build_tree(e.children)

    SS, MSS, CUT = 512, 64, 4096
    mini = bytearray()
    minifat = []
    for e in flat:
        if e.kind == 2 and len(e.data) < CUT:
            e.size = len(e.data)
            if e.size == 0:
                e.start = ENDOFCHAIN
                continue
            n = (e.size + MSS - 1) // MSS
            e.start = len(minifat)
            minifat += [len(minifat) + i + 1 for i in range(n - 1)] + [ENDOFCHAIN]
            mini += e.data + bytes(n * MSS - e.size)

    sectors = []   # list of 512-byte blobs, FAT filled later
    fat = []

    def alloc(blob):
        n = max(1, (len(blob) + SS - 1) // SS)
        first = len(sectors)
        blob = blob + bytes(n * SS - len(blob))
        for i in range(n):
            sectors.append(blob[i * SS:(i + 1) * SS])
            fat.append(first + i + 1 if i < n - 1 else ENDOFCHAIN)
        return first

    for e in flat:
        if e.kind == 2 and len(e.data) >= CUT:
            e.size = len(e.data)
            e.start = alloc(e.data)
    if mini:
        root.start, root.size = alloc(bytes(mini)), len(mini)
    minifat_start, n_minifat = ENDOFCHAIN, 0
    if minifat:
        mf = b''.join(struct.pack('<I', v) for v in minifat)
        minifat_start = alloc(mf)
        n_minifat = (len(mf) + SS - 1) // SS

    def dirent(e):
        name = _u16(e.name) + b'\x00\x00'
        b = name + bytes(64 - len(name))
        b += struct.pack('<HBB', len(name), e.kind, 1)
        b += struct.pack('<III', e.left, e.right, e.child)
        b += bytes(16) + struct.pack('<I', 0) + bytes(16)
        b += struct.pack('<IQ', e.start if (e.kind != 1) else 0, e.size)
        return b
    dirblob = b''.join(dirent(e) for e in flat)
    while len(dirblob) % SS:
        dirblob += bytes(64) + struct.pack('<HBB', 0, 0, 0) + struct.pack('<III', NOSTREAM, NOSTREAM, NOSTREAM) + bytes(48)
    dir_start = alloc(dirblob)

    # FAT sectors themselves
    n_fat = 1
    while True:
        total = len(sectors) + n_fat
        if (total + 127) // 128 <= n_fat:
            break
        n_fat += 1
    fat_start = len(sectors)
    fat += [FATSECT] * n_fat
    while len(fat) % 128:
        fat.append(FREESECT)
    fatblob = b''.join(struct.pack('<I', v) for v in fat)
    for i in range(n_fat):
        sectors.append(fatblob[i * SS:(i + 1) * SS])
    if n_fat > 109:
        raise ValueError('file too large for header-only DIFAT')

    hdr = bytearray()
    hdr += bytes.fromhex('D0CF11E0A1B11AE1') + bytes(16)
    hdr += struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
    hdr += struct.pack('<IIIIIIIII', 0, n_fat, dir_start, 0, CUT, minifat_start, n_minifat, ENDOFCHAIN, 0)
    difat = [fat_start + i for i in range(n_fat)] + [FREESECT] * (109 - n_fat)
    hdr += b''.join(struct.pack('<I', v) for v in difat)
    assert len(hdr) == 512
    return bytes(hdr) + b''.join(sectors)


# --------------------------------------------------------------------------
# VBA project
# --------------------------------------------------------------------------
DOC_ATTRS = ('Attribute VB_Name = "{name}"\r\n'
             'Attribute VB_Base = "{base}"\r\n'
             'Attribute VB_GlobalNameSpace = False\r\n'
             'Attribute VB_Creatable = False\r\n'
             'Attribute VB_PredeclaredId = True\r\n'
             'Attribute VB_Exposed = True\r\n'
             'Attribute VB_TemplateDerived = False\r\n'
             'Attribute VB_Customizable = True\r\n')
WORKBOOK_BASE = '0{00020819-0000-0000-C000-000000000046}'
SHEET_BASE = '0{00020820-0000-0000-C000-000000000046}'


def build_vba_project(workbook_code, sheets, std_modules, project_guid=None):
    """workbook_code: VBA body for ThisWorkbook (no header).
    sheets: list of (codeName, body). std_modules: list of (name, full source incl. Attribute VB_Name)."""
    def norm(s):
        s = s.replace('\r\n', '\n').replace('\n', '\r\n')
        s.encode('cp1252')  # raises if a module has characters outside the code page
        return s
    modules = [{'name': 'ThisWorkbook', 'document': True,
                'src': DOC_ATTRS.format(name='ThisWorkbook', base=WORKBOOK_BASE) + norm(workbook_code)}]
    for name, body in sheets:
        modules.append({'name': name, 'document': True,
                        'src': DOC_ATTRS.format(name=name, base=SHEET_BASE) + norm(body)})
    for name, src in std_modules:
        modules.append({'name': name, 'document': False, 'src': norm(src)})

    pid = '{' + str(project_guid or uuid.uuid4()).upper() + '}'
    lines = ['ID="%s"' % pid]
    for m in modules:
        lines.append(('Document=%s/&H00000000' % m['name']) if m['document'] else ('Module=%s' % m['name']))
    lines += ['Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              'CMG="%s"' % ovba_encrypt(struct.pack('<I', 0), pid, 0x3B),
              'DPB="%s"' % ovba_encrypt(b'\x00', pid, 0x5D),
              'GC="%s"' % ovba_encrypt(b'\xFF', pid, 0x71),
              '', '[Host Extender Info]',
              '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000',
              '', '[Workspace]']
    for m in modules:
        lines.append('%s=0, 0, 0, 0, C' % m['name'])
    project = ('\r\n'.join(lines) + '\r\n').encode('cp1252')

    wm = bytearray()
    for m in modules:
        wm += m['name'].encode('latin1') + b'\x00' + _u16(m['name']) + b'\x00\x00'
    wm += b'\x00\x00'

    vba = {'_VBA_PROJECT': struct.pack('<HHBH', 0x61CC, 0xFFFF, 0, 0),
           'dir': ovba_compress(build_dir(modules))}
    for m in modules:
        vba[m['name']] = ovba_compress(m['src'].encode('cp1252'))
    return write_cfb({'PROJECT': project, 'PROJECTwm': bytes(wm), 'VBA': vba})


if __name__ == '__main__':
    import sys
    ref = sys.argv[1] if len(sys.argv) > 1 else None
    # self-checks: compression round trip and encryption against a reference project
    from oletools.olevba import decompress_stream
    sample = (open(__file__, 'rb').read() * 3)
    assert bytes(decompress_stream(bytearray(ovba_compress(sample)))) == sample
    print('compression round trip ok, ratio %.2f' % (len(ovba_compress(sample)) / len(sample)))
    if ref:
        import olefile
        f = olefile.OleFileIO(ref)
        proj = f.openstream('PROJECT').read().decode('latin1')
        props = dict(l.split('=', 1) for l in proj.splitlines() if '=' in l and not l.startswith('&'))
        pid = props['ID'].strip('"')
        for k in ('CMG', 'DPB', 'GC'):
            v, key, data = ovba_decrypt(props[k].strip('"'))
            print(k, 'version', v, 'projkey ok' if key == (sum(pid.encode()) & 0xFF) else 'projkey MISMATCH', data.hex())
    pid = '{' + str(uuid.uuid4()).upper() + '}'
    for data in (b'\x00\x00\x00\x00', b'\x00', b'\xff'):
        assert ovba_decrypt(ovba_encrypt(data, pid, 0x3B))[2] == data
    print('encryption round trip ok')
