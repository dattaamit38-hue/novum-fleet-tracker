"""Extract the operations table from an Outlook .msg update email into JSON.

Usage: python3 -I tools/ops_from_msg.py "LATAM operations Update.msg" data/ops_YYYY-MM-DD.json

Reads the .msg (Compound File), decompresses the RTF body, recovers the HTML table and writes one
record per table row with the column headers as keys. Standard library only.
"""
import json, re, struct, sys
from html.parser import HTMLParser


def cfb_streams(data):
    hdr = data[:512]
    ssz = 1 << struct.unpack_from('<H', hdr, 30)[0]; mssz = 1 << struct.unpack_from('<H', hdr, 32)[0]
    nfat = struct.unpack_from('<I', hdr, 44)[0]; dir_start = struct.unpack_from('<I', hdr, 48)[0]
    mini_cut = struct.unpack_from('<I', hdr, 56)[0]; minifat_start = struct.unpack_from('<I', hdr, 60)[0]
    difat_start, ndifat = struct.unpack_from('<II', hdr, 68)
    sec = lambda n: data[512 + n * ssz: 512 + (n + 1) * ssz]
    difat = list(struct.unpack_from('<109I', hdr, 76)); d = difat_start
    for _ in range(ndifat):
        vals = struct.unpack_from('<%dI' % (ssz // 4), sec(d)); difat += vals[:-1]; d = vals[-1]
    fat = []
    for f in difat[:nfat]: fat += struct.unpack_from('<%dI' % (ssz // 4), sec(f))
    def chain(start, table):
        r = []
        while start < 0xFFFFFFFA and len(r) < 10 ** 6: r.append(start); start = table[start]
        return r
    read = lambda start: b''.join(sec(s) for s in chain(start, fat))
    dirs = read(dir_start); ents = []
    for i in range(len(dirs) // 128):
        e = dirs[i * 128:(i + 1) * 128]; nl = struct.unpack_from('<H', e, 64)[0]
        left, right, child = struct.unpack_from('<III', e, 68); start, size = struct.unpack_from('<IQ', e, 116)
        ents.append(dict(name=e[:max(0, nl - 2)].decode('utf-16le', 'replace'), typ=e[66], left=left, right=right,
                         child=child, start=start, size=size))
    ministream = read(ents[0]['start']); minifat = []
    for s in chain(minifat_start, fat): minifat += struct.unpack_from('<%dI' % (ssz // 4), sec(s))
    def stream(e):
        if e['size'] < mini_cut:
            return b''.join(ministream[m * mssz:(m + 1) * mssz] for m in chain(e['start'], minifat))[:e['size']]
        return read(e['start'])[:e['size']]
    out = {}
    def walk(i, path):
        if i == 0xFFFFFFFF: return
        e = ents[i]; walk(e['left'], path); walk(e['right'], path)
        if e['typ'] == 2: out[path + e['name']] = stream(e)
        elif e['typ'] == 1: walk(e['child'], path + e['name'] + '/')
    walk(ents[0]['child'], '')
    return out


PRE = (b"{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript "
       b"\\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par "
       b"\\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx")


def lzfu(src):
    csize, rsize, magic, crc = struct.unpack_from('<IIII', src, 0)
    if magic == 0x414c454d: return src[16:16 + rsize]
    buf = bytearray(4096); buf[:len(PRE)] = PRE; wp = len(PRE); out = bytearray(); i = 16
    while i < len(src) and len(out) < rsize:
        flags = src[i]; i += 1
        for b in range(8):
            if i >= len(src) or len(out) >= rsize: break
            if flags & (1 << b):
                ref = (src[i] << 8) | src[i + 1]; i += 2; off, ln = ref >> 4, (ref & 0xF) + 2
                if off == wp: i = len(src); break
                for k in range(ln):
                    c = buf[(off + k) % 4096]; out.append(c); buf[wp] = c; wp = (wp + 1) % 4096
            else:
                c = src[i]; i += 1; out.append(c); buf[wp] = c; wp = (wp + 1) % 4096
    return bytes(out)


def rtf_to_html(r):
    out = []; stack = [dict(tag=False, sup=False, skip=False)]; star = False; uc = 0
    tok = re.compile(r'\\([a-zA-Z]+)(-?\d+)? ?|\\\'([0-9a-fA-F]{2})|\\(.)|([{}])|([^\\{}\r\n]+)|[\r\n]+')
    for m in tok.finditer(r):
        st = stack[-1]; word, num, hexv, sym, brace, text = m.groups()
        emit = (st['tag'] or not st['sup']) and not st['skip']
        if brace == '{': stack.append(dict(st)); continue
        if brace == '}':
            if len(stack) > 1: stack.pop()
            continue
        if word:
            if word == 'htmltag': st['tag'] = True; st['skip'] = False
            elif star and not st['tag']: st['skip'] = True
            elif word == 'htmlrtf': st['sup'] = (num != '0')
            elif word in ('fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'mhtmltag'): st['skip'] = True
            elif emit and word in ('par', 'line'): out.append('\n')
            elif emit and word == 'tab': out.append('\t')
            elif emit and word == 'u': v = int(num); out.append(chr(v + 65536 if v < 0 else v)); uc = 1
            star = False; continue
        if sym:
            if sym == '*': star = True; continue
            if emit and sym in '\\{}': out.append(sym)
            continue
        if hexv:
            if uc: uc -= 1; continue
            if emit: out.append(bytes([int(hexv, 16)]).decode('cp1252', 'replace'))
            continue
        if text and emit:
            if uc: text = text[1:]; uc = 0
            out.append(text)
    return ''.join(out)


class Table(HTMLParser):
    def __init__(s):
        super().__init__(); s.rows = []; s.row = None; s.cell = None; s.span = 1
    def handle_starttag(s, t, a):
        if t == 'tr': s.row = []
        elif t in ('td', 'th') and s.row is not None: s.cell = []; s.span = int(dict(a).get('colspan', '1') or 1)
        elif t == 'br' and s.cell is not None: s.cell.append('\n')
    def handle_endtag(s, t):
        if t in ('td', 'th') and s.cell is not None:
            txt = re.sub(r'[ \t\u00a0]+', ' ', ''.join(s.cell))
            s.row.append('\n'.join(l.strip() for l in txt.split('\n') if l.strip())); s.row += [''] * (s.span - 1); s.cell = None
        elif t == 'tr' and s.row is not None: s.rows.append(s.row); s.row = None
        elif t == 'p' and s.cell is not None: s.cell.append('\n')
    def handle_data(s, d):
        if s.cell is not None: s.cell.append(d)


def main():
    streams = cfb_streams(open(sys.argv[1], 'rb').read())
    subject = streams.get('__substg1.0_0037001F', b'').decode('utf-16le', 'replace')
    html = rtf_to_html(lzfu(streams['__substg1.0_10090102']).decode('latin-1'))
    t = Table(); t.feed(html)
    rows = [r for r in t.rows if any(c.strip() for c in r)]
    head = rows[0]; seen = {}; keys = []
    for h in head:   # the table has two NOR columns: loading NOR, then discharge NOR
        k = h.strip(); seen[k] = seen.get(k, 0) + 1; keys.append(k if seen[k] == 1 else f"{k} {seen[k]}")
    recs = [dict(zip(keys, r)) for r in rows[1:]]
    json.dump(dict(subject=subject, rows=recs), open(sys.argv[2], 'w'), indent=1, ensure_ascii=False)
    print(f"{subject}: {len(recs)} rows -> {sys.argv[2]}")


if __name__ == '__main__':
    main()
