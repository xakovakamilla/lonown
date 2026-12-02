# Builds slides-data.js for the site from the pptx deck.
#
# Reads only the XML parts of the pptx (media is handled by build_media.sh).
# This deck was exported from Keynote, so almost all text formatting lives in
# list styles (shape lstStyle, layout and master placeholders, pPr/defRPr)
# rather than on the runs. Text styles are therefore resolved through the
# whole inheritance chain: presentation defaults or master text styles,
# master placeholder, layout placeholder, shape, paragraph, run.
#
# Usage: python3 -I tools/gen_slides.py "path/to/deck.pptx"
import json, os, posixpath, sys, zipfile
from xml.etree import ElementTree as ET

NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
R_ID = '{%s}id' % NS['r']
R_EMBED = '{%s}embed' % NS['r']


def q(tag):
    pfx, local = tag.split(':')
    return '{%s}%s' % (NS[pfx], local)


if len(sys.argv) != 2:
    sys.exit('usage: gen_slides.py deck.pptx')
PPTX = sys.argv[1]
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
z = zipfile.ZipFile(PPTX)
warnings = []


def xml(part):
    return ET.fromstring(z.read(part))


def rels_of(part):
    rp = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
    if rp not in z.namelist():
        return {}
    out = {}
    for r in xml(rp):
        t = r.get('Target')
        if t.startswith('/'):
            t = t.lstrip('/')
        else:
            t = posixpath.normpath(posixpath.join(posixpath.dirname(part), t))
        out[r.get('Id')] = t
    return out


def rel_of_type(part, suffix):
    rp = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
    for r in xml(rp):
        if r.get('Type').endswith(suffix):
            return rels_of(part)[r.get('Id')]
    return None


# ---------- presentation, master, theme ----------
PRES = 'ppt/presentation.xml'
pres = xml(PRES)
sldsz = pres.find(q('p:sldSz'))
SW, SH = int(sldsz.get('cx')), int(sldsz.get('cy'))
pres_rels = rels_of(PRES)
slide_parts = [pres_rels[s.get(R_ID)] for s in pres.find(q('p:sldIdLst'))]

theme_colors, theme_fonts = {}, {}


def load_theme(master_part):
    th = xml(rel_of_type(master_part, '/theme'))
    for el in th.find('.//' + q('a:clrScheme')):
        name = el.tag.split('}')[1]
        srgb = el.find(q('a:srgbClr'))
        sysc = el.find(q('a:sysClr'))
        if srgb is not None:
            theme_colors[name] = '#' + srgb.get('val')
        elif sysc is not None:
            theme_colors[name] = '#' + sysc.get('lastClr', '000000')
    fs = th.find('.//' + q('a:fontScheme'))
    theme_fonts['+mj-lt'] = fs.find(q('a:majorFont') + '/' + q('a:latin')).get('typeface')
    theme_fonts['+mn-lt'] = fs.find(q('a:minorFont') + '/' + q('a:latin')).get('typeface')


SCHEME_ALIAS = {'tx1': 'dk1', 'bg1': 'lt1', 'tx2': 'dk2', 'bg2': 'lt2'}


def color(fill):
    # hex color of an a:solidFill element, or None
    if fill is None:
        return None
    srgb = fill.find(q('a:srgbClr'))
    if srgb is not None:
        if len(srgb):
            warnings.append('color modifiers ignored on #' + srgb.get('val'))
        return '#' + srgb.get('val')
    sch = fill.find(q('a:schemeClr'))
    if sch is not None:
        name = SCHEME_ALIAS.get(sch.get('val'), sch.get('val'))
        return theme_colors.get(name)
    return None


# ---------- text style resolution ----------
def apply_rpr(st, rpr):
    if rpr is None:
        return
    if rpr.get('sz') is not None:
        st['sz'] = int(rpr.get('sz')) / 100
    if rpr.get('spc') is not None:
        st['spc'] = int(rpr.get('spc')) / 100
    for k in ('b', 'i'):
        if rpr.get(k) is not None:
            st[k] = rpr.get(k) in ('1', 'true')
    if rpr.get('cap') is not None:
        st['cap'] = rpr.get('cap')
    c = color(rpr.find(q('a:solidFill')))
    if c:
        st['c'] = c
    lat = rpr.find(q('a:latin'))
    if lat is not None and lat.get('typeface'):
        st['font'] = lat.get('typeface')


def spacing(el):
    pct, pts = el.find(q('a:spcPct')), el.find(q('a:spcPts'))
    if pct is not None:
        return ('pct', int(pct.get('val')) / 100000)
    if pts is not None:
        return ('pt', int(pts.get('val')) / 100)
    return None


def apply_ppr(st, ppr):
    if ppr is None:
        return
    if ppr.get('algn'):
        st['algn'] = ppr.get('algn')
    for tag, key in (('a:lnSpc', 'lnSpc'), ('a:spcBef', 'spcBef'), ('a:spcAft', 'spcAft')):
        e = ppr.find(q(tag))
        if e is not None and spacing(e):
            st[key] = spacing(e)
    if ppr.find(q('a:buNone')) is not None:
        st['bullet'] = None
    elif ppr.find(q('a:buChar')) is not None:
        st['bullet'] = ppr.find(q('a:buChar')).get('char')
    apply_rpr(st, ppr.find(q('a:defRPr')))


def level_ppr(lst, lvl):
    # the aN:lvlXpPr element of a list style for a 0-based paragraph level
    if lst is None:
        return None
    return lst.find(q('a:lvl%dpPr' % (lvl + 1)))


def ph_of(sp):
    ph = sp.find('.//' + q('p:nvPr') + '/' + q('p:ph'))
    if ph is None:
        return None
    t = ph.get('type', 'body')
    if t == 'ctrTitle':
        t = 'title'
    return {'type': t, 'idx': ph.get('idx')}


def find_ph(tree_root, ph, by_idx):
    for sp in tree_root.iter(q('p:sp')):
        other = ph_of(sp)
        if other is None:
            continue
        if by_idx and ph['idx'] is not None:
            if other['idx'] == ph['idx']:
                return sp
        elif other['type'] == ph['type']:
            return sp
    if by_idx:
        return find_ph(tree_root, ph, False)
    return None


def weight_of(typeface, bold):
    # numeric font weight from a Keynote-style face name like "TikTok Sans Light Regular"
    low = (typeface or '').lower()
    w = 400
    if 'thin' in low:
        w = 100
    elif 'extralight' in low or 'ultralight' in low:
        w = 200
    elif 'light' in low:
        w = 300
    elif 'medium' in low:
        w = 500
    elif 'semibold' in low or 'demibold' in low:
        w = 600
    elif 'black' in low or 'heavy' in low:
        w = 900
    elif 'bold' in low:
        w = 700
    # "Light Bold": the bold face of the Light style group
    if 'light' in low and ' bold' in low:
        w = 600
    if bold:
        w = min(900, w + 300)
    return w


def run_out(text, st):
    tf = st.get('font', '')
    tf = theme_fonts.get(tf, tf)
    out = {'t': text, 'sz': st.get('sz', 18), 'wt': weight_of(tf, st.get('b'))}
    if st.get('i'):
        out['i'] = 1
    if st.get('c'):
        out['c'] = st['c']
    if st.get('spc'):
        out['spc'] = st['spc']
    if st.get('cap') == 'all':
        out['cap'] = 1
    if tf:
        out['f'] = tf
    return out


def para_out(st, runs):
    out = {'runs': runs, 'sz': st.get('sz', 18)}
    if st.get('algn'):
        out['algn'] = st['algn']
    ln = st.get('lnSpc')
    if ln and ln[0] == 'pct':
        out['lh'] = round(ln[1], 4)
    elif ln:
        out['lhpt'] = ln[1]
    for key, name in (('spcBef', 'sb'), ('spcAft', 'sa')):
        v = st.get(key)
        if v and v[0] == 'pt' and v[1]:
            out[name] = v[1]
        elif v and v[0] == 'pct' and v[1]:
            out[name] = round(v[1] * st.get('sz', 18), 2)
    return out


DEF_INS = {'lIns': 91440, 'tIns': 45720, 'rIns': 91440, 'bIns': 45720}


def text_item(sp, ctx):
    tx = sp.find(q('p:txBody'))
    if tx is None:
        return None
    ph = ph_of(sp)
    master_sp = find_ph(ctx['master'], ph, False) if ph else None
    layout_sp = find_ph(ctx['layout'], ph, True) if ph else None

    # body properties: anchor and insets
    body = {'anchor': 't', 'wrap': True}
    body.update(DEF_INS)
    for src in (master_sp, layout_sp, sp):
        if src is None:
            continue
        bp = src.find('.//' + q('a:bodyPr'))
        if bp is None:
            continue
        for k in ('lIns', 'tIns', 'rIns', 'bIns'):
            if bp.get(k) is not None:
                body[k] = int(bp.get(k))
        if bp.get('anchor'):
            body['anchor'] = bp.get('anchor')
        if bp.get('wrap'):
            body['wrap'] = bp.get('wrap') != 'none'

    # geometry: the shape's own, else inherited from its placeholder
    geo = None
    for src in (sp, layout_sp, master_sp):
        if src is not None:
            geo = get_xfrm(src)
            if geo:
                break
    if not geo:
        return None

    # list style chain, lowest priority first
    if ph is None:
        base = ctx['pres_default']
    elif ph['type'] == 'title':
        base = ctx['txstyles'].find(q('p:titleStyle'))
    else:
        base = ctx['txstyles'].find(q('p:bodyStyle'))
    chain = [base]
    for src in (master_sp, layout_sp, sp):
        if src is not None:
            chain.append(src.find('.//' + q('a:lstStyle')))

    paras = []
    for p in tx.findall(q('a:p')):
        ppr = p.find(q('a:pPr'))
        lvl = int(ppr.get('lvl', 0)) if ppr is not None else 0
        st = {}
        for lst in chain:
            apply_ppr(st, level_ppr(lst, lvl))
        apply_ppr(st, ppr)
        runs = []
        for el in p:
            tag = el.tag
            if tag in (q('a:r'), q('a:fld')):
                t = el.find(q('a:t'))
                if t is None or not t.text:
                    continue
                rst = dict(st)
                apply_rpr(rst, el.find(q('a:rPr')))
                runs.append(run_out(t.text, rst))
            elif tag == q('a:br'):
                rst = dict(st)
                apply_rpr(rst, el.find(q('a:rPr')))
                runs.append(run_out('\n', rst))
        if runs:
            runs[-1]['t'] = runs[-1]['t'].rstrip(' ')
            if st.get('bullet'):
                warnings.append('bullet "%s" not rendered: %s' % (st['bullet'], runs[0]['t'][:40]))
        else:
            apply_rpr(st, p.find(q('a:endParaRPr')))
        paras.append(para_out(st, runs))
    while paras and not paras[-1]['runs']:
        paras.pop()
    if not any(r['t'].strip() for pa in paras for r in pa['runs']):
        return None
    item = {'k': 'txt', 'anchor': body['anchor'], 'wrap': body['wrap'],
            'ins': [round(body[k] / 12700, 2) for k in ('lIns', 'tIns', 'rIns', 'bIns')],
            'paras': paras}
    item.update(geo)
    fill = color(sp.find(q('p:spPr') + '/' + q('a:solidFill')))
    if fill:
        item['fill'] = fill
    return item


def get_xfrm(sp):
    xfrm = sp.find('.//' + q('a:xfrm'))
    if xfrm is None:
        return None
    off, ext = xfrm.find(q('a:off')), xfrm.find(q('a:ext'))
    if off is None or ext is None:
        return None
    d = {
        'x': round(int(off.get('x')) / SW, 5), 'y': round(int(off.get('y')) / SH, 5),
        'w': round(int(ext.get('cx')) / SW, 5), 'h': round(int(ext.get('cy')) / SH, 5),
    }
    if xfrm.get('rot'):
        d['rot'] = int(xfrm.get('rot')) / 60000
    if xfrm.get('flipH') == '1':
        d['fh'] = 1
    if xfrm.get('flipV') == '1':
        d['fv'] = 1
    return d


def background(*roots):
    for root in roots:
        bg = root.find('.//' + q('p:bg'))
        if bg is not None:
            c = color(bg.find('.//' + q('a:solidFill')))
            if c:
                return c
    return None


# ---------- media ----------
have = {d: set(os.listdir(os.path.join(ROOT, 'assets', d))) for d in ('img', 'video', 'poster')}


def media_aspect(name):
    # pixel aspect ratio of a media file inside the pptx (GIF and PNG headers, JPEG SOF)
    data = z.read('ppt/media/' + name)
    if data[:6] in (b'GIF87a', b'GIF89a'):
        w, h = int.from_bytes(data[6:8], 'little'), int.from_bytes(data[8:10], 'little')
    elif data[:8] == b'\x89PNG\r\n\x1a\n':
        w, h = int.from_bytes(data[16:20], 'big'), int.from_bytes(data[20:24], 'big')
    else:
        i, w, h = 2, 0, 0
        while i < len(data) - 9:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2):
                h = int.from_bytes(data[i + 5:i + 7], 'big')
                w = int.from_bytes(data[i + 7:i + 9], 'big')
                break
            i += 2 + int.from_bytes(data[i + 2:i + 4], 'big')
    return w / h if w and h else None


def pic_item(pic, rels):
    if pic.find('.//' + q('p:cNvPr')).get('hidden') == '1':
        return None
    blip = pic.find('.//' + q('a:blip'))
    if blip is None:
        return None
    name = posixpath.basename(rels.get(blip.get(R_EMBED), ''))
    geo = get_xfrm(pic)
    if not name or not geo:
        return None
    crop = pic.find('.//' + q('a:srcRect'))
    if crop is not None and crop.attrib:
        warnings.append('crop ignored on ' + name)
    ar = media_aspect(name)
    box = geo['w'] * SW / (geo['h'] * SH)
    if ar and abs(ar / box - 1) > 0.03:
        warnings.append('%s: media %.3f vs frame %.3f, will be cropped to fit' % (name, ar, box))
    base, ext = name.rsplit('.', 1)
    if ext.lower() == 'gif':
        if base + '.mp4' not in have['video']:
            warnings.append('no converted video for ' + name)
            return None
        item = {'k': 'vid', 'src': base, 'poster': base + '.jpg' in have['poster']}
    else:
        if name not in have['img']:
            warnings.append('no image file for ' + name)
            return None
        item = {'k': 'img', 'src': name}
    item.update(geo)
    return item


# ---------- slides ----------
slides = []
for part in slide_parts:
    root = xml(part)
    rels = rels_of(part)
    layout_part = rel_of_type(part, '/slideLayout')
    master_part = rel_of_type(layout_part, '/slideMaster')
    if not theme_colors:
        load_theme(master_part)
    layout, master = xml(layout_part), xml(master_part)
    ctx = {
        'layout': layout, 'master': master,
        'txstyles': master.find(q('p:txStyles')),
        'pres_default': pres.find(q('p:defaultTextStyle')),
    }
    items = []
    for el in root.find(q('p:cSld')).find(q('p:spTree')):
        if el.tag == q('p:pic'):
            it = pic_item(el, rels)
        elif el.tag == q('p:sp'):
            if el.find('.//' + q('p:cNvPr')).get('hidden') == '1':
                continue
            it = text_item(el, ctx)
        elif el.tag == q('p:grpSp'):
            warnings.append('group shape skipped on ' + part)
            it = None
        else:
            it = None
        if it:
            items.append(it)
    slides.append({'bg': background(root, layout, master), 'items': items})

# ---------- deck fixes ----------
def text_of(it):
    return ''.join(r['t'] for p in it['paras'] for r in p['runs'])


# Slide 4: the body text runs under the photo on its right (image11.jpeg),
# so line ends are cut off (in Keynote too). Trim the photo from the left so
# it starts after the text box; its right edge stays aligned with the photos
# below, and the text keeps the line breaks it has in the deck.
fixed = False
for s in slides:
    body = next((it for it in s['items'] if it['k'] == 'txt'
                 and text_of(it).startswith('Сцена сменяется')), None)
    photo = next((it for it in s['items'] if it.get('src') == 'image11.jpeg'), None)
    if body and photo:
        right = photo['x'] + photo['w']
        photo['x'] = round(body['x'] + body['w'] + 0.008, 5)
        photo['w'] = round(right - photo['x'], 5)
        fixed = True
if not fixed:
    warnings.append('fix for text under image11.jpeg not applied: text or photo not found')

# Spelling: the heroine is "Асенссия" (double С) in the body text and in the
# Latin title "ASENSSIA", but the slide 3 heading has a single С.
TYPOS = [('АСЕНСИИ', 'АСЕНССИИ')]
for s in slides:
    for it in s['items']:
        if it['k'] != 'txt':
            continue
        for p in it['paras']:
            for r in p['runs']:
                for old, new in TYPOS:
                    if old in r['t']:
                        r['t'] = r['t'].replace(old, new)
                        print('fix: "%s" replaced with "%s"' % (old, new))

data = {'w': SW, 'h': SH, 'slides': slides}
out_path = os.path.join(ROOT, 'slides-data.js')
with open(out_path, 'w', encoding='utf8') as f:
    f.write('var SLIDES=' + json.dumps(data, ensure_ascii=False, separators=(',', ':')) + ';\n')

print('slide size EMU: %d x %d (aspect %.3f)' % (SW, SH, SW / SH))
for n, s in enumerate(slides, 1):
    kinds = [it['k'] for it in s['items']]
    print('slide %d: bg %s, %d txt, %d img, %d vid' % (
        n, s['bg'], kinds.count('txt'), kinds.count('img'), kinds.count('vid')))
for w in warnings:
    print('WARNING:', w)
print('wrote %s, %d bytes' % (out_path, os.path.getsize(out_path)))
