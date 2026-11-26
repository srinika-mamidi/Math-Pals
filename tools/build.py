#!/usr/bin/env python3
"""Build the Math Pals app from the PowerPoint.

Usage: python tools/build.py slides/MATH_SLIDES.pptx site/

What it does:
  1. Reads every slide, its text and its speaker notes.
  2. Matches each slide to app/questions.json by its text (a "fingerprint"),
     so existing questions survive when you add, remove or reorder slides.
  3. Reads extra questions/lessons written in speaker notes (see README).
  4. Draws every slide as a picture with LibreOffice (GIFs removed and laid on
     top so they still move; on question slides the answer is hidden first).
  5. Writes site/index.html (+ site/s/*.jpg, site/g/*.gif).
"""
import sys, os, re, json, shutil, zipfile, hashlib, subprocess, tempfile
from lxml import etree
from PIL import Image, ImageSequence

NS = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


# ---------- reading the deck ----------
def rels_of(path):
    """Map rId -> target for a .rels file."""
    out = {}
    if not os.path.exists(path):
        return out
    for m in re.finditer(r'<Relationship [^>]*>', open(path, encoding='utf8').read()):
        s = m.group(0)
        i = re.search(r'Id="([^"]+)"', s); t = re.search(r'Target="([^"]+)"', s)
        if i and t:
            out[i.group(1)] = t.group(1)
    return out


def slide_order(x):
    pres = open(f'{x}/ppt/presentation.xml', encoding='utf8').read()
    rm = rels_of(f'{x}/ppt/_rels/presentation.xml.rels')
    return [os.path.basename(rm[r]) for r in re.findall(r'<p:sldId [^>]*r:id="(rId\d+)"', pres)]


def slide_size(x):
    pres = open(f'{x}/ppt/presentation.xml', encoding='utf8').read()
    tag = re.search(r'<p:sldSz[^>]*>', pres).group(0)
    return int(re.search(r'cx="(\d+)"', tag).group(1)), int(re.search(r'cy="(\d+)"', tag).group(1))


def norm_text(t):
    return re.sub(r'[^a-z0-9]+', ' ', t.lower()).strip()


def read_slide(x, fn):
    root = etree.parse(f'{x}/ppt/slides/{fn}').getroot()
    text = ' '.join(root.xpath('//p:cSld//a:t/text()', namespaces=NS))
    rel = rels_of(f'{x}/ppt/slides/_rels/{fn}.rels')
    imgs = sorted(hashlib.sha1(open(os.path.normpath(f'{x}/ppt/slides/{t}'), 'rb').read()).hexdigest()[:10]
                  for t in rel.values() if '/media/' in t and os.path.exists(os.path.normpath(f'{x}/ppt/slides/{t}')))
    notes = ''
    for t in rel.values():
        if 'notesSlide' in t:
            nr = etree.parse(os.path.normpath(f'{x}/ppt/slides/{t}')).getroot()
            for sp in nr.xpath('//p:sp', namespaces=NS):
                if sp.xpath('.//p:ph[@type="body"]', namespaces=NS):
                    notes = '\n'.join(''.join(p.xpath('.//a:t/text()', namespaces=NS)) for p in sp.xpath('.//a:p', namespaces=NS))
    nt = norm_text(text)
    base = nt if nt else 'img:' + ','.join(imgs)
    return {'text': text, 'notes': notes.strip(), 'fp': hashlib.sha1(base.encode()).hexdigest()[:12]}


def keyed(slides):
    """Give each slide a key 'fingerprint#n' (n counts repeats of identical slides)."""
    seen = {}
    for s in slides:
        seen[s['fp']] = seen.get(s['fp'], 0) + 1
        s['key'] = f"{s['fp']}#{seen[s['fp']]}"
    return slides


# ---------- questions from speaker notes ----------
def parse_notes(notes):
    """Lines like  LESSON: / SKIP / HIDE: / Q: / A: / OPTIONS: / WHY:  (see README)."""
    out = {'lesson': None, 'skip': False, 'hide': [], 'q': []}
    cur = None
    for raw in notes.splitlines():
        line = raw.strip()
        if not line:
            continue
        m = re.match(r'^(LESSON|SKIP|HIDE|Q|A|OPTIONS|WHY|HINT)\s*:?\s*(.*)$', line, re.I)
        if not m:
            if cur is not None and cur.get('_last'):
                cur[cur['_last']] += ' ' + line
            continue
        k, v = m.group(1).upper(), m.group(2).strip()
        if k == 'LESSON':
            t, _, sub = v.partition('|'); out['lesson'] = {'t': t.strip() or 'New lesson', 'sub': sub.strip()}
        elif k == 'SKIP':
            out['skip'] = True
        elif k == 'HIDE':
            out['hide'].append('r:' + v)
        elif k == 'Q':
            cur = {'q': v, '_last': 'q'}; out['q'].append(cur)
        elif cur is not None:
            key = {'A': 'a', 'OPTIONS': 'opts', 'WHY': 'exp', 'HINT': 'hint'}[k]
            cur[key] = v; cur['_last'] = key
    items = []
    for c in out['q']:
        opts = [o.strip() for o in c.get('opts', '').split('|') if o.strip()]
        a = c.get('a', '').strip()
        item = {'q': c['q']}
        if c.get('hint'):
            item['hint'] = c['hint']
        if opts:
            low = [o.lower() for o in opts]
            if a and a.lower() in low:
                item.update(t='choice', opts=opts, ans=low.index(a.lower()),
                            exp=c.get('exp') or f'The answer is {opts[low.index(a.lower())]}.')
                if all(len(o) <= 4 for o in opts):
                    item['big'] = 1
            else:
                item.update(t='wyr', opts=opts)
        else:
            nums = re.findall(r'\d[\d,]*', a)
            if not nums:
                print(f'  ! skipped a note question with no number answer and no OPTIONS: {c["q"][:50]}')
                continue
            vals = [int(n.replace(',', '')) for n in nums]
            if len(vals) == 1:
                rows = [['Answer:', {'ans': vals[0]}]]
            else:
                row = []
                for i, v in enumerate(vals):
                    if i: row.append(':' if ':' in a else ',')
                    row.append({'ans': v})
                rows = [row]
            item.update(t='fill', rows=rows, exp=c.get('exp') or f'The answer is {a}.')
        items.append(item)
    out['q'] = items
    return out


# ---------- drawing the slides ----------
def strip_and_write(x, order, hides, out_dir, variant, W, H):
    """Copy the deck, remove GIF pictures (and hidden answers for 'start'), return GIF positions."""
    d = f'{out_dir}/{variant}'
    shutil.rmtree(d, ignore_errors=True); shutil.copytree(x, d)
    gifs = {}
    for idx, fn in enumerate(order, 1):
        p = f'{d}/ppt/slides/{fn}'
        rel = rels_of(f'{x}/ppt/slides/_rels/{fn}.rels')
        t = etree.parse(p); root = t.getroot()
        hide = set(map(str, hides.get(idx, []))) if variant == 'start' else set()
        if hide:
            for r in root.xpath('//a:r', namespaces=NS):
                if ('r:' + ''.join(r.xpath('./a:t/text()', namespaces=NS)).strip()) in hide:
                    r.getparent().remove(r)
        for el in root.xpath('//p:cSld/p:spTree/*[p:nvSpPr or p:nvPicPr or p:nvGrpSpPr or p:nvGraphicFramePr or p:nvCxnSpPr]', namespaces=NS):
            cid = (el.xpath('./*[1]/p:cNvPr/@id', namespaces=NS) or [None])[0]
            blips = el.xpath('.//a:blip/@r:embed', namespaces=NS)
            target = rel.get(blips[0], '') if blips else ''
            if el.tag.endswith('}pic') and target.lower().endswith('.gif'):
                off = el.find('.//a:xfrm/a:off', NS); ext = el.find('.//a:xfrm/a:ext', NS)
                if off is not None and ext is not None:
                    gifs.setdefault(idx, []).append([os.path.basename(target),
                        round(int(off.get('x')) / W * 100, 2), round(int(off.get('y')) / H * 100, 2),
                        round(int(ext.get('cx')) / W * 100, 2), round(int(ext.get('cy')) / H * 100, 2)])
                el.getparent().remove(el); continue
            if cid in hide:
                el.getparent().remove(el)
        for tm in root.xpath('//p:timing', namespaces=NS):
            tm.getparent().remove(tm)
        t.write(p, xml_declaration=True, encoding='UTF-8', standalone=True)
    z = f'{out_dir}/{variant}.pptx'
    with zipfile.ZipFile(z, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.write(f'{d}/[Content_Types].xml', '[Content_Types].xml')
        for r, _, fs in os.walk(d):
            for f in fs:
                full = os.path.join(r, f); arc = os.path.relpath(full, d)
                if arc != '[Content_Types].xml':
                    zf.write(full, arc)
    return z, gifs


def render(pptx, out_dir, prefix, pages, dest):
    """pptx -> pdf -> one JPG per wanted page."""
    subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', out_dir, pptx],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=1800)
    pdf = os.path.join(out_dir, os.path.basename(pptx)[:-5] + '.pdf')
    tmp = os.path.join(out_dir, 'png_' + prefix); os.makedirs(tmp, exist_ok=True)
    subprocess.run(['pdftoppm', '-jpeg', '-jpegopt', 'quality=72', '-scale-to-x', '1100', '-scale-to-y', '-1', pdf, f'{tmp}/p'], check=True)
    files = sorted(os.listdir(tmp), key=lambda f: int(re.findall(r'\d+', f)[-1]))
    for i, f in enumerate(files, 1):
        if pages is None or i in pages:
            shutil.move(f'{tmp}/{f}', f'{dest}/{prefix}{i}.jpg')


def shrink_gif(src, dst, width_pct):
    im = Image.open(src); tw = max(60, int(width_pct / 100 * 1000))
    if im.width <= tw:
        shutil.copy(src, dst); return
    r = tw / im.width; frames = []; durs = []
    for fr in ImageSequence.Iterator(im):
        durs.append(fr.info.get('duration', im.info.get('duration', 80)) or 80)
        frames.append(fr.convert('RGBA').resize((tw, max(1, int(fr.height * r))), Image.LANCZOS))
    frames[0].save(dst, save_all=True, append_images=frames[1:], duration=durs, loop=0, disposal=2, optimize=True)


# ---------- main ----------
def main(pptx, site):
    cfg = json.load(open(f'{ROOT}/app/questions.json', encoding='utf8'))
    work = tempfile.mkdtemp(prefix='mathpals_')
    x = f'{work}/x'
    with zipfile.ZipFile(pptx) as z:
        z.extractall(x)
    order = slide_order(x); W, H = slide_size(x)
    slides = keyed([read_slide(x, fn) for fn in order])
    print(f'{len(slides)} slides')

    starts = {l['start']: l for l in cfg['lessons']}
    skip = set(cfg.get('skip', []))
    lessons, cur, hides, matched = [], None, {}, 0
    for n, s in enumerate(slides, 1):
        note = parse_notes(s['notes'])
        conf = cfg['slides'].get(s['key'], {})
        if note['lesson']:
            cur = {'t': note['lesson']['t'], 'sub': note['lesson']['sub'], 's': []}; lessons.append(cur)
        elif s['key'] in starts:
            cur = {'t': starts[s['key']]['t'], 'sub': starts[s['key']]['sub'], 's': []}; lessons.append(cur)
        if note['skip'] or (s['key'] in skip and not note['q']):
            continue
        if cur is None:
            cur = {'t': 'Math', 'sub': '', 's': []}; lessons.append(cur)
        qs = note['q'] or conf.get('q', [])
        if s['key'] in cfg['slides'] or s['key'] in starts or s['key'] in skip:
            matched += 1
        elif note['q'] or note['lesson']:
            pass
        h = (conf.get('hide', []) if not note['q'] else []) + note['hide']
        if h and qs:
            hides[n] = h
        if qs:
            cur['s'] += [dict(q, n=n) for q in qs]
        else:
            cur['s'].append({'n': n, 't': 'view'})
    lessons = [l for l in lessons if l['s']]
    print(f'{sum(1 for l in lessons for i in l["s"] if i["t"] != "view")} questions')
    print(f'{len(lessons)} lessons, {sum(len(l["s"]) for l in lessons)} steps, {len(hides)} slides with hidden answers')

    shutil.rmtree(site, ignore_errors=True); os.makedirs(f'{site}/s'); os.makedirs(f'{site}/g')
    full, gifs = strip_and_write(x, order, hides, work, 'full', W, H)
    render(full, work, '', None, f'{site}/s')
    if hides:
        start, _ = strip_and_write(x, order, hides, work, 'start', W, H)
        render(start, work, 'q', set(hides), f'{site}/s')
    widest = {}
    for v in gifs.values():
        for f, _, _, w, _ in v:
            widest[f] = max(widest.get(f, 0), w)
    for f, w in widest.items():
        shrink_gif(f'{x}/ppt/media/{f}', f'{site}/g/{f}', w)

    data = {'lessons': lessons, 'gifs': {str(k): v for k, v in gifs.items()}, 'qs': sorted(hides),
            'ratio': round(W / H, 4)}
    html = open(f'{ROOT}/app/template.html', encoding='utf8').read()
    html = html.replace('__DATA__', json.dumps(data, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/'))
    open(f'{site}/index.html', 'w', encoding='utf8').write(html)
    shutil.rmtree(work, ignore_errors=True)
    print('done ->', site)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
