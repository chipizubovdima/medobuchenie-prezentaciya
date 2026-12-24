# -*- coding: utf-8 -*-
"""Собирает презентацию МЕДОБУЧЕНИЕ.РФ из JSON по фирменному шаблону и проверяет её.
   python3 skripty/sborka.py slaydy.json gotovo.pptx     (нужен python-pptx)
   Пути к картинкам в JSON — от папки, где лежит сам JSON."""
import json, os, re, sys
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
R = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); E = 6350
MAKETY = {'oblozhka': 0, 'plan': 1, 'razdel': 2, 'tekst': 3, 'dve': 4, 'tri': 5, 'cifry': 6, 'foto': 7, 'tablica': 8, 'mysl': 9, 'final': 10}
# поле JSON → номер поля в макете
POLYA = {'oblozhka': {'podzagolovok': 11, 'speaker': 12, 'foto': 30}, 'plan': {'kartochki': 21}, 'razdel': {'nomer': 10, 'podzagolovok': 11},
         'tekst': {'punkty': 11, 'istochnik': 40}, 'dve': {'kartochki': 21, 'istochnik': 40}, 'tri': {'kartochki': 21, 'istochnik': 40}, 'cifry': {'kartochki': 21, 'istochnik': 40},
         'foto': {'punkty': 11, 'foto': 30}, 'tablica': {'tablica': 50, 'kartinka': 50, 'istochnik': 40}, 'mysl': {'poyasnenie': 11},
         'final': {'poyasnenie': 11, 'kontakty': 12, 'podpis_qr': 13, 'foto': 30}}
SKOLKO = {'plan': (3, 4), 'dve': (2, 2), 'tri': (3, 3), 'cifry': (1, 3)}
PO_CHISLU = {('plan', 3): 11, ('cifry', 2): 12, ('cifry', 1): 13}   # макет зависит от числа карточек
OBYAZ = {'oblozhka': ['podzagolovok', 'speaker'], 'final': ['kontakty', 'foto'], 'foto': ['foto', 'punkty'], 'tekst': ['punkty']}
osh, zam, shape_need = [], [], {}
NB = '\u00a0'
def typo(s):
    s = re.sub(r'(?<![\w])((?:в|и|к|с|о|у|на|за|по|до|от|из|не|ни|но|а|для|без|под|или)) ', lambda m: m[1]+NB, s, flags=re.I)
    s = re.sub(r'(\d) (?=\d{3}(?!\d)|₽|%|млн|тыс|руб|мск|МСК|час|мин|лет|год)', r'\1'+NB, s)
    return re.sub(r' — ', NB+'— ', s)
def vysota(paras, levels, w):
    """грубая оценка высоты текста в px: средняя ширина буквы Manrope — 0,56 кегля, жирной — 0,6"""
    h = 0
    for t, l in paras:
        px, b, before, lh = levels[min(l, len(levels)-1)]
        line, n = 0, 1
        for word in t.split(' '):
            ww = len(word)*px*(0.6 if b else 0.56)
            if line and line+ww > w: n += 1; line = 0
            line += ww+px*0.28
        h += n*px*1.3*lh/1.1 + before
    return h
def urovni(ph):
    out = []
    for l in ph._element.iter('{http://schemas.openxmlformats.org/drawingml/2006/main}lstStyle'):
        for p in l:
            d = p.find('.//{*}defRPr'); s = p.find('{*}spcBef/{*}spcPts'); k = p.find('{*}lnSpc/{*}spcPct')
            out.append((int(d.get('sz'))/50, d.get('b') == '1', int(s.get('val'))/50 if s is not None else 0, int(k.get('val'))/100000 if k is not None else 1.1))
    return out or [(36, False, 0, 1.2)]
def tekst(n, shape, lph, paras, imya):
    paras = [(typo(str(t).strip()), l) for t, l in paras if str(t).strip()]
    tf = shape.text_frame
    for i, (t, l) in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = l; p.add_run().text = t
    b = lph._element.find('.//{*}bodyPr'); pad = int(b.get('lIns') or 0)/E
    w, h = shape.width/E-2*pad, shape.height/E-2*pad
    for t, l in paras:
        px, b = urovni(lph)[min(l, len(urovni(lph))-1)][:2]
        for word in re.split(r'[ \u00a0-]', t):
            if len(word)*px*(0.6 if b else 0.56) > w: osh.append(f'слайд {n}: слово «{word}» шире поля «{imya}» — заменить более коротким')
    need = vysota(paras, urovni(lph), w)
    shape_need[(n, shape.placeholder_format.idx)] = need+2*pad
    if need > h*1.02: osh.append(f'слайд {n}: «{imya}» не помещается (нужно ≈{need:.0f} px, есть {h:.0f}) — сократить или разбить на два слайда')
def kartinka(n, slide, shape, path, cover):
    if not os.path.exists(path): osh.append(f'слайд {n}: нет файла {path}'); return
    if cover: shape.insert_picture(path); return
    x, y, w, h = shape.left, shape.top, shape.width, shape.height
    shape._element.getparent().remove(shape._element)
    pic = slide.shapes.add_picture(path, x, y); k = min(w/pic.width, h/pic.height)
    pic.width, pic.height = int(pic.width*k), int(pic.height*k); pic.left, pic.top = int(x+(w-pic.width)/2), int(y+(h-pic.height)/2)
def tablica(n, slide, shape, rows):
    x, y, w = shape.left, shape.top, shape.width; shape._element.getparent().remove(shape._element)
    if len(rows) > 7 or max(map(len, rows)) > 5: osh.append(f'слайд {n}: таблица больше 7 строк или 5 колонок — разбить')
    g = slide.shapes.add_table(len(rows), len(rows[0]), x, y, w, Emu(76*E*len(rows))); g.name = 'Таблица'; t = g.table
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = t.cell(i, j); c.fill.solid(); c.fill.fore_color.rgb = RGBColor.from_string('0069C9' if i == 0 else 'F1F8FF' if i % 2 == 0 else 'FFFFFF')
            c.margin_left = c.margin_right = Emu(24*E); c.margin_top = c.margin_bottom = Emu(14*E); c.vertical_anchor = 3
            run = c.text_frame.paragraphs[0].add_run(); run.text = typo(str(v)); f = run.font; f.size = Pt(15); f.name = 'Manrope'; f.bold = i == 0 or j == 0
            f.color.rgb = RGBColor.from_string('FFFFFF' if i == 0 else '414647')
def main(src, out):
    d = json.load(open(src, encoding='utf8')); base = os.path.dirname(os.path.abspath(src))
    prs = Presentation(f'{R}/shablon/medobuchenie-shablon.pptx'); S = d['slaydy']; prev = None
    for n, s in enumerate(S, 1):
        mk = s.get('maket')
        if mk not in MAKETY: osh.append(f'слайд {n}: нет макета «{mk}», есть {", ".join(MAKETY)}'); continue
        lay = prs.slide_layouts[PO_CHISLU.get((mk, len(s.get('kartochki', []))), MAKETY[mk])]; sl = prs.slides.add_slide(lay)
        P = {p.placeholder_format.idx: p for p in sl.placeholders}; LP = {p.placeholder_format.idx: p for p in lay.placeholders}
        for i in P: P[i].name = LP[i].name
        for k in set(s)-{'maket', 'zagolovok', 'nadzagolovok', 'zametki', 'proverit'}-set(POLYA[mk]): osh.append(f'слайд {n}: в макете «{mk}» нет поля «{k}»')
        for k in OBYAZ.get(mk, []):
            if not s.get(k): osh.append(f'слайд {n}: не заполнено «{k}»')
        z = s.get('zagolovok', '')
        if not z: osh.append(f'слайд {n}: нет заголовка')
        if mk == 'oblozhka' and not s.get('foto'):          # без фото текст идёт на всю ширину
            for i in (0, 10, 11, 12):
                b = LP[i]; P[i].left, P[i].top, P[i].width, P[i].height = b.left, b.top, Emu(1560*E), b.height
        tekst(n, P[0], LP[0], [(z, 0)], 'заголовок')
        if s.get('nadzagolovok') and mk != 'razdel': tekst(n, P[10], LP[10], [(s['nadzagolovok'], 0)], 'надзаголовок')
        for k, idx in POLYA[mk].items():
            v = s.get(k)
            if not v: continue
            if k == 'kartochki':
                lo, hi = SKOLKO[mk]
                if not lo <= len(v) <= hi: osh.append(f'слайд {n}: карточек {len(v)}, в макете «{mk}» можно {lo}–{hi}'); v = v[:hi]
                for i, c in enumerate(v):
                    if 21+i in P: tekst(n, P[21+i], LP[21+i], [(t, l) for l, t in enumerate(c)], f'карточка {i+1}')
            elif k in ('foto', 'kartinka'): kartinka(n, sl, P[idx], os.path.join(base, v), k == 'foto' and mk != 'final')
            elif k == 'tablica': tablica(n, sl, P[idx], v)
            elif isinstance(v, list): tekst(n, P[idx], LP[idx], [(t, l) if mk in ('oblozhka', 'final') else (t.lstrip('- '), int(t.startswith('- '))) for l, t in enumerate(v)], k)
            else: tekst(n, P[idx], LP[idx], [(v, 0)], k)
        if mk in ('oblozhka', 'razdel', 'mysl', 'final') and 11 in P and P[11].text_frame.text:   # пояснение — сразу под заголовком
            b, l = P[11], P[11].left; w, h = b.width, b.height
            b.left, b.top, b.width, b.height = l, Emu(P[0].top+int((shape_need.get((n, 0), 0)+36)*E)), w, h
        if s.get('zametki'): sl.notes_slide.notes_text_frame.text = s['zametki']
        else: zam.append(f'слайд {n}: нет заметок для спикера')
        for p in list(sl.placeholders):                      # пустых полей в готовом файле не остаётся
            if p.placeholder_format.type is not None and p.has_text_frame and not p.text_frame.text.strip(): p._element.getparent().remove(p._element)
        vse = json.dumps(s, ensure_ascii=False)
        if re.search(r'дистанцион', vse, re.I): osh.append(f'слайд {n}: слово «дистанционно» — писать «онлайн» или убрать формат')
        for k in ('zagolovok', 'podzagolovok', 'nadzagolovok'):
            if str(s.get(k, '')).rstrip().endswith('.'): osh.append(f'слайд {n}: точка в конце поля «{k}»')
        if mk in ('cifry', 'tablica') and not s.get('istochnik') and not all(len(c) > 2 for c in s.get('kartochki', [[]])): osh.append(f'слайд {n}: у цифр нет источника')
        if s.get('proverit'): zam.append(f'слайд {n}: ПРОВЕРИТЬ — {s["proverit"]}')
        if mk == prev and mk in ('tri', 'dve', 'tekst', 'mysl', 'razdel'): zam.append(f'слайд {n}: тот же макет, что на предыдущем слайде')
        prev = mk
    if S and S[0].get('maket') != 'oblozhka': osh.append('первый слайд должен быть обложкой')
    if S and S[-1].get('maket') != 'final': osh.append('последний слайд должен быть финалом с призывом')
    prs.core_properties.title = d.get('nazvanie', S[0].get('zagolovok', '')); prs.save(out)
    print(f'{out}: слайдов {len(S)}'); [print('ОШИБКА  ', e) for e in osh]; [print('ВНИМАНИЕ', e) for e in zam]
    sys.exit(1 if osh else 0)
if __name__ == '__main__': main(sys.argv[1], sys.argv[2])
