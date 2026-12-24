# -*- coding: utf-8 -*-
"""Создаёт shablon/medobuchenie-shablon.pptx: тема, мастер и 14 макетов бренда. Запускать только при смене дизайна."""
import os, re
from lxml import etree
from pptx import Presentation
from pptx.util import Emu
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.parts.slide import SlideLayoutPart
R = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
E = 6350                                  # 1 px макета 1920×1080 = 6350 EMU = 0,5 pt
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
BLUE, DEEP, SKY, INK, NIGHT, NIGHT2, TINT, WHITE, GREY = ('0080F5','0069C9','2999FF','414647','161C22','232B33','F1F8FF','FFFFFF','5F6D79')
_id = [100]
def nid(): _id[0] += 1; return _id[0]
def fill(c): return f'<a:solidFill><a:srgbClr val="{c}"/></a:solidFill>' if c else '<a:noFill/>'
def xfrm(x, y, w, h): return f'<a:xfrm><a:off x="{x*E}" y="{y*E}"/><a:ext cx="{w*E}" cy="{h*E}"/></a:xfrm>'
def lvl(n, px, bold, color, before=0, bullet=False, lh=110):
    ind = 'marL="279400" indent="-279400"' if bullet else 'marL="0" indent="0"'
    bu = f'<a:buClr><a:srgbClr val="{BLUE}"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="•"/>' if bullet else '<a:buNone/>'
    return (f'<a:lvl{n}pPr {ind} algn="l"><a:lnSpc><a:spcPct val="{lh*1000}"/></a:lnSpc><a:spcBef><a:spcPts val="{before*50}"/></a:spcBef>{bu}'
            f'<a:defRPr sz="{px*50}" b="{int(bold)}">{fill(color)}<a:latin typeface="Manrope"/><a:ea typeface="Manrope"/><a:cs typeface="Manrope"/></a:defRPr></a:lvl{n}pPr>')
def ph(name, idx, box, levels, hint, typ='body', bg=None, pad=0, anchor='t', r=24):
    x, y, w, h = box
    geom = f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {int(r/min(w,h)*100000)}"/></a:avLst></a:prstGeom>' if (bg or typ=='pic') else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    p = pad*E
    t = f'type="{typ}"' if typ else ''
    i = '' if typ == 'title' else f'idx="{idx}"'
    ls = ''.join(lvl(n+1, *l) if isinstance(l, tuple) else lvl(n+1, **l) for n, l in enumerate(levels))
    hints = ''.join(f'<a:p><a:pPr lvl="{n}"/><a:r><a:rPr lang="ru-RU"/><a:t>{s}</a:t></a:r></a:p>' for n, s in enumerate(hint))
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph {t} {i}/></p:nvPr></p:nvSpPr>'
            f'<p:spPr>{xfrm(*box)}{geom}{fill(bg)}</p:spPr><p:txBody><a:bodyPr lIns="{p}" tIns="{p}" rIns="{p}" bIns="{p}" anchor="{anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle>{ls}</a:lstStyle>{hints}</p:txBody></p:sp>')
def rect(box, c, r=0): return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="Фон блока"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>{xfrm(*box)}<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {int(r/min(box[2:])*100000)}"/></a:avLst></a:prstGeom>{fill(c)}<a:ln><a:noFill/></a:ln></p:spPr>'
                          '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ru-RU"/></a:p></p:txBody></p:sp>')
def num(c): return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="Номер слайда"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>{xfrm(1592,980,200,44)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                    f'<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="r"/><a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum"><a:rPr lang="ru-RU" sz="1200" b="1">{fill(c)}<a:latin typeface="Manrope"/></a:rPr><a:t>‹#›</a:t></a:fld></a:p></p:txBody></p:sp>')
def pic(part, f, box):
    _, rid = part.get_or_add_image_part(f'{R}/logo/{f}')
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{nid()}" name="Логотип" descr="МЕДОБУЧЕНИЕ.РФ"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr userDrawn="1"/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{xfrm(*box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
FOOT = (128, 968, 258, 68); BIG = (128, 96, 402, 106)
def csld(name, bg, shapes):
    b = f'<p:bg><p:bgPr>{fill(bg)}<a:effectLst/></p:bgPr></p:bg>'
    return f'<p:cSld {NS} name="{name}">{b}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{"".join(shapes)}</p:spTree></p:cSld>'
def setc(el, xml):
    old = el.find('{http://schemas.openxmlformats.org/presentationml/2006/main}cSld')
    el.replace(old, etree.fromstring(xml))

prs = Presentation(); prs.slide_width, prs.slide_height = Emu(1920*E), Emu(1080*E)
m = prs.slide_master
# тема: цвета и шрифты
tp = next(r.target_part for r in m.part.rels.values() if r.reltype.endswith('/theme'))
x = tp.blob.decode('utf8')
pal = dict(dk1=INK, lt1=WHITE, dk2=NIGHT, lt2=TINT, accent1=BLUE, accent2=DEEP, accent3=SKY, accent4='09A758', accent5='E60028', accent6=GREY, hlink=DEEP, folHlink=GREY)
x = re.sub(r'<a:clrScheme.*?</a:clrScheme>', '<a:clrScheme name="МЕДОБУЧЕНИЕ.РФ">'+''.join(f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>' for k, v in pal.items())+'</a:clrScheme>', x, flags=re.S)
f = '<a:latin typeface="Manrope"/><a:ea typeface=""/><a:cs typeface=""/>'
x = re.sub(r'<a:fontScheme.*?</a:fontScheme>', f'<a:fontScheme name="Manrope"><a:majorFont>{f}</a:majorFont><a:minorFont>{f}</a:minorFont></a:fontScheme>', x, flags=re.S)
tp._blob = x.encode('utf8')
# мастер
H = (128, 166, 1664, 190); K = (128, 112, 1664, 44)
T = [(72, True, NIGHT, 0, False, 105)]; Tw = [(72, True, WHITE, 0, False, 105)]
def kick(c=DEEP, box=K): return ph('Надзаголовок', 10, box, [(30, True, c)], ['надзаголовок: тема или раздел'])
def title(ls=T, box=H, hint='Заголовок — вывод слайда, до двух строк', anchor='t'): return ph('Заголовок', 0, box, ls, [hint], 'title', anchor=anchor)
setc(m._element, csld('МЕДОБУЧЕНИЕ.РФ', WHITE, [title(), ph('Текст', 1, (128,400,1664,520), [(36,False,INK,16,True,130)], ['Текст слайда']), pic(m.part,'medobuchenie-cvetnoj.png',FOOT), num(GREY)]))
CARD = [(42, True, NIGHT, 0, False, 108), (34, False, INK, 16, False, 125), (24, False, GREY, 16, False, 120)]
def cards(n, y=400, h=440, bg=TINT, ls=CARD, hint=('Заголовок карточки','Пояснение в одно-два предложения'), gap=40):
    # фон карточки — часть макета, поле текста прозрачное: так слайд одинаков в PowerPoint, Google Slides и LibreOffice
    w = (1664-gap*(n-1))//n; X = [128+i*(w+gap) for i in range(n)]
    return [rect((x, y, w, h), bg, 24) for x in X] + [ph(f'Карточка {i+1}', 21+i, (x+40, y+40, w-80, h-80), ls, hint) for i, x in enumerate(X)]
def src(c=GREY): return ph('Источник', 40, (440, 968, 1100, 68), [(24, False, c)], ['Источник: название, дата'], anchor='ctr')
NUM = [(76, True, DEEP, 0, False, 100), (34, False, INK, 16, False, 125), (24, False, GREY, 16, False, 120)]
NUMC = [(42, True, DEEP, 0, False, 100), (34, True, NIGHT, 20, False, 115)]
L = list(prs.slide_layouts)
def eshche():
    """добавляет ещё один макет — копию первого, наполнение задаёт lay()"""
    n = len(L)+1; src_ = L[0].part
    part = SlideLayoutPart.load(PackURI(f'/ppt/slideLayouts/slideLayout{n}.xml'), src_.content_type, src_.package, etree.tostring(L[0]._element))
    part.relate_to(m.part, RT.SLIDE_MASTER); rid = m.part.relate_to(part, RT.SLIDE_LAYOUT)
    lst = m._element.find('{*}sldLayoutIdLst'); e = lst.makeelement(lst[0].tag, {}); e.set('id', str(max(int(q.get('id')) for q in lst)+1))
    e.set('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id', rid); lst.append(e); L.append(part.slide_layout)
for _ in range(3): eshche()
def lay(i, name, bg, shapes, own=False):
    l = L[i]; el = l._element
    if own: el.set('showMasterSp', '0')
    for a in ('type',): el.attrib.pop(a, None)
    el.set('preserve', '1'); setc(el, csld(name, bg, shapes(l.part)))
def white(p, c='9BA8B4'): return [pic(p, 'medobuchenie-belyj.png', FOOT), num(c)]
lay(0, '01 Обложка', DEEP, lambda p: [ph('Фото спикера', 30, (1160,0,760,1080), [(28,False,NIGHT)], ['Фото спикера'], 'pic', r=0), pic(p,'medobuchenie-belyj.png',BIG),
    kick(WHITE,(128,268,980,48)), title([(80,True,WHITE,0,False,104)], (128,330,980,390), 'Название презентации'), ph('Подзаголовок', 11, (128,740,980,104), [(34,False,'E3F0FF',0,False,125)], ['О чём и для кого, одно предложение']),
    ph('Спикер', 12, (128,868,980,120), [(40,True,WHITE), (28,False,'E3F0FF',6)], ['Имя Фамилия','должность'])], True)
lay(1, '02 План, 4 пункта', TINT, lambda p: [kick(), title(), *cards(4, 400, 440, WHITE, NUMC, ('01','Вопрос или раздел'), 32)])
lay(2, '03 Раздел', NIGHT, lambda p: [ph('Номер раздела', 10, (128,250,500,190), [(160,True,SKY,0,False,100)], ['01']), title([(96,True,WHITE,0,False,104)], (128,460,1500,230), 'Название раздела'),
    ph('Подзаголовок', 11, (128,710,1300,140), [(36,False,'C9D4DE',0,False,130)], ['Что разберём в этой части']), *white(p)], True)
lay(3, '04 Текст', WHITE, lambda p: [kick(), title(), ph('Текст', 11, (128,400,1500,520), [(40,False,INK,20,True,130),(34,False,GREY,10,True,130)], ['Пункт списка: одна мысль, до 90 знаков']), src()])
lay(4, '05 Две карточки', WHITE, lambda p: [kick(), title(), *cards(2), src()])
lay(5, '06 Три карточки', WHITE, lambda p: [kick(), title(), *cards(3), src()])
lay(6, '07 Три цифры', WHITE, lambda p: [kick(), title(), *cards(3, 400, 440, TINT, NUM, ('120 000 ₽','что означает цифра','источник цифры')), src()])
lay(7, '08 Текст и фото', WHITE, lambda p: [ph('Фото', 30, (1080,0,840,1080), [(28,False,NIGHT)], ['Фото'], 'pic', r=0), kick(box=(128,112,860,44)), title(box=(128,168,860,270)),
    ph('Текст', 11, (128,470,860,440), [(36,False,INK,18,True,130)], ['Пункт списка: одна мысль'])])
lay(8, '09 Таблица или график', WHITE, lambda p: [kick(), title(), ph('Таблица или график', 50, (128,370,1664,560), [(32,False,INK)], ['Таблица, график или схема'], ''), src()])
lay(9, '10 Главная мысль', NIGHT, lambda p: [kick(SKY,(128,250,1500,48)), title([(88,True,WHITE,0,False,106)], (128,320,1560,400), 'Одна мысль, которую должны запомнить'), ph('Пояснение', 11, (128,750,1300,140), [(36,False,'C9D4DE',0,False,130)], ['Пояснение или автор слов']), *white(p)], True)
lay(10, '11 Финал', DEEP, lambda p: [rect((1312,300,480,480), WHITE, 24), ph('QR-код', 30, (1336,324,432,432), [(28,False,NIGHT)], ['QR-код'], 'pic', r=0), pic(p,'medobuchenie-belyj.png',BIG), kick(WHITE,(128,300,1080,48)), title([(80,True,WHITE,0,False,105)], (128,360,1080,280), 'Что сделать после презентации'),
    ph('Пояснение', 11, (128,660,1080,150), [(36,False,'E3F0FF',0,False,130)], ['Что человек получит']), ph('Контакты', 12, (128,850,1080,130), [(40,True,WHITE), (30,False,'E3F0FF',6)], ['8 917 815-50-50','медобучение.рф']), ph('Подпись к QR', 13, (1312,800,480,90), [(28,True,WHITE,0,False,120)], ['Наведите камеру телефона'])], True)
lay(11, '12 План, 3 пункта', TINT, lambda p: [kick(), title(), *cards(3, 400, 440, WHITE, NUMC, ('01','Вопрос или раздел'))])
lay(12, '13 Две цифры', WHITE, lambda p: [kick(), title(), *cards(2, 400, 440, TINT, NUM, ('120 000 ₽','что означает цифра','источник цифры')), src()])
lay(13, '14 Одна цифра', WHITE, lambda p: [kick(), title(), *cards(1, 400, 440, TINT, [(160,True,DEEP,0,False,100),*NUM[1:]], ('3%','что означает цифра','источник цифры')), src()])
prs.core_properties.title = 'Шаблон презентации МЕДОБУЧЕНИЕ.РФ'; prs.core_properties.author = 'МЕДОБУЧЕНИЕ.РФ'
prs.save(f'{R}/shablon/medobuchenie-shablon.pptx'); print('ok', [l.name for l in prs.slide_layouts])
