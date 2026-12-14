#!/usr/bin/env python3
"""Достаёт из .docx текст и сведения об оформлении для проверки.

Запуск:  python3 -I extract_docx.py путь/к/файлу.docx

Печатает по каждой части (основной текст, сноски, концевые сноски,
колонтитулы) абзацы в виде:
  [номер] <стиль|выравнивание|отступ первой строки|размеры|жирный> текст
и в конце сводку: поля страницы, шрифты, размеры, число ручных переносов
строк, число сносок Word, гиперссылки.
Файл не изменяется. Работает только со стандартной библиотекой.
"""
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
W = '{%s}' % NS['w']


def paragraph_info(p):
    ppr = p.find('w:pPr', NS)
    style = align = first = ''
    if ppr is not None:
        s = ppr.find('w:pStyle', NS)
        style = s.get(W + 'val') if s is not None else ''
        j = ppr.find('w:jc', NS)
        align = j.get(W + 'val') if j is not None else ''
        i = ppr.find('w:ind', NS)
        if i is not None:
            first = i.get(W + 'firstLine') or ''
    sizes, bold, text, breaks, tabs = set(), set(), '', 0, 0
    for r in p.iter(W + 'r'):
        rpr = r.find('w:rPr', NS)
        has_text = any(c.tag == W + 't' and (c.text or '').strip() for c in r)
        if rpr is not None and has_text:
            sz = rpr.find('w:sz', NS)
            if sz is not None:
                sizes.add(int(sz.get(W + 'val')) / 2)
            b = rpr.find('w:b', NS)
            bold.add(b is not None and b.get(W + 'val') != '0')
        for c in r:
            if c.tag == W + 't':
                text += c.text or ''
            elif c.tag == W + 'br':
                breaks += 1
                text += ' ⏎ '
            elif c.tag == W + 'tab':
                tabs += 1
                text += ' ⇥ '
            elif c.tag == W + 'footnoteReference':
                text += '[сноска %s]' % c.get(W + 'id')
    return style, align, first, sorted(sizes), bold, text, breaks, tabs


def dump(root, title):
    print('=====', title)
    total_breaks = 0
    for n, p in enumerate(root.iter(W + 'p')):
        style, align, first, sizes, bold, text, breaks, tabs = paragraph_info(p)
        total_breaks += breaks
        if not text.strip():
            continue
        b = 'B' if bold == {True} else ('b/n' if bold == {True, False} else '')
        print('[%d] <%s|%s|%s|%s|%s> %s' % (n, style, align, first, ','.join(str(s) for s in sizes), b, text))
    return total_breaks


def main(path):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    breaks = dump(ET.fromstring(z.read('word/document.xml')), 'word/document.xml')
    for n in sorted(names):
        if re.match(r'word/(footnotes|endnotes|header\d*|footer\d*)\.xml$', n):
            dump(ET.fromstring(z.read(n)), n)
    doc = z.read('word/document.xml').decode('utf8')
    print('===== СВОДКА')
    m = re.search(r'<w:pgSz [^>]*/>', doc)
    print('Страница:', m.group(0) if m else 'нет в документе')
    m = re.search(r'<w:pgMar [^>]*/>', doc)
    print('Поля (twips, 567 = 1 см):', m.group(0) if m else 'нет в документе')
    print('Шрифты:', sorted(set(re.findall(r'w:ascii="([^"]+)"', doc))))
    print('Размеры, pt:', sorted({int(s) / 2 for s in re.findall(r'<w:sz w:val="(\d+)"', doc)}))
    print('Ручных переносов строки внутри абзацев:', breaks)
    print('Сносок Word в тексте:', doc.count('footnoteReference'))
    print('Файл footnotes.xml:', 'есть' if 'word/footnotes.xml' in names else 'нет в документе')
    print('Гиперссылок:', doc.count('<w:hyperlink'))
    print('Абзацев со стилем заголовка:', len(re.findall(r'<w:pStyle w:val="(?:Heading|Заголовок)', doc)))


if __name__ == '__main__':
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(sys.argv[1])
