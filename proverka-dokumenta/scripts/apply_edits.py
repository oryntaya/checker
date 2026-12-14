#!/usr/bin/env python3
"""Вносит одобренные пользователем текстовые правки в копию .docx.

Запуск:  python3 -I apply_edits.py исходный.docx правки.json копия.docx

правки.json — список объектов:
  [{"n": 1, "old": "происходят формирование", "new": "происходит формирование", "count": 1}]
  n      номер правки из показанного пользователю списка
  old    точный фрагмент из документа (в пределах одного абзаца)
  new    чем заменить
  count  сколько раз фрагмент должен встретиться (по умолчанию 1)

Фрагмент находится, даже если Word разбил его на несколько прогонов;
новый текст получает оформление первого из них. Если число совпадений
хотя бы одной правки не равно count, файл не записывается.
Исходный файл не изменяется. Основной текст, сноски и колонтитулы.
"""
import html
import json
import os
import re
import sys
import zipfile

PARTS = re.compile(r'word/(document|footnotes|endnotes|header\d*|footer\d*)\.xml$')
PARA = re.compile(r'<w:p(?:\s[^>]*)?(?<!/)>.*?</w:p>', re.S)
TEXT = re.compile(r'<w:t(?:\s[^>]*)?(?<!/)>(.*?)</w:t>|<w:br\b[^>]*/>|<w:tab/>', re.S)


def esc(t):
    return t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def edit_paragraph(p, edits, hits):
    nodes = list(TEXT.finditer(p))
    # переносы и табуляции участвуют в тексте как \n и \t, чтобы замена их не перешагнула
    texts = [html.unescape(m.group(1)) if m.group(1) is not None
             else ('\n' if m.group(0).startswith('<w:br') else '\t') for m in nodes]
    changed = set()
    for e in edits:
        old, new = e['old'], e['new']
        start = 0
        while True:
            full = ''.join(texts)
            pos = full.find(old, start)
            if pos < 0:
                break
            end = pos + len(old)
            offset, first = 0, True
            for i, t in enumerate(texts):
                a, b = offset, offset + len(t)
                offset = b
                if b <= pos or a >= end:
                    continue
                left = t[:max(pos - a, 0)]
                right = t[end - a:] if end < b else ''
                texts[i] = left + (new if first else '') + right
                first = False
                changed.add(i)
            hits[e['n']] += 1
            start = pos + len(new)
    for i in sorted(changed, reverse=True):
        m = nodes[i]
        if m.group(1) is None:
            continue
        p = p[:m.start()] + '<w:t xml:space="preserve">%s</w:t>' % esc(texts[i]) + p[m.end():]
    return p


def main(src, edits_path, dst):
    if os.path.abspath(src) == os.path.abspath(dst):
        sys.exit('Копия не должна совпадать с оригиналом.')
    with open(edits_path, encoding='utf8') as f:
        edits = json.load(f)
    for e in edits:
        if not e['old'] or '\n' in e['old'] or '\t' in e['old']:
            sys.exit('Правка %s: old пустой или содержит перенос/табуляцию.' % e['n'])
    hits = {e['n']: 0 for e in edits}
    if len(hits) != len(edits):
        sys.exit('Номера правок (n) повторяются.')

    z = zipfile.ZipFile(src)
    new_parts = {}
    for name in z.namelist():
        if PARTS.match(name):
            xml = z.read(name).decode('utf8')
            new_parts[name] = PARA.sub(lambda m: edit_paragraph(m.group(0), edits, hits), xml)

    bad = [e for e in edits if hits[e['n']] != e.get('count', 1)]
    if bad:
        for e in bad:
            print('Правка %s: ожидалось %s, найдено %s: %r' % (e['n'], e.get('count', 1), hits[e['n']], e['old']))
        sys.exit('Файл не записан. Уточните фрагменты и запустите снова.')

    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as out:
        for item in z.infolist():
            data = new_parts[item.filename].encode('utf8') if item.filename in new_parts else z.read(item.filename)
            out.writestr(item, data)
    print('Внесено правок: %d. Копия: %s' % (len(edits), dst))


if __name__ == '__main__':
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
