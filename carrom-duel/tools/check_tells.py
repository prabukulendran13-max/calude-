#!/usr/bin/env python3
"""Flag common AI tells in copy, HTML and CSS. See carrom-duel/AI-TELLS.md.

Usage: python3 carrom-duel/tools/check_tells.py FILE [FILE ...] [--between START END]
--between limits each file to the text from the first START to the first END after it.
Prints each hit with its line number. Exit code 1 if anything was found.
It only catches mechanical tells; the screenshot passes in AI-TELLS.md still apply.
"""
import re, sys

WORDS = r'testament|pivotal|vibrant|nestled|boasts?|seamless(?:ly)?|elevate|unleash|delve|crafted|curated|game-chang\w+'
CHECKS = [
    ('puffery', re.compile(r'\b(?:%s)\b' % WORDS, re.I)),
    ('generic button or error', re.compile(r'Get started|Learn more|Something went wrong|\bOops\b', re.I)),
    ('slogan pattern', re.compile(r"\bnot just\b|\bmore than just\b|isn't just|\bNever (?:sold|paid)\b|\bEst\. ?\d{4}", re.I)),
    ('closer or chatbot phrase', re.compile(r'In summary|Overall,|Great question|Let\'s dive|dive in', re.I)),
    ('middle dot', re.compile(r' · |&middot;|\\u00b7')),
    ('arrow on text', re.compile(r'[→↗➜]|&rarr;')),
    ('em dash', re.compile(r'—|&mdash;')),
    ('emoji', re.compile('[\U0001F300-\U0001FAFF\u2600-\u27BF\u2B50\u2728]')),
    ('AI-default font', re.compile(r'\b(?:Inter|Fraunces|Space Grotesk|Geist|Syne|Sora|Instrument Serif|Cal Sans|Poppins)\b')),
    ('tracked caps label', re.compile(r'text-transform:\s*uppercase', re.I)),
    ('wide letter-spacing', re.compile(r'letter-spacing:\s*(?:0?\.(?:0[5-9]|[1-9])\d*em|[1-9]\d*(?:\.\d+)?px)', re.I)),
    ('left-border stripe', re.compile(r'border-left:\s*[3-9]px\s+solid', re.I)),
    ('gradient text', re.compile(r'background-clip:\s*text', re.I)),
    ('glass blur', re.compile(r'backdrop-filter:\s*blur', re.I)),
    ('tailwind default look', re.compile(r'\brounded-2xl\b|\bshadow-lg\b|\bindigo-\d{3}\b|\bviolet-\d{3}\b|\bpurple-\d{3}\b')),
]

def purple_gradient(line):
    hits = []
    for g in re.findall(r'(?:linear|radial|conic)-gradient\([^;]*', line):
        for h in re.findall(r'#([0-9a-fA-F]{6})\b', g):
            r, gg, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
            mx, mn = max(r, gg, b), min(r, gg, b)
            if mx - mn < .15: continue
            if mx == r: hue = (60 * ((gg - b) / (mx - mn))) % 360
            elif mx == gg: hue = 60 * ((b - r) / (mx - mn)) + 120
            else: hue = 60 * ((r - gg) / (mx - mn)) + 240
            if 225 <= hue <= 290: hits.append('#' + h)
    return hits

def main(argv):
    between = None
    if '--between' in argv:
        i = argv.index('--between'); between = argv[i + 1:i + 3]; del argv[i:i + 3]
    found = 0
    for path in argv:
        text = open(path, encoding='utf-8').read()
        offset = 0
        if between:
            a = text.find(between[0])
            if a < 0: print(f'{path}: start marker not found'); found += 1; continue
            b = text.find(between[1], a)
            offset = text.count('\n', 0, a)
            text = text[a:b + len(between[1]) if b >= 0 else None]
        for n, line in enumerate(text.split('\n'), offset + 1):
            for name, rx in CHECKS:
                for m in rx.finditer(line):
                    found += 1; s = max(0, m.start() - 40)
                    print(f'{path}:{n}: {name}: ...{line[s:m.end() + 40].strip()}...')
            for h in purple_gradient(line):
                found += 1; print(f'{path}:{n}: purple or blue gradient: {h}')
    print(f'{found} possible tell(s) found' if found else 'No mechanical tells found. Do the screenshot passes too.')
    return 1 if found else 0

if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
