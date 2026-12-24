#!/usr/bin/env python3
"""公開済みの集計ページの診断の入口に、年代のボタンを足す(全体の作り直しをすると関係のない約2,200枚に差が出るため、入口だけ差し込む)。
部品は build_stat_pages.age_row をそのまま使う=次に全体を作り直しても同じ形になる。2回動かしても増えない。
使い方: venv/bin/python3 apply_age_entry.py [--write]   # 付けない時は数えるだけ"""
import re
import sys
from pathlib import Path

import build_stat_pages as B

ROOT = Path(__file__).resolve().parent
ASIDE = re.compile(r'<aside class="ct-panel ct-cta-card" aria-label="診断">(?:(?!</aside>).)*?</aside>', re.S)
LINK = re.compile(r'href="([^"]*)" onclick="[^"]*src:\'([^\']*)\',to:\'diagnosis\',placement:\'(stat_early|nta_early)\'')


def fix(html):
    n = 0

    def one(m):
        nonlocal n
        s = m.group(0)
        k = LINK.search(s)
        if not k or 'class="age-row"' in s:
            return s
        href, pid, pl = k.groups()
        if pl == "nta_early":
            s = s.replace('href="/" onclick', 'href="/?src=nta_early#form" onclick', 1)
            href = "/?src=nta_early#form"
        n += 1
        return s[:-len("</aside>")] + B.age_row(pid, href, pl) + "</aside>"
    return ASIDE.sub(one, html), n


if __name__ == "__main__":
    files = 0
    for p in sorted((ROOT / "nenshu").rglob("index.html")):
        t = p.read_text(encoding="utf-8")
        new, n = fix(t)
        if n:
            files += 1
            if "--write" in sys.argv:
                p.write_text(new, encoding="utf-8")
    print(files, "枚", "書いた" if "--write" in sys.argv else "が対象(数えただけ)")
