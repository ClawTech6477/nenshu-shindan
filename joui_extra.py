"""「年収◯万円は上位何%」のうち、人が中身を確かめたページだけに足す文(2026-12-24)。
既存の確認: pref_extra.py は職種×都道府県ページ用。ここは joui(国税庁)用で、同じ考え方。
原稿は data_joui_extra/<年収>.md。ほかの年収へ数字だけ替えて広げない(似たページの量産になるため)。
税と社会保険の数字は毎年3〜4月と税制改正の時に見直す。出す年収は ON だけ=止める時はここから外して作り直す。"""
import html
import pathlib
import re

ON = (400, 450, 550, 600, 650, 700, 750, 800, 850, 900, 950, 1200, 2000, 2500)
FIT = ON   # スマホの幅375に表を収める(見出しを折り返し、余白を詰める)
CSS = ("<style>@media(max-width:480px){.jx .ct-scroll-x>.ct-table :is(th,td){padding-left:4px;padding-right:4px;font-size:.8125rem}"
       ".jx .ct-scroll-x>.ct-table th{white-space:normal;line-height:1.35;vertical-align:bottom;font-size:.75rem}"
       ".jx .ct-scroll-x>.ct-table td:first-child{white-space:normal;min-width:0}.jx .ct-scroll-x>.ct-table :is(th,td):first-child{padding-left:0}"
       ".jx .ct-scroll-x>.ct-table :is(th,td):last-child{padding-right:0}}</style>")
DIR = pathlib.Path(__file__).parent / "data_joui_extra"


def _inline(t):
    t = html.escape(t, quote=False)
    t = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", t)
    return re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+|/[^)\s]*)\)",
                  lambda m: '<a href="%s"%s>%s</a>' % (m[2], ' rel="noopener" target="_blank"' if m[2].startswith("http") else "", m[1]), t)


def _keep(c):
    """1列目の短い名前を途中で折らない(「1,000〜4,999/人」を防ぐ)。長い金額の幅は「〜」の後だけで折る"""
    n = '<span style="white-space:nowrap">%s</span>'
    return "<wbr>".join(n % p for p in re.split(r"(?<=〜)", c)) if "万円" in c else n % c if len(c) <= 12 else c


def _html(md, table, fit=False):
    out = []
    for b in re.split(r"\n\s*\n", md.strip()):
        ls = b.strip().split("\n")
        if ls[0].startswith("### "):
            out.append('<h2 class="ct-h2" style="margin-top:40px">%s</h2>' % _inline(ls[0][4:]))
        elif ls[0].startswith("|"):
            rows = [[_inline(c.strip()) for c in l.strip().strip("|").split("|")] for l in ls]
            if fit:
                rows[2:] = [[_keep(r[0])] + r[1:] for r in rows[2:]]
            out.append(table(rows[0], rows[2:], num_cols=tuple(range(1, len(rows[0]))), first_wrap=True))
        elif ls[0].startswith("*") and not ls[0].startswith("**"):
            out.append('<p class="ct-note">%s</p>' % _inline(b.strip().strip("*")))
        else:
            out.append('<div class="ct-body" style="margin-top:12px"><p>%s</p></div>' % _inline("".join(ls)))
    return "".join(out).replace('</p></div><div class="ct-body" style="margin-top:12px"><p>', "</p><p>")   # 続く段落は1つの箱に


def _load(x):
    f = DIR / ("%d.md" % x)
    if x not in ON or not f.exists():
        return "", ""
    head, _, rest = f.read_text(encoding="utf-8").partition("\n---\n")
    return head.strip(), rest


def lead(x):
    """見出しの下の1行(無ければ空)"""
    return _load(x)[0]


def body(x, table):
    r = _load(x)[1]
    if not r:
        return ""
    return (CSS + '<div class="jx" style="margin-bottom:40px">%s</div>' if x in FIT else '<div style="margin-bottom:40px">%s</div>') % _html(r, table, x in FIT)
