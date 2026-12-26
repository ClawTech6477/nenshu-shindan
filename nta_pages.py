#!/usr/bin/env python3
"""国税庁 民間給与実態統計調査(令和7年分)から「年収◯万円は上位何%」・事業所規模別・業種別・年齢別の静的ページを作る。
build_stat_pages.py の作り直しの中から呼ばれる(単独では動かさない。sitemap と一覧ページはあちらが書く)。

データ(鍵なしの Excel・国税庁 https://www.nta.go.jp/publication/statistics/kokuzeicho/minkan2025/minkan.htm):
  第3表 その1  給与階級別(1年を通じて勤務した給与所得者・男/女/計)          → 上位何%
  第4表 その1〜3 事業所規模別 × 給与階級別(人数・給与総額・平均給与)        → 規模別
  第8表 その1〜3 業種別 × 給与階級別                                         → 業種別
  第10表 その1〜3 事業所規模別 × 年齢階層別(男/女/計)                       → 年齢別・規模×年齢
  第12表 その1 業種別 × 年齢階層別(男女計のみ)                              → 業種×年齢
数字は表の値をそのまま使う(千円→万円の四捨五入だけ)。推計は2つだけで、ページに式を書く:
  ・50万円刻みの「上位何%」: 給与階級(100万円幅)の中で人数が均等に並ぶと仮定した直線補間
       X万円を超える人数 = 上の階級の人数 + その階級の人数 × (階級の上限 − X) ÷ 階級の幅
  ・中央値: 同じ仮定で、下から数えて半分に当たる階級の中を直線補間
出典の書き方: 国税庁の利用規約(公共データ利用規約 第1.0版・CC BY 4.0 互換)の記載例
  「民間給与実態統計調査」(国税庁)(URL)を加工して作成  ※国が作成したように見せない

段階(どの型をどこまで出すか)は ~/openclaw/data/seo/nenshu_pref_occ.json の "nta"(nenshu_pref_occ_loop.judge_nta が
読まれ方で 0=止める / 1=基本ページ / 2=掛け合わせページ を変える)。
"""
import json
import os
import re
import urllib.request
from datetime import date
from pathlib import Path

import openpyxl

import build_stat_pages as B
import joui_extra
import page_entry

YEAR_W = 2025                 # 令和7年分
CACHE = Path.home() / "openclaw" / "data" / "nta_cache" / "r7"
XLSX = "https://www.nta.go.jp/publication/statistics/kokuzeicho/minkan2025/excel/2025_%s.xlsx"
SRC_URL = "https://www.nta.go.jp/publication/statistics/kokuzeicho/minkan2025/minkan.htm"
LICENSE_URL = "https://www.digital.go.jp/resources/open_data/public_data_license_v1.0"
TERMS_URL = "https://www.nta.go.jp/chuijiko/copy.htm"
CONF = B.PO_CONF
BUILT = Path.home() / "openclaw" / "data" / "seo" / "nenshu_nta_built.json"
TYPES = ("joui", "kibo", "gyoshu", "nenrei")
TYPE_NAME = {"joui": "年収は上位何%", "kibo": "従業員規模別の平均年収", "gyoshu": "業種別の平均年収", "nenrei": "年齢別の平均年収"}
SEXES = (("計", None, "男女計"), ("男", "dansei", "男性"), ("女", "josei", "女性"))

JOUI_X = list(range(200, 1001, 50)) + [1200, 1500, 2000, 2500]   # 1,200万は検索候補に出る(12/8)・1,000〜1,500万の階級の中の推計
# 「年収◯万 男性 割合」で探されている額。題と最初の答えに男性の割合を出す(2026-12-24 題だけ「男性」にして男女計の%を残した誤りの訂正)
JOUI_MEN = (450, 550, 750, 850)
KIBO = [("１～４人", "1-4", "1〜4人"), ("５～９人", "5-9", "5〜9人"), ("10人以上", "10-29", "10〜29人"),
        ("30人以上", "30-99", "30〜99人"), ("100人以上", "100-499", "100〜499人"), ("500人以上", "500-999", "500〜999人"),
        ("1,000人以上", "1000-4999", "1,000〜4,999人"), ("5,000人以上", "5000", "5,000人以上")]
# 業種(表の名前, slug, 表示名, 承認済みの提携先のキー(blog/affiliates.json の key。承認が確かめられた物だけ出る))
GYOSHU = [("建設業", "kensetsu", "建設業", ["buildjob"]), ("製造業", "seizo", "製造業", []),
          ("卸売業，小売業", "oroshi-kouri", "卸売業・小売業", []),
          ("宿泊業，飲食サービス業", "shukuhaku-inshoku", "宿泊業・飲食サービス業", []),
          ("金融業，保険業", "kinyu-hoken", "金融業・保険業", []),
          ("不動産業，物品賃貸業", "fudosan", "不動産業・物品賃貸業", ["rsg"]),
          ("運輸業，郵便業", "unyu", "運輸業・郵便業", []),
          ("電気・ガス・熱供給・水道業", "denki-gas", "電気・ガス・熱供給・水道業", []),
          ("情報通信業", "joho-tsushin", "情報通信業", ["meiko", "sap", "technogo"]),
          ("学術研究，専門・技術サービス業，教育，学習支援業", "senmon-kyoiku", "学術研究・専門・技術サービス業、教育・学習支援業", []),  # 教員・研究者・設計などが多く、会計士向けのツインプロは合わない(2026-12-24)
          ("医療，福祉", "iryo-fukushi", "医療・福祉", ["pharmastaff", "kaigobatake"]),
          ("複合サービス事業", "fukugo-service", "複合サービス事業", []),
          ("サービス業", "service", "サービス業(他に分類されないもの)", []),
          ("農林水産・鉱業", "norin-kogyo", "農林水産・鉱業", [])]
AGES = [("19歳以下", "19"), ("20～24歳", "20-24"), ("25～29歳", "25-29"), ("30～34歳", "30-34"), ("35～39歳", "35-39"),
        ("40～44歳", "40-44"), ("45～49歳", "45-49"), ("50～54歳", "50-54"), ("55～59歳", "55-59"), ("60～64歳", "60-64"),
        ("65～69歳", "65-69"), ("70歳以上", "70")]
AGES_CELL = [a for a in AGES if a[1] not in ("19", "65-69", "70")]   # 掛け合わせページは働き盛りの階層だけ
MIN_CELL_KIBO, MIN_CELL_GYO = 50000, 30000                          # 掛け合わせページを作る最低人数(推計)
FULLYEAR = "１年を通じて勤務した給与所得者"
THRESH = [300, 400, 500, 600, 700, 800, 1000]


# ---------------------------------------------------------------- 取得・読み込み

def nenrei_extra(s):
    """手で確かめた原稿 data_nenrei_extra/<年齢>.md がある年齢だけ足す(男女計の頁)。「---」の前=説明に足す1文"""
    f = Path(__file__).parent / "data_nenrei_extra" / (s + ".md")
    if not f.exists():
        return "", ""
    lead, _, rest = f.read_text(encoding="utf-8").partition("\n---\n")
    return lead.strip(), joui_extra.CSS + '<div class="jx" style="margin-bottom:40px">%s</div>' % joui_extra._html(rest, B.table, True)


def fetch(no):
    CACHE.mkdir(parents=True, exist_ok=True)
    p = CACHE / ("2025_%s.xlsx" % no)
    if p.exists() and p.stat().st_size > 20000:
        return p
    req = urllib.request.Request(XLSX % no, headers={"User-Agent": "Mozilla/5.0 (nenshu-shindan stat builder)"})
    with urllib.request.urlopen(req, timeout=120) as r:
        data = r.read()
    if data[:2] != b"PK":
        raise RuntimeError("not an xlsx: 2025_%s (%d bytes)" % (no, len(data)))
    p.write_bytes(data)
    return p


def _cells(path, sheets=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        if sheets and ws.title not in sheets:
            continue
        for r in ws.iter_rows(values_only=True):
            c = [x for x in r if x is not None]
            if len(c) >= 5:
                yield [re.sub(r"\s+", "", x) if isinstance(x, str) else x for x in c]   # 全角の「～」「１」は表の通りに残す(キーと照合するため)


def _n(v):
    return float(v) if isinstance(v, (int, float)) else None


def bracket(label):
    """'600万円以下' -> (500, 600) / '2,500万円超' -> (2500, None)。上限の数字だけ表から読み、下限は前の上限"""
    m = re.match(r"^([\d,]+)万円(以下|超)$", label)
    if not m:
        return None
    v = int(m.group(1).replace(",", ""))
    return v if m.group(2) == "以下" else -v


def _dist(rows):
    """[(label, count, avg千円)] 給与階級順 -> [(label, lo, hi, count, avg)]。hi=None は最上位の超え"""
    out, lo = [], 0
    for lab, cnt, avg in rows:
        cnt = cnt or 0.0                 # 表の「-」(該当者なし)は0人
        b = bracket(lab)
        if b is None:
            continue
        if b < 0:
            out.append((lab, -b, None, cnt, avg))
        else:
            out.append((lab, lo, b, cnt, avg))
            lo = b
    return out


def load():
    D = {"dist": {}, "tot": {}, "size": {}, "size_tot": {}, "ind": {}, "ind_tot": {}, "size_age": {}, "ind_age": {}}
    # 第3表 その1: 給与階級, 区分, 性別, 年齢, 勤続, 人数, 給料手当総額, 平均給料手当, 賞与総額, 平均賞与, 給与総額, 平均給与
    tmp = {}
    for c in _cells(fetch("03"), ["03_01"]):
        if len(c) < 12 or c[1] != FULLYEAR or c[2] not in ("男", "女", "計"):   # 同じシートに「1年未満勤続」の行もある
            continue
        lab, sx = c[0], c[2]
        rec = dict(age=_n(c[3]), ten=_n(c[4]), cnt=_n(c[5]), pay=_n(c[7]), bonus=_n(c[9]), avg=_n(c[11]))
        if lab == "計":
            D["tot"][sx] = rec
        else:
            tmp.setdefault(sx, []).append((lab, rec["cnt"], rec["avg"]))
    D["dist"] = {sx: _dist(v) for sx, v in tmp.items()}
    # 第4表・第8表 その1〜3: 区分, 給与階級, 給与所得者区分, 性別, 人数, 給与総額, 平均給与
    for no, sheet, key in (("04", "04_01", "size"), ("08", "08_01", "ind")):
        tmp = {}
        for c in _cells(fetch(no), [sheet]):
            if len(c) < 7 or c[2] != FULLYEAR or c[3] not in ("男", "女", "計"):
                continue
            g, lab, sx, cnt, avg = c[0], c[1], c[3], _n(c[4]), _n(c[6])
            if lab == "計":
                D[key + "_tot"].setdefault(g, {})[sx] = {"cnt": cnt, "avg": avg}
            else:
                tmp.setdefault(g, {}).setdefault(sx, []).append((lab, cnt, avg))
        D[key] = {g: {sx: _dist(v) for sx, v in d.items()} for g, d in tmp.items()}
    # 第10表 その1〜3: 規模, 年齢階層, 区分, 性別, 人数, 給与総額, 平均給与
    for c in _cells(fetch("10"), ["10_01"]):
        if len(c) < 7 or c[2] != FULLYEAR or c[3] not in ("男", "女", "計"):
            continue
        D["size_age"].setdefault(c[0], {}).setdefault(c[3], {})[c[1]] = {"cnt": _n(c[4]), "avg": _n(c[6])}
    # 第12表 その1: 業種, 年齢階層, 区分, 人数, 給与総額, 平均給与(男女計のみ。'-' は該当なし)
    for c in _cells(fetch("12"), ["12_01"]):
        if len(c) < 6 or c[2] != FULLYEAR:
            continue
        D["ind_age"].setdefault(c[0], {})[c[1]] = {"cnt": _n(c[3]), "avg": _n(c[5])}
    check(D)
    return D


def check(D):
    """読み違いの検出: 階級の人数の合計=計の行、規模・業種の計の合計=全体(表の上で必ず一致する物だけ)"""
    for sx in ("男", "女", "計"):
        s = sum(r[3] for r in D["dist"][sx])
        assert abs(s - D["tot"][sx]["cnt"]) <= 2, ("第3表 階級の合計が計と合わない", sx, s, D["tot"][sx]["cnt"])
    total = D["tot"]["計"]["cnt"]
    s = sum(D["size_tot"][k]["計"]["cnt"] for k, _, _ in KIBO)
    assert abs(s - total) <= 2, ("第4表 規模の合計が全体と合わない", s, total)
    s = sum(D["ind_tot"][k]["計"]["cnt"] for k, _, _, _ in GYOSHU)
    assert abs(s - total) <= 2, ("第8表 業種の合計が全体と合わない", s, total)
    assert len(D["dist"]["計"]) == 14, "給与階級の数が想定(14)と違う"


# ---------------------------------------------------------------- 計算(推計はこの2つだけ)

def above(dist, x):
    """X万円を超える人数と、補間を使ったか。X が階級の上限ちょうどなら表の値そのもの"""
    n, interp = 0.0, False
    for lab, lo, hi, cnt, avg in dist:
        if lo >= x:
            n += cnt
        elif hi is not None and lo < x < hi:
            n += cnt * (hi - x) / (hi - lo)
            interp = True
        elif hi is None and x > lo:
            return None, True          # 最上位の超えの中は分からない
    return n, interp


def share(dist, x):
    tot = sum(r[3] for r in dist)
    n, interp = above(dist, x)
    return (None if n is None or not tot else n / tot), interp


def threshold(dist, p):
    """上位 p(0〜1)に入る年収(万円)。above() の逆。最上位の超えに入る時は None"""
    tot = sum(r[3] for r in dist)
    need, cum = tot * p, 0.0
    for lab, lo, hi, cnt, avg in reversed(dist):
        if cnt and cum + cnt >= need:
            if hi is None:
                return None
            return hi - (hi - lo) * (need - cum) / cnt
        cum += cnt
    return None


def median(dist):
    tot = sum(r[3] for r in dist)
    cum = 0.0
    for lab, lo, hi, cnt, avg in dist:
        if cnt and cum + cnt >= tot / 2 and hi is not None:
            return lo + (hi - lo) * (tot / 2 - cum) / cnt
        cum += cnt
    return None


# ---------------------------------------------------------------- 表示ヘルパ

def man(k):
    """千円 -> 万円(整数)"""
    return "{:,}".format(int(round(k / 10.0)))


def nin(n):
    """人数 -> 約◯万人(1万人未満は人)"""
    return ("約{:,}万人".format(int(round(n / 10000.0)))) if n >= 10000 else "約{:,}人".format(int(round(n)))


def pct(p, nd=1):
    return ("{:.%df}%%" % nd).format(p * 100)


def blab(lab):
    return lab.replace("～", "〜")


def age_disp(lab):
    return lab.replace("～", "〜")


def med_word(x, m):
    d = (x - m) / m
    return "真ん中%s%s" % ("より" if abs(d) < 0.2 else "を大きく", ("少し上" if d > 0 else "少し下") if abs(d) < 0.2 else ("上回る位置" if d > 0 else "下回る位置"))


def men_html(D, x):
    """男女別に見た割合の表と、男性の給与階級の分布。数字は全部 share / above から"""
    rows = []
    for y in [y for y in JOUI_X if 400 <= y <= 1000]:
        cells = ["{:,}万円".format(y)] + [pct(share(D["dist"][s], y)[0]) for s in ("計", "男", "女")] + [nin(above(D["dist"]["男"], y)[0])]
        rows.append(["<b>%s</b>" % c for c in cells] if y == x else ['<a href="/nenshu/joui/%d/">%s</a>' % (y, cells[0])] + cells[1:])
    return ('<h2 class="ct-h2">男女別: 年収ごとの「超える人の割合」</h2>'
            + B.table(["年収", "男女計", "男性", "女性", "超える男性の人数"], rows, num_cols=(1, 2, 3, 4))
            + '<h2 class="ct-h2">男性の給与階級別の人数と割合</h2>' + dist_table(D["dist"]["男"], (x // 100 + 1) * 100))


def note_html(interp=False, med=False):
    extra = ""
    if interp:
        extra += ("給与階級の区切り(1,000万円までは100万円ごと、その上は500万円ごと)の途中にあたる値と「上位◯%に入る年収」は、階級の中で人数が均等に分かれていると仮定した当サイトの推計です"
                  "(X万円を超える人数=上の階級の人数+その階級の人数×(階級の上限−X)÷階級の幅)。")
    if med:
        extra += "中央値も同じ仮定で、下から数えて半分に当たる給与階級の中を直線で補った推計です。"
    return ('<p class="ct-note">出典: 「民間給与実態統計調査(令和7年分)」(国税庁)(<a href="%s" rel="noopener" target="_blank" style="overflow-wrap:anywhere">%s</a>)を加工して作成。'
            '<a href="%s" rel="noopener" target="_blank">公共データ利用規約(第1.0版)</a>に基づいて利用しています(<a href="%s" rel="noopener" target="_blank">国税庁の利用規約</a>)。'
            'このページは当サイトが作成したもので、国税庁が作成したものではありません。'
            '数値は1年を通じて勤務した給与所得者(正社員・パート・役員などを含む)の1年間の給与(給料・手当と賞与の合計。税や社会保険料を引く前の額)で、'
            '標本調査からの推計です。%s実際の年収や個人の位置を保証するものではありません。最終確認日: %s</p>'
            % (SRC_URL, SRC_URL, LICENSE_URL, TERMS_URL, extra, B.JP_TODAY))


def dataset_ld(path, name, desc):
    return {"@type": "Dataset", "name": name, "description": desc, "url": B.BASE + path,
            "creator": {"@type": "Organization", "name": "年収UPシミュレーター"},
            "isBasedOn": {"@type": "Dataset", "name": "民間給与実態統計調査(令和7年分)", "url": SRC_URL,
                          "creator": {"@type": "GovernmentOrganization", "name": "国税庁"}},
            "license": LICENSE_URL, "temporalCoverage": "2025", "spatialCoverage": "日本", "inLanguage": "ja",
            "dateModified": B.TODAY}


def ld(path, name, desc, faqs):
    g = [dataset_ld(path, name, desc)]
    if faqs:
        g.append({"@type": "FAQPage", "mainEntity": [
            {"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in faqs]})
    return {"@context": "https://schema.org", "@graph": g}


def faq_html(faqs):
    return ('<h2 class="ct-h2">よくある質問</h2><div class="ct-body">%s</div>'
            % "".join('<h3 class="ct-h3">%s</h3><p>%s</p>' % (B.esc(q), B.esc(a)) for q, a in faqs))


def stats_html(items):
    return ('<div class="ct-panel" style="display:grid;gap:var(--ct-s-4);grid-template-columns:repeat(auto-fit,minmax(min(100%%,150px),1fr));margin:var(--ct-s-4) 0">%s</div>'
            % "".join('<div class="ct-stat"><span class="ct-stat__label">%s</span><span class="ct-stat__value ct-num">%s</span>'
                      '<span class="ct-stat__note">%s</span></div>' % (B.esc(a), B.esc(b), B.esc(c)) for a, b, c in items))


def early(page_id, aff, topic):
    """最初の表の直後の導線。承認済みの提携先がある業種はその1件、無ければ診断へ(placement=nta_early)"""
    if aff:
        return B.aff_html(page_id, aff[:1], True, "nta_early")
    return ('<aside class="ct-panel ct-cta-card" aria-label="診断">'
            '<p class="ct-eyebrow">4つの質問・30秒・登録不要</p>'
            '<h2 class="ct-h3">%sと比べて、あなたの適正年収は?</h2>'
            '<p>統計は全体の目安です。業種・年代・今後の志向を選ぶと、あなたの適正年収と上げられる金額の目安がわかります。</p>'
            '<a class="ct-btn ct-btn--primary" href="/?src=nta_early#form" onclick="if(window.gtag)gtag(\'event\',\'internal_click\','
            "{src:'%s',to:'diagnosis',placement:'nta_early'})\">無料で診断する</a>%s</aside>"
            % (B.esc(topic), B.esc(page_id), B.age_row(page_id, "/?src=nta_early#form", "nta_early")))


def joui_early(page_id, x):
    """「年収◯万円は上位何%」の最初の数字のすぐ下の入口(2026-12-24)。押した年代と、見ていた年収を選んだ状態で診断が開く。
    ChatGPT などから集計ページに来た人が56日で1人も診断へ進まず、前の入口は表の後ろで、年収も選び直しだった。
    値は sessionStorage で渡す(受け取りは index.html の「計算から来た人」)。JS が動かない時は普通の診断へ開くだけ"""
    btns = "".join('<a class="ct-btn" href="/?src=joui_age#form" data-age="%s">%s</a>' % (v, lab)
                   for v, lab in (("20", "20〜30歳"), ("30", "31〜40歳"), ("40", "41〜50歳"), ("50", "51歳以上")))
    return ('<aside class="ct-panel ct-cta-card" id="joui-age" style="margin:var(--ct-s-4) 0" aria-label="診断">'
            '<p class="ct-eyebrow">登録不要・無料</p>'
            '<h2 class="ct-h3">年収%s万円は、あなたの適正年収より高い?低い?</h2>'
            '<p>年代を選ぶと、この年収を入れた状態で診断が開きます。残りは業種と志向の2問です。</p>'
            '<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(8.5rem,1fr));gap:var(--ct-s-3)">%s</div></aside>'
            '<script>document.querySelectorAll("#joui-age a").forEach(function(a){a.addEventListener("click",function(){'
            'try{sessionStorage.setItem("nenshu_calc",JSON.stringify({age:a.dataset.age,income:%d}))}catch(e){}'
            "if(window.gtag)gtag('event','internal_click',{src:'%s',to:'diagnosis',placement:'joui_age',transport_type:'beacon'})})});</script>"
            % ("{:,}".format(x), btns, x, B.esc(page_id)))


def pr_note(aff):
    return '<p class="ct-note" style="border:0;padding:0">本ページは転職サービスのアフィリエイト広告(PR)を含みます。</p>' if aff else ""


def related(title, links):
    return ('<nav class="ct-related" aria-label="関連ページ"><h2 class="ct-h3">%s</h2><ul>%s</ul>'
            '<ul style="margin-top:var(--ct-s-3)">'
            '<li><a href="/nenshu/joui/">年収は上位何%%?(早見表)</a></li><li><a href="/nenshu/kibo/">従業員規模別の平均年収</a></li>'
            '<li><a href="/nenshu/gyoshu/">業種別の平均年収</a></li><li><a href="/nenshu/nenrei/">年齢別の平均年収</a></li>'
            '<li><a href="/nenshu/">職種別・都道府県別の平均年収一覧</a></li></ul></nav>'
            % (B.esc(title), "".join('<li><a href="%s">%s</a></li>' % (u, B.esc(t)) for u, t in links)))


def dist_table(dist, hl=None):
    tot = sum(r[3] for r in dist)
    rows, cum_above = [], tot
    for lab, lo, hi, cnt, avg in dist:
        cum_above -= cnt
        name = blab(lab) if lo == 0 else ("%s万円超〜%s" % ("{:,}".format(lo), blab(lab))) if hi else blab(lab)
        mark = "<b>%s</b>" % B.esc(name) if hl is not None and hi == hl else B.esc(name)
        rows.append([mark, "{:,}".format(int(cnt)), pct(cnt / tot), pct(cum_above / tot) if hi else "—"])
    return B.table(["給与階級", "人数(人)", "割合", "この階級より上の割合"], rows, num_cols=(1, 2, 3))


def page(path, title, desc, crumbs, body, ldobj):
    B.wr(B.REPO / path.strip("/") / "index.html", B.page_shell(path, title, desc, crumbs, body, ldobj))


def section(eyebrow, h1, lead, inner):
    return ('<section class="ct-section" style="padding-top:var(--ct-s-4)"><p class="ct-eyebrow">%s</p>'
            '<h1 class="ct-h1">%s</h1><p class="ct-lead">%s</p>%s</section>' % (B.esc(eyebrow), B.esc(h1), B.esc(lead), inner))


EYEBROW = "国税庁 民間給与実態統計調査(令和7年分)"


# ---------------------------------------------------------------- 段階

def levels():
    try:
        t = (json.loads(CONF.read_text()).get("nta") or {}).get("types") or {}
    except Exception:
        t = {}
    return {k: int((t.get(k) or {}).get("level", 1)) for k in TYPES}


# ---------------------------------------------------------------- ページ生成

def build(jobs):
    """戻り値: (sitemap の [(path, priority)], /nenshu/ 一覧に足す HTML, トップの内部リンクに足す HTML)"""
    D = load()
    lv = levels()
    flat = {}
    for lst in jobs.values():
        for s in lst:
            if not s.get("dead"):
                flat.setdefault(s["key"], s)
    top_aff = B.top_affiliates(jobs)
    urls, made = [], {t: [] for t in TYPES}
    total = D["tot"]["計"]
    all_avg, all_cnt = total["avg"], total["cnt"]
    med = {sx: median(D["dist"][sx]) for sx in ("計", "男", "女")}

    def emit(t, path, title, desc, crumbs, body, ldobj, pr="0.5"):
        page(path, title, desc, crumbs, body, ldobj)
        urls.append((path, pr))
        made[t].append(path)

    # ===== 上位何%
    if lv["joui"] >= 1:
        hub = "/nenshu/joui/"
        crumbs0 = [("年収UPシミュレーター", "/"), ("平均年収一覧", "/nenshu/"), ("年収は上位何%", hub)]
        for x in JOUI_X:
            for sx, sslug, sname in (SEXES if lv["joui"] >= 2 else SEXES[:1]):
                dist = D["dist"][sx]
                p, interp = share(dist, x)
                if p is None:
                    continue
                n, _ = above(dist, x)
                who = "" if sx == "計" else sname
                path = "/nenshu/joui/%d/" % x + (sslug + "/" if sslug else "")
                pid = "joui%d%s" % (x, sslug or "")
                pm, _ = share(D["dist"]["男"], x)
                pf, _ = share(D["dist"]["女"], x)
                tot_sx = D["tot"][sx]
                sents = ["国税庁の民間給与実態統計調査(令和7年分)によると、1年を通じて勤務した%s給与所得者%sのうち、1年間の給与が%s万円を超える人は%sで、全体の約%sです。"
                         % (who + "の" if who else "", nin(tot_sx["cnt"]), "{:,}".format(x), nin(n), pct(p))]
                if sx == "計":
                    sents.append("男女別に見ると、%s万円を超える人の割合は男性が約%s、女性が約%sです。" % ("{:,}".format(x), pct(pm), pct(pf)))
                else:
                    sents.append("男女計では、%s万円を超える人は約%sです。" % ("{:,}".format(x), pct(share(D["dist"]["計"], x)[0])))
                sents.append("%s平均給与は約%s万円、中央値(推計)は約%s万円です。平均は一部の高い給与に引き上げられるため、この統計でも中央値を上回っています。"
                             % ("全体の" if sx == "計" else who + "全体の", man(tot_sx["avg"]), "{:,}".format(int(round(med[sx])))))
                if interp:
                    sents.append("%s万円は国税庁の給与階級の区切り(1,000万円までは100万円ごと、その上は500万円ごと)の途中にあたるため、この割合は階級の中で人数が均等と仮定した推計です。" % "{:,}".format(x))
                # 業種別・規模別の「X万円を超える人の割合」
                ind_rows = []
                for g, slug, disp, _ in GYOSHU:
                    q, _ = share(D["ind"][g]["計"], x)
                    if q is not None:
                        ind_rows.append((q, '<a href="/nenshu/gyoshu/%s/">%s</a>' % (slug, B.esc(disp)) if lv["gyoshu"] >= 1 else B.esc(disp)))
                ind_rows.sort(key=lambda t: -t[0])
                size_rows = []
                for g, slug, disp in KIBO:
                    q, _ = share(D["size"][g]["計"], x)
                    if q is not None:
                        size_rows.append((('<a href="/nenshu/kibo/%s/">%s</a>' % (slug, B.esc(disp))) if lv["kibo"] >= 1 else B.esc(disp), pct(q)))
                faqs = [("年収%s万円は上位何%%ですか?" % "{:,}".format(x) if sx == "計" else "%sで年収%s万円は上位何%%ですか?" % (sname, "{:,}".format(x)),
                         "民間給与実態統計調査(令和7年分・国税庁)では、1年を通じて勤務した%s給与所得者のうち%s万円を超える人は約%sです%s。"
                         % (who + "の" if who else "", "{:,}".format(x), pct(p), "(階級の中を均等と仮定した推計)" if interp else "")),
                        ("この割合は手取りですか?", "いいえ。税や社会保険料を引く前の1年間の給与(給料・手当と賞与の合計)で数えた割合です。")]
                if ind_rows:
                    faqs.append(("年収%s万円を超える人が多い業種は?" % "{:,}".format(x),
                                 "%sを超える人の割合が最も高い業種は%sで約%sです(男女計)。" % ("{:,}万円".format(x), re.sub(r"<[^>]+>", "", ind_rows[0][1]), pct(ind_rows[0][0]))))
                near = [y for y in JOUI_X if y != x and abs(JOUI_X.index(y) - JOUI_X.index(x)) <= 3]
                links = [("/nenshu/joui/%d/%s" % (y, (sslug + "/") if sslug else ""), "年収%s万円は%s上位何%%?" % ("{:,}".format(y), (sname + "で") if sslug else "")) for y in near]
                if lv["joui"] >= 2:
                    links += [("/nenshu/joui/%d/%s" % (x, (s2 + "/") if s2 else ""), "年収%s万円は%s上位何%%?" % ("{:,}".format(x), (n2 + "で") if s2 else ""))
                              for _, s2, n2 in SEXES if s2 != sslug]
                men = sx == "計" and x in JOUI_MEN
                h1 = "年収%s万円は%s上位約%s【%d年分・国税庁】" % ("{:,}".format(x), (sname + "で") if sslug else "", pct(p), YEAR_W)
                if men:
                    h1 = "年収%d万円の男性は上位約%s(男女計は約%s)【%d年分・国税庁】" % (x, pct(pm), pct(p), YEAR_W)
                    lead_men = ("年収%d万円を超える人は、男性で約%s、女性で約%s、男女計で約%sです。男性の真ん中(中央値)は約%d万円なので、%d万円は男性の中では%s、働く人全体では真ん中(約%d万円)%sにあたります。"
                                % (x, pct(pm), pct(pf), pct(p), round(med["男"]), x, med_word(x, med["男"]), round(med["計"]), med_word(x, med["計"])[3:]))
                    faqs.insert(0, ("男性で年収%d万円は上位何%%ですか?" % x, "上位約%sです。1年を通じて勤務した男性の給与所得者のうち、%d万円を超える人は%sです(階級の中を均等と仮定した推計)。"
                                    % (pct(pm), x, nin(above(D["dist"]["男"], x)[0]))))
                body = section(EYEBROW, h1, lead_men if men else
                               "%s万円を超える人は%s(%s)。%s" % ("{:,}".format(x), nin(n), "推計" if interp else "表の値", "業種別・事業所の規模別の割合も載せています。" if sx == "計" else "男女計との比較も載せています。") + (joui_extra.lead(x) if sx == "計" else ""),
                               (page_entry.joui(D["dist"], x, pct(p)) if sx == "計" and page_entry.on("joui", x) else "")
                               + stats_html(([("%d万円を超える男性" % x, pct(pm), nin(above(D["dist"]["男"], x)[0])), ("%d万円を超える女性" % x, pct(pf), nin(above(D["dist"]["女"], x)[0]))] if men else [])
                                          + [("%s万円を超える人%s" % ("{:,}".format(x), "(男女計)" if men else ""), pct(p), nin(n)),
                                           ("平均給与", "%s万円" % man(tot_sx["avg"]), sname),
                                           ("中央値(推計)", "%s万円" % "{:,}".format(int(round(med[sx]))), sname)])
                               + joui_early(pid, x)
                               + '<div class="ct-body">%s</div>' % "".join("<p>%s</p>" % B.esc(s) for s in sents)
                               + (men_html(D, x) if men else "")
                               + (joui_extra.body(x, B.table) if sx == "計" else "")
                               + '<h2 class="ct-h2">給与階級別の人数と割合(%s)</h2>' % sname + dist_table(dist, x if not interp else None)
                               + ('<h2 class="ct-h2">業種別: 年収%s万円を超える人の割合</h2>' % "{:,}".format(x)
                                  + B.table(["業種", "割合(男女計)"], [[h, pct(q)] for q, h in ind_rows], num_cols=(1,), first_wrap=True) if ind_rows else "")
                               + ('<h2 class="ct-h2">事業所の規模別: 年収%s万円を超える人の割合</h2>' % "{:,}".format(x)
                                  + B.table(["事業所の従業員数", "割合(男女計)"], [list(r) for r in size_rows], num_cols=(1,)) if size_rows else "")
                               + faq_html(faqs) + B.cta_diagnosis(pid) + B.aff_html(pid, top_aff, False) + pr_note(top_aff)
                               + related("ほかの年収の位置", links) + note_html(interp, True))
                title = "年収%s万円は%s上位何%%?約%s|%d年分 国税庁の統計" % ("{:,}".format(x), (sname + "で") if sslug else "", pct(p), YEAR_W)
                if B.page_arm("nenshu_title_share", x // 100):
                    title = "年収%s万円を超える%sの割合は約%s|%s%d年分 国税庁の統計" % ("{:,}".format(x), sname if sslug else "人", pct(p), "" if sslug else "男性・女性別 ", YEAR_W)
                desc = ("年収%s万円を超える人は%s給与所得者の約%s(%s)。国税庁 民間給与実態統計調査(令和7年分)の給与階級別の人数から計算。男女別・業種別・従業員規模別の割合も掲載。"
                        % ("{:,}".format(x), (sname + "の") if sslug else "", pct(p), nin(n)))
                if men:   # 題の「男性」の%は男性の値(seo_keyword_inject の title_numbers_ok が同じ事を検査する)
                    title = "年収%d万円の男性は上位約%s|男女計・女性の割合も【国税庁 令和7年分】" % (x, pct(pm))
                    desc = ("年収%d万円を超える人は男性で約%s、女性で約%s、男女計で約%s。国税庁 民間給与実態統計調査(令和7年分)の給与階級別の人数から計算し、年収ごとの男女別の割合と男性の分布も掲載。"
                            % (x, pct(pm), pct(pf), pct(p)))
                crumbs = crumbs0 + [("年収%s万円%s" % ("{:,}".format(x), ("(" + sname + ")") if sslug else ""), path)]
                emit("joui", path, title, desc, crumbs, body,
                     ld(path, "年収%s万円を超える給与所得者の割合(%s・令和7年分)" % ("{:,}".format(x), sname), desc, faqs))
        # 早見表(ハブ)+ 自分の年収を入れると位置が出る小さな計算(ブラウザ内だけ・送信しない)
        rows = []
        for x in JOUI_X:
            p, interp = share(D["dist"]["計"], x)
            pm, _ = share(D["dist"]["男"], x)
            pf, _ = share(D["dist"]["女"], x)
            rows.append(['<a href="/nenshu/joui/%d/">%s万円</a>' % (x, "{:,}".format(x)), pct(p), pct(pm), pct(pf), "推計" if interp else "表の値"])
        js_dist = {sx: [[lo, hi, cnt] for _, lo, hi, cnt, _ in D["dist"][sx]] for sx in ("計", "男", "女")}
        calc = ('<form class="ct-panel ct-panel--raised" id="pos" style="margin:var(--ct-s-4) 0" onsubmit="return false">'
                '<div class="ct-field"><label class="ct-label" for="pos-x">あなたの年収(額面・万円)</label>'
                '<input class="ct-input ct-num" id="pos-x" type="number" inputmode="numeric" min="0" max="10000" step="10" placeholder="例 520"></div>'
                '<div class="ct-field" style="margin-top:var(--ct-s-3)"><label class="ct-label" for="pos-s">比べる相手</label>'
                '<select class="ct-select" id="pos-s"><option value="計">男女計</option><option value="男">男性</option><option value="女">女性</option></select></div>'
                '<p class="ct-lead" id="pos-out" aria-live="polite" style="margin-top:var(--ct-s-3)">年収を入れると、上位何%%かが出ます(入力は送信しません)。</p></form>'
                '<script>(function(){var D=%s,x=document.getElementById("pos-x"),s=document.getElementById("pos-s"),o=document.getElementById("pos-out");'
                'function f(){var v=parseFloat(x.value),d=D[s.value],t=0,n=0,i,r;if(!(v>=0)){return}for(i=0;i<d.length;i++)t+=d[i][2];'
                'for(i=0;i<d.length;i++){r=d[i];if(r[0]>=v)n+=r[2];else if(r[1]!==null&&v<r[1])n+=r[2]*(r[1]-v)/(r[1]-r[0]);else if(r[1]===null&&v>r[0]){o.textContent="2,500万円を超える部分は国税庁の表に区切りが無く、計算できません。";return}}'
                'o.textContent="年収"+v.toLocaleString()+"万円は上位約"+(n/t*100).toFixed(1)+"%%の位置です(それを超える人の割合)。";'
                'if(window.gtag&&!f.d){f.d=1;gtag("event","nta_calc",{page:"joui"})}}x.addEventListener("input",f);s.addEventListener("change",f)})();</script>'
                % json.dumps(js_dist))
        faqs = [("年収の中央値はいくらですか?", "民間給与実態統計調査(令和7年分)の給与階級別の人数から推計すると、男女計で約%s万円、男性で約%s万円、女性で約%s万円です(階級の中を均等と仮定した推計)。"
                  % tuple("{:,}".format(int(round(med[s]))) for s in ("計", "男", "女"))),
                ("年収1,000万円を超える人は何%ですか?", "1年を通じて勤務した給与所得者の約%sです(男性 約%s・女性 約%s)。"
                 % (pct(share(D["dist"]["計"], 1000)[0]), pct(share(D["dist"]["男"], 1000)[0]), pct(share(D["dist"]["女"], 1000)[0])))]
        body = section(EYEBROW, "年収は上位何%%?給与階級別の早見表【%d年分・国税庁】" % YEAR_W,
                       "1年を通じて勤務した給与所得者%sの給与の分布から、年収ごとの「それを超える人の割合」をまとめました。" % nin(all_cnt),
                       stats_html([("平均給与(男女計)", "%s万円" % man(all_avg), "表の値"), ("中央値(男女計)", "%s万円" % "{:,}".format(int(round(med["計"]))), "推計"),
                                   ("1,000万円を超える人", pct(share(D["dist"]["計"], 1000)[0]), "表の値")])
                       + calc
                       + '<h2 class="ct-h2">上位◯%に入る年収(推計)</h2>'
                       + B.table(["上位", "男女計", "男性", "女性"],
                                 [["%d%%" % int(q * 100) if q >= 0.01 else "%.1f%%" % (q * 100)]
                                  + [("約{:,}万円".format(int(round(v / 10.0) * 10)) if v else "2,500万円超") for v in (threshold(D["dist"][sx], q) for sx in ("計", "男", "女"))]
                                  for q in (0.5, 0.3, 0.2, 0.1, 0.05, 0.01)], num_cols=(1, 2, 3))
                       + '<h2 class="ct-h2">年収別: それを超える人の割合</h2>'
                       + B.table(["年収", "男女計", "男性", "女性", "値の種類"], rows, num_cols=(1, 2, 3))
                       + '<h2 class="ct-h2">給与階級別の人数と割合(男女計)</h2>' + dist_table(D["dist"]["計"])
                       + faq_html(faqs) + B.cta_diagnosis("joui-index") + B.aff_html("joui-index", top_aff, False) + pr_note(top_aff)
                       + related("年収ごとのページ", [("/nenshu/joui/%d/" % x, "年収%s万円は上位何%%?" % "{:,}".format(x)) for x in (400, 500, 600, 700, 800, 1000)])
                       + note_html(True, True))
        desc = "年収◯万円は上位何%?国税庁 民間給与実態統計調査(令和7年分)の給与階級別の人数から、年収200万〜2,500万円の位置を男女別に掲載。年収を入れると位置が分かります。"
        emit("joui", hub, "年収は上位何%%?早見表と計算|%d年分 国税庁の統計(男女別)" % YEAR_W, desc, crumbs0[:2] + [("年収は上位何%", hub)], body,
             ld(hub, "年収別の給与所得者の割合(令和7年分)", desc, faqs), "0.7")

    # ===== 事業所規模別
    if lv["kibo"] >= 1:
        hub = "/nenshu/kibo/"
        crumbs0 = [("年収UPシミュレーター", "/"), ("平均年収一覧", "/nenshu/"), ("従業員規模別", hub)]
        order = sorted(KIBO, key=lambda k: -D["size_tot"][k[0]]["計"]["avg"])
        rank = {k[0]: i + 1 for i, k in enumerate(order)}
        for g, slug, disp in KIBO:
            T = D["size_tot"][g]
            a, m, f = T["計"]["avg"], T.get("男", {}).get("avg"), T.get("女", {}).get("avg")
            path = "/nenshu/kibo/%s/" % slug
            pid = "kibo" + slug
            dist = D["size"][g]["計"]
            md = median(dist)
            diff = int(round((a - all_avg) / 10.0))
            sents = ["国税庁の民間給与実態統計調査(令和7年分)によると、従業員%sの事業所で1年を通じて勤務した人の平均給与は約%s万円です(%s)。"
                     % (disp, man(a), nin(T["計"]["cnt"])),
                     "全体の平均(約%s万円)と比べると%s、8つの規模区分のうち%sです。"
                     % (man(all_avg), ("約%s万円%s" % ("{:,}".format(abs(diff)), "高く" if diff > 0 else "低く")) if abs(diff) >= 1 else "ほぼ同じで",
                        "最も高い水準" if rank[g] == 1 else ("最も低い水準" if rank[g] == len(KIBO) else "高い方から%d番目" % rank[g]))]
            if m and f:
                sents.append("男女別では男性が約%s万円、女性が約%s万円です。" % (man(m), man(f)))
            sents.append("中央値(推計)は約%s万円です。" % "{:,}".format(int(round(md))))
            sents.append("ここでの規模は「事業所」(支店・工場など働く場所ごと)の従業員数で、会社全体の従業員数とは異なります。")
            ages = D["size_age"][g]
            age_rows = [[age_disp(al) if lv["kibo"] < 2 or s not in [x[1] for x in AGES_CELL] or (ages["計"].get(al, {}).get("cnt") or 0) < MIN_CELL_KIBO
                         else '<a href="/nenshu/kibo/%s/%s/">%s</a>' % (slug, s, age_disp(al)),
                         man(ages["計"][al]["avg"]), man(ages["男"][al]["avg"]) if ages["男"].get(al, {}).get("avg") else "—",
                         man(ages["女"][al]["avg"]) if ages["女"].get(al, {}).get("avg") else "—", "{:,}".format(int(ages["計"][al]["cnt"]))]
                        for al, s in AGES if ages["計"].get(al, {}).get("avg")]
            th_rows = [["%s万円" % "{:,}".format(x), pct(share(dist, x)[0]), pct(share(D["dist"]["計"], x)[0])] for x in THRESH]
            faqs = [("従業員%sの事業所の平均年収は?" % disp, "民間給与実態統計調査(令和7年分・国税庁)では約%s万円です(男性 約%s万円・女性 約%s万円)。" % (man(a), man(m), man(f))),
                    ("従業員%sの事業所で年収600万円を超える人は?" % disp, "約%sです(全体では約%s)。" % (pct(share(dist, 600)[0]), pct(share(D["dist"]["計"], 600)[0]))),
                    ("従業員数は会社全体の人数ですか?", "いいえ。この調査の規模は事業所(働く場所)ごとの従業員数です。大きな会社の小さな支店は小さい規模に数えられます。")]
            body = section(EYEBROW, "従業員%sの事業所の平均年収は約%s万円【%d年分】" % (disp, man(a), YEAR_W),
                           "全体の平均は約%s万円。男女別・年齢別・年収の分布を国税庁の統計で確認できます。" % man(all_avg),
                           stats_html([("平均給与", "%s万円" % man(a), "男女計"), ("中央値(推計)", "%s万円" % "{:,}".format(int(round(md))), "男女計"),
                                       ("年収600万円を超える人", pct(share(dist, 600)[0]), "全体 " + pct(share(D["dist"]["計"], 600)[0]))])
                           + '<div class="ct-body">%s</div>' % "".join("<p>%s</p>" % B.esc(s) for s in sents)
                           + '<h2 class="ct-h2">年齢別の平均給与(従業員%s)</h2>' % disp
                           + B.table(["年齢", "男女計(万円)", "男性(万円)", "女性(万円)", "人数(人)"], age_rows, num_cols=(1, 2, 3, 4))
                           + early(pid, [], "従業員%sの事業所の平均" % disp)
                           + '<h2 class="ct-h2">年収◯万円を超える人の割合</h2>'
                           + B.table(["年収", "従業員%s" % disp, "全体"], th_rows, num_cols=(1, 2))
                           + '<h2 class="ct-h2">給与階級別の人数と割合</h2>' + dist_table(dist)
                           + '<h2 class="ct-h2">規模別の比較</h2>'
                           + B.table(["事業所の従業員数", "平均給与(万円)", "人数(人)"],
                                     [["<b>%s</b>" % B.esc(d2) if g2 == g else '<a href="/nenshu/kibo/%s/">%s</a>' % (s2, B.esc(d2)),
                                       man(D["size_tot"][g2]["計"]["avg"]), "{:,}".format(int(D["size_tot"][g2]["計"]["cnt"]))] for g2, s2, d2 in KIBO], num_cols=(1, 2))
                           + faq_html(faqs) + B.cta_diagnosis(pid) + B.aff_html(pid, top_aff, False) + pr_note(top_aff)
                           + related("ほかの規模", [("/nenshu/kibo/%s/" % s2, "従業員%sの事業所の平均年収" % d2) for g2, s2, d2 in KIBO if g2 != g][:7])
                           + note_html(False, True))
            title = "従業員%sの職場(事業所)の平均年収は約%s万円|%d年分 国税庁" % (disp, man(a), YEAR_W)
            desc = ("従業員%sの事業所の平均年収は約%s万円(男性 約%s万円・女性 約%s万円)。国税庁 民間給与実態統計調査(令和7年分)から年齢別・年収の分布・規模別の比較を掲載。"
                    % (disp, man(a), man(m), man(f)))
            emit("kibo", path, title, desc, crumbs0 + [("従業員" + disp, path)], body, ld(path, "従業員%sの事業所の給与(令和7年分)" % disp, desc, faqs))
            # 掛け合わせ: 規模 × 年齢
            if lv["kibo"] >= 2:
                for al, s in AGES_CELL:
                    c = ages["計"].get(al) or {}
                    if (c.get("cnt") or 0) < MIN_CELL_KIBO:
                        continue
                    allc = D["size_age"]["合計"]["計"][al]
                    emit("kibo", *cell_page("/nenshu/kibo/%s/%s/" % (slug, s), "従業員%sの事業所の%s" % (disp, age_disp(al)),
                                            c, allc, "全規模の%s" % age_disp(al), T["計"], "従業員%sの全年齢" % disp,
                                            [("男性", ages["男"].get(al)), ("女性", ages["女"].get(al))],
                                            [["<b>%s</b>" % B.esc(d2) if g2 == g else ('<a href="/nenshu/kibo/%s/%s/">%s</a>' % (s2, s, B.esc(d2))
                                              if (D["size_age"][g2]["計"].get(al, {}).get("cnt") or 0) >= MIN_CELL_KIBO else B.esc(d2)),
                                              man(D["size_age"][g2]["計"][al]["avg"])] for g2, s2, d2 in KIBO if D["size_age"][g2]["計"].get(al, {}).get("avg")],
                                            "事業所の従業員数", crumbs0 + [("従業員" + disp, path)], "kibo%s_%s" % (slug, s), top_aff, False,
                                            [("/nenshu/kibo/%s/" % slug, "従業員%sの事業所の平均年収" % disp), ("/nenshu/nenrei/%s/" % s, "%sの平均年収" % age_disp(al))]))
        rows = [['<a href="/nenshu/kibo/%s/">%s</a>' % (s, B.esc(d)), man(D["size_tot"][g]["計"]["avg"]), man(D["size_tot"][g]["男"]["avg"]),
                 man(D["size_tot"][g]["女"]["avg"]), "{:,}".format(int(D["size_tot"][g]["計"]["cnt"]))] for g, s, d in KIBO]
        big, small = D["size_tot"]["5,000人以上"]["計"]["avg"], D["size_tot"]["１～４人"]["計"]["avg"]
        faqs = [("従業員の多い会社ほど年収は高いですか?", "事業所の規模別では、1〜4人が約%s万円、5,000人以上が約%s万円です。ただし最も高いのは1,000〜4,999人(約%s万円)で、人数の順にきれいに並ぶわけではありません。"
                 % (man(small), man(big), man(D["size_tot"]["1,000人以上"]["計"]["avg"])))]
        body = section(EYEBROW, "従業員規模別の平均年収【%d年分・国税庁】" % YEAR_W,
                       "事業所の従業員数ごとに、1年を通じて勤務した人の平均給与をまとめました(全体 約%s万円)。" % man(all_avg),
                       B.table(["事業所の従業員数", "男女計(万円)", "男性(万円)", "女性(万円)", "人数(人)"], rows, num_cols=(1, 2, 3, 4))
                       + '<div class="ct-body"><p>%s</p></div>' % B.esc("ここでの規模は「事業所」(支店・工場など働く場所ごと)の従業員数です。会社全体の従業員数で分けた数字ではありません。")
                       + faq_html(faqs) + B.cta_diagnosis("kibo-index") + B.aff_html("kibo-index", top_aff, False) + pr_note(top_aff)
                       + related("規模ごとのページ", [("/nenshu/kibo/%s/" % s, "従業員%s" % d) for _, s, d in KIBO]) + note_html())
        desc = "従業員1〜4人から5,000人以上まで、事業所の規模別の平均年収を男女別に掲載。国税庁 民間給与実態統計調査(令和7年分)より。"
        emit("kibo", hub, "従業員規模別の平均年収|%d年分 国税庁(事業所の従業員数別)" % YEAR_W, desc, crumbs0, body,
             ld(hub, "事業所規模別の平均給与(令和7年分)", desc, faqs), "0.7")

    # ===== 業種別
    if lv["gyoshu"] >= 1:
        hub = "/nenshu/gyoshu/"
        crumbs0 = [("年収UPシミュレーター", "/"), ("平均年収一覧", "/nenshu/"), ("業種別", hub)]
        order = sorted(GYOSHU, key=lambda k: -D["ind_tot"][k[0]]["計"]["avg"])
        rank = {k[0]: i + 1 for i, k in enumerate(order)}
        for g, slug, disp, akeys in GYOSHU:
            T = D["ind_tot"][g]
            a, m, f = T["計"]["avg"], T["男"]["avg"], T["女"]["avg"]
            path = "/nenshu/gyoshu/%s/" % slug
            pid = "gyo" + slug
            dist = D["ind"][g]["計"]
            md = median(dist)
            diff = int(round((a - all_avg) / 10.0))
            aff = [flat[k] for k in akeys if k in flat]
            sents = ["国税庁の民間給与実態統計調査(令和7年分)によると、%sで1年を通じて勤務した人の平均給与は約%s万円です(%s)。" % (disp, man(a), nin(T["計"]["cnt"])),
                     "全体の平均(約%s万円)と比べると%s、14業種のうち%sです。"
                     % (man(all_avg), ("約%s万円%s" % ("{:,}".format(abs(diff)), "高く" if diff > 0 else "低く")) if abs(diff) >= 1 else "ほぼ同じで",
                        "最も高い水準" if rank[g] == 1 else ("最も低い水準" if rank[g] == len(GYOSHU) else "高い方から%d番目" % rank[g])),
                     "男女別では男性が約%s万円、女性が約%s万円で、中央値(推計)は約%s万円です。" % (man(m), man(f), "{:,}".format(int(round(md))))]
            ia = D["ind_age"][g]
            al_ok = [(al, s) for al, s in AGES if (ia.get(al) or {}).get("avg")]
            if len(al_ok) >= 4:
                pk = max(al_ok, key=lambda t: ia[t[0]]["avg"])
                sents.append("年齢別では%sが約%s万円で最も高くなっています。" % (age_disp(pk[0]), man(ia[pk[0]]["avg"])))
            age_rows = [[('<a href="/nenshu/gyoshu/%s/%s/">%s</a>' % (slug, s, age_disp(al)))
                         if lv["gyoshu"] >= 2 and (al, s) in AGES_CELL and (ia[al].get("cnt") or 0) >= MIN_CELL_GYO else age_disp(al),
                         man(ia[al]["avg"]), man(D["size_age"]["合計"]["計"][al]["avg"]), "{:,}".format(int(ia[al]["cnt"]))] for al, s in al_ok]
            th_rows = [["%s万円" % "{:,}".format(x), pct(share(dist, x)[0]), pct(share(D["dist"]["計"], x)[0])] for x in THRESH]
            faqs = [("%sの平均年収は?" % disp, "民間給与実態統計調査(令和7年分・国税庁)では約%s万円です(男性 約%s万円・女性 約%s万円)。" % (man(a), man(m), man(f))),
                    ("%sで年収600万円を超える人は?" % disp, "約%sです(全業種では約%s)。" % (pct(share(dist, 600)[0]), pct(share(D["dist"]["計"], 600)[0])))]
            body = section(EYEBROW, "%sの平均年収は約%s万円【%d年分・国税庁】" % (disp, man(a), YEAR_W),
                           "14業種中%d番目。男女別・年齢別・年収の分布を国税庁の統計で確認できます。" % rank[g],
                           stats_html([("平均給与", "%s万円" % man(a), "男女計"), ("中央値(推計)", "%s万円" % "{:,}".format(int(round(md))), "男女計"),
                                       ("年収600万円を超える人", pct(share(dist, 600)[0]), "全業種 " + pct(share(D["dist"]["計"], 600)[0]))])
                           + '<div class="ct-body">%s</div>' % "".join("<p>%s</p>" % B.esc(s) for s in sents)
                           + '<h2 class="ct-h2">年齢別の平均給与(%s)</h2>' % disp
                           + B.table(["年齢", "%s(万円)" % ("この業種" if len(disp) > 8 else disp), "全業種(万円)", "人数(人)"], age_rows, num_cols=(1, 2, 3))
                           + early(pid, aff, disp + "の平均")
                           + '<h2 class="ct-h2">年収◯万円を超える人の割合</h2>'
                           + B.table(["年収", "この業種", "全業種"], th_rows, num_cols=(1, 2))
                           + '<h2 class="ct-h2">給与階級別の人数と割合</h2>' + dist_table(dist)
                           + '<h2 class="ct-h2">業種別の比較</h2>'
                           + B.table(["業種", "平均給与(万円)"], [["<b>%s</b>" % B.esc(d2) if g2 == g else '<a href="/nenshu/gyoshu/%s/">%s</a>' % (s2, B.esc(d2)),
                                                            man(D["ind_tot"][g2]["計"]["avg"])] for g2, s2, d2, _ in order], num_cols=(1,), first_wrap=True)
                           + faq_html(faqs) + B.cta_diagnosis(pid) + B.aff_html(pid, aff[1:] if aff else top_aff, bool(aff)) + pr_note(aff or top_aff)
                           + related("ほかの業種", [("/nenshu/gyoshu/%s/" % s2, "%sの平均年収" % d2) for g2, s2, d2, _ in order if g2 != g][:8])
                           + note_html(False, True))
            title = "%sの平均年収は約%s万円|%d年分 国税庁 男女別・年齢別" % (disp, man(a), YEAR_W)
            if len(title) > 60:
                title = "%sの平均年収は約%s万円|%d年分 国税庁" % (disp, man(a), YEAR_W)
            desc = ("%sの平均年収は約%s万円(男性 約%s万円・女性 約%s万円・14業種中%d番目)。国税庁 民間給与実態統計調査(令和7年分)から年齢別・年収の分布を掲載。"
                    % (disp, man(a), man(m), man(f), rank[g]))
            emit("gyoshu", path, title, desc, crumbs0 + [(disp, path)], body, ld(path, "%sの給与(令和7年分)" % disp, desc, faqs))
            if lv["gyoshu"] >= 2:
                for al, s in AGES_CELL:
                    c = ia.get(al) or {}
                    if (c.get("cnt") or 0) < MIN_CELL_GYO:
                        continue
                    emit("gyoshu", *cell_page("/nenshu/gyoshu/%s/%s/" % (slug, s), "%sの%s" % (disp, age_disp(al)),
                                              c, D["size_age"]["合計"]["計"][al], "全業種の%s" % age_disp(al), T["計"], "%sの全年齢" % disp, [],
                                              [["<b>%s</b>" % B.esc(d2) if g2 == g else ('<a href="/nenshu/gyoshu/%s/%s/">%s</a>' % (s2, s, B.esc(d2))
                                                if (D["ind_age"][g2].get(al) or {}).get("cnt", 0) and D["ind_age"][g2][al]["cnt"] >= MIN_CELL_GYO else B.esc(d2)),
                                                man(D["ind_age"][g2][al]["avg"])] for g2, s2, d2, _ in order if (D["ind_age"][g2].get(al) or {}).get("avg")],
                                              "業種", crumbs0 + [(disp, path)], "gyo%s_%s" % (slug, s), aff or top_aff, bool(aff),
                                              [("/nenshu/gyoshu/%s/" % slug, "%sの平均年収" % disp), ("/nenshu/nenrei/%s/" % s, "%sの平均年収" % age_disp(al))]))
        rows = [['<a href="/nenshu/gyoshu/%s/">%s</a>' % (s, B.esc(d)), man(D["ind_tot"][g]["計"]["avg"]), man(D["ind_tot"][g]["男"]["avg"]),
                 man(D["ind_tot"][g]["女"]["avg"]), "{:,}".format(int(D["ind_tot"][g]["計"]["cnt"]))] for g, s, d, _ in order]
        hi, lo = order[0], order[-1]
        faqs = [("平均年収が高い業種は?", "民間給与実態統計調査(令和7年分)では%sが約%s万円で最も高く、%sが約%s万円で最も低くなっています。"
                 % (hi[2], man(D["ind_tot"][hi[0]]["計"]["avg"]), lo[2], man(D["ind_tot"][lo[0]]["計"]["avg"])))]
        body = section(EYEBROW, "業種別の平均年収ランキング【%d年分・国税庁】" % YEAR_W,
                       "14業種の平均給与を男女別にまとめました(全体 約%s万円)。" % man(all_avg),
                       B.table(["業種", "男女計(万円)", "男性(万円)", "女性(万円)", "人数(人)"], rows, num_cols=(1, 2, 3, 4), first_wrap=True)
                       + faq_html(faqs) + B.cta_diagnosis("gyoshu-index") + B.aff_html("gyoshu-index", top_aff, False) + pr_note(top_aff)
                       + related("業種ごとのページ", [("/nenshu/gyoshu/%s/" % s, d) for _, s, d, _ in order]) + note_html())
        desc = "14業種の平均年収を男女別のランキングで掲載。国税庁 民間給与実態統計調査(令和7年分)より。業種ごとの年齢別・年収の分布も確認できます。"
        emit("gyoshu", hub, "業種別の平均年収ランキング|%d年分 国税庁(男女別)" % YEAR_W, desc, crumbs0, body,
             ld(hub, "業種別の平均給与(令和7年分)", desc, faqs), "0.7")

    # ===== 年齢別
    if lv["nenrei"] >= 1:
        hub = "/nenshu/nenrei/"
        crumbs0 = [("年収UPシミュレーター", "/"), ("平均年収一覧", "/nenshu/"), ("年齢別", hub)]
        SA = D["size_age"]["合計"]
        for al, s in AGES:
            for sx, sslug, sname in (SEXES if lv["nenrei"] >= 2 else SEXES[:1]):
                c = SA[sx].get(al)
                if not c or not c.get("avg"):
                    continue
                path = "/nenshu/nenrei/%s/" % s + (sslug + "/" if sslug else "")
                pid = "nen%s%s" % (s, sslug or "")
                who = ("" if sx == "計" else sname)
                lab = age_disp(al) + (("の" + who) if who else "")
                i = [x[1] for x in AGES].index(s)
                nb = [AGES[j] for j in (i - 1, i + 1) if 0 <= j < len(AGES)]
                sents = ["国税庁の民間給与実態統計調査(令和7年分)によると、1年を通じて勤務した%sの平均給与は約%s万円です(%s)。" % (lab, man(c["avg"]), nin(c["cnt"]))]
                if sx == "計":
                    sents.append("男女別では男性が約%s万円、女性が約%s万円です。" % (man(SA["男"][al]["avg"]), man(SA["女"][al]["avg"])))
                sents.append("全年齢の%s平均(約%s万円)と比べると%s。" % ((who + "の") if who else "", man(SA[sx]["合計"]["avg"]),
                             ("約%s万円%s" % ("{:,}".format(abs(int(round((c["avg"] - SA[sx]["合計"]["avg"]) / 10.0)))), "高い水準です" if c["avg"] > SA[sx]["合計"]["avg"] else "低い水準です"))
                             if abs(c["avg"] - SA[sx]["合計"]["avg"]) >= 10 else "ほぼ同じです"))
                size_rows = [[('<a href="/nenshu/kibo/%s/%s/">%s</a>' % (s2, s, B.esc(d2)))
                              if sx == "計" and lv["kibo"] >= 2 and (al, s) in AGES_CELL and (D["size_age"][g2]["計"].get(al, {}).get("cnt") or 0) >= MIN_CELL_KIBO
                              else (('<a href="/nenshu/kibo/%s/">%s</a>' % (s2, B.esc(d2))) if lv["kibo"] >= 1 else B.esc(d2)),
                              man(D["size_age"][g2][sx][al]["avg"])]
                             for g2, s2, d2 in KIBO if (D["size_age"][g2][sx].get(al) or {}).get("avg")]
                ind_rows = []
                if sx == "計":
                    for g2, s2, d2, _ in GYOSHU:
                        v = (D["ind_age"][g2].get(al) or {})
                        if v.get("avg"):
                            ind_rows.append((v["avg"], ('<a href="/nenshu/gyoshu/%s/%s/">%s</a>' % (s2, s, B.esc(d2)))
                                             if lv["gyoshu"] >= 2 and (al, s) in AGES_CELL and (v.get("cnt") or 0) >= MIN_CELL_GYO
                                             else (('<a href="/nenshu/gyoshu/%s/">%s</a>' % (s2, B.esc(d2))) if lv["gyoshu"] >= 1 else B.esc(d2))))
                    ind_rows.sort(key=lambda t: -t[0])
                faqs = [("%sの平均年収は?" % lab, "民間給与実態統計調査(令和7年分・国税庁)では約%s万円です。" % man(c["avg"]))]
                if ind_rows:
                    faqs.append(("%sで平均年収が高い業種は?" % lab, "%sが約%s万円で最も高くなっています(14業種)。" % (re.sub(r"<[^>]+>", "", ind_rows[0][1]), man(ind_rows[0][0]))))
                links = [("/nenshu/nenrei/%s/%s" % (s2, (sslug + "/") if sslug else ""), "%s%sの平均年収" % (age_disp(a2), ("の" + who) if who else "")) for a2, s2 in nb]
                if lv["nenrei"] >= 2:
                    links += [("/nenshu/nenrei/%s/%s" % (s, (s3 + "/") if s3 else ""), "%s%sの平均年収" % (age_disp(al), ("の" + n3) if s3 else "")) for _, s3, n3 in SEXES if s3 != sslug]
                x_lead, x_body = nenrei_extra(s) if sx == "計" else ("", "")
                body = section(EYEBROW, "%sの平均年収は約%s万円【%d年分・国税庁】" % (lab, man(c["avg"]), YEAR_W),
                               "全年齢の平均は約%s万円。%s国税庁の統計で確認できます。" % (man(SA[sx]["合計"]["avg"]), "男女別・業種別・従業員規模別に" if sx == "計" else "従業員規模別に"),
                               (page_entry.nenrei([(age_disp(a2),) + tuple(int(round(SA[k][a2]["avg"] / 10.0)) for k in ("計", "男", "女"))
                                                   + ("" if a2 == AGES[0][0] else str(min(int(a2[:2]) // 10 * 10, 50)),) for a2, _ in AGES], i, lab)
                                if sx == "計" and page_entry.on("nenrei", s) else "")
                               + stats_html([("平均給与", "%s万円" % man(c["avg"]), lab), ("人数", nin(c["cnt"]), "推計")]
                                          + ([("男性 / 女性", "%s / %s万円" % (man(SA["男"][al]["avg"]), man(SA["女"][al]["avg"])), "平均給与")] if sx == "計" else []))
                               + '<div class="ct-body">%s</div>' % "".join("<p>%s</p>" % B.esc(t) for t in sents + [x_lead] * bool(x_lead))
                               + '<h2 class="ct-h2">年齢別の平均給与(%s)</h2>' % (who or "男女計")
                               + B.table(["年齢", "平均給与(万円)", "人数(人)"],
                                         [["<b>%s</b>" % age_disp(a2) if a2 == al else '<a href="/nenshu/nenrei/%s/%s">%s</a>' % (s2, (sslug + "/") if sslug else "", age_disp(a2)),
                                           man(SA[sx][a2]["avg"]), "{:,}".format(int(SA[sx][a2]["cnt"]))] for a2, s2 in AGES if SA[sx].get(a2)], num_cols=(1, 2)) + x_body
                               + early(pid, [], lab + "の平均")
                               + ('<h2 class="ct-h2">事業所の規模別(%s)</h2>' % lab + B.table(["事業所の従業員数", "平均給与(万円)"], size_rows, num_cols=(1,)) if size_rows else "")
                               + ('<h2 class="ct-h2">業種別(%s)</h2>' % lab + B.table(["業種", "平均給与(万円)"], [[h, man(v)] for v, h in ind_rows], num_cols=(1,), first_wrap=True) if ind_rows else "")
                               + faq_html(faqs) + B.cta_diagnosis(pid) + B.aff_html(pid, top_aff, False) + pr_note(top_aff)
                               + related("近い年齢", links) + note_html())
                title = "%sの平均年収は約%s万円|%d年分 国税庁 %s" % (lab, man(c["avg"]), YEAR_W, "男女別・業種別・規模別" if sx == "計" else "規模別")
                desc = ("%sの平均年収は約%s万円(%s)。国税庁 民間給与実態統計調査(令和7年分)から%s年齢別の比較を掲載。"
                        % (lab, man(c["avg"]), nin(c["cnt"]), "男女別・業種別・従業員規模別と" if sx == "計" else "従業員規模別と"))
                emit("nenrei", path, title, desc, crumbs0 + [(lab, path)], body, ld(path, "%sの給与(令和7年分)" % lab, desc, faqs))
        rows = [['<a href="/nenshu/nenrei/%s/">%s</a>' % (s, age_disp(al)), man(SA["計"][al]["avg"]), man(SA["男"][al]["avg"]), man(SA["女"][al]["avg"]),
                 "{:,}".format(int(SA["計"][al]["cnt"]))] for al, s in AGES]
        pk = max(AGES, key=lambda t: SA["計"][t[0]]["avg"])
        faqs = [("平均年収が最も高い年齢は?", "民間給与実態統計調査(令和7年分)では%sが約%s万円で最も高くなっています(男女計)。" % (age_disp(pk[0]), man(SA["計"][pk[0]]["avg"])))]
        body = section(EYEBROW, "年齢別の平均年収【%d年分・国税庁】" % YEAR_W, "5歳ごとの平均給与を男女別にまとめました(全体 約%s万円)。" % man(all_avg),
                       B.table(["年齢", "男女計(万円)", "男性(万円)", "女性(万円)", "人数(人)"], rows, num_cols=(1, 2, 3, 4))
                       + faq_html(faqs) + B.cta_diagnosis("nenrei-index") + B.aff_html("nenrei-index", top_aff, False) + pr_note(top_aff)
                       + related("年齢ごとのページ", [("/nenshu/nenrei/%s/" % s, "%sの平均年収" % age_disp(al)) for al, s in AGES]) + note_html())
        desc = "20代・30代・40代・50代など5歳ごとの平均年収を男女別に掲載。国税庁 民間給与実態統計調査(令和7年分)より。年齢ごとの業種別・規模別も確認できます。"
        emit("nenrei", hub, "年齢別の平均年収|%d年分 国税庁(男女別・5歳ごと)" % YEAR_W, desc, crumbs0, body,
             ld(hub, "年齢階層別の平均給与(令和7年分)", desc, faqs), "0.7")

    # 段階を下げた型のページは自動では消さない(公開ページの削除は UU の判断・2026-12-08 Claude)。
    # 消す候補を台帳に書くだけにし、ページは残す(サイトマップと内部リンクからは made に無いので外れる)
    keep = {p.strip("/") for t in TYPES for p in made[t]}
    drop = []
    for t in TYPES:
        root = B.REPO / "nenshu" / t
        if not root.exists():
            continue
        for f in sorted(root.rglob("index.html"), key=lambda p: -len(p.parts)):
            rel = str(f.parent.relative_to(B.REPO))
            if rel not in keep:
                drop.append(rel)
    DROP = BUILT.parent / "nta_drop_candidates.json"
    DROP.parent.mkdir(parents=True, exist_ok=True)
    DROP.write_text(json.dumps({"at": B.TODAY, "paths": drop,
                                "note": "段階を下げた型のページ。消すかは UU が決める(自動では消さない)"},
                               ensure_ascii=False, indent=1), encoding="utf-8")
    BUILT.parent.mkdir(parents=True, exist_ok=True)
    BUILT.write_text(json.dumps({"built": B.TODAY, "levels": lv, "pages": {t: len(made[t]) for t in TYPES},
                                 "paths": made}, ensure_ascii=False), encoding="utf-8")

    hubs = [(t, "/nenshu/%s/" % t) for t in TYPES if made[t]]
    index_html = ('<h2 class="ct-h2" id="nta">国税庁の統計(民間給与実態統計調査 令和7年分)</h2><ul class="ct-body">%s</ul>'
                  % "".join('<li><a href="%s">%s</a></li>' % (u, B.esc(TYPE_NAME[t])) for t, u in hubs)) if hubs else ""
    top_html = (" / ".join('<a href="%s" style="color:inherit">%s</a>' % (u, B.esc(TYPE_NAME[t])) for t, u in hubs)) if hubs else ""
    return urls, index_html, top_html


def cell_page(path, subject, c, base1, base1_lab, base2, base2_lab, sex_rows, cmp_rows, cmp_head, crumbs, pid, aff, matched, links):
    """掛け合わせページ(規模×年齢・業種×年齢)。表の値だけで組む"""
    a = c["avg"]
    d1 = int(round((a - base1["avg"]) / 10.0))
    d2 = int(round((a - base2["avg"]) / 10.0))

    def cmp(d, lab):
        return "%s(約%s万円)より約%s万円%s" % (lab, man(base1["avg"] if lab == base1_lab else base2["avg"]), "{:,}".format(abs(d)), "高い" if d > 0 else "低い") \
            if abs(d) >= 1 else "%sとほぼ同じ" % lab
    sents = ["国税庁の民間給与実態統計調査(令和7年分)によると、%sの平均給与は約%s万円です(%s)。" % (subject, man(a), nin(c["cnt"])),
             "%sで、%sです。" % (cmp(d1, base1_lab), cmp(d2, base2_lab))]
    sr = [(lab, v) for lab, v in sex_rows if v and v.get("avg")]
    if sr:
        sents.append("男女別では" + "、".join("%sが約%s万円" % (lab, man(v["avg"])) for lab, v in sr) + "です。")
    faqs = [("%sの平均年収は?" % subject, "民間給与実態統計調査(令和7年分・国税庁)では約%s万円です。" % man(a)),
            ("%sと比べると?" % base1_lab, "%sです。" % cmp(d1, base1_lab))]
    body = section(EYEBROW, "%sの平均年収は約%s万円【%d年分・国税庁】" % (subject, man(a), YEAR_W), "%sです。" % cmp(d1, base1_lab),
                   stats_html([("平均給与", "%s万円" % man(a), subject), (base1_lab, "%s万円" % man(base1["avg"]), "比較"), ("人数", nin(c["cnt"]), "推計")])
                   + '<div class="ct-body">%s</div>' % "".join("<p>%s</p>" % B.esc(s) for s in sents)
                   + early(pid, aff if matched else [], subject + "の平均")
                   + '<h2 class="ct-h2">%s別の比較</h2>' % cmp_head + B.table([cmp_head, "平均給与(万円)"], cmp_rows, num_cols=(1,), first_wrap=True)
                   + faq_html(faqs) + B.cta_diagnosis(pid) + B.aff_html(pid, aff[1:] if matched else aff, matched) + pr_note(aff)
                   + related("関連", links) + note_html())
    title = "%sの平均年収は約%s万円|%d年分 国税庁" % (subject, man(a), YEAR_W)
    desc = "%sの平均年収は約%s万円(%s)。%s。国税庁 民間給与実態統計調査(令和7年分)より。" % (subject, man(a), nin(c["cnt"]), cmp(d1, base1_lab))
    return (path, title, desc, crumbs + [(subject.split("の")[-1], path)], body, ld(path, "%sの給与(令和7年分)" % subject, desc, faqs))
