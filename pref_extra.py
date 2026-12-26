"""手で公式の値を確かめた 職種×都道府県ページ だけに足す中身(2026-12-24)。
既存の確認: build_stat_pages.py は賃金構造基本統計調査だけで作るので、自治体が出す公立の給与は入らない。ここに置く。
他の県へは機械で広げない(県ごとに公式の発表を読んでから1件ずつ足す)。値を直す時は CHECKED も直す。
"""
import pathlib

import joui_extra
import page_entry

CHECKED = "2026年12月24日"
SRC = [
    ("東京都 職員の給与の状況(令和8年10月28日公表)", "https://www.metro.tokyo.lg.jp/information/press/2026/10/2026102820"),
    ("東京都公立学校教員採用案内 給与・勤務条件", "https://www.kyoinsaiyopr.metro.tokyo.lg.jp/environment/environment.html"),
    ("東京都教育委員会 学校職員の給与", "https://www.kyoiku.metro.tokyo.lg.jp/staff/personnel/salary/salary"),
    ("東京都人事委員会 令和8年の勧告(10月16日)", "https://www.metro.tokyo.lg.jp/information/press/2026/10/2026101606"),
]


# 採用1年目の年収例: 経歴 → [(年収 万円, 初任給) 小・中・高校, 特別支援学校]。表と、経歴を選ぶ入口(page_entry.teacher)の両方がここを読む
FIRST = [("短大卒", [(475, "約306,600円"), (499, "約322,600円")]),
         ("大学卒", [(510, "約329,200円"), (536, "約346,300円")]),
         ("社会人5年", [(575, "約371,700円"), (602, "約389,200円")]),
         ("社会人10年", [(631, "約407,600円"), (658, "約425,100円")]),
         ("社会人15年", [(682, "約440,700円"), (709, "約458,200円")])]


def _tokyo_teacher(b, title, desc, body, faq, early):
    esc, table = b.esc, b.table

    def cell(y, m):
        return '<b>約%d万円</b><br><small>初任給%s</small>' % (y, m)

    t_avg = table(["項目", "小中学校", "高等学校"], [
        ["平均給与月額", "484,201円", "484,881円"],
        ["うち給料月額", "372,370円", "374,883円"],
        ["12か月分(賞与なし)", "約581万円", "約582万円"],
        ["平均年齢", "39.5歳", "42.3歳"]], num_cols=(1, 2))
    t_first = table(["経歴", "小・中・高校", "特別支援学校"], [
        [n.replace("社会人", "社会人<br>")] + [cell(*v) for v in vs] for n, vs in FIRST], num_cols=(1, 2))
    i, j = body.index('<div class="ct-body">'), body.index('<h2 class="ct-h2">近い順位の都道府県')
    survey = body[i:j].replace(early, "")
    k = body.index('<h2 class="ct-h2">よくある質問</h2>')
    k2 = body.index("</div>", k) + len("</div>")
    qa = [
        ("東京都の公立の先生は、1年目の年収がいくらですか?",
         "東京都教育委員会の例では、大学卒で小・中・高校に採用された場合、初年度の年収は約510万円、初任給は月約329,200円です(令和8年4月1日現在)。"),
        ("東京都の小学校の先生だけの平均年収はわかりますか?",
         "東京都の発表は小学校と中学校をまとめた値で、小学校だけの平均は出ていません。小中学校の平均給与は月484,201円(賞与を除く)、平均39.5歳です。"),
        ("841万円という数字は何ですか?",
         "厚生労働省の令和7年賃金構造基本統計調査から計算した、東京都の小・中学校教員の平均年収です。東京都が発表する公立の給与とは、調べ方と対象が違います。"),
    ]
    qa_html = '<h2 class="ct-h2">よくある質問</h2><div class="ct-body">%s</div>' % "".join(
        '<h3 class="ct-h3">%s</h3><p>%s</p>' % (esc(q), esc(a)) for q, a in qa)
    top = (
        '<section class="ct-section" style="padding-top:var(--ct-s-4)"><p class="ct-eyebrow">東京都・東京都教育委員会の公表値</p>'
        '<h1 class="ct-h1">東京都の教員の年収【令和8年】</h1>'
        '<p class="ct-lead">公立の小中学校の先生は、平均の給与が月484,201円(平均39.5歳)です。12か月分で約581万円になり、これに賞与が加わります。大学卒で採用された1年目の年収は、約510万円が目安です。</p>'
        + (page_entry.teacher(FIRST, ["小・中・高校", "特別支援学校"]) if page_entry.on("teacher", "13/j036") else "") +
        '<h2 class="ct-h2">公立の先生の平均給与</h2>'
        '<div class="ct-body"><p>東京都が発表した、令和8年4月1日現在の値です。給与月額は、給料に諸手当を足した額で、賞与(期末・勤勉手当)は入っていません。小学校と中学校は、まとめた値だけが発表されています。</p></div>'
        + t_avg +
        '<h2 class="ct-h2">採用1年目の年収例</h2>'
        '<div class="ct-body"><p>東京都教育委員会が採用案内に載せている例です(令和8年4月1日現在、4月採用、島しょを除く都内の学校)。「社会人」の欄は、大学を卒業して民間企業の正社員だった人が、教員に採用された1年目の額です。扶養・住居・通勤などの手当は、条件に合えば別に付きます。</p></div>'
        + t_first + early +
        '<div class="ct-body"><p><a href="/nenshu/joui/500/">年収500万円は上位何%か(男女別・年代別)</a></p></div>'
        + joui_extra.CSS + '<div class="jx">%s</div>' % joui_extra._html((MD / "teacher_13.md").read_text(encoding="utf-8"), b.table, True) +
        '<h2 class="ct-h2">賞与を入れた平均年収の目安</h2>'
        '<div class="ct-body"><p>都の職員の賞与は、一般職員の例で年4.90か月分です。平均給与月額に掛けると約237万円で、12か月分と合わせると約818万円になります。ただし、賞与の計算に入らない手当まで含めて掛けているため、実際の平均はこれより低くなります。上限に近い、粗い目安として見てください。</p>'
        '<p>令和8年10月に、賞与を年5.00か月分へ上げる勧告が出ています。上の表は、どれも勧告の前の金額です。</p></div>'
        '<h2 class="ct-h2">教職調整額は毎年1%ずつ上がる</h2>'
        '<div class="ct-body"><p>校長・副校長を除く先生には、残業代の代わりに「教職調整額」が付きます。令和8年4月の時点では給料月額の5%で、毎年1月1日に1%ずつ、10%まで上がります。次は令和9年1月に6%、10%になるのは令和13年1月の計算です。</p>'
        '<p>地域手当は、区部と多摩地域で20%です。先ほどの初任給と年収例には、教職調整額と地域手当が入っています。</p></div>'
        '<h2 class="ct-h2">厚生労働省の調査では約841万円</h2>'
        '<div class="ct-body"><p>厚生労働省の調査から計算した平均は、都の発表より高い約841万円です。調べ方と対象が違い、公立の先生がどこまで含まれるかは、公表資料では確かめられませんでした。公立を目指す人は、上の2つの表を見てください。</p></div>')
    src = '<p class="ct-note">公立の給与の出典: %s。12か月分と賞与込みの目安は当サイトの計算です。確認日: %s</p>' % (
        "、".join('<a href="%s" rel="noopener" target="_blank">%s</a>' % (u, esc(t)) for t, u in SRC), CHECKED)
    top = top.replace('<div class="ct-scroll-x"><table class="ct-table">', '<div class="ct-scroll-x"><table class="ct-table pubt">')
    css = '<style>.ct-section .ct-h2{margin:36px 0 10px}.ct-section .ct-h1{margin-bottom:12px}.ct-cta-card{margin:20px 0}.ct-cta-card .ct-h3{margin:0}@media(max-width:480px){.pubt th,.pubt td{padding-left:8px;padding-right:8px;font-size:.875rem}.pubt small{font-size:.6875rem}}</style>'
    out = css + top + survey + body[j:k] + qa_html + body[k2:]
    k = out.index('<p class="ct-note">', out.index("賞与を入れた平均年収の目安</h2>"))      # 上の計算の表の注ではなく、頁の終わりの注の前
    out = out[:k] + src + out[k:]
    faq = {"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": [
        {"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}} for q, a in qa]}
    return ("東京都の教員の年収｜1年目約510万円、30歳約650万円、40歳約760万円の目安【令和8年】",
            "東京都の公立の先生の年収を、教諭・主任教諭・主幹教諭ごとに25〜55歳で計算した目安。1年目は約510万円、小中学校の平均月給は484,201円(賞与を除く)。都の給料表と公表値から。",
            out, faq)


EXTRA = {(13, "j036"): _tokyo_teacher}


MD = pathlib.Path(__file__).parent / "data_pref_extra"      # 文だけ足すページの原稿 <県2桁>_<職種>.md。「---」の前=見出しの下に足す1文
MARK = '<h2 class="ct-h2">近い順位の都道府県'


def _md(b, c, sid, body):
    f = MD / ("%02d_%s.md" % (c, sid))
    if not f.exists():
        return body
    lead, _, rest = f.read_text(encoding="utf-8").partition("\n---\n")
    i = body.index('<p class="ct-lead">'); j = body.index("</p>", i); k = body.index(MARK)
    add = joui_extra.CSS + '<div class="jx" style="margin-bottom:40px">%s</div>' % joui_extra._html(rest, b.table, True)
    return body[:j] + joui_extra._inline(lead.strip()) + body[j:k] + add + body[k:]


PREF_AT = {"33": 'id="shokushu">'}      # 県ページで原稿を入れる見出し(既定は「年齢階級別の年収」の前)


def pref_page(b, code, body, kind="pref"):
    """県ページと職種ページ。原稿 pref_<県2桁>.md / shoku_<jNNN>.md がある頁だけ足す"""
    f = MD / ("%s_%s.md" % (kind, code))
    if not f.exists():
        return body
    lead, _, rest = f.read_text(encoding="utf-8").partition("\n---\n")
    j = body.index("</p>", body.index('<p class="ct-lead">'))
    k = body.rindex("<h2", 0, body.index(PREF_AT.get(code, "年齢階級別の年収</h2>")))
    add = joui_extra.CSS + '<div class="jx" style="margin-bottom:40px">%s</div>' % joui_extra._html(rest, b.table, True)
    return body[:j] + joui_extra._inline(lead.strip()) + body[j:k] + add + body[k:]


def apply(b, c, sid, title, desc, body, faq, early):
    """b=build_stat_pages のモジュール。対象でなければ、そのまま返す"""
    f = EXTRA.get((c, sid))
    return f(b, title, desc, body, faq, early) if f else (title, desc, _md(b, c, sid, body), faq)
