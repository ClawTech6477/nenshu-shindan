"""開いたその場で使える入口(2026-12-24)。Google 以外(AI・Yahoo・Bing)から来た人が多いページだけに置く。
既存の確認: 県ページの「同年代との差」(build_stat_pages.pref_calc)、一覧の「上位何%」(nta_pages の #pos)、年代ボタン(age_row / joui_early)は別にある。
ここは、それが無いページに足す4種類。置くページは PAGES の5枚(トップは index.html に直書き)で、増やすのは 2027-01-21 の判定の後。
数え方: 使った人=nta_calc / 診断へ進んだ人=internal_click(どちらもページごと。link_id は entry_*)。
年収は送らず URL にも残さない(sessionStorage "nenshu_calc" で渡し、受け取りは index.html の「計算から来た人」)。
"""
import html
import json

PAGES = {"joui": (900,), "nenrei": ("70",), "pref": ("13",), "teacher": ("13/j036",)}

GRID = 'style="display:grid;grid-template-columns:repeat(auto-fit,minmax(8.5rem,1fr));gap:var(--ct-s-3);margin-top:var(--ct-s-3)"'
OUT = 'style="margin-top:var(--ct-s-4);font-weight:600"'
# 共通の小さな関数: g=要素 / use=最初に使った時に1回だけ数える / go=診断へ進む時に数えて、年収(と年代)を渡す
JS = ('var P="%s",u=0,g=function(i){return document.getElementById("pe-"+i)},'
      'use=function(){if(!u){u=1;if(window.gtag)gtag("event","nta_calc",{page:P,link_id:"entry_"+P})}},'
      'go=function(c){try{if(c)sessionStorage.setItem("nenshu_calc",JSON.stringify(c))}catch(e){}'
      'if(window.gtag)gtag("event","internal_click",{src:P,to:"diagnosis",placement:P,link_id:"entry_"+P,transport_type:"beacon"})};')


def on(kind, key):
    return key in PAGES[kind]


def _js(d):
    return json.dumps(d, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")


def _form(title, inner, script, name):
    return ('<form class="ct-panel ct-panel--raised" id="pe" style="margin:var(--ct-s-5) 0" onsubmit="return false" aria-labelledby="pe-h">'
            '<h2 class="ct-h3" id="pe-h">%s</h2>%s</form><script>(function(){%s%s})();</script>' % (title, inner, JS % name, script))


def _field(i, label, control):
    return '<div class="ct-field"><label class="ct-label" for="pe-%s">%s</label>%s</div>' % (i, label, control)


def _income(value=""):
    return _field("x", "年収(額面・万円)", '<input class="ct-input ct-num" id="pe-x" type="number" inputmode="numeric" min="50" max="10000" step="10" %s>'
                  % ('value="%s"' % value if value else 'placeholder="例 320"'))


def _button(src, label, hidden=False, job=""):
    return ('<a class="ct-btn ct-btn--primary" id="pe-go" style="margin-top:var(--ct-s-3)" href="/?%ssrc=%s#form"%s>%s</a>'
            % ("job=%s&amp;" % job if job else "", src, " hidden" if hidden else "", label))


SEX = '<select class="ct-select" id="pe-s"><option value="0">男女計</option><option value="1">男性</option><option value="2">女性</option></select>'


def joui(dist, x, pct_text):
    """年収と比べる相手を変えると上位何%かが出る。dist={"計":[(階級,下限,上限,人数,平均)],"男":..,"女":..}(国税庁 第3表)。式は nta_pages.above と同じ"""
    data = [[[lo, hi, int(cnt)] for _, lo, hi, cnt, _ in dist[s]] for s in ("計", "男", "女")]
    inner = ('<div %s>%s%s</div><p id="pe-o" class="ct-num" aria-live="polite" %s>年収%s万円は、男女計で上位約%sです。</p>'
             '<p class="ct-note" style="border:0;padding:0;margin-top:var(--ct-s-1)">数字を変えると、すぐ計算し直します。入力した数字は送信しません。</p>%s'
             % (GRID, _income(str(x)), _field("s", "比べる相手", SEX), OUT, "{:,}".format(x), pct_text,
                _button("joui_calc", "この年収のまま診断する")))
    # 下の「年代を選ぶ」ボタン(joui_early)は見ていたページの年収を渡すので、入れ直した年収がある時はそちらを渡し、見出しの額もそろえる
    script = ('var D=%s,x=g("x"),s=g("s"),o=g("o"),b=g("go"),ok=function(v){return v>=50&&v<=10000};'
              'function f(){var v=parseFloat(x.value),d=D[s.value],t=0,n=0,e=0,m="",i,r,h;b.hidden=!ok(v);'
              'if(!ok(v)){o.textContent="50〜10,000の数字(万円)を入れてください。";return}use();'
              'for(i=0;i<d.length;i++){r=d[i];t+=r[2];if(r[0]>=v)n+=r[2];else if(r[1]===null)m=1;else if(v<r[1]){n+=r[2]*(r[1]-v)/(r[1]-r[0]);e=1}}'
              'o.textContent="年収"+v.toLocaleString()+"万円は、"+s.options[s.selectedIndex].text+"で"+(m?"上位約"+(d[d.length-1][2]/t*100).toFixed(1)+"%%の中に入ります(2,500万円より上は、表に区切りがありません)。":"上位約"+(n/t*100).toFixed(1)+"%%です"+(e?"(推計)。":"。"));'
              'h=document.querySelector("#joui-age h2");if(h)h.textContent=h.textContent.replace(/年収[\\d,.]+万円/,"年収"+v.toLocaleString()+"万円")}'
              'x.addEventListener("input",f);s.addEventListener("change",f);b.addEventListener("click",function(){go({income:parseFloat(x.value)})});'
              'document.addEventListener("click",function(e){var a=e.target.closest&&e.target.closest("#joui-age a"),v=parseFloat(x.value);'
              'if(a&&ok(v))try{sessionStorage.setItem("nenshu_calc",JSON.stringify({age:a.dataset.age,income:v}))}catch(_){}});' % _js(data))
    return _form("あなたの年収だと、上位何%?", inner, script, "joui_calc")


def nenrei(rows, cur, lab):
    """rows=[(表示名, 男女計, 男性, 女性 の平均(万円), 診断の年代 or "")]。cur=このページの行の番号"""
    opts = "".join('<option value="%d"%s>%s</option>' % (i, " selected" if i == cur else "", html.escape(r[0])) for i, r in enumerate(rows))
    base = "%sの男女計の平均は約%s万円です。年収を入れると、差が出ます。" % (html.escape(lab), "{:,}".format(rows[cur][1]))
    inner = ('<div %s>%s%s%s</div><p id="pe-o" class="ct-num" aria-live="polite" %s>%s</p>'
             '<p class="ct-note" style="border:0;padding:0;margin-top:var(--ct-s-1)">入力した数字は送信しません。</p>%s'
             % (GRID, _field("a", "年齢", '<select class="ct-select" id="pe-a">%s</select>' % opts), _field("s", "比べる相手", SEX), _income(),
                OUT, base, _button("nenrei_calc", "この年収のまま診断する", True)))
    script = ('var D=%s,a=g("a"),s=g("s"),x=g("x"),o=g("o"),b=g("go");'
              'function f(){var d=D[a.value],v=parseFloat(x.value),m=d[1+ +s.value],k=Math.round(v-m),y=v>=50&&v<=10000;use();b.hidden=!y;'
              'o.textContent=d[0]+"の"+s.options[s.selectedIndex].text+"の平均は約"+m.toLocaleString()+"万円です。"+(y?(k===0?"あなたの年収は、ほぼ平均どおりです。":"あなたの年収は、平均より約"+Math.abs(k).toLocaleString()+"万円"+(k>0?"高い":"低い")+"です。"):x.value?"年収は50〜10,000の数字(万円)で入れてください。":"年収を入れると、差が出ます。")}'
              'a.addEventListener("change",f);s.addEventListener("change",f);x.addEventListener("input",f);'
              'b.addEventListener("click",function(){go({age:D[a.value][4],income:parseFloat(x.value)})});' % _js(rows))
    return _form("あなたの年収は、同じ年齢の平均より高い?", inner, script, "nenrei_calc")


def pref(pf, groups):
    """groups=[(診断の業種の値, 表示名, [(職種, 平均年収, 全国との差, URL or "")])]。職種は働く人の多い順に最大5つ(元は同じページの職種別の表)"""
    opts = '<option value="">選んでください</option>' + "".join('<option value="%d">%s</option>' % (i, html.escape(r[1])) for i, r in enumerate(groups))
    inner = ('<div style="margin-top:var(--ct-s-3)">%s</div><div id="pe-o" aria-live="polite"></div>%s'
             '<p class="ct-note" style="border:0;padding:0;margin-top:var(--ct-s-3)">一覧に無い仕事は、<a href="#shokushu">職種別の表</a>にあります。</p>'
             % (_field("j", "仕事の種類", '<select class="ct-select" id="pe-j">%s</select>' % opts), _button("pref_job", "この仕事で診断する", True)))
    script = ('var D=%s,j=g("j"),o=g("o"),b=g("go"),E=function(t,p,x){var e=document.createElement(t);if(x!=null)e.textContent=x;p.appendChild(e);return e};'
              'j.addEventListener("change",function(){var d=D[j.value],l,t;o.textContent="";b.hidden=!d;if(!d)return;use();'
              't=E("p",o,"%sの平均年収"+(d[2].length>1?"(働く人の多い順)":""));t.className="ct-label";t.style.marginTop="var(--ct-s-4)";'
              'l=E("ul",o);l.style.cssText="list-style:none;padding:0;margin:0";d[2].forEach(function(r){var i=E("li",l),n,m;'
              'i.style.cssText="display:flex;flex-wrap:wrap;justify-content:space-between;gap:0 var(--ct-s-3);padding:var(--ct-s-3) 0;border-bottom:1px solid var(--ct-line)";'
              'n=E(r[3]?"a":"span",i,r[0]);if(r[3])n.href=r[3];m=E("span",i);m.className="ct-num";E("b",m,"約"+r[1].toLocaleString()+"万円");'
              'm=E("small",m," 全国"+(r[2]?(r[2]>0?"+":"−")+Math.abs(r[2]).toLocaleString()+"万円":"と同じ"));m.style.color="var(--ct-text-2)"});'
              'b.href="/?job="+d[0]+"&src=pref_job#form"});b.addEventListener("click",function(){go()});'
              % (_js(groups), html.escape(pf)))
    return _form("あなたの仕事だと、%sの平均年収は?" % html.escape(pf), inner, script, "pref_job")


def teacher(rows, kinds):
    """rows=[(経歴, [(年収 万円, 初任給の表示), ...kinds の順])]。都の採用案内の例をそのまま出すだけで、計算はしない"""
    def seg(name, legend, labs, cur):
        return ('<fieldset style="border:0;padding:0;margin:var(--ct-s-3) 0 0;min-width:0"><legend class="ct-label" style="padding:0;margin-bottom:var(--ct-s-2)">%s</legend><div class="ct-seg" style="position:relative">%s</div></fieldset>'
                % (legend, "".join('<input type="radio" name="pe-%s" id="pe-%s%d" value="%d"%s><label for="pe-%s%d" style="min-height:var(--ct-tap)">%s</label>'
                                   % (name, name, i, i, " checked" if i == cur else "", name, i, html.escape(t)) for i, t in enumerate(labs))))
    cur = 1
    y, m = rows[cur][1][0]
    inner = (seg("c", "経歴", [r[0] for r in rows], cur) + seg("k", "学校", kinds, 0)
             + '<p id="pe-o" class="ct-num" aria-live="polite" %s>1年目の年収例は約%d万円、初任給は月%sです。</p>' % (OUT, y, m)
             + '<p class="ct-note" style="border:0;padding:0;margin-top:var(--ct-s-1)">東京都教育委員会の例です。社会人は、大学を出て民間企業の正社員だった年数です。扶養・住居などの手当は入っていません。</p>'
             + _button("teacher_first", "年収%d万円として診断する" % y, job="other"))
    script = ('var D=%s,o=g("o"),b=g("go"),v=function(n){return document.querySelector("input[name=pe-"+n+"]:checked").value},c=function(){return D[v("c")][v("k")]};'
              'function f(){var r=c();o.textContent="1年目の年収例は約"+r[0]+"万円、初任給は月"+r[1]+"です。";b.textContent="年収"+r[0]+"万円として診断する"}'
              'f();document.querySelectorAll("#pe input").forEach(function(i){i.addEventListener("change",function(){use();f()})});'
              'b.addEventListener("click",function(){go({income:c()[0]})});' % _js([r[1] for r in rows]))
    return _form("あなたの経歴だと、1年目はいくら?", inner, script, "teacher_first")
