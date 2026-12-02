#!/usr/bin/env python3
"""
產生靜態網站（docs/）：index.html + 3 個 Excel 下載檔。
    python build_site.py                      # 實際抓取兩家網站
    python build_site.py --no-deep            # 欣亞只抓限時下殺（較快）
    python build_site.py --from-excel 原價屋.xlsx 欣亞.xlsx   # 不上網，用既有 Excel 預覽網頁
抓取失敗（任一家 0 筆）會以非 0 狀態結束，這樣 GitHub Actions 不會用空資料覆蓋舊網站。
"""
import argparse
import json
import os
import sys
from datetime import datetime

import flash_sale_all as f

TEMPLATE = r"""<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>原價屋 × 欣亞 限時下殺比價</title>
<style>
:root{--bg:#fff;--fg:#1c2330;--muted:#5d6879;--line:#dde2ea;--head:#1f4e78;--headfg:#fff;--good:#e2f0d9;--warn:#fff2cc;--card:#f6f8fb;--link:#0b5cad}
@media (prefers-color-scheme:dark){:root{--bg:#12161d;--fg:#e6eaf0;--muted:#9aa5b5;--line:#2a3140;--head:#2b5f8f;--headfg:#fff;--good:#1f3a24;--warn:#4a3f1a;--card:#1a2029;--link:#7db7ff}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.5 -apple-system,"Segoe UI","Noto Sans TC","Microsoft JhengHei",Arial,sans-serif}
header,main{max-width:1200px;margin:0 auto;padding:16px}
h1{font-size:1.4rem;margin:.2rem 0}
.sub{color:var(--muted);font-size:.9rem}
.tabs{display:flex;gap:8px;flex-wrap:wrap;margin:14px 0 8px}
.tabs button{border:1px solid var(--line);background:var(--card);color:var(--fg);padding:8px 14px;border-radius:8px;cursor:pointer;font:inherit}
.tabs button[aria-selected=true]{background:var(--head);color:var(--headfg);border-color:var(--head)}
.tools{display:flex;gap:8px;flex-wrap:wrap;margin:8px 0}
.tools input,.tools select{padding:8px 10px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg);font:inherit}
.tools input{flex:1 1 220px}
.dl{margin-left:auto;display:flex;gap:10px;flex-wrap:wrap;align-items:center}
a{color:var(--link)}
.wrap{overflow-x:auto;border:1px solid var(--line);border-radius:8px}
table{border-collapse:collapse;width:100%;min-width:760px}
th,td{padding:7px 9px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
th{background:var(--head);color:var(--headfg);cursor:pointer;white-space:nowrap;position:sticky;top:0}
td.n,th.n{text-align:right;white-space:nowrap}
tr.good td.pc,tr.good-s td.ps{background:var(--good)}
.flag{background:var(--warn);padding:0 4px;border-radius:4px}
.count{color:var(--muted);margin:6px 2px;font-size:.9rem}
footer{max-width:1200px;margin:0 auto;padding:16px;color:var(--muted);font-size:.85rem}
</style>
</head>
<body>
<header>
  <h1>原價屋 × 欣亞　限時下殺比價</h1>
  <div class="sub">更新時間：<span id="ts"></span>　資料來源：原價屋估價頁、欣亞線上估價頁</div>
  <div class="tabs" role="tablist" id="tabs"></div>
  <div class="tools">
    <input id="q" type="search" placeholder="搜尋品名或型號…">
    <select id="cat"><option value="">全部類別</option></select>
    <div class="dl" id="dl"></div>
  </div>
</header>
<main>
  <div class="count" id="count"></div>
  <div class="wrap"><table><thead id="thead"></thead><tbody id="tbody"></tbody></table></div>
</main>
<footer>
  價格比較以「實際售價」為準。原價屋的「原價」與欣亞的「市價」基準不同，折扣%不可直接互比。
  類別為自動推測，配對標黃底者請人工確認。價格與庫存隨時變動，下單前請回店家網站確認。
</footer>
<script>
const D = __DATA__;
const money = n => (n || n === 0) ? Number(n).toLocaleString('en-US') : '';
const TABS = {
  compare: {title: '比價推薦', rows: D.compare, sort: ['absdiff', -1], cols: [
    ['cat','類別'],['c_name','原價屋品名'],['c_price','原價屋價','n'],['s_price','欣亞價','n'],
    ['diff','價差(欣亞−原價屋)','n'],['cheap','較便宜'],['text','推薦說明'],['s_name','欣亞品名']]},
  coolpc: {title: '原價屋限時下殺', rows: D.coolpc, sort: ['pct', -1], cols: [
    ['cat','類別'],['name','品名'],['sale','下殺價','n'],['ref','原價','n'],['pct','折扣%','n'],['deadline','截止']]},
  sinya: {title: '欣亞限時下殺', rows: D.sinya, sort: ['pct', -1], cols: [
    ['cat','類別'],['name','品名'],['sale','售價','n'],['ref','市價','n'],['pct','折扣%','n'],['deadline','截止'],['url','連結']]}
};
let cur = 'compare', sortKey = null, sortDir = -1;
const $ = id => document.getElementById(id);
$('ts').textContent = D.updated;

function setTab(t) {
  cur = t; [sortKey, sortDir] = TABS[t].sort; $('q').value = '';
  document.querySelectorAll('#tabs button').forEach(b => b.setAttribute('aria-selected', b.dataset.t === t));
  const cats = [...new Set(TABS[t].rows.map(r => r.cat))].sort();
  $('cat').replaceChildren(new Option('全部類別', ''), ...cats.map(c => new Option(c, c)));
  render();
}
function render() {
  const T = TABS[cur], q = $('q').value.trim().toLowerCase(), cat = $('cat').value;
  let rows = T.rows.filter(r => (!cat || r.cat === cat) &&
    (!q || Object.values(r).some(v => String(v).toLowerCase().includes(q))));
  rows.sort((a, b) => {
    const x = a[sortKey], y = b[sortKey];
    if (x === y) return 0;
    if (x === null || x === undefined || x === '') return 1;
    if (y === null || y === undefined || y === '') return -1;
    return (x > y ? 1 : -1) * sortDir;
  });
  const tr = document.createElement('tr');
  T.cols.forEach(([k, label, cls]) => {
    const th = document.createElement('th'); th.textContent = label + (k === sortKey ? (sortDir > 0 ? ' ▲' : ' ▼') : '');
    if (cls) th.className = cls;
    th.onclick = () => { const key = k === 'diff' ? 'absdiff' : k; sortDir = (key === sortKey) ? -sortDir : -1; sortKey = key; render(); };
    tr.appendChild(th);
  });
  $('thead').replaceChildren(tr);
  const frag = document.createDocumentFragment();
  rows.slice(0, 1500).forEach(r => {
    const tr = document.createElement('tr');
    if (cur === 'compare') tr.className = r.cheap === '原價屋' ? 'good' : r.cheap === '欣亞' ? 'good-s' : '';
    T.cols.forEach(([k, , cls]) => {
      const td = document.createElement('td'); if (cls) td.className = cls;
      let v = r[k];
      if (k === 'c_price') td.classList.add('pc');
      if (k === 's_price') td.classList.add('ps');
      if (k === 'url') {
        if (/^https?:\/\//.test(v || '')) { const a = document.createElement('a'); a.href = v; a.target = '_blank'; a.rel = 'noopener'; a.textContent = '前往'; td.appendChild(a); }
      } else if (['sale','ref','c_price','s_price'].includes(k)) td.textContent = money(v);
      else if (k === 'diff') td.textContent = (v > 0 ? '+' : '') + money(v);
      else if (k === 'pct') td.textContent = (v || v === 0) ? v.toFixed(1) + '%' : '';
      else if (k === 'text' && r.how && r.how !== '型號相符') {
        td.textContent = v + ' ';
        const s = document.createElement('span'); s.className = 'flag'; s.textContent = r.how; td.appendChild(s);
      } else td.textContent = v ?? '';
      tr.appendChild(td);
    });
    frag.appendChild(tr);
  });
  $('tbody').replaceChildren(frag);
  $('count').textContent = `共 ${rows.length} 筆` + (rows.length > 1500 ? '（只顯示前 1500 筆，請用搜尋縮小範圍）' : '');
}
Object.entries(TABS).forEach(([k, v]) => {
  const b = document.createElement('button'); b.dataset.t = k; b.role = 'tab';
  b.textContent = `${v.title}（${v.rows.length}）`; b.onclick = () => setTab(k); $('tabs').appendChild(b);
});
D.downloads.forEach(([label, href]) => { const a = document.createElement('a'); a.href = href; a.textContent = label; a.download = ''; $('dl').appendChild(a); });
$('q').oninput = render; $('cat').onchange = render;
setTab(D.compare.length ? 'compare' : 'coolpc');
</script>
</body>
</html>
"""


def rows_for(items):
    out = []
    for x in items:
        pct = round((x["ref"] - x["sale"]) / x["ref"] * 100, 1) if x["ref"] else None
        out.append({"cat": x["ucat"], "name": x["name"], "sale": x["sale"], "ref": x["ref"] or None,
                    "pct": pct, "deadline": f.fmt_dl(x["deadline"]), "url": x.get("url", "")})
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="docs")
    ap.add_argument("--no-deep", action="store_true")
    ap.add_argument("--from-excel", nargs=2)
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)
    deep = not args.no_deep and not args.from_excel

    if args.from_excel:
        coolpc_all = f.read_coolpc_excel(args.from_excel[0])
        sinya_all = f.read_sinya_excel(args.from_excel[1])
    else:
        print("[原價屋] 下載頁面…")
        coolpc_all = f.parse_coolpc(f.fetch_coolpc_html())
        sinya_all = f.collect_sinya(f.sinya_session(), deep=deep)

    cf = [x for x in coolpc_all if x["is_flash"]]
    sf = [x for x in sinya_all if x["is_flash"]]
    print(f"原價屋：{len(coolpc_all)} 筆（下殺 {len(cf)}）；欣亞：{len(sinya_all)} 筆（下殺 {len(sf)}）")
    if not cf or not sf:   # 保護：任何一家抓不到就不要覆蓋舊網站
        sys.exit("有一家店抓到 0 筆限時下殺，可能是網站改版或被擋，已中止（不更新網站）。")

    pairs = f.match_stores(coolpc_all, sinya_all)
    compare = []
    for c, s, how, _ in pairs:
        cheap, text = f.recommendation(c, s)
        d = s["sale"] - c["sale"]
        compare.append({"cat": c["ucat"], "c_name": c["name"], "s_name": s["name"], "c_price": c["sale"],
                        "s_price": s["sale"], "diff": d, "absdiff": abs(d), "cheap": cheap, "text": text,
                        "how": how, "url": s["url"]})
    compare.sort(key=lambda r: -r["absdiff"])

    f.write_coolpc_excel(cf, os.path.join(args.out, "coolpc_flash.xlsx"))
    f.write_sinya_excel(sf, os.path.join(args.out, "sinya_flash.xlsx"))
    f.write_compare_excel(pairs, cf, sf, os.path.join(args.out, "compare.xlsx"), deep)

    data = {"updated": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "compare": compare, "coolpc": rows_for(cf), "sinya": rows_for(sf),
            "downloads": [["下載比價 Excel", "compare.xlsx"], ["原價屋 Excel", "coolpc_flash.xlsx"],
                          ["欣亞 Excel", "sinya_flash.xlsx"]]}
    payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    with open(os.path.join(args.out, "index.html"), "w", encoding="utf-8") as fh:
        fh.write(TEMPLATE.replace("__DATA__", payload))
    open(os.path.join(args.out, ".nojekyll"), "w").close()
    print(f"已產生網站：{os.path.abspath(args.out)}（配對 {len(compare)} 組）")


if __name__ == "__main__":
    main()
