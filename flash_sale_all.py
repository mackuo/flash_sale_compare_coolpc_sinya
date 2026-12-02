#!/usr/bin/env python3
"""
原價屋 + 欣亞 限時下殺整合工具（單一檔案）

一次執行會輸出 3 個 Excel：
    1) 下殺清單_原價屋_日期時間.xlsx
    2) 下殺清單_欣亞_日期時間.xlsx
    3) 比價推薦_日期時間.xlsx   （兩家同款商品比價、推薦、各家獨家下殺、說明）

安裝：
    pip install requests openpyxl

用法：
    python flash_sale_all.py                    # 抓兩家 -> 3 個 Excel
    python flash_sale_all.py --no-deep          # 欣亞只抓限時下殺商品（較快，但比價範圍較小）
    python flash_sale_all.py --only coolpc      # 只輸出原價屋下殺清單
    python flash_sale_all.py --only sinya       # 只輸出欣亞下殺清單
    python flash_sale_all.py --from-excel 原價屋.xlsx 欣亞.xlsx   # 不上網，用既有 Excel 做比價
    python flash_sale_all.py -d D:\\輸出資料夾     # 指定輸出資料夾（也可改下方 OUTPUT_DIR）

比價範圍（--deep，預設開啟）：
    原價屋：整頁所有商品（一次下載就有）；欣亞：所有分類的全部商品（約數百次請求，需幾分鐘）。
    這樣「原價屋限時下殺品」也能對到「欣亞一般價」，反之亦然。
"""
import argparse
import difflib
import html as htmllib
import os
import re
import sys
import time
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ============================ CONFIG ============================
OUTPUT_DIR = ""          # 輸出資料夾；留空＝目前資料夾（支援 ~）
WORKERS = 5              # 欣亞同時請求數
DELAY = 0.1              # 每次請求後休息秒數
FUZZY_THRESHOLD = 0.82   # 名稱相似度門檻（沒有型號時才用）
SOON_DAYS = 2            # 幾天內截止算「即將截止」

COOLPC_URL = "https://www.coolpc.com.tw/evaluate.php"
SINYA_BASE = "https://www.sinya.com.tw"
SINYA_GATEWAY = "https://gateway.sinya.com.tw"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
# ================================================================

NOW = datetime.now()


# ====================================================================
# 共用工具
# ====================================================================
def to_int(v):
    try:
        return int(float(str(v).replace(",", "").replace("$", "")))
    except (ValueError, TypeError):
        return 0


def parse_deadline(text):
    """'11/30 23:59' 或 '2026-12-13 23:59:00' -> datetime；失敗回傳 None。"""
    if isinstance(text, datetime):
        return text
    text = str(text or "").strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%Y/%m/%d %H:%M"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass
    for fmt in ("%m/%d %H:%M", "%m/%d"):
        try:
            d = datetime.strptime(text, fmt).replace(year=NOW.year)
            if fmt == "%m/%d":
                d = d.replace(hour=23, minute=59)
            if (NOW - d).days > 180:
                d = d.replace(year=NOW.year + 1)
            return d
        except ValueError:
            pass
    return None


def make_item(store, **kw):
    base = {"store": store, "category": "", "group": "", "name": "", "sale": 0, "ref": 0,
            "deadline": None, "is_flash": False, "url": "", "stock": "", "note": ""}
    base.update(kw)
    base["ucat"] = classify(base["category"], base["name"])
    base["tokens"] = model_tokens(base["name"])
    return base


# ====================================================================
# 商品類別（推測）與型號比對
# ====================================================================
def classify(cat, name):
    cat, name = cat or "", name or ""
    t = f"{cat} {name}"
    if re.search(r"筆電|筆記型", cat) or (
        re.match(r"^\d+(\.\d+)?吋", cat) and not re.search(r"亮暗點|\d{3,4}\*\d{3,4}|螢幕", cat)
    ) or re.search(r"/\d+G/\d+(G|T)/", name):
        return "筆電"
    rules = [
        ("投影機", r"投影"),
        ("螢幕", r"亮暗點|螢幕|顯示器|液晶"),
        ("網通", r"路由器|Wi-?Fi|無線網卡|網卡|NAS|交換器|基地台|Mesh|網通"),
        ("電源供應器", r"電源|PSU|不斷電|UPS|\d{3,4}W.*(金牌|白金|銅牌|全模)"),
        ("水冷/散熱", r"水冷|散熱|風扇|CPU冷"),
        ("機殼", r"機殼|顯卡長\d+"),
        ("主機板", r"主機板|^MB\b|\bMB "),
        ("顯示卡", r"顯示卡|VGA"),
        ("記憶體", r"記憶體"),
        ("硬碟/SSD", r"硬碟|SSD|固態|傳統碟|隨身碟|記憶卡"),
        ("鍵盤", r"鍵盤"),
        ("滑鼠", r"滑鼠"),
        ("耳機/音訊", r"耳機|喇叭|麥克風|直播"),
        ("充電/線材", r"充電|線材|HUB|集線"),
    ]
    for label, pat in rules:
        if re.search(pat, t, re.I):
            return label
    return "其他"


SPEC_RE = re.compile(
    r"^(\d+(\.\d+)?(GB|TB|MB|HZ|W|MM|CM|K|G|T|M)|(LP)?DDR\d.*|RTX\d+.*|GTX\d+.*|RX\d+.*|USB\d.*|WIFI\d.*|"
    r"PCIE\d.*|HDMI\d.*|ATX\d.*|\d+X\d+|WUXGA|WQXGA|OLED|NVME.*|SATA\d.*|TYPEC.*|ULTRA\d.*|CORE\d.*|"
    r"RYZEN\d.*|I[3579]\d.*|R[3579]\d.*|AMD.*|INTEL.*|GEN\d.*|\d{3,4}P|(BE|AXE|AX|AC|N)\d{3,5})$"
)


def model_tokens(name):
    """抓出像型號的字串（英數混合、長度>=6、排除規格字樣），回傳正規化集合。"""
    toks = set()
    for m in re.finditer(r"[A-Za-z0-9][A-Za-z0-9\-_.]{4,}", name or ""):
        norm = re.sub(r"[\-_.]", "", m.group().upper())
        if len(norm) < 6 or not re.search(r"[A-Z]", norm) or not re.search(r"\d", norm):
            continue
        if SPEC_RE.match(norm):
            continue
        toks.add(norm)
    return toks


COLORS = "黑白灰銀藍紅粉紫綠金"
STOP = {"the", "and", "with", "for", "gaming", "series", "系列", "電競", "華碩", "技嘉", "微星"}


def color_set(name):
    return {c for c in COLORS if c in re.sub(r"[｛｝【】〈〉()（）/]", " ", name or "")[:80]}


def words(name):
    ws = re.findall(r"[A-Za-z0-9]{3,}|[\u4e00-\u9fff]{2,}", (name or "").lower())
    return {w for w in ws if w not in STOP}


def norm_name(name):
    return re.sub(r"[\s｛｝【】〈〉()（）/,，\-_]+", " ", (name or "").lower()).strip()


# ====================================================================
# 原價屋
# ====================================================================
OPT_TOKEN_RE = re.compile(
    r"(?is)<optgroup[^>]*?label\s*=\s*[\"']([^\"']*)[\"']"
    r"|<option[^>]*>(.*?)(?=</option>|<option|</optgroup>|<optgroup|</select>|$)"
)
FLASH_RE = re.compile(r"▼下殺到\s*(\d{1,2}/\d{1,2}(?:\s+\d{1,2}:\d{2})?)")
PRICE_RE = re.compile(r"[,，]\s*\$\s*(\d[\d,]*)(?:\s*↘\s*\$\s*(\d[\d,]*))?")


def fetch_coolpc_html():
    r = requests.get(COOLPC_URL, headers={"User-Agent": UA}, timeout=60)
    r.raise_for_status()
    return r.content.decode("cp950", errors="replace")


def parse_coolpc(page_html):
    """解析整頁：回傳所有有價格的商品（含是否限時下殺）。
    原價屋的 <option> 常常沒有結尾標籤，所以不用 HTML 解析器，改用正規表示式切段，避免巢狀把多筆商品黏在一起。"""
    items, seen, cat = [], set(), ""
    for m in OPT_TOKEN_RE.finditer(page_html):
        if m.group(1) is not None:
            cat = htmllib.unescape(m.group(1)).strip()
            continue
        text = htmllib.unescape(re.sub(r"<[^>]+>", " ", m.group(2) or ""))
        text = re.sub(r"\s+", " ", text).strip()
        if not text or text.startswith("共有商品"):
            continue
        pm = PRICE_RE.search(text)
        if not pm:
            continue
        a = to_int(pm.group(1))
        b = to_int(pm.group(2)) if pm.group(2) else 0
        fm = FLASH_RE.search(text)
        name_end = fm.start() if fm else pm.start()
        name = text[:name_end].strip(" ,，")
        if not name or len(name) > 300:
            continue
        sale, ref = (b, a) if b else (a, 0)
        key = (name, sale)
        if key in seen:
            continue
        seen.add(key)
        items.append(make_item(
            "原價屋", category=cat, name=name, sale=sale, ref=ref,
            deadline=parse_deadline(fm.group(1)) if fm else None,
            is_flash=bool(fm and b),
        ))
    return items


# ====================================================================
# 欣亞
# ====================================================================
def sinya_session():
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "Accept-Language": "zh-TW,zh;q=0.9", "Referer": SINYA_BASE + "/diy"})
    s.get(SINYA_BASE + "/diy", timeout=30)
    return s


def _req(s, method, url, **kw):
    last = None
    for attempt in range(3):
        try:
            r = s.request(method, url, timeout=30, **kw)
            r.raise_for_status()
            time.sleep(DELAY)
            return r.json()
        except Exception as e:
            last = e
            time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"{method} {url} 失敗：{last}")


def sinya_categories(s):
    data = _req(s, "POST", SINYA_BASE + "/diy/diyCartList", headers={"X-Requested-With": "XMLHttpRequest"})
    return [{"id": str(c["id"]), "name": c["name"], "all": to_int(c.get("all")), "hot": to_int(c.get("hot"))}
            for c in data.get("subTitles", [])]


def sinya_groups(s, cid):
    data = _req(s, "POST", SINYA_BASE + "/diy/show_option", data={"id": cid},
                headers={"X-Requested-With": "XMLHttpRequest"})
    return [{"group_id": str(g["group_id"]), "title": re.sub(r"<[^>]+>", "", g.get("title", "")).strip()}
            for g in data.get("showOption", [])]


def sinya_products(s, cid, gid):
    data = _req(s, "GET", SINYA_GATEWAY + "/api/diy/show_group_prod", params={"group_id": gid, "sub_slave_id": cid})
    if isinstance(data, dict):
        data = data.get("data") or data.get("list") or []
    return [p for p in data if isinstance(p, dict) and p.get("prod_id")]


def sinya_is_flash(p):
    reasons = []
    if str(p.get("activity_end_date") or "").strip():
        reasons.append("有活動截止日")
    if str(p.get("special_end_date") or "").strip():
        reasons.append("有特價截止日")
    if to_int(p.get("special_price")) > 0:
        reasons.append("有特價")
    if "限時" in str(p.get("discount_text") or "") or "限時" in str(p.get("event") or ""):
        reasons.append("文字含限時")
    return bool(reasons), "、".join(reasons)


def collect_sinya(s, deep=True, workers=WORKERS):
    cats = sinya_categories(s)
    if not deep:
        cats = [c for c in cats if c["hot"] > 0]
    tasks = [(c, g) for c in cats for g in sinya_groups(s, c["id"])]
    print(f"[欣亞] {len(cats)} 個分類、{len(tasks)} 個商品群組，開始抓取…")
    results, done = [], 0
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = {ex.submit(sinya_products, s, c["id"], g["group_id"]): (c, g) for c, g in tasks}
        for fut in as_completed(futs):
            c, g = futs[fut]
            done += 1
            try:
                results += [(c, g, p) for p in fut.result()]
            except Exception as e:
                print(f"  ! {c['name']} / {g['title'][:20]} 失敗：{e}")
            if done % 25 == 0 or done == len(tasks):
                print(f"  進度 {done}/{len(tasks)}")

    seen, items = set(), []
    for c, g, p in results:
        key = (c["id"], str(p["prod_id"]))
        if key in seen:
            continue
        seen.add(key)
        flash, why = sinya_is_flash(p)
        sp = to_int(p.get("special_price"))
        sale = sp if sp > 0 else to_int(p.get("price"))
        end = parse_deadline(p.get("special_end_date")) or parse_deadline(p.get("activity_end_date"))
        items.append(make_item(
            "欣亞", category=c["name"], group=g["title"],
            name=re.sub(r"\s+", " ", str(p.get("prod_name", ""))).strip(),
            sale=sale, ref=to_int(p.get("current_price")), deadline=end, is_flash=flash,
            url=f"{SINYA_BASE}/prod/{p['prod_id']}",
            stock=str(p.get("stockText") or p.get("stocks") or ""),
            note=str(p.get("discount_text") or ""),
            extra={"price": to_int(p.get("price")), "special": sp, "why": why,
                   "act_end": str(p.get("activity_end_date") or ""),
                   "spe_end": str(p.get("special_end_date") or "")},
        ))
    return items


# ====================================================================
# 從既有 Excel 讀回（--from-excel）
# ====================================================================
def read_coolpc_excel(path):
    ws = load_workbook(path).active
    items = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        cat, name, orig, sale, _, _, dl = (list(r) + [None] * 7)[:7]
        if not name or not isinstance(sale, (int, float)):
            continue
        if str(name).startswith("共有商品") or len(str(name)) > 300:   # 舊版解析的黏連錯誤列
            continue
        items.append(make_item("原價屋", category=cat or "", name=str(name).strip(),
                               sale=int(sale), ref=to_int(orig), deadline=parse_deadline(dl), is_flash=True))
    return items


def read_sinya_excel(path):
    ws = load_workbook(path).active
    items = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        r = list(r) + [None] * 15
        cat, grp, name, price, special, sale, market, _, _, act_end, spe_end, disc, why, stock, url = r[:15]
        if not name or not isinstance(sale, (int, float)):
            continue
        items.append(make_item(
            "欣亞", category=cat or "", group=grp or "", name=str(name).strip(), sale=int(sale),
            ref=to_int(market), deadline=parse_deadline(spe_end) or parse_deadline(act_end), is_flash=True,
            url=url or "", stock=str(stock or ""), note=str(disc or ""),
            extra={"price": to_int(price), "special": to_int(special), "why": why or "",
                   "act_end": str(act_end or ""), "spe_end": str(spe_end or "")},
        ))
    return items


# ====================================================================
# 比價配對
# ====================================================================
def match_stores(coolpc_items, sinya_items):
    """回傳 [(coolpc_item, sinya_item, 方式, 信心)]，且至少一側為限時下殺。每個商品只配對一次（取最佳）。"""
    pairs = {}

    def add(c, s, how, score):
        if not (c["is_flash"] or s["is_flash"]):
            return
        key = (id(c), id(s))
        if key not in pairs or pairs[key][3] < score:
            pairs[key] = (c, s, how, score)

    def color_ok(c, s):
        cc, sc = color_set(c["name"]), color_set(s["name"])
        return not (cc and sc and cc != sc)

    # 1) 型號相符
    s_by_tok = defaultdict(list)
    for s in sinya_items:
        for t in s["tokens"]:
            s_by_tok[t].append(s)
    s_tok_list = [(t, s) for s in sinya_items for t in s["tokens"]]
    for c in coolpc_items:
        for t in c["tokens"]:
            for s in s_by_tok.get(t, []):
                if color_ok(c, s):
                    add(c, s, "型號相符", 1.0)
            if len(t) >= 7:
                for t2, s in s_tok_list:
                    if len(t2) >= 7 and t2 != t and (t2.startswith(t) or t.startswith(t2)) and color_ok(c, s):
                        add(c, s, "型號部分相符（請人工確認）", 0.9)

    # 2) 名稱相似（沒有型號配對到的商品才用；需同類別、顏色不衝突）
    matched_c = {k[0] for k in pairs}
    matched_s = {k[1] for k in pairs}
    any_s_flash = any(s["is_flash"] for s in sinya_items)
    by_id = {id(s): s for s in sinya_items}
    s_by_word = defaultdict(list)
    for s in sinya_items:
        for w in words(s["name"]):
            s_by_word[w].append(s)
    for c in coolpc_items:
        if id(c) in matched_c or (not c["is_flash"] and not any_s_flash):
            continue
        cand = defaultdict(int)
        for w in words(c["name"]):
            for s in s_by_word.get(w, []):
                if s["ucat"] == c["ucat"] and c["ucat"] != "其他":
                    cand[id(s)] += 1
        best, best_r = None, 0
        for sid, cnt in cand.items():
            if cnt < 2:
                continue
            s = by_id[sid]
            if id(s) in matched_s or not (c["is_flash"] or s["is_flash"]):
                continue
            cc, sc = color_set(c["name"]), color_set(s["name"])
            if cc and sc and cc != sc:
                continue
            r = difflib.SequenceMatcher(None, norm_name(c["name"]), norm_name(s["name"])).ratio()
            if r > best_r:
                best, best_r = s, r
        if best is not None and best_r >= FUZZY_THRESHOLD:
            add(c, best, f"名稱相似 {best_r:.0%}（請人工確認）", best_r)

    # 每個商品只留分數最高的一筆配對
    out, used_c, used_s = [], set(), set()
    for c, s, how, score in sorted(pairs.values(), key=lambda x: -x[3]):
        if id(c) in used_c or id(s) in used_s:
            continue
        used_c.add(id(c))
        used_s.add(id(s))
        out.append((c, s, how, score))
    return out


def recommendation(c, s):
    """回傳 (較便宜店家, 說明文字)。"""
    diff = s["sale"] - c["sale"]
    if diff == 0:
        return "同價", "兩家同價，看保固、贈品、運費與付款方式決定"
    cheap, other = (c, s) if diff > 0 else (s, c)
    pct = abs(diff) / max(c["sale"], s["sale"]) * 100
    txt = f"推薦{cheap['store']}，便宜 ${abs(diff):,}（{pct:.1f}%）"
    if cheap["is_flash"] and cheap["deadline"]:
        days = (cheap["deadline"] - NOW).total_seconds() / 86400
        txt += f"；限時下殺至 {cheap['deadline']:%m/%d}"
        if days <= SOON_DAYS:
            txt += "（即將截止，要買要快）"
    elif cheap["is_flash"]:
        txt += "；限時下殺中"
    if other["is_flash"]:
        txt += f"；{other['store']}也在下殺但仍較貴"
    elif cheap["is_flash"]:
        txt += f"；{other['store']}為一般價"
    return cheap["store"], txt


# ====================================================================
# Excel 輸出
# ====================================================================
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
GREEN = PatternFill("solid", fgColor="E2F0D9")
BLUE = PatternFill("solid", fgColor="DDEBF7")
YELLOW = PatternFill("solid", fgColor="FFF2CC")


def style_header(ws, ncols):
    for col in range(1, ncols + 1):
        c = ws.cell(1, col)
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def finish_sheet(ws, headers, widths, nrows, freeze="A2"):
    style_header(ws, len(headers))
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = freeze
    if nrows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{nrows + 1}"
    for row in ws.iter_rows(min_row=2, max_row=nrows + 1):
        for c in row:
            if c.font is None or c.font.name != "Arial":
                c.font = Font(name="Arial")


def out_path(name, dirpath):
    d = os.path.expanduser(dirpath) if dirpath else "."
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, f"{name}_{NOW:%Y%m%d_%H%M}.xlsx")


def fmt_dl(dt):
    return dt.strftime("%Y-%m-%d %H:%M") if isinstance(dt, datetime) else ""


def write_coolpc_excel(items, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "限時下殺"
    headers = ["分類", "品名", "原價", "下殺價", "折扣金額", "折扣%", "截止時間"]
    ws.append(headers)
    rows = sorted(items, key=lambda x: (x["ref"] - x["sale"]) if x["ref"] else 0, reverse=True)
    for i, it in enumerate(rows, start=2):
        ws.append([it["category"], it["name"], it["ref"] or None, it["sale"],
                   f'=IF(C{i}="","",C{i}-D{i})', f'=IF(OR(C{i}="",C{i}=0),"",E{i}/C{i})', it["deadline"]])
        for col in (3, 4, 5):
            ws.cell(i, col).number_format = "#,##0"
        ws.cell(i, 6).number_format = "0.0%"
        ws.cell(i, 7).number_format = "yyyy-mm-dd hh:mm"
    finish_sheet(ws, headers, [34, 80, 10, 10, 10, 8, 17], len(rows))
    ws.cell(len(rows) + 3, 1, f"資料來源：{COOLPC_URL}　擷取時間：{NOW:%Y-%m-%d %H:%M}").font = Font(
        name="Arial", italic=True, color="666666")
    wb.save(path)


def write_sinya_excel(items, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "欣亞限時下殺"
    headers = ["分類", "商品群組", "品名", "一般價", "特價", "實際售價", "市價", "折扣金額", "折扣%",
               "活動截止", "特價截止", "折扣說明", "判定依據", "庫存", "連結"]
    ws.append(headers)
    rows = sorted(items, key=lambda x: (x["ref"] - x["sale"]) if x["ref"] else 0, reverse=True)
    for i, it in enumerate(rows, start=2):
        ex = it.get("extra", {})
        ws.append([it["category"], it["group"], it["name"], ex.get("price"), ex.get("special") or None,
                   it["sale"], it["ref"] or None, f'=IF(G{i}="","",G{i}-F{i})',
                   f'=IF(G{i}="","",IF(G{i}=0,"",H{i}/G{i}))', ex.get("act_end", ""), ex.get("spe_end", ""),
                   it["note"], ex.get("why", ""), it["stock"], it["url"]])
        for col in (4, 5, 6, 7, 8):
            ws.cell(i, col).number_format = "#,##0"
        ws.cell(i, 9).number_format = "0.0%"
    finish_sheet(ws, headers, [18, 22, 70, 10, 10, 10, 10, 10, 8, 16, 16, 16, 18, 8, 38], len(rows), "D2")
    ws.cell(len(rows) + 3, 1, f"資料來源：{SINYA_BASE}/diy　擷取時間：{NOW:%Y-%m-%d %H:%M}").font = Font(
        name="Arial", italic=True, color="666666")
    wb.save(path)


def write_compare_excel(pairs, coolpc_flash, sinya_flash, path, deep):
    wb = Workbook()

    # ---------- 比價總表 ----------
    ws = wb.active
    ws.title = "比價總表"
    h1 = ["類別(推測)", "品名（原價屋）", "品名（欣亞）", "配對方式", "原價屋售價", "原價屋狀態",
          "欣亞售價", "欣亞狀態", "價差（欣亞−原價屋）", "省下%", "較便宜", "推薦說明",
          "原價屋原價", "欣亞市價(參考)", "欣亞連結"]
    ws.append(h1)
    rec = []
    for c, s, how, score in pairs:
        cheap, txt = recommendation(c, s)
        rec.append((abs(s["sale"] - c["sale"]), c, s, how, cheap, txt))
    rec.sort(key=lambda x: -x[0])
    for i, (_, c, s, how, cheap, txt) in enumerate(rec, start=2):
        c_state = f"限時下殺 至{c['deadline']:%m/%d}" if c["is_flash"] and c["deadline"] else (
            "限時下殺" if c["is_flash"] else "一般價")
        s_state = f"限時下殺 至{s['deadline']:%m/%d}" if s["is_flash"] and s["deadline"] else (
            "限時下殺" if s["is_flash"] else "一般價")
        ws.append([c["ucat"], c["name"], s["name"], how, c["sale"], c_state, s["sale"], s_state,
                   f"=G{i}-E{i}", f'=IF(MAX(E{i},G{i})=0,"",ABS(I{i})/MAX(E{i},G{i}))',
                   f'=IF(I{i}=0,"同價",IF(I{i}>0,"原價屋","欣亞"))', txt,
                   c["ref"] or None, s["ref"] or None, s["url"]])
        for col in (5, 7, 9, 13, 14):
            ws.cell(i, col).number_format = "#,##0;[Red]-#,##0"
        ws.cell(i, 10).number_format = "0.0%"
        if cheap == "原價屋":
            ws.cell(i, 5).fill = GREEN
        elif cheap == "欣亞":
            ws.cell(i, 7).fill = GREEN
        if "人工確認" in how:
            ws.cell(i, 4).fill = YELLOW
    finish_sheet(ws, h1, [12, 46, 46, 18, 11, 18, 11, 18, 14, 8, 8, 56, 11, 12, 34], len(rec), "C2")

    # ---------- 推薦清單 ----------
    ws2 = wb.create_sheet("推薦清單")
    h2 = ["排名", "類別(推測)", "建議購買", "建議店家", "價格", "另一家價格", "省下金額", "省下%", "截止", "備註"]
    ws2.append(h2)
    picks = [r for r in rec if r[0] > 0 and r[4] in ("原價屋", "欣亞")]
    # 優先：較便宜的一方正在限時下殺、且為型號相符
    picks.sort(key=lambda r: (not (r[4] == "原價屋" and r[1]["is_flash"] or r[4] == "欣亞" and r[2]["is_flash"]),
                              "人工確認" in r[3], -r[0]))
    for n, (diff, c, s, how, cheap, txt) in enumerate(picks[:30], start=1):
        win, lose = (c, s) if cheap == "原價屋" else (s, c)
        i = n + 1
        ws2.append([n, c["ucat"], (c["name"] if cheap == "原價屋" else s["name"]), cheap, win["sale"], lose["sale"],
                    f"=F{i}-E{i}", f"=G{i}/F{i}", fmt_dl(win["deadline"]) if win["is_flash"] else "",
                    ("待人工確認配對；" if "人工確認" in how else "") + ("限時下殺價" if win["is_flash"] else "一般價較低")])
        for col in (5, 6, 7):
            ws2.cell(i, col).number_format = "#,##0"
        ws2.cell(i, 8).number_format = "0.0%"
    if not picks:
        ws2.append(["", "", "目前配對到的同款商品兩家價格相同（或沒有配對），沒有需要特別推薦的價差商品。", "", "", "", "", "", "", ""])
    finish_sheet(ws2, h2, [6, 12, 70, 10, 10, 12, 10, 8, 17, 28], min(len(picks), 30))

    # ---------- 各家獨家下殺 ----------
    matched_c = {id(c) for c, _, _, _ in pairs}
    matched_s = {id(s) for _, s, _, _ in pairs}
    for title, items, matched, col_cat in (("原價屋獨家下殺", coolpc_flash, matched_c, "分類"),
                                           ("欣亞獨家下殺", sinya_flash, matched_s, "分類")):
        w = wb.create_sheet(title)
        hh = ["類別(推測)", col_cat, "品名", "售價", "自家原價/市價", "折扣金額", "折扣%", "截止時間", "連結"]
        w.append(hh)
        only = sorted([x for x in items if id(x) not in matched],
                      key=lambda x: (x["ref"] - x["sale"]) if x["ref"] else 0, reverse=True)
        for i, x in enumerate(only, start=2):
            w.append([x["ucat"], x["category"], x["name"], x["sale"], x["ref"] or None,
                      f'=IF(E{i}="","",E{i}-D{i})', f'=IF(OR(E{i}="",E{i}=0),"",F{i}/E{i})',
                      fmt_dl(x["deadline"]), x["url"]])
            for col in (4, 5, 6):
                w.cell(i, col).number_format = "#,##0"
            w.cell(i, 7).number_format = "0.0%"
        finish_sheet(w, hh, [12, 30, 76, 10, 12, 10, 8, 17, 34], len(only))

    # ---------- 說明 ----------
    ws5 = wb.create_sheet("說明")
    notes = [
        ("產生時間", f"{NOW:%Y-%m-%d %H:%M}"),
        ("比價範圍", "原價屋：整頁全部商品；欣亞：全部分類商品" if deep else
         "僅限時下殺商品之間互比（未使用 --deep，欣亞一般價商品沒有納入）"),
        ("配對方式", "①型號相符：品名中的型號字串相同（最可靠）；②型號部分相符：其中一邊型號字串較長（例如黏著後綴或版本），"
                     "③名稱相似：沒有型號時用文字相似度，需同類別且顏色不衝突；②③ 以黃底標示，請人工確認。"),
        ("價格比較基準", "一律比「實際售價」。原價屋的「原價」是它自己的下殺前價格；欣亞的「市價」是參考定價，"
                         "兩者折扣基準不同，不能直接比較折扣%。"),
        ("稅金/運費", "原價屋頁面標示含稅；欣亞標價是否含稅、運費、分期手續費與會員優惠請以結帳為準。"),
        ("限時下殺判定", "原價屋：品名帶「▼下殺到」；欣亞：有特價截止日/活動截止日/特價（推測規則，可能與官方標示略有差異）。"),
        ("類別(推測)", "依分類名稱與品名關鍵字自動歸類，可能有少量誤判。"),
        ("免責", "價格與庫存隨時變動，下單前請回到店家網站確認。"),
    ]
    ws5.append(["項目", "說明"])
    for k, v in notes:
        ws5.append([k, v])
    style_header(ws5, 2)
    ws5.column_dimensions["A"].width = 16
    ws5.column_dimensions["B"].width = 110
    for row in ws5.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial")
            c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)
    return len(rec)


# ====================================================================
# 主程式
# ====================================================================
def main():
    ap = argparse.ArgumentParser(description="原價屋 + 欣亞 限時下殺整合與比價")
    ap.add_argument("--only", choices=["coolpc", "sinya"], help="只輸出單一店家的下殺清單")
    ap.add_argument("--no-deep", action="store_true", help="欣亞只抓限時下殺商品（較快，比價範圍較小）")
    ap.add_argument("--from-excel", nargs=2, metavar=("原價屋.xlsx", "欣亞.xlsx"),
                    help="不上網，用既有的兩個下殺清單 Excel 做比價")
    ap.add_argument("-d", "--dir", help="輸出資料夾（優先於程式內 OUTPUT_DIR）")
    ap.add_argument("--workers", type=int, default=WORKERS)
    args = ap.parse_args()
    outdir = args.dir or OUTPUT_DIR
    deep = not args.no_deep and not args.from_excel

    coolpc_all, sinya_all = [], []
    if args.from_excel:
        coolpc_all = read_coolpc_excel(args.from_excel[0])
        sinya_all = read_sinya_excel(args.from_excel[1])
        print(f"讀入：原價屋 {len(coolpc_all)} 筆、欣亞 {len(sinya_all)} 筆（皆為限時下殺清單）")
    else:
        if args.only in (None, "coolpc"):
            print("[原價屋] 下載頁面…")
            coolpc_all = parse_coolpc(fetch_coolpc_html())
            print(f"[原價屋] 共 {len(coolpc_all)} 筆商品，限時下殺 {sum(x['is_flash'] for x in coolpc_all)} 筆")
        if args.only in (None, "sinya"):
            sinya_all = collect_sinya(sinya_session(), deep=deep, workers=args.workers)
            print(f"[欣亞] 共 {len(sinya_all)} 筆商品，限時下殺 {sum(x['is_flash'] for x in sinya_all)} 筆")

    coolpc_flash = [x for x in coolpc_all if x["is_flash"]]
    sinya_flash = [x for x in sinya_all if x["is_flash"]]

    try:
        if coolpc_all and not args.from_excel:
            p = out_path("下殺清單_原價屋", outdir)
            write_coolpc_excel(coolpc_flash, p)
            print(f"已輸出：{os.path.abspath(p)}（{len(coolpc_flash)} 筆）")
        if sinya_all and not args.from_excel:
            p = out_path("下殺清單_欣亞", outdir)
            write_sinya_excel(sinya_flash, p)
            print(f"已輸出：{os.path.abspath(p)}（{len(sinya_flash)} 筆）")
        if coolpc_all and sinya_all:
            pairs = match_stores(coolpc_all, sinya_all)
            p = out_path("比價推薦", outdir)
            n = write_compare_excel(pairs, coolpc_flash, sinya_flash, p, deep)
            print(f"已輸出：{os.path.abspath(p)}（配對 {n} 組同款商品）")
            if n == 0:
                print("  提示：兩家沒有配對到同款商品；可確認未使用 --no-deep，或兩家本期下殺品項重疊很少。")
    except PermissionError as e:
        sys.exit(f"無法寫入檔案：{e}。請先關閉已開啟的 Excel 檔再重跑。")


if __name__ == "__main__":
    main()
