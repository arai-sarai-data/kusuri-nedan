"""同じ薬、国別の値段：日本の薬価基準（内用薬）、英国 NHS Drug Tariff Part VIIIA、米国 NADAC（薬局の仕入れ価格の全国平均）を、
有効成分と1錠（1カプセル）あたりの含量でつなぎ、1錠あたりの価格を円で比べる。
日本の成分名（カタカナ）と英語の一般名は、読みの子音の並びで照合する（照合した両方の名前を表示して確かめられるようにする）。"""
import datetime as dt
import difflib
import io
import json
import re
import statistics
import unicodedata
from collections import defaultdict

import pandas as pd

from lib import oc

MHLW_INDEX = "https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000078916.html"
UK_PAGE = "https://www.nhsbsa.nhs.uk/pharmacies-gp-practices-and-appliance-contractors/drug-tariff/prescriptions-drug-tariff-part-viii"
MEDICAID = "https://data.medicaid.gov/api/1/metastore/schemas/dataset/items?show-reference-ids=false"
ECB = "https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist.zip"

# ---------- 名前の照合 ----------
KANA = {}
for row in ("アa イi ウu エe オo カka キki クku ケke コko サsa シsi スsu セse ソso タta チti ツtsu テte トto ナna ニni ヌnu ネne ノno "
            "ハha ヒhi フfu ヘhe ホho マma ミmi ムmu メme モmo ヤya ユyu ヨyo ラra リri ルru レre ロro ワwa ヲo ンn ガga ギgi グgu ゲge ゴgo "
            "ザza ジzi ズzu ゼze ゾzo ダda ヂzi ヅzu デde ドdo バba ビbi ブbu ベbe ボbo パpa ピpi プpu ペpe ポpo ヴbu ァa ィi ゥu ェe ォo ャya ュyu ョyo").split():
    KANA[row[0]] = row[1:]


def romaji(k):
    out = []
    for ch in k:
        if ch in "ャュョ" and out and len(out[-1]) >= 2:
            out[-1] = out[-1][:-1] + KANA[ch][-1]
        elif ch in "ァィゥェォ" and out and len(out[-1]) >= 2:
            out[-1] = out[-1][:-1] + KANA[ch]
        elif ch in KANA:
            out.append(KANA[ch])
    return "".join(out)


def skel(s):
    """子音の並び（母音・二重子音・似た音の違いを無視）。"""
    s = s.lower()
    for a, b in (("ph", "f"), ("th", "t"), ("ch", "k"), ("qu", "k"), ("ck", "k"), ("x", "ks"), ("tsu", "t"), ("ts", "t")):
        s = s.replace(a, b)
    s = re.sub(r"c(?=[eiy])", "s", s)
    s = s.replace("c", "k").replace("v", "b").replace("l", "r").replace("z", "s").replace("j", "s").replace("y", "i").replace("w", "").replace("h", "f")
    s = re.sub(r"[^a-z]", "", s)
    s = re.sub(r"[aeiou]", "", s)
    return re.sub(r"(.)\1+", r"\1", s)


JP_SALT = re.compile(r"(臭化水素酸|塩酸|硫酸|メシル酸|マレイン酸|酒石酸|フマル酸|コハク酸|クエン酸|酢酸|リン酸|ベシル酸|トシル酸|乳酸|"
                     r"カルシウム|ナトリウム|カリウム|マグネシウム|水和物|塩|エステル)")
EN_SALT = re.compile(r"\b(hydrochloride|hcl|hydrobromide|sodium|potassium|calcium|magnesium|mesylate|mesilate|maleate|sulfate|sulphate|tartrate|"
                     r"fumarate|succinate|citrate|acetate|phosphate|besylate|besilate|tosylate|lactate|hydrate|monohydrate|dihydrate|trihydrate|"
                     r"anhydrous|er|xl|dr|odt|chewable)\b", re.I)


def jp_ing(s):
    s = unicodedata.normalize("NFKC", s)
    if re.search(r"[・,、]|配合", s):
        return None          # 配合剤は除く
    return JP_SALT.sub("", s).strip()


def en_ing(s):
    s = EN_SALT.sub(" ", s.lower())
    s = re.sub(r"[^a-z ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s if s and " / " not in s else None


def mg(v, unit):
    v = float(v)
    u = unit.lower()
    return v * 1000 if u == "g" else v / 1000 if u in ("μg", "µg", "mcg", "microgram", "micrograms") else v


# ---------- 各国の価格 ----------
def japan():
    page = next((u for u in oc.links(MHLW_INDEX, r"topics/\d{4}/\d{2}/tp\d+-01\.html")), None)
    oc.check(page, "薬価基準収載品目リストのページが見つかりません")
    xl = [u for u in oc.links(page, r"\.xlsx?$") if re.search(r"-01_01\.xlsx?$", u)]
    oc.check(xl, "内用薬のExcelが見つかりません: %s" % page)
    df = pd.read_excel(io.BytesIO(oc.get(xl[0], cache="jp_" + xl[0].rsplit("/", 1)[-1])), header=None, dtype=str).fillna("")
    h = next(i for i in range(20) if df.iloc[i].astype(str).str.contains("成分名").any())
    df.columns = [str(c).replace("\n", "") for c in df.iloc[h]]
    df = df.iloc[h + 1:]
    c_ing, c_spec, c_name = oc.col(df, "成分名"), next(c for c in df.columns if c.strip() == "規格"), oc.col(df, "品名")
    c_price = next((c for c in df.columns if c.strip() == "薬価"), None)
    oc.check(c_price, "薬価の列が見つかりません: %s" % list(df.columns))
    out = {}
    for _, r in df.iterrows():
        spec = unicodedata.normalize("NFKC", r[c_spec]).replace(" ", "")
        m = re.fullmatch(r"([\d.]+)(mg|μg|µg|g)1(錠|カプセル)", spec)
        ing = jp_ing(r[c_ing])
        p = oc.num(r[c_price])
        if not m or not ing or not p:
            continue
        key = (ing, round(mg(m.group(1), m.group(2)), 4))
        if key not in out or p < out[key][0]:
            out[key] = (p, unicodedata.normalize("NFKC", r[c_name]))
    oc.check(len(out) > 1000, "日本の内用薬（錠・カプセル）が少なすぎます(%d)" % len(out))
    return out, page


def uk():
    an = [(u, t) for u, t, b in oc.anchors(UK_PAGE, r"\.(xlsx|csv)") if re.search(r"VIIIA|8A", t + u, re.I) and not re.search(r"Category M", t, re.I)]
    oc.check(an, "英国 Drug Tariff Part VIIIA のファイルが見つかりません")
    u = an[0][0]
    b = oc.get(u, cache="uk_" + re.sub(r"\W", "_", u.rsplit("/", 1)[-1]))
    raw = oc.read_csv(b, header=None) if u.lower().endswith(".csv") else pd.read_excel(io.BytesIO(b), header=None, dtype=str).fillna("")
    h = next(i for i in range(15) if raw.iloc[i].astype(str).str.contains("Medicine", case=False).any())
    df = raw.iloc[h + 1:].copy()
    df.columns = [str(c).strip() for c in raw.iloc[h]]
    c_med, c_pack, c_price = oc.col(df, "Medicine"), oc.col(df, "Pack"), oc.col(df, "Price")
    out = {}
    for _, r in df.iterrows():
        m = re.fullmatch(r"(.+?) ([\d.]+)(mg|microgram|micrograms|g) (tablets|capsules)", str(r[c_med]).strip(), re.I)
        pack, price = oc.num(r[c_pack]), oc.num(r[c_price])
        if not m or not pack or not price:
            continue
        ing = en_ing(m.group(1))
        if not ing:
            continue
        key = (ing, round(mg(m.group(2), m.group(3)), 4))
        per = price / 100 / pack          # ペンス→ポンド
        if key not in out or per < out[key]:
            out[key] = per
    oc.check(len(out) > 500, "英国の価格が少なすぎます(%d)" % len(out))
    return out, u


def us():
    items = oc.get(MEDICAID, as_json=True, cache="medicaid_items.json")
    nadac = sorted([d for d in items if str(d.get("title", "")).startswith("NADAC (National Average Drug Acquisition Cost)")],
                   key=lambda d: d.get("title", ""), reverse=True)
    oc.check(nadac, "NADACが見つかりません")
    dist = [x for x in nadac[0].get("distribution", []) if str(x.get("downloadURL", "")).endswith(".csv")]
    oc.check(dist, "NADACのCSVが見つかりません")
    u = dist[0]["downloadURL"]
    df = oc.read_csv(oc.get(u, cache="nadac_" + u.rsplit("/", 1)[-1]))
    c_desc, c_price, c_unit, c_date = oc.col(df, "Description"), oc.col(df, "Per Unit"), oc.col(df, "Pricing Unit"), oc.col(df, "Effective Date")
    last = df[c_date].max()
    df = df[df[c_date] == last]
    out = {}
    for _, r in df.iterrows():
        m = re.fullmatch(r"(.+?) ([\d.]+) (MG|MCG|G) (TABLET|CAPSULE)", str(r[c_desc]).strip(), re.I)
        p = oc.num(r[c_price])
        if not m or not p or str(r[c_unit]).upper() != "EA":
            continue
        ing = en_ing(m.group(1))
        if not ing:
            continue
        key = (ing, round(mg(m.group(2), m.group(3)), 4))
        if key not in out or p < out[key]:
            out[key] = p
    oc.check(len(out) > 1000, "米国の価格が少なすぎます(%d)" % len(out))
    return out, u


def fx():
    csv = next(iter(oc.unzip(oc.get(ECB, cache="ecb_%s.zip" % dt.date.today().strftime("%Y%m"))).values()))
    df = oc.read_csv(csv)
    df = df.iloc[:250]
    rate = {c: statistics.mean(float(x) for x in df[c] if oc.num(x)) for c in ("JPY", "USD", "GBP")}
    return {"GBP": rate["JPY"] / rate["GBP"], "USD": rate["JPY"] / rate["USD"]}


def run():
    jp, jp_src = japan()
    gb, gb_src = uk()
    try:
        usd, us_src = us()
    except oc.DataError as e:
        oc.log("US skipped", e)
        usd, us_src = {}, None
    rate = fx()
    en_names = {k[0] for k in list(gb) + list(usd)}
    sk = defaultdict(list)
    for n in en_names:
        if len(n) >= 5:
            sk[skel(n)].append(n)
    match = {}
    for ing in {k[0] for k in jp}:
        r_ = romaji(ing)
        cands = [skel(r_.replace("zi", "di")), skel(r_)]
        if len(cands[0]) < 4:
            continue
        hit = next((c for c in cands if c in sk and len(sk[c]) == 1), None)
        if hit:
            match[ing] = sk[hit][0]
            continue
        for c in cands:
            best = difflib.get_close_matches(c, list(sk), n=1, cutoff=0.92)
            if best and len(sk[best[0]]) == 1:
                match[ing] = sk[best[0]][0]
                break
    oc.log("matched ingredients", len(match))
    rows = []
    for (ing, dose), (p, name) in jp.items():
        en = match.get(ing)
        if not en:
            continue
        g = gb.get((en, dose))
        u = usd.get((en, dose))
        if g is None and u is None:
            continue
        r = {"ing": ing, "en": en, "dose": "%gmg" % dose, "jp": p, "jp_name": name,
             "uk": g * rate["GBP"] if g is not None else None, "us": u * rate["USD"] if u is not None else None}
        others = [x for x in (r["uk"], r["us"]) if x]
        r["ratio"] = p / min(others)
        r["ratio_max"] = p / max(others)
        rows.append(r)
    oc.check(len(rows) > 100, "照合できた薬が少なすぎます(%d)" % len(rows))
    cols = [{"key": "ing", "label": "成分（日本）", "label_en": "Ingredient (JP)"}, {"key": "en", "label": "成分（英語）", "label_en": "Ingredient"},
            {"key": "dose", "label": "1錠の含量", "label_en": "Strength"}, {"key": "jp", "label": "日本（円）", "label_en": "Japan (JPY)", "type": "num", "fmt": "1"},
            {"key": "uk", "label": "英国（円）", "label_en": "UK (JPY)", "type": "num", "fmt": "1"}, {"key": "us", "label": "米国（円）", "label_en": "US (JPY)", "type": "num", "fmt": "1"},
            {"key": "ratio", "label": "日本÷最安の国（倍）", "label_en": "Japan / cheapest", "type": "num", "fmt": "1", "bar": True}]
    meth = ("1錠（1カプセル）あたりの価格を比べました。日本は薬価基準（内用薬）の同じ成分・同じ含量のうち最も安い品目、英国は NHS Drug Tariff Part VIIIA（薬局への償還価格）、"
            "米国は NADAC（薬局の仕入れ価格の全国平均、最新週）です。為替は欧州中央銀行の参照レートの直近250営業日の平均"
            "（1ポンド＝%.1f円、1ドル＝%.1f円）。日本の成分名と英語名は読みで照合しており、両方の名前を表で確かめられます。配合剤・徐放錠などは除きました。" % (rate["GBP"], rate["USD"]))
    meth_en = "Price per tablet/capsule. Japan: cheapest NHI-listed product; UK: Drug Tariff Part VIIIA; US: NADAC (latest week). Converted to JPY with ECB 250-day average rates."
    R = [{"id": "jp-high", "tab": "日本が高い", "tab_en": "Japan higher", "title": "日本のほうが高い薬", "title_en": "Drugs that cost more in Japan",
          "desc": "日本の価格が、比べた国の最安値の何倍か。", "rows": sorted([r for r in rows if r["ratio"] > 1], key=lambda r: -r["ratio"]),
          "columns": cols, "method": meth, "method_en": meth_en, "share_label": "ing", "share_value": "ratio"},
         {"id": "jp-low", "tab": "日本が安い", "tab_en": "Japan cheaper", "title": "日本のほうが安い薬", "title_en": "Drugs that cost less in Japan",
          "desc": "比べた国の最高値に対して、日本の価格が何分の1か（倍率が小さい順）。", "rows": sorted([r for r in rows if r["ratio_max"] < 1], key=lambda r: r["ratio_max"]),
          "columns": cols[:-1] + [{"key": "ratio_max", "label": "日本÷最高の国（倍）", "label_en": "Japan / most expensive", "type": "num", "fmt": "2", "bar": True}],
          "method": meth, "method_en": meth_en, "share_label": "ing", "share_value": "ratio_max"}]
    srcs = [{"name": "薬価基準収載品目リスト", "org": "厚生労働省", "url": jp_src, "license": "政府標準利用規約（第2.0版）"},
            {"name": "NHS Drug Tariff Part VIIIA", "org": "NHS Business Services Authority", "url": UK_PAGE, "license": "Open Government Licence"},
            {"name": "Euro foreign exchange reference rates", "org": "European Central Bank", "url": "https://www.ecb.europa.eu/stats/policy_and_exchange_rates/euro_reference_exchange_rates/html/index.en.html", "license": "出典明記で利用可"}]
    if us_src:
        srcs.append({"name": "NADAC", "org": "Centers for Medicare & Medicaid Services", "url": "https://data.medicaid.gov/", "license": "パブリックドメイン"})
    meta = {"data_period": "最新の公表価格",
            "stats": [{"label": "比べた薬（成分×含量）", "label_en": "Products compared", "value": len(rows), "unit": "品目"},
                      {"label": "日本が最安の国より高い薬", "label_en": "Japan above cheapest", "value": sum(1 for r in rows if r["ratio"] > 1), "unit": "品目"},
                      {"label": "日本÷最安の国（中央値）", "label_en": "Median ratio", "value": statistics.median(r["ratio"] for r in rows), "fmt": "2", "unit": "倍"}],
            "sources": srcs}
    search = [{"n": "%s %s" % (r["ing"], r["dose"]), "s": r["en"], "k": [["日本", "%.1f円" % r["jp"]]] + ([["英国", "%.1f円" % r["uk"]]] if r["uk"] else []) + ([["米国", "%.1f円" % r["us"]]] if r["us"] else [])} for r in rows]
    oc.write(meta, R, search=search)


if __name__ == "__main__":
    oc.main(run)
