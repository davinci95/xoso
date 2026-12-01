"""
XO SO RANKER - 1 file duy nhat cho 4 loai: Lotto 5/35, Mega 6/45, Max 3D, Max 3D Pro.

PHEU LOC (sheet "Phe loc" trong bao cao): tat ca to hop -> chua tung ra -> pattern -> khoang tong -> khoang ti le cao
(cac dac trung phu >= 80% ky that) -> cham xac suat uoc luong, loai dan moi vong 50% -> 1-2 bo cuoi (khong trung so).

MOI LOAI -> 1 FILE BAO CAO (bao_cao/bao_cao_<loai>.xlsx) gom 5 sheet:
  Tong quan | Phe loc | Thong ke | Bo loc | Kiem dinh | Ket qua cac ky | Lich su ve (ve da chon + doi chieu ket qua that)

CACH CHON VE (--mode):  co_so (mac dinh) = KIEM DINH THONG KE: chi uu tien neu du lieu cho thay lech khoi ngau nhien co y nghia
                                  (p hieu chinh Holm < 0.01) VA dung vung qua 2 nua du lieu; khong thi chon ngau nhien deu
                        random  = ngau nhien deu trong vung loc
                        phobien = ngau nhien nhung uu tien so it nguoi chon (tranh ngay sinh/so may man)
                        diem    = lay mau theo diem mo hinh (thong ke/ML) + backtest - khong tot hon random

LENH (chay trong thu muc nay):
  python xoso.py                 cao du lieu moi + bao cao + du doan cho TAT CA cac loai
  python xoso.py mega645         chi 1 loai (power535 | mega645 | max3d | max3d_pro), them -n SO_VE
  python xoso.py due             chi cap nhat loai nao vua co ky quay moi (dung cho Task Scheduler / cron / GitHub Actions)
  python xoso.py auto            chay nen, tu dong theo gio quay cua tung loai (xem GAMES)

TUY CHON: -n SO_VE | --no-crawl (khong len mang) | --auto-sum PCT [--fit] [--center draws|pool] (tu chon khoang tong, vung loc <= PCT% so to hop; --fit: chon cac tong roi rac theo lich su)
          --sum LO1 HI1 [LO2 HI2 ...] [--outside] (tu dat 1 hoac nhieu khoang tong, chi khi chon 1 loai)

THU VIEN: numpy pandas scipy openpyxl requests beautifulsoup4 lxml (scikit-learn, xgboost, lightgbm: tuy chon - thieu thi bo thanh phan tuong ung)

TRUNG THUC: xo so la ngau nhien doc lap tung ky. Chuong trinh chi thu hep / sap xep / random hoa danh sach ve,
KHONG tang xac suat trung thuong (bao cao Backtest tu kiem chung dieu nay moi lan chay).
"""

import argparse
import itertools
import json
import math
import re
import sys
import time
import uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats
from scipy.stats import binomtest
try:
    from sklearn.ensemble import RandomForestClassifier
except Exception:                     # vd Windows Application Control chan DLL cua scikit-learn -> bo thanh phan RandomForest
    RandomForestClassifier = None
try:
    from xgboost import XGBClassifier
except Exception:
    XGBClassifier = None
try:
    from lightgbm import LGBMClassifier
except Exception:
    LGBMClassifier = None

ROOT = Path(__file__).resolve().parent
DATA, REPORT = ROOT / "data", ROOT / "bao_cao"
VN = timezone(timedelta(hours=7))
DELAY_PHUT, RETRY_PHUT, RETRY_LAN = 20, 10, 6     # che do auto: doi 20' sau gio quay, thu lai moi 10' toi da 6 lan
TRAIN_DRAWS = 400                                  # so ky gan nhat dung huan luyen model ML
THU = ["Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy", "Chủ Nhật"]

# ---------------------------------------------------------------------------
# CAU HINH TUNG LOAI (sua o day: so ve, khoang tong, lich quay)
#   tickets  so ve moi lan chay (cac ve khong trung so nao)     days  thu quay (0=Thu Hai)   times  gio quay
#   basis, band  khoang tong mac dinh = trung binh +/- band x do lech chuan cua tong, tinh tren:
#                basis="pool"  cac bo CHUA TUNG RA (da qua pattern)  |  basis="draws" `recent` ky gan nhat cua cac ky da quay
#   auto     (neu dat so, vd 5) thay bang: vung loc toi da auto% tong so to hop, chuong trinh TU CHON khoang tong theo lich su
#   sum      (neu muon tu dat) danh sach khoang tong [(lo,hi), ...]; None = dung recent/band hoac auto   temp  >1 random deu hon, <1 nghieng ve diem cao
# ---------------------------------------------------------------------------
_AJAX = "https://vietlott.vn/ajaxpro/Vietlott.PlugIn.WebParts.{}CompareWebPart,Vietlott.PlugIn.WebParts.ashx"
GAMES = {
    "power535": dict(name="Lotto 5/35", kind="set", k=5, n=35, power=12, tickets=1, days=range(7), times=["13:00", "21:00"],
                     sum=None, auto=None, recent=100, band=0.5, basis="pool", range_min=13, exclude={1}, max_run=3, ld=3, dec=4, temp=100,
                     url=_AJAX.format("Game535"), body={"Key": "d0ea794f", "ArrayNumbers": [[""] * 35 for _ in range(5)]}),
    "mega645": dict(name="Mega 6/45", kind="set", k=6, n=45, power=0, tickets=2, days=[2, 4, 6], times=["18:00"],
                    sum=None, auto=None, recent=100, band=0.5, basis="pool", range_min=20, exclude=set(), max_run=5, ld=4, dec=5, temp=1.0,
                    url=_AJAX.format("Game645"), body={"Key": "8290fce2", "ArrayNumbers": [[""] * 18 for _ in range(6)]}),
    "max3d": dict(name="Max 3D", kind="pair", tickets=2, days=[0, 2, 4], times=["18:00"], sum=None, auto=None, recent=100, band=0.5, basis="pool", temp=100,
                  url=_AJAX.format("GameMax3D"), body={"GameId": "5", "number01": "123", "number02": "321"}),
    "max3d_pro": dict(name="Max 3D Pro", kind="pair", tickets=2, days=[1, 3, 5], times=["18:00"], sum=None, auto=None, recent=100, band=0.5, basis="pool", temp=100,
                      url=_AJAX.format("GameMax3DPro"), body={"GameId": "7", "number01": "123", "number02": "321"}),
}
for _k, _g in GAMES.items():
    _g.setdefault("power", 0)
    _g.setdefault("fit", False)
    _g.setdefault("center", "draws")
    _g.update(key=_k, outside=False, m=_g.get("k", 2), base=(_g["n"] + 1) if _g["kind"] == "set" else 1000,
              lo=1 if _g["kind"] == "set" else 0, N=_g["n"] if _g["kind"] == "set" else 1000)


# ---------------------------------------------------------------------------
# 1. CAO DU LIEU (cap nhat tang dan: chi tai cac ky moi, gop vao data/<loai>.jsonl)
# ---------------------------------------------------------------------------
def _parse_numbers(html):
    from bs4 import BeautifulSoup
    out = []
    for tr in BeautifulSoup(html, "lxml").select("table tr"):
        tds = tr.find_all("td")
        if len(tds) < 3:
            continue
        try:
            d = tds[0].text.strip().split("/")
            nums = [int(s.text.strip()) for s in tds[2].find_all("span") if s.text.strip().isdigit()]
            if nums:
                out.append({"id": tds[1].text.strip().zfill(5), "date": f"{d[2]}-{d[1]}-{d[0]}", "result": nums})
        except Exception:
            continue
    return out


def _parse_digits(html):
    from bs4 import BeautifulSoup
    out = []
    for tr in BeautifulSoup(html, "lxml").select("table tr"):
        tds, divs = tr.find_all("td"), tr.find_all("div")
        if not tds or not divs or "Ngày: " not in divs[0].get_text():
            continue
        d = divs[0].get_text().split("Ngày: ")[1].strip().split("/")
        a = tds[0].find_all("a")
        box = tr.find("div", class_="tong_day_so_ket_qua")
        if not a or not box:
            continue
        sp = [s.get_text().strip() for s in box.find_all("span", class_="bong_tron") if s.get_text().strip()]
        c = ["".join(sp[i:i + 3]) for i in range(0, len(sp), 3)]
        if len(c) >= 20:
            res = {"Giải Đặc biệt": c[0:2], "Giải Nhất": c[2:6], "Giải Nhì": c[6:12], "Giải ba": c[12:20]}
            out.append({"id": a[0].text.strip().zfill(5), "date": f"{d[2]}-{d[1]}-{d[0]}", "result": res})
    return out


def read_jsonl(key):
    p = DATA / f"{key}.jsonl"
    if not p.exists():
        return {}
    rows = (json.loads(x) for x in p.open(encoding="utf-8") if x.strip())
    return {r["id"]: r for r in rows}


NET_ERR = []     # cac loai tai du lieu that bai trong lan chay nay (de lenh `due` bao loi ro rang)


def crawl_update(key):
    """Tai cac ky moi nhat tu vietlott.vn roi gop vao file jsonl. Tra ve so ky moi."""
    import requests
    g, old = GAMES[key], read_jsonl(key)
    parse = _parse_numbers if g["kind"] == "set" else _parse_digits
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/122.0 Safari/537.36",
               "Content-Type": "text/plain; charset=utf-8", "X-AjaxPro-Method": "ServerSideDrawResult",
               "X-Requested-With": "XMLHttpRequest", "Origin": "https://vietlott.vn"}
    new, page, known_streak, empty = {}, 0, 0, 0
    while True:
        body = {"CheckMulti": False if g["kind"] == "set" else 0, "GameDrawId": "",
                "ORenderInfo": {"SiteAlias": "main.vi", "SiteId": "main.frontend.vi", "SiteLang": "vi"},
                "PageIndex": page, **g["body"]}
        try:
            res = requests.post(f"{g['url']}?_cb={uuid.uuid4().hex}", data=json.dumps(body), headers=headers, timeout=20)
            if res.status_code != 200:
                raise RuntimeError(f"HTTP {res.status_code}")
            rows = parse(res.json().get("value", {}).get("HtmlContent", ""))
        except Exception as e:
            NET_ERR.append(key)
            print(f"  ! {g['name']}: lỗi tải dữ liệu từ vietlott.vn ({type(e).__name__}: {str(e)[:80]})")
            break
        if page == 0 and not rows:
            NET_ERR.append(key)
            print(f"  ! {g['name']}: vietlott.vn trả về trang không có dữ liệu (có thể bị chặn hoặc đổi giao diện)")
            break
        empty = 0 if rows else empty + 1
        if empty >= 2:
            break
        fresh = [r for r in rows if r["id"] not in old]
        new.update({r["id"]: r for r in rows})
        known_streak = 0 if fresh else known_streak + 1
        if old and known_streak >= 2:      # 2 trang lien tiep khong co ky moi -> dung (chi cap nhat)
            break
        page += 1
        time.sleep(0.2)
    merged = {**old, **new}
    if len(merged) > len(old):
        DATA.mkdir(exist_ok=True)
        with (DATA / f"{key}.jsonl").open("w", encoding="utf-8") as f:
            for r in sorted(merged.values(), key=lambda r: int(r["id"])):
                f.write(json.dumps(r, ensure_ascii=False) + "\n")
    return len(merged) - len(old)


def load(key):
    """Doc data/<loai>.jsonl -> DataFrame: id, date, main (bo so chinh / cap Giai DB), nums (moi so ra trong ky), power."""
    g, rows = GAMES[key], sorted(read_jsonl(key).values(), key=lambda r: int(r["id"]))
    if g["kind"] == "pair":
        tiers = [list(r["result"].values()) for r in rows]
        main = [sorted(int(x) for x in t[0]) for t in tiers]
        nums, power = [[int(x) for tier in t for x in tier] for t in tiers], [None] * len(rows)
    else:
        main = [sorted(r["result"][:g["k"]]) for r in rows]
        nums, power = main, [r["result"][g["k"]] if g["power"] else None for r in rows]
    return pd.DataFrame({"id": [int(r["id"]) for r in rows], "date": pd.to_datetime([r["date"] for r in rows]),
                         "main": main, "nums": nums, "power": power})


def occurrence_matrix(df, g):
    occ = np.zeros((len(df), g["N"]), dtype=np.float32)
    for i, nums in enumerate(df["nums"]):
        occ[i, np.array(nums) - g["lo"]] = 1
    return occ


# ---------------------------------------------------------------------------
# 2. CHAM DIEM TUNG SO (thong ke + RandomForest + XGBoost + LightGBM + Markov + Bayesian)
# ---------------------------------------------------------------------------
def _norm(x):
    return (x - x.min()) / (np.ptp(x) + 1e-9)


def _features(occ):
    """4 dac trung tai ky i (da gom ky i): tan suat toan bo / 30 / 10 ky + so ky chua ra. Hinh (n, N, 4)."""
    n = len(occ)
    c = np.vstack([np.zeros((1, occ.shape[1])), occ.cumsum(0)])
    i = np.arange(1, n + 1)
    freq = lambda w: (c[i] - c[np.maximum(0, i - w)]) / np.minimum(i, w)[:, None]
    gap, last = np.zeros(occ.shape), np.full(occ.shape[1], -1)
    for t in range(n):
        last[occ[t] == 1] = t
        gap[t] = (t - last) / n
    return np.stack([freq(n), freq(30), freq(10), gap], axis=2).astype(np.float32)


def _ml(X, occ, factory):
    lo = max(0, len(occ) - 1 - TRAIN_DRAWS)
    clf = factory().fit(X[lo:-1].reshape(-1, 4), occ[lo + 1:].ravel())   # 1 model chung cho moi so
    return _norm(clf.predict_proba(X[-1])[:, 1])


def score_numbers(occ):
    """Diem 0-1 cho tung so (so cang cao = mo hinh cang 'ua'). Tra ve (diem, ten cac thanh phan)."""
    X, p = _features(occ), float(occ.mean())
    trans = occ[:-1].T @ occ[1:]
    trans = trans / np.maximum(trans.sum(1, keepdims=True), 1)
    comps = {"Thống kê": _norm(0.30 * X[-1, :, 0] + 0.35 * X[-1, :, 1] + 0.15 * X[-1, :, 2] + 0.20 * X[-1, :, 3]),
             "Markov": _norm(trans[occ[-1] == 1].mean(0)),
             "Bayesian": _norm((1 + occ.sum(0)) / (1 + (1 / p - 1) + len(occ))),
             }
    models = {"RandomForest": RandomForestClassifier and (lambda: RandomForestClassifier(
                  n_estimators=100, max_depth=6, min_samples_leaf=50, n_jobs=-1, random_state=42)),
              "XGBoost": XGBClassifier and (lambda: XGBClassifier(n_estimators=100, max_depth=3, verbosity=0, random_state=42)),
              "LightGBM": LGBMClassifier and (lambda: LGBMClassifier(
                  n_estimators=100, max_depth=3, min_child_samples=50, verbose=-1, random_state=42))}
    for name, factory in models.items():
        if factory:
            try:
                comps[name] = _ml(X, occ, factory)
            except Exception:      # thieu thu vien phu thuoc (vd xgboost can scikit-learn) hoac bi Windows chan -> bo thanh phan nay
                pass
    return _norm(sum(comps.values()) / len(comps)), list(comps)


# ---------------------------------------------------------------------------
# 3. BO LOC (vector hoa): ly do loai cua tung to hop -> pool ung vien
# ---------------------------------------------------------------------------
_POOL_CACHE = {}


def all_combos(g):
    if g["key"] not in _POOL_CACHE:
        if g["kind"] == "pair":
            _POOL_CACHE[g["key"]] = np.stack(np.triu_indices(1000, 1), axis=1).astype(np.int16)
        else:
            it = itertools.chain.from_iterable(itertools.combinations(range(1, g["n"] + 1), g["k"]))
            _POOL_CACHE[g["key"]] = np.fromiter(it, dtype=np.uint8, count=math.comb(g["n"], g["k"]) * g["k"]).reshape(-1, g["k"])
    return _POOL_CACHE[g["key"]]


def _max_group(x, groups):
    return np.max([(x == v).sum(1) for v in range(groups)], axis=0)


def reasons(c, g, with_sum=True):
    """{ten ly do: mang bool} - to hop bi loai neu BAT KY ly do nao dung. Dung chung cho pool va kiem dinh ky that."""
    c = c.astype(np.int16)
    if g["kind"] == "pair":
        d = np.stack([c // 100, c // 10 % 10, c % 10], axis=2)            # (M, 2, 3) chu so
        a, b = d[:, 0], d[:, 1]
        step = np.diff(d, axis=2)
        tot = d.sum(axis=(1, 2))
        r = {"số lặp 3 chữ số": ((d[:, :, 0] == d[:, :, 1]) & (d[:, :, 1] == d[:, :, 2])).any(1),
             "số liền tiếp (123/321)": ((step == 1).all(2) | (step == -1).all(2)).any(1),
             "hai số đối xứng (123 & 321)": (a[:, ::-1] == b).all(1),
             "hai số trùng ≥2 vị trí": (a == b).sum(1) >= 2}
    else:
        df_ = np.diff(c, axis=1)
        run = best = np.ones(len(c), dtype=np.int8)
        for i in range(1, g["k"]):
            run = np.where(c[:, i] == c[:, i - 1] + 1, run + 1, 1).astype(np.int8)
            best = np.maximum(best, run)
        tot = c.sum(1)
        r = {"cấp số cộng": (df_ == df_[:, :1]).all(1),
             "cùng chẵn/lẻ": ((c % 2) == (c[:, :1] % 2)).all(1),
             f"≥{g['max_run']} số liên tiếp": best >= g["max_run"],
             "khoảng trải hẹp": (c[:, -1] - c[:, 0]) < g["range_min"],
             f"≥{g['ld']} số cùng chữ số cuối": _max_group(c % 10, 10) >= g["ld"],
             f"≥{g['dec']} số cùng chục": _max_group(c // 10, 10) >= g["dec"],
             "chứa số bị loại": np.isin(c, list(g["exclude"])).any(1) if g["exclude"] else np.zeros(len(c), bool)}
    if with_sum and g["sum"]:
        lo, hi, inv, inside = min(a for a, _ in g["sum"]), max(b for _, b in g["sum"]), g["outside"], sum_mask(tot, g, True)
        r["tổng quá thấp"] = (not inv) & (tot < lo)
        r["tổng quá cao"] = (not inv) & (tot > hi)
        r["tổng rơi vào khoảng trống giữa các khoảng chọn"] = (not inv) & (tot >= lo) & (tot <= hi) & ~inside
        r["tổng nằm trong khoảng (chế độ 'ngoài')"] = inv & inside
    return r


def combo_sums(c, g):
    c = c.astype(np.int16)
    return ((c // 100) + (c // 10 % 10) + (c % 10)).sum(1) if g["kind"] == "pair" else c.sum(1)


def sum_mask(tot, g, raw=False):
    """True neu tong nam trong HOP cac khoang g['sum'] (che do 'ngoai': dao lai). raw=True: khong dao."""
    m = np.zeros(len(tot), bool)
    for lo, hi in g["sum"]:
        m |= (tot >= lo) & (tot <= hi)
    return m if raw or not g["outside"] else ~m


_PAT = {}


def pattern_base(g):
    """(moi to hop, tong cua chung, mask qua cac bo loc PATTERN) - tinh 1 lan/loai, khong phu thuoc khoang tong."""
    if g["key"] not in _PAT:
        c = all_combos(g)
        bad = np.concatenate([np.any(list(reasons(c[i:i + 10 ** 6], g, False).values()), axis=0) for i in range(0, len(c), 10 ** 6)])
        _PAT[g["key"]] = (c, combo_sums(c, g), ~bad)
    return _PAT[g["key"]]


def draw_info(df, g):
    """Tong cua cac ky that + ky nao qua bo loc pattern."""
    a = np.array(df["main"].tolist())
    return combo_sums(a, g), ~np.any(list(reasons(a, g, False).values()), axis=0)


def auto_sums(th, okd, g, pct, fit=False, center="draws", drawn=None):
    """Tu chon khoang tong sao cho vung loc <= pct% tong so to hop.
    fit=False (mac dinh): 1 khoang lien tuc quanh trung vi tong cua cac ky that.
    fit=True: cac gia tri tong ROI RAC co ky that vuot ky vong nhieu nhat (diem z) - de bi 'hoc vet' nhieu, xem muc Kiem tra ngoai mau."""
    c, tot, pre = pattern_base(g)
    size = int(max(tot.max(), th.max())) + 1
    cp, cd = np.bincount(tot[pre], minlength=size), np.bincount(th[okd], minlength=size)
    e = okd.sum() * cp / cp.sum()
    z = (cd - e) / np.sqrt(e + 1)
    used, vals = 0.0, []
    if center == "pool":        # tam = trung vi tong cua cac to hop CHUA TUNG RA (da qua pattern), thay vi cua cac ky da quay
        med = int(np.median(tot[pre & ~np.isin(keys(c, g), keys(np.array(drawn), g))]))
    else:
        med = int(np.median(th))
    cand = [v for v in range(size) if e[v] >= 3] if fit else [v for v in range(size) if cp[v] > 0]   # fit: chi xet tong du "day"
    for v in sorted(cand, key=(lambda v: -z[v]) if fit else (lambda v: (abs(v - med), v))):
        if used + cp[v] / len(c) > pct / 100 and (fit or vals):     # khoang lien tuc luon co it nhat gia tri trung vi
            if fit:
                continue
            break
        vals.append(v)
        used += cp[v] / len(c)
    iv = []
    for v in sorted(vals):
        if iv and v == iv[-1][1] + 1:
            iv[-1][1] = v
        else:
            iv.append([v, v])
    return [tuple(x) for x in iv]


def holdout(th, okd, g, pct, fit=False, center="draws", drawn=None):
    """Chon khoang tren 70% ky cu, thu tren 30% ky moi: (lot tren cu, lot tren moi, ky vong ngau nhien, so ky moi, so ky moi lot)."""
    cut = int(len(th) * 0.7)
    gg = {**g, "sum": auto_sums(th[:cut], okd[:cut], g, pct, fit, center, drawn and drawn[:cut]), "outside": False}
    inside = okd & sum_mask(th, gg)
    c, tot, pre = pattern_base(g)
    return inside[:cut].mean(), inside[cut:].mean(), float((pre & sum_mask(tot, gg)).mean()), len(th) - cut, int(inside[cut:].sum())


def fmt_iv(iv):
    return ", ".join(f"{a}" if a == b else f"{a}–{b}" for a, b in iv)


def keys(c, g):
    return sum(c[:, i].astype(np.int64) * g["base"] ** i for i in range(g["m"]))


def build_pool(g, drawn):
    """Pool = moi to hop - to hop bi pattern loai - to hop da tung ra (bo so chinh / cap Giai DB that)."""
    c, tot, pre = pattern_base(g)
    ok = pre & sum_mask(tot, g)
    pool = c[ok]
    keep = ~np.isin(keys(pool, g), keys(np.array(drawn), g))
    return pool[keep], float(ok.mean()), len(c), int((~keep).sum())


# ---------------------------------------------------------------------------
# 4. CHON VE: lay mau co trong so (khong lap), cac ve khong trung so nao
# ---------------------------------------------------------------------------
def popularity(g):
    """Do 'pho bien' (>=1) cua tung so = muc do nguoi choi hay chon. GIA DINH, khong co so lieu that - sua neu ban biet thoi quen nguoi choi."""
    v = np.arange(g["lo"], g["lo"] + g["N"])
    if g["kind"] == "set":
        return 1 + 0.6 * (v <= 31) + 0.4 * (v <= 12)                      # ngay / thang sinh
    d = np.stack([v // 100, v // 10 % 10, v % 10], axis=1)
    return 1 + 0.25 * np.isin(d, [6, 8, 9]).sum(1) - 0.15 * (d == 4).sum(1)   # so may man 6/8/9, kieng 4


def pick_tickets(pool, w, n, g, rng, temp, rank=None):
    """Lay mau co trong so w (moi to hop) khong lap lai; temp nho -> bam sat to hop trong so cao. rank: diem tung so de xep so trong ve."""
    n = min(n, g["N"] // g["m"])
    w = np.clip(w, 1e-12, None)
    keyv = np.log(rng.random(len(w))) / (w ** (1.0 / temp))             # Efraimidis-Spirakis (cang lon cang uu tien)
    top = min(len(w), 50000)
    order = np.argpartition(keyv, -top)[-top:]
    order = order[np.argsort(-keyv[order])]
    tix, used = [], set()
    for i in order:
        t = [int(x) for x in pool[i]]
        if used.isdisjoint(t):
            tix.append((sorted(t, key=lambda v: -rank[v - g["lo"]]) if (g["kind"] == "pair" and rank is not None) else t, float(w[i])))
            used.update(t)
            if len(tix) >= n:
                break
    return tix


# ---------------------------------------------------------------------------
# 4b. KIEM DINH "CO LECH KHOI NGAU NHIEN KHONG" -> co so de uu tien so (neu co)
# ---------------------------------------------------------------------------
COSO_TEMP, SHRINK, ALPHA = 0.02, 100, 0.01   # COSO_TEMP nho = bam sat to hop co xac suat uoc luong cao nhat; SHRINK: do 'co' ve ky vong; ALPHA: nguong y nghia (Holm)


def bias_tests(df, g):
    """Chay cac phep thu thong ke. Tra ve (bang ket qua, trong so de chon ve).
    Mot phep thu CHI duoc dung de uu tien so khi: p hieu chinh Holm < ALPHA (trong cac phep thu cua loai nay) VA
    uoc luong tren 1 nua du lieu du doan tot hon deu tren nua con lai, ca 2 chieu (log-likelihood ratio > 0)."""
    rng, n = np.random.default_rng(7), len(df)
    A, B = df.iloc[:n // 2], df.iloc[n // 2:]
    T = []

    def chi_p(cnt, e):
        exp, m = e * cnt.sum(), e * cnt.sum() >= 5
        if m.all():
            return stats.chisquare(cnt, exp).pvalue
        return stats.chisquare(np.append(cnt[m], cnt[~m].sum()), np.append(exp[m], exp[~m].sum())).pvalue

    def add(name, e, idx, kind, lab, pos=None, p=None):
        cnt = np.bincount(np.concatenate(idx(df)), minlength=len(e))
        T.append(dict(name=name, e=e, idx=idx, kind=kind, lab=lab, pos=pos, p=chi_p(cnt, e) if p is None else p, cnt=cnt))

    def info(name, p):
        T.append(dict(name=name, e=None, p=p, kind="info"))

    if g["kind"] == "pair":
        for pos, nm in enumerate(["hàng trăm", "hàng chục", "hàng đơn vị"]):
            add(f"Chữ số {nm} ra đều nhau", np.full(10, 0.1), lambda sub, pos=pos: [(np.array(m) // 10 ** (2 - pos)) % 10 for m in sub.nums],
                "digit", lambda j: f"chữ số {j}", pos)
        nums = np.array([x for m in df.nums for x in m])
        c = np.bincount(nums, minlength=1000)
        ch = lambda c_: ((c_ - len(nums) / 1000) ** 2 / (len(nums) / 1000)).sum()
        sims = [ch(np.bincount(rng.integers(0, 1000, len(nums)), minlength=1000)) for _ in range(200)]
        info("Mỗi bộ ba số ra đều nhau", (1 + sum(x >= ch(c) for x in sims)) / 201)
        ov = np.array([len(set(df.nums.iloc[i]) & set(df.nums.iloc[i - 1])) for i in range(1, n)])
        info("Số trùng với kỳ liền trước đúng như kỳ vọng", stats.ttest_1samp(ov, 400 / 1000).pvalue)
    else:
        N, K = g["n"], g["k"]
        c = np.bincount(np.concatenate([np.array(m) - 1 for m in df.main]), minlength=N)
        ch = lambda c_: ((c_ - n * K / N) ** 2 / (n * K / N)).sum()
        sims = [ch(np.bincount(np.argsort(rng.random((n, N)), axis=1)[:, :K].ravel(), minlength=N)) for _ in range(300)]
        add("Mỗi số ra đều nhau", np.full(N, 1 / N), lambda sub: [np.array(m) - 1 for m in sub.main], "num", lambda j: f"số {j + 1:02d}",
            p=(1 + sum(x >= ch(c) for x in sims)) / 301)
        nodd = (N + 1) // 2
        add("Số chẵn/lẻ trong bộ đúng như lý thuyết", np.array([stats.hypergeom.pmf(i, N, nodd, K) for i in range(K + 1)]),
            lambda sub: [np.array([sum(x % 2 for x in m)]) for m in sub.main], "parity", lambda j: f"{j} số lẻ")
        sums = np.array([sum(m) for m in df.main])
        info("Phân phối tổng đúng như lý thuyết", stats.ks_2samp(sums, np.concatenate(
            [np.argsort(rng.random((n, N)), axis=1)[:, :K].sum(1) + K for _ in range(20)])).pvalue)
        ov = np.array([len(set(df.main.iloc[i]) & set(df.main.iloc[i - 1])) for i in range(1, n)])
        info("Số trùng với kỳ liền trước đúng như kỳ vọng", stats.ttest_1samp(ov, K * K / N).pvalue)
        if g["power"]:
            add("Số đặc biệt ra đều nhau", np.full(g["power"], 1 / g["power"]), lambda sub: [np.array([p - 1]) for p in sub.power],
                "power", lambda j: f"số {j + 1:02d}")
    order = np.argsort([t["p"] for t in T])
    holm = np.zeros(len(T))
    for rank_, i in enumerate(order):
        holm[i] = min(1.0, (len(T) - rank_) * T[i]["p"])
    holm = np.maximum.accumulate(holm[order])[np.argsort(order)]
    rows, wts = [], {"num": None, "parity": None, "power": None}
    for t, hp in zip(T, holm):
        t["holm"] = hp
        if t["kind"] == "info":
            rows.append([t["name"], "-", f"{t['p']:.4f}", f"{hp:.3f}", "-", "không (chỉ để kiểm tra)"])
            continue
        e, k_ = t["e"], len(t["e"])
        phat = (t["cnt"] + SHRINK * e) / (t["cnt"].sum() + SHRINK)
        cv = []
        for a, b in ((A, B), (B, A)):
            ca = np.bincount(np.concatenate(t["idx"](a)), minlength=k_)
            ph = (ca + SHRINK * e) / (ca.sum() + SHRINK)
            cv.append(np.mean([np.log(ph[i] / e[i]).sum() for i in t["idx"](b)]))
        stable = all(x > 0 for x in cv)
        j = int(np.argmax(np.abs(t["cnt"] / t["cnt"].sum() - e)))
        w, desc = np.ones(k_), ""
        if hp < ALPHA and stable:          # chi so nao tung muc (chu so / so / so le) lech co y nghia moi bi doi trong so
            pc = np.array([stats.binomtest(int(t["cnt"][i]), int(t["cnt"].sum()), e[i]).pvalue for i in range(k_)])
            hc = np.minimum(1.0, np.maximum.accumulate(np.sort(pc) * (k_ - np.arange(k_)))[np.argsort(np.argsort(pc))])
            w = np.where(hc < ALPHA, phat / e, 1.0)
            desc = ", ".join(f"{t['lab'](i)} ×{w[i]:.2f}" for i in np.argsort(-np.abs(np.log(w)))[:6] if w[i] != 1.0)
        applied = bool(desc)
        rows.append([t["name"], f"{t['lab'](j)} ra {t['cnt'][j] / t['cnt'].sum():.2%} (kỳ vọng {e[j]:.2%})", f"{t['p']:.4f}", f"{hp:.4f}",
                     "Có" if stable else "Không", f"CÓ ({desc})" if applied else "không"])
        if applied:
            if t["kind"] == "digit":
                v = np.arange(1000)
                wts["num"] = (1 if wts["num"] is None else wts["num"]) * w[(v // 10 ** (2 - t["pos"])) % 10]
            else:
                wts[t["kind"]] = w
    return pd.DataFrame(rows, columns=["Phép thử", "Lệch nhiều nhất", "p", "p hiệu chỉnh (Holm)", "Đứng vững qua 2 nửa dữ liệu", "Dùng để chọn vé?"]), wts


def fmt_ticket(t, g, power=None):
    s = " ".join(f"{x:0{3 if g['kind'] == 'pair' else 2}d}" for x in t)
    return f"{s} + {power:02d}" if power else s


# ---------------------------------------------------------------------------
# 5. KIEM DINH: backtest + bo loc tren ky that
# ---------------------------------------------------------------------------
def backtest(occ, k):
    """Walk-forward: moi ky chi dung du lieu truoc do, chon top-k so (tan suat + gap), dem so trung that."""
    n, c, last, hits = len(occ), np.vstack([np.zeros((1, occ.shape[1])), occ.cumsum(0)]), np.full(occ.shape[1], -1), []
    n_test = n - 30
    for t in range(n):
        if t >= n - n_test:
            s = 0.5 * c[t] / t + 0.3 * (c[t] - c[max(0, t - 30)]) / min(30, t) + 0.2 * (t - last) / t
            hits.append(occ[t, np.argsort(-s)[:k]].sum())
        last[occ[t] == 1] = t
    hits, p0 = np.array(hits), float(occ.mean())
    rng = np.random.default_rng(42)
    ci = np.percentile([rng.choice(hits, len(hits)).mean() for _ in range(1000)], [2.5, 97.5])
    p = binomtest(int(hits.sum()), len(hits) * k, p0, alternative="greater").pvalue
    return dict(n_test=len(hits), mean=hits.mean(), random=k * p0, lo=ci[0], hi=ci[1], p=p, k=k)


def validate_filter(df, g, frac):
    """Ap CHINH bo loc len bo so/cap Giai DB cua cac ky that: bao nhieu % bi loai, vi ly do gi."""
    r = reasons(np.array(df["main"].tolist()), g)
    ok = ~np.any(list(r.values()), axis=0)
    n = len(df)
    why = [", ".join(k for k, v in r.items() if v[i]) for i in range(n)]
    return dict(ok=ok, why_each=why, n=n, pass_rate=ok.mean(), expected=frac, p=binomtest(int(ok.sum()), n, frac).pvalue,
                latest_ok=bool(ok[-1]), latest_why=[k for k, v in r.items() if v[-1]],
                by_reason={k: v.mean() for k, v in r.items() if v.any()})


# ---------------------------------------------------------------------------
# 6. LICH SU VE + DOI CHIEU KET QUA THAT
# ---------------------------------------------------------------------------
HIST_COLS = ["Chạy lúc (giờ VN)", "Kỳ mục tiêu", "Hạng", "Vé", "Điểm", "Kết quả", "Kỳ thật lọt bộ lọc?"]


def settle(hist, df, g, passmap):
    """Dien 'Kết quả' va 'Kỳ thật lọt bộ lọc?' cho cac ve ma ky muc tieu da co ket qua that."""
    by_id = {int(r.id): r for r in df.itertuples()}
    for i, row in hist.iterrows():
        r = by_id.get(int(row["Kỳ mục tiêu"]))
        if r is None:
            continue
        hist.at[i, "Kỳ thật lọt bộ lọc?"] = "Có" if passmap[int(r.id)] else "Không"
        if row["Kết quả"] not in ("", "nan", "None"):
            continue
        nums = [int(x) for x in re.findall(r"\d+", row["Vé"])]
        power = nums.pop() if g["power"] else None
        if g["kind"] == "pair":
            hits = len(set(nums) & set(r.nums))
            hist.at[i, "Kết quả"] = f"Trúng {hits}/2 bộ số" + (" - ĐÚNG CẶP GIẢI ĐẶC BIỆT" if set(nums) == set(r.main) else "")
        else:
            hist.at[i, "Kết quả"] = f"Trúng {len(set(nums) & set(r.main))}/{g['k']} số" + (
                f", {'đúng' if power == r.power else 'sai'} số đặc biệt" if g["power"] else "")
    return hist


# ---------------------------------------------------------------------------
# 7. GHI BAO CAO XLSX
# ---------------------------------------------------------------------------
def _fmt_dt(d):
    return f"{THU[d.weekday()]} {d:%d/%m/%Y %H:%M}"


def next_draw(g, after):
    for off in range(8):
        day = (after + timedelta(days=off)).date()
        if day.weekday() in g["days"]:
            for t in g["times"]:
                d = datetime.combine(day, datetime.strptime(t, "%H:%M").time(), VN)
                if d > after:
                    return d


def write_report(key, tabs):
    path = REPORT / f"bao_cao_{key}.xlsx"
    REPORT.mkdir(exist_ok=True)
    try:
        writer = pd.ExcelWriter(path, engine="openpyxl")
    except PermissionError:
        writer = None
    try:
        if writer is None:
            raise PermissionError
        with writer:
            for name, frame in tabs.items():
                frame.to_excel(writer, sheet_name=name, index=False)
                ws = writer.sheets[name]
                for col in ws.columns:
                    ws.column_dimensions[col[0].column_letter].width = min(70, max(10, max(len(str(c.value or "")) for c in col) + 2))
    except PermissionError:
        path = path.with_name(path.stem + "_moi.xlsx")
        with pd.ExcelWriter(path, engine="openpyxl") as w:
            for name, frame in tabs.items():
                frame.to_excel(w, sheet_name=name, index=False)
        print(f"  ! File báo cáo đang mở trong Excel, đã ghi sang {path.name}")
    return path


def read_history(key):
    p = REPORT / f"bao_cao_{key}.xlsx"
    for cand in (p, p.with_name(p.stem + "_moi.xlsx")):
        try:
            h = pd.read_excel(cand, sheet_name="Lịch sử vé", dtype=str).fillna("")
            return h.reindex(columns=HIST_COLS, fill_value="")
        except Exception:
            continue
    return pd.DataFrame(columns=HIST_COLS)


# ---------------------------------------------------------------------------
# 7b. PHEU LOC: chua ra -> pattern -> tong -> khoang ti le cao -> vong loai theo xac suat -> 2 bo cuoi
# ---------------------------------------------------------------------------
PHAM_VI, CON_LAI = 0.8, 200      # moi dac trung giu khoang gia tri phu >= 80% ky that; so bo ung vien truoc khi chon bo cuoi


def best_window(vals, cover):
    """Khoang gia tri nguyen LIEN TUC ngan nhat phu >= cover so quan sat ('khoang ti le cao')."""
    cnt = np.bincount(np.asarray(vals).astype(int))
    cs, need, best = np.concatenate([[0], np.cumsum(cnt)]), cover * cnt.sum(), None
    for lo in range(len(cnt)):
        hi = int(np.searchsorted(cs, cs[lo] + need, side="left")) - 1
        if hi < len(cnt) and cs[hi + 1] - cs[lo] >= need and (best is None or hi - lo < best[1] - best[0]):
            best = (lo, hi)
    return best


def feature_mask(x, df, g, cover=PHAM_VI):
    """Tang 'khoang ti le cao': voi tung dac trung chi giu cac to hop co gia tri nam trong khoang phu >= cover so ky that.
    x: mang to hop (pool hoac cac ky that). Tra ve (mask, [(ten dac trung, khoang)])."""
    x, ok, notes = x.astype(np.int64), None, []
    if g["kind"] == "set":
        h = np.array(df["main"].tolist())
        N = g["n"]
        feats = [("số lẻ", lambda a: (a % 2).sum(1)), (f"số nhỏ (≤{N // 2})", lambda a: (a <= N // 2).sum(1)),
                 ("khoảng trải (max−min)", lambda a: a[:, -1] - a[:, 0])]
        for name, f in feats:
            lo, hi = best_window(f(h), cover)
            m = (f(x) >= lo) & (f(x) <= hi)
            ok = m if ok is None else ok & m
            notes.append((name, f"{lo}–{hi}", ok.copy()))
    else:
        ds = lambda v: v // 100 + v // 10 % 10 + v % 10
        h = np.array(df["main"].tolist())
        lo, hi = best_window(ds(np.array([v for m in df.nums for v in m])), cover)
        m = (ds(x[:, 0]) >= lo) & (ds(x[:, 0]) <= hi) & (ds(x[:, 1]) >= lo) & (ds(x[:, 1]) <= hi)
        ok = m
        notes.append(("tổng chữ số của mỗi số (cả hai số)", f"{lo}–{hi}", ok.copy()))
        lo, hi = best_window(np.abs(h[:, 0] - h[:, 1]), cover)
        ok = ok & (np.abs(x[:, 0] - x[:, 1]) >= lo) & (np.abs(x[:, 0] - x[:, 1]) <= hi)
        notes.append(("khoảng cách |A−B| giữa hai số", f"{lo}–{hi}", ok.copy()))
    return ok, notes


def ticket_prob(t, g, wts, mode):
    """Xac suat UOC LUONG de ve nay trung to hop giai lon nhat (chi khi co trong so tu kiem dinh; khong thi deu). Tra ve (p, ti le so voi TB)."""
    if mode not in ("co_so", "random"):
        return None
    total = len(all_combos(g))
    if g["kind"] == "pair":
        q = np.full(1000, 1e-3) if wts["num"] is None else wts["num"] / wts["num"].sum()
        pr = 2 * q[t[0]] * q[t[1]]
        return pr, pr / 2e-6
    if wts["num"] is None and wts["parity"] is None:
        return 1 / total, 1.0
    c = all_combos(g).astype(np.int64)
    lw = lambda a: (np.log(wts["num"][a - 1]).sum(1) if wts["num"] is not None else 0) + (
        np.log(wts["parity"][(a % 2).sum(1)]) if wts["parity"] is not None else 0)
    z = float(np.exp(lw(c)).sum())
    pr = float(np.exp(lw(np.array([t], dtype=np.int64)))[0]) / z
    return pr, pr * total


# ---------------------------------------------------------------------------
# 8. CHAY 1 LOAI: cap nhat -> thong ke -> loc -> ve -> bao cao
# ---------------------------------------------------------------------------
def run_game(key, n_tickets=None, crawl=True, only_if_new=False, over=None):
    g = {**GAMES[key], "mode": "co_so", **(over or {})}
    mode = g["mode"]
    before = max((int(i) for i in read_jsonl(key)), default=0)
    new = 0
    if crawl:
        try:
            new = crawl_update(key)
        except Exception as e:
            print(f"  ! {g['name']}: không cập nhật được dữ liệu ({type(e).__name__}: {e})")
    df = load(key)
    if only_if_new and (df.empty or int(df.id.iloc[-1]) <= before):
        if key not in NET_ERR:
            print(f"[{key}] {g['name']}: chưa có kỳ mới" + ("" if df.empty else f" (mới nhất #{int(df.id.iloc[-1]):05d}, {df.date.iloc[-1]:%d/%m/%Y})"))
        return False
    now, last = datetime.now(VN), df.iloc[-1]
    target = int(last.id) + 1
    th, okd = draw_info(df, g)
    ho, how_sum = None, ""
    if g["sum"] is None and not g["auto"]:
        if g["basis"] == "pool":
            c_, tot_, pre_ = pattern_base(g)
            r_ = tot_[pre_ & ~np.isin(keys(c_, g), keys(np.array(df["main"].tolist()), g))]
            src = f"{len(r_):,} bộ chưa từng ra (đã qua pattern)"
        else:
            r_ = th[-g["recent"]:]
            src = f"{len(r_)} kỳ gần nhất"
        g["sum"] = [(int(round(r_.mean() - g["band"] * r_.std())), int(round(r_.mean() + g["band"] * r_.std())))]
        how_sum = f"trung bình ± {g['band']}×độ lệch chuẩn của {src} (TB {r_.mean():.1f}, SD {r_.std():.1f})"
    elif g["sum"] is None:
        dm = df["main"].tolist()
        g["sum"], ho = (auto_sums(th, okd, g, g["auto"], g["fit"], g["center"], dm), holdout(th, okd, g, g["auto"], g["fit"], g["center"], dm))
    occ = occurrence_matrix(df, g)
    score, comps = score_numbers(occ) if mode == "diem" else (None, [])
    drawn = df["main"].tolist()
    pool, frac, total, removed = build_pool(g, drawn)
    val = validate_filter(df, g, frac)
    cc, ctot, cpre = pattern_base(g)
    dk = np.unique(keys(np.array(drawn), g))
    n_all, n_new = len(cc), len(cc) - len(dk)
    n_pat = int((cpre & ~np.isin(keys(cc, g), dk)).sum())
    fm, fnotes = feature_mask(pool, df, g)
    n_sum = len(pool)
    pool = pool[fm]
    fd, _ = feature_mask(np.array(drawn), df, g)
    fun_draw = float((fd & val["ok"]).mean())
    bt = backtest(occ, g["k"] if g["kind"] == "set" else 2) if mode == "diem" else None
    rng = np.random.default_rng()
    btab, wts = bias_tests(df, g)
    pi = pool.astype(np.int64) - g["lo"]
    temp, rank = 1.0, None
    if mode == "diem":
        w, temp, rank = score[pi].sum(1), g["temp"], score
    elif mode == "phobien":
        w, temp = (1 / popularity(g))[pi].sum(1), 0.5
    elif mode == "co_so" and (wts["num"] is not None or wts["parity"] is not None):
        logw = np.zeros(len(pool))
        if wts["num"] is not None:
            logw += np.log(wts["num"][pi]).sum(1)
            rank = wts["num"]
        if wts["parity"] is not None:
            logw += np.log(wts["parity"][(pool % 2).sum(1)])
        w, temp = np.exp(logw), COSO_TEMP
    else:
        w = np.ones(len(pool))
    n_final, cand, rounds = n_tickets or g["tickets"], np.arange(len(pool)), 0
    tie = rng.random(len(pool))
    top = lambda ix, k: ix[np.lexsort((tie[ix], -w[ix]))[:k]]       # w giam dan, hoa -> ngau nhien
    while len(cand) > CON_LAI:
        cand, rounds = top(cand, max(CON_LAI, len(cand) // 2)), rounds + 1
    tix = pick_tickets(pool[cand], w[cand], n_final, g, rng, temp, rank)
    if len(tix) < n_final:           # it bo khong trung so -> mo rong danh sach ung vien
        cand = top(np.arange(len(pool)), 5000)
        tix = pick_tickets(pool[cand], w[cand], n_final, g, rng, temp, rank)
    probs = [ticket_prob(t, g, wts, mode) for t, _ in tix]
    pw_ = None if wts["power"] is None or mode != "co_so" else wts["power"] ** (1 / COSO_TEMP)
    lines = [fmt_ticket(t, g, (int(rng.choice(np.arange(1, g["power"] + 1), p=pw_ / pw_.sum())) if pw_ is not None
                               else int(rng.integers(1, g["power"] + 1))) if g["power"] else None) for t, _ in tix]

    # lich su ve: them ve moi, doi chieu ve cu voi ket qua that
    hist = pd.concat([read_history(key), pd.DataFrame(
        [[f"{now:%Y-%m-%d %H:%M}", str(target), str(i), s, f"{w:.3f}" if mode == "diem" else "-", "", ""] for i, (s, (_, w)) in enumerate(zip(lines, tix), 1)],
        columns=HIST_COLS)], ignore_index=True)
    hist = settle(hist, df, g, dict(zip(df.id, val["ok"])))
    prev = hist[(hist["Kỳ mục tiêu"] == str(int(last.id))) & (hist["Kết quả"] != "")]

    # thong ke tung so
    n_, idx = len(df), np.arange(g["N"])
    gap = np.where(occ.any(0), np.argmax(occ[::-1] > 0, axis=0), n_)      # so ky ke tu lan ra gan nhat (0 = vua ra ky moi nhat)
    occ64 = occ.astype(np.float64)
    nfmt = (lambda v: f"{v:03d}") if g["kind"] == "pair" else (lambda v: f"{v:02d}")
    stats = pd.DataFrame({"Số": [nfmt(int(v) + g["lo"]) for v in idx], "Số lần ra": occ.sum(0).astype(int),
                          "Tỉ lệ ra (%)": (occ64.mean(0) * 100).round(2), "50 kỳ gần nhất": occ[-50:].sum(0).astype(int),
                          "10 kỳ gần nhất": occ[-10:].sum(0).astype(int), "Số kỳ chưa ra": gap})
    if mode == "diem":
        stats["Điểm mô hình (0-1)"] = score.round(3)
    if g["power"]:
        pc = df["power"].value_counts().reindex(range(1, g["power"] + 1), fill_value=0)
        pw = pd.DataFrame({"Số đặc biệt": [f"{v:02d}" for v in pc.index], "Số lần ra": pc.values,
                           "Tỉ lệ ra (%)": (pc.values / n_ * 100).round(2)})

    sums = [sum(map(int, "".join(f"{x:03d}" for x in m))) if g["kind"] == "pair" else sum(m) for m in df["main"]]
    zone = f"{'NGOÀI ' if g['outside'] else ''}{fmt_iv(g['sum'])}" + (f"  (tự chọn {'theo lịch sử, rời rạc' if g['fit'] else 'quanh trung vị tổng của ' + ('các tổ hợp chưa ra' if g['center'] == 'pool' else 'các kỳ đã quay')}, vùng lọc tối đa {g['auto']}% tổng số tổ hợp)" if ho else "") + (f"  ({how_sum})" if how_sum else "")
    ov = [("TỔNG QUAN", ""), ("Loại", g["name"]), ("Dữ liệu", f"{n_} kỳ, từ {df.date.min():%d/%m/%Y} đến {last.date:%d/%m/%Y}"),
          ("Kỳ mới nhất", f"#{int(last.id):05d} ({last.date:%d/%m/%Y}): " + fmt_ticket(last.main, g, last.power if g["power"] else None)
           if g["kind"] == "set" else f"#{int(last.id):05d} ({last.date:%d/%m/%Y}): giải ĐB " + " ".join(f"{x:03d}" for x in last.main)),
          ("Cập nhật lúc", f"{now:%d/%m/%Y %H:%M} (+{new} kỳ mới)" if crawl else f"{now:%d/%m/%Y %H:%M} (không cào mạng)"), ("", ""),
          ("DỰ ĐOÁN", f"cho kỳ #{target:05d} - {_fmt_dt(next_draw(g, now))}")]
    ov += [(f"Vé {i}", s) for i, s in enumerate(lines, 1)]
    used_tests = btab[btab.iloc[:, -1].str.startswith("CÓ")]["Phép thử"].tolist()
    how = {"co_so": ("dựa trên kiểm định thống kê: ưu tiên các bộ có xác suất ước lượng cao theo " + "; ".join(used_tests) + " (các phép thử khác không lệch có ý nghĩa nên bỏ qua)")
           if used_tests else "KHÔNG có phép thử nào cho thấy lệch khỏi ngẫu nhiên và đứng vững qua 2 nửa dữ liệu → không có cơ sở ưu tiên số nào, chọn ngẫu nhiên đều; các vé không trùng số nào với nhau",
           "random": "ngẫu nhiên đều trong vùng lọc (không dùng mô hình), các vé không trùng số nào với nhau",
           "phobien": "ngẫu nhiên nhưng ưu tiên số ít người chọn (tránh ngày sinh/số may mắn; chỉ là giả định), các vé không trùng số nào với nhau",
           "diem": "lấy mẫu ngẫu nhiên có trọng số theo điểm mô hình, các vé không trùng số nào với nhau"}[mode]
    ov += [(f"  Xác suất ước lượng vé {i}", f"1/{1 / pr[0]:,.0f} ({pr[1]:.2f} lần mức trung bình; chỉ tính giải lớn nhất, số đặc biệt không tính)")
           for i, pr in enumerate(probs, 1) if pr]
    ov += [("", ""), ("Cách chọn vé", f"{how}; vùng lọc {len(pool):,} tổ hợp"),
           ("Vé kỳ trước", "; ".join(f"{r['Vé']} → {r['Kết quả']}" for _, r in prev.iterrows()) or "(chưa có)")]
    if bt:
        ov += [("", ""), ("ĐÁNH GIÁ MÔ HÌNH", ""),
               ("Backtest", f"{bt['n_test']} kỳ: trúng TB {bt['mean']:.4f}/kỳ (khoảng tin cậy 95%: {bt['lo']:.4f}–{bt['hi']:.4f}) "
                            f"so với ngẫu nhiên {bt['random']:.4f}; p = {bt['p']:.3f}"),
               ("Kết luận", "Không có bằng chứng mô hình tốt hơn ngẫu nhiên - đúng với bản chất xổ số. Vé chỉ là danh sách đã thu hẹp và random hoá."
                + (" (kết quả thấp hơn ngẫu nhiên vì cách chọn này lặp lại gần như cùng một vài số qua nhiều kỳ, không phải quy luật)" if bt["hi"] < bt["random"] else "")
                if bt["p"] >= 0.05 else "p < 0.05 nhưng đã thử nhiều cách; cần kiểm chứng thêm trên kỳ mới trước khi tin."),
               ("Thành phần điểm", ", ".join(comps))]
    flt = [("BỘ LỌC", ""), ("Khoảng tổng đang dùng", zone), ("Số tổ hợp", f"{total:,} → còn {len(pool):,} sau lọc ({len(pool) / total:.1%})"),
           ("Số khoảng tổng", f"{len(g['sum'])} khoảng, {sum(b - a + 1 for a, b in g['sum'])} giá trị tổng"),
           ("Đã trừ các bộ đã ra", f"{removed:,} bộ đã từng ra mà nằm trong vùng lọc, đã trừ khỏi vùng lọc"),
           ("Kỳ thật lọt bộ lọc", f"{val['pass_rate']:.1%} (kỳ vọng {val['expected']:.1%}, p = {val['p']:.3f}) → "
                                  f"{'khớp, bộ lọc không loại kỳ thật nhiều hơn ngẫu nhiên' if val['p'] >= 0.05 else ('cao hơn kỳ vọng: khoảng tổng được chọn quanh chính lịch sử này nên chưa phải bằng chứng' if val['pass_rate'] > val['expected'] else 'THẤP hơn kỳ vọng, cần xem lại bộ lọc')}"),
           ("10 kỳ gần nhất", f"{int(val['ok'][-10:].sum())}/10 kỳ lọt bộ lọc (kỳ vọng ~{10 * val['pass_rate']:.1f}/10; xem chi tiết ở sheet 'Kết quả các kỳ')"),
           ("Kỳ mới nhất", "LỌT bộ lọc → đã trừ khỏi vùng lọc, vé kỳ tới sẽ không chọn lại bộ này" if val["latest_ok"]
                           else "NGOÀI bộ lọc (" + ", ".join(val["latest_why"]) + ") → không nằm trong vùng lọc nên không cần trừ"), ("", ""),
           *([("Kiểm tra ngoài mẫu", f"chọn khoảng trên 70% kỳ cũ, thử trên {ho[3]} kỳ mới nhất: lọt {ho[1]:.1%} (ngẫu nhiên kỳ vọng {ho[2]:.1%}; "
                                    f"trên dữ liệu cũ lọt {ho[0]:.1%}) → " + (
                                        "không có bằng chứng hơn ngẫu nhiên: chọn khoảng tối ưu theo lịch sử không giúp đoán kỳ sau"
                                        if binomtest(ho[4], ho[3], ho[2], alternative="greater").pvalue >= 0.05 else "cao hơn ngẫu nhiên, cần kiểm chứng thêm"))] if ho else []),
           ("", ""), ("Lý do loại (% kỳ thật)", "")] + [(k, f"{v:.1%}") for k, v in sorted(val["by_reason"].items(), key=lambda kv: -kv[1])]
    res = pd.DataFrame({"Kỳ": [f"#{i:05d}" for i in df.id], "Ngày": df.date.dt.strftime("%d/%m/%Y"),
                        ("Giải Đặc biệt" if g["kind"] == "pair" else "Kết quả"): [fmt_ticket(m, g, p if g["power"] else None) for m, p in zip(df.main, df.power)],
                        "Tổng": sums, "Lọt bộ lọc?": np.where(val["ok"], "Có", "Không"), "Lý do bị loại": val["why_each"]}
                       ).iloc[::-1]
    prev_n, rows_f = n_all, []
    def step(name, n, note=""):
        nonlocal prev_n
        rows_f.append([name, f"{n:,}", f"{n / prev_n:.1%}", f"{n / n_all:.2%}", note])
        prev_n = n
    rows_f.append(["1. Tất cả tổ hợp", f"{n_all:,}", "", "100%", ""])
    step("2. Chưa từng ra", n_new, "trừ các bộ đã là kết quả của một kỳ (cặp giải Đặc biệt với Max 3D)")
    step("3. Qua bộ lọc pattern", n_pat, "xem sheet Bộ lọc (các tiêu chí pattern)")
    step(f"4. Khoảng tổng {fmt_iv(g['sum'])}", n_sum, "khoảng tổng tự chọn / đặt tay")
    for i, (nm, win, mk) in enumerate(fnotes):
        step(f"5.{i + 1} Khoảng tỉ lệ cao: {nm} trong {win}", int(mk.sum()),
             f"giữ các giá trị phủ ≥{PHAM_VI:.0%} số kỳ thật")
    step(f"6. Chấm xác suất ước lượng, {rounds} vòng loại (mỗi vòng giữ 50% bộ cao nhất)", len(cand),
         "xác suất lấy từ kiểm định (mục Kiểm định); nếu không có lệch có ý nghĩa thì các bộ bằng nhau và vòng loại là ngẫu nhiên")
    step(f"7. {len(tix)} bộ cuối (không trùng số nào với nhau)", len(tix), "")
    rows_f.append(["", "", "", "", ""])
    rows_f.append(["Kỳ thật lọt tầng 3-5", f"{fun_draw:.1%}", "", "", f"so với {len(pool) / n_all:.1%} tổ hợp còn lại sau tầng 5 (≈ bằng nhau = phễu không bắt kỳ thật tốt hơn ngẫu nhiên)"])
    funnel = pd.DataFrame(rows_f, columns=["Tầng", "Còn lại", "% so với tầng trước", "% so với tổng", "Ghi chú"])
    tabs = {"Tổng quan": pd.DataFrame(ov, columns=["Mục", "Nội dung"]), "Phễu lọc": funnel, "Thống kê": stats}
    if g["power"]:
        tabs["Số đặc biệt"] = pw
    tabs |= {"Bộ lọc": pd.DataFrame(flt, columns=["Mục", "Giá trị"]), "Kiểm định": btab, "Kết quả các kỳ": res, "Lịch sử vé": hist}
    path = write_report(key, tabs)
    print(f"[{key}] {g['name']}: kỳ #{int(last.id):05d} → vé cho kỳ #{target:05d}: " + " | ".join(lines) + f"  ({path.name})")
    return True


# ---------------------------------------------------------------------------
# 9. CHAY NEN THEO LICH QUAY TUNG LOAI
# ---------------------------------------------------------------------------
def auto():
    delay = timedelta(minutes=DELAY_PHUT)
    for k in GAMES:
        run_game(k)
    now = datetime.now(VN)
    nxt = {k: next_draw(g, now - delay) for k, g in GAMES.items()}      # ky quay tiep theo can xu ly cua tung loai
    while True:
        key = min(nxt, key=lambda k: nxt[k])
        wait = (nxt[key] + delay - datetime.now(VN)).total_seconds()
        print(f"Chờ đến {_fmt_dt(nxt[key] + delay)} để cập nhật {GAMES[key]['name']}...")
        time.sleep(max(0, wait))
        for _ in range(RETRY_LAN):
            if run_game(key, only_if_new=True):
                break
            time.sleep(RETRY_PHUT * 60)
        else:
            print(f"  ! {GAMES[key]['name']}: chưa có kết quả mới sau {RETRY_LAN} lần thử")
        nxt[key] = next_draw(GAMES[key], nxt[key])


def main():
    ap = argparse.ArgumentParser(description="Xổ số ranker: báo cáo + thống kê + dự đoán cho 4 loại Vietlott")
    ap.add_argument("games", nargs="*", help=f"{' | '.join(GAMES)} | due | auto (mặc định: tất cả)")
    ap.add_argument("-n", "--tickets", type=int, help="số vé mỗi lần chạy")
    ap.add_argument("--mode", choices=["co_so", "random", "phobien", "diem"], default="co_so", help="cách chọn vé (xem đầu file)")
    ap.add_argument("--no-crawl", action="store_true", help="không tải dữ liệu mới từ vietlott.vn")
    ap.add_argument("--sum", nargs="+", type=int, metavar="N", help="tự đặt 1 hoặc nhiều khoảng tổng: LO1 HI1 [LO2 HI2 ...] (chỉ khi chọn 1 loại)")
    ap.add_argument("--auto-sum", type=float, metavar="PCT", help="tự chọn các khoảng tổng tối ưu, vùng lọc tối đa PCT%% tổng số tổ hợp")
    ap.add_argument("--center", choices=["draws", "pool"], help="tâm khoảng tổng: draws = trung vị các kỳ đã quay (mặc định), pool = trung vị các tổ hợp chưa ra")
    ap.add_argument("--basis", choices=["pool", "draws"], help="cơ sở tính dải: pool = các bộ chưa từng ra (mặc định), draws = N kỳ gần nhất (--recent)")
    ap.add_argument("--recent", type=int, metavar="N", help="khoảng tổng = trung bình ± BAND×SD của tổng trong N kỳ gần nhất (mặc định 100)")
    ap.add_argument("--band", type=float, metavar="Z", help="hệ số độ lệch chuẩn cho --recent (mặc định 0.5)")
    ap.add_argument("--fit", action="store_true", help="kèm --auto-sum: chọn các tổng rời rạc theo lịch sử (dễ học vẹt, xem mục Kiểm tra ngoài mẫu)")
    ap.add_argument("--outside", action="store_true", help="chỉ giữ tổ hợp có tổng NGOÀI các khoảng của --sum")
    a = ap.parse_args()
    if a.games == ["auto"]:
        return auto()
    if a.games == ["due"]:
        for k in GAMES:
            run_game(k, only_if_new=True)
        if len(set(NET_ERR)) >= len(GAMES):
            sys.exit("Lỗi: không tải được dữ liệu của loại nào (vietlott.vn chặn kết nối hoặc lỗi mạng).")
        return
    keys_ = a.games or list(GAMES)
    bad = [k for k in keys_ if k not in GAMES]
    if bad or ((a.sum or a.outside) and len(keys_) != 1) or (a.sum and len(a.sum) % 2) or (a.outside and not a.sum):
        sys.exit("Lỗi: " + (f"loại không hợp lệ {bad}" if bad else "--sum cần số chẵn (LO HI ...), chỉ dùng khi chọn đúng 1 loại, --outside đi kèm --sum"))
    if a.sum:
        over = {"sum": list(zip(a.sum[0::2], a.sum[1::2])), "outside": a.outside}
    elif a.auto_sum or a.fit or a.center:
        over = {"sum": None, "fit": a.fit, "auto": a.auto_sum or 5, **({"center": a.center} if a.center else {})}
    elif a.recent or a.band or a.basis:
        over = {"sum": None, "auto": None, "basis": a.basis or ("draws" if a.recent else "pool"),
                **({"recent": a.recent} if a.recent else {}), **({"band": a.band} if a.band else {})}
    else:
        over = {}
    for k in keys_:
        run_game(k, a.tickets, crawl=not a.no_crawl, over={**over, "mode": a.mode})


if __name__ == "__main__":
    main()
