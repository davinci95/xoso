"""
XO SO RANKER - 1 file duy nhat cho 4 loai: Lotto 5/35, Mega 6/45, Max 3D, Max 3D Pro.

PHEU LOC (sheet "Phe loc" trong bao cao): tat ca to hop -> chua tung ra -> pattern -> khoang tong -> khoang ti le cao
(cac dac trung phu >= 95% ky that) -> cham xac suat uoc luong, loai dan moi vong 50% (chi khi co lech) -> ve cuoi (khong trung so).
Band cua tung loai duoc chinh de ca pheu giu ~50% to hop; thu hep them KHONG tang xac suat trung.

MOI LOAI -> 1 FILE BAO CAO (bao_cao/bao_cao_<loai>.xlsx) gom 3 sheet (Lai lo: 5/35 mac dinh 7 ve, cac loai khac 2 ve):
  Phe loc (cac tang loc + ve du doan) | Lich su ve (ve da chon + doi chieu ket qua that + nguyen nhan ky that khong lot bo loc) | Lai lo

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
  python xoso.py crawl [--push]  CHI cao du lieu moi (dien thoai/may o Viet Nam), --push: day data/ len GitHub
  python xoso.py sync            KHONG cao: phan tich + ve + bao cao tu data/ da co (dung cho GitHub Actions sau khi crawl --push)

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
import subprocess
import sys
import time
import uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    import numpy as np
    import pandas as pd
    from scipy import stats
    from scipy.stats import binomtest
except ImportError:          # che do `crawl` chi can requests + beautifulsoup4 (chay duoc tren dien thoai)
    np = pd = stats = binomtest = None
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
# prize(ve, so_dac_biet, ky_that) -> (hang giai cao nhat, tong tien). Gia tri cho 1 ve 10.000d, TRUOC thue TNCN.
# Doc dac / Jackpot la MUC TOI THIEU -> phan cao hon (hoac chia giai) dien o cot 'Dieu chinh thuong'.
TIERS_535 = ["Độc đắc (≥6 tỷ)", "Giải Nhất", "Giải Nhì", "Giải Ba", "Giải Tư", "Giải Năm", "Khuyến khích"]
TIERS_645 = ["Jackpot (≥12 tỷ)", "Giải Nhất", "Giải Nhì", "Giải Ba"]
TIERS_3D = ["Đặc biệt", "Giải Nhì", "Giải Ba", "Giải Tư", "Giải Năm", "Giải Sáu", "Giải Bảy"]                # Max 3D+
TIERS_3DPRO = ["Đặc biệt", "Phụ Đặc biệt", "Giải Nhất", "Giải Nhì", "Giải Ba", "Giải Tư", "Giải Năm", "Giải Sáu"]


def prize_535(t, power, r):
    h, p = len(set(t) & set(r.main)), int(power == r.power)
    win = {(5, 1): (0, 6_000_000_000), (5, 0): (1, 10_000_000), (4, 1): (2, 5_000_000), (4, 0): (3, 500_000),
           (3, 1): (4, 100_000), (3, 0): (5, 30_000)}.get((h, p)) or ((6, 10_000) if p and h <= 2 else None)
    return (TIERS_535[win[0]], win[1]) if win else ("-", 0)


def prize_645(t, power, r):
    win = {6: (0, 12_000_000_000), 5: (1, 10_000_000), 4: (2, 300_000), 3: (3, 30_000)}.get(len(set(t) & set(r.main)))
    return (TIERS_645[win[0]], win[1]) if win else ("-", 0)


def _prize_pair(t, nums, tiers, special, groups, any2, in_db, in_rest):
    """Trung nhieu hang thi cong don. nums: 20 bo theo thu tu quay (2 Dac biet, 4, 6, 8)."""
    s, db, rest = set(t), nums[:2], nums[2:]
    wins = [(name, amt) for name, amt, ok in special if ok(list(t), db)]
    wins += [(name, amt) for (name, amt), grp in zip(groups, (rest[:4], rest[4:10], rest[10:])) if s <= set(grp)]
    wins += [any2] if s <= set(nums) else []
    wins += [in_db] * sum(x in s for x in db) + [in_rest] * sum(x in s for x in rest)
    wins.sort(key=lambda w: tiers.index(w[0]))
    return (wins[0][0], sum(a for _, a in wins)) if wins else ("-", 0)


def prize_3d(t, power, r):
    return _prize_pair(t, r.nums, TIERS_3D, [("Đặc biệt", 1_000_000_000, lambda t, db: sorted(t) == sorted(db))],
                       [("Giải Nhì", 40_000_000), ("Giải Ba", 10_000_000), ("Giải Tư", 5_000_000)],
                       ("Giải Năm", 1_000_000), ("Giải Sáu", 150_000), ("Giải Bảy", 40_000))


def prize_3dpro(t, power, r):
    return _prize_pair(t, r.nums, TIERS_3DPRO, [("Đặc biệt", 2_000_000_000, lambda t, db: t == db),
                                                ("Phụ Đặc biệt", 400_000_000, lambda t, db: t == db[::-1])],
                       [("Giải Nhất", 30_000_000), ("Giải Nhì", 10_000_000), ("Giải Ba", 4_000_000)],
                       ("Giải Tư", 1_000_000), ("Giải Năm", 100_000), ("Giải Sáu", 40_000))


_AJAX = "https://vietlott.vn/ajaxpro/Vietlott.PlugIn.WebParts.{}CompareWebPart,Vietlott.PlugIn.WebParts.ashx"
GAMES = {
    "power535": dict(name="Lotto 5/35", kind="set", k=5, n=35, power=12, tickets=7, prize=prize_535, tiers=TIERS_535, days=range(7), times=["13:00", "21:00"],
                     sum=None, auto=None, recent=100, band=0.87, basis="pool", range_min=13, exclude=set(), max_run=3, ld=3, dec=4, temp=100,
                     url=_AJAX.format("Game535"), body={"Key": "d0ea794f", "ArrayNumbers": [[""] * 35 for _ in range(5)]}),
    "mega645": dict(name="Mega 6/45", kind="set", k=6, n=45, power=0, tickets=2, prize=prize_645, tiers=TIERS_645, days=[2, 4, 6], times=["18:00"],
                    sum=None, auto=None, recent=100, band=0.75, basis="pool", range_min=20, exclude=set(), max_run=5, ld=4, dec=5, temp=1.0,
                    url=_AJAX.format("Game645"), body={"Key": "8290fce2", "ArrayNumbers": [[""] * 18 for _ in range(6)]}),
    "max3d": dict(name="Max 3D", kind="pair", tickets=2, prize=prize_3d, tiers=TIERS_3D, days=[0, 2, 4], times=["18:00"], sum=None, auto=None, recent=100, band=0.66, basis="pool", temp=100,
                  url=_AJAX.format("GameMax3D"), body={"GameId": "5", "number01": "123", "number02": "321"}),
    "max3d_pro": dict(name="Max 3D Pro", kind="pair", tickets=2, prize=prize_3dpro, tiers=TIERS_3DPRO, days=[1, 3, 5], times=["18:00"], sum=None, auto=None, recent=100, band=0.66, basis="pool", temp=100,
                      url=_AJAX.format("GameMax3DPro"), body={"GameId": "7", "number01": "123", "number02": "321"}),
}
for _k, _g in GAMES.items():
    _g.setdefault("power", 0)
    _g.setdefault("price", 10_000)
    _g.setdefault("fit", False)
    _g.setdefault("center", "draws")
    _g.setdefault("horizon", 1)      # so ky ke tiep can chon ve moi lan chay (mac dinh chi ky gan nhat; dat 2 cho 5/35 de chon ca 13h va 21h)
    _g.update(key=_k, outside=False, m=_g.get("k", 2), base=(_g["n"] + 1) if _g["kind"] == "set" else 1000,
              lo=1 if _g["kind"] == "set" else 0, N=_g["n"] if _g["kind"] == "set" else 1000)


# ---------------------------------------------------------------------------
# 1. CAO DU LIEU (cap nhat tang dan: chi tai cac ky moi, gop vao data/<loai>.jsonl)
# ---------------------------------------------------------------------------
def _soup(html):
    from bs4 import BeautifulSoup
    try:
        return BeautifulSoup(html, "lxml")
    except Exception:        # may khong cai duoc lxml (vd Termux)
        return BeautifulSoup(html, "html.parser")


def _parse_numbers(html):
    out = []
    for tr in _soup(html).select("table tr"):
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
    out = []
    for tr in _soup(html).select("table tr"):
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


def crawl_cmd(keys_, push):
    """`xoso.py crawl [loai] [--push]`: chi cao du lieu moi (khong phan tich); --push: commit va day data/ len GitHub."""
    changed = False
    for k in keys_:
        n = crawl_update(k)
        rows = read_jsonl(k)
        print(f"[{k}] {GAMES[k]['name']}: +{n} kỳ mới" + (f" (mới nhất #{max(int(i) for i in rows):05d})" if rows else ""))
        changed = changed or n > 0
    if len(set(NET_ERR)) >= len(keys_):
        sys.exit("Lỗi: không tải được dữ liệu của loại nào (vietlott.vn chặn kết nối hoặc lỗi mạng).")
    if push and changed:
        git = lambda *c: subprocess.run(["git", *c], cwd=ROOT, capture_output=True, text=True)
        git("pull", "--rebase", "--autostash")
        git("add", "data")
        r = git("commit", "-m", "cập nhật dữ liệu kết quả")
        r = git("push") if r.returncode == 0 else r
        print("Đã đẩy dữ liệu lên GitHub." if r.returncode == 0 else f"Lỗi git: {(r.stderr or r.stdout).strip()[:300]}")
    elif push:
        print("Không có kỳ mới, không cần đẩy lên GitHub.")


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
        for i in range(1, g["k"]   try:
            d = tds[0].text.strip().split("/")
            nums = [int(s.text.strip()) for s in tds[2].find_all("span") if s.text.strip().isdigit()]
            if nums:
                out.append({"id": tds[1].text.strip().zfill(5), "date": f"{d[2]}-{d[1]}-{d[0]}", "result": nums})
        except Exception:
            continue
    return out


def _parse_digits(html):
    out = []
    for tr in _soup(html).select("table tr"):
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


def crawl_cmd(keys_, push):
    """`xoso.py crawl [loai] [--push]`: chi cao du lieu moi (khong phan tich); --push: commit va day data/ len GitHub."""
    changed = False
    for k in keys_:
        n = crawl_update(k)
        rows = read_jsonl(k)
        print(f"[{k}] {GAMES[k]['name']}: +{n} kỳ mới" + (f" (mới nhất #{max(int(i) for i in rows):05d})" if rows else ""))
        changed = changed or n > 0
    if len(set(NET_ERR)) >= len(keys_):
        sys.exit("Lỗi: không tải được dữ liệu của loại nào (vietlott.vn chặn kết nối hoặc lỗi mạng).")
    if push and changed:
        git = lambda *c: subprocess.run(["git", *c], cwd=ROOT, capture_output=True, text=True)
        git("pull", "--rebase", "--autostash")
        git("add", "data")
        r = git("commit", "-m", "cập nhật dữ liệu kết quả")
        r = git("push") if r.returncode == 0 else r
        print("Đã đẩy dữ liệu lên GitHub." if r.returncode == 0 else f"Lỗi git: {(r.stderr or r.stdout).strip()[:300]}")
    elif push:
        print("Không có kỳ mới, không cần đẩy lên GitHub.")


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
        for i in range(1, g["k"]iteId": "main.frontend.vi", "SiteLang": "vi"},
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


def crawl_cmd(keys_, push):
    """`xoso.py crawl [loai] [--push]`: chi cao du lieu moi (khong phan tich); --push: commit va day data/ len GitHub."""
    changed = False
    for k in keys_:
        n = crawl_update(k)
        rows = read_jsonl(k)
        print(f"[{k}] {GAMES[k]['name']}: +{n} kỳ mới" + (f" (mới nhất #{max(int(i) for i in rows):05d})" if rows else ""))
        changed = changed or n > 0
    if len(set(NET_ERR)) >= len(keys_):
        sys.exit("Lỗi: không tải được dữ liệu của loại nào (vietlott.vn chặn kết nối hoặc lỗi mạng).")
    if push and changed:
        git = lambda *c: subprocess.run(["git", *c], cwd=ROOT, capture_output=True, text=True)
        git("pull", "--rebase", "--autostash")
        git("add", "data")
        r = git("commit", "-m", "cập nhật dữ liệu kết quả")
        r = git("push") if r.returncode == 0 else r
        print("Đã đẩy dữ liệu lên GitHub." if r.returncode == 0 else f"Lỗi git: {(r.stderr or r.stdout).strip()[:300]}")
    elif push:
        print("Không có kỳ mới, không cần đẩy lên GitHub.")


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
    while len(tix) < n:      # khong du ve rieng biet hoan toan (vd 7 ve x 5 so = 35 so nhung so bi loai): ve con lai chon it trung so nhat
        ov = np.isin(pool[order], list(used)).sum(1)
        have = {tuple(sorted(t)) for t, _ in tix}
        for j in np.argsort(ov, kind="stable"):
            t = [int(x) for x in pool[order[j]]]
            if tuple(sorted(t)) not in have:
                tix.append((sorted(t, key=lambda v: -rank[v - g["lo"]]) if (g["kind"] == "pair" and rank is not None) else t, float(w[order[j]])))
                used.update(t)
                break
        else:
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
HIST_COLS = ["Chạy lúc (giờ VN)", "Kỳ mục tiêu", "Giờ quay", "Hạng", "Vé", "Điểm", "Kết quả kỳ", "Kết quả", "Kỳ thật lọt bộ lọc?", "Nguyên nhân không lọt bộ lọc"]


PROFIT_COLS = ["Mua?", "Giải trúng", "Tiền thưởng (đ)", "Điều chỉnh thưởng (đ)", "Lãi/lỗ vé (đ)"]
NUM_COLS = ["Tiền thưởng (đ)", "Điều chỉnh thưởng (đ)", "Lãi/lỗ vé (đ)"]


def hist_cols(g):
    return HIST_COLS + (PROFIT_COLS if g.get("prize") else [])


def _num(x):
    try:
        return float(str(x).replace(",", ""))
    except ValueError:
        return 0.0


def settle(hist, df, g, passmap, whymap, labels):
    """Dien 'Kết quả' va 'Kỳ thật lọt bộ lọc?' cho cac ve ma ky muc tieu da co ket qua that."""
    by_id = {int(r.id): r for r in df.itertuples()}
    for i, row in hist.iterrows():
        r = by_id.get(int(row["Kỳ mục tiêu"]))
        if r is None:
            continue
        if row["Giờ quay"] in ("", "nan", "None"):
            hist.at[i, "Giờ quay"] = labels.get(int(r.id), "")
        hist.at[i, "Kết quả kỳ"] = ("ĐB " if g["kind"] == "pair" else "") + fmt_ticket(r.main, g, r.power if g["power"] else None)
        hist.at[i, "Kỳ thật lọt bộ lọc?"] = "Có" if passmap[int(r.id)] else "Không"
        hist.at[i, "Nguyên nhân không lọt bộ lọc"] = "-" if passmap[int(r.id)] else whymap[int(r.id)]
        if row["Vé"] == "-":              # ky khong co ve: chi cap nhat ket qua + loc
            hist.at[i, "Kết quả"] = "-"
            continue
        nums = [int(x) for x in re.findall(r"\d+", row["Vé"])]
        power = nums.pop() if g["power"] else None
        if g["kind"] == "pair":
            hits = len(set(nums) & set(r.nums))
            text = f"Trúng {hits}/2 bộ số" + (" - ĐÚNG CẶP GIẢI ĐẶC BIỆT" if set(nums) == set(r.main) else "")
        else:
            hits = len(set(nums) & set(r.main))
            text = f"Trúng {hits}/{g['k']} số" + (f", {'đúng' if power == r.power else 'sai'} số đặc biệt" if g["power"] else "")
        if row["Kết quả"] in ("", "nan", "None"):
            hist.at[i, "Kết quả"] = text
        if g.get("prize"):                # lai/lo tung ve: thuong (tu dong + dieu chinh tay) - gia ve; ve danh dau Mua?=Khong thi bo qua
            tier, amt = g["prize"](hits, int(power == r.power))
            hist.at[i, "Giải trúng"], hist.at[i, "Tiền thưởng (đ)"] = tier, str(amt)
            hist.at[i, "Lãi/lỗ vé (đ)"] = str(0 if row["Mua?"] == "Không" else int(amt + _num(row["Điều chỉnh thưởng (đ)"]) - g["price"]))
    return hist


def pnl_tables(hist, g, dts):
    """Sheet 'Lai lo': tong ket toan bo + 30 ngay gan nhat + bang theo ngay (chi tinh ve da co ket qua va Mua? != Khong)."""
    t = hist[(hist["Vé"] != "-") & (hist["Mua?"] != "Không")].copy()
    t["id"] = t["Kỳ mục tiêu"].astype(int)
    done = t[t["Giải trúng"] != ""].copy()
    for c in NUM_COLS:
        done[c] = done[c].map(_num)
    done["ngay"] = done["id"].map(lambda i: dts[i].date())
    done["thuong"] = done["Tiền thưởng (đ)"] + done["Điều chỉnh thưởng (đ)"]
    cut = max(done["ngay"]) - timedelta(days=29) if len(done) else None

    def col(d):
        chi, th = len(d) * g["price"], d["thuong"].sum()
        win = d[d["Giải trúng"] != "-"]
        out = [len(d), chi, th, th - chi, f"{th / chi:.1%}" if chi else "-", len(win)]
        return out + [int((d["Giải trúng"] == nm).sum()) for nm in ("Độc đắc (≥6 tỷ)", "Giải Nhất", "Giải Nhì", "Giải Ba", "Giải Tư", "Giải Năm", "Khuyến khích")]
    labels = ["Số vé đã có kết quả", "Tổng chi (đ)", "Tổng thưởng (đ)", "LÃI / LỖ (đ)", "Thưởng / chi", "Số vé trúng thưởng",
              "  Độc đắc", "  Giải Nhất", "  Giải Nhì", "  Giải Ba", "  Giải Tư", "  Giải Năm", "  Khuyến khích"]
    a = col(done)
    b = col(done[done["ngay"] >= cut]) if len(done) else [0] * 13
    summ = pd.DataFrame({"Chỉ tiêu": labels + ["Vé chờ kết quả"], "Toàn bộ thử nghiệm": a + [len(t) - len(done)], "30 ngày gần nhất": b + [""]})
    if not len(done):
        return [summ]
    day = done.groupby("ngay").agg(so_ve=("id", "size"), thuong=("thuong", "sum")).reset_index()
    day["chi"] = day["so_ve"] * g["price"]
    day["lai"] = day["thuong"] - day["chi"]
    day["luy_ke"] = day["lai"].cumsum()
    day["ngay"] = day["ngay"].map(lambda d: f"{d:%d/%m/%Y}")
    day = day[["ngay", "so_ve", "chi", "thuong", "lai", "luy_ke"]]
    day.columns = ["Ngày", "Số vé", "Chi (đ)", "Thưởng (đ)", "Lãi/lỗ (đ)", "Lũy kế (đ)"]
    return [summ, day]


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


def next_draws(g, after, k):
    """k ky quay ke tiep (theo lich) sau thoi diem `after`."""
    out = []
    for _ in range(k):
        after = next_draw(g, after)
        out.append(after)
    return out


def draw_dts(df, g):
    """{id ky: thoi diem quay} - gan gio theo thu tu cac ky trong cung 1 ngay (5/35: ky dau 13:00, ky sau 21:00)."""
    out, cnt = {}, {}
    for r in df.itertuples():
        k = cnt.get(r.date, 0)
        cnt[r.date] = k + 1
        out[int(r.id)] = datetime.combine(r.date.date(), datetime.strptime(g["times"][min(k, len(g["times"]) - 1)], "%H:%M").time(), VN)
    return out


def _dump(writer, tabs):
    for name, frame in tabs.items():
        r0 = 0
        for fr in (frame if isinstance(frame, list) else [frame]):
            fr.to_excel(writer, sheet_name=name, index=False, startrow=r0)
            r0 += len(fr) + 3
        ws = writer.sheets[name]
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(70, max(10, max(len(str(c.value or "")) for c in col) + 2))
            for c in col:
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                    c.number_format = "#,##0"


def write_report(key, tabs):
    path = REPORT / f"bao_cao_{key}.xlsx"
    REPORT.mkdir(exist_ok=True)
    try:
        with pd.ExcelWriter(path, engine="openpyxl") as w:
            _dump(w, tabs)
    except PermissionError:
        path = path.with_name(path.stem + "_moi.xlsx")
        with pd.ExcelWriter(path, engine="openpyxl") as w:
            _dump(w, tabs)
        print(f"  ! File báo cáo đang mở trong Excel, đã ghi sang {path.name}")
    return path


def read_history(key, cols=None):
    cols = cols or HIST_COLS
    p = REPORT / f"bao_cao_{key}.xlsx"
    for cand in (p, p.with_name(p.stem + "_moi.xlsx")):
        try:
            h = pd.read_excel(cand, sheet_name="Lịch sử vé", dtype=str).fillna("")
            return h.reindex(columns=cols, fill_value="")
        except Exception:
            continue
    return pd.DataFrame(columns=cols)


# ---------------------------------------------------------------------------
# 7b. PHEU LOC: chua ra -> pattern -> tong -> khoang ti le cao -> vong loai theo xac suat -> 2 bo cuoi
# ---------------------------------------------------------------------------
PHAM_VI, CON_LAI = 0.9, 200      # moi dac trung giu khoang gia tri phu >= 90% ky that; so bo ung vien truoc khi chon bo cuoi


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
        feats = [("số lẻ", lambda a: (a % 2).sum(1)), ("khoảng trải (max−min)", lambda a: a[:, -1] - a[:, 0])]   # bo "so nho": chi loai <1%
        for name, f in feats:
            lo, hi = best_window(f(h), cover)
            m = (f(x) >= lo) & (f(x) <= hi)
            ok = m if ok is None else ok & m
            notes.append((name, f"{lo}–{hi}", ok.copy(), m))
    else:
        ds = lambda v: v // 100 + v // 10 % 10 + v % 10
        h = np.array(df["main"].tolist())
        lo, hi = best_window(ds(np.array([v for m in df.nums for v in m])), cover)
        m = (ds(x[:, 0]) >= lo) & (ds(x[:, 0]) <= hi) & (ds(x[:, 1]) >= lo) & (ds(x[:, 1]) <= hi)
        ok = m
        notes.append(("tổng chữ số của mỗi số (cả hai số)", f"{lo}–{hi}", ok.copy(), m))
        lo, hi = best_window(np.abs(h[:, 0] - h[:, 1]), cover)
        m2 = (np.abs(x[:, 0] - x[:, 1]) >= lo) & (np.abs(x[:, 0] - x[:, 1]) <= hi)
        ok = ok & m2
        notes.append(("khoảng cách |A−B| giữa hai số", f"{lo}–{hi}", ok.copy(), m2))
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
def run_game(key, n_tickets=None, crawl=True, only_if_new=False, over=None, sync=False):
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
    if sync and not df.empty and str(int(df.id.iloc[-1]) + 1) in set(read_history(key, hist_cols(g))["Kỳ mục tiêu"]):
        print(f"[{key}] {g['name']}: báo cáo đã cập nhật đến kỳ #{int(df.id.iloc[-1]):05d}")
        return False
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
    fd, dnotes = feature_mask(np.array(drawn), df, g)
    fun_draw = float((fd & val["ok"]).mean())
    ok_full = val["ok"] & fd           # ky that lot ca pattern + tong + khoang ti le cao
    why_full = [", ".join(([val["why_each"][i]] if val["why_each"][i] else []) +
                          [f"ngoài khoảng tỉ lệ cao: {nm} ({win})" for nm, win, _, ind in dnotes if not ind[i]]) for i in range(len(df))]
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
    pw_ = None if wts["power"] is None or mode != "co_so" else wts["power"] ** (1 / COSO_TEMP)
    rand_power = lambda: (int(rng.choice(np.arange(1, g["power"] + 1), p=pw_ / pw_.sum())) if pw_ is not None
                          else int(rng.integers(1, g["power"] + 1))) if g["power"] else None
    cols = hist_cols(g)
    extra = ["Có", "", "", "", ""] if g.get("prize") else []
    hist0 = read_history(key, cols)
    have = set(hist0["Kỳ mục tiêu"]) if (only_if_new or sync) else set()          # che do tu dong: moi ky chi chon ve 1 lan
    dts = draw_dts(df, g)
    labels = {i: _fmt_dt(d) for i, d in dts.items()}
    targets = [(int(last.id) + 1 + h, d) for h, d in enumerate(next_draws(g, dts[int(last.id)], g["horizon"]))]   # gio quay gan theo ky cuoi trong du lieu
    new_rows, pnote, taken = [], {}, np.array([], dtype=np.int64)
    tg = [int(x) for x in hist0["Kỳ mục tiêu"] if str(x).isdigit()]
    known = [int(i) for i in df.id if (int(i) > max(tg) if tg else int(i) == int(last.id))][-30:]     # cac ky da quay ma chua co ve: chi cap nhat ket qua
    stamp = f"{now:%Y-%m-%d %H:%M:%S}"
    new_rows += [[stamp, str(i), labels[i], "-", "-", "-", "", "", "", ""] + [""] * len(extra) for i in known]
    for tgt, dt in targets:
        if str(tgt) in have:
            continue
        avail = cand[~np.isin(keys(pool[cand], g), taken)]               # cac ky khac nhau khong chon lai cung 1 bo
        tix = pick_tickets(pool[avail], w[avail], n_final, g, rng, temp, rank)
        if len(tix) < n_final:           # it bo khong trung so -> mo rong danh sach ung vien
            avail = top(np.arange(len(pool))[~np.isin(keys(pool, g), taken)], 5000)
            tix = pick_tickets(pool[avail], w[avail], n_final, g, rng, temp, rank)
        taken = np.concatenate([taken, keys(np.array([sorted(t) for t, _ in tix]), g)])
        for i, (t_, w_) in enumerate(tix, 1):
            ln, pr = fmt_ticket(t_, g, rand_power()), ticket_prob(t_, g, wts, mode)
            pnote[(tgt, ln)] = f"xác suất ước lượng 1/{1 / pr[0]:,.0f} ({pr[1]:.2f} lần mức trung bình; chỉ giải lớn nhất)" if pr else ""
            new_rows.append([stamp, str(tgt), _fmt_dt(dt), str(i), ln, f"{w_:.3f}" if mode == "diem" else "-", "", "", "", ""] + extra)

    # lich su ve: them ve moi, doi chieu ve cu voi ket qua that + nguyen nhan ky that khong lot bo loc
    hist = pd.concat([hist0, pd.DataFrame(new_rows, columns=cols)], ignore_index=True)
    hist = settle(hist, df, g, dict(zip(df.id, ok_full)), dict(zip(df.id, why_full)), labels)
    hist = hist.assign(_t=pd.to_numeric(hist["Kỳ mục tiêu"]), _r=pd.to_numeric(hist["Hạng"], errors="coerce").fillna(0)).sort_values(
        ["_t", "Chạy lúc (giờ VN)", "_r"], kind="stable").drop(columns=["_t", "_r"])

    used_tests = btab[btab.iloc[:, -1].str.startswith("CÓ")]["Phép thử"].tolist()
    how = {"co_so": ("dựa trên kiểm định thống kê: ưu tiên các bộ có xác suất ước lượng cao theo " + "; ".join(used_tests))
           if used_tests else "KHÔNG có phép thử nào lệch khỏi ngẫu nhiên có ý nghĩa và đứng vững → không có cơ sở ưu tiên số nào, chọn ngẫu nhiên đều",
           "random": "ngẫu nhiên đều trong vùng lọc (không dùng mô hình)",
           "phobien": "ngẫu nhiên nhưng ưu tiên số ít người chọn (tránh ngày sinh/số may mắn; chỉ là giả định)",
           "diem": "lấy mẫu ngẫu nhiên có trọng số theo điểm mô hình"}[mode]
    band_note = (f"tự chọn, vùng lọc tối đa {g['auto']}% tổng số tổ hợp" if ho else how_sum or "đặt tay (--sum)")
    prev_n, rows_f = n_all, []

    def step(name, n, note=""):
        nonlocal prev_n
        rows_f.append([name, f"{n:,}", f"{n / prev_n:.1%}", f"{n / n_all:.2%}", note])
        prev_n = n
    rows_f.append(["Loại / dữ liệu", g["name"], "", "", f"{len(df)} kỳ, mới nhất #{int(last.id):05d} ({last.date:%d/%m/%Y}); cập nhật {now:%d/%m/%Y %H:%M}"])
    for r_ in df.iloc[-len(g["times"]):].itertuples():       # cac ky gan nhat (5/35: ca ky 13h va 21h cua ngay cuoi)
        rows_f.append([f"Kết quả #{int(r_.id):05d}", ("giải ĐB " if g["kind"] == "pair" else "") + fmt_ticket(r_.main, g, r_.power if g["power"] else None),
                       "", "", labels[int(r_.id)]])
    rows_f.append(["1. Tất cả tổ hợp", f"{n_all:,}", "", "100%", ""])
    step("2. Chưa từng ra", n_new, "trừ các bộ đã là kết quả của một kỳ (cặp giải Đặc biệt với Max 3D)")
    step("3. Qua bộ lọc pattern", n_pat, "loại: " + ", ".join(reasons(np.array(drawn[:1]), g, False)))
    step(f"4. Khoảng tổng {'NGOÀI ' if g['outside'] else ''}{fmt_iv(g['sum'])}", n_sum, band_note)
    for i, (nm, win, mk, _) in enumerate(fnotes):
        step(f"5.{i + 1} Khoảng tỉ lệ cao: {nm} trong {win}", int(mk.sum()), f"giữ các giá trị phủ ≥{PHAM_VI:.0%} số kỳ thật")
    step(f"6. Chấm xác suất ước lượng, {rounds} vòng loại (mỗi vòng giữ 50% bộ cao nhất)", len(cand),
         "nếu không có lệch có ý nghĩa thì các bộ bằng nhau và vòng loại là ngẫu nhiên")
    step(f"7. {n_final} bộ cuối cho mỗi kỳ", n_final, "các vé không trùng số nào với nhau khi có thể; nếu không đủ thì vé cuối chọn ít trùng số nhất")
    rows_f += [["", "", "", "", ""], ["Kỳ thật lọt tầng 3-5", f"{fun_draw:.1%}", "", "",
                                       f"so với {len(pool) / n_all:.1%} tổ hợp còn lại sau tầng 5 (≈ bằng nhau = phễu không bắt kỳ thật tốt hơn ngẫu nhiên)"],
               ["", "", "", "", ""]]
    for tgt, dt in targets:
        sub = hist[hist["Kỳ mục tiêu"] == str(tgt)]
        if sub.empty:
            continue
        sub = sub[sub["Chạy lúc (giờ VN)"] == sub["Chạy lúc (giờ VN)"].max()]
        rows_f.append(["DỰ ĐOÁN", f"kỳ #{tgt:05d}", "", "", _fmt_dt(dt) + (" - ĐÃ QUÁ GIỜ QUAY: dữ liệu có thể chưa cập nhật" if dt < now else "")])
        rows_f += [[f"Vé {r_['Hạng']}", r_["Vé"], "", "", pnote.get((tgt, r_["Vé"]), "")] for _, r_ in sub.iterrows()]
    rows_f += [["Cách chọn vé", how, "", "", ""]]
    if bt:
        rows_f += [["Backtest", f"{bt['mean']:.4f} bộ trúng/kỳ", "", "", f"{bt['n_test']} kỳ, ngẫu nhiên {bt['random']:.4f}, p = {bt['p']:.3f}"]]
    funnel = pd.DataFrame(rows_f, columns=["Tầng", "Còn lại", "% so với tầng trước", "% so với tổng", "Ghi chú"])
    for c in (NUM_COLS if g.get("prize") else []):
        hist[c] = pd.to_numeric(hist[c], errors="coerce")
    tabs = {"Phễu lọc": funnel, "Lịch sử vé": hist}
    if g.get("prize"):
        tabs["Lãi lỗ"] = pnl_tables(hist.assign(**{c: hist[c].fillna("") for c in NUM_COLS}), g, dts)
    path = write_report(key, tabs)
    byt = {}
    for r_ in new_rows:
        if r_[4] != "-":
            byt.setdefault(int(r_[1]), []).append(r_[4])
    for i in known:
        print(f"[{key}] kỳ #{i:05d} ({labels[i]}): " + ("LỌT bộ lọc" if ok_full[df.index[df.id == i][0]] else "NGOÀI bộ lọc - " + why_full[df.index[df.id == i][0]]))
    print(f"[{key}] {g['name']}: kỳ #{int(last.id):05d} → " + (" ‖ ".join(f"vé kỳ #{t:05d}: " + " | ".join(v) for t, v in byt.items()) or "đã có vé cho các kỳ tới") + f"  ({path.name})")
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
    ap.add_argument("--push", action="store_true", help="kèm lệnh crawl: commit và đẩy data/ lên GitHub")
    ap.add_argument("--no-crawl", action="store_true", help="không tải dữ liệu mới từ vietlott.vn")
    ap.add_argument("--sum", nargs="+", type=int, metavar="N", help="tự đặt 1 hoặc nhiều khoảng tổng: LO1 HI1 [LO2 HI2 ...] (chỉ khi chọn 1 loại)")
    ap.add_argument("--auto-sum", type=float, metavar="PCT", help="tự chọn các khoảng tổng tối ưu, vùng lọc tối đa PCT%% tổng số tổ hợp")
    ap.add_argument("--center", choices=["draws", "pool"], help="tâm khoảng tổng: draws = trung vị các kỳ đã quay (mặc định), pool = trung vị các tổ hợp chưa ra")
    ap.add_argument("--basis", choices=["pool", "draws"], help="cơ sở tính dải: pool = các bộ chưa từng ra (mặc định), draws = N kỳ gần nhất (--recent)")
    ap.add_argument("--recent", type=int, metavar="N", help="khoảng tổng = trung bình ± BAND×SD của tổng trong N kỳ gần nhất (mặc định 100)")
    ap.add_argument("--band", type=float, metavar="Z", help="hệ số độ lệch chuẩn cho khoảng tổng (mặc định 0.75)")
    ap.add_argument("--fit", action="store_true", help="kèm --auto-sum: chọn các tổng rời rạc theo lịch sử (dễ học vẹt, xem mục Kiểm tra ngoài mẫu)")
    ap.add_argument("--outside", action="store_true", help="chỉ giữ tổ hợp có tổng NGOÀI các khoảng của --sum")
    a = ap.parse_args()
    if a.games == ["auto"]:
        return auto()
    if a.games and a.games[0] == "crawl":
        ks = a.games[1:] or list(GAMES)
        if [k for k in ks if k not in GAMES]:
            sys.exit(f"Lỗi: loại không hợp lệ {[k for k in ks if k not in GAMES]}")
        return crawl_cmd(ks, a.push)
    if a.games == ["sync"]:
        for k in GAMES:
            run_game(k, crawl=False, sync=True)
        return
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
