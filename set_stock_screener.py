"""
Yeah Screener  (v4)  -  Screener & Ranking Dashboard
ปรัชญา: Fundamental -> Consensus -> Valuation -> Technical (LEOJEZ Std Dev Channel, RSI, Stochastic) -> Risk
วิธีใช้ (Anaconda Prompt):
    pip install -U yfinance curl_cffi openpyxl        (ถ้าเคยติดตั้งแล้วข้ามได้)
    python set_stock_screener.py
ผลลัพธ์: stock_dashboard.html, stock_screener_data.xlsx,
         consensus_history.csv (สะสมไว้คำนวณ revision), picks_history.csv (สะสมประวัติ Pick of the Week/Month)

รายชื่อที่สแกน
  - tickers.txt  หุ้น SET (บรรทัดละ 1 ตัว, บรรทัดที่ขึ้นต้นด้วย # ถูกข้าม)  <- update_tickers.py จะเขียนทับไฟล์นี้
  - assets.txt   ดัชนี/ทอง/Bitcoin/อื่นๆ รูปแบบ  ชื่อที่แสดง,Yahoo symbol,ชื่อเต็ม,กลุ่ม  (ถ้าไม่มีไฟล์ จะใช้รายการในสคริปต์)
ดัชนีและสินทรัพย์ไม่เข้า Ranking/Picks (ไม่มีงบ/consensus) แต่ได้ LEOJEZ, RSI, Stochastic และตาราง Performance

ตั้งค่า Pick ได้ที่ PICK_CFG ด้านล่าง
"""
import os, sys, json, math, time, datetime as dt
import numpy as np, pandas as pd, yfinance as yf

LENGTHS = (32, 64)            # LEOJEZ length ที่ใช้
DEVS = (1.0, 2.0, 2.5)        # เส้นล่าง -1 / -2 / -2.5 SD
CHECK = ("LH", "1mo", 64)     # พิมพ์ค่าตัวนี้ไว้เทียบกับ TradingView
N_SER = 90                    # จำนวนแท่งที่เก็บไว้วาดกราฟใน Stock Detail (>= length 64 + 25)
EPOCH = dt.date(1970, 1, 1).toordinal()
STOCK_GROUP = "หุ้น SET"

# ---------------- ตั้งค่า Pick of the Week / Month ----------------
PICK_CFG = dict(
    n=5,                       # จำนวน pick ต่อแถว
    min_turn=20.0,             # ซื้อขายเฉลี่ยขั้นต่ำ ล้านบาท/วัน
    min_cov=70.0,              # ข้อมูลครบขั้นต่ำ %
    min_analysts=3,            # ต้องมี consensus: มีเป้าราคาและนักวิเคราะห์อย่างน้อยกี่คน
    z_strict=-2.0,             # เกณฑ์หลัก: หลุด -2 SD
    z_relaxed=-1.5,            # ผ่อนเกณฑ์ถ้าไม่ครบ n ตัว
    min_score=45.0,            # คะแนนรวมขั้นต่ำ (ต่ำกว่านี้ Ranking จัดเป็น Avoid)
    trend_len=64,              # length ของเทรนด์รายเดือนในคะแนน (เหมือนค่าเริ่มต้นของ Ranking)
    W=dict(F=10, C=35, V=5, T=45, R=5),   # น้ำหนักคงที่ของ Pick
)
PICK_HIST = "picks_history.csv"
TH_MON = ["", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]
TH_MON_FULL = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม",
               "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]
TH_DAY = ["จ.", "อ.", "พ.", "พฤ.", "ศ.", "ส.", "อา."]

UNIVERSE = """AAV ADVANC AEONTS AMATA AOT AP AURA AWC BA BAM BANPU BBL BCH BCP BCPG BDMS BEM BGRIM BH BJC
BLA BTG BTS CBG CCET CENTEL CHG CK COM7 CPALL CPF CPN CRC DELTA DOHOME EA EGCO ERW GLOBAL GPSC
GST GULF GUNKUL HANA HMPRO ICHI IRPC IVL JMART JMT KBANK KCE KKP KTB KTC LH M MBK MEGA MINT
MRDIYT MTC OR OSP PLANB PR9 PRM PSL PTG PTT PTTEP PTTGC RATCH RCL SAWAD SCB SCC SCGP SIRI SPALI
SPRC STA STECON STGT STPI TASCO TCAP TFG THAI TIDLOR TISCO TOA TOP TRUE TTB TTW TU VGI WHA WHAUP""".split()
if os.path.exists("tickers.txt"):
    UNIVERSE = [l.strip().upper() for l in open("tickers.txt", encoding="utf-8-sig")
                if l.strip() and not l.lstrip().startswith("#")]
UNIVERSE = list(dict.fromkeys(UNIVERSE))

# ชื่อที่แสดง, Yahoo symbol, ชื่อเต็ม, กลุ่ม
ASSETS_DEFAULT = [
    ('SP500', '^GSPC', 'S&P 500', 'ดัชนีสหรัฐ'),
    ('NDX100', '^NDX', 'Nasdaq 100', 'ดัชนีสหรัฐ'),
    ('DJI', '^DJI', 'Dow Jones Industrial Average', 'ดัชนีสหรัฐ'),
    ('RUT2000', '^RUT', 'Russell 2000', 'ดัชนีสหรัฐ'),
    ('CSI300', '000300.SS', 'CSI 300 (จีน)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('SSEC', '000001.SS', 'Shanghai Composite', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('HSI', '^HSI', 'Hang Seng (ฮ่องกง)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('NIFTY50', '^NSEI', 'Nifty 50 (อินเดีย)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('SENSEX', '^BSESN', 'BSE Sensex (อินเดีย)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('NIKKEI225', '^N225', 'Nikkei 225 (ญี่ปุ่น)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('KOSPI', '^KS11', 'KOSPI (เกาหลีใต้)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('TAIEX', '^TWII', 'TAIEX (ไต้หวัน)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('STI', '^STI', 'Straits Times (สิงคโปร์)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('ASX200', '^AXJO', 'S&P/ASX 200 (ออสเตรเลีย)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('SETIDX', '^SET.BK', 'SET Index (ไทย)', 'ดัชนีเอเชีย-แปซิฟิก'),
    ('FTSE100', '^FTSE', 'FTSE 100 (อังกฤษ)', 'ดัชนียุโรป'),
    ('DAX', '^GDAXI', 'DAX (เยอรมนี)', 'ดัชนียุโรป'),
    ('CAC40', '^FCHI', 'CAC 40 (ฝรั่งเศส)', 'ดัชนียุโรป'),
    ('STOXX50', '^STOXX50E', 'Euro Stoxx 50', 'ดัชนียุโรป'),
    ('MSCI-WORLD', 'URTH', 'iShares MSCI World ETF (แทน MSCI World)', 'MSCI (ใช้ ETF แทนดัชนี)'),
    ('MSCI-ACWI', 'ACWI', 'iShares MSCI ACWI ETF (แทน MSCI ACWI)', 'MSCI (ใช้ ETF แทนดัชนี)'),
    ('MSCI-EM', 'EEM', 'iShares MSCI Emerging Markets ETF (แทน MSCI EM)', 'MSCI (ใช้ ETF แทนดัชนี)'),
    ('GOLD', 'GC=F', 'ทองคำ (Gold futures USD/oz)', 'สินค้าโภคภัณฑ์'),
    ('SILVER', 'SI=F', 'เงิน (Silver futures)', 'สินค้าโภคภัณฑ์'),
    ('OIL-WTI', 'CL=F', 'น้ำมันดิบ WTI', 'สินค้าโภคภัณฑ์'),
    ('OIL-BRENT', 'BZ=F', 'น้ำมันดิบ Brent', 'สินค้าโภคภัณฑ์'),
    ('BTC', 'BTC-USD', 'Bitcoin (USD)', 'คริปโต'),
    ('ETH', 'ETH-USD', 'Ethereum (USD)', 'คริปโต'),
    ('USDTHB', 'THB=X', 'ดอลลาร์สหรัฐ/บาท', 'ค่าเงิน'),
    ('DXY', 'DX-Y.NYB', 'US Dollar Index', 'ค่าเงิน'),
]

def load_assets():
    if os.path.exists("assets.txt"):
        import csv
        out = []
        lines = [l for l in open("assets.txt", encoding="utf-8-sig") if l.strip() and not l.lstrip().startswith("#")]
        for p in csv.reader(lines, skipinitialspace=True):
            p = [x.strip() for x in p]
            if len(p) >= 2 and p[0] and p[1]:
                out.append((p[0], p[1], p[2] if len(p) > 2 and p[2] else p[0], p[3] if len(p) > 3 and p[3] else "อื่นๆ"))
        return out
    return ASSETS_DEFAULT

# ---------------- LEOJEZ Standard Deviation Channel (แปลตรงจาก Pine Script) ----------------
def leojez(close, n):
    """close: array เรียงเก่า->ใหม่. คืนค่า ณ แท่งล่าสุด เหมือน TradingView"""
    c = np.asarray(close, float)
    if len(c) < n or n <= 1:
        return None
    y = c[::-1][:n]                     # y[0] = แท่งล่าสุด (source[i])
    per = np.arange(1, n + 1, dtype=float)
    sumX, sumY, sumXX, sumXY = per.sum(), y.sum(), (per * per).sum(), (y * per).sum()
    slope = (n * sumXY - sumX * sumY) / (n * sumXX - sumX * sumX)
    average = sumY / n
    intercept = average - slope * sumX / n + slope      # = ค่าเส้นกลาง ณ แท่งล่าสุด
    periods = n - 1
    fitted = intercept + slope * np.arange(n)          # val เริ่มที่ intercept แล้ว += slope ย้อนหลัง
    std = math.sqrt(((y - fitted) ** 2).sum() / (periods if periods else 1))
    daY = intercept + slope * periods / 2
    dxt, dyt = y - average, fitted - daY
    den = math.sqrt((dxt ** 2).sum() * (dyt ** 2).sum())
    r = float((dxt * dyt).sum() / den) if den else 0.0
    price = float(c[-1])
    return dict(mid=float(intercept), slope=float(slope), std=float(std), r=r,
                z=(price - intercept) / std if std else None,
                trend=float(-slope / intercept * 100) if intercept else None)   # %/แท่ง (ไปข้างหน้า)

# ---------------- RSI / Stochastic แบบ TradingView ----------------
def rsi(close, n=14):
    d = pd.Series(close).diff()
    up = d.clip(lower=0).ewm(alpha=1 / n, adjust=False).mean()
    dn = (-d.clip(upper=0)).ewm(alpha=1 / n, adjust=False).mean()
    return (100 - 100 / (1 + up / dn)).values

def stoch(close, high, low, n=14, k=3, d=3):
    c, h, l = pd.Series(close), pd.Series(high), pd.Series(low)
    raw = 100 * (c - l.rolling(n).min()) / (h.rolling(n).max() - l.rolling(n).min())
    K = raw.rolling(k).mean(); D = K.rolling(d).mean()
    return K.values, D.values

def nz(x, nd=4):
    try:
        x = float(x)
        return None if (math.isnan(x) or math.isinf(x)) else round(x, nd)
    except Exception:
        return None

def bars(t, interval):
    for attempt in range(3):                      # Yahoo จำกัดจำนวนครั้ง -> รอแล้วลองใหม่
        df = t.history(period="max", interval=interval, auto_adjust=False)
        if not df.empty:
            return df[["Open", "High", "Low", "Close", "Volume"]].dropna()
        time.sleep(3 * (attempt + 1))
    return pd.DataFrame()

def day_no(idx):
    return [d.date().toordinal() - EPOCH for d in idx]

# ---------------- Performance (ผลตอบแทนราคาปิด ไม่รวมปันผล) ----------------
PERIODS = [("1W", pd.DateOffset(days=7)), ("1M", pd.DateOffset(months=1)), ("3M", pd.DateOffset(months=3)),
           ("6M", pd.DateOffset(months=6)), ("1Y", pd.DateOffset(years=1)), ("3Y", pd.DateOffset(years=3)),
           ("5Y", pd.DateOffset(years=5))]

def px_series(df):
    p = df["Close"].dropna()
    if getattr(p.index, "tz", None) is not None:
        p.index = p.index.tz_localize(None)
    p.index = p.index.normalize()
    return p[~p.index.duplicated(keep="last")]

def perf(px):
    """1D, 1W, 1M, 3M, 6M, 1Y, 3Y, 5Y, YTD (% ), hi52 = % จากราคาสูงสุด 52 สัปดาห์, pos52 = ตำแหน่งในช่วง 52W (0=ต่ำสุด 1=สูงสุด)
    ฐานของแต่ละช่วง = ราคาปิดล่าสุด ณ หรือก่อนวันที่ย้อนหลัง ถ้าข้อมูลสั้นกว่าช่วงนั้น = N/A"""
    out = {}
    if len(px) < 2:
        return out
    last_d, last = px.index[-1], float(px.iloc[-1])
    def base(date):
        h = px[px.index <= date]
        return float(h.iloc[-1]) if len(h) else None
    ret = lambda b: (last / b - 1) * 100 if b else None
    out["1D"] = ret(float(px.iloc[-2]))
    for k, off in PERIODS:
        out[k] = ret(base(last_d - off))
    out["YTD"] = ret(base(pd.Timestamp(year=last_d.year - 1, month=12, day=31)))
    win = px[px.index > last_d - pd.DateOffset(years=1)]
    hi, lo = float(win.max()), float(win.min())
    out["hi52"] = (last / hi - 1) * 100
    out["pos52"] = (last - lo) / (hi - lo) if hi > lo else None
    return {k: nz(v, 3 if k == "pos52" else 2) for k, v in out.items()}

# ====================================================================================
#  Scoring (พอร์ตจาก JavaScript ของ dashboard ให้ตรงกัน ใช้คำนวณ Pick และบันทึกประวัติ)
# ====================================================================================
def _lin(x, a, b, mx):
    if x is None:
        return None
    return max(0.0, min(mx, (x - a) / (b - a) * mx))

def score_py(r, z, W=None):
    """คืน dict(tot, cov, cs{F,C,V,T,R}, q) -- z = ค่า z ของ LEOJEZ ที่ใช้ให้คะแนน"""
    W = W or PICK_CFG["W"]
    g = lambda k: r.get(k)
    fin = "Financial" in (r.get("sector") or "")
    up = (g("tgt") / r["price"] - 1) * 100 if g("tgt") else None
    pe = g("fpe") if (g("fpe") or 0) > 0 else (g("tpe") if (g("tpe") or 0) > 0 else None)
    rev = g("epsRev") if g("epsRev") is not None else g("tgtChg")
    k_, d_, kp_, dp_ = g("kW"), g("dW"), g("kWp"), g("dWp")
    cross = None not in (k_, d_, kp_, dp_) and kp_ <= dp_ and k_ > d_
    chM = (r.get("ch") or {}).get(f"M{PICK_CFG['trend_len']}")
    rs, rsp = g("rsiW"), g("rsiWp")
    de, pbv, rec, nAn = g("de"), g("pbv"), g("rec"), g("nAn")
    cats = {
        "F": [(_lin(g("roe"), 0, 20, 8), 8), (_lin(g("eg"), -20, 20, 7), 7), (_lin(g("pm"), 0, 15, 4), 4),
              (None if (fin or de is None) else _lin(-de, -200, -50, 6), 6)],
        "C": [(_lin(up, 0, 30, 12), 12), (None if rec is None else _lin(-rec, -3.5, -1.5, 5), 5),
              (_lin(nAn, 0, 10, 3), 3), (_lin(rev, -5, 5, 5), 5)],
        "V": [(None if pe is None else _lin(-pe, -25, -8, 10), 10),
              (None if (pbv is None or pbv <= 0) else _lin(-pbv, -4, -1, 5), 5), (_lin(g("dy"), 0, 6, 5), 5)],
        "T": [(None if z is None else (10 if z <= -2.5 else 8 if z <= -2 else 5 if z <= -1 else 2 if z <= 0 else 0), 10),
              (None if k_ is None else min(5, (3 if k_ < 20 else 2 if k_ < 30 else 1 if k_ < 50 else 0) + (2 if cross else 0)), 5),
              (None if rs is None else min(5, (3 if rs < 30 else 2 if rs < 40 else 1 if rs < 50 else 0) + (2 if (rs > (rsp if rsp is not None else 0)) else 0)), 5),
              (None if chM is None else ((2 if (chM.get("trend") or 0) > 0 else 0) + (1 if g("upWk") else 0)
                                         + (2 if (g("upWk") and (g("volR") or 0) >= 1.2) else 0)), 5)],
        "R": [(None if g("turn") is None else (3 if g("turn") >= 100 else 2 if g("turn") >= 20 else 1 if g("turn") >= 5 else 0), 3),
              (None if g("vola") is None else (2 if g("vola") <= 25 else 1 if g("vola") <= 40 else 0), 2)],
    }
    tot = ws = cov = 0.0
    cs = {}
    for k, items in cats.items():
        a = [(p, m) for p, m in items if p is not None]
        mx = sum(m for _, m in a)
        cov += mx
        if mx:
            cs[k] = sum(p for p, _ in a) / mx * W[k]
            tot += cs[k]; ws += W[k]
        else:
            cs[k] = None
    T = tot / ws * 100 if ws else 0.0
    return dict(tot=T, cov=cov, cs=cs)

def _fmt(x, nd=1, sign=False):
    if x is None:
        return "–"
    return f"{x:+.{nd}f}" if sign else f"{x:.{nd}f}"

def _zinfo(r, tf):
    best = None
    for n in LENGTHS:
        c = (r.get("ch") or {}).get(f"{tf}{n}")
        if c and c.get("z") is not None and (best is None or c["z"] < best[0]):
            best = (c["z"], n, c)
    return best

def _reversal(r, tf):
    if tf == "W":
        k, d, kp, dp, rs, rp = r.get("kW"), r.get("dW"), r.get("kWp"), r.get("dWp"), r.get("rsiW"), r.get("rsiWp")
    else:
        k, d, kp, dp, rs, rp = r.get("kM"), r.get("dM"), r.get("kMp"), r.get("dMp"), r.get("rsiM"), r.get("rsiMp")
    cross = None not in (k, d, kp, dp) and kp <= dp and k > d
    turn_up = rs is not None and rp is not None and rs > rp and rs < 50
    return cross, turn_up

def _gate(r, sc):
    """คืนเหตุผลที่ถูกตัดสิทธิ์ (ข้อแรกที่ไม่ผ่าน) หรือ None ถ้าผ่าน"""
    C = PICK_CFG
    if r.get("turn") is None or r["turn"] < C["min_turn"]:
        return "ซื้อขายน้อย"
    if sc["cov"] < C["min_cov"]:
        return "ข้อมูลไม่ครบ"
    if not r.get("tgt") or r.get("nAn") is None or r["nAn"] < C["min_analysts"]:
        return "ไม่มี consensus"
    eps, pm = r.get("teps"), r.get("pm")
    if eps is not None:
        if eps < 0:
            return "กำไรติดลบ"
    elif pm is not None:
        if pm < 0:
            return "กำไรติดลบ"
    else:
        return "ไม่มีข้อมูลกำไร"
    if sc["tot"] < C["min_score"]:
        return f"คะแนนต่ำกว่า {C['min_score']:.0f}"
    return None

def _texts(r, tf, z, n, c, relaxed, sc, cross, turn_up):
    tfn = "รายสัปดาห์" if tf == "W" else "รายเดือน"
    lvl = c["mid"] - 2 * c["std"]
    dist = (r["price"] / lvl - 1) * 100
    R, X = [], []
    if relaxed:
        R.append(f"ผ่อนเกณฑ์: z {tfn} = {z:.2f} SD (length {n}) ยังไม่หลุด −2 SD · เส้น −2 SD = {lvl:.2f} ห่าง {dist:+.1f}%")
    else:
        R.append(f"หลุดเส้น −2 SD {tfn}: z = {z:.2f} (length {n}) · เส้น −2 SD = {lvl:.2f} ห่าง {dist:+.1f}%")
    up = (r["tgt"] / r["price"] - 1) * 100 if r.get("tgt") else None
    s = f"Consensus: เป้าเฉลี่ย {r['tgt']:.2f} (upside {round(up):+d}%) · นักวิเคราะห์ {int(r['nAn'])} คน"
    if r.get("recKey"):
        s += f" · {str(r['recKey']).replace('_', ' ')}"
    if r.get("epsRev") is not None:
        s += f" · EPS revision 90 วัน {r['epsRev']:+.1f}%"
    elif r.get("tgtChg") is not None:
        s += f" · เป้าเปลี่ยน {r['tgtChg']:+.1f}% จากครั้งก่อน"
    R.append(s)
    parts = []
    if r.get("roe") is not None: parts.append(f"ROE {round(r['roe'])}%")
    if r.get("eg") is not None: parts.append(f"กำไรโต {round(r['eg']):+d}%")
    if r.get("teps") is not None: parts.append(f"EPS ย้อนหลัง {r['teps']:.2f}")
    elif r.get("pm") is not None: parts.append(f"Net margin {r['pm']:.0f}%")
    R.append("งบ: กำไรไม่ติดลบ" + (" · " + " · ".join(parts) if parts else ""))
    v = []
    pe = r["fpe"] if (r.get("fpe") or 0) > 0 else (r["tpe"] if (r.get("tpe") or 0) > 0 else None)
    if pe is not None: v.append(("Fwd P/E " if (r.get("fpe") or 0) > 0 else "P/E ") + f"{pe:.1f}")
    if r.get("pbv") is not None and r["pbv"] > 0: v.append(f"P/BV {r['pbv']:.2f}")
    if r.get("dy") is not None: v.append(f"ปันผล {r['dy']:.1f}%")
    if v: R.append("มูลค่า: " + " · ".join(v))
    if tf == "W":
        rs, rp, k, d = r.get("rsiW"), r.get("rsiWp"), r.get("kW"), r.get("dW")
    else:
        rs, rp, k, d = r.get("rsiM"), r.get("rsiMp"), r.get("kM"), r.get("dM")
    m = []
    if rs is not None: m.append(f"RSI {'W' if tf == 'W' else 'M'} {rs:.0f}" + ((" ↑" if rs > rp else " ↓") if rp is not None else ""))
    if k is not None and d is not None: m.append(f"Stoch %K/%D {k:.0f}/{d:.0f}" + (" ตัดขึ้น" if cross else ""))
    if m: R.append("โมเมนตัม: " + " · ".join(m))
    if not (cross or turn_up): X.append(f"ยังไม่มีสัญญาณกลับตัว ({tfn})")
    if sc["cov"] < 85: X.append(f"ข้อมูลครบ {sc['cov']:.0f}%")
    if r.get("turn") is not None and r["turn"] < 50: X.append(f"ซื้อขายน้อย ({r['turn']:.0f} ล้านบาท/วัน)")
    if r["nAn"] < 5: X.append(f"นักวิเคราะห์น้อย ({int(r['nAn'])} คน)")
    if up is not None and up < 10: X.append(f"upside จากเป้าเฉลี่ยต่ำ ({round(up):+d}%)")
    if r.get("eg") is not None and r["eg"] < 0: X.append(f"กำไรเติบโตติดลบ ({round(r['eg']):+d}%)")
    if r.get("vola") is not None and r["vola"] > 40: X.append(f"ผันผวนสูง ({r['vola']:.0f}%/ปี)")
    return R, X

def th_date(d):
    return f"{TH_DAY[d.weekday()]} {d.day} {TH_MON[d.month]} {d.year}"

def week_info(asof):
    iso = asof.isocalendar()
    s = asof - dt.timedelta(days=asof.weekday()); e = s + dt.timedelta(days=6)
    rng = (f"{s.day} {TH_MON[s.month]} – {e.day} {TH_MON[e.month]}" if s.month != e.month
           else f"{s.day} – {e.day} {TH_MON[s.month]}")
    return f"{iso[0]}-W{iso[1]:02d}", f"สัปดาห์ที่ {iso[1]}/{iso[0]}", rng

def build_picks(stocks, asof):
    C = PICK_CFG
    wk_key, wk_label, wk_range = week_info(asof)
    mo_key, mo_label = f"{asof.year}-{asof.month:02d}", f"{TH_MON_FULL[asof.month]} {asof.year}"
    out = dict(asof=asof.isoformat(), asof_th=th_date(asof),
               cfg=dict(n=C["n"], W=C["W"], min_turn=C["min_turn"], min_cov=C["min_cov"], min_analysts=C["min_analysts"],
                        z_strict=C["z_strict"], z_relaxed=C["z_relaxed"], min_score=C["min_score"]))
    for blk, tf, key, label, rng in (("week", "W", wk_key, wk_label, wk_range), ("month", "M", mo_key, mo_label, "")):
        strict, relax, excl = [], [], {}
        n_strict = n_relax = 0
        for r in stocks:
            zi = _zinfo(r, tf)
            if zi is None or zi[0] > C["z_relaxed"]:
                continue
            z, n, c = zi
            is_strict = z <= C["z_strict"]
            n_strict += is_strict; n_relax += (not is_strict)
            sc = score_py(r, z)
            why = _gate(r, sc)
            if why:
                excl[why] = excl.get(why, 0) + 1
                continue
            cross, turn_up = _reversal(r, tf)
            R, X = _texts(r, tf, z, n, c, not is_strict, sc, cross, turn_up)
            lvl = c["mid"] - 2 * c["std"]
            p = dict(s=r["s"], name=r.get("name") or r["s"], sector=r.get("sector") or "-", price=r["price"],
                     score=round(sc["tot"], 1), z=round(z, 3), n=n, lvl=round(lvl, 3),
                     dist=round((r["price"] / lvl - 1) * 100, 2), relaxed=not is_strict, rv=bool(cross or turn_up),
                     cov=round(sc["cov"], 1), cs={k: (None if v is None else round(v, 2)) for k, v in sc["cs"].items()},
                     reasons=R, cautions=X)
            (strict if is_strict else relax).append(p)
        key_sort = lambda p: (-p["score"], p["s"])
        strict.sort(key=key_sort); relax.sort(key=key_sort)
        picks = strict[:C["n"]]
        if len(picks) < C["n"]:
            picks += relax[:C["n"] - len(picks)]
        out[blk] = dict(key=key, label=label, range=rng, picks=picks, n_strict=n_strict, n_relax=n_relax,
                        n_ok=len(strict) + len(relax), excl=excl)
    return out

def update_picks_history(P, bench):
    cols = ["type", "period", "asof", "rank", "symbol", "price", "score", "z", "relaxed", "bench"]
    new = []
    for typ, blk in (("W", P["week"]), ("M", P["month"])):
        for i, p in enumerate(blk["picks"], 1):
            new.append(dict(type=typ, period=blk["key"], asof=P["asof"], rank=i, symbol=p["s"], price=p["price"],
                            score=p["score"], z=p["z"], relaxed=int(p["relaxed"]), bench=bench if bench is not None else ""))
    if os.path.exists(PICK_HIST):
        old = pd.read_csv(PICK_HIST, dtype=str).fillna("")
        for typ in ("W", "M"):                            # รันซ้ำวันเดียวกัน -> เขียนทับของวันนั้น
            old = old[~((old["type"] == typ) & (old["asof"] == P["asof"]))]
    else:
        old = pd.DataFrame(columns=cols)
    new_df = pd.DataFrame(new, columns=cols)
    res = new_df if old.empty else (old if new_df.empty else pd.concat([old, new_df], ignore_index=True))
    res.to_csv(PICK_HIST, index=False)

def build_hist(price_now, bench_now, cur_keys):
    out = {"W": [], "M": []}
    if not os.path.exists(PICK_HIST):
        return out
    df = pd.read_csv(PICK_HIST, dtype=str).fillna("")
    for typ, lim in (("W", 8), ("M", 6)):
        d = df[df["type"] == typ]
        for per in sorted(d["period"].unique(), reverse=True)[:lim]:
            g = d[d["period"] == per]
            first = g["asof"].min()
            g = g[g["asof"] == first].copy()
            g["rk"] = g["rank"].astype(int)
            g = g.sort_values("rk")
            picks = []
            for _, x in g.iterrows():
                p0 = float(x["price"]); p1 = price_now.get(x["symbol"])
                picks.append(dict(s=x["symbol"], p0=p0, p1=p1, relaxed=bool(int(x["relaxed"] or 0)),
                                  ret=round((p1 / p0 - 1) * 100, 2) if (p1 and p0) else None))
            rets = [p["ret"] for p in picks if p["ret"] is not None]
            avg = round(sum(rets) / len(rets), 2) if rets else None
            b0 = float(g["bench"].iloc[0]) if g["bench"].iloc[0] not in ("", None) else None
            bench = round((bench_now / b0 - 1) * 100, 2) if (b0 and bench_now) else None
            if typ == "W":
                y, w = per.split("-W"); label = f"สัปดาห์ที่ {int(w)}/{y}"
            else:
                y, m = per.split("-"); label = f"{TH_MON_FULL[int(m)]} {y}"
            out[typ].append(dict(period=per, label=label, first=first, first_th=th_date(dt.date.fromisoformat(first)),
                                 cur=(per == cur_keys[typ]), picks=picks, avg=avg, bench=bench,
                                 excess=round(avg - bench, 2) if (avg is not None and bench is not None) else None))
    return out

TEMPLATE = r"""<!doctype html><html lang="th"><meta charset="utf-8"><title>Yeah Screener</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>
:root{--bg:#0d1117;--pn:#161b22;--bd:#30363d;--tx:#e6edf3;--mu:#8b949e;--g:#3fb950;--r:#f85149;--y:#f5c84c;--b:#58a6ff;--o:#f0883e}
*{box-sizing:border-box}body{background:var(--bg);color:var(--tx);font-family:Segoe UI,Tahoma,sans-serif;margin:0;padding:18px;font-size:14px}
h1{margin:0}h1 b{color:var(--y)}.mu{color:var(--mu)}small{color:var(--mu)}
.tabs{display:flex;gap:6px;margin:14px 0 10px;flex-wrap:wrap}.tabs button{font-size:15px}
button,input,select{background:var(--pn);color:var(--tx);border:1px solid var(--bd);border-radius:8px;padding:6px 10px;font:inherit}
button{cursor:pointer}button.on{background:var(--y);color:#000;border-color:var(--y)}
.bar{display:flex;flex-wrap:wrap;gap:10px;align-items:center;background:var(--pn);border:1px solid var(--bd);border-radius:10px;padding:10px;margin-bottom:10px}
.bar label{display:flex;gap:4px;align-items:center}.w{width:56px}
.cards{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px}.card{background:var(--pn);border:1px solid var(--bd);border-radius:10px;padding:10px 14px;min-width:150px}
.card b{font-size:24px;display:block}
table{width:100%;border-collapse:collapse}th{position:sticky;top:0;background:var(--bg);color:var(--mu);font-weight:600;text-align:left;cursor:pointer;white-space:nowrap}
td,th{padding:7px 6px;border-bottom:1px solid #21262d;vertical-align:middle}tr.cl:hover{background:#161b22;cursor:pointer}
.num{text-align:right;font-family:Consolas,monospace}
.tot{font-size:18px;font-weight:700;width:58px;text-align:center;border-radius:8px;padding:4px}
.mb{display:inline-block;width:46px;height:8px;background:#21262d;border-radius:4px;overflow:hidden;vertical-align:middle}.mb i{display:block;height:100%;background:var(--b)}
.chip{display:inline-block;padding:2px 7px;border-radius:6px;font-family:Consolas,monospace;font-size:13px}
.sig{padding:3px 8px;border-radius:12px;font-size:12px;white-space:nowrap}
.s1{background:#10361f;color:#56d364}.s2{background:#3a2c05;color:#f5c84c}.s3{background:#0c2d4f;color:#79c0ff}.s4{background:#3d1214;color:#ff7b72}.s5{background:#21262d;color:#8b949e}
.g{color:var(--g)}.r{color:var(--r)}.wrap{overflow-x:auto}
.grid2{display:grid;grid-template-columns:2fr 1fr;gap:12px}@media(max-width:900px){.grid2{grid-template-columns:1fr}}
.pn{background:var(--pn);border:1px solid var(--bd);border-radius:10px;padding:12px}
svg text{fill:var(--mu);font-size:11px}.hide{display:none}
#chart{position:relative}.ov{cursor:crosshair;touch-action:pan-y}.xh,.dt{pointer-events:none}
.tip{position:absolute;display:none;pointer-events:none;background:#0d1117;border:1px solid #484f58;border-radius:8px;padding:7px 10px;font-size:12px;z-index:5;white-space:nowrap;box-shadow:0 4px 14px #000a}
.tip table{width:auto}.tip td{border:0;padding:1px 12px 1px 0;font-family:Consolas,monospace}.tip td:last-child{padding-right:0;text-align:right}
.pstrip{display:flex;gap:6px;flex-wrap:wrap;margin:8px 0}
.note{font-size:12px;color:var(--mu)}
.ptitle{display:flex;align-items:baseline;gap:10px;flex-wrap:wrap;margin:18px 0 6px}.ptitle h2{margin:0;font-size:21px}
.pill{padding:3px 10px;border-radius:12px;background:#21262d;font-size:12px;color:var(--tx)}
.pk{display:grid;grid-template-columns:repeat(auto-fill,minmax(225px,1fr));gap:10px}
.pc{background:var(--pn);border:1px solid var(--bd);border-radius:10px;padding:12px;cursor:pointer;display:flex;flex-direction:column;gap:7px}
.pc:hover{border-color:var(--y)}.pc.rx{border-style:dashed;border-color:#a0401a}
.ph{display:flex;align-items:flex-start;justify-content:space-between;gap:8px}.rk{font-size:19px}
.pc ul{margin:0;padding-left:16px;font-size:12.5px;line-height:1.5}.pc ul.cw{color:var(--y)}
.pc .mb{display:block;width:100%}
details summary{outline:none}
</style>
<h1>Yeah Screener <b>__N__</b> หุ้น<span id="hA"> + <b>__NA__</b> ดัชนี/สินทรัพย์</span> · Ranking 100 คะแนน</h1>
<div class="mu">ข้อมูล Yahoo Finance ณ __DATE__ · LEOJEZ Std Dev Channel (แปลจาก Pine Script) · RSI(14) / Stochastic(14,3,3) · ไม่ใช่คำแนะนำการลงทุน</div>
<div class="tabs"><button data-t="picks" class="on">⭐ Picks</button><button data-t="rank">🏆 Ranking</button><button data-t="watch">🎯 Entry Watchlist</button><button data-t="cons">📊 Consensus</button><button data-t="perf">🌍 Performance</button><button data-t="det">🔍 Stock Detail</button></div>
<div class="bar hide" id="bar">
 <label>LEOJEZ Length <select id="len"><option>32</option><option selected>64</option></select></label>
 <label>Timeframe <select id="tf"><option value="ANY">Weekly หรือ Monthly (ต่ำสุด)</option><option value="W">Weekly</option><option value="M">Monthly</option></select></label>
 <span class="mu">น้ำหนัก</span>
 <label>F<input class="w" id="wF" type="number" value="10"></label><label>C<input class="w" id="wC" type="number" value="35"></label>
 <label>V<input class="w" id="wV" type="number" value="5"></label><label>T<input class="w" id="wT" type="number" value="45"></label><label>R<input class="w" id="wR" type="number" value="5"></label>
 <label>ซื้อขายขั้นต่ำ <input class="w" id="minT" type="number" value="20" min="0"> ล้านบาท/วัน</label>
 <label>กลุ่ม <select id="sec"><option value="">ทั้งหมด</option></select></label>
 <label>ค้นหา <input id="q" placeholder="PTT / gold" size="9"></label>
 <label><input type="checkbox" id="b2"> เฉพาะต่ำกว่า −2 SD</label>
</div>
<div id="cards" class="cards"></div>
<div id="picks"></div>
<div id="rank" class="wrap hide"></div><div id="watch" class="wrap hide"></div><div id="cons" class="wrap hide"></div>
<div id="perf" class="hide"><div class="bar"><label>กลุ่ม <select id="pg"></select></label><span class="mu">ผลตอบแทนคิดจากราคาปิด (ไม่รวมปันผล) · ตัวกรองแถบบน (ค้นหา / −2 SD / ซื้อขายขั้นต่ำ / กลุ่มหุ้น) ใช้กับแท็บนี้ด้วย · ซื้อขายขั้นต่ำและกลุ่มหุ้นใช้กับหุ้นเท่านั้น</span></div><div id="perfTable" class="wrap"></div></div>
<div id="det" class="hide"><div class="bar"><label>หุ้น/ดัชนี <select id="ds"></select></label><label>กราฟ <select id="dtf"><option value="W">Weekly</option><option value="M">Monthly</option></select></label><span class="mu">เลื่อนเมาส์ (หรือแตะ) บนกราฟเพื่อดูค่าราคา, เส้น LEOJEZ, RSI, Stochastic</span></div>
<div class="grid2"><div class="pn" id="chart"></div><div class="pn" id="brk"></div></div></div>
<script>
const D=__DATA__;
const PK_=__PICKS__;
const $=id=>document.getElementById(id);let tab='picks',sortK='tot',sortDir=-1;
const PK=['1D','1W','1M','3M','6M','YTD','1Y','3Y','5Y'],PS={'1D':3,'1W':6,'1M':12,'3M':20,'6M':30,'YTD':40,'1Y':60,'3Y':100,'5Y':150};
const lin=(x,a,b,max)=>x==null?null:Math.max(0,Math.min(max,(x-a)/(b-a)*max)); // a->0, b->max
const f=(v,d=1)=>v==null||isNaN(v)?'–':(+v).toFixed(d);
const fp=v=>v==null?'–':(v>0?'+':'')+(+v).toFixed(1)+'%';
const ea=s=>String(s).replace(/&/g,'&amp;').replace(/"/g,'&quot;');
const esc=s=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const dstr=(n,mo)=>{const s=new Date(n*864e5).toISOString().slice(0,10);return mo?s.slice(0,7):s};
const pc=(v,k)=>v==null?'<td class="num mu">–</td>':`<td class="num" style="background:${v>=0?'rgba(63,185,80,':'rgba(248,81,73,'}${Math.min(.6,.05+Math.abs(v)/PS[k]*.55).toFixed(2)})">${fp(v)}</td>`;
const med=a=>{a=a.filter(v=>v!=null).sort((x,y)=>x-y);return a.length?(a.length%2?a[(a.length-1)/2]:(a[a.length/2-1]+a[a.length/2])/2):null};
const minZ=(d,tf)=>{const a=[32,64].map(n=>d.ch[tf+n]?.z).filter(v=>v!=null);return a.length?Math.min(...a):null};
function chOf(d,tf){return d.ch[tf+$('len').value]}
function zSel(d){const zW=chOf(d,'W')?.z,zM=chOf(d,'M')?.z,m=$('tf').value;
 if(m=='W')return zW??null;if(m=='M')return zM??null;const a=[zW,zM].filter(v=>v!=null);return a.length?Math.min(...a):null}
function metrics(d){const up=d.tgt?(d.tgt/d.price-1)*100:null,pe=d.fpe>0?d.fpe:(d.tpe>0?d.tpe:null),fin=/Financial/.test(d.sector),
 rev=d.epsRev??d.tgtChg,z=zSel(d),cross=d.kWp!=null&&d.kWp<=d.dWp&&d.kW>d.dW,ch=chOf(d,'M');
 const L=(name,val,pts,max,txt)=>({name,val,pts,max,txt});
 return{up,pe,z,cross,
 F:[L('ROE %',d.roe,lin(d.roe,0,20,8),8,'≥20% เต็ม'),L('EPS growth %',d.eg,lin(d.eg,-20,20,7),7,'≥+20% เต็ม'),
    L('Net margin %',d.pm,lin(d.pm,0,15,4),4,'≥15% เต็ม'),L('D/E %',fin?null:d.de,fin||d.de==null?null:lin(-d.de,-200,-50,6),6,fin?'ไม่ใช้กับกลุ่มการเงิน':'≤50% เต็ม')],
 C:[L('Upside %',up,lin(up,0,30,12),12,'≥30% เต็ม'),L('Rec. mean (1=Strong Buy)',d.rec,d.rec==null?null:lin(-d.rec,-3.5,-1.5,5),5,'≤1.5 เต็ม'),
    L('จำนวนนักวิเคราะห์',d.nAn,lin(d.nAn,0,10,3),3,'≥10 เต็ม'),L(d.epsRev!=null?'EPS revision 90d %':'Target เปลี่ยน vs ครั้งก่อน %',rev,lin(rev,-5,5,5),5,'≥+5% เต็ม')],
 V:[L('P/E',pe,pe==null?null:lin(-pe,-25,-8,10),10,'≤8 เต็ม'),L('P/BV',d.pbv,d.pbv==null||d.pbv<=0?null:lin(-d.pbv,-4,-1,5),5,'≤1 เต็ม'),
    L('Dividend yield %',d.dy,lin(d.dy,0,6,5),5,'≥6% เต็ม')],
 T:[L('LEOJEZ z (SD)',z,z==null?null:(z<=-2.5?10:z<=-2?8:z<=-1?5:z<=0?2:0),10,'≤−2.5 = 10, ≤−2 = 8, ≤−1 = 5'),
    L('Stochastic W %K/%D',d.kW,d.kW==null?null:Math.min(5,(d.kW<20?3:d.kW<30?2:d.kW<50?1:0)+(cross?2:0)),5,'%K<20 +3, ตัดขึ้น +2'),
    L('RSI W',d.rsiW,d.rsiW==null?null:Math.min(5,(d.rsiW<30?3:d.rsiW<40?2:d.rsiW<50?1:0)+(d.rsiW>d.rsiWp?2:0)),5,'<30 +3, กำลังขึ้น +2'),
    L('Trend M / แท่ง W / Volume',ch?.trend,ch==null?null:(ch.trend>0?2:0)+(d.upWk?1:0)+(d.upWk&&d.volR>=1.2?2:0),5,'เทรนด์รายเดือนขึ้น +2, ปิดเขียว +1, วอลุ่ม≥1.2x +2')],
 R:[L('มูลค่าซื้อขาย ล้านบาท/วัน',d.turn,d.turn==null?null:(d.turn>=100?3:d.turn>=20?2:d.turn>=5?1:0),3,'≥100 = 3'),
    L('ความผันผวน %/ปี',d.vola,d.vola==null?null:(d.vola<=25?2:d.vola<=40?1:0),2,'≤25% = 2')]}}
function score(d){const m=metrics(d),W={F:+$('wF').value||0,C:+$('wC').value||0,V:+$('wV').value||0,T:+$('wT').value||0,R:+$('wR').value||0};
 let tot=0,ws=0,cov=0,cs={};for(const k of 'FCVTR'){const a=m[k].filter(x=>x.pts!=null);const mx=a.reduce((s,x)=>s+x.max,0);cov+=mx;
  if(mx){cs[k]=a.reduce((s,x)=>s+x.pts,0)/mx*W[k];tot+=cs[k];ws+=W[k]}else cs[k]=null}
 const T=ws?tot/ws*100:0,qw=['F','C','V'].filter(k=>cs[k]!=null),q=qw.length?qw.reduce((s,k)=>s+cs[k],0)/qw.reduce((s,k)=>s+W[k],0):0;
 const rv=m.cross||(d.rsiW!=null&&d.rsiW>d.rsiWp&&d.rsiW<50),z=m.z;
 let sg=['Neutral','s5'];if(T<45)sg=['Avoid','s4'];
 if(q>=.6&&z!=null&&z>-1)sg=['Watch: รอย่อ','s3'];if(q>=.6&&z!=null&&z<=-2&&!rv)sg=['Watch: รอกลับตัว','s2'];
 if(T>=65&&z!=null&&z<=-2&&rv)sg=['Buy candidate','s1'];
 return{...d,m,cs,tot:T,cov:cov,q,rv,z,sig:sg}}
const col=v=>v>=75?'#1a7f37':v>=60?'#3a6e1f':v>=45?'#6e5a0e':'#6e1d1d';
const zc=z=>z==null?'<span class="chip mu">–</span>':`<span class="chip" style="background:${z<=-2.5?'#7d1a1a':z<=-2?'#a0401a':z<=-1?'#6e5a0e':z<=1?'#21262d':'#0c2d4f'}">${z>0?'+':''}${z.toFixed(2)}</span>`;
const mb=(v,w)=>v==null?'<small>N/A</small>':`<span class="mb" title="${v.toFixed(1)}/${w}"><i style="width:${v/w*100}%"></i></span>`;
const hit=(d,q)=>!q||(d.s+' '+d.name).toUpperCase().includes(q);
function data(){const q=$('q').value.trim().toUpperCase(),sec=$('sec').value,mt=+$('minT').value||0;   // เฉพาะหุ้น (ไม่รวมดัชนี/สินทรัพย์)
 return D.filter(d=>d.kind=='stock').map(score).filter(d=>hit(d,q)&&(!sec||d.sector==sec)&&(d.turn==null||d.turn>=mt)&&(!$('b2').checked||(d.z!=null&&d.z<=-2)))}
function perfRows(){const q=$('q').value.trim().toUpperCase(),sec=$('sec').value,mt=+$('minT').value||0,pg=$('pg').value;
 return D.filter(d=>{if(pg&&d.grp!=pg)return false;if(!hit(d,q))return false;
  if(d.kind=='stock'){if(sec&&d.sector!=sec)return false;if(d.turn!=null&&d.turn<mt)return false}else if(sec)return false;
  const z=zSel(d);return!($('b2').checked&&!(z!=null&&z<=-2))}).map(d=>({...d,z:zSel(d)}))}
function sortBy(a){const g=d=>{const v=sortK.split('.').reduce((o,k)=>o?.[k],d);return v==null?-1e9*sortDir*-1:v};return a.sort((x,y)=>{const A=g(x),B=g(y);return(A>B?1:A<B?-1:0)*sortDir})}
function th(k,t){return`<th data-k="${k}">${t}${sortK==k?(sortDir<0?' ▼':' ▲'):''}</th>`}
function bindGo(sel){document.querySelectorAll(sel).forEach(t=>t.onclick=()=>{$('ds').value=t.dataset.s;go('det')})}

// ================= Picks =================
function pkCard(p,i){const cfg=PK_.cfg,rk=['🥇','🥈','🥉','④','⑤'][i]||(i+1);
 const bars='FCVTR'.split('').map(k=>`<div style="text-align:center"><small>${k}</small><br>${mb(p.cs[k],cfg.W[k])}</div>`).join('');
 return`<div class="pc${p.relaxed?' rx':''}" data-s="${ea(p.s)}"><div class="ph"><div><span class="rk">${rk}</span> <b style="font-size:17px">${esc(p.s)}</b><br><small>${esc(p.name)} · ${esc(p.sector)}</small></div><div class="tot" style="background:${col(p.score)}">${p.score.toFixed(0)}</div></div>
 <div>${p.relaxed?'<span class="sig s2">ผ่อนเกณฑ์ −1.5 SD</span>':'<span class="sig s4">หลุด −2 SD</span>'} ${p.rv?'<span class="sig s1">✔ กลับตัว</span>':'<span class="sig s5">ยังไม่กลับตัว</span>'} <span class="chip" style="background:#21262d">ราคา ${f(p.price,2)}</span></div>
 <ul>${p.reasons.map(t=>`<li>${esc(t)}</li>`).join('')}</ul>${p.cautions.length?`<ul class="cw">${p.cautions.map(t=>`<li>⚠ ${esc(t)}</li>`).join('')}</ul>`:''}
 <div style="display:grid;grid-template-columns:repeat(5,1fr);gap:4px;margin-top:auto">${bars}</div></div>`}
function pkBlock(B,icon,title){const cfg=PK_.cfg,ex=Object.entries(B.excl||{}).filter(([k,v])=>v>0).map(([k,v])=>`${k} ${v}`).join(' · ');
 let h=`<div class="ptitle"><h2>${icon} ${title}</h2><span class="pill">${esc(B.label)}</span>${B.range?`<span class="pill">${esc(B.range)}</span>`:''}<small>ข้อมูลปิด ณ ${esc(PK_.asof_th)}</small></div>`;
 h+=`<div class="note" style="margin-bottom:8px">หุ้นที่หลุด −2 SD ${B.n_strict} ตัว · อยู่ช่วง −2 ถึง −1.5 SD อีก ${B.n_relax} ตัว → ผ่านเกณฑ์ ${B.n_ok} ตัว${ex?' · ตัดสิทธิ์: '+ex:''}</div>`;
 if(!B.picks.length)return h+'<div class="pn">ไม่มีหุ้นผ่านเกณฑ์รอบนี้ — รอดีกว่าฝืนเลือก</div>';
 h+=`<div class="pk">${B.picks.map(pkCard).join('')}</div>`;
 const nr=B.picks.filter(p=>p.relaxed).length;
 if(B.picks.length<cfg.n)h+=`<div class="note" style="margin-top:6px">ได้เพียง ${B.picks.length} ตัว — ไม่ฝืนเติมให้ครบ ${cfg.n}</div>`;
 if(nr)h+=`<div class="note" style="margin-top:6px">⚠ ${nr} ตัว (กรอบประ) เป็นการผ่อนเกณฑ์จาก −2 SD เป็น −1.5 SD เพราะตัวที่หลุด −2 SD จริงและผ่านเกณฑ์มีไม่ครบ ${cfg.n}</div>`;
 return h}
function assetStrip(){const L=D.filter(d=>d.kind=='asset').map(d=>{const zw=minZ(d,'W'),zm=minZ(d,'M');return{d,zw,zm,z:Math.min(zw==null?99:zw,zm==null?99:zm)}}).filter(x=>x.z<=-2).sort((a,b)=>a.z-b.z);
 const h=`<div class="ptitle"><h2>🌍 ดัชนี/สินทรัพย์ที่หลุด −2 SD</h2><small>ไม่มีคะแนน F/C/V · ดูเฉพาะเทคนิค (z ต่ำสุดจาก length 32 และ 64)</small></div>`;
 if(!L.length)return h+'<div class="pn">ตอนนี้ไม่มีดัชนี/สินทรัพย์ใดหลุด −2 SD</div>';
 return h+'<div class="wrap"><table><tr><th>ชื่อ</th><th>กลุ่ม</th><th>ราคา</th><th>z W</th><th>z M</th><th>RSI W</th><th>Stoch W</th><th>1M</th><th>YTD</th></tr>'+L.map(x=>{const d=x.d;return`<tr class="cl" data-s="${ea(d.s)}"><td><b>${esc(d.s)}</b><br><small>${esc(d.name)}</small></td><td><small>${esc(d.grp)}</small></td><td class="num">${f(d.price,2)}</td><td>${zc(x.zw)}</td><td>${zc(x.zm)}</td><td class="num">${f(d.rsiW,0)}</td><td class="num">${f(d.kW,0)}/${f(d.dW,0)}</td>${pc(d.perf?.['1M'],'1M')}${pc(d.perf?.YTD,'YTD')}</tr>`}).join('')+'</table></div>'}
function histTable(typ,title){const H=(PK_.hist||{})[typ]||[];
 const h=`<div class="ptitle"><h3 style="margin:0">📈 ผลของ ${title} ย้อนหลัง</h3><small>ราคาปิดวันที่ประกาศ pick ครั้งแรกของช่วงนั้น → ราคาล่าสุด · เฉลี่ยเท่ากันทุกตัว · ไม่รวมปันผล</small></div>`;
 if(!H.length)return h+'<div class="pn mu">ยังไม่มีประวัติ — เริ่มสะสมตั้งแต่รอบนี้ และจะเห็นผลเมื่อสคริปต์รันรอบถัดไป</div>';
 const c=v=>v==null?'mu':v>=0?'g':'r';
 return h+'<div class="wrap"><table><tr><th>ช่วง</th><th>ประกาศเมื่อ</th><th>Pick (ผลตอบแทนถึงตอนนี้)</th><th>เฉลี่ย</th><th>SET Index</th><th>ส่วนต่าง</th></tr>'+H.map(r=>`<tr><td><b>${esc(r.label)}</b>${r.cur?' <span class="sig s3">ปัจจุบัน</span>':''}</td><td>${esc(r.first_th)}</td><td>${r.picks.map(p=>`<span class="chip" style="background:#21262d;margin:1px">${esc(p.s)}${p.relaxed?'*':''} <b class="${c(p.ret)}">${fp(p.ret)}</b></span>`).join('')}</td><td class="num"><b class="${c(r.avg)}">${fp(r.avg)}</b></td><td class="num">${fp(r.bench)}</td><td class="num"><b class="${c(r.excess)}">${fp(r.excess)}</b></td></tr>`).join('')+'</table></div><div class="note">* = ผ่อนเกณฑ์ −1.5 SD</div>'}
function renderPicks(){const el=$('picks');
 if(!PK_||!PK_.week){el.innerHTML='<div class="pn">ไม่มีข้อมูล Picks</div>';return}
 const c=PK_.cfg;
 el.innerHTML=`<div class="note">Pick = หุ้นที่ผ่านเกณฑ์ของระบบ ไม่ใช่คำแนะนำให้ซื้อ · ตรวจกราฟ ข่าว และงบก่อนตัดสินใจ · คลิกการ์ดเพื่อดูรายละเอียด</div>`+
  pkBlock(PK_.week,'⭐','Pick of the Week')+pkBlock(PK_.month,'🌙','Pick of the Month')+assetStrip()+histTable('W','Pick of the Week')+histTable('M','Pick of the Month')+
  `<details style="margin-top:16px"><summary class="mu" style="cursor:pointer">เกณฑ์ของ Pick</summary><ul class="note" style="line-height:1.7">
  <li>เฉพาะหุ้น · ราคาต่ำกว่าเส้น −2 SD ของ LEOJEZ (ใช้ z ต่ำสุดระหว่าง length 32 และ 64) · แถว Week ดูกราฟ Weekly, แถว Month ดูกราฟ Monthly</li>
  <li>ถ้าหุ้นที่หลุด −2 SD และผ่านเกณฑ์มีไม่ครบ ${c.n} ตัว ผ่อนเป็น −1.5 SD และติดป้าย “ผ่อนเกณฑ์” (กรอบประ) · ถ้ายังไม่ครบ แสดงเท่าที่มี ไม่ฝืนเติม</li>
  <li>ตัดสิทธิ์ถ้า: ซื้อขายเฉลี่ยน้อยกว่า ${c.min_turn} ล้านบาท/วัน · ข้อมูลครบน้อยกว่า ${c.min_cov}% · ไม่มี consensus (ไม่มีเป้าราคา หรือนักวิเคราะห์น้อยกว่า ${c.min_analysts} คน) · กำไรสุทธิย้อนหลังติดลบหรือไม่มีข้อมูลกำไร · คะแนนรวมต่ำกว่า ${c.min_score}</li>
  <li>คะแนนรวมใช้สูตรเดียวกับแท็บ Ranking แต่ใช้น้ำหนักคงที่ F${c.W.F}/C${c.W.C}/V${c.W.V}/T${c.W.T}/R${c.W.R} ไม่ตามช่องน้ำหนักในแท็บอื่น · เรียงตามคะแนน โดยตัวที่หลุด −2 SD จริงมาก่อนตัวที่ผ่อนเกณฑ์</li>
  <li>ป้าย “กลับตัว” = Stochastic %K ตัดขึ้นเหนือ %D หรือ RSI กำลังขึ้นจากต่ำกว่า 50 (Weekly สำหรับแถว Week, Monthly สำหรับแถว Month) ใช้เป็นข้อมูลประกอบ ไม่ได้เป็นเงื่อนไขตัดสิทธิ์</li>
  <li>ประวัติเก็บจากทุกรอบที่สคริปต์รัน (ไฟล์ picks_history.csv) ผลตอบแทนคิดจากราคาปิดวันที่ประกาศครั้งแรกของสัปดาห์/เดือนนั้น</li></ul></details>`;
 bindGo('#picks [data-s]')}

function render(){
 if(tab=='picks'){$('cards').innerHTML='';renderPicks();return}
 const all=data(),W={F:+$('wF').value,C:+$('wC').value,V:+$('wV').value,T:+$('wT').value,R:+$('wR').value};
 const nS=D.filter(d=>d.kind=='stock').length;
 if(tab=='perf'){const pr=perfRows(),m=k=>med(pr.map(d=>d.perf?.[k])),pos=pr.filter(d=>d.perf?.YTD>0).length;
  $('cards').innerHTML=`<div class="card"><small>แสดง (จาก ${D.length})</small><b>${pr.length}</b></div><div class="card"><small>ค่ากลาง 1M</small><b>${fp(m('1M'))}</b></div><div class="card"><small>ค่ากลาง YTD</small><b>${fp(m('YTD'))}</b></div><div class="card"><small>ค่ากลาง 1Y</small><b>${fp(m('1Y'))}</b></div><div class="card"><small>ราคาบวกใน YTD</small><b class="g">${pos}</b></div>`;
  const P=sortBy(pr);
  $('perfTable').innerHTML=`<table><tr><th>#</th>${th('s','ชื่อ')}${th('grp','กลุ่ม')}${th('price','ราคา')}${PK.map(k=>th('perf.'+k,k)).join('')}${th('perf.hi52','จาก High 52W')}${th('perf.pos52','ช่วง 52W (ต่ำ→สูง)')}${th('z','z LEOJEZ')}</tr>`+
  P.map((d,i)=>`<tr class="cl" data-s="${ea(d.s)}"><td>${i+1}</td><td><b>${esc(d.s)}</b><br><small>${esc(d.name)}</small></td><td><small>${esc(d.grp)}</small></td><td class="num">${f(d.price,2)}</td>${PK.map(k=>pc(d.perf?.[k],k)).join('')}
  <td class="num ${d.perf?.hi52<-20?'r':''}">${fp(d.perf?.hi52)}</td><td>${d.perf?.pos52==null?'<small>N/A</small>':mb(d.perf.pos52*100,100)}</td><td>${zc(d.z)}</td></tr>`).join('')+'</table>'}
 else{
 const c=s=>all.filter(d=>d.sig[0].startsWith(s)).length,b2=all.filter(d=>d.z!=null&&d.z<=-2).length;
 $('cards').innerHTML=`<div class="card"><small>หุ้นที่แสดง (จาก ${nS})</small><b>${all.length}</b></div><div class="card"><small>ต่ำกว่า −2 SD</small><b style="color:var(--o)">${b2}</b></div>
 <div class="card"><small>Buy candidate</small><b class="g">${c('Buy')}</b></div><div class="card"><small>Watch: รอกลับตัว</small><b style="color:var(--y)">${c('Watch: รอก')}</b></div>
 <div class="card"><small>Watch: รอย่อ</small><b style="color:var(--b)">${c('Watch: รอย')}</b></div><div class="card"><small>Avoid</small><b class="r">${c('Avoid')}</b></div>`}
 const a=sortBy(all),L=$('len').value;
 if(tab=='rank')$('rank').innerHTML=`<table><tr><th>#</th>${th('s','หุ้น')}${th('price','ราคา')}${th('tot','คะแนนรวม')}${th('cs.F','F '+W.F)}${th('cs.C','C '+W.C)}${th('cs.V','V '+W.V)}${th('cs.T','T '+W.T)}${th('cs.R','R '+W.R)}${th('m.up','Upside')}${th('m.pe','P/E')}${th('z','z ที่เลือก')}${th('rsiW','RSI W')}${th('kW','Stoch W')}${th('perf.1M','1M')}${th('perf.YTD','YTD')}${th('perf.1Y','1Y')}${th('cov','ข้อมูล')}<th>สัญญาณ</th></tr>`+
 a.map((d,i)=>`<tr class="cl" data-s="${ea(d.s)}"><td>${i+1}</td><td><b>${esc(d.s)}</b><br><small>${esc(d.sector)}</small></td><td class="num">${f(d.price,2)}</td>
 <td><div class="tot" style="background:${col(d.tot)}">${d.tot.toFixed(0)}</div></td>${'FCVTR'.split('').map(k=>`<td>${mb(d.cs[k],W[k])}</td>`).join('')}
 <td class="num ${d.m.up>0?'g':'r'}">${d.m.up==null?'–':(d.m.up>0?'+':'')+d.m.up.toFixed(0)+'%'}</td><td class="num">${f(d.m.pe)}</td><td>${zc(d.z)}</td>
 <td class="num">${f(d.rsiW,0)}</td><td class="num">${f(d.kW,0)}/${f(d.dW,0)}${d.m.cross?' <span class="g">↑</span>':''}</td>${pc(d.perf?.['1M'],'1M')}${pc(d.perf?.YTD,'YTD')}${pc(d.perf?.['1Y'],'1Y')}<td class="num"><small>${d.cov.toFixed(0)}%</small></td><td><span class="sig ${d.sig[1]}">${d.sig[0]}</span></td></tr>`).join('')+'</table>';
 if(tab=='watch'){const w=sortBy(all.filter(d=>d.z!=null&&d.z<=-1));
  $('watch').innerHTML=`<p class="mu">หุ้นที่ราคาต่ำกว่า −1 SD (ตาม Timeframe ที่เลือก) · ระยะห่าง = ราคาปัจจุบันเทียบเส้น −2 SD (ติดลบ = หลุดเส้นแล้ว) · Length ${L}</p><table><tr>${th('s','หุ้น')}${th('price','ราคา')}${th('z','z ที่เลือก')}<th>W32</th><th>W64</th><th>M32</th><th>M64</th><th>−2SD W</th><th>ห่าง W</th><th>−2SD M</th><th>ห่าง M</th>${th('rsiW','RSI W')}${th('kW','Stoch W')}<th>กลับตัว?</th>${th('q','คุณภาพ F+C+V')}${th('tot','คะแนนรวม')}<th>สัญญาณ</th></tr>`+
  w.map(d=>{const cw=chOf(d,'W'),cm=chOf(d,'M'),lw=cw?cw.mid-2*cw.std:null,lm=cm?cm.mid-2*cm.std:null,ds=l=>l==null?'–':((d.price/l-1)*100).toFixed(1)+'%';
  return`<tr class="cl" data-s="${ea(d.s)}"><td><b>${esc(d.s)}</b></td><td class="num">${f(d.price,2)}</td><td>${zc(d.z)}</td>${['W32','W64','M32','M64'].map(k=>`<td>${zc(d.ch[k]?.z)}</td>`).join('')}
  <td class="num">${f(lw,2)}</td><td class="num">${ds(lw)}</td><td class="num">${f(lm,2)}</td><td class="num">${ds(lm)}</td><td class="num">${f(d.rsiW,0)}</td><td class="num">${f(d.kW,0)}/${f(d.dW,0)}</td>
  <td>${d.rv?'<span class="g">✔ มีสัญญาณ</span>':'<span class="mu">ยังไม่มี</span>'}</td><td class="num">${(d.q*100).toFixed(0)}%</td><td><div class="tot" style="background:${col(d.tot)}">${d.tot.toFixed(0)}</div></td><td><span class="sig ${d.sig[1]}">${d.sig[0]}</span></td></tr>`}).join('')+'</table>'}
 if(tab=='cons')$('cons').innerHTML=`<p class="mu">Consensus จาก Yahoo Finance · Revision = EPS ปีหน้าเทียบ 90 วันก่อน (ถ้ามี) หรือเป้าราคาเทียบการรันครั้งก่อน ≥25 วัน</p><table><tr>${th('s','หุ้น')}${th('price','ราคา')}${th('tgt','เป้าเฉลี่ย')}${th('tgtHi','สูงสุด')}${th('tgtLo','ต่ำสุด')}${th('m.up','Upside')}${th('nAn','นักวิเคราะห์')}${th('rec','Rec mean')}${th('epsRev','EPS rev 90d')}${th('tgtChg','เป้าเปลี่ยน')}${th('feps','Fwd EPS')}${th('fpe','Fwd P/E')}${th('cs.C','คะแนน C')}</tr>`+
  a.map(d=>`<tr class="cl" data-s="${ea(d.s)}"><td><b>${esc(d.s)}</b></td><td class="num">${f(d.price,2)}</td><td class="num">${f(d.tgt,2)}</td><td class="num">${f(d.tgtHi,2)}</td><td class="num">${f(d.tgtLo,2)}</td>
  <td class="num ${d.m.up>0?'g':'r'}">${d.m.up==null?'–':d.m.up.toFixed(1)+'%'}</td><td class="num">${f(d.nAn,0)}</td><td class="num">${f(d.rec,2)} <small>${esc(d.recKey||'')}</small></td>
  <td class="num ${d.epsRev>0?'g':d.epsRev<0?'r':''}">${f(d.epsRev)}</td><td class="num">${f(d.tgtChg)}</td><td class="num">${f(d.feps,2)}</td><td class="num">${f(d.fpe)}</td><td>${mb(d.cs.C,W.C)}</td></tr>`).join('')+'</table>';
 if(tab=='det')detail();
 document.querySelectorAll('th[data-k]').forEach(t=>t.onclick=()=>{const k=t.dataset.k;sortDir=sortK==k?-sortDir:-1;sortK=k;render()});
 bindGo('tr.cl')}
function poly(xs,ys,X,Y,c,w=1.5,dash=''){const p=xs.map((x,i)=>ys[i]==null?null:`${X(x).toFixed(1)},${Y(ys[i]).toFixed(1)}`).filter(Boolean).join(' ');return`<polyline points="${p}" fill="none" stroke="${c}" stroke-width="${w}" ${dash?`stroke-dasharray="${dash}"`:''}/>`}
function detail(){const raw=D.find(x=>x.s==$('ds').value)||D[0],isA=raw.kind=='asset',d=isA?{...raw,z:zSel(raw)}:score(raw),tf=$('dtf').value,mo=tf=='M',n=+$('len').value,ser=mo?d.sM:d.sW,dts=mo?d.dM_:d.dW_,ch=d.ch[tf+n];
 const N=Math.min(ser.length,n+25),s=ser.slice(-N),dd=dts.slice(-N),xs=s.map((_,i)=>i),Wd=760,H=300,P=44,PW=Wd-P-60,hh=90;
 const lines=[];if(ch){const st=N-n;[[0,'#f0883e','6 4'],[1,'#58a6ff','5 4'],[2,'#3fb950','5 4'],[-1,'#f0883e','5 4'],[-2,'#f85149','5 4'],[-2.5,'#ff7b72','2 3']].forEach(([k,c,da])=>{
  const ys=xs.map(i=>i<st?null:ch.mid+ch.slope*(N-1-i)+k*ch.std);lines.push([ys,c,da,k])})}
 const all=s.concat(...lines.map(l=>l[0])).filter(v=>v!=null),mn=Math.min(...all),mx=Math.max(...all),X=i=>P+i/(N-1)*PW,Y=v=>10+(mx-v)/(mx-mn||1)*(H-30),Yo=v=>5+(100-v)/100*(hh-10);
 const cur=(k)=>`<line class="xh" y1="0" y2="${k}" stroke="#8b949e" stroke-dasharray="2 2" style="display:none"/>`,ov=h=>`<rect class="ov" x="${P}" y="0" width="${PW}" height="${h}" fill="transparent"/>`;
 let g=`<svg viewBox="0 0 ${Wd} ${H}" width="100%">`;for(let k=0;k<=4;k++){const v=mn+(mx-mn)*k/4;g+=`<line x1="${P}" x2="${Wd-60}" y1="${Y(v)}" y2="${Y(v)}" stroke="#21262d"/><text x="2" y="${Y(v)+4}">${v.toFixed(2)}</text>`}
 lines.forEach(([ys,c,da,k])=>{g+=poly(xs,ys,X,Y,c,1.2,da);const lv=ys[N-1];g+=`<text x="${Wd-56}" y="${Y(lv)+4}" style="fill:${c}">${k>0?'+':''}${k} ${lv.toFixed(2)}</text>`});
 g+=poly(xs,s,X,Y,'#e6edf3',2)+`<text x="${P}" y="${H-2}">${dstr(dd[0],mo)}</text><text x="${Wd-140}" y="${H-2}">${dstr(dd[N-1],mo)}</text>`+cur(H-14)+`<circle class="dt" data-k="p" r="3.5" fill="#e6edf3" style="display:none"/>`+ov(H)+'</svg>';
 let o='',rr=null,kk=null,dl=null;
 if(!mo){rr=d.rW.slice(-N);kk=d.kWs.slice(-N);dl=d.dWs.slice(-N);
  const pane=(t,arr,dots)=>`<svg viewBox="0 0 ${Wd} ${hh}" width="100%"><text x="2" y="12">${t}</text>${[20,30,70,80].map(v=>`<line x1="${P}" x2="${Wd-60}" y1="${Yo(v)}" y2="${Yo(v)}" stroke="#30363d" stroke-dasharray="3 3"/>`).join('')}${arr.map(([a,c])=>poly(xs,a,X,Yo,c,1.5)).join('')}${cur(hh)}${dots.map(([k,c])=>`<circle class="dt" data-k="${k}" r="3.5" fill="${c}" style="display:none"/>`).join('')}${ov(hh)}</svg>`;
  o=pane('RSI 14',[[rr,'#d2a8ff']],[['r','#d2a8ff']])+pane('Stoch 14,3,3  (%K น้ำเงิน · %D ส้ม)',[[kk,'#58a6ff'],[dl,'#f0883e']],[['k','#58a6ff'],['d','#f0883e']])}
 const pf=d.perf||{},strip='<div class="pstrip">'+PK.map(k=>`<span class="chip" style="background:#21262d">${k} <b class="${pf[k]==null?'mu':pf[k]>=0?'g':'r'}">${fp(pf[k])}</b></span>`).join('')+`<span class="chip" style="background:#21262d">จาก High 52W <b class="${pf.hi52<-20?'r':''}">${fp(pf.hi52)}</b></span></div>`;
 $('chart').innerHTML=`<h3 style="margin:0">${esc(d.s)} <small>${esc(d.name)} · ${esc(d.sector)}</small></h3><div class="mu">ราคา ${f(d.price,2)} · ${mo?'Monthly':'Weekly'} length ${n} · z = ${ch?f(ch.z,2):'–'} SD · Pearson R ${ch?f(ch.r,2):'–'} · เทรนด์ ${ch?f(ch.trend,2):'–'}%/แท่ง</div>`+strip+(ch?'':'<p class="r">ข้อมูลไม่พอสำหรับ length นี้</p>')+g+o+'<div id="tip" class="tip"></div>';
 // ---- hover / touch: crosshair ทุกกราฟ + tooltip ----
 const root=$('chart'),tip=$('tip');
 const tipHTML=i=>{const r=(l,v,c)=>`<tr><td style="color:${c||'#8b949e'}">${l}</td><td>${v}</td></tr>`,age=N-1-i;
  let h=`<b>${dstr(dd[i],mo)}</b> <small>${mo?'รายเดือน':'รายสัปดาห์'}</small><table>`+r('ราคาปิด',f(s[i],2),'#e6edf3');
  if(ch){lines.forEach(([ys,c,da,k])=>{h+=r(k==0?'เส้นกลาง':(k>0?'+':'')+k+' SD',f(ys[i],2),c)});const mid=ch.mid+ch.slope*age;h+=r('z (เทียบช่องปัจจุบัน)',f((s[i]-mid)/ch.std,2),'#8b949e')}
  if(rr){h+=r('RSI 14',f(rr[i],1),'#d2a8ff')+r('Stoch %K',f(kk[i],1),'#58a6ff')+r('Stoch %D',f(dl[i],1),'#f0883e')}
  return h+'</table>'};
 const mark=i=>{const x=X(i),vals={p:s[i],r:rr&&rr[i],k:kk&&kk[i],d:dl&&dl[i]};
  root.querySelectorAll('.xh').forEach(l=>{l.setAttribute('x1',x);l.setAttribute('x2',x);l.style.display=''});
  root.querySelectorAll('.dt').forEach(c=>{const k=c.dataset.k,v=vals[k];if(v==null){c.style.display='none';return}c.setAttribute('cx',x);c.setAttribute('cy',k=='p'?Y(v):Yo(v));c.style.display=''})};
 const unmark=()=>{root.querySelectorAll('.xh,.dt').forEach(e=>e.style.display='none');tip.style.display='none'};
 const move=e=>{const rc=e.currentTarget.ownerSVGElement.getBoundingClientRect(),vx=(e.clientX-rc.left)/rc.width*Wd;let i=Math.round((vx-P)/PW*(N-1));i=Math.max(0,Math.min(N-1,i));
  mark(i);tip.innerHTML=tipHTML(i);tip.style.display='block';const cb=root.getBoundingClientRect(),w=tip.offsetWidth||170;
  let lx=e.clientX-cb.left+16;if(lx+w>cb.width)lx=e.clientX-cb.left-w-16;tip.style.left=Math.max(0,lx)+'px';tip.style.top=Math.max(0,e.clientY-cb.top-20)+'px'};
 root.querySelectorAll('.ov').forEach(el=>{el.addEventListener('pointermove',move);el.addEventListener('pointerdown',move);el.addEventListener('pointerleave',unmark)});
 if(isA){const row=(k,v)=>`<tr><td>${k}</td><td class="num">${v}</td></tr>`,lv=(c)=>c?c.mid-2*c.std:null,dist=(c)=>{const l=lv(c);return l?((d.price/l-1)*100).toFixed(1)+'%':'–'};
  $('brk').innerHTML=`<h4 style="margin:0 0 6px">${esc(d.grp)}</h4><p class="mu" style="margin:0 0 8px">ดัชนี/สินทรัพย์ไม่มีคะแนน F/C/V/R แสดงเฉพาะ LEOJEZ, RSI, Stochastic และผลตอบแทน</p><table>`+
   row('z W32',zc(d.ch.W32?.z))+row('z W64',zc(d.ch.W64?.z))+row('z M32',zc(d.ch.M32?.z))+row('z M64',zc(d.ch.M64?.z))+
   row('−2SD Weekly ('+n+')',f(lv(d.ch['W'+n]),2)+' · ห่าง '+dist(d.ch['W'+n]))+row('−2SD Monthly ('+n+')',f(lv(d.ch['M'+n]),2)+' · ห่าง '+dist(d.ch['M'+n]))+
   row('RSI Weekly',f(d.rsiW,1))+row('Stoch Weekly %K/%D',f(d.kW,1)+' / '+f(d.dW,1))+row('RSI Monthly',f(d.rsiM,1))+'</table>';return}
 const W={F:+$('wF').value,C:+$('wC').value,V:+$('wV').value,T:+$('wT').value,R:+$('wR').value},nm={F:'Fundamental',C:'Consensus',V:'Valuation',T:'Technical',R:'Risk/Liquidity'};
 $('brk').innerHTML=`<div style="display:flex;gap:10px;align-items:center"><div class="tot" style="background:${col(d.tot)};font-size:28px;width:80px">${d.tot.toFixed(0)}</div><div><span class="sig ${d.sig[1]}">${d.sig[0]}</span><br><small>ข้อมูลครบ ${d.cov.toFixed(0)}% · คุณภาพ F+C+V ${(d.q*100).toFixed(0)}%</small></div></div>`+
 'FCVTR'.split('').map(k=>`<h4 style="margin:12px 0 4px">${nm[k]} <span class="mu">${d.cs[k]==null?'N/A':d.cs[k].toFixed(1)+' / '+W[k]}</span></h4><table>`+d.m[k].map(x=>`<tr><td>${x.name}<br><small>${x.txt}</small></td><td class="num">${x.val==null?'N/A':f(x.val,2)}</td><td class="num">${x.pts==null?'<small>ข้าม</small>':x.pts.toFixed(1)+'/'+x.max}</td></tr>`).join('')+'</table>').join('')}
function go(t){tab=t;document.querySelectorAll('.tabs button').forEach(b=>b.classList.toggle('on',b.dataset.t==t));['picks','rank','watch','cons','perf','det'].forEach(x=>$(x).classList.toggle('hide',x!=t));
 $('bar').classList.toggle('hide',t=='picks');
 if(t=='watch'&&sortK=='tot'){sortK='z';sortDir=1}if(t=='perf'&&(sortK=='tot'||sortK=='z')){sortK='perf.YTD';sortDir=-1}render()}
const hasA=D.some(d=>d.kind=='asset');if(!hasA)$('hA').style.display='none';
[...new Set(D.filter(d=>d.kind=='stock').map(d=>d.sector))].sort().forEach(s=>$('sec').add(new Option(s,s)));
$('pg').add(new Option('ทั้งหมด',''));[...new Set(D.map(d=>d.grp))].forEach(g=>$('pg').add(new Option(g,g)));
[...D].sort((a,b)=>(a.kind=='asset'?0:1)-(b.kind=='asset'?0:1)||a.s.localeCompare(b.s)).forEach(d=>$('ds').add(new Option(d.kind=='asset'?d.s+' · '+d.name:d.s,d.s)));
document.querySelectorAll('.tabs button').forEach(b=>b.onclick=()=>go(b.dataset.t));
['len','tf','wF','wC','wV','wT','wR','minT','sec','q','b2','ds','dtf','pg'].forEach(i=>{$(i).oninput=render;$(i).onchange=render});
go('picks');
</script></html>
"""

# ---------------- เริ่ม ----------------
ASSETS = load_assets()
stock_set = set(UNIVERSE)
ASSETS = [((lab + "-IDX") if lab.upper() in stock_set else lab, ysym, nm, grp) for lab, ysym, nm, grp in ASSETS]
ITEMS = [(lab, ysym, "asset", nm, grp) for lab, ysym, nm, grp in ASSETS] + \
        [(s, s + ".BK", "stock", "", STOCK_GROUP) for s in UNIVERSE]
asset_labels = {a[0] for a in ASSETS}
print("yfinance", yf.__version__, f"| หุ้น {len(UNIVERSE)} ตัว + ดัชนี/สินทรัพย์ {len(ASSETS)} รายการ")
if yf.Ticker("PTT.BK").history(period="5d").empty:
    sys.exit("ดึงข้อมูล PTT.BK ไม่ได้ -> ตรวจเน็ต/ proxy / เวอร์ชัน yfinance")

hist_file = "consensus_history.csv"
hist = pd.read_csv(hist_file) if os.path.exists(hist_file) else pd.DataFrame(columns=["date", "s", "target", "feps"])
today = dt.date.today().isoformat()
rows, snaps, failed, last_days = [], [], [], []

for idx, (s, ysym, kind, aname, grp) in enumerate(ITEMS, 1):
    try:
        isstock = kind == "stock"
        t = yf.Ticker(ysym)
        W, M = bars(t, "1wk"), bars(t, "1mo")
        Dd = t.history(period="6y", auto_adjust=False)
        if W.empty or Dd.empty or len(W) < 20:
            failed.append(s); print(f"no data {s} [{ysym}] ({idx}/{len(ITEMS)})"); continue
        px = px_series(Dd)
        price = float(px.iloc[-1])
        if isstock:
            last_days.append(px.index[-1].date())
        info = {}
        if isstock:
            try: info = t.info or {}
            except Exception: info = {}
        g = lambda k: nz(info.get(k))

        # --- technical ---
        tech = {}
        for tf, df in (("W", W), ("M", M)):
            for n in LENGTHS:
                ch = leojez(df["Close"].values, n) if len(df) else None
                tech[f"{tf}{n}"] = {k: nz(v) for k, v in ch.items()} if ch else None
        rw = rsi(W["Close"].values)
        kW, dW = stoch(W["Close"].values, W["High"].values, W["Low"].values)
        if len(M) >= 2:
            rm = rsi(M["Close"].values) if len(M) > 2 else np.array([np.nan, np.nan])
            kM, dM = stoch(M["Close"].values, M["High"].values, M["Low"].values)
        else:
            rm = kM = dM = np.array([np.nan, np.nan])
        vol20 = W["Volume"].iloc[-21:-1].mean()
        turn = float((Dd["Close"] * Dd["Volume"]).tail(60).mean() / 1e6) if isstock else None     # ล้านบาท/วัน
        wret = W["Close"].pct_change().tail(52)
        vola = float(wret.std() * math.sqrt(52) * 100) if len(wret) > 10 else None

        dy12, rev, tgt, feps, tgt_chg = None, None, None, None, None
        if isstock:
            # --- อัตราปันผลย้อนหลัง 12 เดือน (คำนวณเอง) ---
            try:
                dv = t.dividends
                if getattr(dv.index, "tz", None) is not None: dv.index = dv.index.tz_localize(None)
                dy12 = float(dv[dv.index > pd.Timestamp.today() - pd.Timedelta(days=365)].sum()) / price * 100
            except Exception:
                pass
            # --- EPS revision (ถ้า Yahoo มี) ---
            try:
                et = t.eps_trend
                if et is not None and len(et):
                    row = et.loc["+1y"] if "+1y" in et.index else et.loc["0y"]
                    cur, old = float(row["current"]), float(row["90daysAgo"])
                    if old and not math.isnan(cur) and not math.isnan(old):
                        rev = (cur / old - 1) * 100
            except Exception:
                pass
            tgt, feps = g("targetMeanPrice"), g("forwardEps")
            # --- เทียบกับ snapshot เก่า (>=25 วัน) ---
            old = hist[(hist.s == s) & (pd.to_datetime(hist.date) <= pd.Timestamp(today) - pd.Timedelta(days=25))]
            if len(old) and tgt and old.target.iloc[-1] == old.target.iloc[-1] and old.target.iloc[-1]:
                tgt_chg = (tgt / float(old.target.iloc[-1]) - 1) * 100
            snaps.append(dict(date=today, s=s, target=tgt, feps=feps))

        n_ser = N_SER
        rows.append(dict(
            s=s, kind=kind, grp=grp, name=(aname if not isstock else info.get("shortName", s)),
            sector=(grp if not isstock else (info.get("sector") or "-")), price=round(price, 2),
            perf=perf(px),
            # consensus
            tgt=tgt, tgtHi=g("targetHighPrice"), tgtLo=g("targetLowPrice"), nAn=g("numberOfAnalystOpinions"),
            rec=g("recommendationMean"), recKey=info.get("recommendationKey"), epsRev=nz(rev, 2), tgtChg=nz(tgt_chg, 2),
            # fundamental / valuation
            roe=nz(g("returnOnEquity") * 100 if g("returnOnEquity") is not None else None, 2),
            eg=nz(g("earningsGrowth") * 100 if g("earningsGrowth") is not None else None, 2),
            rg=nz(g("revenueGrowth") * 100 if g("revenueGrowth") is not None else None, 2),
            pm=nz(g("profitMargins") * 100 if g("profitMargins") is not None else None, 2),
            de=g("debtToEquity"), fpe=g("forwardPE"), tpe=g("trailingPE"), pbv=g("priceToBook"),
            dy=nz(dy12, 2), feps=feps, teps=g("trailingEps"),
            # technical
            ch=tech, rsiW=nz(rw[-1], 2), rsiWp=nz(rw[-2], 2), rsiM=nz(rm[-1], 2), rsiMp=nz(rm[-2], 2),
            kW=nz(kW[-1], 2), dW=nz(dW[-1], 2), kWp=nz(kW[-2], 2), dWp=nz(dW[-2], 2),
            kM=nz(kM[-1], 2), dM=nz(dM[-1], 2), kMp=nz(kM[-2], 2), dMp=nz(dM[-2], 2),
            volR=nz(W["Volume"].iloc[-1] / vol20 if vol20 else None, 2), upWk=bool(W["Close"].iloc[-1] >= W["Close"].iloc[-2]),
            turn=nz(turn, 1), vola=nz(vola, 1),
            # series สำหรับกราฟ (วันที่เก็บเป็นเลขวัน นับจาก 1970-01-01 เพื่อลดขนาดไฟล์)
            sW=[nz(x, 3) for x in W["Close"].values[-n_ser:]], sM=[nz(x, 3) for x in M["Close"].values[-n_ser:]],
            dW_=day_no(W.index[-n_ser:]), dM_=day_no(M.index[-n_ser:]),
            rW=[nz(x, 1) for x in rw[-n_ser:]], kWs=[nz(x, 1) for x in kW[-n_ser:]], dWs=[nz(x, 1) for x in dW[-n_ser:]],
        ))
        print(f"ok {s} ({idx}/{len(ITEMS)})")
        time.sleep(0.3)
    except Exception as e:
        print("ERR", s, repr(e)); failed.append(s)

if not rows:
    sys.exit("ไม่ได้ข้อมูลเลย")

if snaps:
    snap_df = pd.DataFrame(snaps)
    (snap_df if hist.empty else pd.concat([hist, snap_df])).drop_duplicates(["date", "s"], keep="last").to_csv(hist_file, index=False)

# ---------------- Picks ----------------
stock_rows = [r for r in rows if r["kind"] == "stock"]
asof = max(last_days) if last_days else dt.date.today()
PICKS = build_picks(stock_rows, asof)
bench_now = next((r["price"] for r in rows if r["s"] == "SETIDX"), None)
update_picks_history(PICKS, bench_now)
PICKS["hist"] = build_hist({r["s"]: r["price"] for r in stock_rows}, bench_now,
                           {"W": PICKS["week"]["key"], "M": PICKS["month"]["key"]})
for blk, nm in (("week", "Pick of the Week"), ("month", "Pick of the Month")):
    B = PICKS[blk]
    print(f"\n{nm} [{B['label']}] หลุด -2SD {B['n_strict']} ตัว (+{B['n_relax']} ช่วง -2..-1.5) ผ่านเกณฑ์ {B['n_ok']} ตัว ตัดสิทธิ์ {B['excl']}")
    for i, p in enumerate(B["picks"], 1):
        print(f"  {i}. {p['s']:8s} คะแนน {p['score']:.0f}  z {p['z']:.2f}{'  (ผ่อนเกณฑ์)' if p['relaxed'] else ''}")

# ---------------- Excel ----------------
flat = []
for r in rows:
    d = {k: v for k, v in r.items() if k not in ("ch", "perf", "sW", "sM", "dW_", "dM_", "rW", "kWs", "dWs")}
    for k, v in r["perf"].items(): d["perf_" + k] = v
    for key, ch in r["ch"].items():
        if ch:
            d[f"{key}_mid"] = ch["mid"]; d[f"{key}_std"] = ch["std"]; d[f"{key}_z"] = ch["z"]
            for k in DEVS: d[f"{key}_-{k}SD"] = round(ch["mid"] - k * ch["std"], 3)
    flat.append(d)
with pd.ExcelWriter("stock_screener_data.xlsx") as w:
    pd.DataFrame(flat).to_excel(w, sheet_name="data", index=False)
    pd.DataFrame({"failed": failed}).to_excel(w, sheet_name="failed", index=False)

# ---------------- ค่าไว้เทียบ TradingView ----------------
cs, ctf, cn = CHECK
for r in rows:
    if r["s"] == cs:
        ch = r["ch"][("W" if ctf == "1wk" else "M") + str(cn)]
        if ch:
            print(f"\nเทียบ TradingView: {cs} {ctf} length {cn}: กลาง {ch['mid']:.3f}  "
                  + "  ".join(f"-{k}SD {ch['mid'] - k * ch['std']:.3f}" for k in DEVS)
                  + f"  +1SD {ch['mid'] + ch['std']:.3f}  +2SD {ch['mid'] + 2 * ch['std']:.3f}")

n_stock = len(stock_rows)
dumps = lambda o: json.dumps(o, ensure_ascii=False, separators=(",", ":"), default=float)
html = TEMPLATE.replace("__DATA__", dumps(rows)).replace("__PICKS__", dumps(PICKS)) \
               .replace("__N__", str(n_stock)).replace("__NA__", str(len(rows) - n_stock)).replace("__DATE__", today)
open("stock_dashboard.html", "w", encoding="utf-8").write(html)
bad_assets = [f for f in failed if f in asset_labels]
print(f"\nเสร็จ: หุ้น {n_stock} ตัว + ดัชนี/สินทรัพย์ {len(rows) - n_stock} รายการ, ไม่สำเร็จ {len(failed)} {failed[:30]}{'...' if len(failed) > 30 else ''}")
if bad_assets:
    print("ดึงไม่ได้ (ตรวจ Yahoo symbol ใน assets.txt):", bad_assets)
print("-> เปิด stock_dashboard.html")
