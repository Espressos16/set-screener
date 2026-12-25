"""
update_tickers.py  -  อัปเดต tickers.txt เป็นรายชื่อหุ้นทั้งตลาด SET

วิธีใช้ (Anaconda Prompt):
    pip install -U requests pandas lxml xlrd openpyxl
    python update_tickers.py                 # เฉพาะตลาด SET ตัดกองทุน/REIT/ทรัสต์ออก (ค่าเริ่มต้น)
    python update_tickers.py --mai           # รวมตลาด mai ด้วย
    python update_tickers.py --keep-funds    # เก็บกองทุน/REIT/ทรัสต์ไว้ด้วย
    python update_tickers.py --file listedCompanies_th_TH.xls   # ระบุไฟล์ที่โหลดเอง

ลำดับแหล่งข้อมูล (ใช้อันแรกที่ได้รายชื่อเพียงพอ):
  1) ไฟล์ที่คุณโหลดเองจาก SET วางไว้โฟลเดอร์เดียวกัน (ชื่อมีคำว่า listedCompanies)  <- เชื่อถือได้ที่สุด
  2) ไฟล์ "รายชื่อบริษัทจดทะเบียน" (Excel) จากเว็บ SET โดยตรง
  3) API ของเว็บ SET
  4) Yahoo Finance screener (สำรอง, ข้อมูลอาจไม่ครบ)

ถ้าแหล่งออนไลน์ถูกบล็อก ให้โหลดไฟล์เองจาก
  https://www.set.or.th/en/market/information/securities-list/main
  (ลิงก์ "List of SET Listed Companies & Contact Information (Excel)") แล้ววางไว้ข้างสคริปต์นี้
สคริปต์จะไม่เขียนทับ tickers.txt ถ้าได้รายชื่อน้อยผิดปกติ และเก็บไฟล์เดิมไว้ที่ tickers.backup.txt
"""
import argparse, glob, io, os, re, sys

import pandas as pd

try:
    import requests
except ImportError:
    requests = None

OUT = "tickers.txt"
BACKUP = "tickers.backup.txt"
MIN_EXPECTED = 400            # ตลาด SET มีประมาณ 600-700 ตัว ถ้าได้น้อยกว่านี้ถือว่าผิดปกติ
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/124.0 Safari/537.36",
      "Accept-Language": "th-TH,th;q=0.9,en;q=0.8"}
SET_FILE_URLS = [
    "https://www.set.or.th/dat/eod/listedcompany/static/listedCompanies_en_US.xls",
    "https://www.set.or.th/dat/eod/listedcompany/static/listedCompanies_th_TH.xls",
]
SET_API_URL = "https://www.set.or.th/api/set/stock/list"

SYM_OK = re.compile(r"^[A-Z0-9][A-Z0-9&\-\.]{0,11}$")
# ตัดใบสำคัญแสดงสิทธิ (-W1), หุ้นบุริมสิทธิ/ต่างประเทศ (-R/-F/-P), DR (เช่น AAPL80) และ DW (เช่น PTT19C2605A)
NOT_STOCK = re.compile(r"(-[WRFP]\d*$)|(^[A-Z]{3,}\d{2}[A-Z]?$)|(^[A-Z]+\d{2}[CP]\d{4}[A-Z]$)")
FUND_RE = re.compile(r"กองทุน|ทรัสต์|\bFUND\b|\bREIT\b|\bTRUST\b", re.I)
SYM_KEYS, MKT_KEYS, NAME_KEYS = ("symbol", "หลักทรัพย์", "security"), ("market", "ตลาด"), ("company", "บริษัท", "name")


# ------------------------------------------------------------------ อ่านไฟล์ (xls/xlsx/html/csv)
def decode(raw):
    for enc in ("utf-8-sig", "cp874", "tis-620"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("latin-1")


def read_any(raw):
    """คืน DataFrame (header=None) จากไฟล์ที่ SET ให้ ซึ่งอาจเป็น Excel จริง, HTML ที่ตั้งนามสกุล .xls หรือ CSV"""
    head = raw[:4096].lstrip()
    if head[:2] == b"PK" or head[:4] == b"\xd0\xcf\x11\xe0":
        return pd.read_excel(io.BytesIO(raw), header=None, dtype=str)
    txt = decode(raw)
    if re.search(r"<table", txt, re.I):
        tables = pd.read_html(io.StringIO(txt), header=None)
        return max(tables, key=len).astype(str)
    return pd.read_csv(io.StringIO(txt), header=None, dtype=str, sep=None, engine="python")


def pick(cols, keys, skip=()):
    for i, c in enumerate(cols):
        if i not in skip and any(k in str(c).lower() for k in keys):
            return i
    return None


def extract(df):
    """หาแถวหัวตาราง แล้วคืน list ของ (symbol, name, market)"""
    hdr = 0
    for i in range(min(20, len(df))):
        if any(any(k in str(v).lower() for k in SYM_KEYS) for v in df.iloc[i].values):
            hdr = i
            break
    cols = [str(v).strip() for v in df.iloc[hdr].values]
    body = df.iloc[hdr + 1:]
    ci = pick(cols, SYM_KEYS)
    if ci is None:
        raise ValueError("ไม่พบคอลัมน์ชื่อหลักทรัพย์ (Symbol/หลักทรัพย์) ในไฟล์")
    mi = pick(cols, MKT_KEYS, skip=(ci,))
    ni = pick(cols, NAME_KEYS, skip=(ci,) + (() if mi is None else (mi,)))
    out = []
    for _, r in body.iterrows():
        sym = str(r.iloc[ci]).strip().upper()
        out.append((sym, str(r.iloc[ni]).strip() if ni is not None else "",
                    str(r.iloc[mi]).strip().upper() if mi is not None else ""))
    return out


# ------------------------------------------------------------------ แหล่งข้อมูล
def src_local(path=None):
    if path:
        files = [path]
    else:
        files = [f for f in os.listdir(".") if re.search(r"listed.?compan", f, re.I)
                 and f.lower().endswith((".xls", ".xlsx", ".csv", ".html", ".htm"))]
        files.sort(key=os.path.getmtime, reverse=True)
    if not files:
        raise FileNotFoundError("ไม่พบไฟล์ที่โหลดเอง (ชื่อมีคำว่า listedCompanies)")
    print("  อ่านไฟล์:", files[0])
    return extract(read_any(open(files[0], "rb").read()))


def src_set_file():
    last = None
    for url in SET_FILE_URLS:
        try:
            r = requests.get(url, headers=UA, timeout=40)
            r.raise_for_status()
            return extract(read_any(r.content))
        except Exception as e:
            last = e
            print("  ", url.rsplit("/", 1)[-1], "->", repr(e)[:120])
    raise last


def src_set_api():
    h = dict(UA, Accept="application/json", Referer="https://www.set.or.th/en/market/product/stock/search")
    r = requests.get(SET_API_URL, headers=h, timeout=40)
    r.raise_for_status()
    j = r.json()
    items = j.get("securitySymbols") if isinstance(j, dict) else j
    items = items or []
    stock_only = [x for x in items if str(x.get("securityType", "")).upper() == "S"]
    if len(stock_only) >= MIN_EXPECTED:           # ถ้ามีฟิลด์ประเภทหลักทรัพย์ ใช้เฉพาะหุ้นสามัญ
        items = stock_only
    return [(str(x.get("symbol", "")).upper(), str(x.get("nameEN") or x.get("nameTH") or ""),
             str(x.get("market", "")).upper()) for x in items]


def src_yahoo():
    import yfinance as yf
    q = yf.EquityQuery("eq", ["exchange", "SET"])
    out, off = [], 0
    while True:
        res = yf.screen(q, offset=off, size=250, sortField="ticker", sortAsc=True)
        quotes = res.get("quotes", [])
        if not quotes:
            break
        for x in quotes:
            sym = str(x.get("symbol", ""))
            if sym.endswith(".BK"):
                out.append((sym[:-3].upper(), x.get("longName") or x.get("shortName") or "", "SET"))
        off += len(quotes)
        if off >= res.get("total", 0):
            break
    return out


# ------------------------------------------------------------------ กรอง + เขียนไฟล์
def clean(rows, mai, keep_funds):
    has_market = any(m for _, _, m in rows)
    keep = {}
    for sym, name, mkt in rows:
        if not SYM_OK.match(sym) or NOT_STOCK.search(sym):
            continue
        if has_market and not (mkt == "SET" or (mai and mkt == "MAI")):
            continue
        if not keep_funds and FUND_RE.search(name or ""):
            continue
        keep[sym] = name
    return sorted(keep)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--mai", action="store_true", help="รวมตลาด mai")
    ap.add_argument("--keep-funds", action="store_true", help="ไม่ตัดกองทุน/REIT/ทรัสต์")
    ap.add_argument("--file", help="ไฟล์รายชื่อบริษัทจดทะเบียนที่โหลดเอง")
    a = ap.parse_args()

    sources = [("ไฟล์ที่โหลดเอง", lambda: src_local(a.file))]
    if not a.file:
        if requests is not None:
            sources += [("ไฟล์ Excel จากเว็บ SET", src_set_file), ("API ของเว็บ SET", src_set_api)]
        sources += [("Yahoo Finance screener", src_yahoo)]

    symbols, used = [], None
    for name, fn in sources:
        print(f"ลอง: {name}")
        try:
            syms = clean(fn(), a.mai, a.keep_funds)
        except Exception as e:
            print("  ไม่สำเร็จ:", repr(e)[:200])
            continue
        print(f"  ได้ {len(syms)} ตัวหลังกรอง")
        if len(syms) >= MIN_EXPECTED:
            symbols, used = syms, name
            break
        print(f"  น้อยกว่า {MIN_EXPECTED} ตัว ถือว่าไม่ครบ ข้ามไปแหล่งถัดไป")

    if not symbols:
        sys.exit("\nไม่สามารถดึงรายชื่อได้ จึงไม่แก้ tickers.txt\n"
                 "-> โหลดไฟล์ Excel จาก https://www.set.or.th/en/market/information/securities-list/main\n"
                 "   วางไว้ข้างสคริปต์นี้ (ชื่อมีคำว่า listedCompanies) แล้วรันใหม่")

    old = []
    if os.path.exists(OUT):
        old = [l.strip().upper() for l in open(OUT, encoding="utf-8-sig")
               if l.strip() and not l.lstrip().startswith("#")]
        with open(BACKUP, "w", encoding="utf-8", newline="\n") as f:
            f.write("\n".join(old) + "\n")
    with open(OUT, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(symbols) + "\n")

    added, removed = sorted(set(symbols) - set(old)), sorted(set(old) - set(symbols))
    print(f"\nเขียน {OUT} แล้ว: {len(symbols)} ตัว (แหล่งข้อมูล: {used})")
    if old:
        print(f"เดิม {len(old)} ตัว | เพิ่ม {len(added)} | ตัดออก {len(removed)}  (ไฟล์เดิมเก็บไว้ที่ {BACKUP})")
        if removed:
            print("ตัดออก:", " ".join(removed[:40]) + (" ..." if len(removed) > 40 else ""))


if __name__ == "__main__":
    main()
