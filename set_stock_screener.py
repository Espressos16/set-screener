"""
SET Stock Screener & Ranking Dashboard  (v2)
ปรัชญา: Fundamental -> Consensus -> Valuation -> Technical (LEOJEZ Std Dev Channel, RSI, Stochastic) -> Risk
วิธีใช้ (Anaconda Prompt):
    pip install -U yfinance curl_cffi openpyxl        (ถ้าเคยติดตั้งแล้วข้ามได้)
    python set_stock_screener.py
ผลลัพธ์: stock_dashboard.html, stock_screener_data.xlsx, consensus_history.csv (สะสมไว้ใช้คำนวณ revision ครั้งถัดไป)
รายชื่อหุ้น: tickers.txt (บรรทัดละ 1 ตัว, บรรทัดที่ขึ้นต้นด้วย # ถูกข้าม) ถ้าไม่มีจะใช้รายชื่อสำรองด้านล่าง
อัปเดต tickers.txt ทั้งตลาด SET:  python update_tickers.py
"""
import os, sys, json, math, time, datetime as dt
import numpy as np, pandas as pd, yfinance as yf

LENGTHS = (32, 64)            # LEOJEZ length ที่ใช้
DEVS = (1.0, 2.0, 2.5)        # เส้นล่าง -1 / -2 / -2.5 SD
CHECK = ("LH", "1mo", 64)     # พิมพ์ค่าตัวนี้ไว้เทียบกับ TradingView
N_SER = 90                    # จำนวนแท่งที่เก็บไว้วาดกราฟใน Stock Detail (>= length 64 + 25)
EPOCH = dt.date(1970, 1, 1).toordinal()

UNIVERSE = """AAV ADVANC AEONTS AMATA AOT AP AURA AWC BA BAM BANPU BBL BCH BCP BCPG BDMS BEM BGRIM BH BJC
BLA BTG BTS CBG CCET CENTEL CHG CK COM7 CPALL CPF CPN CRC DELTA DOHOME EA EGCO ERW GLOBAL GPSC
GST GULF GUNKUL HANA HMPRO ICHI IRPC IVL JMART JMT KBANK KCE KKP KTB KTC LH M MBK MEGA MINT
MRDIYT MTC OR OSP PLANB PR9 PRM PSL PTG PTT PTTEP PTTGC RATCH RCL SAWAD SCB SCC SCGP SIRI SPALI
SPRC STA STECON STGT STPI TASCO TCAP TFG THAI TIDLOR TISCO TOA TOP TRUE TTB TTW TU VGI WHA WHAUP""".split()
if os.path.exists("tickers.txt"):
    UNIVERSE = [l.strip().upper() for l in open("tickers.txt", encoding="utf-8-sig")
                if l.strip() and not l.lstrip().startswith("#")]
UNIVERSE = list(dict.fromkeys(UNIVERSE))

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

TEMPLATE = r"""<!doctype html><html lang="th"><meta charset="utf-8"><title>SET Screener</title>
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
</style>
<h1>SET Screener <b>__N__</b> หุ้น · Ranking 100 คะแนน</h1>
<div class="mu">ข้อมูล Yahoo Finance ณ __DATE__ · LEOJEZ Std Dev Channel (แปลจาก Pine Script) · RSI(14) / Stochastic(14,3,3) รายสัปดาห์ · ไม่ใช่คำแนะนำการลงทุน</div>
<div class="tabs"><button data-t="rank" class="on">🏆 Ranking</button><button data-t="watch">🎯 Entry Watchlist</button><button data-t="cons">📊 Consensus</button><button data-t="det">🔍 Stock Detail</button></div>
<div class="bar">
 <label>LEOJEZ Length <select id="len"><option>32</option><option selected>64</option></select></label>
 <label>Timeframe <select id="tf"><option value="ANY">Weekly หรือ Monthly (ต่ำสุด)</option><option value="W">Weekly</option><option value="M">Monthly</option></select></label>
 <span class="mu">น้ำหนัก</span>
 <label>F<input class="w" id="wF" type="number" value="25"></label><label>C<input class="w" id="wC" type="number" value="25"></label>
 <label>V<input class="w" id="wV" type="number" value="20"></label><label>T<input class="w" id="wT" type="number" value="25"></label><label>R<input class="w" id="wR" type="number" value="5"></label>
 <label>ซื้อขายขั้นต่ำ <input class="w" id="minT" type="number" value="20" min="0"> ล้านบาท/วัน</label>
 <label>กลุ่ม <select id="sec"><option value="">ทั้งหมด</option></select></label>
 <label>ค้นหา <input id="q" placeholder="PTT" size="7"></label>
 <label><input type="checkbox" id="b2"> เฉพาะต่ำกว่า −2 SD</label>
</div>
<div id="cards" class="cards"></div>
<div id="rank" class="wrap"></div><div id="watch" class="wrap hide"></div><div id="cons" class="wrap hide"></div>
<div id="det" class="hide"><div class="bar"><label>หุ้น <select id="ds"></select></label><label>กราฟ <select id="dtf"><option value="W">Weekly</option><option value="M">Monthly</option></select></label><span class="mu">เลื่อนเมาส์ (หรือแตะ) บนกราฟเพื่อดูค่าราคา, เส้น LEOJEZ, RSI, Stochastic</span></div>
<div class="grid2"><div class="pn" id="chart"></div><div class="pn" id="brk"></div></div></div>
<script>
const D=__DATA__;
const $=id=>document.getElementById(id);let tab='rank',sortK='tot',sortDir=-1;
const lin=(x,a,b,max)=>x==null?null:Math.max(0,Math.min(max,(x-a)/(b-a)*max)); // a->0, b->max
const f=(v,d=1)=>v==null||isNaN(v)?'–':(+v).toFixed(d);
const dstr=(n,mo)=>{const s=new Date(n*864e5).toISOString().slice(0,10);return mo?s.slice(0,7):s};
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
function data(){const q=$('q').value.trim().toUpperCase(),sec=$('sec').value,mt=+$('minT').value||0;
 return D.map(score).filter(d=>(!q||d.s.includes(q))&&(!sec||d.sector==sec)&&(d.turn==null||d.turn>=mt)&&(!$('b2').checked||(d.z!=null&&d.z<=-2)))}
function sortBy(a){const g=d=>{const v=sortK.split('.').reduce((o,k)=>o?.[k],d);return v==null?-1e9*sortDir*-1:v};return a.sort((x,y)=>{const A=g(x),B=g(y);return(A>B?1:A<B?-1:0)*sortDir})}
function th(k,t){return`<th data-k="${k}">${t}${sortK==k?(sortDir<0?' ▼':' ▲'):''}</th>`}
function render(){const all=data(),W={F:+$('wF').value,C:+$('wC').value,V:+$('wV').value,T:+$('wT').value,R:+$('wR').value};
 const c=s=>all.filter(d=>d.sig[0].startsWith(s)).length,b2=all.filter(d=>d.z!=null&&d.z<=-2).length;
 $('cards').innerHTML=`<div class="card"><small>หุ้นที่แสดง (จาก ${D.length})</small><b>${all.length}</b></div><div class="card"><small>ต่ำกว่า −2 SD</small><b style="color:var(--o)">${b2}</b></div>
 <div class="card"><small>Buy candidate</small><b class="g">${c('Buy')}</b></div><div class="card"><small>Watch: รอกลับตัว</small><b style="color:var(--y)">${c('Watch: รอก')}</b></div>
 <div class="card"><small>Watch: รอย่อ</small><b style="color:var(--b)">${c('Watch: รอย')}</b></div><div class="card"><small>Avoid</small><b class="r">${c('Avoid')}</b></div>`;
 const a=sortBy(all),L=$('len').value;
 if(tab=='rank')$('rank').innerHTML=`<table><tr><th>#</th>${th('s','หุ้น')}${th('price','ราคา')}${th('tot','คะแนนรวม')}${th('cs.F','F '+W.F)}${th('cs.C','C '+W.C)}${th('cs.V','V '+W.V)}${th('cs.T','T '+W.T)}${th('cs.R','R '+W.R)}${th('m.up','Upside')}${th('m.pe','P/E')}${th('z','z ที่เลือก')}${th('rsiW','RSI W')}${th('kW','Stoch W')}${th('cov','ข้อมูล')}<th>สัญญาณ</th></tr>`+
 a.map((d,i)=>`<tr class="cl" data-s="${d.s}"><td>${i+1}</td><td><b>${d.s}</b><br><small>${d.sector}</small></td><td class="num">${f(d.price,2)}</td>
 <td><div class="tot" style="background:${col(d.tot)}">${d.tot.toFixed(0)}</div></td>${'FCVTR'.split('').map(k=>`<td>${mb(d.cs[k],W[k])}</td>`).join('')}
 <td class="num ${d.m.up>0?'g':'r'}">${d.m.up==null?'–':(d.m.up>0?'+':'')+d.m.up.toFixed(0)+'%'}</td><td class="num">${f(d.m.pe)}</td><td>${zc(d.z)}</td>
 <td class="num">${f(d.rsiW,0)}</td><td class="num">${f(d.kW,0)}/${f(d.dW,0)}${d.m.cross?' <span class="g">↑</span>':''}</td><td class="num"><small>${d.cov.toFixed(0)}%</small></td><td><span class="sig ${d.sig[1]}">${d.sig[0]}</span></td></tr>`).join('')+'</table>';
 if(tab=='watch'){const w=sortBy(all.filter(d=>d.z!=null&&d.z<=-1));
  $('watch').innerHTML=`<p class="mu">หุ้นที่ราคาต่ำกว่า −1 SD (ตาม Timeframe ที่เลือก) · ระยะห่าง = ราคาปัจจุบันเทียบเส้น −2 SD (ติดลบ = หลุดเส้นแล้ว) · Length ${L}</p><table><tr>${th('s','หุ้น')}${th('price','ราคา')}${th('z','z ที่เลือก')}<th>W32</th><th>W64</th><th>M32</th><th>M64</th><th>−2SD W</th><th>ห่าง W</th><th>−2SD M</th><th>ห่าง M</th>${th('rsiW','RSI W')}${th('kW','Stoch W')}<th>กลับตัว?</th>${th('q','คุณภาพ F+C+V')}${th('tot','คะแนนรวม')}<th>สัญญาณ</th></tr>`+
  w.map(d=>{const cw=chOf(d,'W'),cm=chOf(d,'M'),lw=cw?cw.mid-2*cw.std:null,lm=cm?cm.mid-2*cm.std:null,ds=l=>l==null?'–':((d.price/l-1)*100).toFixed(1)+'%';
  return`<tr class="cl" data-s="${d.s}"><td><b>${d.s}</b></td><td class="num">${f(d.price,2)}</td><td>${zc(d.z)}</td>${['W32','W64','M32','M64'].map(k=>`<td>${zc(d.ch[k]?.z)}</td>`).join('')}
  <td class="num">${f(lw,2)}</td><td class="num">${ds(lw)}</td><td class="num">${f(lm,2)}</td><td class="num">${ds(lm)}</td><td class="num">${f(d.rsiW,0)}</td><td class="num">${f(d.kW,0)}/${f(d.dW,0)}</td>
  <td>${d.rv?'<span class="g">✔ มีสัญญาณ</span>':'<span class="mu">ยังไม่มี</span>'}</td><td class="num">${(d.q*100).toFixed(0)}%</td><td><div class="tot" style="background:${col(d.tot)}">${d.tot.toFixed(0)}</div></td><td><span class="sig ${d.sig[1]}">${d.sig[0]}</span></td></tr>`}).join('')+'</table>'}
 if(tab=='cons')$('cons').innerHTML=`<p class="mu">Consensus จาก Yahoo Finance · Revision = EPS ปีหน้าเทียบ 90 วันก่อน (ถ้ามี) หรือเป้าราคาเทียบการรันครั้งก่อน ≥25 วัน</p><table><tr>${th('s','หุ้น')}${th('price','ราคา')}${th('tgt','เป้าเฉลี่ย')}${th('tgtHi','สูงสุด')}${th('tgtLo','ต่ำสุด')}${th('m.up','Upside')}${th('nAn','นักวิเคราะห์')}${th('rec','Rec mean')}${th('epsRev','EPS rev 90d')}${th('tgtChg','เป้าเปลี่ยน')}${th('feps','Fwd EPS')}${th('fpe','Fwd P/E')}${th('cs.C','คะแนน C')}</tr>`+
  a.map(d=>`<tr class="cl" data-s="${d.s}"><td><b>${d.s}</b></td><td class="num">${f(d.price,2)}</td><td class="num">${f(d.tgt,2)}</td><td class="num">${f(d.tgtHi,2)}</td><td class="num">${f(d.tgtLo,2)}</td>
  <td class="num ${d.m.up>0?'g':'r'}">${d.m.up==null?'–':d.m.up.toFixed(1)+'%'}</td><td class="num">${f(d.nAn,0)}</td><td class="num">${f(d.rec,2)} <small>${d.recKey||''}</small></td>
  <td class="num ${d.epsRev>0?'g':d.epsRev<0?'r':''}">${f(d.epsRev)}</td><td class="num">${f(d.tgtChg)}</td><td class="num">${f(d.feps,2)}</td><td class="num">${f(d.fpe)}</td><td>${mb(d.cs.C,W.C)}</td></tr>`).join('')+'</table>';
 if(tab=='det')detail();
 document.querySelectorAll('th[data-k]').forEach(t=>t.onclick=()=>{const k=t.dataset.k;sortDir=sortK==k?-sortDir:-1;sortK=k;render()});
 document.querySelectorAll('tr.cl').forEach(t=>t.onclick=()=>{$('ds').value=t.dataset.s;go('det')})}
function poly(xs,ys,X,Y,c,w=1.5,dash=''){const p=xs.map((x,i)=>ys[i]==null?null:`${X(x).toFixed(1)},${Y(ys[i]).toFixed(1)}`).filter(Boolean).join(' ');return`<polyline points="${p}" fill="none" stroke="${c}" stroke-width="${w}" ${dash?`stroke-dasharray="${dash}"`:''}/>`}
function detail(){const d=score(D.find(x=>x.s==$('ds').value)||D[0]),tf=$('dtf').value,mo=tf=='M',n=+$('len').value,ser=mo?d.sM:d.sW,dts=mo?d.dM_:d.dW_,ch=d.ch[tf+n];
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
 $('chart').innerHTML=`<h3 style="margin:0">${d.s} <small>${d.name} · ${d.sector}</small></h3><div class="mu">ราคา ${f(d.price,2)} · ${mo?'Monthly':'Weekly'} length ${n} · z = ${ch?f(ch.z,2):'–'} SD · Pearson R ${ch?f(ch.r,2):'–'} · เทรนด์ ${ch?f(ch.trend,2):'–'}%/แท่ง</div>`+(ch?'':'<p class="r">ข้อมูลไม่พอสำหรับ length นี้</p>')+g+o+'<div id="tip" class="tip"></div>';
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
 const W={F:+$('wF').value,C:+$('wC').value,V:+$('wV').value,T:+$('wT').value,R:+$('wR').value},nm={F:'Fundamental',C:'Consensus',V:'Valuation',T:'Technical',R:'Risk/Liquidity'};
 $('brk').innerHTML=`<div style="display:flex;gap:10px;align-items:center"><div class="tot" style="background:${col(d.tot)};font-size:28px;width:80px">${d.tot.toFixed(0)}</div><div><span class="sig ${d.sig[1]}">${d.sig[0]}</span><br><small>ข้อมูลครบ ${d.cov.toFixed(0)}% · คุณภาพ F+C+V ${(d.q*100).toFixed(0)}%</small></div></div>`+
 'FCVTR'.split('').map(k=>`<h4 style="margin:12px 0 4px">${nm[k]} <span class="mu">${d.cs[k]==null?'N/A':d.cs[k].toFixed(1)+' / '+W[k]}</span></h4><table>`+d.m[k].map(x=>`<tr><td>${x.name}<br><small>${x.txt}</small></td><td class="num">${x.val==null?'N/A':f(x.val,2)}</td><td class="num">${x.pts==null?'<small>ข้าม</small>':x.pts.toFixed(1)+'/'+x.max}</td></tr>`).join('')+'</table>').join('')}
function go(t){tab=t;document.querySelectorAll('.tabs button').forEach(b=>b.classList.toggle('on',b.dataset.t==t));['rank','watch','cons','det'].forEach(x=>$(x).classList.toggle('hide',x!=t));if(t=='watch'&&sortK=='tot'){sortK='z';sortDir=1}render()}
[...new Set(D.map(d=>d.sector))].sort().forEach(s=>$('sec').add(new Option(s,s)));D.map(d=>d.s).sort().forEach(s=>$('ds').add(new Option(s,s)));
document.querySelectorAll('.tabs button').forEach(b=>b.onclick=()=>go(b.dataset.t));
['len','tf','wF','wC','wV','wT','wR','minT','sec','q','b2','ds','dtf'].forEach(i=>{$(i).oninput=render;$(i).onchange=render});
render();
</script></html>
"""

# ---------------- เริ่ม ----------------
print("yfinance", yf.__version__, "| หุ้นที่จะสแกน:", len(UNIVERSE))
if yf.Ticker("PTT.BK").history(period="5d").empty:
    sys.exit("ดึงข้อมูล PTT.BK ไม่ได้ -> ตรวจเน็ต/ proxy / เวอร์ชัน yfinance")

hist_file = "consensus_history.csv"
hist = pd.read_csv(hist_file) if os.path.exists(hist_file) else pd.DataFrame(columns=["date", "s", "target", "feps"])
today = dt.date.today().isoformat()
rows, snaps, failed = [], [], []

for idx, s in enumerate(UNIVERSE, 1):
    try:
        t = yf.Ticker(s + ".BK")
        W, M = bars(t, "1wk"), bars(t, "1mo")
        Dd = t.history(period="6mo", auto_adjust=False)
        if W.empty or Dd.empty or len(W) < 20:
            failed.append(s); print(f"no data {s} ({idx}/{len(UNIVERSE)})"); continue
        price = float(Dd["Close"].iloc[-1])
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
        rm = rsi(M["Close"].values) if len(M) > 2 else np.array([np.nan])
        kW, dW = stoch(W["Close"].values, W["High"].values, W["Low"].values)
        vol20 = W["Volume"].iloc[-21:-1].mean()
        turn = float((Dd["Close"] * Dd["Volume"]).tail(60).mean() / 1e6)          # ล้านบาท/วัน
        wret = W["Close"].pct_change().tail(52)
        vola = float(wret.std() * math.sqrt(52) * 100) if len(wret) > 10 else None

        # --- อัตราปันผลย้อนหลัง 12 เดือน (คำนวณเอง) ---
        try:
            dv = t.dividends
            if getattr(dv.index, "tz", None) is not None: dv.index = dv.index.tz_localize(None)
            dy12 = float(dv[dv.index > pd.Timestamp.today() - pd.Timedelta(days=365)].sum()) / price * 100
        except Exception:
            dy12 = None

        # --- EPS revision (ถ้า Yahoo มี) ---
        rev = None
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
        tgt_chg = None
        old = hist[(hist.s == s) & (pd.to_datetime(hist.date) <= pd.Timestamp(today) - pd.Timedelta(days=25))]
        if len(old) and tgt and old.target.iloc[-1] == old.target.iloc[-1] and old.target.iloc[-1]:
            tgt_chg = (tgt / float(old.target.iloc[-1]) - 1) * 100
        snaps.append(dict(date=today, s=s, target=tgt, feps=feps))

        n_ser = N_SER
        rows.append(dict(
            s=s, name=info.get("shortName", s), sector=info.get("sector") or "-", price=round(price, 2),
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
            ch=tech, rsiW=nz(rw[-1], 2), rsiWp=nz(rw[-2], 2), rsiM=nz(rm[-1], 2),
            kW=nz(kW[-1], 2), dW=nz(dW[-1], 2), kWp=nz(kW[-2], 2), dWp=nz(dW[-2], 2),
            volR=nz(W["Volume"].iloc[-1] / vol20 if vol20 else None, 2), upWk=bool(W["Close"].iloc[-1] >= W["Close"].iloc[-2]),
            turn=nz(turn, 1), vola=nz(vola, 1),
            # series สำหรับกราฟ (วันที่เก็บเป็นเลขวัน นับจาก 1970-01-01 เพื่อลดขนาดไฟล์)
            sW=[nz(x, 3) for x in W["Close"].values[-n_ser:]], sM=[nz(x, 3) for x in M["Close"].values[-n_ser:]],
            dW_=day_no(W.index[-n_ser:]), dM_=day_no(M.index[-n_ser:]),
            rW=[nz(x, 1) for x in rw[-n_ser:]], kWs=[nz(x, 1) for x in kW[-n_ser:]], dWs=[nz(x, 1) for x in dW[-n_ser:]],
        ))
        print(f"ok {s} ({idx}/{len(UNIVERSE)})")
        time.sleep(0.3)
    except Exception as e:
        print("ERR", s, repr(e)); failed.append(s)

if not rows:
    sys.exit("ไม่ได้ข้อมูลเลย")

pd.concat([hist, pd.DataFrame(snaps)]).drop_duplicates(["date", "s"], keep="last").to_csv(hist_file, index=False)

# ---------------- Excel ----------------
flat = []
for r in rows:
    d = {k: v for k, v in r.items() if k not in ("ch", "sW", "sM", "dW_", "dM_", "rW", "kWs", "dWs")}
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

html = TEMPLATE.replace("__DATA__", json.dumps(rows, ensure_ascii=False, separators=(",", ":"))) \
               .replace("__N__", str(len(rows))).replace("__DATE__", today)
open("stock_dashboard.html", "w", encoding="utf-8").write(html)
print(f"\nเสร็จ: {len(rows)} หุ้น, ไม่สำเร็จ {len(failed)} {failed[:30]}{'...' if len(failed) > 30 else ''}\n-> เปิด stock_dashboard.html")
