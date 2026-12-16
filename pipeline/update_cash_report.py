#!/usr/bin/env python3
"""Update data dashboard SAA dari Google Sheet "SAA Cash Management Report" (diekspor ODS).

Pakai:  python3 -I update_cash_report.py <saa.ods> <index.html>
Menimpa index.html (in place) pada bagian yang bersumber dari Cash Management Report:
  omzetRaw, budgetRaw, saldoRaw, lastActualSaldo, cashProjRaw, sched, cfDetailRaw, pnlData, lpk
TIDAK menyentuh: AR (piutang), AP (hutang), SO, Inventory (sumbernya file terpisah).
Exit code: 0 = bersih, 2 = ada anomali (file TETAP ditulis ke <index.html>.new, jangan di-deploy sebelum dicek).
"""
import sys,re,json,math,datetime,collections
import pandas as pd
ODS,HTML=sys.argv[1],sys.argv[2]
NEED=['data_saldo','data_cash','data_omset','data_budget_omset','data_schedule1','link_cash_flow26','data_lr','data_lpk']
def cv(v):
    if v is None or v is pd.NaT: return None
    if isinstance(v,float) and math.isnan(v): return None
    if isinstance(v,pd.Timestamp): return v.to_pydatetime()
    return v
_xl=pd.ExcelFile(ODS,engine='odf'); x={}
for n in NEED:
    rows=[[cv(v) for v in r] for r in _xl.parse(n,header=None,dtype=object).values.tolist()]
    while rows and all(c is None for c in rows[-1]): rows.pop()
    x[n]=rows
def R(v): return float(round(num(v)))
def iso(d): return d.strftime('%Y-%m-%d')
def num(v):
    if v in (None,''): return 0.0
    if isinstance(v,(int,float)): return float(v)
    s=str(v).strip()
    try: return float(s.replace(',',''))
    except: return 0.0
def rows_of(n):
    r=x[n]; h=r[0] if n!='data_saldo' else r[0]
    return h,r[1:]
def daterange(a,b):
    d=a
    while d<=b: yield d; d+=datetime.timedelta(days=1)
D0=datetime.datetime(2025,12,30); D1=datetime.datetime(2026,12,31)
# ---- omzet
def omzet():
    h,rs=rows_of('data_omset'); m={}
    for r in rs:
        if r[4]=='SAA' and isinstance(r[0],datetime.datetime): m[r[0]]=r
    out=[]
    for d in daterange(datetime.datetime(2026,1,1),D1):
        r=m.get(d); 
        out.append({'date':iso(d),'bruto':R(r[1]) if r else 0.0,'diskon':R(r[2]) if r else 0.0,'netto':R(r[3]) if r else 0.0,'cost':R(r[6]) if r else 0.0,'gp':R(r[7]) if r else 0.0})
    return out
def budget():
    h,rs=rows_of('data_budget_omset'); m={r[0]:r for r in rs if r[4]=='SAA' and isinstance(r[0],datetime.datetime)}
    out=[]
    for d in daterange(datetime.datetime(2026,1,1),D1):
        r=m.get(d)
        out.append({'date':iso(d),'bruto':round(num(r[1])) *1.0 if r else 0.0,'diskon':round(num(r[2]))*1.0 if r else 0.0,'netto':round(num(r[3]))*1.0 if r else 0.0,'cost':round(num(r[5]))*1.0 if r else 0.0,'gp':round(num(r[6]))*1.0 if r else 0.0})
    return out
def saldo():
    h,rs=rows_of('data_saldo'); m={r[0]:r for r in rs if r[5]=='SAA' and isinstance(r[0],datetime.datetime)}
    out=[];last=None
    for d in daterange(D0,D1):
        r=m.get(d)
        o={'date':iso(d),'saldoAwal':R(r[1]) if r else 0.0,'debit':R(r[2]) if r else 0.0,'kredit':R(r[3]) if r else 0.0,'saldoAkhir':R(r[4]) if r else 0.0,'saldoTersedia':max(0.0,R(r[6])) if r else 0.0}
        if o['debit']!=0 or o['kredit']!=0: last=o['date']
        out.append(o)
    return out,last

MON=['Jan','Feb','Mar','Apr','Mei','Jun','Jul','Agu','Sep','Okt','Nov','Des']
def sched_items():
    h,rs=rows_of('data_schedule1'); items=[]
    for r in rs:
        if not isinstance(r[0],datetime.datetime) or r[9]!='SAA': continue
        bud=R(r[2]); re_=R(r[3]); hr=(str(r[3]).strip() not in ('','0','None') and re_!=0) 
        items.append({'date':iso(r[0]),'rincian':(str(r[1]) if r[1] is not None else '').strip(),'budget':bud,'realisasi':re_,'has_realisasi':bool(hr),'month':int(r[6]),'kelompok':(str(r[7]) if r[7] is not None else '').strip(),'budgetType':(str(r[8]) if r[8] is not None else '').strip(),'variance':R(r[10]) if hr else None})
    return items
def sched_build(items):
    la=max([i['date'] for i in items if i['has_realisasi']] or [''])
    lam=int(la[5:7]) if la else 0
    mon=[]
    for m in range(1,13):
        its=[i for i in items if i['month']==m]
        b=sum(i['budget'] for i in its); r=sum(i['realisasi'] for i in its)
        mon.append({'monthNum':m,'month':MON[m-1],'budget':b,'realisasi':r,'variance':r-b,'achievementPct':(r/b*100 if b else 0.0),'count':len(its),'countRealized':sum(1 for i in its if i['has_realisasi']),'isElapsed':m<=lam})
    kg=collections.OrderedDict()
    for i in items:
        k=i['kelompok']
        if not k: continue
        d=kg.setdefault(k,{'kelompok':k,'budget':0.0,'realisasi':0.0,'count':0}); d['budget']+=i['budget']; d['realisasi']+=i['realisasi']; d['count']+=1
    kl=[]
    for d in kg.values():
        d['variance']=d['realisasi']-d['budget']; d['achievementPct']=(d['realisasi']/d['budget']*100 if d['budget'] else 0.0); kl.append(d)
    kl.sort(key=lambda d:-d['budget'])
    tb=sum(i['budget'] for i in items); tr=sum(i['realisasi'] for i in items)
    return {'items':items,'monthly':mon,'kelompok':kl,'last_actual_date':la,'ytd_budget':sum(i['budget'] for i in items if i['date']<=la),'ytd_realisasi':tr,'budget_full_year':tb,'variance_full_year':tr-tb,'achievement_full_year':(tr/tb*100 if tb else 0.0),'total_items':len(items),'total_realized':sum(1 for i in items if i['has_realisasi'])}

MON_ID=['Jan','Feb','Mar','Apr','Mei','Jun','Jul','Agu','Sep','Okt','Nov','Des']
def mlabel(d): return f"{MON_ID[d.month-1]} {str(d.year)[2:]}"
def lpk(old_L):
    lp=x['data_lpk']; hdr=lp[0]
    mcols=[(k,h) for k,h in enumerate(hdr) if isinstance(h,datetime.datetime)]
    tot=[r for r in lp[1:] if (r[4] or '').strip()=='Total Liabilitas & Ekuitas'][0]
    latest=None
    for k,h in mcols:
        if num(tot[k])!=0 and h>=datetime.datetime(2023,12,1): latest=h
    nm2no={d['namaAkun'].strip():d['noAkun'] for d in old_L['detail']}
    full=[(k,h) for k,h in mcols if datetime.datetime(2024,1,1)<=h<=latest]
    win=[(k,h) for k,h in mcols if datetime.datetime(2025,12,1)<=h<=latest]
    def vals(r,cols): return {mlabel(h):R(r[k]) for k,h in cols}
    detail=[];sub={};subF={}
    for r in lp[1:]:
        nama=(r[4] or '').strip()
        if not nama: continue
        lap=(r[0] or '').strip() if isinstance(r[0],str) else ''
        a1=(r[1] or '').strip() if isinstance(r[1],str) else ''
        if not lap and not a1:
            sub[nama]=vals(r,win); subF[nama]=vals(r,full); continue
        no=r[3]
        if isinstance(no,datetime.datetime): no=nm2no.get(nama) or f'{no.day:02d}.{no.month:02d}.{no.year}'
        v=vals(r,win)
        detail.append({'laporanBulanan':lap,'account1':a1,'account2':(r[2] or '').strip(),'noAkun':str(no).strip(),'namaAkun':nama,'values':v,'latest':v[mlabel(latest)]})
    return {'months':[mlabel(h) for k,h in win],'monthsFull':[mlabel(h) for k,h in full],'latestMonth':mlabel(latest),'detail':detail,'subtotals':sub,'subtotalsFull':subF}
def pnl(old_P):
    h,rs=rows_of('data_lr'); data={}; years=set()
    order={a['label']:a['code'] for a in old_P['accountOrder']}
    unk=set()
    for r in rs:
        if not isinstance(r[5],datetime.datetime): continue
        rin=str(r[1]); p=rin.split('_',2)
        if len(p)<3 or p[1]!='Actual': continue
        label=p[2].strip()
        if label not in order: unk.add(label)
        if r[3] not in (None,'SAA') and str(r[3]).strip()!='SAA': continue
        key=f"{r[5].year}-{r[5].month}"; years.add(r[5].year)
        data.setdefault(key,{})[label]=float(round(num(r[6]))*1e6)
    return {'accountOrder':old_P['accountOrder'],'years':sorted(years),'data':data},unk


# ---------------------------------------------------------------- injeksi
def fm(s,i):
    o=s[i]; c={'{':'}','[':']'}[o]; d=0; ins=False; esc=False
    for k in range(i,len(s)):
        ch=s[k]
        if ins:
            if esc: esc=False
            elif ch=='\\': esc=True
            elif ch=='"': ins=False
        else:
            if ch=='"': ins=True
            elif ch==o: d+=1
            elif ch==c:
                d-=1
                if d==0: return k+1
dump=lambda o:json.dumps(o,ensure_ascii=False,separators=(',',':'))
s=open(HTML,encoding='utf-8').read()
def span(mk):
    i=s.index(mk)+mk.index('{'); return i,fm(s,i)
warn=[]
MK_D='window.__DATA__ = {"omzetRaw"'; MK_L='window.__DATA__.lpk = {'
i,j=span(MK_D); old=json.loads(s[i:j])
if dump(old)!=s[i:j]: warn.append('round-trip JSON blok data utama tidak identik (format file berubah?)')
li,lj=span(MK_L); old_L=json.loads(s[li:lj])
D=dict(old)

# --- cek kesehatan sumber: sel error pada sheet yang dipakai
def errs(n,skip_cols=()):
    return [(n,i,j,v) for i,r in enumerate(x[n]) for j,v in enumerate(r) if isinstance(v,str) and v.startswith('#') and j not in skip_cols]
for n in ['data_saldo','data_omset','data_budget_omset','data_schedule1','link_cash_flow26','data_lr','data_lpk']:
    e=errs(n)
    if e: warn.append(f'sumber {n}: {len(e)} sel error, contoh {e[:3]}')
dce=errs('data_cash',skip_cols=(1,10,11,14))   # kolom 1 (Budget cash-in) & 10/11/14 (Cash Projection) diketahui sering #REF! di Drive
if dce: warn.append(f'sumber data_cash: {len(dce)} sel error di kolom yang dipakai, contoh {dce[:3]}')

D['omzetRaw']=omzet(); D['budgetRaw']=budget()
sa,lastsal=saldo(); D['saldoRaw']=sa; D['lastActualSaldo']=lastsal
items=sched_items(); D['sched']=sched_build(items)
if len(items)<len(old['sched']['items'])-5: warn.append(f"jumlah item schedule turun: {len(old['sched']['items'])} -> {len(items)}")

# --- cashProjRaw: budget cash-in dari Drive hanya bila sehat (kalau semua 0/#REF! -> pertahankan nilai dashboard sebelumnya)
_,rs=rows_of('data_cash'); m={r[0]:r for r in rs if r[4]=='SAA' and isinstance(r[0],datetime.datetime)}
oldcp={c['date']:c for c in old['cashProjRaw']}
bci=[r[1] for r in m.values() if isinstance(r[1],(int,float))]; ci_ok=sum(abs(v) for v in bci)>0 and not any(isinstance(r[1],str) for d,r in m.items() if d>=datetime.datetime(2026,1,1))
ro=collections.defaultdict(float)
for it in items: ro[it['date']]+=it['realisasi']
cp=[]
for d in daterange(D0,D1):
    r=m.get(d); k=iso(d); o=oldcp.get(k,{})
    def pick(col,key):
        if r is not None and isinstance(r[col],(int,float)) and not isinstance(r[col],bool): return float(r[col])
        return float(o.get(key,0.0))
    bcin=float(o.get('budgetCashIn',0.0))   # Budget cash-in: kolom Drive tidak andal (#REF!/0) -> selalu pertahankan nilai dashboard
    cp.append({'date':k,'budgetCashIn':bcin,'realCashIn':pick(2,'realCashIn'),'budgetCashOut':pick(7,'budgetCashOut'),'realCashOut':float(ro.get(k,0.0))})
D['cashProjRaw']=cp

def cell(v):
    if v is None: return ''
    if isinstance(v,datetime.datetime): return f"{MON_ID[v.month-1]}-{str(v.year)[2:]}"
    if isinstance(v,(int,float)): return str(int(round(v)))
    t=str(v).strip(); EN={'May':'Mei','Aug':'Agu','Oct':'Okt','Dec':'Des'}
    return re.sub(r'^(MTD|YTD)?(May|Aug|Oct|Dec)$',lambda m:(m.group(1) or '')+EN[m.group(2)],t)
D['cfDetailRaw']=[[cell(v) for v in r[:65]]+['']*max(0,65-len(r)) for r in x['link_cash_flow26']]
P,unk=pnl(old['pnlData'])
if unk: warn.append(f'akun Laba Rugi baru yang belum dipetakan: {sorted(unk)}')
D['pnlData']=P
L=lpk(old_L)

# --- anomali bisnis
known_neg={'2026-09-18','2026-11-11'}   # Saldo Tersedia negatif yang sudah diputuskan user -> tampil 0
for r in x['data_saldo']:
    if isinstance(r[0],datetime.datetime) and r[5]=='SAA' and isinstance(r[6],(int,float)) and r[6]<0 and iso(r[0]) not in known_neg: warn.append(f'Saldo Tersedia NEGATIF baru {iso(r[0])}: {r[6]}')
    if isinstance(r[0],datetime.datetime) and r[5]=='SAA' and isinstance(r[4],(int,float)) and r[4]<0: warn.append(f'Saldo Akhir NEGATIF {iso(r[0])}: {r[4]}')
chg=[(a['date'],a['saldoAkhir'],b['saldoAkhir']) for a,b in zip(old['saldoRaw'],D['saldoRaw']) if a['date']<=old['lastActualSaldo'] and a!=b]
if chg: warn.append(f'REVISI saldo pada tanggal yang sudah pernah dilaporkan (<= {old["lastActualSaldo"]}): {len(chg)} baris, contoh {chg[:3]}')
if lastsal<old['lastActualSaldo']: warn.append(f"tanggal saldo terakhir MUNDUR: {old['lastActualSaldo']} -> {lastsal}")
last_om=max(r['date'] for r in D['omzetRaw'] if r['bruto']!=0 or r['netto']!=0)
old_om=max(r['date'] for r in old['omzetRaw'] if r['bruto']!=0 or r['netto']!=0)
if last_om<old_om: warn.append(f'tanggal omzet terakhir MUNDUR: {old_om} -> {last_om}')
rev=[(a['date']) for a,b in zip(old['omzetRaw'],D['omzetRaw']) if a['date']<old_om and abs(a['netto']-b['netto'])>1]
if rev: warn.append(f'REVISI omzet pada tanggal lampau (sebelum hari terakhir): {len(rev)} hari, contoh {rev[:5]}')

for a,b,t in sorted([(i,j,dump(D)),(li,lj,dump(L))],reverse=True): s=s[:a]+t+s[b:]
s,n=re.subn(r'DATA\.omzet\.last_actual_date = "[^"]*"','DATA.omzet.last_actual_date = "%s"'%last_om,s)
if n!=1: warn.append('penanda DATA.omzet.last_actual_date tidak ditemukan')
out=HTML+('.new' if warn else '')
open(out,'w',encoding='utf-8').write(s)
print('omzet terakhir',last_om,'| saldo terakhir',lastsal,'| LPK terakhir',L['latestMonth'],'| schedule realisasi terakhir',D['sched']['last_actual_date'],'| item',len(items))
print('ditulis ke',out)
for w in warn: print('ANOMALI:',w)
sys.exit(2 if warn else 0)
