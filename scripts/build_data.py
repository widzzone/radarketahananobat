"""Bangun public/data.json untuk Radar Ketahanan Obat dari ekspor e-Purchasing obat (.xlsx).

Pemakaian:
    python scripts/build_data.py path/ke/e_purchasing_obat.xlsx [public/data.json]

Butuh: pandas, numpy, openpyxl (lihat requirements.txt). Waktu proses ~2 menit untuk ~470 ribu baris.
"""
import sys, re, json
import numpy as np, pandas as pd, openpyxl

SRC = sys.argv[1]
OUT = sys.argv[2] if len(sys.argv) > 2 else 'public/data.json'

def mol(z, pname):
    s = z
    if not isinstance(s,str) or not s.strip() or s.strip()=='-':
        s = pname.split(' - ',1)[1] if isinstance(pname,str) and ' - ' in pname else (pname or '')
    s = s.upper().replace('Μ','U')
    parts = re.split(r'[/;+]', s)
    out=[]
    for c in parts:
        c=re.split(r'(?:^|\s)\d', c.strip())[0]
        c=re.sub(r'[\s,.\-]+$','',c).strip()
        c=re.sub(r'\s+',' ',c)
        if len(c)>=3 and not re.fullmatch(r'(ML|MG|G|TABLET|KAPSUL|VIAL|DOSIS|ML\)|DAN)',c): out.append(c)
    out=sorted(set(out))
    return ' + '.join(out) if out else s.strip()[:60]


def spec(s, k):
    if not isinstance(s, str): return None
    m = re.search(k + r':\s*([^\n]+)', s)
    return m.group(1).strip() if m else None

# 1) Baca xlsx sekali jalan: kolom utama + harga zonasi per produk (JSON per baris)
wb = openpyxl.load_workbook(SRC, read_only=True)
ws = wb.worksheets[0]; ws.reset_dimensions()
it = ws.iter_rows(values_only=True); hdr = next(it)
drop = {'product_spec_information', 'harga_zonasi'}
keep = [i for i, h in enumerate(hdr) if h not in drop]
pi, zi = hdr.index('product_id'), hdr.index('harga_zonasi')
rows, zon = [], {}
for r in it:
    rows.append([r[i] for i in keep])
    p, z = r[pi], r[zi]
    if z and p not in zon:
        try: zon[p] = [(e['nama_provinsi'][0], e['harga'][0]) for e in json.loads(z)]
        except Exception: pass
df = pd.DataFrame(rows, columns=[hdr[i] for i in keep]); del rows
print('baris:', len(df), '· produk berharga zonasi:', len(zon))

# 2) Ekstrak field dari teks spesifikasi, lalu normalisasi zat aktif
for k, c in [('Zat Aktif', 'zat_aktif'), (r'Nomor Izin Edar \(NIE\)', 'nie'), ('Bentuk Sediaan', 'sediaan'), ('Koleksi Produk', 'koleksi')]:
    df[c] = df.spesifikasi_produk.map(lambda s: spec(s, k))
df = df.drop(columns=['spesifikasi_produk'])
df['m'] = [mol(z, p) for z, p in zip(df.zat_aktif, df.product_name)]

# 3) Agregasi
df['kode_satker']=df.kode_klpd.astype(str)+'|'+df.kode_satker.astype(str)
df['nilai']=df.qty.astype('int64')*df.final_price.astype('int64')
df['pdn']=df.status_pdn.fillna('NA')
df['mon']=df.order_date.str[:7]
df['zf']=df.zat_aktif.fillna('').str.upper().str.replace(r'\s+',' ',regex=True).str.strip()
df['sed']=df.sediaan.fillna('')
MONTHS=sorted(df.mon.unique())
def tc(s):
    s=s.title()
    for a in [' + ',' Dan ']: pass
    return s
# display label per molecule
def generic(pn):
    if not isinstance(pn,str): return ''
    p=pn.split(' - ',1)[1] if ' - ' in pn else (pn.split('-',1)[1] if '-' in pn else pn)
    return p.strip()
lab={}
for m,g in df.groupby('m'):
    k2=g.nama_kategori_2.mode().iat[0]
    if k2=='Vaksin' or len(m)>70:
        gen=g.groupby(g.product_name.map(generic)).nilai.sum().idxmax()
        lab[m]=gen[:90]
    else: lab[m]=m.title()
pens=sorted(df.nama_penyedia.fillna('?').unique())
pidx={p:i for i,p in enumerate(pens)}
def short_pen(p):
    p=re.sub(r'PERUSAHAAN PERSEROAN \(PERSERO\)\s*','',p); p=re.sub(r'\s*DISINGKAT.*','',p); p=re.sub(r'^PT\.?\s+','',p)
    return p.strip().title().replace('Pt ','')
# Pemetaan awal ATC level 2 untuk 50 zat aktif obat terbesar (perlu verifikasi dengan whocc.no)
ATC_KEY={'Ethambutol + Isoniazid + Pyrazinamide + Rifampicin':'J04','Dolutegravir + Lamivudine + Tenofovir Disoproxil':'J05','Albumin Human, Usp':'B05','Sodium Chloride':'B05','Levonorgestrel':'G03','Fdc':'J04',
'Calcium Chloride Dihydrate + Potassium Chloride + Sodium Chloride + Sodium Lactate':'B05','Paracetamol':'N02','Isoniazid + Rifapentine':'J04','Amoxicillin':'J01','Factor Viii':'B02','Ferrous Fumarate + Folic Acid':'B03',
'Nitroglycerin':'C01','Insulin Aspart, Human':'A10','Hepatitis B Immune Globulin':'J06','Lansoprazole':'A02','Lenvatinib':'L01','Insulin Aspart, Human + Insulin Degludec':'A10','Nifedipine':'C08','Omeprazole':'A02',
'Insulin Glargine':'A10','Ruxolitinib':'L01','Pretomanid':'J04','Goserelin Acetate':'L02','Efavirenz + Lamivudine + Tenofovir Disoproxil':'J05','Albendazole':'P02','Amlodipine':'C08','Mycophenolic Acid':'L04',
'Acetylcysteine':'R05','Ibuprofen':'M01','Metformin':'A10','Ciclosporin':'L04','Sevoflurane':'N01','Trastuzumab':'L01','Fentanyl':'N02','Alectinib':'L01','Ifosfamide':'L01','Aripiprazole':'N05','Epoetin Alfa':'B03',
'Bedaquiline':'J04','Cefixime':'J01','Brentuximab Vedotin':'L01','Cefadroxil':'J01','Budesonide + Formoterol Fumarate':'R03','Meropenem':'J01','Sildenafil':'G04','Tiotropium':'R03','Factor Ix':'B02',
'Methylprednisolone':'H02','Tetanus Immune Globulin':'J06'}
def scope(d):
    T=d.nilai.sum()
    kpi=dict(nilai=int(T),qty=int(d.qty.sum()),lines=len(d),orders=d.order_id.nunique(),satker=d.kode_satker.nunique(),klpd=d.kode_klpd.nunique(),
        penyedia=d.nama_penyedia.nunique(),products=d.product_id.nunique(),molecules=d.m.nunique(),
        imp=int(d[d.pdn=='IMPORT'].nilai.sum()),loc=int(d[d.pdn=='LOCAL'].nilai.sum()),unk=int(d[d.pdn=='NA'].nilai.sum()),
        imp_qty=int(d[d.pdn=='IMPORT'].qty.sum()),loc_qty=int(d[d.pdn=='LOCAL'].qty.sum()),
        tkdn=float(np.average(d.nilai_tkdn.dropna(),weights=d.loc[d.nilai_tkdn.notna(),'nilai'])) if d.nilai_tkdn.notna().any() else None)
    mon=d.pivot_table(index='mon',columns='pdn',values='nilai',aggfunc='sum',fill_value=0).reindex(MONTHS,fill_value=0)
    monthly=[[m,int(mon.loc[m].get('LOCAL',0)),int(mon.loc[m].get('IMPORT',0)),int(mon.loc[m].get('NA',0))] for m in MONTHS]
    cat=d.pivot_table(index='nama_kategori_2',columns='pdn',values='nilai',aggfunc='sum',fill_value=0)
    cats=[[k,int(r.get('LOCAL',0)),int(r.get('IMPORT',0)),int(r.get('NA',0))] for k,r in cat.iterrows()]
    k3=d.groupby('nama_kategori_3').agg(n=('nilai','sum'),i=('nilai',lambda s:int(s[d.loc[s.index,'pdn']=='IMPORT'].sum()))).sort_values('n',ascending=False)
    k3s=[[k,int(r.n),int(r.i)] for k,r in k3.iterrows()]
    sed=d.groupby('sed').agg(n=('nilai','sum'),i=('nilai',lambda s:int(s[d.loc[s.index,'pdn']=='IMPORT'].sum()))).sort_values('n',ascending=False).head(12)
    seds=[[k or '(tidak tercatat)',int(r.n),int(r.i)] for k,r in sed.iterrows()]
    # molecules
    mols=[]; molid={}
    pm=d.groupby(['m','nama_penyedia']).agg(v=('nilai','sum'),q=('qty','sum'),isloc=('pdn',lambda s:(s=='LOCAL').any()),imp=('pdn',lambda s:(s=='IMPORT').any())).reset_index()
    pmg={m:g.sort_values('v',ascending=False) for m,g in pm.groupby('m')}
    mm=d.pivot_table(index='m',columns='mon',values='nilai',aggfunc='sum',fill_value=0).reindex(columns=MONTHS,fill_value=0)
    prodg=d.groupby(['m','product_id']).agg(name=('product_name','first'),pen=('nama_penyedia','first'),pdn=('pdn','first'),nie=('nie','first'),
        pmin=('final_price','min'),pmed=('final_price','median'),pmax=('final_price','max'),ns=('kode_satker','nunique'),v=('nilai','sum'),q=('qty','sum'),z=('apakah_harga_zonasi','first')).reset_index()
    prg={m:g.sort_values('v',ascending=False).head(10) for m,g in prodg.groupby('m')}
    for m,g in d.groupby('m'):
        v=g.nilai.sum()
        if v<=0: continue
        pg=pmg[m]; sh=pg.v/max(pg.v.sum(),1); hhi=float((sh**2).sum())
        imp=int(g[g.pdn=='IMPORT'].nilai.sum()); loc=int(g[g.pdn=='LOCAL'].nilai.sum()); iq=int(g[g.pdn=='IMPORT'].qty.sum())
        nloc=int(pg.isloc.sum()); nimp=int(pg.imp.sum()); npen=len(pg)
        tk=g[g.nilai_tkdn.notna()]
        tkdn=round(float(np.average(tk.nilai_tkdn,weights=tk.nilai)),1) if len(tk) and tk.nilai.sum()>0 else None
        impsh=imp/v
        risk=round(100*(0.40*impsh+0.35*hhi+0.25*(1.0 if nloc==0 else 0.6 if nloc==1 else 0.25 if nloc==2 else 0)),1)
        jkn=g[g.koleksi.fillna('').str.contains('Jaminan Kesehatan|JKN',regex=True)&~g.koleksi.fillna('').str.contains('Non')].nilai.sum()/v
        molid[m]=len(mols)
        mols.append(dict(iq=iq,a=ATC_KEY.get(m.title()) if g.nama_kategori_2.mode().iat[0]=='Obat' else None,n=lab[m],k=g.nama_kategori_2.mode().iat[0],k3=g.nama_kategori_3.mode().iat[0],v=int(v),q=int(g.qty.sum()),l=len(g),
            s=g.kode_satker.nunique(),p=g.product_id.nunique(),i=imp,o=loc,np=npen,nl=nloc,ni=nimp,h=round(hhi,3),t=tkdn,r=risk,j=round(float(jkn),2),
            sd=[[k,int(x)] for k,x in g.groupby('sed').nilai.sum().sort_values(ascending=False).head(3).items()],
            mo=[int(x) for x in mm.loc[m].values],
            pe=[[pidx[r.nama_penyedia],int(r.v),1 if r.isloc else 0,1 if r.imp else 0] for r in pg.head(8).itertuples()],
            pr=[[r.name[:110],pidx[r.pen],r.pdn,(r.nie if isinstance(r.nie,str) else ''),int(r.pmin),int(r.pmed),int(r.pmax),int(r.ns),int(r.v),int(r.q),1 if r.z else 0] for r in prg[m].itertuples()]))
    # penyedia
    pl=[]
    soleM=[m for m in molid if mols[molid[m]]['np']==1]
    for p,g in d.groupby('nama_penyedia'):
        v=g.nilai.sum()
        if v<=0: continue
        ms=g.groupby('m').nilai.sum().sort_values(ascending=False)
        sole=[molid[m] for m in ms.index if m in molid and mols[molid[m]]['np']==1]
        soleloc=[molid[m] for m in ms.index if m in molid and mols[molid[m]]['nl']==1 and mols[molid[m]]['np']>1 and any(e[0]==pidx[p] and e[2] for e in mols[molid[m]]['pe'])]
        solesat=g[g.m.isin([mols[i]['n'] for i in []])]
        sat_sole=g[g.m.map(lambda x: x in molid and mols[molid[x]]['np']==1)].kode_satker.nunique()
        v_sole=int(g[g.m.map(lambda x: x in molid and mols[molid[x]]['np']==1)].nilai.sum())
        pl.append(dict(i=pidx[p],n=short_pen(p),v=int(v),q=int(g.qty.sum()),o=int(g[g.pdn=='LOCAL'].nilai.sum()),im=int(g[g.pdn=='IMPORT'].nilai.sum()),
            nm=len(ms),ns=g.kode_satker.nunique(),top=[[molid[m],int(x)] for m,x in ms.head(12).items() if m in molid],
            so=sole,sl=soleloc,ss=int(sat_sole),vs=v_sole))
    pl.sort(key=lambda x:-x['v'])
    # substitution keys
    sub=[]; noalt=0; noalt_m={}
    for (m,zf,sd),g in d[d.pdn.isin(['IMPORT','LOCAL'])].groupby(['m','zf','sed']):
        gi=g[g.pdn=='IMPORT']; gl=g[g.pdn=='LOCAL']
        if gi.nilai.sum()<=0: continue
        iv=int(gi.nilai.sum()); iq=int(gi.qty.sum())
        if len(gl) and gl.qty.sum()>0 and gl.nilai.sum()>0 and iq>0:
            lup=gl.nilai.sum()/gl.qty.sum(); iup=iv/iq
            if 0.05<lup/iup<20:
                sub.append([molid[m],(zf.title() or lab[m])[:80]+(' · '+sd if sd else ''),iq,iv,round(lup,2),round(iup,2),gl.nama_penyedia.nunique()]); continue
        noalt+=iv; noalt_m[molid[m]]=noalt_m.get(molid[m],0)+iv
    sub.sort(key=lambda x:-x[3])
    na=sorted(noalt_m.items(),key=lambda x:-x[1])[:25]
    # buyers
    b=d.groupby(['kode_satker']).agg(n=('nama_satker','first'),k=('kode_klpd','first'),v=('nilai','sum'),i=('nilai',lambda s:int(s[d.loc[s.index,'pdn']=='IMPORT'].sum())),o=('order_id','nunique')).sort_values('v',ascending=False)
    buyers=[[r.n,r.k,int(r.v),int(r.i),int(r.o)] for r in b.head(25).itertuples()]
    top10share=float(b.v.head(10).sum()/T)
    # price dispersion on non-zonasi products
    nz=d[~d.apakah_harga_zonasi & (d.final_price>0)]
    pp=nz.groupby('product_id').agg(name=('product_name','first'),pen=('nama_penyedia','first'),ns=('kode_satker','nunique'),mn=('final_price','min'),md=('final_price','median'),mx=('final_price','max'),v=('nilai','sum'),q=('qty','sum'))
    pp=pp[pp.ns>=5]
    nz2=nz.merge(pp[['md']],left_on='product_id',right_index=True)
    nz2['ex']=(nz2.final_price-nz2.md).clip(lower=0)*nz2.qty
    exc=nz2.groupby('product_id').ex.sum()
    pp['ex']=exc; pp['ratio']=pp.mx/pp.mn
    disp=dict(n=len(pp),n15=int((pp.ratio>1.5).sum()),n12=int((pp.ratio>1.2).sum()),excess=int(pp.ex.sum()),
        top=[[r.name[:100],short_pen(r.pen),int(r.ns),int(r.mn),int(r.md),int(r.mx),int(r.ex)] for r in pp.sort_values('ex',ascending=False).head(15).itertuples()])
    # discount
    dd=d[d.origin_price>0]; disc=float(1-dd.nilai.sum()/(dd.qty*dd.origin_price).sum())
    return dict(kpi=kpi,monthly=monthly,cats=cats,k3=k3s,sed=seds,mols=mols,pens=pl,sub=sub,noalt=int(noalt),noaltTop=na,buyers=buyers,top10share=top10share,disp=disp,disc=disc)
S={'all':scope(df),'nd':scope(df[df.shipment_status!='DRAFT'])}
# zonasi
pv=df.groupby('product_id').nilai.sum()
acc={}
for p,lst in zon.items():
    pr=[h for _,h in lst if h and h>0]
    if not pr: continue
    base=min(pr); w=float(pv.get(p,0))
    if w<=0: continue
    byp={}
    for prov,h in lst:
        if h and h>0 and h/base<=3: byp.setdefault(prov.upper().strip(),[]).append(h/base)
    for prov,rs in byp.items():
        a=acc.setdefault(prov,[0.0,0.0,0]); a[0]+=w*np.mean(rs); a[1]+=w; a[2]+=1
zonasi={k:[round((v[0]/v[1]-1)*100,1),v[2]] for k,v in acc.items()}
stat=df.groupby('shipment_status').agg(v=('nilai','sum'),n=('qty','size')).sort_values('v',ascending=False)
meta=dict(rows=len(df),dmin=df.order_date.min()[:10],dmax=df.order_date.max()[:10],months=MONTHS,pens=[short_pen(p) for p in pens],
    status=[[k,int(r.v),int(r.n)] for k,r in stat.iterrows()],zonasiProducts=len(zon))
out=dict(meta=meta,S=S,zonasi=zonasi)
json.dump(out,open(OUT,'w'),separators=(',',':'),ensure_ascii=False,allow_nan=False)
import os; print(OUT, round(os.path.getsize(OUT)/1e6,2),'MB')
for s in S: print(s, 'nilai Rp%.2f T' % (S[s]['kpi']['nilai']/1e12), '· zat aktif', len(S[s]['mols']))
